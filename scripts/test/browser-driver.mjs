import assert from "node:assert/strict";
import { join } from "node:path";
import { chromium } from "playwright-core";

export function launch() {
  return chromium.launch({
    headless: true, args: ["--host-resolver-rules=MAP * ~NOTFOUND", "--no-proxy-server"],
  });
}

// CDP intercepts every redirect hop, including the cross-origin 303s missed by page.route.
export async function intercept(page, handler) {
  const session = await page.context().newCDPSession(page);
  await session.send("Fetch.enable");
  session.on("Fetch.requestPaused", async ({ requestId, request }) => {
    const response = await handler(new URL(request.url), request);
    const responseHeaders = [...response.headers].filter(([key]) => key !== "set-cookie");
    for (const cookie of response.headers.getSetCookie()) responseHeaders.push(["set-cookie", cookie]);
    await session.send("Fetch.fulfillRequest", {
      requestId, responseCode: response.status,
      responseHeaders: responseHeaders.map(([name, value]) => ({ name, value })),
      body: Buffer.from(await response.arrayBuffer()).toString("base64"),
    });
  });
}

export async function signInButton(page, locale) {
  const names = { en: "Sign in with Microsoft", es: "Iniciar sesión con Microsoft", ja: "Microsoft でサインイン" };
  const lang = locale.split("-")[0];
  assert.equal(await page.locator("html").getAttribute("lang"), lang);
  const button = page.getByRole("button", { name: names[lang], exact: true });
  assert.ok(await button.isVisible());
  const symbol = await button.locator('svg').boundingBox();
  assert.ok(symbol?.width === 21 && symbol.height === 21);
  return button;
}

export async function capture(page, name, { viewportOnly = false } = {}) {
  assert.ok(await page.getByRole("heading", { level: 1 }).isVisible(), name + " missing heading");
  assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), name + " overflow");
  const directory = process.env.CONSENT_SCREENSHOTS;
  if (!directory) return;
  const names = process.env.CONSENT_CAPTURE_NAMES;
  if (names && !names.split(",").includes(name)) return;
  const viewport = page.viewportSize();
  const label = `${name}-${viewport.width}x${viewport.height}`;
  const save = suffix => page.screenshot({ path: join(directory, label + suffix + ".png"), animations: "disabled" });
  const { height, y } = await page.evaluate(() => ({ height: document.documentElement.scrollHeight, y: scrollY }));
  await save("-viewport");
  if (viewportOnly || process.env.CONSENT_VIEWPORT_ONLY === "1") return;
  if (height <= viewport.height) return save("-full");
  // Full-page stitching leaves sticky footers across the middle of long forms.
  await page.setViewportSize({ width: viewport.width, height: height + 112 });
  await save("-full");
  await page.setViewportSize(viewport);
  await page.evaluate(offset => window.scrollTo(0, offset), y);
}

export async function tabTo(page, target) {
  for (let i = 0; i < 50; i++) {
    await page.keyboard.press("Tab");
    const hidden = await page.evaluate(() => {
      const el = document.activeElement;
      const { x, y, width, height } = el.getBoundingClientRect();
      const visible = el.matches(":focus-visible") && parseFloat(getComputedStyle(el).outlineWidth) >= 2 &&
        el.contains(document.elementFromPoint(x + width / 2, y + height / 2));
      return visible ? null : [el.tagName, el.textContent.slice(0, 50), x, y];
    });
    assert.equal(hidden, null, "Keyboard focus must be visible and unobscured");
    if (await target.evaluate(el => el.matches(":focus-visible"))) return;
  }
  assert.fail("Control not reachable by keyboard");
}

// Resolve solid and translucent CSS colors in Chromium before checking visible text.
export async function contrast(page) {
  const issues = await page.evaluate(() => {
    const context = document.createElement("canvas").getContext("2d", { willReadFrequently: true });
    function paint(css) {
      context.fillStyle = css;
      context.fillRect(0, 0, 1, 1);
    }
    function luminance() {
      const [r, g, b] = Array.from(context.getImageData(0, 0, 1, 1).data, n =>
        n <= 10 ? n / 3294.6 : ((n / 255 + 0.055) / 1.055) ** 2.4);
      return 0.2126 * r + 0.7152 * g + 0.0722 * b + 0.05;
    }
    const failed = [];
    const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    for (let text = walker.nextNode(); text; text = walker.nextNode()) {
      const el = text.parentElement;
      if (!text.data.trim() || !el.checkVisibility() || el.closest(":disabled,option")) continue;
      const ancestors = [];
      for (let parent = el; parent; parent = parent.parentElement) ancestors.unshift(getComputedStyle(parent).backgroundColor);
      context.clearRect(0, 0, 1, 1);
      ancestors.forEach(paint);
      const bg = luminance();
      const style = getComputedStyle(el);
      paint(style.color);
      const fg = luminance();
      const ratio = Math.max(bg, fg) / Math.min(bg, fg);
      const size = parseFloat(style.fontSize);
      const large = size >= 24 || (size >= 18.67 && Number(style.fontWeight) >= 700);
      if (ratio < (large ? 3 : 4.5)) failed.push([el.tagName, el.className, ratio.toFixed(2)]);
    }
    return failed;
  });
  assert.deepEqual(issues, []);
}
