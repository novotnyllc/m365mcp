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

export async function capture(page, name) {
  assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth), name + " overflow");
  const directory = process.env.CONSENT_SCREENSHOTS;
  if (!directory) return;
  const viewport = page.viewportSize();
  const label = `${name}-${viewport.width}x${viewport.height}`;
  const save = suffix => page.screenshot({ path: join(directory, label + suffix + ".png"), animations: "disabled" });
  const { height, y } = await page.evaluate(() => ({ height: document.documentElement.scrollHeight, y: scrollY }));
  if (height <= viewport.height) return save("-viewport");
  await save("-viewport");
  // Full-page stitching leaves sticky footers across the middle of long forms.
  await page.setViewportSize({ width: viewport.width, height: height + 112 });
  await save("-full");
  await page.setViewportSize(viewport);
  await page.evaluate(offset => window.scrollTo(0, offset), y);
}
