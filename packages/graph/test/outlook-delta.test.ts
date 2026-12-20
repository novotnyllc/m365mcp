import assert from "node:assert/strict";
import test from "node:test";
import { outlookDeltaLink, outlookNextLink } from "../src/outlook-delta.ts";

test("Outlook delta permits only an exact opaque continuation for this route and phase", () => {
  const base = "https://graph.microsoft.com/v1.0/me/contactFolders/Item%3D/contacts/delta";
  const first = new URL(base + "?$select=id,displayName");
  const link = base.replace("contactFolders", "contactfolders").replace("%3D", "=") + "?%24skiptoken=abc.D%2F_9%3D";
  assert.equal(outlookNextLink(link, first, "provider_error"), link);
  const delta = base + "?$deltatoken=aBC%2B1-_";
  assert.equal(outlookDeltaLink(delta, first, "invalid_cursor"), delta);
  assert.throws(() => outlookNextLink(delta, first, "invalid_cursor"), { code: "invalid_cursor" });
  for (const bad of [link, delta.replace("Item", "item"), delta.replace("/me/", "/users/id/"),
    delta.replace("v1.0", "beta"), delta.replace("graph.microsoft.com", "other.invalid"), delta.replace("/contacts", "/Contacts"),
    delta + "#more", delta + "&other=1", delta + "?", delta + "%20", delta + "\n", delta + "x".repeat(8192)]) {
    assert.throws(() => outlookDeltaLink(bad, first, "provider_error"), { code: "provider_error" });
  }
});
