import assert from "node:assert/strict";
import test from "node:test";
import { classify, review, type Source } from "../families.ts";
import { area } from "./files.ts";

// Synthetic rows only. No pinned or real Files data is embedded here.
const op = (method: string, path: string): Source => ({
  kind: "operation", id: "test:" + method + " " + path, version: "v1.0", topic: "Files", subgroup: "test",
  scopes: [], method, path, operationId: "test", documentation: [], grouped: [], selector: "test",
  unusual: false, body: false, parameters: [],
});

test("owner selectors keep own, group, site, and drive-id targets distinct", () => {
  const own = classify(area, op("GET", "/me/drive/items/{}/content"));
  const group = classify(area, op("GET", "/groups/{}/drive/items/{}/content"));
  const site = classify(area, op("GET", "/sites/{}/drive/items/{}/content"));
  const byId = classify(area, op("GET", "/drives/{}/items/{}/content"));
  assert.ok(own && group && site && byId);
  assert.equal(new Set([own.target, group.target, site.target, byId.target]).size, 4);
  assert.equal(own.task, group.task);
  assert.equal(own.effect, "read");
});

test("v1.0 content download and beta contentStream stay separate routes", () => {
  const redirect = classify(area, op("GET", "/drives/{}/items/{}/content"));
  const stream = classify(area, op("GET", "/drives/{}/items/{}/contentStream"));
  assert.ok(redirect && stream);
  assert.match(redirect.task, /by redirect/);
  assert.notEqual(redirect.task, stream.task);
  assert.equal(stream.effect, "read");
});

test("transfer, sharing, notification, and destructive effects are named distinctly", () => {
  assert.equal(classify(area, op("POST", "/me/drive/items/{}/invite"))?.effect, "send");
  assert.equal(classify(area, op("POST", "/me/drive/items/{}/createLink"))?.effect, "share");
  assert.equal(classify(area, op("POST", "/drives/{}/items/{}/permanentDelete"))?.effect, "permanent delete");
  assert.equal(classify(area, op("DELETE", "/me/drive/items/{}"))?.effect, "delete");
  assert.equal(classify(area, op("POST", "/drives/{}/items/{}/checkout"))?.effect, "lock");
  assert.equal(classify(area, op("POST", "/drives/{}/items/{}/checkin"))?.effect, "unlock");
  assert.equal(classify(area, op("POST", "/drives/{}/items/{}/preview"))?.effect, "read");
  assert.equal(classify(area, op("POST", "/drives/{}/items/{}/subscriptions"))?.effect, "notify");
});

test("POST actions that do not change state keep read effect", () => {
  assert.equal(classify(area, op("POST", "/drives/{}/items/{}/validatePermission"))?.effect, "read");
  assert.equal(classify(area, op("POST", "/drives/{}/items/{}/extractSensitivityLabels"))?.effect, "read");
});

test("a SharePoint list surface is named and not merged with the drive item surface", () => {
  const list = classify(area, op("GET", "/drives/{}/list/items/{}/fields"));
  assert.ok(list);
  assert.match(list.task, /in SharePoint list$/);
});

test("unqualified and fileStorage paths are review, not allow", () => {
  const unqualified = classify(area, op("GET", "/drive/items/{}/content"));
  assert.equal(unqualified?.status, "review");
  assert.ok(unqualified?.reason);
  const storage = classify(area, op("POST", "/storage/fileStorage/containers/{}/activate"));
  assert.equal(storage?.status, "review");
});

test("unknown routes and unmatched methods return undefined rather than a guess", () => {
  assert.equal(classify(area, op("GET", "/me/mailFolders/{}")), undefined);
  assert.equal(classify(area, op("GET", "/drives/{}/items/{}/nonexistent")), undefined);
  assert.equal(classify(area, op("PUT", "/drives/{}/items/{}/permissions")), undefined);
});

test("review rejects stale or incomplete source sets", () => {
  assert.throws(() => review(area, [op("GET", "/me/drive/items/{}/content")]), /stale/);
});
