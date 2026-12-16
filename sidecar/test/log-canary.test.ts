import { expect, test } from "vitest";
import { log } from "../src/logger.ts";
import { tid, oid } from "./fixtures.ts";

test.each([200, 401, 500])("log only HTTP status and immutable caller IDs on %i", (status) => {
  const lines: string[] = [];
  const request = {
    status,
    tid,
    oid,
    email: "canary@example.org",
    headers: { Authorization: "Bearer canary", Cookie: "canary", "Set-Cookie": "canary" },
    url: "/callback?code=canary&state=canary&t=canary",
    token: "canary",
    error: new Error("canary"),
    secret: "canary",
  };
  log(request, (line) => lines.push(line));
  expect(lines.map((line) => JSON.parse(line))).toEqual([{ status, tid, oid }]);
  expect(lines.join("")).not.toMatch(/canary|@|\?/);
});
