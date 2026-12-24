import assert from "node:assert/strict";
import { test } from "node:test";
import { abilities, needs, scopesFor } from "@m365mcp/graph/src/abilities.ts";
import { discover } from "@m365mcp/graph/src/catalog.ts";
import { everydayRequest, everydayTools } from "../src/everyday.ts";

test("every named tool works with only its own service's Read, and discovery suggests nothing else", () => {
  const values = { query: "50% a:/../b; it's", name: "sam", title: "plan", id: "a/b=", message_id: "a/b=", attachment_id: "c", join_url: "https://teams.example/x" };
  const seen = new Set<string>();
  for (const ability of abilities.filter(name => name.endsWith(".read"))) {
    const scopes = scopesFor([ability]);
    for (const { name, inputSchema } of everydayTools(scopes)) {
      const input = Object.fromEntries(Object.entries(values).filter(([key]) => Object.hasOwn(inputSchema.properties ?? {}, key)));
      const request = everydayRequest(scopes, name, input)!;
      const url = new URL("https://graph.microsoft.com" + request.path);
      for (const [key, value] of Object.entries(request.query ?? {})) url.searchParams.set(key, String(value));
      assert.deepEqual(needs(request, url), [ability], name);
      seen.add(name);
    }
    for (const { method, path } of discover("/me", scopes, [ability])) {
      assert.ok(needs({ method: method as "GET" }, new URL("https://graph.microsoft.com" + path.replace(/'?\{[^{}]+\}'?/g, "id")))?.every(need => need === ability), path);
    }
  }
  assert.equal(seen.size, everydayTools(scopesFor(abilities)).length);
});
