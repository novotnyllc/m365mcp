import assert from "node:assert/strict";
import { test } from "node:test";
import { report, type Row } from "./catalog/report.ts";
import { scope } from "./catalog/scope.ts";
import { reference } from "./catalog/docs.ts";
import { checkPurpose, inventory, requireCoverage, verify } from "./catalog.ts";

const yaml = `info: {version: beta}
paths:
  '/me/messages/{message-id}':
    parameters: []
    get: {operationId: me.GetMessages}
    delete: {operationId: me.DeleteMessages}
  /me/mailFolders/importMime:
    post: {operationId: me.ImportMime}
components:
  schemas:
    message:
      properties:
        id: {type: string}
        subject: {type: string}
`;
const selected = {
  purpose: "mail" as const,
  version: "beta", path: "/me/messages/{message-id}", method: "GET",
  operationId: "me.GetMessages", documentation: "message-get", reason: "fixture",
};
const policy = {
  selected: [selected],
  excluded: [{ method: "POST", suffix: "/importMime", reason: "out of scope" }],
};
const pages = new Map([
  ["message-get", "```http\nGET /me/messages/{id}?$select=id\n```"],
  ["message-recall", "``` http\nPOST /me/mailFolders/sentitems/messages/{id}/recall\n```"],
  ["unknown", "No machine-readable request."],
]);
function scan(source = yaml, rules = policy, docs = pages) {
  const rows: object[] = [];
  const summary = inventory("beta", source, docs, rules, row => rows.push(row));
  return { rows, summary };
}

test("inventory counts each verb and keeps undocumented equivalence out of the allowlist", () => {
  const { rows, summary } = scan();
  assert.deepEqual(summary, {
    contract: summary.contract, reference: summary.reference, paths: 2, operations: 3, allow: 1, review: 1, excluded: 1,
    pages: 3, pagesForReview: 2, unmatched: 1, unparsed: 1, advisory: 0, pendingDocs: 2,
  });
  assert.deepEqual(rows[4], {
    version: "beta", documentation: "message-recall", status: "review",
    missing: [{ request: "POST /me/mailFolders/sentitems/messages/{}/recall",
      topic: "Mail", subgroup: "mailFolders/recall", status: "review", reason: "No template in this OpenAPI version" }],
    advisory: [], scopes: [], unparsed: false,
  });
});

test("contract detects fields and verbs but ignores mapping order", () => {
  const original = scan().summary.contract;
  const changedDocs = new Map(pages);
  changedDocs.set("unknown", "Different prose without a route change");
  assert.notEqual(scan(yaml, policy, changedDocs).summary.reference, scan().summary.reference);
  const reversed = yaml.replace(/( +id: .*\n)( +subject: .*\n)/, "$2$1");
  assert.notEqual(yaml, reversed);
  assert.equal(scan(reversed).summary.contract, original);
  assert.notEqual(scan(yaml + "        from: {type: string}\n").summary.contract, original);
  const changed = scan(yaml.replace("    delete:", "    head: {operationId: me.Head}\n    delete:"));
  assert.notEqual(changed.summary.contract, original);
  assert.equal(changed.summary.review, 2);
});

test("drift, ambiguous routes, missing evidence and excluded selections fail closed", () => {
  assert.throws(() => verify(Buffer.from("abc"), { sha256: "invalid" }), /SHA-256/);
  assert.throws(() => verify(Buffer.from("abc"), {
    sha256: "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad", blob: "wrong",
  }), /Git blob/);
  assert.throws(() => scan(yaml.replace("get:", "fetch:")), /unsupported/);
  assert.throws(() => scan(yaml.replace("me.DeleteMessages", "me.GetMessages")), /duplicate/);
  assert.throws(() => scan(yaml.replace("me.GetMessages", "me.Other")), /me.Other/);
  assert.throws(() => scan(yaml.replace("get:", "put:")), /missing or duplicate/);
  assert.throws(() => scan(yaml, policy, new Map()), /missing page/);
  assert.throws(() => scan(yaml, policy, new Map([["message-get", ""]])), /missing documented/);
  assert.throws(() => scan(yaml, { ...policy, selected: [{
    ...selected, path: "/me/mailFolders/importMime", method: "POST", operationId: "me.ImportMime",
  }] }), /excluded route/);
});

test("exact exclusions preserve ambiguous targets and nested workloads", () => {
  assert(scope("/identityGovernance/accessReviews").reason);
  assert(scope("/users/{id}/authentication/methods").reason);
  assert(scope("/applications(appId='{id}')").reason);
  for (const path of ["/users", "/groups", "/sites", "/teams", "/administer", "/search/query"]) {
    assert.equal(scope(path).reason, undefined);
  }
  assert.equal(scope("/teams/{id}/channels/{id}/messages").topic, "Teams");
  assert.equal(scope("/sites/{id}/drives/{id}/items/{id}/workbook").topic, "Excel");
  assert.equal(scope("/groups/{id}/planner/plans").topic, "Tasks");
  assert.equal(scope("/me/notes").subgroup, "Outlook Notes");
});

test("work account evidence includes referenced and inline tables only", () => {
  const page = [
    "[!INCLUDE [permissions-table](../includes/permissions/mail.md)]",
    "|Delegated (work or school account) | Mail.ReadBasic, Mail.Read |",
    "|Application|Mail.ReadWrite|",
    "|Delegated (personal Microsoft account)|Mail.Send|",
  ].join("\n");
  const includes = new Map([["mail.md", "|Delegated (work or school account)|Mail.Read.Shared|"]]);
  assert.deepEqual(reference(page, includes).scopes, ["Mail.Read", "Mail.Read.Shared", "Mail.ReadBasic"]);
});

test("coverage needs reviewed documentation omissions but allows advisory examples", () => {
  const docs = new Map([["message-get", [
    "```http", "GET /me/messages/{id}", "POST /me/other", "```",
    "## Example", "```http", "GET /me/messages/sample", "```",
  ].join("\n")]]);
  const source = yaml.replace("    delete: {operationId: me.DeleteMessages}", "");
  const decision = {
    version: "beta", documentation: "message-get", request: "POST /me/other",
    status: "excluded" as const, reason: "fixture exclusion",
  };
  const run = (omissions: typeof decision[]) => inventory("beta", source, docs, { ...policy, omissions }, () => {});
  assert.throws(() => requireCoverage([run([])]), /incomplete/);
  const accounted = run([decision]);
  assert.equal(accounted.unmatched, 1);
  assert.equal(accounted.advisory, 1);
  requireCoverage([accounted]);
  assert.throws(() => requireCoverage([{ ...accounted, review: 1 }]), /incomplete/);
  assert.throws(() => run([{ ...decision, request: "POST /me/typo" }]), /stale/);
  assert.throws(() => run([decision, decision]), /duplicate/);
});

test("scope evidence changes the reference digest and overlap counts preserve both versions", () => {
  const rows: Row[] = [];
  const read = (version: string, scopeName: string) => inventory(
    version, yaml.replace("version: beta", "version: " + version), pages, { ...policy, selected: [] },
    () => {}, new Map([["permissions.md", scopeName]]), rows,
  );
  const beta = read("beta", "Mail.Read");
  const stable = read("v1.0", "Mail.ReadWrite");
  assert.notEqual(beta.reference, stable.reference);
  const [mail] = report(rows, []);
  assert.equal(mail?.review, 4);
  assert.equal(mail?.sameMethodPath, 2);
  assert.equal(mail?.excluded, 2);
});

test("only the pinned identity reads may use the sign-in exception", () => {
  const org = { ...selected, purpose: "sign-in" as const, version: "v1.0", path: "/organization",
    operationId: "organization.organization.ListOrganization" };
  checkPurpose(org);
  checkPurpose({ ...org, path: "/me", operationId: "me.user.GetUser" });
  assert.throws(() => checkPurpose({ ...org, purpose: "mail" }), /invalid sign-in/);
  assert.throws(() => checkPurpose({ ...org, version: "beta" }), /invalid sign-in/);
  assert.throws(() => checkPurpose({ ...org, method: "PATCH" }), /invalid sign-in/);
  assert.throws(() => checkPurpose({ ...org, path: "/organization/{id}" }), /unknown sign-in/);
});

test("navigation candidates require an explicit grouping and preserve selector, version and verb", () => {
  const rows: Row[] = [];
  const source = `info: {version: beta}
paths:
  /me/messages:
    get: {operationId: me.List}
  /me/mailFolders/{id}/messages:
    x-ms-docs-grouped-path: [/me/messages]
    get: {operationId: me.InFolder}
    post: {operationId: me.Post}
  /users/{id}/messages:
    x-ms-docs-grouped-path: [/me/messages]
    get: {operationId: user.List}
  /me/other/messages:
    get: {operationId: me.Other}
`;
  const rules = { ...policy, selected: [] };
  const result = inventory("beta", source, new Map(), rules, () => {}, new Map(), rows);
  assert.equal(result.review, 5);
  const [mail] = report(rows, []);
  assert.equal(mail?.navigationCandidates, 1);
  assert.equal(mail?.reviewFamilies, 4);
  assert.throws(() => requireCoverage([result]), /incomplete/);
});

test("mail effects require stable routes and documented, purpose-specific delegated scopes", () => {
  const send = {
    purpose: "mail-effect" as const, version: "v1.0", method: "POST", path: "/me/sendMail",
    operationId: "me.sendMail", documentation: "user-sendmail", scope: "Mail.Send", reason: "fixture",
  };
  const source = "info: {version: v1.0}\npaths:\n  /me/sendMail:\n    post: {operationId: me.sendMail}";
  function run(permission: string) {
    const docs = new Map([["user-sendmail", "```http\nPOST /me/sendMail\n```\n" + permission]]);
    return inventory("v1.0", source, docs, { ...policy, selected: [send] }, () => {});
  }
  assert.equal(run("|Delegated (work or school account)|Mail.Send|").allow, 1);
  assert.throws(() => run("|Application|Mail.Send|"), /missing delegated scope/);
  assert.throws(() => checkPurpose({ ...send, scope: "Mail.ReadWrite" }), /invalid mail effect/);
  assert.throws(() => checkPurpose({ ...send, path: "/me/messages" }), /invalid mail effect/);
  assert.throws(() => checkPurpose({ ...send, version: "beta" }), /invalid mail effect/);
  assert.throws(() => checkPurpose({ ...send, purpose: "mail" }), /invalid mail effect/);
  assert.throws(() => checkPurpose({ ...send, path: "/me/messages/{message-id}/send" }), /invalid mail effect/);
});
