import { createHash } from "node:crypto";
import { smtp } from "./calendar-guard.ts";
import type { ReadSpec } from "./contracts.ts";
import { profileSummaryPolicy } from "./people-summary.ts";
import { colleagueFacetPolicy } from "./people-facets.ts";
import { photoPolicy } from "./people-photo.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers, type Fields } from "./projection.ts";

const user = "/users/{user-id}";
const member = { kind: "people.member", from: ["people.directory.member"] } as const;
const selected = {
  target: "users", method: "GET", effect: "read", version: "v1.0", scope: "User.Read.All",
  args: { userId: "guid" }, ids: { "user-id": "userId" }, consumes: { userId: member },
} as const;
const text = { nullable: "string" } as const;
const names = { displayName: text, mail: text } as const;
const display = { displayName: text } as const;
const issued = { ...display, issuedDate: text, issuingAuthority: text } as const;
const affiliation = { nullable: display } as const;

function profile(collection: string, fields: Fields) {
  return {
    ...selected, version: "beta", paging: "page", path: user + "/profile/" + collection, fields,
    operationId: "users.profile.List" + collection[0]?.toUpperCase() + collection.slice(1),
    documentation: "profile-list-" + collection.toLowerCase(),
  } as const;
}

const folderPath = user + "/contactFolders/{contactFolder-id}";
const documentation = "outlook-get-shared-contacts-folders";
const source = "v1.0:concepts/" + documentation + ".md#GET /users/{}/contactFolders/{}";
const shared = { ...selected, scope: "Contacts.Read.Shared", documentation } as const;
const folder = { ...shared, operationId: source, path: folderPath, paging: "single",
  args: { ...selected.args, knownFolder: "id" }, ids: { ...selected.ids, "contactFolder-id": "knownFolder" },
  fields: { id: "id" }, produces: { field: "id", kind: "people.sharedFolder" },
} as const;
const inFolder = {
  ...shared, args: { ...selected.args, folderId: "id" }, ids: { ...selected.ids, "contactFolder-id": "folderId" },
  consumes: { userId: member, folderId: { kind: "people.sharedFolder", from: ["people.shared.folder"], parents: ["userId"] } },
  matchArgs: { parentFolderId: "folderId" },
} as const;
const summary = { id: "id", displayName: text, companyName: text } as const;

// Each entry fixes the target, delegated scope and complete wire projection. Only
// the three documented contact routes accept folder selectors for another member.
const routes = {
  "people.colleague.manager": {
    ...selected, path: user + "/manager", operationId: "users.GetManager", documentation: "user-list-manager",
    paging: "single", fields: names,
  },
  "people.colleague.directReports": {
    ...selected, scope: "User.ReadBasic.All", path: user + "/directReports", operationId: "users.ListDirectReports",
    documentation: "user-list-directreports", paging: "page", skipTop: true, fields: names,
  },
  "people.colleague.photo": {
    ...selected, scope: "ProfilePhoto.Read.All", path: user + "/photo", operationId: "users.GetPhoto",
    documentation: "profilephoto-get", paging: "single", fields: { width: { nullable: "number" }, height: { nullable: "number" } },
  },
  "people.colleague.skills": profile("skills", { ...display, proficiency: text }),
  "people.colleague.languages": profile("languages", { ...display, tag: text }),
  "people.colleague.positions": profile("positions", {
    isCurrent: { nullable: "boolean" }, detail: { nullable: { jobTitle: text, company: affiliation } },
  }),
  "people.colleague.projects": profile("projects", display),
  "people.colleague.certifications": profile("certifications", issued),
  "people.colleague.education": profile("educationalActivities", { institution: affiliation, program: affiliation }),
  "people.colleague.publications": profile("publications", { ...display, publishedDate: text, publisher: text }),
  "people.colleague.awards": profile("awards", issued),
  "people.colleague.patents": profile("patents", { ...display, isPending: { nullable: "boolean" }, issuedDate: text }),
  "people.shared.folder": folder,
  "people.shared.contacts": {
    ...inFolder, path: folderPath + "/contacts", operationId: source + "/contacts", paging: "page",
    fields: summary, produces: { field: "id", kind: "people.sharedContact" },
  },
  "people.shared.contact": {
    ...inFolder, path: folderPath + "/contacts/{contact-id}", operationId: source + "/contacts/{}", paging: "single",
    args: { ...inFolder.args, contactId: "id" }, ids: { ...inFolder.ids, "contact-id": "contactId" },
    consumes: { ...inFolder.consumes, contactId: {
      kind: "people.sharedContact", from: ["people.shared.contacts"], parents: ["userId", "folderId"],
    } },
    fields: { ...summary, jobTitle: text, emailAddresses: [{ address: text }], businessPhones: [text] },
  },
} as const;

export function peopleRoute(op: keyof typeof routes) {
  return { op, ...structuredClone(routes[op]) };
}

type Row = Record<string, unknown>;
type Guard = {
  select?: readonly string[];
  helpers?: readonly unknown[];
  probe?(args: Row, mail: string, get: (url: string) => Promise<Row>): Promise<string>;
  check?(data: Row, args: Row, mail: string): void;
};

function entity(row: unknown, type: string): row is Row {
  return object(row) && (row["@odata.type"] === undefined || row["@odata.type"] === "#microsoft.graph." + type) &&
    !["@odata.nextLink", "@odata.deltaLink", "@removed", "error", "value"].some(key => Object.hasOwn(row, key));
}

// Manager and directReports can also return organizational contacts and
// limited-information stubs. A user label conveys no membership or authority.
// Filter only after validating the raw page size and continuation.
export function reportingUsers(rows: unknown[], target: unknown, single: boolean) {
  const visible = rows.filter(row => {
    if (!entity(row, "user") || !row["@odata.type"]) return false;
    if (row.id !== undefined && (typeof row.id !== "string" || !identifiers.guid.safeParse(row.id).success ||
        row.id.toLowerCase() === String(target).toLowerCase())) throw new GraphError("provider_error");
    if (row.mail != null && !smtp.safeParse(row.mail).success) throw new GraphError("provider_error");
    return row.mail != null || typeof row.displayName === "string" && row.displayName.trim() !== "";
  });
  if (single && !visible.length) throw new GraphError("unavailable");
  return visible;
}

function checkedFolder(row: Row, expected: unknown) {
  if (!entity(row, "contactFolder") || !identifiers.id.safeParse(expected).success || row.id !== expected) {
    throw new GraphError("unavailable");
  }
}

export function sharedPeople(spec: ReadSpec): Guard {
  if (profileSummaryPolicy(spec)?.peer) return {};
  const facet = colleagueFacetPolicy(spec);
  if (facet) return facet;
  if (photoPolicy(spec)?.topic === "people.colleague") return {};
  const route = Object.entries(routes).find(([key]) => key === spec.op)?.[1];
  const metadata = ["op", "revision", "topic", "source", "label", "description", "terms", "example", "sharedResource"];
  const actual = Object.entries(spec).filter(([key]) => !metadata.includes(key));
  if (!route || spec.topic !== (route.scope === shared.scope ? "people.shared" : "people.colleague") ||
      actual.length !== Object.keys(route).length ||
      actual.some(([key, value]) => !Object.hasOwn(route, key) || JSON.stringify(value) !== JSON.stringify(Reflect.get(route, key)))) {
    throw new Error("Invalid shared People contract");
  }
  if (spec.op === "people.shared.folder") return { check(row, args) { checkedFolder(row, args.knownFolder); } };
  if (route.version === "beta") return {
    select: ["allowedAudiences"],
    check(data) {
      // The member lookup establishes an organization relationship only.
      // Do not infer a narrower relationship or silently drop restricted rows.
      if (!Array.isArray(data.value) || data.value.some(row => !object(row) ||
          (row.allowedAudiences !== "organization" && row.allowedAudiences !== "everyone"))) {
        throw new GraphError("unavailable");
      }
    },
  };
  if (route.scope !== shared.scope) return {};

  // Delegation is checked by Exchange for this user and folder before and
  // after the contact request. Membership alone conveys no mailbox access.
  return {
    helpers: [{ operationId: folder.operationId, method: "GET", version: folder.version, path: folder.path,
      documentation, scope: folder.scope, authority: "people.shared.folder", body: null, select: ["id"], consumer: spec.operationId }],
    check(data) {
      const rows = spec.paging === "single" ? [data] : data.value;
      if (!Array.isArray(rows) || rows.some(row => !entity(row, "contact"))) throw new GraphError("unavailable");
    },
    async probe(args, _mail, get) {
      const user = identifiers.guid.safeParse(args.userId);
      const id = identifiers.id.safeParse(args.folderId);
      if (!user.success || !id.success) throw new GraphError("invalid_arguments");
      const url = new URL("https://graph.microsoft.com/v1.0/users/" + user.data + "/contactFolders/" + encodeURIComponent(id.data));
      url.searchParams.set("$select", "id");
      checkedFolder(await get(url.href), id.data);
      return createHash("sha256").update(JSON.stringify([user.data, id.data])).digest("base64url");
    },
  };
}
