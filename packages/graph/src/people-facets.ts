import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers, projection, type Fields } from "./projection.ts";

const text = { nullable: "string" } as const;
const display = { displayName: text } as const;
const changed = { lastModifiedDateTime: text } as const;
const tags = { collaborationTags: ["string"] } as const;
const service = { service: { nullable: { name: text } } } as const;
const locale = { preferredLanguageTag: { nullable: { locale: text } } } as const;
const location = { detail: { nullable: { type: text, countryOrRegion: text } } } as const;
const channel = { type: text } as const;
const employer = { detail: { nullable: { jobTitle: text } } } as const;
const school = { institution: { nullable: display } } as const;
const credential = { issuedDate: text, issuingAuthority: text } as const;

type Facet = readonly [name: string, entity: string, selector: Fields, detail: Fields];
// Read only enough of the collection to select the intended record. A separate
// choice and the same verified member are needed for its additional fields.
const facets = [
  ["skills", "skillProficiency", display, { ...tags, proficiency: text }],
  ["projects", "projectParticipation", display, tags],
  ["interests", "personInterest", display, tags],
  ["languages", "languageProficiency", display, { spoken: text, written: text, reading: text }],
  ["positions", "workPosition", employer, { isCurrent: { nullable: "boolean" },
    detail: { nullable: { startMonthYear: text, endMonthYear: text } } }],
  ["educationalActivities", "educationalActivity", school, { completionMonthYear: text }],
  ["certifications", "personCertification", display, { startDate: text, endDate: text, issuingAuthority: text }],
  ["awards", "personAward", display, { ...credential, ...changed }],
  ["patents", "itemPatent", display, { ...credential, isPending: { nullable: "boolean" } }],
  ["publications", "itemPublication", display, { publishedDate: text, publisher: text, ...changed }],
  ["names", "personName", display, { languageTag: text, ...changed }],
  ["account", "userAccountInformation", locale, { ...locale, ...changed }],
  ["emails", "itemEmail", channel, { ...channel, ...changed }],
  ["phones", "itemPhone", channel, { ...channel, ...changed }],
  ["addresses", "itemAddress", location, { ...location, ...changed }],
  ["webAccounts", "webAccount", service, { ...service, ...changed }],
  ["websites", "personWebsite", display, { ...display, ...changed }],
] as const satisfies readonly Facet[];

const member = { userId: { kind: "people.member", from: ["people.directory.member"] } } as const;
const base = {
  method: "GET", effect: "read", version: "beta", revision: "1", topic: "people.colleague", target: "users",
  scope: "User.Read.All", sharedResource: "people", args: { userId: "guid" }, ids: { "user-id": "userId" }, consumes: member,
} as const;

function requests([name, entity, selector, fields]: Facet) {
  const id = "people.colleague." + (name === "educationalActivities" ? "education" : name);
  const path = "/users/{user-id}/profile/" + name;
  const key = name[0]!.toUpperCase() + name.slice(1);
  const issuer = id + ".select";
  const list = {
    ...base, op: issuer, path, operationId: "users.profile.List" + key, paging: "page",
    documentation: "profile-list-" + (name === "account" ? "accounts" : name.toLowerCase()),
    fields: { id: "id", ...selector }, produces: { field: "id", kind: issuer },
  } as const;
  const slot = entity + "-id";
  const item = {
    ...base, op: id + ".detail", path: path + "/{" + slot + "}", operationId: "users.profile.Get" + key,
    documentation: entity.toLowerCase() + "-get", paging: "single", fields: { id: "id", ...fields },
    args: { ...base.args, entryId: "id" }, ids: { ...base.ids, [slot]: "entryId" },
    consumes: { ...member, entryId: { kind: issuer, from: [issuer], parents: ["userId"] } },
  } as const;
  return { name, entity, list, item };
}

const entries = facets.map(requests);
export function colleagueFacets() { return structuredClone(entries); }

function visible(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

function checkEntry(name: string, entity: string, row: unknown) {
  visible(object(row) && (row.allowedAudiences === "organization" || row.allowedAudiences === "everyone") &&
    identifiers.id.safeParse(row.id).success && (row["@odata.type"] === undefined || row["@odata.type"] === "#microsoft.graph." + entity) &&
    !["@removed", "@odata.nextLink", "@odata.deltaLink", "error", "value"].some(key => Object.hasOwn(row, key)));
  // These reads report business channel availability, never an address or
  // number. Reject the page on a home, personal, unknown or missing type.
  if (name === "emails") visible(row.type === "work");
  if (name === "phones") visible(row.type === "business" || row.type === "businessFax");
  if (name === "addresses") visible(object(row.detail) && row.detail.type === "business");
  if (name === "account") visible(object(row.preferredLanguageTag) &&
    typeof row.preferredLanguageTag.locale === "string" && /^[a-z]{2}-[a-z]{2}$/i.test(row.preferredLanguageTag.locale));
  if (Object.hasOwn(row, "collaborationTags") && ["interests", "skills", "projects"].includes(name)) {
    visible(Array.isArray(row.collaborationTags) && row.collaborationTags.length <= 4 &&
      row.collaborationTags.every(tag => ["askMeAbout", "ableToMentor", "wantsToLearn", "wantsToImprove"].includes(tag)));
  }
}

// Text labels on profiles are user-supplied. A site URL, mailbox or raw
// object ID in a label would defeat the narrower projection.
export function checkFacetLabels(item: Record<string, unknown>) {
  function label(key: string, value: unknown) {
    if (typeof value === "string") {
      visible(value !== item.id && value.length <= 256);
      if (key === "lastModifiedDateTime") {
        visible(/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d+)?(?:Z|[+-]\d\d:\d\d)$/.test(value) && Number.isFinite(Date.parse(value)));
        return;
      }
      if (key.endsWith("Date") || key.endsWith("MonthYear")) {
        visible(/^\d{4}-\d\d-\d\d$/.test(value) && Number.isFinite(Date.parse(value)));
        return;
      }
      const normalized = value.normalize("NFKC");
      visible(!/[\p{Cc}\p{Cs}\p{Cf}@/\\]|\b(?:[a-z][\w+.-]*:|www\.)|\b[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}\b/iu.test(normalized));
      visible(!/^[+()\d. -]{8,}$/.test(normalized) && !/^ref_/i.test(normalized));
    } else if (Array.isArray(value)) value.forEach(child => label(key, child));
    else if (object(value)) for (const [name, child] of Object.entries(value)) label(name, child);
  }
  for (const [key, value] of Object.entries(item)) if (key !== "id") label(key, value);
}

export function colleagueFacetPolicy(spec: ReadSpec) {
  const entry = entries.find(({ list, item }) => list.op === spec.op || item.op === spec.op);
  if (!entry) return;
  const expected = spec.op === entry.list.op ? entry.list : entry.item;
  const { source: _source, terms: _terms, label: _label, description: _description, example: _example, ...wire } = spec;
  if (Object.keys(wire).length !== Object.keys(expected).length ||
      !Object.entries(expected).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid colleague profile selection");
  }
  const fields = projection(spec.fields);
  return {
    select: ["allowedAudiences"],
    check(data: Record<string, unknown>) {
      const rows = expected.paging === "page" ? data.value : [data];
      visible(Array.isArray(rows) && rows.length <= 10);
      for (const row of rows) {
        checkEntry(entry.name, entry.entity, row);
        checkFacetLabels(fields.project(row));
      }
    },
  };
}
