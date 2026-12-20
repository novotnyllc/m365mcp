import type { Area, Family, Source } from "../families.ts";
import type { Resolution } from "../resolution.ts";
import { changes } from "../../../packages/graph/src/changes/excel.ts";
import { booleanFunctions } from "../../../packages/graph/src/boolean-functions.ts";
import { dateFunctions } from "../../../packages/graph/src/date-functions.ts";
import { numericFunctions } from "../../../packages/graph/src/numeric-functions.ts";
import { evidenceReads, extraChanges } from "../../../packages/graph/src/registry.ts";
import { textFunctions } from "../../../packages/graph/src/text-functions.ts";

// Request shapes stay distinct: drive addressing, item addressing, containers and parameter variants are never merged.
const locations: readonly (readonly [string, string])[] = [
  ["/drives/{drive-id}/items/{driveItem-id}/workbook", "drive by ID, item by ID"],
  ["/me/drive/items/{}/workbook", "own drive, item by ID"],
  ["/me/drive/root:/{}:/workbook", "own drive, item by path"],
  ["/users/{}/drive/items/{}/workbook", "drive of user by ID, item by ID"],
  ["/users/{}/drive/root:/{}:/workbook", "drive of user by ID, item by path"],
  ["/drive/items/{}/workbook", "unqualified drive, item by ID"],
];

// [singular, plural, methods with a matching reference request]
const collections: Record<string, readonly [string, string, string]> = {
  worksheets: ["worksheet", "worksheets", "PATCH DELETE"],
  tables: ["table", "tables", "PATCH DELETE"],
  columns: ["column", "columns", "POST PATCH DELETE"],
  rows: ["row", "rows", "POST PATCH DELETE"],
  charts: ["chart", "charts", "POST PATCH DELETE"],
  series: ["series", "series", "POST PATCH"],
  points: ["point", "points", "POST"],
  names: ["named item", "named items", "PATCH DELETE"],
  comments: ["comment", "comments", "POST"],
  replies: ["reply", "replies", "POST"],
  pivotTables: ["pivot table", "pivot tables", ""],
  operations: ["operation", "operations", ""],
  tasks: ["task", "tasks", ""],
  changes: ["task change", "task changes", ""],
  borders: ["border", "borders", ""],
};
const selectors: Record<string, string> = { "{}": "", "itemAt(index)": " by index", "item(name)": " by name" };

// [phrase, PATCH has a matching reference request]
const facets: Record<string, readonly [string, boolean]> = {
  application: ["application", false], functions: ["functions", false], worksheet: ["parent worksheet", false],
  protection: ["protection", false], sort: ["sort", false], filter: ["filter", false], axes: ["axes", false],
  task: ["task", false], comment: ["task comment", false], fill: ["fill", false],
  format: ["format", true], font: ["font", true], line: ["line", true], title: ["title", true],
  legend: ["legend", true], dataLabels: ["data labels", true], categoryAxis: ["category axis", true],
  seriesAxis: ["series axis", true], valueAxis: ["value axis", true],
  majorGridlines: ["major gridlines", true], minorGridlines: ["minor gridlines", true],
  fields: ["fields", false], icon: ["icon", false], majorgridlines: ["major gridlines (documented as majorgridlines)", false],
};

// [phrase, suffix for each accepted parameter list]
const one = { "": "" }, counted = { "": "", count: " by count" };
const functions: Record<string, readonly [string, Record<string, string>]> = {
  range: ["range", { "": "", address: " by address" }],
  usedRange: ["used range", { "": "", valuesOnly: " with values-only option" }],
  dataBodyRange: ["data body range", one], headerRowRange: ["header row range", one], totalRowRange: ["total row range", one],
  cell: ["cell", { "row,column": "" }], boundingRect: ["bounding rectangle", { anotherRange: "" }],
  intersection: ["intersection", { anotherRange: "" }], column: ["column of range", { column: "" }], row: ["row of range", { row: "" }],
  columnsAfter: ["columns after", counted], columnsBefore: ["columns before", counted],
  rowsAbove: ["rows above", counted], rowsBelow: ["rows below", counted],
  entireColumn: ["entire column", one], entireRow: ["entire row", one], lastCell: ["last cell", one],
  lastColumn: ["last column", one], lastRow: ["last row", one], visibleView: ["visible view", one],
  offsetRange: ["offset range", { "rowOffset,columnOffset": "" }], resizedRange: ["resized range", { "deltaRows,deltaColumns": "" }],
  image: ["image", { "": "", width: " with width", "width,height": " with width and height",
    "width,height,fittingMode": " with width, height and fitting mode" }],
  sessionInfoResource: ["session creation result", { key: "" }],
  tableRowOperationResult: ["table row creation result", { key: "" }],
};

// "<preceding context>/<action>": [task, where % is the preceding facet or range chain, effect]
const filters = ["BottomItems", "BottomPercent", "CellColor", "Custom", "Dynamic", "FontColor", "Icon", "TopItems", "TopPercent", "Values"];
const actions: Record<string, readonly [string, string]> = {
  "workbook/createSession": ["create session", "create session"],
  "workbook/refreshSession": ["refresh session", "refresh session"],
  "workbook/closeSession": ["close session", "close session"],
  "application/calculate": ["recalculate workbook", "recalculate"],
  "names/addFormulaLocal": ["add named item with local formula", "create"],
  "pivotTables/refreshAll": ["refresh all pivot tables", "refresh"],
  "pivot table/refresh": ["refresh pivot table", "refresh"],
  "protection/protect": ["protect worksheet", "protect"],
  "protection/unprotect": ["unprotect worksheet", "unprotect"],
  "table/clearFilters": ["clear table filters", "update filter"],
  "table/reapplyFilters": ["reapply table filters", "update filter"],
  "table/convertToRange": ["convert table to range", "convert"],
  "chart/setData": ["set chart data", "update"],
  "chart/setPosition": ["set chart position", "update"],
  "sort/apply": ["apply %", "reorder"], "sort/reapply": ["reapply %", "reorder"], "sort/clear": ["clear %", "update"],
  "filter/apply": ["apply %", "update filter"], "filter/clear": ["clear %", "update filter"],
  ...Object.fromEntries(filters.map((name): [string, readonly [string, string]] => ["filter/apply" + name + "Filter",
    ["apply " + name.replace(/(?!^)[A-Z]/g, " $&").toLowerCase() + " %", "update filter"]])),
  "fill/clear": ["clear %", "update"], "fill/setSolidColor": ["set solid color of %", "update"], "line/clear": ["clear %", "update"],
  "format/autofitColumns": ["autofit columns of %", "update"], "format/autofitRows": ["autofit rows of %", "update"],
  "range/clear": ["clear %", "clear"], "range/delete": ["delete %", "delete"], "range/insert": ["insert %", "insert"],
  "range/merge": ["merge %", "update"], "range/unmerge": ["unmerge %", "update"],
};

const referenceOnly = new Set(["borders", "fields", "icon", "autofitColumns", "autofitRows"]);
const taskNames = new Set(["task", "tasks", "changes", "comment"]);
const why = {
  drive: "request template does not name the drive owner",
  spelling: "reference request spells a segment differently from the OpenAPI operation and no equivalence is assumed",
  referenceOnly: "request segment appears only in reference requests",
  update: "range update appears only in reference requests",
  tasks: "document tasks are published only in beta",
  generated: "generated write has no matching reference request",
  method: "reference request uses POST for a function-style segment",
  comments: "stable OpenAPI lists comment creation but the stable reference has no matching page, so verify the version first",
  malformed: "request template is malformed",
};

const malformed: Record<string, readonly [string, string, string]> = {
  "GET /worksheets/{}/range(address='<address>'/entireRow": ["get range by address entire row", "worksheet", "read"],
  "GET /worksheets/{}/tables/{}/rows/itemAt(index={})range": ["get range", "worksheet > table > row by index", "read"],
  "POST /worksheets/{}/range/resizedRange(deltaRows={},": ["get range resized range", "worksheet", "read"],
  "POST /worksheets/{}/charts/": ["create chart", "worksheet", "create"],
};

function locate(row: Source) {
  if (row.path === null) return;
  for (const [prefix, location] of locations) {
    if (row.path !== prefix && !row.path.startsWith(prefix + "/")) continue;
    return { location, tail: row.path.slice(prefix.length), method: row.method ?? "" };
  }
}

function token(segment: string) {
  if (/^\{[^{}]*\}$/.test(segment)) return { name: "{}", key: "{}" };
  const match = /^([A-Za-z$]+)(?:\(([^()]*)\))?$/.exec(segment);
  const name = match?.[1];
  if (!name) return;
  const params = match[2]?.split(",").filter(Boolean).map(part => part.split("=")[0]?.trim()).join(",");
  return { name, params, key: params === undefined ? name : name + "(" + params + ")" };
}

function decide(row: Source, location: string, tail: string, method: string): Family | undefined {
  const documented = row.kind === "documentation";
  const reasons = new Set<string>();
  const target = ["workbook"];
  let subject: string[] = [];
  // kind of the last segment, its vocabulary name and the context an action would act on
  let end: { kind: "root" | "entity" | "collection" | "facet" | "function" | "final"; name: string; context: string } =
    { kind: "root", name: "workbook", context: "workbook" };
  let family: { task: string; effect: string } | undefined;
  if (location.startsWith("unqualified")) reasons.add(why.drive);

  const tokens = [];
  for (const segment of tail.split("/").slice(1)) {
    const next = token(segment);
    if (!next) return;
    tokens.push(next);
  }
  for (let index = 0; index < tokens.length; index++) {
    const current = tokens[index];
    if (!current || end.kind === "final") return;
    const { name, params, key } = current;
    if (taskNames.has(name)) reasons.add(why.tasks);
    if (referenceOnly.has(name)) reasons.add(why.referenceOnly);
    const collection = collections[name];
    if (collection && (params === undefined || documented)) {
      if (params !== undefined) {
        reasons.add(why.spelling);
        target.push(...subject, collection[0] + " (documented as " + key + ")");
        subject = [];
        end = { kind: "entity", name, context: collection[0] };
        continue;
      }
      const following = tokens[index + 1]?.key ?? "";
      let selector = selectors[following];
      if (selector === undefined && documented && following === "ItemAt(index)") {
        reasons.add(why.spelling);
        selector = " by index (documented as ItemAt)";
      }
      if (selector === undefined) {
        end = { kind: "collection", name, context: name };
        continue;
      }
      target.push(...subject, collection[0] + selector);
      subject = [];
      end = { kind: "entity", name, context: collection[0] };
      index++;
      continue;
    }
    if (end.kind === "collection") {
      const [singular, plural] = collections[end.name] ?? [];
      if (!singular || !plural) return;
      if (method === "GET" && (key === "$count" || key === "count()")) {
        family = { task: "count " + [...subject, plural].join(" ") + (key === "$count" ? " with $count" : " with count function"), effect: "read" };
      } else if (method === "POST" && key === "add") {
        family = { task: "add " + [...subject, singular].join(" "), effect: "create" };
      } else {
        const action = actions[end.context + "/" + key];
        if (method !== "POST" || !action) return;
        family = { task: action[0], effect: action[1] };
      }
      end = { kind: "final", name, context: "" };
      continue;
    }
    const facet = params === undefined ? facets[name] : undefined;
    if (facet) {
      if (facet[0].includes("documented as")) reasons.add(why.spelling);
      subject.push(facet[0]);
      end = { kind: "facet", name, context: name };
      continue;
    }
    const action = params === undefined ? actions[end.context + "/" + name] : undefined;
    if (action) {
      if (method !== "POST") return;
      family = { task: action[0].replace("%", subject.join(" ")), effect: action[1] };
      end = { kind: "final", name, context: "" };
      continue;
    }
    const exact = functions[name];
    const suffix = params === undefined ? undefined : exact?.[1][params];
    const known = functions[name.charAt(0).toLowerCase() + name.slice(1)];
    if (exact && suffix !== undefined) subject.push(exact[0] + suffix);
    else if (documented && known) {
      reasons.add(why.spelling);
      subject.push(known[0] + " (documented as " + key + ")");
    } else if (documented && end.name === "visibleView" && key === "itemAt(index)") {
      reasons.add(why.referenceOnly);
      subject.push("item by index");
    } else return;
    end = { kind: "function", name, context: "range" };
  }

  const operation = row.kind === "operation";
  const phrase = subject.join(" ");
  if (end.kind === "root" || end.kind === "facet") {
    const verb = { GET: "get", PATCH: "update", DELETE: "delete" }[method];
    if (!verb) return;
    if (operation && (method === "DELETE" || method === "PATCH" && !facets[end.name]?.[1])) reasons.add(why.generated);
    family = { task: verb + " " + (phrase || "workbook"), effect: method === "GET" ? "read" : verb };
  } else if (end.kind === "entity") {
    const verb = { GET: "get", PATCH: "update", DELETE: "delete" }[method];
    const entry = collections[end.name];
    if (!verb || !entry) return;
    if (operation && method !== "GET" && !entry[2].includes(method)) reasons.add(why.generated);
    family = { task: verb + " " + entry[0], effect: method === "GET" ? "read" : verb };
  } else if (end.kind === "collection") {
    const entry = collections[end.name];
    if (!entry) return;
    if (method === "GET") family = { task: "list " + [...subject, entry[1]].join(" "), effect: "read" };
    else if (method === "POST") {
      const posted = end.name === "comments" || end.name === "replies";
      if (operation && !entry[2].includes(method)) reasons.add(why.generated);
      if (operation && end.name === "comments" && row.version === "v1.0") reasons.add(why.comments);
      family = { task: "create " + [...subject, entry[0]].join(" "), effect: posted ? "post" : "create" };
    } else return;
  } else if (end.kind === "function") {
    if (method === "PATCH" && documented && end.name === "range") {
      reasons.add(why.update);
      family = { task: "update " + phrase, effect: "update" };
    } else {
      if (method === "POST" && documented) reasons.add(why.method);
      else if (method !== "GET") return;
      family = { task: "get " + phrase, effect: "read" };
    }
  }
  if (!family) return;
  const decision = { ...family, target: location + ": " + target.join(" > ") };
  return reasons.size ? { ...decision, status: "review", reason: [...reasons].join("; ") } : decision;
}

function group(id: string, first: readonly string[]) {
  return { id, classify(row: Source) {
    const found = locate(row);
    if (!found || !first.includes(/^\/?([A-Za-z]*)/.exec(found.tail)?.[1] ?? "")) return;
    if (/^\/functions\/./.test(found.tail) || malformed[found.method + " " + found.tail]) return;
    return decide(row, found.location, found.tail, found.method);
  } };
}

// The workbook resource page states that any function is called by POST with JSON arguments. A reference row
// for one function is accepted only with this exact identity, on the own drive with the item by ID, and only
// for a function in one of the four listed tables. Other selectors and other functions keep their own rows.
const functionPage = "v1.0:resources/workbook.md#POST /me/drive/items/{}/workbook/functions/";

// The typed shape of one listed function outside the numeric table. Each slot is the pinned argument name, the
// name the caller gives it under and its type. The arguments cumulative, noSwitch and logical of the first table,
// and calcMethod and method of the date table, are true or false. The listed text arguments are short typed text.
// Everything else is a plain number. Only days360 renames an argument, because a caller cannot pass one named method.
type Shape = { slots: readonly (readonly [wire: string, given: string, kind: string])[]; result: string };
function shape(name: string): Shape | undefined {
  const logical = booleanFunctions[name];
  const dated = dateFunctions[name];
  const written = textFunctions[name];
  if (logical) return {
    slots: logical.map(key => [key, key, ["cumulative", "noSwitch", "logical"].includes(key) ? "boolean" : "number"]),
    result: ["isEven", "isOdd", "not"].includes(name) ? "boolean" : "number",
  };
  if (dated) return {
    slots: dated.map(key => [key, name === "days360" && key === "method" ? "european" : key,
      key === "calcMethod" || key === "method" ? "boolean" : "number"]),
    result: "number",
  };
  if (written) return {
    slots: written.keys.map(key => [key, key, written.text.includes(key) ? "text" : "number"]),
    result: written.result === "text" ? "string" : written.result,
  };
  return undefined;
}

export const area: Area = { topic: "Excel", rules: [
  group("workbook", ["", "application", "functions", "operations", "createSession", "refreshSession", "closeSession",
    "sessionInfoResource", "tableRowOperationResult"]),
  group("names", ["names"]),
  group("comments", ["comments"]),
  group("tables", ["tables"]),
  group("worksheets", ["worksheets"]),
  { id: "worksheet-functions", classify(row) {
    const found = locate(row);
    const name = /^\/functions\/([A-Za-z]\w*)$/.exec(found?.tail ?? "")?.[1];
    if (!found || !name || found.method !== "POST") return;
    if (row.kind === "documentation" && (row.id !== functionPage + name || row.version !== "v1.0" ||
        row.documentation !== "workbook" || row.request !== "POST /me/drive/items/{}/workbook/functions/" + name ||
        found.location !== "own drive, item by ID" || !(numericFunctions[name] ?? shape(name)))) return;
    return { task: "evaluate worksheet function " + name, target: found.location + ": workbook > functions", effect: "calculate" };
  } },
  { id: "malformed-templates", classify(row) {
    const found = locate(row);
    const entry = found && row.kind === "documentation" ? malformed[found.method + " " + found.tail] : undefined;
    if (!found || !entry) return;
    return { task: entry[0] + " (malformed template)", target: found.location + ": workbook > " + entry[1], effect: entry[2],
      status: "review", reason: why.malformed };
  } },
] };

// Each compiled workbook read requires the Files.ReadWrite evidence of its own page.
// The private steps are the item check, a session opened with
// persistChanges false and its close call. They grant nothing on their own.
const item = "/me/drive/items/{driveItem-id}";
const steps = [
  ["GET", "", "driveitem-get", null],
  ["POST", "/workbook/createSession", "workbook-createsession", { persistChanges: false }],
  ["POST", "/workbook/closeSession", "workbook-closesession", null],
] as const;
const consumes = {
  driveId: { kind: "files.drive", from: ["files.drives.list"] },
  driveItemId: {
    kind: "files.driveItem", from: ["files.drive.root.children.list", "files.drive.item.children.list"], parents: ["driveId"],
  },
};
const session = " The read runs inside one session opened with persistChanges false on an .xlsx item bound to the" +
  " signed-in user's own business drive.";
// Only the worksheet list also accepts an item from the exact root filename lookup. The lookup is a registered Files
// read with its own Files.Read proof, and it grants nothing here beyond naming the one file to open.
const byName = "files.drive.root.byName.get";
const exactName = " The item comes from a registered listing of the drive or, for this read alone, from the registered" +
  " lookup of one exact filename in the root of that drive, whose sealed file metadata is checked again on both sides" +
  " of the session. No other workbook read accepts an item or a worksheet reached through that lookup.";
const repeat = {
  alternate: " documents the same request with its own Files.ReadWrite evidence, so the v1.0 read is the equivalent proof.",
  twin: " documents the same request on a second page with its own Files.ReadWrite evidence and the same session header.",
};
// The beta page matches the v1.0 page for work or school accounts only, so the equivalence is claimed for those alone.
const workAccountsOnly = " The equivalence covers delegated work or school accounts only. The beta page also lists" +
  " personal accounts, which the v1.0 page does not support and the read never serves, and the $top paging note exists" +
  " only on the v1.0 page where the read runs. The equivalence is limited to the single request with the same" +
  " projection and no continuation. The beta page carries only the generic OData query parameter statement and no" +
  " explicit $top detail, so multi-page equivalence and a direct beta operation are not proven, and nothing was" +
  " verified live.";

const helpers = (consumer: string, authority: string) => steps.map(([method, suffix, documentation, body]) => ({
  method, path: item + suffix, documentation, body, consumer, authority, scope: "Files.ReadWrite", version: "v1.0",
  operationId: "v1.0:api/" + documentation + ".md#" + method + " " + (item + suffix).replace("{driveItem-id}", "{}"),
}));

function candidate(tail: string, primary: string, projection: Record<string, string>, produces: string | undefined,
  detail: string, repeats: readonly (readonly ["alternate" | "twin", "v1.0" | "beta", string, string?])[],
  named = false): Resolution[] {
  const transportId = "excel." + tail + ".list";
  const path = "/me/drive/items/{}/workbook/" + tail;
  const consumer = "v1.0:api/" + primary + ".md#GET " + path;
  const workbookHelpers = helpers(consumer, transportId);
  const sources = named
    ? { ...consumes, driveItemId: { ...consumes.driveItemId, from: [...consumes.driveItemId.from, byName] } } : consumes;
  const preconditions = JSON.stringify({
    args: { driveId: "driveId", driveItemId: "driveItemId" }, ids: { "driveItem-id": "driveItemId" },
    ...(produces && { produces: { field: "id", kind: produces } }), consumes: sources, workbookHelpers,
  });
  const proof = (kind: "omission" | "alternate" | "twin", version: "v1.0" | "beta", documentation: string,
    reason: string): Resolution => ({
    sourceId: version + ":api/" + documentation + ".md#GET " + path, kind, transportId, reason, version, method: "GET", path,
    scope: "Files.ReadWrite", documentation, target: "me", effect: "read", authority: transportId,
    projection: JSON.stringify(projection), paging: "page", preconditions,
  });
  return [
    proof("omission", "v1.0", primary, "Pinned v1.0 " + primary + " documents GET /me/drive/items/{id}/workbook/" + tail +
      " with " + detail + session + (named ? exactName : "")),
    ...repeats.map(([kind, version, documentation, boundary = ""]) =>
      proof(kind, version, documentation, "Pinned " + version + " " + documentation + repeat[kind] + boundary +
        (named ? exactName : ""))),
  ];
}

// One proof per listed function, bound to its reference row on the workbook resource page. The body maps each
// pinned argument name to the value the caller gives under its slot name, which is a number of the same name for
// every numeric function. The original /drives operation row of each function keeps its own pending decision, and
// no selector other than the own drive item by ID is claimed.
function calculator(name: string, keys: readonly string[], typed?: Shape): Resolution {
  const transportId = "excel.functions." + name;
  const path = "/me/drive/items/{}/workbook/functions/" + name;
  const sourceId = functionPage + name;
  const slots = typed?.slots ?? keys.map(key => [key, key, "number"] as const);
  const renamed = slots.filter(([wire, given]) => wire !== given);
  return {
    sourceId, kind: "omission", transportId, version: "v1.0", method: "POST", path, scope: "Files.ReadWrite",
    documentation: "workbook", target: "me", effect: "read", authority: transportId,
    projection: JSON.stringify({ value: { nullable: typed?.result ?? "number" }, error: { nullable: "string" } }), paging: "single",
    preconditions: JSON.stringify({
      args: { driveId: "driveId", driveItemId: "driveItemId", ...Object.fromEntries(slots.map(([, given, kind]) => [given, kind])) },
      ids: { "driveItem-id": "driveItemId" }, consumes, body: Object.fromEntries(slots.map(([wire, given]) => [wire, given])),
      workbookHelpers: helpers(sourceId, transportId),
    }),
    reason: "Pinned v1.0 resources/workbook documents calling any workbook function by POST with its arguments in a JSON" +
      " object, and pinned v1.0 resources/excel documents the /me/drive/items/{id}/workbook/ base with Files.ReadWrite." +
      " The pinned v1.0 action for " + name + " names exactly the arguments " + keys.join(", ") + ". The call sends those " +
      (typed ? "values alone, typed as " + slots.map(([wire, , kind]) => wire + " " + kind).join(", ") + " with a " +
        typed.result + " result," + renamed.map(([wire, given]) => " with " + wire + " given by the caller as " + given + ",").join("") +
        " and with no cell, range or formula," : "numbers alone") +
      " inside one session opened with persistChanges false on an .xlsx item bound to the signed-in user's" +
      " own business drive. The /drives operation row for " + name + " stays pending, and nothing was verified live.",
  };
}

// The proof one listed typed function carries once its calculator is enrolled. It is built from the pinned tables
// alone, so a held calculator can be checked against it before enrollment.
export function typedProof(name: string): Resolution | undefined {
  const keys = [booleanFunctions, dateFunctions].find(table => Object.hasOwn(table, name))?.[name] ??
    (Object.hasOwn(textFunctions, name) ? textFunctions[name]?.keys : undefined);
  const typed = keys && shape(name);
  return keys && typed ? calculator(name, keys, typed) : undefined;
}

// A typed function gets a proof only while its calculator is carried as evidence. A listed function without one,
// such as days360 before its calculator is enrolled, keeps its row pending.
const carried = new Set(evidenceReads.map(read => read.operation.op));
export const typedProofs: readonly Resolution[] = Object.freeze(
  [booleanFunctions, dateFunctions, textFunctions]
    .flatMap(table => Object.keys(table))
    .flatMap(name => {
      const proof = carried.has("excel.functions." + name) ? typedProof(name) : undefined;
      return proof ? [proof] : [];
    }));

// A worksheet, table or range read names its worksheet or table only by a typed reference that the registered list
// read of the same workbook produced. An addressed route also takes one bounded plain A1 address. Each proof restates
// the request of its own page, and a page that documents further request lines keeps those rows pending.
const grid = {
  address: "string", rowCount: "number", columnCount: "number", cellCount: "number", rowIndex: "number", columnIndex: "number",
  values: [["cell"]], text: [["string"]], formulas: [["cell"]], numberFormat: [["cell"]],
};
const slots = {
  sheet: { base: "worksheets/{}", arg: "worksheetId", leaf: "bracedGuid", kind: "excel.worksheet", from: "excel.worksheets.list",
    named: "worksheet", addressed: false },
  cells: { base: "worksheets/{}/range(address='<address>')", arg: "worksheetId", leaf: "bracedGuid", kind: "excel.worksheet",
    from: "excel.worksheets.list", named: "worksheet", addressed: true },
  table: { base: "tables/{}", arg: "tableId", leaf: "id", kind: "excel.table", from: "excel.tables.list", named: "table",
    addressed: false },
} as const;
// The beta page matches the v1.0 page for the one request the read sends, and nothing beyond that request is claimed.
const sameRequestOnly = " The equivalence covers delegated work or school accounts only, and the read never serves" +
  " personal accounts. It is limited to the single request with the same projection and no continuation. A direct beta" +
  " operation is not proven, and nothing was verified live.";

function selection(slot: keyof typeof slots, tail: string, suffix: string, primary: string, projection: object,
  repeats: readonly (readonly ["alternate" | "twin", "v1.0" | "beta", string])[] = [],
  options: { skipSelect?: true; reference?: string } = {}): Resolution[] {
  const { base, arg, leaf, kind, from, named, addressed } = slots[slot];
  const transportId = "excel." + suffix;
  const path = "/me/drive/items/{}/workbook/" + base + tail;
  const consumer = "v1.0:api/" + primary + ".md#GET " + path;
  const reference = options.reference ?? "{id|name}";
  const preconditions = JSON.stringify({
    args: { driveId: "driveId", driveItemId: "driveItemId", [arg]: leaf, ...(addressed && { address: "a1" }) },
    ids: { "driveItem-id": "driveItemId", "id|name": arg },
    consumes: { ...consumes, [arg]: { kind, from: [from], parents: ["driveId", "driveItemId"] } },
    ...(options.skipSelect && { skipSelect: true }), workbookHelpers: helpers(consumer, transportId),
  });
  const listed = suffix.endsWith(".list");
  const proof = (decision: "omission" | "alternate" | "twin", version: "v1.0" | "beta", documentation: string,
    reason: string): Resolution => ({
    sourceId: version + ":api/" + documentation + ".md#GET " + path, kind: decision, transportId, reason, version, method: "GET",
    path, scope: "Files.ReadWrite", documentation, target: "me", effect: "read", authority: transportId,
    projection: JSON.stringify(projection), paging: listed ? "page" : "single", preconditions,
  });
  return [
    proof("omission", "v1.0", primary, "Pinned v1.0 " + primary + " documents GET /me/drive/items/{id}/workbook/" +
      base.replace("{}", reference) + tail + " with Files.ReadWrite for delegated work or school accounts and an optional" +
      " Workbook-Session-Id header. The " + named + " is named only by a typed reference from the registered " + from +
      " read of the same workbook." +
      (options.reference ? " The page spells that reference " + reference + ", and the read only ever sends a " + named + " ID." : "") +
      (addressed ? " The address is one bounded plain A1 address." : "") +
      (options.skipSelect ? " The page carries no OData query parameter statement, so no $select is sent." : "") +
      (listed ? " The list is a single request that fails on any continuation link." : "") + session +
      " Nothing was verified live."),
    ...repeats.map(([decision, version, documentation]) => proof(decision, version, documentation,
      "Pinned " + version + " " + documentation + repeat[decision] + (decision === "alternate" ? sameRequestOnly : ""))),
  ];
}

// One proof per workbook change, each naming the pinned request it sends and the pinned reads it repeats first. A
// check names its own v1.0 page, whose request is spelled with an anonymous worksheet slot and a literal address.
function change(op: string, familyEffect: string, sourceId: string, reason: string,
  checks: readonly (readonly [sourceId: string, reason: string])[]): Resolution {
  const entry = changes.find(item => item.operation.op === op);
  if (!entry || entry.preflights.length !== checks.length) throw new Error("Missing Excel change " + op);
  const route = (id: string) => id.slice(id.indexOf(" ") + 1);
  return {
    ...entry.transport, transportId: op, kind: "omission", sourceId, path: route(sourceId), familyEffect, reason,
    preflights: entry.preflights.map((read, index) => {
      const [check, why] = checks[index]!;
      return { ...read, transportId: read.id, sourceId: check, path: route(check), reason: why };
    }),
  };
}

// These proofs join the resolutions only while the matching change is registered, so the reviewed evidence and the
// registration can arrive in either order without leaving a proof for an unregistered transport.
const book = "/me/drive/items/{}/workbook";
export const changeProofs: readonly Resolution[] = Object.freeze([
  change("excel.comments.create", "post", "beta:api/workbookcomment-post-comments.md#POST " + book + "/comments",
    "Pinned beta workbookcomment-post-comments documents this item ID request with Files.ReadWrite for delegated work or school" +
    " accounts only. The stable reference has no page for it. The body is one plain text comment on one cell of one" +
    " worksheet, the file metadata is checked on both sides of the lookups, and no pinned request removes a comment" +
    " afterwards. Nothing was verified live.",
    [["v1.0:api/worksheet-get.md#GET " + book + "/worksheets/{}",
      "Read the selected worksheet by its typed reference and require the same ID and a visible sheet before posting."],
    ["v1.0:api/range-get.md#GET " + book + "/worksheets/{}/range(address='<address>')",
      "Read only the address and size of the one addressed cell and require a single cell on that sheet before posting." +
      " No cell content is read."]]),
  change("excel.worksheets.add", "create", "v1.0:api/worksheetcollection-add.md#POST " + book + "/worksheets/add",
    "Pinned v1.0 worksheetcollection-add documents this item ID request with Files.ReadWrite. The body carries one new" +
    " worksheet name, the file metadata is checked on both sides of the lookup and no existing worksheet is addressed." +
    " Nothing was verified live.",
    [["v1.0:api/workbook-list-worksheets.md#GET " + book + "/worksheets",
      "List the worksheets in one page of at most 32 with no continuation and require the new name to be unused before" +
      " adding it."]]),
]);

// Not proven here and still pending: v1.0 workbook-list-tables, whose page offers Files.Read only, beta
// workbook-list-tables, which has no proven page of its own name on v1.0, the beta second pages worksheet-list,
// nameditem-list, table-list on the worksheet route, chart-list, tablecolumn-list, tablerow-list and
// rangeformat-list-borders, the beta used range, header row, data body and total row pages, whose requests spell the
// last segment differently, every request line that reaches a table through a worksheet, a table column or a named
// item, every comments page, every worksheet function outside the four listed tables, every listed typed function
// whose calculator is not carried as evidence and every row addressed through /drives.
export const resolutions: readonly Resolution[] = Object.freeze([
  ...candidate("worksheets", "workbook-list-worksheets", { id: "bracedGuid", name: "string", position: "number", visibility: "string" },
    "excel.worksheet", "Files.ReadWrite and an optional Workbook-Session-Id header.",
    [["alternate", "beta", "workbook-list-worksheets"], ["twin", "v1.0", "worksheet-list"]], true),
  ...candidate("tables", "table-list", { id: "id", name: "string", showHeaders: "boolean", showTotals: "boolean", style: "string" },
    "excel.table", "Files.ReadWrite only, an optional Workbook-Session-Id header and no personal-account support.",
    [["alternate", "beta", "table-list", workAccountsOnly]]),
  ...candidate("names", "workbook-list-names", { name: "string", type: "string", scope: "string", visible: "boolean" },
    undefined, "Files.ReadWrite and an optional Workbook-Session-Id header.",
    [["alternate", "beta", "workbook-list-names"], ["twin", "v1.0", "nameditem-list"]]),
  ...Object.entries(numericFunctions).map(([name, keys]) => calculator(name, keys)),
  ...selection("sheet", "", "worksheet.get", "worksheet-get",
    { id: "bracedGuid", name: "string", position: "number", visibility: "string" }, [["alternate", "beta", "worksheet-get"]]),
  ...selection("sheet", "/tables", "worksheet.tables.list", "worksheet-list-tables",
    { name: "string", showHeaders: "boolean", showTotals: "boolean", style: "string" },
    [["alternate", "beta", "worksheet-list-tables"], ["twin", "v1.0", "table-list"]]),
  ...selection("sheet", "/charts", "worksheet.charts.list", "worksheet-list-charts",
    { name: "string", height: "number", width: "number", left: "number", top: "number" },
    [["alternate", "beta", "worksheet-list-charts"], ["twin", "v1.0", "chart-list"]]),
  ...selection("sheet", "/pivotTables", "worksheet.pivotTables.list", "workbookworksheet-list-pivottables", { name: "string" },
    [["alternate", "beta", "workbookworksheet-list-pivottables"]], { reference: "{id}" }),
  ...selection("sheet", "/protection", "worksheet.protection.get", "worksheetprotection-get", { protected: "boolean" },
    [["alternate", "beta", "worksheetprotection-get"]]),
  ...selection("sheet", "/usedRange", "worksheet.usedRange.get", "worksheet-usedrange", grid, [], { skipSelect: true }),
  ...selection("cells", "", "worksheet.range.get", "range-get", grid, [["alternate", "beta", "range-get"]]),
  ...selection("cells", "/format", "range.format.get", "rangeformat-get", {
    columnWidth: { nullable: "number" }, rowHeight: { nullable: "number" }, horizontalAlignment: { nullable: "string" },
    verticalAlignment: { nullable: "string" }, wrapText: { nullable: "boolean" },
  }, [["alternate", "beta", "rangeformat-get"]]),
  ...selection("cells", "/format/font", "range.font.get", "rangefont-get", {
    bold: { nullable: "boolean" }, color: { nullable: "string" }, italic: { nullable: "boolean" }, name: { nullable: "string" },
    size: { nullable: "number" }, underline: { nullable: "string" },
  }, [["alternate", "beta", "rangefont-get"]]),
  ...selection("cells", "/format/fill", "range.fill.get", "rangefill-get", { color: { nullable: "string" } },
    [["alternate", "beta", "rangefill-get"]]),
  ...selection("cells", "/format/borders", "range.borders.list", "rangeborder-list",
    { sideIndex: "string", color: { nullable: "string" }, style: { nullable: "string" }, weight: { nullable: "string" } },
    [["alternate", "beta", "rangeborder-list"], ["twin", "v1.0", "rangeformat-list-borders"]]),
  ...selection("table", "", "table.get", "table-get",
    { id: "id", name: "string", showHeaders: "boolean", showTotals: "boolean", style: "string" }, [["alternate", "beta", "table-get"]]),
  ...selection("table", "/columns", "table.columns.list", "table-list-columns", { index: "number", name: "string" },
    [["alternate", "beta", "table-list-columns"], ["twin", "v1.0", "tablecolumn-list"]]),
  ...selection("table", "/rows", "table.rows.list", "table-list-rows", { index: "number", values: [["cell"]] },
    [["alternate", "beta", "table-list-rows"], ["twin", "v1.0", "tablerow-list"]]),
  ...selection("table", "/range", "table.range.get", "table-range", grid, [["alternate", "beta", "table-range"]], { skipSelect: true }),
  ...selection("table", "/headerRowRange", "table.headerRowRange.get", "table-headerrowrange", grid, [], { skipSelect: true }),
  ...selection("table", "/dataBodyRange", "table.dataBodyRange.get", "table-databodyrange", grid, [], { skipSelect: true }),
  ...selection("table", "/totalRowRange", "table.totalRowRange.get", "table-totalrowrange", grid, [], { skipSelect: true }),
  ...selection("table", "/sort", "table.sort.get", "tablesort-get", { matchCase: "boolean", method: "string" },
    [["alternate", "beta", "tablesort-get"]]),
  ...typedProofs,
  ...changeProofs.filter(proof => proof.kind !== "excluded" && extraChanges.some(change => change.operation.op === proof.transportId)),
]);
