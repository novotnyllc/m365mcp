import { operationFor, revision } from "./catalog.ts";
import { z } from "zod";
import type { Config, Preset } from "./config.ts";
import { InvalidScope } from "./store/types.ts";
import { digest } from "./crypto/tokens.ts";

const cell = z.strictObject({
  description: z.string().trim().min(1),
  tools: z.array(z.string().regex(/^[a-zA-Z0-9_.-]+$/)).min(1),
  scopes: z.array(z.string().min(1)),
});
export const permissionGroups = z.strictObject({
  readPreset: z.string().min(1),
  writePreset: z.string().min(1),
  writeCapableReadScopes: z.array(z.string().min(1)).optional(),
  supersedes: z.record(z.string(), z.string()),
  groups: z
    .array(
      z.strictObject({
        id: z.string().regex(/^[a-zA-Z0-9_-]+$/),
        label: z.string().trim().min(1),
        section: z.string().trim().min(1).optional(),
        read: cell.optional(),
        write: cell.optional(),
        requiresAll: z.literal(true).optional(),
      }),
    )
    .min(1),
});
type Catalog = z.infer<typeof permissionGroups>;
type Listeners = Map<string, string[]>;

export function validCatalog(catalog: Catalog, presets: Preset[], lock: string[]) {
  const { readPreset, writePreset, groups, supersedes } = catalog;
  if (
    readPreset === writePreset ||
    ![readPreset, writePreset].every((name) => presets.some((p) => p.name === name))
  )
    return false;
  const ids = new Set<string>(),
    tools = new Set<string>();
  for (const group of groups) {
    if (ids.has(group.id) || (!group.read && !group.write) || (group.requiresAll && group !== groups.at(-1)))
      return false;
    if (!group.requiresAll && !(group.read ?? group.write)?.scopes.length) return false;
    ids.add(group.id);
    for (const cell of [group.read, group.write]) {
      if (!cell) continue;
      if (new Set(cell.scopes).size !== cell.scopes.length || !cell.scopes.every((s) => lock.includes(s)))
        return false;
      for (const tool of cell.tools) {
        if (tools.has(tool)) return false;
        tools.add(tool);
      }
    }
  }
  if (catalog.writeCapableReadScopes?.some((s) => !groups.some((group) => group.read?.scopes.includes(s))))
    return false;
  return Object.entries(supersedes).every(
    ([high, low]) => lock.includes(high) && lock.includes(low) && !Object.hasOwn(supersedes, low),
  );
}

// The version and choices fit in the existing authenticated preset field. A change
// to the catalog, listener configuration or discovered scope sets invalidates it.
function priorPolicy(c: Config, listeners: Listeners) {
  const routes = c.PRESETS.map((p) => [
    p.name,
    p.origin,
    p.tools?.toSorted(),
    listeners.get(p.name)?.toSorted(),
  ]);
  const policy = [
    c.PUBLIC_BASE_URL,
    c.ENTRA_CLIENT_ID,
    c.ALLOW_GUESTS,
    c.ABSOLUTE_GRANT_TTL_S,
    c.PERMISSION_GROUPS,
    routes,
    c.ALLOWED_SCOPES.toSorted(),
  ];
  return "p1." + digest(JSON.stringify(policy));
}

// A fixed sunset cannot slide on restart or redeployment. Expired grants
// still fail their own earlier idle and absolute expiry checks.
export const legacyUntil = Date.parse("2027-03-16T00:00:00Z") / 1000;

export function policyVersion(c: Config, listeners: Listeners) {
  const prior = priorPolicy(c, listeners);
  return c.M365_LISTENER_DIGEST ? "p2." + digest(JSON.stringify([prior, revision])) : prior;
}

// A catalog fingerprint lets the operator decode a grant without the runtime
// configuration. Never interpret indices against a different catalog.
function selectionPrefix(c: Config, listeners: Listeners, legacy = false) {
  const layout = c.PERMISSION_GROUPS ? "g." + digest(JSON.stringify(c.PERMISSION_GROUPS)) : "p";
  return (legacy ? priorPolicy(c, listeners) : policyVersion(c, listeners)) + "." + layout + ".";
}

export function describeSelection(preset: string, catalog?: Catalog) {
  const named = /^p1\.[\w-]{64}\.p\.([\s\S]+)$/.exec(preset);
  if (named) return { preset: named[1] };
  const grouped = /^p[12]\.[\w-]{64}\.g\.([\w-]{64})\.([nrw]+)$/.exec(preset);
  if (!grouped) return { preset };
  const vector = grouped[2]!;
  if (!catalog || grouped[1] !== digest(JSON.stringify(catalog)) || vector.length !== catalog.groups.length)
    return { preset, catalogRequired: true };
  const permissions = catalog.groups.flatMap(({ id, label, read }, i) => {
    if (vector[i] === "n") return [];
    return [{ id, label, access: vector[i] === "r" ? "read" : read ? "read and write" : "allow" }];
  });
  return { permissions };
}

export function parseScope(value: string | null, supported: string[]) {
  if (value === null) return;
  const tokens = value.split(" ");
  if (new Set(tokens).size !== tokens.length || tokens.some((s) => !supported.includes(s)))
    throw new InvalidScope();
  return tokens;
}

// The policy digest commits to the sorted scope vocabulary. Keep only membership
// bits in the sealed state even when a client asks for dozens of Graph scopes.
export function scopeMask(requested: string[] | undefined, supported: string[]) {
  if (!requested || requested.length === supported.length) return;
  return supported
    .toSorted()
    .map((s) => (requested.includes(s) ? "1" : "0"))
    .join("");
}

function effectiveScopes(catalog: Catalog, selected: Set<string>) {
  for (const [high, low] of Object.entries(catalog.supersedes)) if (selected.has(high)) selected.delete(low);
  return [...selected].sort();
}

export function choices(c: Config, listeners: Listeners, mask?: string) {
  const catalog = c.PERMISSION_GROUPS;
  const supported = [...new Set([...listeners.values()].flat())].sort();
  const requested = mask ? new Set(supported.filter((_, i) => mask[i] === "1")) : undefined;
  const covered = new Set<string>();
  function fits(scopes: string[]) {
    if (requested && !scopes.every((s) => requested.has(s))) return false;
    for (const scope of scopes) covered.add(scope);
    return true;
  }
  const presets = catalog ? c.PRESETS : c.PRESETS.filter((p) => fits(listeners.get(p.name)!));
  // validCatalog puts the cross-service group last. Build its prerequisites
  // from tiers the user can actually select, even when areas share scopes.
  const offered: { read: boolean; write: boolean }[] = [];
  const groups = catalog?.groups.flatMap((group, i, all) => {
    const compact = !!c.M365_LISTENER_DIGEST;
    function available(level: "r" | "w") {
      const tools = group[level === "r" ? "read" : "write"]?.tools ?? [];
      if (compact && !tools.some((name) => operationFor(tools, name))) return false;
      if (!requested) return true;
      const vector = all
        .map((other, j) => {
          if (i === j) return level;
          if (!group.requiresAll) return "n";
          const tiers = offered[j]!;
          if (level === "r") {
            if (!other.read) return "n";
            return tiers.read ? "r" : tiers.write ? "w" : "n";
          }
          return tiers.write ? "w" : tiers.read ? "r" : "n";
        })
        .join("");
      const access = expand(c, vector);
      return !!access && fits(access.scopes);
    }
    let read = group.read && available("r") ? group.read.description : undefined;
    let write = group.write && available("w") ? group.write.description : undefined;
    if (compact) {
      if (read && (group.id === "recordings" || group.id === "transcripts"))
        read = "View metadata only. The recording and transcript contents are excluded.";
      if (read && group.id === "teams")
        read = "View teams, members and channels. Channel file locations require additional file, site or group access.";
      if (read && group.id === "meetings")
        read =
          "View meeting metadata by ID and webinar details. No lookup by meeting link or access to passcodes.";
      if (read && group.id === "shared-calendars")
        read =
          "View calendars and events in your own and shared calendars. Meeting-time suggestions are excluded.";
      if (read && (group.id === "notes" || group.id === "site-notes"))
        read = "List OneNote notebooks, sections and page metadata. Page contents are excluded.";
      if (read && group.id === "advanced") read = "View subscription IDs and expiration times only.";
      if (read && group.id === "mail")
        read = "View messages and folders in your mailbox. Attachments are excluded.";
      if (read && group.id === "shared-mail")
        read = "View messages and folders in your own and shared mailboxes. Attachments are excluded.";
      if (write)
        write =
          group.id === "send"
            ? "Send plain text to one recipient from your mailbox immediately."
            : group.id === "calendars"
              ? "Create a personal calendar immediately."
              : "Create a To Do list immediately.";
    }
    offered.push({ read: !!read, write: !!write });
    if (!read && !write) return [];
    if (write && !read && group.read) write = group.read.description + " " + write;
    const base = group.read?.scopes ?? [];
    const readScopes = read ? effectiveScopes(catalog, new Set(base)) : [];
    const readRequiresWrite = readScopes.filter((s) => catalog.writeCapableReadScopes?.includes(s));
    // A write tier may replace a narrower scope, or retain it alongside others.
    const writeScopes = write ? effectiveScopes(catalog, new Set([...base, ...group.write!.scopes])) : [];
    return [
      {
        id: group.id,
        label: compact && group.requiresAll ? "Subscription IDs and expiration times" : group.label,
        section: compact && group.requiresAll ? "Subscription metadata" : group.section,
        requiresAll: group.requiresAll,
        ...(write && !read && group.read && { writeIncludesRead: true as const }),
        ...(read && { read, readScopes }),
        ...(readRequiresWrite.length && { readRequiresWrite }),
        ...(write && { write, writeScopes }),
      },
    ];
  });
  if (requested && (c.M365_LISTENER_DIGEST ? !covered.size : covered.size !== requested.size))
    throw new InvalidScope();
  return { presets, groups, requested };
}

export function selection(c: Config, listeners: Listeners, form: URLSearchParams, mask?: string) {
  const { presets, groups, requested } = choices(c, listeners, mask);
  const prefix = selectionPrefix(c, listeners);
  if (!groups) {
    const name = form.get("preset");
    return form.size === 3 && presets.some((p) => p.name === name) ? prefix + name : undefined;
  }
  // The form parser has already rejected duplicate keys.
  if (form.size !== groups.length + 2 || !form.has("csrf") || !form.has("decision")) return;
  const levels = new Map<string, string>();
  for (const group of groups) {
    const level = form.get("access." + group.id);
    if (level !== "none" && level !== "read" && level !== "write") return;
    if (level !== "none" && !group[level]) return;
    levels.set(group.id, level[0]!);
  }
  const vector = c.PERMISSION_GROUPS!.groups.map((group) => levels.get(group.id) ?? "n").join("");
  const resolved = expand(c, vector);
  if (!resolved || (requested && !resolved.scopes.every((scope) => requested.has(scope)))) return;
  return prefix + vector;
}

export function resolveSelection(c: Config, listeners: Listeners, preset: string) {
  const legacy = !!c.M365_LISTENER_DIGEST && preset.startsWith("p1.");
  if (legacy && Date.now() >= legacyUntil * 1000) return;
  const prefix = selectionPrefix(c, listeners, legacy);
  if (!preset.startsWith(prefix)) return;
  const name = preset.slice(prefix.length);
  if (c.PERMISSION_GROUPS) {
    // Legacy named writes cannot enforce the compact request and effect ledger.
    if (legacy && name.includes("w")) return;
    const resolved = expand(c, name);
    if (!resolved || !c.M365_LISTENER_DIGEST) return resolved;
    for (const [index, group] of c.PERMISSION_GROUPS.groups.entries()) {
      if (legacy || name[index] === "n") continue;
      const tools = (name[index] === "w" ? group.write : group.read)?.tools ?? [];
      if (!tools.some((t) => operationFor(tools, t))) return;
    }
    // The Teams tier alone does not authorize reading a channel's drive item.
    const { scopes } = resolved;
    resolved.tools = resolved.tools.filter((name) => {
      if (name === "get-channel-files-folder")
        return scopes.some((scope) => [
          "Files.Read.All", "Files.ReadWrite", "Sites.Read.All", "Sites.ReadWrite.All", "Group.Read.All", "Group.ReadWrite.All",
        ].includes(scope));
      if (name === "send-mail") return scopes.includes("Mail.Send");
      if (name === "create-calendar") return scopes.includes("Calendars.ReadWrite");
      if (name === "create-todo-task-list") return scopes.includes("Tasks.ReadWrite");
      return true;
    });
    return resolved;
  }
  const listener = c.PRESETS.find((p) => p.name === name);
  const scopes = listeners.get(name);
  if (listener && scopes) return { listener, scopes, tools: listener.tools };
}

export function verifyListeners(c: Config, listeners: Listeners) {
  const catalog = c.PERMISSION_GROUPS;
  if (!catalog) return;
  if (c.M365_LISTENER_DIGEST) {
    for (const group of catalog.groups)
      for (const level of ["read", "write"] as const) {
        for (const name of group[level]?.tools ?? []) {
          const op = operationFor([name], name);
          if (op && (op.area !== group.id || (op.effect === "read") !== (level === "read")))
            throw new Error("Mismatched operation policy");
        }
      }
  }
  for (const writable of [false, true]) {
    // A standalone catalog with fixed scopes may expose only one route.
    if (c.ENTRA_SCOPES && !catalog.groups.some((g) => (writable ? g.write : g.read))) continue;
    const name = writable ? catalog.writePreset : catalog.readPreset;
    const vector = catalog.groups.map((g) => (writable && g.write ? "w" : g.read ? "r" : "n")).join("");
    const expected = expand(c, vector);
    const actual = listeners.get(name);
    if (
      !expected ||
      expected.listener.name !== name ||
      !actual ||
      (!c.ENTRA_SCOPES &&
        (actual.length !== expected.scopes.length || !expected.scopes.every((s) => actual.includes(s))))
    )
      throw new Error("Permission catalog does not match listener metadata");
  }
}

function expand(c: Config, vector: string) {
  const catalog = c.PERMISSION_GROUPS!;
  if (vector.length !== catalog.groups.length || !/^[nrw]+$/.test(vector)) return;
  const listener = c.PRESETS.find(
    (p) => p.name === (vector.includes("w") ? catalog.writePreset : catalog.readPreset),
  );
  if (!listener) return;
  const selected = new Set<string>();
  const tools: string[] = [];
  for (const [i, group] of catalog.groups.entries()) {
    const level = vector[i];
    if (level === "n") continue;
    if (level === "r" ? !group.read : !group.write) return;
    if (
      group.requiresAll &&
      !catalog.groups.every((other, j) => {
        if (i === j) return true;
        if (level === "r") return !other.read || vector[j] !== "n";
        return vector[j] === (other.write ? "w" : "r");
      })
    )
      return;
    for (const cell of [group.read, level === "w" && group.write]) {
      if (!cell) continue;
      tools.push(...cell.tools);
      for (const scope of cell.scopes) selected.add(scope);
    }
  }
  if (!tools.length || (listener.tools && tools.some((t) => !listener.tools!.includes(t)))) return;
  const scopes = effectiveScopes(catalog, selected);
  if (!scopes.length || scopes.some((s) => !c.ALLOWED_SCOPES.includes(s))) return;
  return { listener, scopes, tools };
}
