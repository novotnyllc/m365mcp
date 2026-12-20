import { boundedText, parseUniqueJSON } from "@m365mcp/broker/src/body.ts";
import { GraphError, object } from "./mail.ts";

type Identity = { tid: string; oid: string; name: string; email?: string; nickname?: string };
type Dispatch = <T>(prepare: (bearer: string) => () => Promise<T>) => Promise<T>;

export const profileRoutes = [
  { version: "v1.0", method: "GET", path: "/me", operationId: "me.user.GetUser", select: "id,displayName,mail" },
  { version: "v1.0", method: "GET", path: "/organization", operationId: "organization.organization.ListOrganization", select: "id,displayName" },
] as const;

function label(value: unknown) {
  if (typeof value !== "string" || /[\p{Cc}\p{Cf}]/u.test(value)) return;
  const clean = value.normalize("NFC").trim();
  if (clean && clean.length <= 80 && /^[\p{L}\p{M}\p{N} .,&'’()_-]+$/u.test(clean)) return clean;
}

export function profileLabels(values: { name?: unknown; email?: unknown; nickname?: unknown }) {
  const name = label(values.name);
  const nickname = label(values.nickname);
  const email = values.email;
  const mailbox = typeof email === "string" && email.length <= 254 && /^[\p{L}\p{M}\p{N}._+'-]+@[\p{L}\p{N}.-]+$/u.test(email);
  return { ...(name && { name }), ...(nickname && { nickname }), ...(mailbox && { email }) };
}

function lookup(dispatch: Dispatch, route: typeof profileRoutes[number], expectedId: string) {
  const organization = route.path === "/organization";
  const url = `https://graph.microsoft.com/${route.version}${route.path}?$select=${route.select}`;
  return dispatch(bearer => {
    const request = new Request(url, {
      method: route.method, redirect: "manual", signal: AbortSignal.timeout(5000),
      headers: { Authorization: `Bearer ${bearer}`, Accept: "application/json" },
    });
    return async () => {
      try {
        const response = await fetch(request);
        if (response.status !== 200 || response.redirected ||
            response.headers.get("content-type")?.split(";")[0]?.trim().toLowerCase() !== "application/json") {
          void response.body?.cancel().catch(() => {});
          if (organization && !response.redirected && response.status === 403) return {};
          throw new GraphError("provider_error");
        }
        const data = parseUniqueJSON(await boundedText(response, 16_384));
        if (!object(data) || "error" in data || "@odata.nextLink" in data) throw new GraphError("provider_error");
        const rows = organization ? data.value : [data];
        if (!Array.isArray(rows) || rows.length !== 1 || !object(rows[0]) || rows[0].id !== expectedId) {
          throw new GraphError("provider_error");
        }
        const row = rows[0];
        return profileLabels(organization ? { nickname: row.displayName } : { name: row.displayName, email: row.mail });
      } catch {
        throw new GraphError("provider_error");
      }
    };
  });
}

export async function signInProfile(identity: Identity, dispatch: Dispatch) {
  const user = await lookup(dispatch, profileRoutes[0], identity.oid);
  const org = await lookup(dispatch, profileRoutes[1], identity.tid);
  // Only the broker's approved tenant label may substitute for a restricted organization name.
  const nickname = org.nickname ?? label(identity.nickname);
  return { name: user.name ?? label(identity.name) ?? "", ...(user.email && { email: user.email }), ...(nickname && { nickname }) };
}
