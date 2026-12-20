import { contactDeltaPath } from "./contacts-delta.ts";
import { GraphError } from "./mail.ts";

type Failure = "invalid_cursor" | "provider_error";

// The first URL is compiled from a closed descriptor and sealed references.
// Graph embeds initial query options in the token. A continuation must not
// add other options, change the endpoint, or move between cursor phases.
function link(value: unknown, first: URL, code: Failure, key: "skiptoken" | "deltatoken") {
  if (first.origin !== "https://graph.microsoft.com" || !first.pathname.endsWith("/delta") ||
      typeof value !== "string" || value.length > 8192 || /[^!-~]/.test(value)) throw new GraphError(code);
  const [base, query, extra] = value.split("?");
  const normalize = (url: string) => url.replace(/%3d/gi, "=");
  if (!base || !query || extra !== undefined ||
      ![first.pathname, contactDeltaPath(first.pathname)].some(path => normalize(base) === first.origin + normalize(path))) {
    throw new GraphError(code);
  }
  const token = /^(?:\$|%24)(skiptoken|deltatoken)=((?:[a-zA-Z0-9._~+/-]|%2[BbFf])+(?:=|%3[Dd]){0,2})$/.exec(query);
  if (token?.[1] !== key) throw new GraphError(code);
  return value;
}

export function outlookDeltaLink(value: unknown, first: URL, code: Failure) {
  return link(value, first, code, "deltatoken");
}

export function outlookNextLink(value: unknown, first: URL, code: Failure) {
  return link(value, first, code, "skiptoken");
}
