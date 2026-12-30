# Sign-in and connection problems

These apply to every server built on the proxy, including Connector for M365. Messages are quoted in English.

## Sign-in pages

| Page | Likely cause | What to do |
| --- | --- | --- |
| **This request is no longer valid** | The sign-in took more than ten minutes, was already used, or was opened in another browser | Start again in the client and finish in the same browser |
| **This request is no longer valid** | The person is a member of an enrolled organization and is not invited | The operator adds their object ID to [`invited`](operate.md#invite-people) |
| **This request is no longer valid** | The client's return address does not match the one it declared | Remove the connection in the client and add it again |
| **This request is no longer valid** | A limit on sign-ins was reached | Finish or wait. See [below](#a-sign-in-does-not-start) |
| **We couldn’t verify this app** | The client's metadata address could not be read or is invalid, or its registration was made with a storage key that has been removed | Remove the connection in the client and add it again |
| **The service is unavailable** | The person is a guest, or belongs to an organization that is not enrolled | Sign in with a member account of an enrolled organization |
| **The service is unavailable** | The permissions in Microsoft's response differ from the level's | Check the consent on that level's application |
| **The service is unavailable** | Entra does not trust the Worker, or cannot be reached | Compare the federated credential of each application with the Worker's issuer and subject |

A program that asks for JSON gets `invalid_request` or `unauthorized_client` with status 400 for the first two pages, and `temporarily_unavailable` with status 503 for the third.

If Microsoft shows an error of its own that begins with `AADSTS`, look it up in [Microsoft's list of codes](https://learn.microsoft.com/en-us/entra/identity-platform/reference-error-codes).

## A sign-in does not start

Open the sign-in address as a normal page. The proxy refuses it in a frame, through `fetch()` or as a prefetch.

A [limit](reference.md#lifetimes-and-limits) can also refuse a start. The answer is status 400, and it does not name the limit. People behind one office address share a limit of 16 unfinished sign-ins. Each one ends after ten minutes at most, and stops counting there when Microsoft has identified the person.

## The client asks to sign in again

The address `/mcp` answers 401 when the access token has expired or the connection has ended. A client normally renews by itself.

A renewal that answers 503 with `temporarily_unavailable` is usually a passing failure, for example because Microsoft could not be reached. In that case the connection is still there, and the client can try again later with the same refresh token. In rare cases the failure comes after the proxy has already replaced the token, and the earlier one then no longer works. A client should send one renewal at a time and wait for its answer.

A renewal that answers 400 with `invalid_grant` has more than one possible cause. First check the request. The proxy gives the same answer when a parameter is missing, repeated or wrong, for example a `scope` other than `mcp` or a `resource` on another server. The refresh token still works after such a mistake.

If the request is right, the refresh token can no longer be used. These are the usual reasons.

- The connection was not used for 30 days, or is 90 days old.
- The person or level was [removed from the policy](operate.md#change-access).
- Microsoft asked for a new sign-in or consent, or returned other permissions at renewal.
- The client sent the same refresh token twice. This is treated as theft and [ends the connection](../security/threat-model.md#p-12).
- The operator [rolled back](operate.md#publish-and-roll-back) to a version that does not accept the stored connections.

Connect again. If connections end repeatedly in one client, check whether it stores the new refresh token after each renewal.

## Every address fails

If every address returns a server error, including `/.well-known/oauth-authorization-server`, the Durable Object probably did not start. An outage at Cloudflare can look the same, so check its status page too. The object checks its settings first and refuses to run with wrong ones.

- **A storage key is missing.** A stored record needs a key that is no longer in `BROKER_KEYS`. Put the key back and follow the [rotation steps](operate.md#rotate-storage-keys).
- **The policy is invalid.** It is not valid JSON, repeats a key, names a permission that belongs to no level or gives an organization less than the first level.
- **The client IDs are wrong.** Each level needs its own, and all must be lowercase GUIDs.
- **The Worker identity is missing.** `ENTRA_OIDC_ISSUER` and `ENTRA_OIDC_SUBJECT` are required as soon as anyone is invited.
- **`ISSUER` is not a bare HTTPS origin.** Remove a path or trailing slash.

These checks cover the form of the settings. An issuer or subject that is well formed and wrong lets the server start, and then every sign-in fails with "The service is unavailable".

If even the metadata address answers 400 with `invalid_request`, compare the host name of the request with `ISSUER`. A difference is the most common cause. A query string on that address gives the same answer.

## Read the reason

The table `broker_signals` counts by reason. [Monitor](operate.md#monitor) says how to read it.

| Reason | Meaning |
| --- | --- |
| `client` | The client's details could not be read or were invalid |
| `redirect` | The return address was not one the client declared |
| `mcp_metadata` | The client supplied invalid MCP metadata. The response may include a more specific `error.data.detail`, recorded as the reason below |
| `mcp_protocol` | Protocol metadata is missing or invalid |
| `mcp_progress` | The progress token must be a string or an integer |
| `mcp_read_only` | The client's read-only flag must be a boolean |
| `mcp_selector` | The client tried to select an account in metadata. Use the intended connection instead |
| `mcp_params` | The MCP request parameters do not match the method |
| `mcp_tool` | The requested tool is unavailable on this connection. Refresh the tool list |
| `client_request` | Another parameter was missing or wrong, or the sign-in page was opened in a frame, by `fetch()` or as a prefetch |
| `admission` | A limit on sign-ins or lookups was reached |
| `identity` | The person is not invited, is a guest, comes from an organization that is not enrolled or is not the person who started |
| `scope` | Microsoft's response did not list exactly the level's permissions |
| `worker_identity` | The Worker's own token was missing or did not match the configured issuer and subject |
| `upstream`, `timeout` | Microsoft answered with an error or not in time |
| `spent` | The approval page had expired or was already submitted |
| `cookie` | The browser did not return its cookie |
| `consent` | The approval form itself was refused |
| `callback_binding` | A return from Microsoft or a code did not match the sign-in it belongs to |
| `stale` | A token, connection or policy was no longer current |
| `code_reuse`, `refresh_reuse` | A code or refresh token was used twice, and the connection ended |
| `no_bearer` | A request to `/mcp` had no access token, or one in the wrong form. A well-formed token that has expired or is unknown counts as `stale` |
| `decrypt` | A stored record could not be opened |
| `renewed` | A Microsoft token was renewed. This one counts success |
| `backend_denied`, `backend_failure` | Used by the example. Its handler refused a call, or its API did not answer as expected |
| `guest_start`, `guest_limit`, `guest_denied`, `guest_failed` | Used by the connector's optional [JavaScript reads](../reference/programs.md). A program started, reached a limit, was refused or failed |
