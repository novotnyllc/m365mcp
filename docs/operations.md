# Operate

Keep a private record of the Cloudflare account, Worker name and version, Durable Object namespace, three client IDs, key IDs and policy version. Keep secret values in a secret manager.

## Publish a version

Build from a reviewed checkout, upload, and compare the deployed bindings with your record before activating. Keep the previous version available for rollback. A version that changes a level's permissions needs its registration updated and consent verified first, and ends connections at that level.

The upgrade to access levels ends all earlier connections and unfinished sign-ins once, because they hold every permission. Users reconnect and choose a level. Client registrations are kept. Set all three client IDs first, and move all traffic to the new version at once, because each switch between the two formats ends every connection. Rolling back to the earlier version also ends connections and brings back tokens with every permission.

The upgrade to individual choices ends no connections. Earlier connections keep every ability in their level. Some less common requests they could make are now refused, because the connector does not recognize the address or cannot tell that a file belongs to the user. Connecting again lets the user choose more.

Stored connections now carry a format marker that earlier versions do not accept. The upgrade to it ends no connections, only unfinished sign-ins and unused download links. Rolling back to any version before the marker, including the one immediately before it, ends every connection, and users reconnect. This applies once the new version has handled its first request or alarm. Versions without individual choices then give each new connection its whole level. Move all traffic to the new version at once, because each switch back to an earlier version ends the connections again.

## Change access

| Goal | Action |
| --- | --- |
| Remove a person | Delete their object ID from `invited` and upload the policy. All their connections stop |
| Stop offering a level to a tenant | Delete that level's added permissions from `scopes`. Connections at that level and above stop. A tenant must keep all of Read-only |
| Remove a tenant | Delete its entry |
| Stop everything | Upload `{"version": "v1", "tenants": {}}` |

Removing access in the policy leaves Microsoft consent in place. A tenant administrator revokes consent in the Entra admin center.

A user can also revoke a connection from a client that supports revocation. Deleting a connection only in the client may leave it valid, so use the policy when a device or client is lost.

## A sign-in does not start

Open the sign-in address as a normal page. The connector refuses it in a frame, through `fetch()` or as a prefetch, and counts the refusal under `client_request`.

Many simultaneous starts from one network can be refused for a moment, which counts under `admission`. The table under [What it enforces](security.md#what-it-enforces) lists the limits. Retry after a short wait. When 16 sign-ins from one network are unfinished, the wait is ten minutes at most.

## A level stops working for one person

The daily `scope` total rises and that person cannot connect with some choices, while others can. They have probably consented to an extra permission on that level's application. In the Entra admin center, open the application's permissions, remove the grant for that user and leave the administrator grant in place. Then ask them to reconnect.

## Rotate storage keys

Add a new key to `BROKER_KEYS`, set it as `active` and keep the old key until stored records have been re-encrypted or have expired. Confirm existing connections still renew, then remove the old key. On suspected key exposure, close the policy first and replace the key. Connections whose records can no longer be read end. A client that used dynamic registration must register again before its next sign-in once its key is removed.

## Respond to an incident

1. Close the policy.
2. Decide which members and tenants are affected and ask their administrators to review sign-in and audit logs in Microsoft 365.
3. Remember that writes were sent to Microsoft as requested. Review changed mail, files and calendars in the affected accounts. The connector keeps no record of request content.
4. Rotate keys if stored state may be exposed.
5. Reopen for specific members after the cause is fixed.

## Monitor

The Durable Object table `broker_signals` holds daily totals for each failure reason and keeps seven days. It stores no request details. For sign-ins that fail before Microsoft, `client` means the client's details could not be read or were invalid, `redirect` means the return address was not one the client declared, and `client_request` means another parameter was missing or wrong. On the approval step, `spent` means the page had expired or was already submitted, `cookie` means the browser did not return its cookie and `consent` means the form itself was refused.

The table `broker_attempts` holds the last 500 sign-in steps for up to seven days, with the time, path, status and reason. It also lists refused `/mcp` requests. It has no client, account or token data. Read both with `cf durable-objects export`, and delete the exported file afterwards because it also contains the encrypted connection records.

The Worker template has observability off. If you enable logs, keep request paths, including `/download/` links, bodies, tokens and identifiers out of them. Watch Graph throttling responses, which arrive as status 429 with a `Retry-After` header and are passed to the client unchanged. A throttled download link instead answers 502 and is used up, so the client asks for a new one.

## Cost and capacity

One Durable Object serves an installation, so an outage of that object pauses every connection. Workers and Durable Objects are billed by Cloudflare usage. [Dynamic Workers](https://developers.cloudflare.com/dynamic-workers/pricing/) apply only if [JavaScript reads](programs.md) are enabled.
