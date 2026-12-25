# Operate the connector

The connector runs on the proxy, and most of the work is the same for every server built on it. Use the [proxy guide](../proxy/operate.md) with `APP=apps/m365` for these tasks.

- [Change or stop access](../proxy/operate.md#change-access)
- [Rotate storage keys](../proxy/operate.md#rotate-storage-keys)
- [Publish and roll back](../proxy/operate.md#publish-and-roll-back)
- [Monitor](../proxy/operate.md#monitor)

This page adds what is specific to Microsoft 365.

Keep a private record of the Cloudflare account, Worker name and version, Durable Object namespace, three client IDs, key IDs and policy version. Keep secret values in a secret manager.

## Publish a version of the connector

1. Build from a reviewed checkout and compare the bindings with your record.
2. If the version changes a level's permissions, update that registration and verify consent first. Connections at that level end.
3. Deploy to all traffic and [confirm that the version is active](../proxy/operate.md#confirm-that-a-change-is-active).
4. Confirm that a new sign-in and an existing connection work.

| Upgrade from | Effect |
| --- | --- |
| Commit `843b4232` through `a1dd7692` | See [what stays and what ends](../proxy/operate.md#publish-and-roll-back) |
| A version before `843b4232`, with one application | All connections end once, and people connect again. Register the other two applications and set all three client IDs first |

Connections made before individual choices existed keep every ability in their level. Some less common requests they could make are now refused, because the connector does not recognize the address or cannot tell that a file belongs to the user. Connecting again lets the user choose more.

A version without individual choices gives each new connection its whole level. That matters if you [roll back](../proxy/operate.md#publish-and-roll-back).

## Respond to an incident

1. [Close the policy](../proxy/operate.md#change-access) and [confirm that it is active](../proxy/operate.md#confirm-that-a-change-is-active). Connections continue until then.
2. Decide which members and tenants are affected and ask their administrators to review sign-in and audit logs in Microsoft 365.
3. Remember that writes were sent to Microsoft as requested. Review changed mail, files and calendars in the affected accounts. The connector keeps no record of request content.
4. If stored state may be exposed, [replace the key](../proxy/operate.md#rotate-storage-keys) after the closed policy is active.
5. Reopen for specific members after the cause is fixed. Never reopen before the closed policy was active, because earlier connections would then continue.

## Watch for throttling

When Microsoft Graph limits requests, the client gets a tool result with status 429, and with Graph's `Retry-After` header when Graph sent one. A throttled download link instead answers 502 and is used up, so the client asks for a new one.

## Cost

Workers and Durable Objects are billed by Cloudflare usage. [Dynamic Workers](https://developers.cloudflare.com/dynamic-workers/pricing/) apply only if [JavaScript reads](../reference/programs.md) are enabled.
