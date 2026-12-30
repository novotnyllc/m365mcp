# Operate the connector

The connector runs on the proxy, and most of the work is the same for every server built on it. Use the [proxy guide](../proxy/operate.md) with `APP=apps/m365` for these tasks.

- [Change or stop access](../proxy/operate.md#change-access)
- [Rotate storage keys](../proxy/operate.md#rotate-storage-keys)
- [Publish and roll back](../proxy/operate.md#publish-and-roll-back)
- [Monitor](../proxy/operate.md#monitor)

This page adds what is specific to Microsoft 365.

Keep a private record of the Cloudflare account, Worker name and version, Durable Object namespace, three client IDs, key IDs and policy version. Keep secret values in a secret manager.

## Upgrade invitations

**Before upgrading**, check whether any organization relies on a `scopes` list to prevent writes. The connector ignores legacy lists and offers every choice to invited members at their next sign-in. Check Microsoft consent and user consent settings with each administrator first. If an organization requires restrictions that Microsoft does not enforce, remove it from the invitation list before upgrading.

Existing connections keep their choices during the upgrade. [Reconnect](connect.md#change-or-remove-access) to add editing or sending. Use the [new invitation format](open.md#invite-people) on the next policy edit.

**Before rolling back**, restore the earlier format with its scope lists. The earlier build ends any connection whose level those lists exclude. For example, restoring a Read-only list ends new Standard and Elevated connections even when the storage format stays the same.

## Publish a version of the connector

1. Build from a reviewed checkout and compare the bindings with your record.
2. If the version changes a level's permissions, update that registration and verify consent first. Connections at that level end.
3. Deploy to all traffic and [confirm that the version is active](../proxy/operate.md#confirm-that-a-change-is-active).
4. Confirm that a new sign-in and an existing connection work.

| Upgrade from | Effect |
| --- | --- |
| Commit `843b4232` or later | See [what stays and what ends](../proxy/operate.md#publish-and-roll-back) |
| A version before `843b4232`, with one application | All connections end once, and people connect again. [Prepare the new applications](#upgrade-from-one-application) before you deploy |

Connections made before individual choices existed keep every ability in their level. Some less common requests they could make are now refused, because the connector does not recognize the address or cannot tell that a file belongs to the user. Connecting again lets the user choose more.

The current version also refuses more spellings of a [subscription change](permissions.md#subscription-changes-are-blocked-at-every-level), and JSON bodies with a property named `subscriptions`. A client that worked with such an item needs its ID, or has to upload a JSON file as text.

A version without individual choices gives each new connection its whole level. That matters if you [roll back](../proxy/operate.md#publish-and-roll-back).

### Upgrade from one application

Everyone has to connect again after this upgrade, and every sign-in starts with the new Read-only application. Finish these steps while the earlier version is still running.

1. [Register](setup.md#create-the-three-registrations) the Read-only and Standard applications. The existing application becomes Elevated and keeps its name and client ID.
2. [Attach the Worker identity](open.md#attach-the-worker-identity) to both new applications. The Worker stays the same, so use the issuer and subject it already has. Run `--verify-registration` for all three applications.
3. In each tenant, [grant consent](open.md#grant-consent) for Read-only and for each additional level the administrator approves. [Verify each consent](open.md#verify-in-each-tenant).
4. Check the [invitation list](open.md#invite-people) for each tenant.
5. Set all three client IDs and deploy.

These steps have not been tested on a deployed Worker.

## Respond to an incident

1. If someone else may have deployed code, first [restore a reviewed version](#after-an-unauthorized-deployment). Code from an attacker can ignore the policy.
2. [Close the policy](../proxy/operate.md#change-access) and [confirm that it is active](../proxy/operate.md#confirm-that-a-change-is-active). Connections continue until then.
3. Decide which members and tenants are affected and ask their administrators to review sign-in and audit logs in Microsoft 365.
4. Remember that writes were sent to Microsoft as requested. Review changed mail, files and calendars in the affected accounts. The connector keeps no record of request content.
5. If stored state may be exposed, [replace the key](../proxy/operate.md#rotate-storage-keys) after the closed policy is active.
6. Reopen for specific members after the cause is fixed. Never reopen before the closed policy was active, because earlier connections would then continue.

### After an unauthorized deployment

Do this before you rely on the policy, replace a key or reopen access.

1. Stop the unauthorized access to the Cloudflare account. Revoke the API tokens involved, and remove or secure the accounts that were used.
2. On a machine you trust, build from a reviewed checkout. Compare your private configuration with your record, then deploy it.

    ```sh
    npx wrangler deploy --config "$APP/private/wrangler.jsonc" --durable-objects-code-update-mode immediate
    ```

    The last option tells Cloudflare to [restart an active Durable Object on the new code at once](https://developers.cloudflare.com/durable-objects/deployments/durable-objects-code-updates/). By default it can keep running the earlier code for up to five minutes.

3. Check with `npx wrangler deployments status --config "$APP/private/wrangler.jsonc"` that the version you just deployed has all the traffic. The exported database is no proof at this point, because the attacker's code could write to it.
4. Continue with step 2 of the [incident steps](#respond-to-an-incident). A deployment keeps the existing secrets, so upload the closed policy even if you closed it before.
5. Treat the storage keys and all stored Microsoft tokens as exposed. When the closed policy is active, replace the key and ask each tenant's administrator to revoke sessions, as the [threat model](../security/threat-model.md#x-01) describes.

This procedure has not been tested on a deployed Worker.

## Watch for throttling

When Microsoft Graph limits requests, the client gets a tool result with status 429, and with Graph's `Retry-After` header when Graph sent one. A throttled download link instead answers 502 and is used up, so the client asks for a new one.

## Cost

Workers and Durable Objects are billed by Cloudflare usage. [Dynamic Workers](https://developers.cloudflare.com/dynamic-workers/pricing/) apply only if [JavaScript reads](../reference/programs.md) are enabled.
