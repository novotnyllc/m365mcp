# Operate the proxy

This page covers any server built on the proxy, from its first deployment to daily running. Connector for M365 is run the same way, and its own guide adds [what is specific to Microsoft 365](../m365/operations.md).

The commands run from the repository root. They use `APP` for the folder of your server.

```sh
APP=apps/orders
```

## Keep settings out of Git

Use a private copy of the Wrangler configuration for real identifiers. Git ignores every folder named `private`.

```sh
mkdir -p "$APP/private"
sed 's#"src/index.ts"#"../src/index.ts"#' "$APP/wrangler.jsonc" > "$APP/private/wrangler.jsonc"
```

Edit the name and variables in the copy. Leave `ENTRA_OIDC_ISSUER` and `ENTRA_OIDC_SUBJECT` out until the first deployment reports them.

## Create the secrets

The proxy needs two secrets. `BROKER_KEYS` encrypts stored record bodies, including Microsoft credentials, and dynamic registrations. Other columns, such as times and digests of tokens, stay readable. The encryption also protects the list of tokens that work, so a [changed token row is refused](../security/threat-model.md#p-20). `BROKER_POLICY` is your list of who may connect. The proxy also requires a valid Microsoft sign-in as a member. Start with a random key and a policy that invites nobody.

```sh
(umask 077
node -p 'JSON.stringify({active: "k1", keys: {k1: crypto.randomBytes(32).toString("base64url")}})' > "$APP/private/keys.json"
echo '{"version": "v1", "tenants": {}}' > "$APP/private/policy.json")
```

Save the keys in a secret manager. Each key is 32 random bytes in base64url form. `active` names the one that encrypts new records.

## Deploy with nobody invited

```sh
npx wrangler deploy --config "$APP/private/wrangler.jsonc"
npx wrangler secret put BROKER_KEYS --config "$APP/private/wrangler.jsonc" < "$APP/private/keys.json"
npx wrangler secret put BROKER_POLICY --config "$APP/private/wrangler.jsonc" < "$APP/private/policy.json"
```

Delete `keys.json` when the key is in your secret manager.

The first command prints the Worker's OIDC issuer and subject. The issuer is `https://oidc.cloudflare.com/accounts/<account-id>` and the subject is `worker:<worker-id>`. Compare the account with your own. Cloudflare describes [how to find both again](https://developers.cloudflare.com/workers/configuration/federated-credentials/oidc-identity/).

Add them to `vars` as `ENTRA_OIDC_ISSUER` and `ENTRA_OIDC_SUBJECT` and run the deploy command again. Then make each Entra application trust that identity.

## Invite people

For **Connector for M365**, use the [M365 invitation format](../m365/open.md#invite-people) without `scopes`, then upload it as shown below. The scope controls in this section apply to servers that use the default proxy policy. The default policy lists the organizations and people who may connect and the permissions each organization allows.

```json
{
  "version": "v1",
  "tenants": {
    "11111111-1111-4111-8111-111111111111": {
      "label": "Example Organization",
      "invited": ["22222222-2222-4222-8222-222222222222"],
      "scopes": ["Orders.Read"]
    }
  }
}
```

| Field | Meaning |
| --- | --- |
| `version` | Any text you choose, to tell policies apart. It cannot be empty |
| Key under `tenants` | The organization's tenant ID, in lowercase |
| `label` | Optional. The organization name shown at sign-in, up to 128 characters on one line, and not blank |
| `invited` | Object IDs of members who may connect, in lowercase and each once. Guests are refused |
| `scopes` | The permissions this organization allows, by short name and each once. Leave out `openid`, `profile`, `offline_access` and `email` |

A level is offered when `scopes` contains all of its permissions. Every organization needs at least those of the first level. A permission that belongs to no level is an error, and the server [does not start](troubleshooting.md#every-address-fails).

Edit `policy.json` and upload it. This deploys a new version of the Worker. [Confirm that it is active](#confirm-that-a-change-is-active) before you rely on it.

```sh
npx wrangler secret put BROKER_POLICY --config "$APP/private/wrangler.jsonc" < "$APP/private/policy.json"
```

## Change access

Edit the policy and upload it. The change applies when the Durable Object starts on the new version, before it answers any request there. Until then the earlier policy is in force and nothing has ended, so [confirm that the change is active](#confirm-that-a-change-is-active).

| Goal | Action |
| --- | --- |
| Remove a person | Delete their object ID from `invited`. All their connections end |
| Stop offering a level (default proxy policy only) | Delete that level's added permissions from `scopes`. Connections at levels that need them end |
| Remove an organization | Delete its entry |
| Stop everything | Upload `{"version": "v1", "tenants": {}}` |

Any change to the policy also ends unfinished sign-ins and unused download links. Restoring a person or level later does not bring back the connections that ended. If you restore it before the restriction was active, those connections were never ended and continue.

Removing access in the policy leaves Microsoft consent in place. A tenant administrator can [revoke it](https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/manage-application-permissions).

A client that supports revocation can end its own connection. Deleting a connection only in the client may leave it valid, so use the policy when a device or client is lost.

## Confirm that a change is active

Cloudflare releases new versions [gradually across its network](https://developers.cloudflare.com/durable-objects/platform/known-issues/#code-updates). An active Durable Object can run the earlier version for a while, and can skip a version that is replaced quickly. Wait for proof before the next step of any procedure on this page.

1. Check that the new version has all the traffic.

    ```sh
    npx wrangler deployments status --config "$APP/private/wrangler.jsonc"
    ```

2. Open `ISSUER/.well-known/oauth-authorization-server` and get a successful answer. This starts the object if it was idle. The answer does not say which version gave it.
3. [Export the database](#monitor) and look at the columns that are not encrypted.

    ```sh
    sqlite3 "<exported file>" "SELECT version FROM broker_policy; SELECT kind, kid, count(*) FROM broker_records GROUP BY kind, kid"
    ```

| After | You should see |
| --- | --- |
| Any change to the effective policy | A different `version` in `broker_policy`. Removing only legacy M365 `scopes` can leave it unchanged. Change the policy's `version` field too if you need a new marker |
| Closing the policy | No rows of the kind `family`, which are the connections |
| Activating a new key | At least one row, and only the new key's ID in the `kid` column |

With the policy closed, there may be no rows to show a key's ID. Start a sign-in in any client, leave it unfinished and export again within ten minutes. It adds a row of the kind `browser`.

If you see something else, wait and repeat steps 2 and 3. A connection of your own that answers 401 after you removed it is a quick sign that the policy is active.

## Rotate storage keys

A stored record can be read only with the key that encrypted it. If a key is missing while a record still needs it, the Durable Object refuses to start and the whole installation stops until the key is back.

Follow these steps for a routine change.

1. Add a new key to `BROKER_KEYS`, set it as `active` and keep the old key. Upload the secret.
2. [Confirm that the new key is active](#confirm-that-a-change-is-active). The object encrypts every stored record again when it starts with the new key, including the list of tokens that work.
3. Check that an existing connection still works, then remove the old key.

Clients that used dynamic registration carry their registration in their own identifier, encrypted with the old key. They must register again before their next sign-in once that key is removed.

If a key may be exposed, end the connections first, while the old key is still present. If someone else may have deployed code, [restore a reviewed version](../security/threat-model.md#x-01) before these steps.

1. Upload the closed policy `{"version": "v1", "tenants": {}}` and leave `BROKER_KEYS` unchanged.
2. [Confirm that the closed policy is active](#confirm-that-a-change-is-active). The object ends every connection and deletes its stored tokens when it starts with that policy.
3. Add a new key to `BROKER_KEYS`, set it as `active` and keep the old key. Upload the secret.
4. [Confirm that the new key is active](#confirm-that-a-change-is-active).
5. Remove the old key and upload the secret again.
6. Restore the policy. Everyone connects again.

Step 3 keeps the old key because a closed policy does not stop anyone from starting a sign-in. Each start stores a record for up to ten minutes, encrypted with the active key. If the old key disappears while such a record still needs it, the Durable Object does not start until the record expires or the key is back.

A new key does not protect a copy of the database that someone already took. Ask each tenant to [revoke sessions](https://learn.microsoft.com/en-us/graph/api/user-revokesigninsessions?view=graph-rest-1.0) for the affected people. The [threat model](../security/threat-model.md#p-21) covers what a leaked key exposes.

## Publish and roll back

Run a version at or after commit `5c8ccaf8`. Earlier ones have [known problems](https://github.com/novotnyllc/m365mcp/security/advisories/GHSA-7hr2-26gg-fjff).

Send all traffic to the new version, and avoid gradual rollouts. Stored connections carry a format marker, and an earlier version accepts only the markers it knows. The current marker starts with `levels-v2:tokens:`. You can see it in the `version` column of `broker_policy`.

| Change | Effect |
| --- | --- |
| Upgrade to the current version from `843b4232` or later | Connections that the policy still allows stay. Unfinished sign-ins and unused download links end once. The token rows stored at that moment are [accepted as they are](../security/threat-model.md#p-20), once. A connection with more than 64 unexpired access tokens keeps the latest 64, and its refresh token |
| Deploy a version with the same format, policy and levels | Nothing ends because of the format |
| Roll back to a version from `5c8ccaf8` on that writes a bare `levels-v2:` marker | Connections stay. Unfinished sign-ins and unused download links end once. That version does not check token rows, so [the protection against changed rows](../security/threat-model.md#p-20) is off until you upgrade again. That upgrade keeps connections and accepts the rows it finds |
| Roll back past `5c8ccaf8` after that version was active | Every connection ends, because earlier versions do not accept the newer marker |
| Roll back past `5c8ccaf8` before that version handled its first request or alarm | The earlier version still accepts the stored connections and can [ignore what each person chose](../security/threat-model.md#c-14) |

Keep the previous version available, and plan for these effects before you use it.

To leave nothing behind from before token rows were checked, [replace the storage key](#rotate-storage-keys) after the upgrade. Earlier copies of records then no longer open once the old key is gone. If you suspect that someone changed the storage before the upgrade, close the policy once as well, so that everyone connects again.

Restoring the Durable Object's storage to an earlier time [brings back connections that ended since](../security/threat-model.md#x-08).

## Monitor

The Durable Object keeps two small tables for diagnosis. Neither names a client, person or address.

| Table | Holds | Limits |
| --- | --- | --- |
| `broker_signals` | Daily totals for each [reason](troubleshooting.md#read-the-reason) | Seven days. A total stops at 1,024 for each reason and day |
| `broker_attempts` | The latest sign-in steps and refused `/mcp` requests, with time, path, status and reason | Seven days and 500 lines. At most 120 lines are added in a minute |

The limits keep anonymous traffic from filling the storage. A flood can push out or suppress lines, so neither table is a complete history. Your API's own logs and Entra's sign-in logs are the record of who did what.

Read both tables with [`cf durable-objects export`](https://developers.cloudflare.com/durable-objects/observability/export-database/). The object is named `authority` in the example and the connector. Delete the exported file afterwards, because it also contains the encrypted connection records.

The Worker templates have observability off. If you enable logs, keep request paths, including `/download/` links, bodies, tokens and identifiers out of them.

## Limit sign-ins at the edge

The proxy limits [unfinished sign-ins and metadata lookups](reference.md#lifetimes-and-limits) by itself. Many sources together can fill those limits, and so can one invited member. Consider a Cloudflare [rate limiting rule](https://developers.cloudflare.com/waf/rate-limiting-rules/) on `/authorize`. The code does not configure one, and a loose rule [does not stop a determined member](../security/threat-model.md#p-25).

Keep Cloudflare's "Remove visitor IP headers" setting off. The limits for each source depend on that header.

## Connection check

The proxy includes a client named **Connection check** for testing sign-in and tokens without a host application. Use it with a script or a client that lets you set the client identifier. Its identifier is the issuer origin followed by `/clients/connection-check.json`, and its return address is `http://127.0.0.1/callback` with any port.

Its connections end at most 2 hours after the client exchanges its code. Turn on only what the test needs, keep its credentials in memory and revoke the connection when finished. Continue a sign-in only when you started it yourself.

## One object for everyone

One Durable Object serves an installation, so an outage or flood of that object [affects everyone](../security/threat-model.md#p-28).
