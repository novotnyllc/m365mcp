# Set up Microsoft Entra

Setup creates one Entra application registration for the connector, attaches a federated credential for the Worker and verifies consent. Use Node 26, `npm ci --ignore-scripts`, Azure CLI and a private terminal. Keep identifiers and output out of the repository and CI logs.

The registration is a multitenant confidential web client with one callback, `<origin>/oauth/callback`, and no password or certificate. It lists every scope in the [scope list](permissions.md#the-scope-list) plus `openid`, `profile` and `offline_access`.

## Before you start

Sign in to Azure CLI as an operator who can manage this application. Confirm the account, subscription and tenant.

```sh
az account show --subscription "$SUBSCRIPTION" --query '{account:user.name,subscription:id,tenant:tenantId}'
```

Define a helper with your own values. GUIDs are lowercase. The origin is an HTTPS origin without a path.

The examples use an illustrative staging name and hostname. A staging installation is optional. If you run one, give it its own registration, Worker, storage and secrets. For production, substitute your production name and origin.

```sh
setup_m365() {
  node scripts/setup-entra.ts --subscription "$SUBSCRIPTION" --tenant "$TENANT" --operator "$OPERATOR_OID" \
    --name "Productivity Connector (Staging)" --origin "https://connector-staging.example" "$@"
}
```

## Register

Every command first prints a plan and a digest and changes nothing. Read the plan. Repeat the same command with `--apply` and that digest to make the change.

```sh
setup_m365
setup_m365 --apply "$DIGEST"
```

Save the returned client ID as `CLIENT_ID`.

## Attach the Worker identity

[Deploy the Worker closed](deploy.md) and note the issuer and subject it reports. The issuer is `https://oidc.cloudflare.com/accounts/<account-id>` and the subject is `worker:<worker-id>`. Compare both with your Cloudflare account before using them.

```sh
setup_m365 --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT"
setup_m365 --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT" --apply "$DIGEST"
```

Check the result at any time without changing anything.

```sh
setup_m365 --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT" --verify-registration
```

## Grant consent

An administrator of each organization grants tenant-wide consent for the registered scopes. Prepare the request in a private interactive terminal. The command prints the admin consent link there and nowhere else.

```sh
setup_m365 --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT" --prepare-admin-consent
```

The administrator opens the link, checks the directory, the application and the full permission list, and approves. Then verify in that tenant, signed in as an operator there.

```sh
node scripts/setup-entra.ts --subscription "$SUBSCRIPTION" --tenant "$TENANT" --operator "$OPERATOR_OID" \
  --client-id "$CLIENT_ID" --origin "https://connector-staging.example" --verify-consent --consent tenant
```

Add `--show-tenant-label` in an interactive terminal to print the organization's display name for the policy. Consent in a customer tenant is separate from the home registration. Verify each tenant on its own.

Admin consent approves scopes for the organization. Microsoft can then include those scopes in a member's token whether or not the member selected them. See [effective scopes](permissions.md#effective-scopes).

## Write the policy

The Worker reads its policy from the `BROKER_POLICY` secret. Start closed, with no tenants.

```json
{"version": "v1", "tenants": {}}
```

Add a tenant after its consent verifies. The synthetic example below assumes only two Graph grants. For a full tenant grant, list all 54 [Graph scopes](../packages/graph/src/scopes.ts) and keep invitations limited to approved members. Omit the three identity scopes from the policy.

```json
{
  "version": "v1",
  "tenants": {
    "11111111-1111-4111-8111-111111111111": {
      "label": "Example Organization",
      "invited": ["22222222-2222-4222-8222-222222222222"],
      "scopes": ["Mail.Read", "Calendars.Read"]
    }
  }
}
```

| Field | Meaning |
| --- | --- |
| `label` | The organization name shown at sign-in |
| `invited` | Object IDs of members who may connect. Guests are refused |
| `scopes` | The Graph scopes offered to this tenant's members. Each must be a known scope and appear once. None is implied. This list is also the most a connection may hold, since Microsoft can return earlier grants beyond a user's selection. A token with a Graph scope outside this list is refused |

For a read-only tenant, first remove any previous write and send grants for this app in Entra. Then list only read scopes in the policy. The policy cannot narrow a token that still carries write access. See [scopes and warnings](permissions.md#write-scopes-act-immediately). Changing the policy changes what existing connections can do, and removing a member or a scope cuts the affected connections off.

## Operator connection check

The broker pins a second client named **Connection check** for testing the sign-in and token path without a host application. Its identifier is the issuer origin followed by `/clients/connection-check.json`, and its connections end 2 hours after sign-in. Check only the scopes needed for the test, inspect the effective scopes, keep its credentials in memory and revoke the connection when finished. Continue a sign-in only when you started it yourself.
