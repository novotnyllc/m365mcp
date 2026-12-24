# Set up Microsoft Entra

Setup creates one Entra application registration for each of the three [access levels](permissions.md#the-levels), attaches a federated credential for the Worker to each and verifies consent. Use Node 26, `npm ci --ignore-scripts`, Azure CLI and a private terminal. Keep identifiers and output out of the repository and CI logs.

Each registration is a multitenant confidential web client with no password or certificate. All three use the same callback, `<origin>/oauth/callback`. Each lists only its level’s permissions plus `openid`, `profile` and `offline_access`.

## Before you start

Sign in to Azure CLI as an operator who can manage this application. Confirm the account, subscription and tenant.

```sh
az account show --subscription "$SUBSCRIPTION" --query '{account:user.name,subscription:id,tenant:tenantId}'
```

Define a helper with your own values. GUIDs are lowercase. The origin is an HTTPS origin without a path.

The examples use an illustrative staging name and hostname. A staging installation is optional. If you run one, give it its own registrations, Worker, storage and secrets. For production, substitute your production name and origin.

```sh
LEVEL=read-only NAME="Connector for M365 (Read-only Staging)"
setup_m365() {
  node scripts/setup-entra.ts --subscription "$SUBSCRIPTION" --tenant "$TENANT" --operator "$OPERATOR_OID" \
    --level "$LEVEL" --name "$NAME" --origin "https://connector-staging.example" "$@"
}
```

Complete the steps below once with `LEVEL` set to `read-only`, once with `standard` and once with `elevated`, each with its own name. An installation that already has one application with all 54 permissions keeps it as Elevated and registers the other two.

## Register

Every command first prints a plan and a digest and changes nothing. Read the plan. Repeat the same command with `--apply` and that digest to make the change.

```sh
setup_m365
setup_m365 --apply "$DIGEST"
```

Save the returned client ID as `CLIENT_ID`. The Worker reads the three IDs from `ENTRA_READ_CLIENT_ID`, `ENTRA_STANDARD_CLIENT_ID` and `ENTRA_CLIENT_ID`. The last one is Elevated.

## Attach the Worker identity

When all three applications are registered, [deploy the Worker closed](deploy.md) with their client IDs and note the issuer and subject it reports. The issuer is `https://oidc.cloudflare.com/accounts/<account-id>` and the subject is `worker:<worker-id>`. Compare both with your Cloudflare account before using them.

```sh
setup_m365 --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT"
setup_m365 --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT" --apply "$DIGEST"
```

Check the result at any time without changing anything.

```sh
setup_m365 --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT" --verify-registration
```

## Grant consent

An administrator of each organization grants tenant-wide consent for each application. Prepare the request in a private interactive terminal. The command prints the admin consent link there and nowhere else.

```sh
setup_m365 --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT" --prepare-admin-consent
```

The administrator opens the link, checks the directory, the application and the full permission list, and approves. Then verify in that tenant, signed in as an operator there.

```sh
node scripts/setup-entra.ts --subscription "$SUBSCRIPTION" --tenant "$TENANT" --operator "$OPERATOR_OID" \
  --level "$LEVEL" --client-id "$CLIENT_ID" --origin "https://connector-staging.example" --verify-consent --consent tenant
```

Add `--show-tenant-label` in an interactive terminal to print the organization's display name for the policy. Consent in a customer tenant is separate from the home registration. Verify each tenant on its own.

Administrator consent lets members connect at that level without a Microsoft prompt. Each person still chooses the level for each connection.

## Write the policy

The Worker reads its policy from the `BROKER_POLICY` secret. Start closed, with no tenants.

```json
{"version": "v1", "tenants": {}}
```

Add a tenant after its consent verifies. Its `scopes` list decides which levels it offers. A level appears only when the list contains all of its permissions, and every tenant must have at least Read-only. Print a complete list with this command, using `read-only`, `standard` or `elevated`.

```sh
node -e 'import("./packages/graph/src/scopes.ts").then(m => console.log(JSON.stringify(m.levelScopes["read-only"])))'
```

```json
{
  "version": "v1",
  "tenants": {
    "11111111-1111-4111-8111-111111111111": {
      "label": "Example Organization",
      "invited": ["22222222-2222-4222-8222-222222222222"],
      "scopes": ["User.Read", "Mail.Read", "..."]
    }
  }
}
```

| Field | Meaning |
| --- | --- |
| `label` | The organization name shown at sign-in |
| `invited` | Object IDs of members who may connect. Guests are refused |
| `scopes` | The Graph permissions this tenant allows. Each must be a known permission and appear once. Leave out `openid`, `profile` and `offline_access` |

Replace `"..."` with the rest of the list. The connector does not start if a tenant lacks part of Read-only. Removing a member, or a permission that a level needs, ends the affected connections.

## Operator connection check

The broker includes a client named **Connection check** for testing the sign-in and token path without a host application. Its identifier is the issuer origin followed by `/clients/connection-check.json`, and its connections end 2 hours after sign-in. Choose the lowest level the test needs, keep its credentials in memory and revoke the connection when finished. Continue a sign-in only when you started it yourself.
