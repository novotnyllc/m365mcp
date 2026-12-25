# Register the Entra applications

A script creates one Entra application registration for each of the three [access levels](permissions.md#the-levels). Use a private terminal. Keep identifiers and output out of the repository and CI logs.

Each registration is a multitenant web application with no password or certificate. All three use the same return address, `<origin>/oauth/callback`. Each lists only its level’s permissions plus `openid`, `profile` and `offline_access`.

## Confirm your account

Sign in to Azure CLI as the operator who will own these applications. Choose a subscription in the tenant that will hold them, then confirm the account, subscription and tenant.

```sh
SUBSCRIPTION="<subscription-id>"
az account set --subscription "$SUBSCRIPTION"
az account show --query '{account:user.name,subscription:id,tenant:tenantId}'
az ad signed-in-user show --query id --output tsv
```

The last command prints your object ID, which the script calls the operator.

## Define a helper

Set `TENANT` and `OPERATOR_OID` to the values you just saw. GUIDs are lowercase. The origin is the HTTPS address the connector will have, without a path.

```sh
TENANT="<tenant-id>" OPERATOR_OID="<object-id>"
ORIGIN="https://connector.example.com"
LEVEL=read-only NAME="Connector for M365 (Read-only)"
setup_m365() {
  node scripts/setup-entra.ts --subscription "$SUBSCRIPTION" --tenant "$TENANT" --operator "$OPERATOR_OID" \
    --level "$LEVEL" --name "$NAME" --origin "$ORIGIN" "$@"
}
```

If you also run a staging installation, give it its own registrations, Worker, storage and secrets.

## Create the three registrations

Every command first prints a plan and a digest and changes nothing. Read the plan. Then repeat the command with `--apply` and that digest to make the change.

```sh
setup_m365
setup_m365 --apply "<digest from the plan>"
```

Do this once with `LEVEL` set to `read-only`, once with `standard` and once with `elevated`, each with its own name. Save each returned client ID. The Worker reads them from these variables.

| Level | Variable |
| --- | --- |
| `read-only` | `ENTRA_READ_CLIENT_ID` |
| `standard` | `ENTRA_STANDARD_CLIENT_ID` |
| `elevated` | `ENTRA_CLIENT_ID` |

An installation that already has one application with all 54 permissions keeps it as Elevated and registers the other two.

The applications do not trust any Worker yet. Next, [deploy the Worker](deploy.md) to get the identity they will trust.
