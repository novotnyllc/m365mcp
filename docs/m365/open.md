# Open it to people

The applications exist and the Worker is deployed with nobody invited. These steps make Entra trust the Worker, get consent, connect your domain and invite people. They use the `setup_m365` helper from [registration](setup.md#define-a-helper).

## Attach the Worker identity

Set these to the values the [deployment](deploy.md#deploy-closed) printed.

```sh
CF_ISSUER="https://oidc.cloudflare.com/accounts/<account-id>"
CF_SUBJECT="worker:<worker-id>"
```

Set `LEVEL`, `NAME` and `CLIENT_ID` to one of the three applications. Preview the change, then apply it with the digest from the plan.

```sh
setup_m365 --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT"
setup_m365 --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT" --apply "<digest from the plan>"
```

Repeat for the other two. Check a registration at any time without changing anything.

```sh
setup_m365 --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT" --verify-registration
```

Run this check regularly. It reports a password, return address, permission or trust that someone added later.

## Grant consent

An administrator grants consent for the whole organization, once for each application the administrator approves. This lets invited members connect without a Microsoft consent prompt. Each person still chooses what each client can use.

### In your own tenant

Prepare the request in a private interactive terminal. The command checks the registration in its home tenant and prints a consent link for that tenant. It prints no link when consent is already complete, when an earlier consent is [incomplete](#if-consent-is-incomplete), or in CI.

```sh
setup_m365 --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT" --prepare-admin-consent
```

The administrator opens the link, checks the directory, the application and the full permission list, and approves. The browser then returns to the connector's address. If you have not bound the domain yet, that page does not load. Verify the consent as shown below in either case.

#### If consent is incomplete

The command stops with `Incomplete tenant consent` when an administrator approved this application earlier and that approval lacks a permission of the level. The script cannot prepare a link in this state.

1. Run the command with `--verify-registration` in place of `--prepare-admin-consent`. It confirms that the registration lists exactly the level's permissions. If it reports a problem, resolve that first.
2. Build a link with the [command for another organization](#in-another-organization), and set `OTHER_TENANT` to your own tenant ID. The link asks for [every permission in the registration](https://learn.microsoft.com/en-us/entra/identity-platform/v2-admin-consent#request-the-permissions-from-a-directory-admin). The administrator checks and approves it as described above.
3. [Verify the consent](#verify-in-each-tenant). Continue with the setup only when this succeeds.

If the check still reports incomplete consent, compare the permissions under **Admin consent** in the Entra admin center with the level's list. Completing an earlier consent this way has not been tested against a real tenant.

### In another organization

The script does not prepare links for other tenants. Build one from Microsoft's [admin consent address](https://learn.microsoft.com/en-us/entra/identity-platform/v2-admin-consent#request-the-permissions-from-a-directory-admin) with that organization's tenant ID.

```sh
OTHER_TENANT="<customer-tenant-id>"
node -e '
const [tenant, client, origin] = process.argv.slice(1);
const url = new URL("https://login.microsoftonline.com/" + tenant + "/v2.0/adminconsent");
url.search = new URLSearchParams({
  client_id: client, redirect_uri: origin + "/oauth/callback",
  scope: "https://graph.microsoft.com/.default",
  state: "admin." + crypto.randomBytes(32).toString("base64url"),
});
console.log(url.href);
' "$OTHER_TENANT" "$CLIENT_ID" "$ORIGIN"
```

Send the link privately to an administrator of that organization, who checks it and approves in the same way. Read [who runs an installation](../security/threat-model.md#x-03) with them first, because they are trusting you as the operator.

### Verify in each tenant

Verify the result in the tenant that gave consent. This needs Azure CLI signed in as a member there, with a subscription in that tenant. Set `SUBSCRIPTION`, `TENANT` and `OPERATOR_OID` to its values.

```sh
node scripts/setup-entra.ts --subscription "$SUBSCRIPTION" --tenant "$TENANT" --operator "$OPERATOR_OID" \
  --level "$LEVEL" --client-id "$CLIENT_ID" --origin "$ORIGIN" --verify-consent --consent tenant
```

Add `--show-tenant-label` in an interactive terminal to print the organization's display name for the policy. Without a subscription there, the organization's administrator can compare the permissions under **Admin consent** in the Entra admin center.

## Bind the domain

Add a [custom domain](https://developers.cloudflare.com/workers/configuration/routing/custom-domains/) equal to `ISSUER` to your private Wrangler configuration and deploy again.

```json
"routes": [{ "pattern": "connector.example.com", "custom_domain": true }]
```

Check the addresses.

- `GET ISSUER/.well-known/oauth-authorization-server` returns metadata whose issuer equals `ISSUER`.
- `GET ISSUER/clients/connection-check.json` returns the Connection check document.
- A request to `ISSUER/mcp` without a token returns 401 with a pointer to the resource metadata.
- No other hostname reaches the Worker.

The server address for clients is `ISSUER/mcp`. `ISSUER/mcp/v2` is the same server, for clients that keep an old name or tool list for the first address. `ISSUER/mcp/org` is for [a second account](../clients/tools.md#accounts).

Then decide on [a limit for sign-ins at the edge](../proxy/operate.md#limit-sign-ins-at-the-edge).

## Invite people

After verifying Microsoft consent, put the tenant ID and each invited member’s object ID in `BROKER_POLICY`. The organization label is optional. Use lowercase IDs and preserve the other tenants and members when editing the file.

```json
{
  "version": "v1",
  "tenants": {
    "11111111-1111-4111-8111-111111111111": {
      "label": "Example Organization",
      "invited": ["22222222-2222-4222-8222-222222222222"]
    }
  }
}
```

To invite another member, add their object ID to `invited`. [Upload the policy](../proxy/operate.md#invite-people) and [confirm it is active](../proxy/operate.md#confirm-that-a-change-is-active).

Every invited member sees the same choices. The connector requests the [level](permissions.md#the-levels) their choices need. Microsoft can prompt for consent or refuse the request if consent is missing. The connector never falls back to a different level.

## Test with one person

Invite one test member first and [connect a client](connect.md).

1. Test each level that has Microsoft consent, with one connection for each. Turn on only reading for Read-only, add calendar editing for Standard, or add sending mail for Elevated. The Read-only application identifies the person every time, and the level's own application then grants the access.
2. Call `get_me` to confirm the account, and `microsoft365_discover` with `{}` to confirm the choices and permissions.
3. Read something. Use the connection again after more than 15 minutes to confirm that it renews. Then disconnect and confirm that it stops working.
4. Confirm that a guest, a member who is not invited and a member of another organization are refused.

To test all three levels, use a separate test tenant with no real data. Consent to all three applications there. Do not widen an ordinary tenant for a test.

The built-in [Connection check](../proxy/operate.md#connection-check) client can do this from a script.

Local builds and dry runs cannot show that federation, consent or routing work in your account, so test each on the deployed Worker. Then add the other members who need this access.
