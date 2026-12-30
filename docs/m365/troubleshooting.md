# Troubleshooting

This page covers setup, permissions and tools. Problems with signing in or staying connected are the same for every server on the proxy and have their own page.

- [An error page during sign-in](../proxy/troubleshooting.md#sign-in-pages)
- [A sign-in does not start](../proxy/troubleshooting.md#a-sign-in-does-not-start)
- [The client asks to sign in again](../proxy/troubleshooting.md#the-client-asks-to-sign-in-again)
- [Every address fails](../proxy/troubleshooting.md#every-address-fails)
- [What the failure reasons mean](../proxy/troubleshooting.md#read-the-reason)

## A level stops working for one person

One person cannot connect with some choices while others can, and the daily `scope` total rises. They have probably consented to an extra permission on that level's application.

An administrator can see that person's grant in the Entra admin center, under **User consent** in the application's permissions. The portal [cannot revoke it there](https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/manage-application-permissions). Use Microsoft Graph or PowerShell.

Work in the tenant that the person belongs to. Microsoft describes [the fields of a grant](https://learn.microsoft.com/en-us/graph/api/resources/oauth2permissiongrant?view=graph-rest-1.0).

1. In that tenant, find the object ID of two service principals. One belongs to the level's application and the other to Microsoft Graph. The object ID differs from the application ID.
2. List the grants of the level's application with [`GET /servicePrincipals/{object-id}/oauth2PermissionGrants`](https://learn.microsoft.com/en-us/graph/api/serviceprincipal-list-oauth2permissiongrants?view=graph-rest-1.0).
3. Check that the grant with `consentType` `AllPrincipals` for Microsoft Graph holds all of the level's permissions. It is the administrator's consent for everyone and must stay.
4. Find the one grant that matches on every point. Its `clientId` is the level's service principal, its `resourceId` is Microsoft Graph's, its `consentType` is `Principal`, its `principalId` is the person, and its `scope` contains the unexpected permission.
5. [Delete that grant](https://learn.microsoft.com/en-us/graph/api/oauth2permissiongrant-delete?view=graph-rest-1.0) by its `id`.

Stop if no grant or more than one matches, or if the administrator's consent is incomplete. Find out why first.

The scripts on Microsoft's page remove every grant of the application, so do not run them unchanged. Then ask the person to connect again.

## A tool call is refused

If even `get_me` with `{}` returns JSON-RPC `-32602`, check `error.data.reason` or the [broker diagnostics](../proxy/troubleshooting.md#read-the-reason). The connector validates the call before contacting Graph. The diagnostics record a category and omit metadata values and arguments.

| Error | Meaning |
| --- | --- |
| `turned_off` with a name | The request needs something the user left off. Only the user can turn it on, by connecting again |
| `turned_off` with "This address is not covered" | The connector does not recognize the address. Check its spelling against the Graph reference. Only a connection with everything turned on can send it |
| `subscriptions_blocked` | The connector recognized a [change to a subscription](permissions.md#subscription-changes-are-blocked-at-every-level). An item whose name is `subscriptions`, or starts with that word followed by a space or most punctuation, is refused too. An example is a worksheet called "Subscriptions Q4". Change it by its ID. A JSON body cannot have a property called `subscriptions` |
| `read_only` | The client marked this call as read-only and named a method other than GET. This includes a POST that only reads |
| `invalid_arguments` | The path, a header, the query or the body breaks a [rule of the tool](../clients/tools.md#execute). A file or folder called `$batch`, or with a name that starts with it followed by a space or most punctuation, cannot be reached by name or path, also for reading. Use its ID |
| `too_large` | The Graph request in the call is over 256 KiB, or a response over 512 KiB could not become a download |
| `timeout` | Graph did not answer in 15 seconds, or the client cancelled the call. A change may still have happened, so read the resource before trying again |
| `provider_error` | Graph could not be reached or its response could not be read safely |
| `too_many_links` | The person has 64 unused download links. Use them or wait five minutes |

An MCP message that is over 256 KiB as a whole, or is not valid JSON, is refused before any tool runs. The answer is HTTP status 400 with JSON-RPC error -32700.

An error with a `status`, such as 403 or 429, comes from Microsoft Graph. For a 403, compare the permissions that `microsoft365_discover` reports with those the Graph page asks for. Licenses, roles and policies can refuse a request too.

A download link that answers 404 with `link_unavailable` was used, has expired or belongs to a connection that ended. One that answers 502 with `download_failed` is used up. Ask the client for a new link.

## The client does not use the connector

- Refresh the client's tool list or start a new conversation.
- Name the connector in the request. Some clients let you select it with `@`. In Gemini this was [needed in practice](../clients/index.md#gemini-apps).
- Check that the abilities you need are on. A connection lists only the tools that its choices allow.

## The setup script stops

| Message | What to check |
| --- | --- |
| `Azure CLI failed` | Azure CLI is not signed in, or lacks access to the subscription |
| `Wrong Azure account or tenant` | `--subscription` belongs to another tenant than `--tenant` |
| `Wrong Azure operator` | `--operator` is not the object ID of the signed-in account |
| `Name already in use` | An application with this name exists. Confirm that it is yours. To continue with it, pass its `--client-id` together with `--issuer` and `--subject`, as in [attaching the Worker identity](open.md#attach-the-worker-identity) |
| `No changes or review digest mismatch` | The plan changed since you reviewed it, or nothing is left to do. Run the command without `--apply` |
| `Registration drift in ...` | Someone changed that setting of the application. Find out why before you correct it |
| `Unexpected federated trust` | The application trusts another Worker, or a second credential was added |
| `Missing tenant consent` or `Incomplete tenant consent` | The administrator has not approved this application, or approved before a permission was added. For incomplete consent, [ask for approval again](open.md#if-consent-is-incomplete) |
| `Unexpected delegated scope` | A grant includes a permission outside the level. If it belongs to one person, [remove that grant](#a-level-stops-working-for-one-person). If it is the administrator's, revoke the extra permission under **Admin consent** in the Entra admin center |

New applications can take a short time to appear everywhere in Entra. If a command fails right after a change, run it again without `--apply`.
