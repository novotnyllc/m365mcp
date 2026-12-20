# Verify one member's delegated consent

Use this path when Microsoft consent must be limited to the signed-in member. A [tenant-wide grant with one broker invitation](setup.md#choose-the-authorization-boundary) uses a separate procedure. Follow [operator pinning and registration](setup.md#pin-the-operator) first. Reuse its shell functions and private variables. Pin the one invited tenant and member object ID in the deployment policy. The operator running verification must be that member. Keep the invitation list restricted to this identity throughout.

## Authorization and verification

The application registration lists the permissions the software may request. Microsoft separately records [delegated grants](https://learn.microsoft.com/en-us/graph/api/resources/oauth2permissiongrant). The setup script can inspect those grants. It never creates, updates or removes them. A local broker choice also requires authorization for that specific connection.

Review the [Microsoft consent screen](https://learn.microsoft.com/en-us/entra/identity-platform/application-consent-experience) for the intended account and requested permissions. Keep any option to consent for the organization **off**. Do not use organization-wide admin consent, including the Azure CLI admin consent command. Tenant policy can block individual consent, and both fixture API permissions are marked [Admin](https://learn.microsoft.com/en-us/graph/api/resources/permissionscope). If an administrator is needed, pause until an authorized process establishes a grant for this member alone. Leave the capability disabled if only organization-wide authorization is offered.

For read-only access, require exactly one `Principal` grant for each listed resource on the corresponding client service principal.

| Client | Microsoft Graph | Fixture API |
| --- | --- | --- |
| Productivity Connector | `openid profile offline_access User.Read Mail.Read` | None |
| Sample Workspace | `openid profile offline_access` | `Fixture.Read` |

Run each applicable check after authorization and before opening access. These commands are read-only.

```sh
setup_entra --kind m365 --origin "$M365_ORIGIN" --client-id "$M365_ID" --verify-consent --consent individual-read
setup_entra --kind ferry --origin "$FERRY_ORIGIN" --client-id "$FERRY_ID" --backend-app-id "$BACKEND_ID" --verify-consent --consent individual-read
```

Pair these grant results with [pinned home registration verification](setup.md#verify-registration-and-grants-before-deployment) for the full registered manifest before deployment. Require `verifiedConsent: true` and `consentMode: individual-read`. Expect one grant for Microsoft 365 and two for Ferry. The checks require a matching signed-in `Member`, exact resource service principals and scopes, and reject other users, duplicate grants, `AllPrincipals` and app-role assignments. On drift or incomplete directory results stop and reconcile independently. Recheck after every authorization change.

Keep the private policy's `approved` workload scopes at `User.Read` and `Mail.Read` for Microsoft 365 or `Fixture.Read` for Ferry. Allow only `mail.read` or `fixture.read`, respectively. OIDC permissions stay outside the workload lists. Run the [deployment checks](setup.md#configure-and-qualify-access) with these restrictions, including runtime membership and denial for other accounts.

## Later expansion

The expanded Microsoft 365 `--manifest release` is tenant-only. The `individual-catalog` check covers the ordinary catalog. A single invitation under a tenant grant still requires [tenant verification](setup.md#obtain-tenant-approval-separately). Never switch consent modes to clear a verification failure.

Only proceed after a separate review authorizes broader access for the same member. Before expanding a Microsoft 365 registration, qualify the full `reviewed` ceiling on serving and rollback builds. Keep local `approved` and `rights` at their previously verified settings. For a startup registration, preview the change with the original member grant.

```sh
setup_m365 --client-id "$M365_ID" --issuer "$M365_CF_ISSUER" --subject "$M365_CF_SUBJECT" --upgrade-from mail-read --consent individual-read
```

For a complete mail-only registration, first verify the member grant with `--verify-consent --consent individual-catalog --manifest mail` and use `--upgrade-from mail --consent individual-catalog` in the preview. Review the [entire target union, additions, digest and readback](setup.md#upgrade-an-existing-microsoft-365-registration). Require the original member grant fingerprint to remain unchanged and verify the original access again. The registration change cannot approve new permissions.

After independent authorization, repeat the relevant verification command with `--consent individual-catalog` only to verify the **entire** reviewed catalog. For Microsoft 365 omit `--manifest mail` to check the active catalog, including every scope listed in the preview. For Ferry it adds `Fixture.Write` on the fixture alone. Extra or missing scopes fail verification. Enable only separately approved local rights after verification. Existing connections retain their original choices. Keep the wider reviewed response ceiling on rollback so previously approved extra scopes cannot break renewal.
