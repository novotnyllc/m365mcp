# Qualifying a Microsoft 365 MCP client

The Productivity Connector for Microsoft 365 accepts two pinned clients, Codex for ordinary use and Connection check for operator checks. The [architecture overview](architecture.md#clients) compares them.

Current evidence is limited to the following.

- Codex CLI 0.179.0 passed a loopback routing check with two named entries, one URL and distinct synthetic bearer credentials.
- On an earlier closed, invitation-only build, Codex CLI 0.179.0 was used for one organization. The Productivity Connector grant was renewed, and a mail search for a randomized synthetic marker returned an empty result marked complete. No marker was returned, so this shows a completed search with no match and nothing about message content. A Scope Ferry grant limited to `Fixture.Read` was also renewed.

That build is a predecessor of the current one. Its results do not qualify the current build, Connection check, any other host or any other organization. Live OAuth on the current build and cross-tenant qualification are pending. Test each plugin, manual server, connector and host version separately. A successful login or a direct protocol test alone cannot establish which credential a host sends.

## Public preflight

With Node 26, substitute the approved staging origin without a trailing slash. The check reads three public JSON documents without credentials or redirects. It never starts sign-in or calls a tool.

```sh
node scripts/test/host.mjs https://staging.example
```

Review the [Codex client document](https://chatgpt.com/oauth/codex/client.json) out of band before each release. Pin that exact HTTPS identifier, native public client, token authentication `none`, response `code` and grants `authorization_code` and `refresh_token`. Accept only `http://127.0.0.1:<port>/callback` or `http://localhost:<port>/callback` with a positive runtime port and no other components. Bind the full redirect, client, resource and S256 challenge to the code. Never discover arbitrary clients or enable dynamic registration.

- [Codex registration](https://github.com/openai/codex/blob/rust-v0.179.0/codex-rs/rmcp-client/src/oauth_client_registration.rs#L51-L124) needs advertised CIMD, public authentication and issuer identification. Return the metadata issuer as `iss` with the original `state` on authorization responses. Without issuer binding Codex chooses a different client identifier and path.
- [The pinned SDK](https://github.com/modelcontextprotocol/rust-sdk/blob/3a03a8418e431cea9329c0956e4f680c99e6047b/crates/rmcp/src/transport/auth.rs#L2139) sends the resource at authorization, code exchange and refresh. Require exactly the advertised MCP URL each time. Omit [oauth_resource](https://github.com/openai/codex/blob/rust-v0.179.0/codex-rs/rmcp-client/src/perform_oauth_login.rs#L837-L841) to avoid a duplicate. Omit explicit client credentials to use CIMD. Request only `mcp`. The exchange omits scope and [refresh can repeat the grant](https://github.com/openai/codex/blob/rust-v0.179.0/codex-rs/rmcp-client/src/oauth/refresh_transaction.rs#L361-L368). Missing scope must never expand rights.

## Two pinned clients

The preflight reads the authorization metadata and each client document. Check both pins before sign-in.

| Check | Codex | Connection check |
| --- | --- | --- |
| Identifier | `https://chatgpt.com/oauth/codex/client.json` | The staging origin followed by `/clients/connection-check.json` |
| Document | Published by the client vendor. Review it out of band | Served by the broker. A GET returns the identifier, the name Connection check, `application_type` `native`, token authentication `none` and scope `mcp` |
| Redirect host | `127.0.0.1` or `localhost` | `127.0.0.1` only |
| Consent page | Names Codex | Names Connection check |
| Grant life | Up to 90 days | 2 hours from the code exchange, with no extension on refresh |

Add these checks on a closed staging build with synthetic data.

1. Present an identifier that differs from both pins by one character. Expect rejection before any sign-in page.
2. Redeem a Connection check code as Codex, and present a Connection check access or refresh token under the Codex identifier. Expect denial each time and no change to the other client's grants.
3. Use Connection check with a `localhost` redirect. Expect rejection.
4. Refresh a Connection check grant repeatedly. Expect each new token to stop at the original 2-hour limit.
5. Revoke the Connection check grant and confirm a Codex grant for the same person still works.
6. On a rollback rehearsal to a build that knows only Codex, confirm Connection check grants stop working during activation and Codex grants follow current policy.

A matching identifier does not show which program sent the request. Continue a sign-in only when you started it, and treat the consent page as the authorization step. [Setup](setup.md#operator-connection-check) describes how an operator runs the check.

## Two named connections

An authorized operator needs a dedicated test environment, isolated browser sessions and permission for the host to store credentials in a test keyring. A separate configuration directory alone may share the OS keyring. Use unique names in an empty test profile. These [local keys](https://github.com/openai/codex/blob/rust-v0.179.0/codex-rs/rmcp-client/src/oauth.rs#L1265-L1293) depend on both name and URL.

```toml
mcp_oauth_credentials_store = "keyring"

[mcp_servers.mail_a]
url = "https://staging.example/mcp"

[mcp_servers.mail_b]
url = "https://staging.example/mcp"
```

Run each command separately in a private terminal without recording. Complete each sign-in manually in its own session and follow the local callback prompt. Never share URLs, codes, tokens or browser state.

```sh
codex --version
codex mcp login mail_a --oauth-client-registration cimd --scopes mcp --no-browser
codex mcp login mail_b --oauth-client-registration cimd --scopes mcp --no-browser
```

Before granting access, submit consent with no selection. Expect `access_denied` and no authenticated connection. Then sign in twice with the same invited identity and enable the approved read independently on each entry. Expect the same profile ID and different grant revisions. This tests grant isolation only. To qualify simultaneous accounts, repeat with two invited synthetic identities in different organizations. With permission, enable the narrow read on both for the routing test and use distinct synthetic markers. Keep invitation changes and live mailbox data out of the test.

## Observe the host

Use an authorized native host surface with explicit server selection. Do not export credentials to a separate HTTP client. If the surface cannot exercise both named entries, mark the run incomplete.

For Codex, the [administrative protocol](https://github.com/openai/codex/blob/rust-v0.179.0/codex-rs/app-server-protocol/src/protocol/v2/mcp.rs) supports the following sequence without a model turn. Keep responses in memory. Restrict network access to the approved test endpoints. Use only the isolated host profile, with analytics disabled and a static offline catalog. Never attach to an existing user thread or socket.

1. Connect over private `codex app-server --stdio` pipes. Send `initialize` with a client name and version, then the `initialized` notification.
2. Request `mcpServerStatus/list` separately with `{"serverName":"mail_a"}` and `{"serverName":"mail_b"}`. Check each listing before relying on the host cache.
3. Request `thread/start` with `{"ephemeral":true,"approvalPolicy":"never","sandbox":"read-only"}` from the isolated test directory. Verify the returned thread is ephemeral with no saved path. Use only its ID for `mcpServer/tool/call` with `{"threadId":"<temporary ID>","server":"mail_a","tool":"get_me","arguments":{}}`. Repeat on B then A. Close the pipes after the test. Never issue `turn/start`.

The loopback run returned the expected `structuredContent` on all three calls. Codex initialized with MCP `2025-06-18` and sent that version header on subsequent requests. Calls included `_meta.threadId` and `_meta.progressToken`. Treat these as untrusted client metadata. The fixture used no OAuth or Graph access and verified only explicit routing.

## Default and expanded builds

Both builds expose the same three tools, `get_me`, `microsoft365_discover` and `microsoft365_execute`. Qualify a client against the build it will use. A result for one build says nothing about the other.

| Behavior | Default build | Expanded build |
| --- | --- | --- |
| Topic hint in the discovery schema | A short list of mail topics | A list only while the enabled topics fit in 128 bytes. Otherwise a free string |
| Finding an operation | By topic or operation name | Also by `{"task":"..."}` or by paging `{}` with the returned cursor |
| Change proposals | Five mail changes | Each change is its own choice with its own prerequisites |
| Cross-source search | Absent | `search.permitted` over selected reads |

A client must not depend on a fixed topic list or operation count. Read the listing after every connection and every permission change. The [policy generator](../apps/m365/scripts/README.md) prints the operations a build can offer. What one connection can use comes only from `microsoft365_discover`.

Add these checks for the expanded build, using synthetic data.

1. Call discovery with `{}` and follow each cursor to the end. Confirm the client handles a multi-page listing.
2. Ask for a task whose choice is off. Expect the choice marked `off` with reconnect guidance, no schema and no dispatch. [Consent examples](consent.md#when-a-request-is-refused) list the expected replies.
3. Execute an operation whose choice is off. Expect `unavailable` and no provider request.
4. Reconnect with one added choice. Confirm the client refreshes its listing and that earlier choices need reselecting on a fresh sign-in.

## Live acceptance checks

1. Inspect each host listing before use. Expect only `get_me`, `microsoft365_discover` and `microsoft365_execute`. Record whether the host honors `_meta["openai/profile"]`, calls automatically or needs explicit `get_me({})`. Check the structured profile against the intended identity in memory. IDs differ across accounts and survive label changes and reconnect. Optional labels can be absent. Reject extra selectors. Stop on a wrong valid profile and record a routing failure. Never retry on the other account.
2. Alternate A, B, A. Discover with `{"topic":"mail.messages"}` on each. Use only an advertised read with its own revision and a controlled synthetic fixture. Verify the expected mailbox marker privately. Swap revisions and require rejection before dispatch. Obtain a cursor from a paged read on A. Repeat its operation and arguments on B with B’s valid revision and A’s cursor. Require denial, then verify the cursor still works on A. If no cursor is available mark that check untested. Check cross-grant approvals and receipts wherever supported.
3. Repeat after token renewal and a cold host restart. Confirm actual refresh and the selected grant on each request with redacted broker evidence. Compare the initial warm listing, results after a grant change, a host refresh and a cold listing. Record stale labels, rights or operations and whether a manual refresh was needed. Cached entries must never retain authority.
4. [Codex logout](https://github.com/openai/codex/blob/rust-v0.179.0/codex-rs/cli/src/mcp_cmd.rs#L682-L695) deletes local credentials. Selective broker revocation and immediate withdrawal on disconnect remain unqualified for this client. Never extract tokens from the keyring. Only with a client supporting individual revocation, revoke A at the broker and verify A cannot read or renew after restart while B remains usable.
5. With separate authorization, withdraw the disposable test identity’s invitation. This affects **both** connections for that identity. Confirm both lose read and renewal access. Verify old revisions remain invalid after eligibility is restored. Arrange this cutoff before local deletion so no orphaned grants remain.
6. Run `codex mcp logout mail_a` and repeat A’s login. Verify consent starts with no selection, cancellation leaves access denied and a fresh grant preserves the profile ID without restoring the old revision. Repeat the authorized cutoff for remaining grants before logging out both entries and retiring the test profile. Follow [operator recovery](recovery.md) if cutoff is uncertain.

Record only host and build versions, test mode, timings, counts and pass/fail/untested for profile handling, routing, isolation, renewal, cache refresh, local deletion, broker cutoff and reconnect. Exclude account identifiers, tool arguments, results and raw traces. Keep single-identity and cross-tenant outcomes separate.
