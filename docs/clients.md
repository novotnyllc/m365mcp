# Qualifying a Microsoft 365 MCP client

Codex CLI 0.179.0 is a candidate based on source and public metadata. Live qualification is pending. Test each plugin, manual server, connector and host version separately. A successful login or a direct protocol test alone cannot establish which credential a host sends.

## Public preflight

With Node 26, substitute the approved staging origin without a trailing slash. The check reads three public JSON documents without credentials or redirects. It never starts sign-in or calls a tool.

```sh
node scripts/test/host.mjs https://staging.example
```

Review the [Codex client document](https://chatgpt.com/oauth/codex/client.json) out of band before each release. Pin that exact HTTPS identifier, native public client, token authentication `none`, response `code` and grants `authorization_code` and `refresh_token`. Accept only `http://127.0.0.1:<port>/callback` or `http://localhost:<port>/callback` with a positive runtime port and no other components. Bind the full redirect, client, resource and S256 challenge to the code. Never discover arbitrary clients or enable dynamic registration.

- [Codex registration](https://github.com/openai/codex/blob/rust-v0.179.0/codex-rs/rmcp-client/src/oauth_client_registration.rs#L51-L124) needs advertised CIMD, public authentication and issuer identification. Return the metadata issuer as `iss` with the original `state` on authorization responses. Without issuer binding Codex chooses a different client identifier and path.
- [The pinned SDK](https://github.com/modelcontextprotocol/rust-sdk/blob/3a03a8418e431cea9329c0956e4f680c99e6047b/crates/rmcp/src/transport/auth.rs#L2139) sends the resource at authorization, code exchange and refresh. Require exactly the advertised MCP URL each time. Omit [oauth_resource](https://github.com/openai/codex/blob/rust-v0.179.0/codex-rs/rmcp-client/src/perform_oauth_login.rs#L837-L841) to avoid a duplicate. Omit explicit client credentials to use CIMD. Request only `mcp`. The exchange omits scope and [refresh can repeat the grant](https://github.com/openai/codex/blob/rust-v0.179.0/codex-rs/rmcp-client/src/oauth/refresh_transaction.rs#L361-L368). Missing scope must never expand rights.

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

With one invited identity, create independent grants for that identity and expect the same profile ID. Leave one grant Off and enable only the approved read on the other. This tests grant isolation only. To qualify simultaneous accounts, repeat with two invited synthetic identities in different organizations. With permission, enable the narrow read on both for the routing test and use distinct synthetic markers. Keep invitation changes and live mailbox data out of the test.

## Observe the host

Use an already authorized native host tool surface with explicit server selection. The CLI administration commands above cannot call tools. If the surface cannot exercise both named entries, mark the run incomplete. Do not export credentials to a separate HTTP client.

1. Inspect each host listing before use. Expect only `get_me`, `microsoft365_discover` and `microsoft365_execute`. Record whether the host honors `_meta["openai/profile"]`, calls automatically or needs explicit `get_me({})`. Check the structured profile against the intended identity in memory. IDs differ across accounts and survive label changes and reconnect. Optional labels can be absent. Reject extra selectors. Stop on a wrong valid profile and record a routing failure. Never retry on the other account.
2. Alternate A, B, A. Discover with `{"topic":"mail.messages"}` on each. Use only an advertised read with its own revision and a controlled synthetic fixture. Verify the expected mailbox marker privately. In the isolation test, check Off hides the operation and rejects execution. Cross-connection revisions, cursors, approvals and receipts must fail before dispatch wherever supported.
3. Repeat after token renewal and a cold host restart. Confirm actual refresh and the selected grant on each request with redacted broker evidence. Compare the initial warm listing, results after a grant change, a host refresh and a cold listing. Record stale labels, rights or operations and whether a manual refresh was needed. Cached entries must never retain authority.
4. Revoke A at the broker while it remains configured. Verify A cannot read or renew even after restart and B is unaffected. [Local logout](https://github.com/openai/codex/blob/rust-v0.179.0/codex-rs/cli/src/mcp_cmd.rs#L682-L695) deletes credentials. It cannot qualify immediate withdrawal on disconnect. Run `codex mcp logout mail_a`, repeat A's login and verify fresh consent starting Off, unchanged profile ID and rejected old revisions. Cancel a fresh authorization after revocation and verify no access returns.
5. Revoke all test grants, confirm denial, then log out both entries and retire the disposable profile. Follow [operator recovery](recovery.md) for any uncertain cutoff.

Record only host and build versions, test mode, timings, counts and pass/fail/untested for profile handling, routing, isolation, renewal, cache refresh, local deletion, broker cutoff and reconnect. Exclude account identifiers, tool arguments, results and raw traces. Keep single-identity and cross-tenant outcomes separate.
