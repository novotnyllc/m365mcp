# Threat model

This document describes how the proxy and Connector for M365 can be attacked, what the code does about it and what risk is left. It covers the design in the `main` branch. For setup and daily use, see the [security overview](index.md) and [operations](../m365/operations.md).

The points that matter most when deciding whether to trust this software are these.

- A person who approves a sign-in they did not start gives the other party everything they tick. The proxy cannot detect that. See [P-02](#p-02).
- Microsoft enforces one of three permission sets, and even the smallest allows some changes. The connector alone enforces the individual abilities a person ticks, by reading each request. See [C-01](#c-01).
- A client and its model can pass on anything they read. Turning off editing and sending does not prevent that. See [C-08](#c-08).
- Writes run as soon as the client sends them. The connector never asks the person to confirm. See [C-09](#c-09).
- Whoever runs an installation, or can deploy code to it, can reach the Microsoft access of every connected person. See [X-01](#x-01) and [X-03](#x-03).
- No independent human security audit has been done.

## 1. Scope, method and limits

### What is covered

| Part | Code | What it does |
| --- | --- | --- |
| The proxy | `packages/broker` | Sits between MCP clients and an API protected by Microsoft Entra. It handles MCP OAuth, Entra sign-in, the consent page and token storage |
| Connector for M365 | `apps/m365` and `packages/graph` | Uses the proxy to give an MCP client delegated access to Microsoft Graph |
| Build and dependencies | `.github/workflows`, `package-lock.json`, `scripts` | Tests, dry-run builds, Entra setup and the optional interpreter build |

Section 4 covers the proxy without assuming Microsoft Graph, so a developer who puts it in front of another API can read it alone. The example in `examples/entra-mcp` is mentioned where it shows how to use the proxy. It is a template and has no deployment.

### Method

The threats were found with STRIDE, which sorts them into spoofing, tampering, repudiation, information disclosure, denial of service and elevation of privilege ([Microsoft's definitions][ms-stride]). STRIDE says little about OAuth redirects, consent or prompt injection, so those come from specific attack scenarios in the [OAuth security best current practice][rfc9700], the [OAuth threat model][rfc6819] and the [MCP security best practices][mcp-best].

### How to read an entry

Each threat has a stable ID. **P** entries concern the proxy, **C** entries the Microsoft 365 connector and **X** entries the platform, deployment and supply chain.

| Label | Meaning |
| --- | --- |
| Line in italics | The STRIDE categories |
| Attack | One concrete way to attempt it |
| Control | What the code or the platform does about it |
| Code | The file and the name of the function, constant or setting |
| Test | The automated test that covers the control. **Untested** means no test in this repository asserts it |
| Remaining risk | What can still happen |

A test here runs against synthetic identity providers, synthetic data and, in some cases, a local copy of the Workers runtime. It shows what the code does. It does not show how Microsoft, Cloudflare or a real browser behaves.

### Limits of this document

This document was written with AI assistance and reviewed by AI models in December 2026. They read the code, its tests and the sources in section 8, and ran local tests with synthetic data. Nothing was run against a deployed Cloudflare installation or the real Microsoft Graph. This was no audit and no penetration test, and no independent person has reviewed the security of the code. AI models can miss flaws that an experienced human reviewer would find.

Where an entry says **untested**, the statement rests on reading the code or on a local run that is not part of the repository. The [published advisory][advisory] describes problems in earlier versions.

These things were not examined.

- Any running installation, including its secrets, invitations, Entra applications, Cloudflare settings and Conditional Access policies.
- Real Microsoft Graph responses to unusual spellings of an address, a query or a body.
- Real browser headers and cookies, and how operating systems hand over custom app addresses.
- Cloudflare behavior that the local runtime does not reproduce, such as routing of requests to the installation's own zone.
- The Workers CPU cost of scanning each part of a large download.
- The source code of third-party packages, Node, the Workers runtime and QuickJS.
- Repository settings on GitHub, such as branch protection, and the process an operator uses to deploy.

## 2. The system

### Terms

- **MCP client.** The app that connects, such as a chat or coding tool, together with the model it uses. Either can run on the person's device or at a provider.
- **Connection.** One approval by one person for one client. It has its own tokens and its own choices.
- **Access token and refresh token.** The proxy gives a client a short-lived access token for calls and a refresh token to get the next one. Both are random strings with no content.
- **Microsoft token.** The access and refresh tokens Entra issues for the API. The proxy stores them.
- **Level.** One Entra application and the set of API scopes that the proxy requires in its token responses.
- **Ability.** One thing a person can tick on the connector's consent page, such as reading mail.
- **Durable Object.** A Cloudflare component that runs in one place at a time and has its own database. One Durable Object holds the state of a whole installation. Cloudflare can stop and restart it at any time.

### Components and trust boundaries

Each outer box is run by a different party, or by several in the case of "Other services". Every arrow that crosses an outer box crosses a trust boundary. The client and its model can run on the person's device or at a provider.

```mermaid
flowchart TB
    accTitle: Components and trust boundaries
    subgraph person["Person's device"]
        browser["Browser"]
    end
    subgraph host["Device or client provider"]
        client["MCP client and model"]
    end
    subgraph others["Other services"]
        tools["The client's other tools"]
        meta["Client metadata host"]
    end
    subgraph cf["Operator's Cloudflare account"]
        entry["Entry Worker"]
        subgraph object["Durable Object"]
            proxy["Proxy"]
            handler["Request handler"]
            db[("Stored records")]
        end
        secrets["Secrets with keys and policy"]
        oidc["Worker identity issuer"]
    end
    subgraph ms["Microsoft"]
        entra["Entra ID"]
    end
    subgraph owner["API owner"]
        api["Your API, or Microsoft Graph"]
    end
    build["Build and deployment"]
    browser -->|"1. sign-in and choices"| entry
    client -->|"2. proxy tokens and calls"| entry
    client <-->|"3. anything it has read"| tools
    entry --> proxy
    proxy --- handler
    proxy --- db
    secrets --> proxy
    oidc --> proxy
    proxy -->|"4. metadata read"| meta
    proxy -->|"5. codes and Worker assertion"| entra
    handler -->|"6. one call with the Microsoft token"| api
    build -->|"7. code and settings"| entry
```

| Boundary | Who is on the other side | What the proxy assumes about input |
| --- | --- | --- |
| 1 Browser | The person, and any site that can open a link | Untrusted until a cookie, a one-time value and a signed Microsoft identity all match |
| 2 Client | Any software on the internet | Untrusted. A valid access token proves only that its holder may use one connection |
| 3 Client's other tools | Outside this system | No control. See [C-08](#c-08) |
| 4 Metadata host | Whoever owns the address a client gives | Untrusted |
| 5 Entra | Microsoft | Trusted for identity after signature and claim checks |
| 6 API | Microsoft for Graph, or whoever runs the adopter's API | Trusted to enforce its permissions. Its content is untrusted |
| 7 Deployment | The operator | Fully trusted |

The proxy, the request handler and the stored records run inside one Worker. There is no internal boundary that would contain a flaw in one of them.

### Sign-in

```mermaid
sequenceDiagram
    accTitle: Sign-in step by step
    autonumber
    actor Person
    participant Client as MCP client
    participant Proxy
    participant Entra as Entra ID
    Client->>Person: Open the authorization address
    Person->>Proxy: GET /authorize with the client, return address and PKCE challenge
    Proxy->>Proxy: Check request headers, limits, client and return address
    Proxy-->>Person: Cookie A and a redirect with one-time value A
    Person->>Entra: Pick an account and sign in for identity only
    Entra-->>Person: Redirect with a code and value A
    Person->>Proxy: GET /oauth/callback with cookie A
    Proxy->>Entra: Redeem the code with a Worker assertion
    Entra-->>Proxy: Signed identity token
    Proxy->>Proxy: Require an invited member
    Proxy-->>Person: Consent page, cookie B and form value B
    Person->>Proxy: POST /oauth/consent with choices and cookie B
    Proxy-->>Person: Cookie C and a redirect with one-time value C
    Person->>Entra: Request exactly one level
    Entra-->>Person: Redirect with a code and value C
    Person->>Proxy: GET /oauth/callback with cookie C
    Proxy->>Entra: Redeem the code with a Worker assertion
    Entra-->>Proxy: Identity token and Microsoft tokens
    Proxy->>Proxy: Require the same person and exactly that level
    Proxy-->>Person: Redirect to the client with a proxy code
    Client->>Proxy: POST /token with the code and PKCE verifier
    Proxy-->>Client: Proxy access and refresh tokens
```

### Entry points

| Address | Caller proves | What it can change |
| --- | --- | --- |
| `/.well-known/...` and `/clients/connection-check.json` | Nothing | Nothing |
| `/register` | Nothing | Stores no registration. Returns it encrypted. Can add one line to the timeline of sign-in steps |
| `/authorize` | Nothing | Stores one unfinished sign-in and can cause one metadata read |
| `/oauth/callback` | Cookie and one-time value | Moves one sign-in forward. The administrator return shows fixed text |
| `/oauth/consent` | Cookie, form value and same-origin request | Moves one sign-in forward |
| `/token` | Code with PKCE verifier, or refresh token, with the client identifier | Creates or renews tokens |
| `/revoke` | A token and its client identifier | Ends one connection |
| `/mcp`, `/mcp/v2`, `/mcp/org` | Access token | Whatever the request handler allows |
| `/download/...` | The address | Uses up one link and streams one file |

The routes are in `Broker.#route` in [oauth.ts].

### Assets

| Asset | Where it is | Why it matters |
| --- | --- | --- |
| Microsoft access and refresh tokens | Encrypted in the Durable Object, and in Worker memory during use | They give a whole level for one person, which is more than the person may have chosen |
| Storage keys and policy | Worker secrets | The keys open every stored record. The policy decides who may connect |
| The Worker's identity | Cloudflare issues it on request at run time | It stands in for the application's credential at Entra |
| Proxy access and refresh tokens | The client. The proxy stores only digests | They let their holder use one connection |
| Client registrations | Inside the client's own identifier, encrypted | They fix the return addresses |
| Download links | The client, for up to five minutes | Each gives one file to whoever opens it first |
| Content from the API | In transit to the client | The data the person wants protected |
| Profile ID | The Durable Object. A handler can pass it to clients, as the connector does | It is random and stays the same for one invited person, so two clients of that person can tell that they serve the same one |
| Diagnostics | Durable Object tables | Counts and a short timeline of sign-in steps, without client or account details |

### Actors

| Actor | Starting position |
| --- | --- |
| Anonymous person on the internet | Can call every public address and register any client |
| Website operator | Can make a visitor's browser open addresses |
| Malicious client | Has a valid registration, and perhaps a connection someone approved |
| Compromised client or misled model | Holds a valid access token with some abilities |
| Local software on the person's device | May read the client's files or listen on a local port |
| Another invited person | Has their own connection in the same installation |
| Sender of content | Can put text or files where the client will read them |
| Operator and anyone with deployment access | Controls code, keys and policy |

## 3. Assumptions and responsibilities

The design depends on these being true.

- Entra signs identity tokens correctly, and the `acct` claim is right about who is a guest.
- Cloudflare keeps Worker secrets, Durable Object storage and Worker identity separate between accounts, and sets `CF-Connecting-IP` at its edge.
- TLS protects every connection. The last step to an app on the person's own device is the exception, because it uses a loopback address or an app address.
- The operator and everyone who can deploy are trusted.
- The person reads the consent page and recognizes a sign-in they did not start.

| Party | Responsible for |
| --- | --- |
| The proxy | Client and return address checks, PKCE, sign-in binding, invitations, exact permission sets, token storage, rotation, revocation, and refusing calls from an ended connection |
| Developer adopting the proxy | The levels and the functions passed to the proxy, which are `resolve`, `renderChoices`, `handle` and the optional `download`. Enforcing anything finer than a level in `handle`. Limiting the size of request bodies there. Keeping the Microsoft token out of results. Escaping HTML in `renderChoices`, and showing the client's details and the requested scopes. Making the API validate the token it receives |
| Operator | The build, deployment access, keys, policy, invitations, edge rate limits, Cloudflare settings, confirming that a change is active, incident response and telling people whose installation it is |
| Tenant administrator | Consent for each application, Conditional Access, disabling accounts, sharing and external forwarding policy, and turning on and reviewing Microsoft 365 and Microsoft Graph logs |
| Person | Starting their own sign-ins, choosing abilities, protecting their device and client, and ending connections they no longer need |
| MCP client | Keeping tokens secret, checking `state` and `iss` on return, using its own PKCE verifier, asking before writes, and limiting what its other tools can send out |
| Microsoft | Identity, consent, issuing only permissions that were granted, and enforcing them in Microsoft Graph |
| Cloudflare | Runtime isolation, secret storage, Worker identity, network protection and the storage service |

If you connect your own organization to an installation someone else runs, that operator has the technical means to use every connected person's access within the levels your administrator approved.

## 4. The proxy

This section applies to any API behind the proxy. "The request handler" means the `handle` function an adopter supplies. Where a control depends on what the adopter builds, the entry says what the example and the connector do.

This is one tool call to an API of your own.

```mermaid
sequenceDiagram
    accTitle: A tool call to your own API
    participant Client as MCP client
    participant Proxy
    participant Handler as Your request handler
    participant Entra as Entra ID
    participant API as Your API
    Client->>Proxy: Request with a proxy access token
    Proxy->>Proxy: Find the connection by the token's digest and check policy and expiry
    Proxy->>Handler: Request without the token, and what the person chose
    Handler->>Handler: Limit the body and decide whether the choice allows this call
    Handler->>Proxy: dispatch
    opt Microsoft token ends within 30 seconds
        Proxy->>Entra: Renew with a Worker assertion
        Entra-->>Proxy: New Microsoft tokens
    end
    Proxy->>Proxy: Check the connection again
    Handler->>API: One call with the Microsoft token
    API->>API: Validate the token and its scope
    API-->>Handler: Result
    Proxy->>Proxy: Check the connection again
    Handler-->>Client: Result, through the proxy
```

### Consent and sign-in

<a id="p-01"></a>
#### P-01 A new client uses an earlier approval

*Elevation of privilege*

- **Attack.** An attacker registers a client and sends an invited person its sign-in address. The person already has a Microsoft session and has approved the proxy's applications before, so Microsoft shows no consent page. If the proxy relied on that, the attacker's client would receive a code without any approval. MCP guidance calls this the [confused deputy problem][mcp-confused].
- **Control.** The proxy shows its own consent page for every sign-in and remembers no earlier approval. The first trip to Microsoft requests only `openid` and `profile`, returns an identity and cannot create a connection. The client, return address and PKCE challenge are stored on the server before the page appears, and the form cannot change them. The first trip also sets `prompt=select_account`.
- **Code.** `Browser.start`, `#login`, `#choices` and `post` in [browser.ts]. `authorizeUrl` in [entra.ts].
- **Test.** "SF1 isolate tabs, require one-use cookie + CSRF, bind both OAuth legs" in [oauth.test.mjs]. "OIDC sign-in discards tokens and pins the next leg without identity hints" in [entra.test.ts]. "One level page after Microsoft sign-in, least access checked, client-bound cancel" in [screen.test.mjs].
- **Remaining risk.** The page is the only approval step once an administrator has consented for the organization. Everything then depends on the person's decision, which is [P-02](#p-02). MCP guidance also asks for [a list of approved clients for each person][mcp-confused] that is checked before the trip to Microsoft. The proxy keeps none and asks at every sign-in. That covers the attack above, and the person sees the page again for a client they already approved.

<a id="p-02"></a>
#### P-02 Consent phishing

*Spoofing, elevation of privilege*

- **Attack.** An attacker starts a sign-in for their own client and sends the address to an invited person with a believable story. The person picks their account, ticks abilities and selects Connect. The attacker's client receives the code, holds the matching PKCE verifier and gets a working connection.
- **Control.** The page shows the verified account and says to continue only if the person started the sign-in, and to close the tab otherwise. Only invited members reach the page. Sign-ins end after ten minutes. The adopter's `renderChoices` writes the choices, so it decides what they say and what starts selected. The connector starts with nothing ticked. The example has one level and starts with it selected.
- **Code.** `start` in [messages.ts], `screen` in [screen.ts], `browserLifetime` in [grants.ts].
- **Test.** The notice is asserted in "A client without published metadata registers itself, including with an app scheme" in [any-client.test.mjs]. The ten-minute end is asserted in "SF5 code, browser, earlier upstream, access, idle and absolute expiry at equality without cleanup" in [state.test.mjs]. The connector's unticked start is asserted in "every ability is one unticked box with plain words, and scope names stay in the technical details" in [consent.test.ts]. Whether people act on the notice is **untested**.
- **Remaining risk.** High impact if it succeeds, because the attacker gets everything the person chose for up to 90 days. The proxy sees a valid client, a valid person and a valid approval. Keep the invitation list short. The default proxy policy can also limit the levels offered. M365 shows all choices, so tenant administrators should review application grants and user consent settings in Entra.

<a id="p-03"></a>
#### P-03 Impersonated client names

*Spoofing*

- **Attack.** An attacker registers a client named after a well-known app. A second variant uses the real app's metadata address as the client identifier and listens on a local port, which works when that app allows loopback return addresses.
- **Control.** Names are cleaned of control characters, direction marks and parentheses, cut to 64 characters and escaped. The proxy builds a list with the client's name, the host its metadata came from and the exact return address, and passes it, already escaped, to the adopter's page as `details`. The adopter decides where it appears. The example shows it openly. The connector puts it under **Technical details**, which is closed at first.
- **Code.** `describe` in [clients.ts], `technical` in [browser.ts], `renderChoices` in [consent.ts].
- **Test.** "The technical details keep the exact return address for lookalike, international and long ones" and "A published client must name itself, and every rejection has a visible reason" in [any-client.test.mjs]. That the connector keeps the list inside the closed part is asserted in "every ability is one unticked box with plain words, and scope names stay in the technical details" in [consent.test.ts].
- **Remaining risk.** MCP guidance says a consent page must [name the client, show the return address and display the API scopes requested][mcp-confused], and must [clearly display the host of the return address][mcp-authsec]. An adopter who shows `details` openly and lists the scopes meets that. The proxy does not check whether the page does. The connector departs from it as a deliberate usability decision. The names are chosen by the client, and few people can judge a return address, so its page puts the question people can answer first, which is whether they started this. It describes each ability in plain words, and the Microsoft permission names sit in the same closed part. The cost is real. A person who would have noticed a strange name or host does not see it unless they open the details. Neither page gives an extra warning when a client accepts only loopback addresses, which the same guidance recommends.

<a id="p-04"></a>
#### P-04 Finishing a sign-in that another person started

*Spoofing, elevation of privilege*

- **Attack.** An attacker starts a sign-in in their own browser, signs in to Microsoft, stops before the callback loads and sends that callback address to someone else. Or the attacker captures a person's callback address and opens it first. The aim is to attach one person's identity to another's sign-in.
- **Control.** Each step has its own random value and its own cookie. A step runs only when the browser presents the cookie for that value, and the record is deleted as soon as those checks pass. An attempt with the wrong cookie leaves it in place until it expires. The second trip to Microsoft uses a new `state`, `nonce` and PKCE verifier. The person returned by the second trip must be the one who saw the page. Cookies use the `__Host-` prefix, `Secure`, `HttpOnly` and `SameSite=Lax`.
- **Code.** `Browser.#take`, `#save` and `callback` in [browser.ts]. `Vault.consume` in [state.ts].
- **Test.** "SF1 isolate tabs, require one-use cookie + CSRF, bind both OAuth legs" and "SF1 a provider decline or failed exchange expires only the bound callback cookie" in [oauth.test.mjs]. The `__Host-` prefix is **untested**.
- **Remaining risk.** MCP guidance says the `state` cookie [must not be set before the person approves][mcp-confused]. The proxy sets one earlier, because the page needs a verified account. That first cookie can only lead to the page. The cookie for the trip that can create a connection is set after approval. `SameSite=Lax` follows the same guidance and lets the cookie travel on Microsoft's redirect back.

<a id="p-05"></a>
#### P-05 Forged approvals and page injection

*Tampering, elevation of privilege*

- **Attack.** A website submits the consent form for a visitor, puts the page in a hidden frame and steals a click, or gets script into the page through a client name, account name or organization label.
- **Control.** The form needs a one-time value, the matching cookie and an `Origin` header equal to the proxy's own origin. The page cannot be framed. A content security policy blocks everything by default and allows only the page's own style and script through a random nonce. All text from clients and Microsoft is escaped. The page that Microsoft opens after an administrator grants consent shows one fixed text and no value from its address, because anyone can make a link that looks like a successful grant. It says that it cannot confirm consent.
- **Code.** `Browser.post` in [browser.ts]. `browserSecurity`, `escape` and `screen` in [screen.ts]. `adminReturn` in [oauth.ts].
- **Test.** "SF1 isolate tabs, require one-use cookie + CSRF, bind both OAuth legs" in [oauth.test.mjs]. "Browser clients can use the public and bearer endpoints from any origin, but not the consent form" in [any-client.test.mjs]. "Browser errors and admin instructions stay separate from protocol errors and untrusted parameters" in [screen.test.mjs]. "Administrator returns show static instructions without exercising the user session or storage" in [oauth.test.mjs]. The `X-Frame-Options` and `Referrer-Policy` headers are **untested**.
- **Remaining risk.** Pages with a form leave out the `form-action` rule. [Some browsers][mdn-form-action] also apply it to redirects after the form is sent, which would block some clients. If someone found a way to inject HTML, that rule would not limit where a form could go. HTML and script from an adopter's `renderChoices` and `choiceAssets` run with full trust on this page.

### Return addresses and codes

<a id="p-06"></a>
#### P-06 Sending a code to the wrong address

*Information disclosure*

- **Attack.** An attacker changes `redirect_uri` to an address they control, using user information, a fragment, a lookalike host, encoded dots, a dangerous scheme or an address that a browser would resolve against the proxy.
- **Control.** The return address must equal one the client declared, compared as written. Only the port of an `http` loopback address may differ, which [RFC 9700][rfc9700] allows for native apps. The code does not check that the client is one. Plain `http` is limited to loopback. Fragments, backslashes, user information, a list of unsafe schemes and addresses that already carry `code`, `state`, `iss` or `error` are refused. A request with a bad client or return address shows an error and never redirects.
- **Code.** `validRedirect`, `matches` and `authorization` in [clients.ts].
- **Test.** "SF1 reject bad redirects, client, method, resource and duplicates before storage" in [oauth.test.mjs]. "Registration refuses unsafe return addresses and malformed bodies" and "Return addresses match as the client wrote them, with any loopback port" in [any-client.test.mjs].
- **Remaining risk.** The scheme list blocks known dangerous schemes. Any other app scheme is accepted, so a new operating system handler could be reached after the person acts on the page. Whoever controls a client's metadata document controls its return addresses.

<a id="p-07"></a>
#### P-07 Another local app receives the code

*Information disclosure, spoofing*

- **Attack.** Malware on the person's device listens on the loopback port or registers the same app scheme as a real client and receives the redirect. Or it starts a sign-in itself as the built-in **Connection check** client, which is meant for operators and accepts any port on `127.0.0.1`.
- **Control.** S256 PKCE is required, so a code is useless without the verifier held by the app that started the sign-in. Codes last at most 60 seconds and work once. The page tells the person when the sign-in is a connection check, and those connections end two hours after the code is exchanged, even when they are renewed.
- **Code.** `authorization`, `checkPath` and `checkDocument` in [clients.ts]. `Authority.issue`, `exchange` and `checkLifetime` in [grants.ts].
- **Test.** "SF5 failed code proof is harmless, proven replay revokes the winner" in [oauth.test.mjs]. "SF1 duration and local operator warning appear only for Connection check in every locale" and "SF5 Connection check expires exactly two hours after exchange despite rotation and restart" in [clients.test.mjs].
- **Remaining risk.** If the malware starts the sign-in itself, it holds the verifier and PKCE does not help. That becomes [P-03](#p-03). With Connection check the name is genuine, so only the notice can warn the person. `localhost` is accepted next to the loopback IP addresses because clients use it, although [RFC 8252][rfc8252] recommends the addresses. The same RFC says a server should [refuse app schemes without a period][rfc8252-84], because two apps can easily claim the same short name. The code accepts them, since some desktop clients use such schemes. The MCP specification goes further and says return addresses must be [`localhost` or HTTPS][mcp-authsec].

<a id="p-08"></a>
#### P-08 The proxy forwards people to a hostile site

*Spoofing*

- **Attack.** An attacker registers a client whose return address is a phishing page and sends a sign-in link on the proxy's own domain. The person cancels, either at Microsoft or on the consent page, and lands on the phishing page. [RFC 9700 section 4.11.2][rfc9700] describes this.
- **Control.** The proxy redirects only to a declared address and only after a reply from Microsoft or an action on the page. Invalid requests show an error page. No silent mode exists.
- **Code.** `Browser.#finish` and `callback` in [browser.ts].
- **Test.** "One level page after Microsoft sign-in, least access checked, client-bound cancel" in [screen.test.mjs] and "SF1 a provider decline or failed exchange expires only the bound callback cookie" in [oauth.test.mjs] show the redirect. "SF1 reject bad redirects, client, method, resource and duplicates before storage" in [oauth.test.mjs] shows that invalid requests do not redirect.
- **Remaining risk.** Cancelling still redirects. The RFC recommends automatic redirects only to addresses the server trusts, and this proxy accepts any client. A person who cancels at Microsoft needs no invitation for this to happen.

<a id="p-09"></a>
#### P-09 Stolen or replayed authorization codes

*Spoofing, elevation of privilege*

- **Attack.** An attacker obtains a proxy code from a log, a referrer or browser history and redeems it, or redeems it again after the real client has.
- **Control.** Redeeming needs the same client identifier, return address and PKCE verifier. A wrong attempt changes nothing. Redeeming the same code again with a correct proof ends the connection it created. Issuing tokens and deleting the code happen in one transaction. Codes are stored as digests.
- **Code.** `Authority.exchange` in [grants.ts].
- **Test.** "SF5 failed code proof is harmless, proven replay revokes the winner" in [oauth.test.mjs]. "SF5 failed token issuance commits neither a partial family nor a consumed code" in [state.test.mjs]. "SF5 wrong client cannot consume a code, rotate, revoke or trigger replay retirement for" in [clients.test.mjs].
- **Remaining risk.** Low. An attacker needs both the code and the verifier within a minute.

<a id="p-10"></a>
#### P-10 Mixing up authorization servers

*Spoofing*

- **Attack.** A client talks to several servers. A hostile one tricks it into sending a code from this proxy to the hostile server's token endpoint.
- **Control.** Every response to a client, including a cancellation, carries `iss`, and the metadata announces it, as [RFC 9207][rfc9207] describes. PKCE limits what a leaked code is worth. In the other direction, the proxy has one identity provider. An `iss` in Microsoft's response must match the configured tenant and the signed identity token.
- **Code.** `Browser.#finish` in [browser.ts], `metadata` in [clients.ts], `redeem` in [entra.ts].
- **Test.** "SF1 discovery advertises exact resource, public clients, PKCE, issuer and registration" and "SF2 membership invitation, tenant and level choices fail closed" in [oauth.test.mjs]. "invalid callback, PKCE, leg or resource never reaches Entra" in [entra.test.ts]. The issuer comparison is asserted in "only a correctly signed member in the expected tenant and account can redeem" in [entra.test.ts].
- **Remaining risk.** The client must check `iss` and `state`, and the proxy cannot see whether it does. A response from Microsoft without `iss` is accepted. The issuer inside the signed token is always checked.

### Tokens

This is how a client renews its tokens. The proxy contacts Entra only when the stored Microsoft token has 15 minutes or less left.

```mermaid
sequenceDiagram
    accTitle: Token renewal
    participant Client as MCP client
    participant Proxy
    participant Entra as Entra ID
    Client->>Proxy: POST /token with a refresh token and client identifier
    alt Refresh token was already used
        Proxy->>Proxy: End the connection
        Proxy-->>Client: Refused
    else Refresh token is current
        opt Microsoft token has 15 minutes or less left
            Proxy->>Entra: Microsoft refresh token and a Worker assertion
            Entra-->>Proxy: New Microsoft tokens and identity token
            Proxy->>Proxy: Require the same person, membership and scope set
        end
        Proxy->>Proxy: Mark the refresh token as used and store digests of a new pair
        Proxy-->>Client: New access and refresh tokens
    end
```

<a id="p-11"></a>
#### P-11 A stolen access token

*Spoofing*

- **Attack.** Someone copies an access token from the client's files, memory or logs and calls `/mcp`.
- **Control.** Tokens are 256-bit random strings. They last at most 15 minutes, and less when the Microsoft token ends sooner. They are accepted only in the `Authorization` header. The connection is checked again before each call goes out and before its result is released.
- **Code.** `Authority.#tokens` and `#grant` in [grants.ts]. `Broker.#mcp` in [oauth.ts].
- **Test.** "SF5 code, browser, earlier upstream, access, idle and absolute expiry at equality without cleanup" and "SF5 concurrent renewal is serialized and revoked reads never dispatch or release" in [state.test.mjs]. Refusing a token sent in the address or a body, and the last check before a result is released, were inspected in the code and are **untested**.
- **Remaining risk.** Anyone who holds the token can use the connection until it expires or is ended. Tokens are not tied to a device or key. Renewing issues a new access token, and earlier ones keep working until their own expiry. When a client renews more than 64 times within that period, the oldest stop sooner. An upgrade from a version without a [sealed list of tokens](#p-20) also keeps only the latest 64.

<a id="p-12"></a>
#### P-12 A stolen refresh token

*Spoofing, elevation of privilege*

- **Attack.** Someone copies a refresh token and renews it. The client identifier they also need is public.
- **Control.** Each refresh token works once and is replaced. Using a spent one again ends the connection for everyone, which is the rotation method in [RFC 9700 section 4.14][rfc9700]. The encrypted connection record names the one refresh token that works now, so a spent one stays unusable even if the row that marks it is deleted or changed. Tokens are bound to the client identifier and stored as digests. They end after 30 days without use. An ordinary connection ends 90 days after its code was exchanged in any case, and one made by the built-in Connection check after two hours.
- **Code.** `Authority.refresh`, `#replay` and `#tokens`, and `issued`, in [grants.ts]. `Vault.retireGeneration` in [state.ts].
- **Test.** "SF5 single-use refresh, client and resource binding, proven replay and restart" and "SF5 replay of a spent refresh or redeemed code cannot revoke another connection" in [state.test.mjs]. "A refresh token stays spent when its marker is deleted or turned back, and an intact marker still ends the connection" in the same file covers changed rows. The lifetimes are asserted in "SF5 code, browser, earlier upstream, access, idle and absolute expiry at equality without cleanup" in [state.test.mjs] and "SF5 Connection check expires exactly two hours after exchange despite rotation and restart" in [clients.test.mjs].
- **Remaining risk.** Detection needs the real client to try again. If the thief renews first and the real client never returns, the thief keeps access for up to 90 days from the original approval. Someone who can write to storage can delete the row that marks a spent token. The token is then still refused, but its use no longer ends the connection. See [P-20](#p-20). There is no grace period, so a client that loses the reply to a renewal and repeats the request ends its own connection. The RFC leaves lifetimes to the server. An operator who wants shorter ones must change the values in [grants.ts].

<a id="p-13"></a>
#### P-13 Tokens meant for another service

*Spoofing, elevation of privilege*

- **Attack.** A caller presents a Microsoft token, or a token from another server, to `/mcp` and hopes it is forwarded.
- **Control.** At `/mcp` the proxy accepts only a string whose digest is stored as one of its own access tokens, so a token from elsewhere does not match. It never forwards what the client sent. The API receives a separate Microsoft token that was issued to the proxy's application. A `resource` value, when present, must name one of this installation's MCP addresses.
- **Code.** `Broker.#mcp` in [oauth.ts], `Authority.authenticate` in [grants.ts], `isResource` and `binding` in [clients.ts].
- **Test.** "workerd orders standalone SQLite grants and dispatches through the private binding" in [binding.test.mjs] presents an API token to the proxy and gets 401. "Every address describes itself and shares one server" in [any-client.test.mjs] covers `resource`.
- **Remaining risk.** The MCP specification requires clients to [send `resource`][mcp-auth]. The proxy accepts requests without it, because all its tokens are for one server. The three MCP addresses are aliases, so a token obtained through one works at the others. That was inspected in the code and is **untested**.

<a id="p-14"></a>
#### P-14 A Microsoft token reaches the client

*Information disclosure*

- **Attack.** An error message, a result or a header includes the Microsoft token, or a flaw in the request handler returns it. The holder could then call the API directly, outside every check the proxy makes.
- **Control.** The object given to the request handler has no property that holds the token. The token is passed only to a function that prepares one outgoing request. Errors from Entra, and errors a handler throws, become fixed codes. The connector adds its own scan, described in [C-10](#c-10).
- **Code.** `Grant.dispatch` in `Authority.#grant` in [grants.ts]. `failure` in [oauth.ts]. `request` in [entra.ts].
- **Test.** "interaction errors are distinct from outages and never include provider details" in [entra.test.ts]. "reconstructs the exact private request and projects the result without caller credentials" in [backend.test.ts]. That the handler's object holds no token was inspected in the code and is **untested**.
- **Remaining risk.** An adopter's handler receives the token inside `dispatch` and could leak it. A reply that a handler returns is passed on as it is.

### Identity and separation

<a id="p-15"></a>
#### P-15 Uninvited people, guests and other tenants

*Spoofing, elevation of privilege*

- **Attack.** Someone signs in from a tenant that is not enrolled, as a guest in an enrolled tenant, as an uninvited member, or with a forged or misdirected identity token.
- **Control.** The proxy verifies the token's signature with the tenant's own keys, the RS256 algorithm, issuer, audience, expiry, nonce and tenant. The person must be listed by object ID. The `acct` claim must say member, and a missing claim is refused. Names and email addresses are used only for display, as [Microsoft advises][ms-idtoken].
- **Code.** `verify` and `redeem` in [entra.ts]. `Authority.invited` in [grants.ts].
- **Test.** "only a correctly signed member in the expected tenant and account can redeem" and "a second allowed organization gets its own authority, signing keys and reviewed ceiling" in [entra.test.ts]. "SF2 membership invitation, tenant and level choices fail closed" in [oauth.test.mjs]. Refusing an identity token signed with another algorithm was inspected in the code and is **untested**.
- **Remaining risk.** A wrong object ID in the policy invites the wrong person. The application must be registered to send `acct`, which is an [optional claim][ms-optional]. Without it nobody can sign in.

<a id="p-16"></a>
#### P-16 Crossing between people, clients or connections

*Information disclosure, elevation of privilege*

- **Attack.** One connected person or client tries to use, renew, end or read another connection by changing a header, identifier or parameter.
- **Control.** The access token alone selects the connection, and the client and person come from the stored record. No header or parameter can select an account. Refresh and revocation need the client identifier that obtained the token. An unknown token gets an empty success from `/revoke`, as [RFC 7009][rfc7009] describes. A token of another client gets the same reply, so the caller learns nothing.
- **Code.** `Authority.authenticate`, `refresh` and `revoke` in [grants.ts].
- **Test.** "SF1 clients cannot take over each other’s grants via client-supplied headers" in [clients.test.mjs]. "SF5 revoke access or refresh independently of token hint. Unknown is indistinguishable" and "Each level signs in, redeems and renews with its own application, at the same time and in isolation" in [state.test.mjs].
- **Remaining risk.** All connections share one Durable Object, which runs as a single instance, and one set of keys. The separation is made by the code. A flaw that lets an attacker run code or SQL there would reach everyone.

<a id="p-17"></a>
#### P-17 Access that outlives a change

*Elevation of privilege*

- **Attack.** A person is removed, their Entra account is disabled or a level is withdrawn, and their client continues to work.
- **Control.** A policy change is deployed as a new version. The Durable Object applies it when it starts on that version, before it answers any request there. It then ends connections of people who are no longer invited and of levels no longer offered. M365 uses the same levels for all invited members. Legacy invitation scope lists no longer restrict new sign-ins. Restoring an invitation after that does not bring them back. Each time the proxy renews with Entra, it requires the same person, membership and exact permissions, and ends the connection if Microsoft says interaction or consent is needed.
- **Code.** `Vault.reconcile` in [state.ts]. `Authority.#reconcile`, `#renew` and `#permits` in [grants.ts].
- **Test.** "SF5 invitation cutoff revokes all affected grants and pending codes even after rollback", "SF5 transient outage does not retire a grant, verified membership or minimum scope loss does" and "SF5 policy updates keep a level that is still offered and never revive one that was withdrawn" in [state.test.mjs]. These tests start the object again for each policy. The delay on the deployed platform is **untested**.
- **Remaining risk.** Uploading a policy does not end anything by itself. Cloudflare [releases new versions gradually][cf-do-updates], and an active Durable Object can keep running the earlier version, by default for [up to five minutes][cf-do-strategy]. A gradual deployment can extend that. Until the object restarts on the new version, the connections of a removed person keep working. An object can also skip a version that is replaced quickly, so a restrictive policy may never be applied, and the connections it was meant to end then continue. The operator has to [confirm that the change is active](../proxy/operate.md#confirm-that-a-change-is-active) before relying on it or replacing it. Disabling an account in Entra takes effect here when the proxy next renews with Entra, or sooner if the API itself refuses the token. A client renewing its proxy tokens does not trigger that while the stored Microsoft token has more than 15 minutes left. Microsoft access tokens last [60 to 90 minutes by default][ms-access]. Ending a connection deletes the stored Microsoft tokens and does not revoke them at Microsoft. An administrator can call [`revokeSignInSessions`][ms-revoke], which invalidates the person's refresh tokens for all applications and their browser session cookies. Microsoft says it can take a few minutes. Plan for an access token that was already issued to work until it expires. Connecting again with less leaves earlier connections active, and there is no page where a person can list their connections.

<a id="p-18"></a>
#### P-18 A Microsoft token with other permissions than the level

*Elevation of privilege*

- **Attack.** A person has consented to an extra permission on one of the applications, or a registration was widened, and Entra answers with more scopes than the level promises.
- **Control.** Each level has its own Entra application. Each time Entra issues tokens, the proxy compares the API scopes in the response with the level's list and requires them to be equal. One missing, extra or foreign scope ends the attempt or the connection. Identity scopes such as `openid` and `email` are left out of the comparison. The application for the second trip comes from the stored record, and no request can choose it.
- **Code.** `credential` in [entra.ts]. `Authority.config` and `#permits` in [grants.ts].
- **Test.** "Only the exact permissions of the level are accepted for" and "A code or token from another level’s application, and a changed application, are refused" in [state.test.mjs].
- **Remaining risk.** The check reads the scope list in the response. The access token itself is treated as opaque, which is how [Microsoft tells clients to treat it][ms-access]. A Microsoft refresh token is [bound to the person and the application, and is not tied to one API][ms-refresh]. The proxy only ever asks for the level's scopes with it. Someone who took it together with the Worker's identity could ask for anything else that application has been granted. A person whose extra consent appears in the response cannot connect at that level until the consent is removed.

### Storage and keys

<a id="p-19"></a>
#### P-19 Reading stored credentials

*Information disclosure*

- **Attack.** Someone obtains an export or backup of the Durable Object database.
- **Control.** Microsoft tokens, identities, choices, unfinished sign-ins and download targets are stored in the table `broker_records`, encrypted with AES-256-GCM and a fresh random value for each record. Proxy tokens, codes and links are stored only as SHA-256 digests of values that contain a 256-bit random string. The connection record repeats the digests of its current tokens inside the encryption. The keys are in Worker secrets, outside the database. Cloudflare also [encrypts Durable Object data at rest][cf-do-security].
- **Code.** `Keyring.seal`, `Vault.put` and `Vault.recordToken` in [state.ts].
- **Test.** "SF6 seal credentials and identity, reject swapped rows, rotate key, keep one profile per invitation" in [state.test.mjs].
- **Remaining risk.** Someone with both the database and the keys can read everything, and one Cloudflare account holds both. Some columns are readable, including record types, times and a digest of tenant and object ID. The table `broker_profiles` holds that digest for every invited person, with their random profile ID. The digest uses no key. Someone who can read the database and knows or lists an organization's object IDs could tell who is invited and who is connected.

<a id="p-20"></a>
#### P-20 Changing stored records

*Tampering*

- **Attack.** Someone who can write to the Durable Object's storage, without holding a storage key, swaps one person's encrypted record into another's row, extends an expiry, changes an owner or adds a token row of their own.
- **Control.** Records in `broker_records` are sealed. The encryption also authenticates the record's ID, type, connection, owner, expiry and key ID, together with the issuer address, the installation's main application and the API. A sealed record that has been moved or edited does not open. Each connection record also holds the list of access and refresh tokens that work now, with their kind and expiry. A row in `broker_tokens` only helps to find the connection. A token is accepted only when its row matches that sealed list, so an added row or a changed kind, connection, generation or expiry is refused. The digest of a refresh token includes the client identifier, which binds it to its client. Records from versions without such a list get one at the first start after the upgrade, from the rows stored at that moment. The list takes the refresh token and the latest 64 access tokens, so that a client that renewed very often cannot make the record too large to save. Older access tokens end then. If such a record appears later, its tokens are refused until the next start. The sealed record itself says whether that has happened, so changing the readable marker in `broker_policy` does not repeat it. The rows in `broker_profiles` and `broker_policy` have no such protection.
- **Code.** `Vault.#aad`, `Vault.storedTokens` and the `Keyring` constructor in [state.ts]. `issued`, `Authority.#tokens` and `Authority.#reconcile` in [grants.ts].
- **Test.** "SF6 seal credentials and identity, reject swapped rows, rotate key, keep one profile per invitation" in [state.test.mjs] swaps a record's content. "A sealed record is refused after its owner or expiry is edited" in the same file edits its columns. "SF6–7 count record authentication failure and admission without exposing details" in [signals.test.mjs] damages it.
    - Token rows are covered in [state.test.mjs] by "A planted token row is refused, also after a restart and a policy change", "A token row is refused after any change to its expiry, connection, generation or kind", "Connections from a build that did not seal its tokens keep them, and rows planted after the upgrade are refused", "Tokens issued by the previous build during a rollback work after the next upgrade", "An earlier copy of a sealed connection brings back only the tokens it lists" and "A record sealed by the previous build that appears after the start is refused".
    - The list is checked again while a call or a renewal is running. "A grant in use ends when its access token leaves the sealed list" and "A renewal is withheld when its refresh token row no longer matches the sealed list" in [state.test.mjs] cover this.
    - The limit on earlier access tokens is covered in [state.test.mjs] by "A sealed record holds a bounded number of earlier access tokens" and "An upgrade keeps only the newest access tokens and the refresh token, and a renewal after it drops no more".
    - "A damaged connection record stops the start until it is repaired, removed or expired" in [state.test.mjs] covers damage.
    - Changes to `broker_profiles`, rows added to end a connection, and accepting a restored record from before the upgrade at the next start are **untested** in the repository.
- **Remaining risk.**
    - Rows that exist at the first start after the upgrade are accepted as they are, because nothing shows who wrote them. A row that someone planted before the upgrade keeps working until the connection ends. The same applies to rows planted while an earlier version runs after a rollback. An operator who suspects this can [end every connection](../proxy/operate.md#change-access) once after the upgrade.
    - An older copy of a sealed record is still authentic. Someone who kept one can put it back together with the matching rows, and the tokens it lists then work again until their expiry. See [X-08](#x-08).
    - A copy sealed by a version without the list is worse, because the next start accepts the rows stored next to it, including a planted one. Such a copy stops working at the expiry sealed into it, which is at most 30 days after the last renewal that version made. It also stops working when the key that sealed it is removed, so [replacing the storage key](../proxy/operate.md#rotate-storage-keys) after the upgrade ends this earlier.
    - Someone who can write to storage can still end connections by deleting records or by adding or changing a row that marks a token or code as used. They can delete the rows that mark spent refresh tokens, which turns off the replay detection in [P-12](#p-12) without making those tokens usable.
    - They can change the random profile ID in `broker_profiles` that a client sees for a person, or delete the row. The identity and the Microsoft tokens come from the sealed record, so this does not change whose data is reached.
    - All of this needs write access to the storage, which is access at the level of the Cloudflare account or the operator. Someone with that access can often deploy code as well, which gives them everything. See [X-01](#x-01).
    - A damaged connection record makes the Durable Object refuse to start, which stops the whole installation until the record is repaired, removed or expires.

<a id="p-21"></a>
#### P-21 Key exposure, rotation and loss

*Information disclosure, denial of service*

- **Attack.** A storage key leaks, or an operator removes a key while records still depend on it.
- **Control.** Several keys can be configured, with one active. When the Durable Object starts with a new active key, it encrypts every sealed record under another key again. The old key can be removed after that. The list of working tokens is part of the connection record, so it moves to the new key as well.
- **Code.** `Keyring` and `Vault.reconcile` in [state.ts].
- **Test.** "SF6 seal credentials and identity, reject swapped rows, rotate key, keep one profile per invitation", "A key can be removed after rotation, and removing it earlier stops the start until it is back" and "An unfinished sign-in under a removed key stops the start for at most ten minutes" in [state.test.mjs]. These run in Node with a local database. Rotation on the deployed platform is **untested**.
- **Remaining risk.**
    - Removing a key before its records are converted makes the Durable Object refuse to start. Nothing is exposed, and nobody can connect until the key is restored. To drop a leaked key, first upload a policy with no tenants while the key is still present, and [confirm that the change is active](../proxy/operate.md#confirm-that-a-change-is-active). That ends every connection. Then make a new key active while the leaked one is still present, confirm that too, and only then remove the leaked key. A closed policy does not stop anonymous callers from starting a sign-in, and each start stores a record under the active key for up to ten minutes. Replacing the key in one step can therefore stop the object from starting until those records expire. The [rotation steps](../proxy/operate.md#rotate-storage-keys) give the full order.
    - Rotation does not protect a copy of the database someone already took.
    - Client registrations stay valid until their key is removed, and those clients must then register again.
    - The active key also produces the digest of network addresses described in [P-25](#p-25), so a key change restarts those counts once. Using one key for two purposes departs from [NIST SP 800-57][nist-57].
    - [NIST SP 800-38D][nist-38d] limits one AES-GCM key with random values to 2^32 encryptions. Open registration uses the same key, so anonymous callers can use up that allowance. At the [soft limit of 1,000 requests a second][cf-do-limits] for one Durable Object this would take about 50 days of constant traffic. Past the limit, the chance of a repeated random value is higher than the standard accepts. The code does not count encryptions.

### The Worker's identity

<a id="p-22"></a>
#### P-22 Another workload signs in as the proxy

*Spoofing*

- **Attack.** A different Worker, a preview deployment or another Cloudflare account obtains an assertion that Entra accepts for the proxy's applications.
- **Control.** The applications have no secret or certificate. Entra trusts one issuer, which is one Cloudflare account, and one subject, which is one Worker, through a [federated credential][ms-fic]. Before each token request the proxy also requires that issuer and subject, the expected audience, the `deployed` marker and a five-minute lifetime. Cloudflare gives previews a [different subject and marker][cf-oidc]. Without these settings the proxy starts only when nobody is invited.
- **Code.** `hasWorkerPins` and `request` in [entra.ts]. The `Authority` constructor in [grants.ts].
- **Test.** "SF3 blocks unpinned or invalid Worker identities before every token POST for" in [entra.test.ts]. "SF3 permits unpinned bootstrap only while there are no invitations" in [state.test.mjs]. Refusing an assertion that lasts longer than five minutes was inspected in the code and is **untested** in the proxy.
- **Remaining risk.** Any code deployed to that Worker gets its identity. The proxy does not verify the assertion's signature, which Entra does. When several Workers need a provider such as Azure, Cloudflare recommends a [separate gateway Worker][cf-gateway], which keeps the assertion and the resulting tokens away from application code. Here one Worker does both, so a flaw in the request handler sits next to the credential.

### Abuse by anonymous callers

<a id="p-23"></a>
#### P-23 Using client metadata reads to reach internal services

*Information disclosure, elevation of privilege*

- **Attack.** An attacker gives a client identifier that points to a private address, a cloud metadata service or a protected host in the operator's own zone, so that the proxy sends the request.
- **Control.** The identifier must be an HTTPS address in its canonical form, at most 2,048 characters long, with a host name that contains a period, a path and no port, user information or fragment. IP addresses, plain `localhost` and the proxy's own origin are refused. Redirects are refused. The request carries no credential and no input besides the address. The reply must be JSON of at most 16 KiB that names itself. The caller never receives the document. The client name in it, cut to 64 characters, and its host appear on the consent page. Cloudflare [blocks private and loopback destinations][cf-fetch] for deployed Workers. The `global_fetch_strictly_public` flag sends requests for the operator's own zone [through its public front door][cf-flags].
- **Code.** `published` in [clients.ts]. `compatibility_flags` in [apps/m365/wrangler.jsonc] and [gateway/wrangler.jsonc].
- **Test.** "A published client must name itself, and every rejection has a visible reason" in [any-client.test.mjs]. The presence of the flag is asserted in "the Workers runtime streams a large file unchanged and reports a file that was cut short" in [download.test.mjs] and in "workerd orders standalone SQLite grants and dispatches through the private binding" in [binding.test.mjs]. The effect of the flag is **untested**, because the local runtime does not apply it. The refusal of real redirects is **untested**.
- **Remaining risk.** The proxy does not resolve names and does not refuse special-use names such as those under `.internal` or `.localhost`. Protection against a name with a private address is Cloudflare's. The error a caller gets shows whether the address returned a valid document. An adopter who omits the flag loses the zone protection.

<a id="p-24"></a>
#### P-24 Exhausting metadata reads or aiming them at others

*Denial of service*

- **Attack.** An attacker names slow metadata addresses to hold every read, or uses the proxy to send many requests to a third party.
- **Control.** At most 16 reads run at once, and at most 2 for one source when Cloudflare's address header is present. The count is kept in memory. Each read stops after 5 seconds and 16 KiB. The request asks for JSON.
- **Code.** `lookups` and `published` in [clients.ts]. `boundedText` in [body.ts].
- **Test.** "SF7 one source cannot hold every client metadata read" in [oauth.test.mjs]. The document size is covered by "A published client must name itself, and every rejection has a visible reason" in [any-client.test.mjs]. The 5-second limit is **untested**.
- **Remaining risk.** Eight sources together can hold all 16 reads. The limit counts reads in progress, so one source can still cause a steady stream of short reads. Documents are not cached, although [MCP guidance][mcp-reg] recommends caching. Reading the document for every sign-in avoids a stale copy in the proxy and costs one request each time. Without the address header only the total applies. The host of a document can see when a sign-in for that client starts. An edge rate limit on `/authorize` is the operator's control for all of this. The project recommends one and does not configure it.

<a id="p-25"></a>
#### P-25 Filling the sign-in slots

*Denial of service*

- **Attack.** An anonymous caller starts sign-ins and never finishes them, until nobody else can start one.
- **Control.** At most 192 unfinished sign-ins can wait for Microsoft to identify the person, and 16 of them can come from one source. A further 64 places are kept for people who are already identified. Each ends after ten minutes. A source is one IPv4 address or one IPv6 /48 network, taken from `CF-Connecting-IP`. Values that are not an address share one count. The address is stored only as a keyed digest. Existing connections are not affected.
- **Code.** `sourceLimit`, `network`, `Vault.source` and `admit` in [state.ts].
- **Test.** "SF7 one source cannot hold the public slots, and its address is not stored", "SF7 addresses that cannot be read share one count" and "SF7 a saturated public pool cannot consume the slots reserved for authenticated work" in [oauth.test.mjs]. The total of 256 is asserted in "SF7 total admission remains bounded even for authenticated sign-ins" in [oauth.test.mjs]. One person taking every place is **untested** in the repository.
- **Remaining risk.**
    - Twelve sources can fill all 192 places. One party in a shared /48 or behind a shared IPv4 address can use up that network's 16 and block its neighbors for as long as it keeps starting sign-ins.
    - Identified sign-ins have no limit for each person. One invited member who keeps opening sign-ins without finishing them can hold all 256 places, including the 64 kept for identified people. Codes waiting to be exchanged use the same 256. Nobody else can connect while that goes on. A limit for each person is recommended and not implemented.
    - Without the address header only the totals apply. The edge rate limit in [P-24](#p-24) makes all of this harder. Holding 256 places takes fewer than one sign-in every two seconds, so a loose limit does not stop one determined member. Removing the person's invitation does, once the new policy is active.

<a id="p-26"></a>
#### P-26 Another website uses up a visitor's sign-ins

*Denial of service*

- **Attack.** A web page loads `/authorize` many times through images, frames or prefetching, so that the visitor's own network reaches its limit.
- **Control.** The proxy refuses the request when `Sec-Fetch-Dest` is anything other than `document`, or when `Sec-Purpose` contains `prefetch`. It does so before storing or fetching anything. Browsers that support `Sec-Fetch-Dest` and [`Sec-Purpose`][fetch-purpose] set them, and [web pages cannot change them][fetch-metadata].
- **Code.** `Browser.start` in [browser.ts].
- **Test.** "SF1 only a page the person opened starts a sign-in" in [oauth.test.mjs], with synthetic headers. Real browser headers are **untested**.
- **Remaining risk.** A page can still open the address as a full page or a pop-up. A browser that does not send these headers is not covered. The effect is limited to new sign-ins from that network.

<a id="p-27"></a>
#### P-27 Abuse of open registration

*Denial of service, spoofing*

- **Attack.** An attacker registers a large number of clients to fill storage, or registers one with a misleading name.
- **Control.** A registration is encrypted into the identifier returned to the client, so the server stores no registration. A request can add one line to the capped timeline in [P-29](#p-29). The body is limited to 4 KiB and 32 return addresses. An altered identifier does not open. Matching an identifier authenticates nobody.
- **Code.** `Broker.#register` in [oauth.ts]. `Vault.register` and `client` in [state.ts]. `registration` in [clients.ts].
- **Test.** "A client without published metadata registers itself, including with an app scheme" and "Registration refuses unsafe return addresses and malformed bodies" in [any-client.test.mjs]. The limit of 32 addresses is **untested**.
- **Remaining risk.** Anyone can register under any name, which feeds [P-03](#p-03). One registration cannot be withdrawn alone. The MCP specification [deprecates dynamic registration][mcp-reg] and keeps it for compatibility. The proxy supports it because some clients have no published metadata.

<a id="p-28"></a>
#### P-28 Flooding the single Durable Object

*Denial of service*

- **Attack.** An attacker sends a large volume of requests to any public address. Every request reaches the one Durable Object, including calls with invalid tokens.
- **Control.** The proxy limits addresses to 16,384 characters. It limits the bodies of `/token`, `/revoke` and `/oauth/consent` to 64 KiB and of `/register` to 4 KiB, with ten seconds to read them. A malformed access token is refused without a lookup, and an unknown one after a single lookup. The body of `/mcp` goes to the request handler as it arrives. The connector limits it to 256 KiB and the example to 16 KiB.
- **Code.** `boundedText` in [body.ts]. `form` in [clients.ts]. `Broker.#route` in [oauth.ts]. `mcp` in [mcp.ts]. `handle` in [backend.ts].
- **Test.** "byte limit bounds positive reads even when every chunk has one byte" and "stalled after valid JSON cannot succeed at the deadline" in [body.test.ts] cover the reader. Behavior under load is **untested**.
- **Remaining risk.** Cloudflare documents a [soft limit of 1,000 requests a second][cf-do-limits] for one Durable Object. A flood that passes Cloudflare's own protection affects everyone in the installation. The code has no request rate limit. That is an edge setting for the operator. An adopter's handler that reads a body without a limit adds to the problem.

<a id="p-29"></a>
#### P-29 Hiding or denying activity

*Repudiation*

- **Attack.** An attacker floods refused requests so that a real failure is not recorded, or a person disputes having approved a client.
- **Control.** The proxy keeps two records. One counts failures by reason for each day and stops at 1,024 for each reason. The other is a timeline of the last 500 sign-in steps, which accepts at most 120 lines a minute. Both keep seven days. The limits stop anonymous traffic from growing the storage. Diagnostics never affect a decision.
- **Code.** `Signals` in [signals.ts].
- **Test.** "The timeline shows where a sign-in stopped without identifying anyone" and "Timeline rows schedule their own removal after seven days" in [any-client.test.mjs]. "Daily cap survives restart, rejects unknown reasons and prunes at expiry without moving earlier alarms" and "Counter write failure cannot change dispatch, reuse cutoff, challenge or public errors" in [signals.test.mjs]. The limit of 500 lines is **untested**.
- **Remaining risk.** A flood can push out useful lines or keep them from being written. The records name no client, person or address, so they cannot show who approved what. This was chosen for privacy. Evidence has to come from Entra sign-in logs, the API's own logs and whatever the client keeps, as far as those are turned on and retained.

### Downloads and the handler

This is how a handler that offers downloads delivers a file.

```mermaid
sequenceDiagram
    accTitle: A single-use download
    participant Client as MCP client
    participant Proxy
    participant Handler as Request handler
    participant API
    Client->>Proxy: Tool call that asks for a file
    Proxy->>Handler: Request and connection
    Handler->>Proxy: Ask for a link to this file
    Proxy->>Proxy: Encrypt the request and store it under the link's digest
    Handler-->>Client: Single-use address
    Client->>Proxy: GET the address, without a token
    Proxy->>Proxy: Delete the link and check the connection
    Proxy->>Handler: Stored request
    Handler->>API: Read the file with the Microsoft token
    API-->>Client: Bytes, streamed through the Worker
```

<a id="p-30"></a>
#### P-30 Stolen or reused download links

*Information disclosure*

- **Attack.** Someone sees a download link in a chat, a log or a shared screen and opens it.
- **Control.** A link holds a 256-bit random value, works once and ends after five minutes or with the access token, connection or invitation that created it. It is deleted before the download starts, even if the download fails. The request behind it is stored encrypted and runs with the connection's current rights. The reply is marked as a generic attachment, and its headers tell browsers not to display it and caches not to keep it. One person can hold 64 unused links.
- **Code.** `Authority.open` and `link` in `#grant` in [grants.ts]. `Broker.#download` in [oauth.ts].
- **Test.** "a link works once, downloads without rendering and stores no readable request", "a link ends with its time, access token, connection and invitation" and "unused links are limited per person and never block a sign-in" in [broker/download.test.mjs]. "a failed download uses up its link without details" in [broker/download.test.mjs].
- **Remaining risk.** Whoever opens a link first gets the file, with no sign-in. A link scanner can use it up. Opening a link repeats the read, so data that is not a fixed file can have changed since the link was made. A download that has started is not cut off when the connection ends, and it has no overall time limit. The link is part of the address, so request logs must leave it out. See [X-09](#x-09).

<a id="p-31"></a>
#### P-31 A request handler that trusts too much

*Elevation of privilege*

- **Attack.** An adopter builds a handler that ignores `selected`, lets the client choose the destination or returns raw errors. A client then does something the person did not choose.
- **Control.** The proxy checks the connection and the level. It gives the handler `level`, `selected`, `scopes` and `recheck`. Only a short list of headers from the client is passed on, without the token or cookies. The example handler accepts two fixed calls, and its backend checks the person's token and the gateway's identity again.
- **Code.** `forwarded` and `Broker.#mcp` in [oauth.ts]. `forward` in [backend.ts]. `gatewayIdentity` in [gateway-identity.ts].
- **Test.** "M1 a revoked handler returns the standard challenge, malformed live requests stay 400" in [oauth.test.mjs]. "invalid, mixed and ambiguous calls never reach dispatch" in [backend.test.ts]. "a valid delegated token and matching props still require a deployed gateway identity" in [index.test.ts]. The shared test handler in [flow.mjs] asserts that it receives neither the token nor cookies. Dropping the client's other headers was inspected in the code and is **untested**.
- **Remaining risk.** The proxy cannot tell whether a handler enforces the person's choices. Section 5 shows how much work that takes for a large API. An adopter with few operations should prefer a fixed list of calls.

<a id="p-32"></a>
#### P-32 A website calls the MCP address from a browser

*Spoofing*

- **Attack.** A page in the person's browser calls `/mcp` directly, or uses DNS tricks to make its own host name point to the proxy.
- **Control.** The MCP, token and registration addresses never read cookies, so a page without a token has no access. A request for any host other than the configured one is refused.
- **Code.** `crossOrigin` and the origin check in `Broker.#route` in [oauth.ts].
- **Test.** "Browser clients can use the public and bearer endpoints from any origin, but not the consent form" in [any-client.test.mjs]. "SF1 the issuer serves one exact public native document, independent of host headers and request fields" in [clients.test.mjs].
- **Remaining risk.** The MCP transport specification says servers must [validate the `Origin` header][mcp-http]. The proxy accepts any origin at these addresses so that browser-based clients work. A page that already has a token can use it.

## 5. What the Microsoft 365 connector adds

Everything in section 4 applies here. The connector adds a request handler that can reach most of Microsoft Graph as the connected person. That reach creates the threats below.

### Two limits of different strength

| Limit | Enforced by | Holds if the connector has a flaw |
| --- | --- | --- |
| What the person can reach in Microsoft 365 | Microsoft | Yes |
| The level, which is Read-only, Standard or Elevated | Microsoft, through three separate Entra applications | Yes, as long as the attacker cannot take the token of a higher level from the Worker |
| The abilities the person ticked | The connector, by reading each request | No |
| No change to a subscription that the connector recognizes from the address or the body | The connector | No |

The connector picks the lowest level that covers the ticked abilities. That level usually holds more than was ticked.

The name Read-only describes the scopes in that level. Microsoft lets some read scopes make changes. `Calendars.Read` is enough to [forward an event][ms-event-forward] to other people, `Tasks.Read` to [delete a To Do list][ms-todo-delete], and a read scope to [create a subscription][ms-subscription]. Microsoft would allow them at every level. Only the connector holds them back, by asking for an editing ability or, for subscriptions, by refusing them.

| Ticked | Level used | Examples of what Microsoft's token also allows |
| --- | --- | --- |
| Calendar read | Read-only | Reading mail, files, Teams messages and transcripts. Forwarding events, deleting To Do lists and creating subscriptions |
| Calendar edit | Standard | Editing mail, files, tasks, contacts and notes |
| Mail send | Elevated | Everything the connector offers, including editing SharePoint and changing mail rules |

`levelScopes` in [scopes.ts] and `abilityScopes` and `levelFor` in [abilities.ts] define these sets.

### How a request is checked

This is the path of a Microsoft Graph request. Other tools, such as `get_me`, answer without one.

```mermaid
flowchart TD
    accTitle: How the connector checks a Microsoft Graph request
    call["Tool call with a proxy token"] --> live{"Connection still valid"}
    live -->|no| stop["Refused"]
    live -->|yes| shape{"Address, method and headers allowed"}
    shape -->|no| stop
    shape -->|yes| sub{"Changes a subscription"}
    sub -->|yes| stop
    sub -->|no| all{"Every ability on"}
    all -->|yes| send["Send once to Microsoft Graph"]
    all -->|no| known{"Request recognized"}
    known -->|no| stop
    known -->|yes| ticked{"Everything it needs is ticked"}
    ticked -->|no| stop
    ticked -->|yes| send
    send --> scan{"Reply contains the token"}
    scan -->|yes| withheld["Withheld"]
    scan -->|no| reply["Microsoft's result or error is returned"]
```

Each part of a batch goes through the same checks. So does a download when its link is opened.

### Enforcing what the person ticked

<a id="c-01"></a>
#### C-01 Microsoft's token allows more than the person ticked

*Elevation of privilege*

- **Attack.** A person ticks only calendar editing. Their client asks for mail. Microsoft would allow it, because the Standard token includes mail.
- **Control.** When some abilities are off, the connector works out before every request which ones it needs and compares them with the ones ticked. If one is missing, or the address is not recognized, nothing is sent. The client is told which ability is missing. Tools, instructions and endpoint suggestions show only what is ticked.
- **Code.** `permitted` in [transport.ts], `needs` in [abilities.ts], `connection` in [connection.ts].
- **Test.** "calendar editing alone blocks mail that Microsoft's token would allow" in [application.test.mjs]. "a switched-off service never reaches Microsoft, directly or in a batch" in [abilities.test.ts]. "a connection uses only what is turned on, and is described that way" in [protocol.test.ts].
- **Remaining risk.** A mistake in the classifier allows anything the level allows. The classifier reads the text of a request. It has no knowledge of how Graph will interpret it, so its safety rests on refusing what it does not recognize. When every ability is ticked, only the general checks and the subscription rule apply.

<a id="c-02"></a>
#### C-02 An address that the connector and Graph read differently

*Elevation of privilege*

- **Attack.** A client writes an address so that the connector sees one service and Graph sees another. Examples are encoded slashes, dot segments inside a file path or a quoted key, backslashes, repeated encoding, spaces around a name, type prefixes and named keys.
- **Control.** For connections without every ability, the classifier refuses changes with an encoded slash outside quoted text and file paths, dot segments however they are encoded, addresses still encoded after one decoding, outer spaces, named keys on people and groups, and `$query`. For every connection, dot segments, backslashes, control characters and fragments in the address are refused first.
- **Code.** `needs` in [abilities.ts]. `address` in [transport.ts].
- **Test.** "a change with an encoded slash is refused, except in quoted text and file paths", "a dot segment is refused wherever its slashes are encoded, except in search text" and "a segment with an outer space is refused, and names with inner spaces work" in [abilities.test.ts]. "alternate origins, ambiguous paths, query overrides and injected headers fail before dispatch" in [transport.test.ts].
- **Remaining risk.** How Graph treats these spellings was not tested, so an unknown one could still be read differently. A read may contain an encoded slash, because some message IDs do, and the classifier then checks every part. The text of a file search may contain dot segments.

<a id="c-03"></a>
#### C-03 Reaching another service through a permitted one

*Elevation of privilege, information disclosure*

- **Attack.** A client with one ability uses a batch, `$expand`, `$select`, a search or a linked person to get data from a service that is off. Examples are `/me?$expand=messages` and a file's `createdByUser` followed by mailbox settings.
- **Control.** These checks apply when some abilities are off. Every part of a batch is checked alone, may contain only known fields and cannot contain another batch. Expanded properties, and selected properties on people, add the abilities they lead to. An unquoted wildcard, an alias or a percent sign that remains after decoding is refused there. A path that goes through another person or group needs the abilities for both sides, and a change needs the strongest ones. A search needs read access for every type it asks for.
- **Code.** `batch` in [transport.ts]. `crossings`, `strongest`, `others` and `searches` in [abilities.ts].
- **Test.** "requests need the switch for every service they touch" and "a wildcard, an alias or options in the body are refused, and quoted text is not a wildcard" in [abilities.test.ts]. "batches permit relative service routes and safe headers only" in [transport.test.ts].
- **Remaining risk.** `$filter` and `$orderby` are not read. A wildcard inside quotes, as in `$expand='*'`, passes. Graph is expected to refuse it, which was not tested. Known cases are listed in [C-05](#c-05).

<a id="c-04"></a>
#### C-04 An action that does more than its category

*Elevation of privilege*

- **Attack.** A client with mail sending calls an action that changes the mailbox, such as marking a whole folder as read or reporting a message as junk.
- **Control.** Every request other than GET counts as a change, apart from a short list that only reads. For mail, each action is listed as editing or sending, and an unlisted one is refused. Actions with two effects need both abilities. Changes to rules, automatic replies, categories and the focused inbox need the settings ability.
- **Code.** `mailEdits`, `mailSends` and `change` in [abilities.ts].
- **Test.** "each mail action needs the switches for what it does, and an unlisted one is refused", "every settings change needs the settings switch, and the same names elsewhere also need edit" and "no known route is ever filed under a service whose permissions do not cover it" in [abilities.test.ts].
- **Remaining risk.** Outside mail, a new kind of change falls under the edit ability of its service. The last of these tests compares recognized routes in the checked-in catalog with Microsoft's permission data and expects some overlap. It skips routes the connector does not recognize and a short list of exceptions, and the catalog can fall behind Graph.

<a id="c-05"></a>
#### C-05 Requests with a meaning that is not settled

*Elevation of privilege, information disclosure*

- **Attack.** A client uses a request that the connector counts as less than it might be at Microsoft.
- **Control.** The connector counts a file change as "my files" only under `/me/drive` or `/drive`, and only when the body names no other drive through a drive, site or list ID or a path elsewhere. Anything else needs the SharePoint ability.
- **Code.** The `files` case of `change` in [abilities.ts].
- **Test.** "requests need the switch for every service they touch" in [abilities.test.ts] covers the control. The cases below are **untested** against Microsoft Graph.
- **Remaining risk.** These are known.

| Request | Ability the connector asks for | Why it matters |
| --- | --- | --- |
| Writing by path through a shortcut in `/me/drive` to someone else's shared folder | Files edit | The file belongs to another person |
| Copying with `@odata.id` or `@odata.bind` that names another drive in the body | Files edit | The target may be outside the person's own drive. Microsoft documents `driveId` and `id` [for this purpose][ms-copy] |
| `/users?$filter=mailboxSettings/...` | People read | If Graph accepts the filter, the results reveal something about mailbox settings |
| `/me/insights/shared/{id}/resource` | Files read | The item can be a mail attachment. Microsoft says this API [stops returning data after November 2026][ms-insights] |

<a id="c-06"></a>
#### C-06 Abilities with side effects

*Elevation of privilege, information disclosure*

- **Attack.** A client uses an ability as designed and causes an effect the person did not expect, such as mail sent without the sending ability or access that remains after the connection ends.
- **Control.** The consent page names the effects. It says "Edit, delete and invite people" for calendars, "Edit, delete and share my files" for files and "Change settings, forwarding rules and automatic replies" for mail settings. It also says that sharing can include public links. That rules, links and invitations stay after access ends is stated under **Disconnecting and expiry**, which is closed at first. Forwarding an event needs calendar editing here, although Microsoft asks only for a read scope.
- **Code.** `copy` in [consent.ts], `needs` in [abilities.ts].
- **Test.** "requests need the switch for every service they touch" in [abilities.test.ts] includes forwarding an event and creating a mail rule. "a connection uses only what is turned on, and is described that way" in [protocol.test.ts] shows that a connection with only reading cannot forward an event. The two notices about sharing and lasting effects are **untested**.
- **Remaining risk.** These follow from the abilities.

| Ability | Effect |
| --- | --- |
| Mail settings alone | Can create a [rule that forwards mail][ms-rules] or an automatic reply. Mail then leaves without the client, and the rule stays after the connection ends |
| Calendar edit | [Forwarding an event][ms-event-forward] and inviting people send messages without mail Send. Microsoft would allow the forwarding at every level. The calendar can be shared with others |
| Files edit | [Inviting people to a file][ms-invite] can send them mail without mail Send. A [sharing link][ms-link] can be open to anyone, where the organization allows it |
| Files edit | Includes deleting files, and changing any file the person's own drive address reaches |

### Data leaving the system

<a id="c-07"></a>
#### C-07 A subscription that keeps sending data

*Information disclosure*

- **Attack.** A client creates a Graph [change notification subscription][ms-subscription] with an outside address. Microsoft then sends notices about new mail or messages there, for some resources with their content, without any further request. A read permission is enough.
- **Control.** The connector refuses to create, change or delete a subscription through an address or body it recognizes. The rule applies to every connection, whatever is ticked, alone and in each part of a batch. It does not apply to reading.
    - **Address.** A segment named `subscriptions` is refused on every route, including the forms under drives and lists. The address is decoded up to four times and checked after each time. One that still changes at the fourth is refused. A colon counts as a separator like a slash. A file path is left out only directly after a drive, a drive item, a site or a share, and only when a colon closes it, because anything else could still be a route. The segment is refused when it is that word, or starts with it followed by a space, a bracket, a plus or other punctuation. It passes when a letter, digit or underscore follows the word directly or after dots, hyphens or at signs, as in `subscriptions.txt`. The prefix `microsoft.graph.` is ignored.
    - **Lookalikes.** Addresses, link targets and property names are also compared after Unicode compatibility forms, such as fullwidth letters, are made plain. Formatting characters and characters that Unicode treats as invisible by default are removed, and a dotless i counts as an i. This happens one character at a time, because normalizing a long text as a whole could take seconds and hold up everyone.
    - **Body.** A JSON body is refused when a property at any depth is named `subscriptions`, in any letter case, also with an annotation such as `subscriptions@odata.bind`. So is one whose `@odata.bind` or `@odata.id` value points at a subscription.
    - **Batches.** A part must be a relative address, and a batch inside a batch is refused with the same decoding. The exception for file paths does not apply when the connector looks for `$batch`. A part whose body is text is refused when its content type mentions JSON, is blank or is missing, because the text could be an encoded JSON body.
- **Code.** `subscriptions`, `leads`, `route`, `fold` and `batch` in [transport.ts].
- **Test.** "subscriptions can be read but never created or changed, directly or in a batch", "a subscription is refused however its address is encoded or punctuated, alone and in a batch", "a subscription inside a body or a link target is refused, and other text is not read", "a batch step cannot be absolute, and a batch cannot hide in another one", "a batch part cannot carry a text body that could be read as JSON, and a text upload still works", "text that is slow to normalize as a whole does not hold up a request" and "long names pass in ASCII and in other scripts" in [transport.test.ts]. "no level can create a subscription" and "no choice lets a hidden or nested subscription through, alone or in a batch, and its neighbours still work" in [protocol.test.ts].
- **Remaining risk.**
    - Microsoft would allow the request at every level, so this rule is the only barrier. It compares names. It does not interpret an address the way Microsoft Graph does, so a spelling it does not know would pass.
    - None of the refused forms was sent to Microsoft Graph. Whether Graph treats any of them as a subscription request is unknown and **untested**.
    - Other dotted prefixes before the name pass, as in `graph.subscriptions`. So do accented letters, letters from another script that only look similar, and a letter encoded with a fullwidth percent sign, as in `/％73ubscriptions`. A closed path after something that is addressed like a drive item is taken for a file path. Examples are a person named `drive`, a list item and a print share, as in `/users/drive:/subscriptions:`, `/sites/S/lists/L/items/5:/subscriptions:` and `/print/shares/P:/subscriptions:`. All of these are **untested** in the repository, and their effect at Microsoft Graph is unknown.
    - Only JSON is read. Outside a batch, a body sent as text is checked when its content type mentions JSON and it can be read as JSON. Text and encoded files sent with another content type are not inspected, alone or in a batch part.
    - The rule also refuses harmless changes. Examples are a worksheet called "Subscriptions Q4" addressed by name, and a file called "Subscriptions 2026.xlsx" or below a folder called `subscriptions` when it is addressed by name outside a closed file path. A file or folder called `$batch` cannot be addressed by name or path at all, also for reading. An absolute link to such a file is refused as well, and so is a list column, an extension or an uploaded JSON object with a property called `subscriptions`. An item can be changed by its ID, and a JSON file can be uploaded as text.
    - Deleting an existing subscription is refused too, so the connector cannot be used to clean one up.
    - Other Microsoft features that send data out without a subscription are outside this rule. See [C-06](#c-06).

<a id="c-08"></a>
#### C-08 Prompt injection and data leaving through other tools

*Information disclosure, elevation of privilege*

- **Attack.** Someone sends the person an email with text aimed at a model, such as an instruction to find password resets and open a web address that contains them. The person asks the client to summarize new mail. The model reads the text and follows it, using this connector to read more and another tool to send the result out.
- **Control.** What the model can do through the connector is limited to the ticked abilities. Server instructions, the descriptions of tools that return Graph content and download notes tell the model that content is untrusted. Everyday lookups are separate read-only tools, so a client can allow them and still ask before the general tool.
- **Code.** `rules` in [mcp.ts]. `tools` and `graphResult` in [tools.ts].
- **Test.** The wording for downloads is asserted in "a file gives one link, in the files extension only when the client and file qualify" in [protocol.test.ts]. Resistance to injection is **untested**, because the connector has no control that could enforce it.
- **Remaining risk.** High, and outside what this software can prevent. The connector cannot tell a person's request from one the model picked up in an email. It cannot see or limit the client's web access, code execution or other connectors. A connection with only reading turned on can still be the source of a leak. The useful measures are in the client, which can restrict outgoing tools and ask before each action, and in ticking few abilities.

### Actions and results

<a id="c-09"></a>
#### C-09 Writes without confirmation

*Tampering*

- **Attack.** A misled model or a faulty client sends mail, deletes files or changes calendars as soon as it decides to.
- **Control.** The connector has no confirmation step. It marks the general tool as able to make destructive changes, so that a client can ask. A client can restrict one call to reading with `_meta["openai/readOnly"]`. The connector never repeats a write by itself.
- **Code.** `tools` and `call` in [tools.ts]. `graphRequest` in [transport.ts].
- **Test.** "SDK Streamable HTTP initialization, list, and closed profile with no session" and "writes dispatch once with selected delegated credentials, including errors and unknown outcomes" in [protocol.test.ts]. "each level holds exactly its Graph scopes, with no implicit profile lookup or second connector confirmation" in [application.test.mjs].
- **Remaining risk.** The marks are advice, and a client may ignore them. After a timeout the change may or may not have happened. A client that repeats it can make the change twice. The consent page tells the person that the app can act without asking again.

<a id="c-10"></a>
#### C-10 The Microsoft token appears in a response

*Information disclosure*

- **Attack.** A Graph response or a downloaded file contains the token that was sent with the request, and the connector passes it on.
- **Control.** Results and errors are searched for the exact token used for that request, and withheld if it is found. Only a few response headers are returned. Redirects are not followed, and their target is not shown. A download is checked as it streams, holding back enough bytes to find a token split between two parts.
- **Code.** `responseBody`, `graphRequest` and `withhold` in [transport.ts].
- **Test.** "bearer echo, duplicate JSON and fetch failures remain opaque with no retry", "redirects never forward the credential, disclose Location or return the redirect body" and "a download stops before any part of a returned credential, wherever the parts divide" in [transport.test.ts]. "the Workers runtime streams a large file unchanged and reports a file that was cut short" in [download.test.mjs].
- **Remaining risk.** Low. The search is for a literal match, so an encoded or compressed copy could pass. When a download is stopped, the client keeps the bytes it already received, which contain no part of the token.

<a id="c-11"></a>
#### C-11 Files and addresses issued by Microsoft

*Information disclosure, tampering*

- **Attack.** A downloaded file carries malware or instructions for a model. Or a client shares one of Microsoft's own pre-authenticated addresses for downloading or uploading a file.
- **Control.** Files come through a single-use link as a generic attachment, described in [P-30](#p-30). The client is told that the content is untrusted and that the link must not be shared. When the exact size is known, a file of another size is refused or fails.
- **Code.** `graphDownload` in [transport.ts], `graphResult` in [tools.ts].
- **Test.** "a download refuses failures and redirects, and stops when the connection ends" in [transport.test.ts]. The note to the client is asserted in "a file gives one link, in the files extension only when the client and file qualify" in [protocol.test.ts]. The first of these ends the connection before a download starts. A download that is already running is not cut off, as [P-30](#p-30) says.
- **Remaining risk.** Files are not scanned. If Microsoft sends no exact size, a file that ends early without an error cannot be detected. For OneDrive and SharePoint the client uses the [short-lived address that Microsoft returns][ms-content]. That address works without sign-in, and so does the one for a [large upload][ms-upload]. The connector can neither limit nor end them.

<a id="c-12"></a>
#### C-12 Sending the token or a request somewhere else

*Information disclosure, tampering*

- **Attack.** A client supplies another host, a header that overrides the method or credentials, or a preference that redeems a sharing link during a read.
- **Control.** Requests go only to `https://graph.microsoft.com` under `/v1.0/` or `/beta/`. Nine request headers are allowed. Query names that carry a token or change the method are refused. Redeeming a sharing link counts as a change to files, and is refused in reads that a client marked read-only and on batches as a whole.
- **Code.** `address`, `allowed`, `requestHeaders` and `prepare` in [transport.ts].
- **Test.** "alternate origins, ambiguous paths, query overrides and injected headers fail before dispatch" and "read-only requests reject writes, bodies, tunneling and sharing redemption" in [transport.test.ts].
- **Remaining risk.** Low. Beta endpoints can change without notice.

<a id="c-13"></a>
#### C-13 Acting on the wrong account

*Tampering, information disclosure*

- **Attack.** A person connects two accounts and the model uses the wrong one. Or a member picks a display name that reads like an instruction to the model.
- **Control.** Each connection is tied to one account and accepts no account selector. `get_me` names the account. Server instructions and the descriptions of other tools include the account's address, when it is known. The instructions and the discovery and general tools also include the operator's label for the organization. Display names are left out, and labels with unusual characters are dropped.
- **Code.** `about` in [tools.ts], `profileLabels` in [profile.ts].
- **Test.** "free-form names stay out of instructions, and every scope with the longest labels stays compact" and "display snapshots change independently of profile identity and never route a request" in [protocol.test.ts]. "display projection drops identity keys and unsafe or overlong labels" in [profile.test.ts].
- **Remaining risk.** The model chooses the connection. Names and content inside Graph results are returned unchanged. `get_me` also returns a stable profile ID, which lets two clients of the same person recognize that they serve one account.

### Versions, options and records

<a id="c-14"></a>
#### C-14 Rolling back to a version without individual abilities

*Elevation of privilege*

- **Attack.** An operator rolls back to a version that does not know about abilities. That version would treat a connection limited to the calendar as approval for its whole level.
- **Control.** Stored state carries a format marker. The build that introduced `levels-v2:` is commit `5c8ccaf8`. Builds before it do not accept that marker and delete every connection when they meet it. The current build writes `levels-v2:tokens:`, which starts the same way. Builds from `5c8ccaf8` on therefore accept its connections and keep each person's choices. This build also reads both earlier markers. An upgrade therefore keeps connections and their choices, and clears only unfinished sign-ins and unused download links.
- **Code.** `recordFormat`, `readable` and `Vault.reconcile` in [state.ts].
- **Test.** "Connections stored under the earlier marker keep their tokens and choices, and the new marker is not the earlier one" and "SF5 a new credential format retires earlier credentials, codes and browser state once" in [state.test.mjs]. Running real earlier builds against the new marker is **untested** in the repository.
- **Remaining risk.**
    - A build that writes a bare `levels-v2:` trusts token rows as stored. While one runs after a rollback, the protection of token rows in [P-20](#p-20) is off. The next upgrade accepts the rows it finds.
    - The protection starts with `5c8ccaf8`. The first build with abilities, `a1dd7692`, still wrote `levels-v1:`. Rolling back from that build to one of the two before it gives stored connections their whole level. The [advisory][advisory] covers this.
    - After a rollback from a current build to one before `5c8ccaf8`, everyone must connect again. New connections made on a build without abilities get their whole level.
    - The marker is written when the new build handles its first request or alarm. An object that was already active can reach that point later than the deployment, as [P-17](#p-17) describes. If an operator rolls back before that, the earlier build still accepts the stored connections, and a build without abilities gives them their whole level.
    - Restoring storage from before the marker has the same effect as that window.
    - Each switch back to a build before `5c8ccaf8` ends the connections again, so all traffic should move at once.

<a id="c-15"></a>
#### C-15 The optional JavaScript feature

*Elevation of privilege, denial of service*

- **Attack.** A client sends a program that escapes its sandbox, reaches the network or the token, writes to Graph, or runs forever.
- **Control.** The feature is off in the default build, which contains neither the loader nor the interpreter. Turning it on needs a code change, a loader binding, a matching build digest and a monthly limit. A program runs in QuickJS inside a separate Worker with no network, no bindings and no token. It can make 8 reads, two at a time, through the same checks as any other request. Instructions, memory, output and time are limited, with a deadline of 5 seconds.
- **Code.** `programs` in [loader.ts], `bridge` in [bridge.ts], [guest.ts] and the entry point [apps/m365/src/index.ts].
- **Test.** "no guest without a qualified build, loader, matching seal and explicit monthly limit", "workerd guest has no credentials, host bindings or direct network and reads through the same Graph GET", "guest refuses writes, code generation, host overrides, large results and incomplete work" and "workerd metering, cancellation, revocation and the monthly reservation fail closed" in [isolation.test.mjs]. These tests cover two reads at once, the instruction limit, cancellation and the monthly limit. The refusal of a ninth read or a third at once, the 5-second deadline and the absence of the interpreter from the default build were inspected and are **untested**.
- **Remaining risk.** Isolation on the deployed platform was not tested. One program runs at a time, and the monthly limit is shared, so one person can use it up. A program inherits any flaw in the ability checks. See [JavaScript reads](../reference/programs.md).

<a id="c-16"></a>
#### C-16 No record of what a client did

*Repudiation*

- **Attack.** After an incident, nobody can tell which client sent a message or read a file.
- **Control.** None in the connector. It keeps no history of Graph requests, so that it does not hold another copy of private activity.
- **Code.** `Signals.attempt` in [signals.ts] leaves out successful tool calls.
- **Test.** "The timeline shows where a sign-in stopped without identifying anyone" in [any-client.test.mjs] records refused calls. Leaving out successful calls was inspected in the code and is **untested**.
- **Remaining risk.** What remains is what Microsoft and the client recorded. [Microsoft Graph activity logs][ms-activity] have to be turned on by the tenant's administrator and need an Entra ID P1 or P2 license. The connector sends Microsoft no client name, so those logs can show the person and the connector's application, and cannot separate two clients of one person at the same level.

## 6. Platform, deployment and supply chain

<a id="x-01"></a>
### X-01 Compromise of the Cloudflare account or deployment access

*All categories*

- **Attack.** An attacker takes over an account or API token that can deploy the Worker. They publish code that records tokens, or code that decrypts the database with the keys it is given.
- **Control.** None in the code. Encryption at rest does not help, because the Worker's own secrets open it. The setup guide keeps the applications free of long-lived secrets, so there is no application password to steal from the repository or the build.
- **Code.** `oidc_tokens` in [apps/m365/wrangler.jsonc].
- **Test.** **Untested.** This is an organizational control.
- **Remaining risk.** Critical. The attacker gets the stored Microsoft tokens of every connected person and the Worker's identity. They can wait for new sign-ins. Protect the account with phishing-resistant sign-in, few administrators and narrow tokens. The attacker's code can ignore the policy and write false values to the database, so closing the policy proves nothing while that code runs. To recover, first stop the unauthorized deployment access. Then deploy a reviewed version from a trusted machine, tell Cloudflare to restart active Durable Objects on it at once, and check that this version has all the traffic. The connector guide gives [the commands](../m365/operations.md#after-an-unauthorized-deployment). Only then end all connections by closing the policy, [confirm that the change is active](../proxy/operate.md#confirm-that-a-change-is-active), [replace the keys](../proxy/operate.md#rotate-storage-keys) and ask each tenant's administrator to [revoke sessions][ms-revoke] for the people affected. That invalidates their refresh tokens for all applications, can take a few minutes, and should not be expected to stop an access token that was already issued. Access tokens last up to about 90 minutes by default. See [P-17](#p-17).

<a id="x-02"></a>
### X-02 A flaw that runs code in the Worker

*Information disclosure, elevation of privilege*

- **Attack.** A flaw in the code or a dependency lets a request run code or read memory in the Durable Object.
- **Control.** The input handling is strict and bounded. The default build puts three third-party packages in the Worker, which are `jose`, `zod` and the MCP SDK. Two QuickJS packages are also declared, and they are bundled only with the optional JavaScript feature. The Workers runtime isolates it from other customers.
- **Code.** `dependencies` in [packages/broker/package.json] and [apps/m365/package.json].
- **Test.** Input checks are covered in sections 4 and 5. The contents of the default bundle were inspected and are **untested**. Containment after such a flaw is **untested**.
- **Remaining risk.** Critical impact, because one process holds the keys, the identity and tokens for all three levels. Separate Durable Objects for each person, or a separate Worker for the credentials, would reduce this and are not part of the design.

<a id="x-03"></a>
### X-03 A dishonest or careless operator

*Information disclosure, elevation of privilege, repudiation*

- **Attack.** The person who runs an installation reads other people's data, changes what the consent page says or offers a higher level than agreed.
- **Control.** Entra limits every connection to delegated permissions that the tenant's administrator approved and to what the person can reach. The administrator can withdraw consent. Microsoft's logs can show the application's activity where the administrator has turned them on.
- **Code.** None. The operator controls the code.
- **Test.** **Untested.**
- **Remaining risk.** A person cannot verify which code a running installation uses. Connect only to an installation whose operator you trust with the data. An organization that wants to avoid this can run its own.

<a id="x-04"></a>
### X-04 The CI workflows as an attack path

*Tampering, elevation of privilege*

- **Attack.** A pull request changes a script to steal a secret, or someone takes over an action a workflow uses.
- **Control.** The code workflow uses no configured secret and does not deploy. GitHub [creates a token for every job][gh-token], which is limited here to reading repository contents and is not kept after checkout. The documentation workflow builds this site with the same limits. Its separate deploy job runs only for `main`. That job can publish to GitHub Pages and request an identity token for it, and it runs no code from the repository. Neither workflow can reach a Worker or its account. Every action is pinned to a full commit, which [GitHub recommends][gh-actions]. The Node and Python versions are exact.
- **Code.** [ci.yml] and [docs.yml].
- **Test.** **Untested.** The settings are visible in the files.
- **Remaining risk.** The runner image is chosen by label and changes over time. Branch protection and who can merge are repository settings outside the code. A malicious change that is merged reaches users with the next deployment, and can change what this site tells operators to run. The code workflow runs `npm audit --audit-level=moderate` against the lockfile, which catches only advisories known to the npm registry at the time of the run.

<a id="x-05"></a>
### X-05 A malicious or vulnerable package

*Tampering, information disclosure*

- **Attack.** A package in the dependency tree is replaced with a hostile version. It runs during installation, during the build or inside the Worker.
- **Control.** Direct dependencies from the registry are exact versions. References between the project's own packages use `*` and resolve inside the repository. The lockfile records a SHA-512 hash for each registry package, and [`npm ci`][npm-ci] fails when the lockfile and the manifest disagree. `--ignore-scripts` stops [install scripts][npm-config] from running. The documentation site uses its own set of Python packages, pinned by version and hash, one bundled browser script for diagrams and one link checker pinned by hash. None of them takes part in the Worker build.
- **Code.** [package.json], [package-lock.json], [ci.yml], [requirements-docs.txt].
- **Test.** "all registry dependencies have integrity hashes and license metadata" in [workspace.test.ts].
- **Remaining risk.** A hash proves that a package is the one that was locked. It says nothing about whether that version is safe. Build tools such as Wrangler and esbuild run on the machine that deploys and could change the output or use its credentials. CI runs `npm audit --audit-level=moderate` to fail on moderate or higher advisories known to the npm registry, and does not check [registry signatures or provenance][npm-audit]. Updating dependencies is a manual task.

<a id="x-06"></a>
### X-06 Deployed code that differs from the repository

*Tampering, repudiation*

- **Attack.** An operator deploys from a changed checkout, or a compromised machine alters the build.
- **Control.** The build runs without contacting an account, writes the bundle to a local folder and can be inspected. The deployment guide asks for a reviewed checkout and the locked Wrangler.
- **Code.** `build` in [package.json]. [Deployment guide](../m365/deploy.md).
- **Test.** CI runs the dry-run build. A comparison between a build and a deployed Worker is **untested**.
- **Remaining risk.** Builds are not signed, no provenance is published and reproducibility has not been checked. An outside party cannot link a running installation to a commit.

<a id="x-07"></a>
### X-07 Entra applications that are wrong or change later

*Elevation of privilege, spoofing*

- **Attack.** Someone adds a password, a return address, an application permission or a second federated credential to one of the applications.
- **Control.** The connector's setup script creates the applications and checks them. Every change is shown first and applied only with the matching digest. `--verify-registration` checks the application in its home tenant, which covers credentials, return addresses, owners, roles, permissions and the federated credential. `--verify-consent` checks one tenant, which covers the granted permissions and that tenant's copy of the application. A successful consent check says nothing about the home registration or the federated credential. At run time an extra scope is refused, as in [P-18](#p-18).
- **Code.** `setup` in [setup-entra.ts].
- **Test.** "M365 pins the catalog, confidential Web client and only the observed Worker", "reject account, operator, callback, preview and scope drift before writes", "grant verification is independent of home registration, callback and Worker trust drift", "pinned home verification never writes, prompts for consent or substitutes for a missing grant" and "grant changes invalidate approval without exposing principal IDs or depending on order" in [setup-entra.test.ts].
- **Remaining risk.** The script checks only when someone runs it. A password added later would let its holder redeem stolen codes or refresh tokens without the Worker. Limit who can administer the applications and run both checks regularly. Developers who use the proxy with another API must set up and verify their own applications.

<a id="x-08"></a>
### X-08 Restoring an earlier copy of storage

*Elevation of privilege*

- **Attack.** An operator restores the Durable Object to an earlier time. Cloudflare can do this for [up to 30 days back][cf-pitr]. Connections that a person ended since then return, and refresh tokens that were already spent work again. Someone who can write to storage can do the same for one connection with a copy of its earlier rows.
- **Control.** The current policy still applies at the next start, so removed people and levels stay out. Expiry times still hold, because they are sealed. The seal on a record shows that a Worker with the key wrote it. It does not show that the record is the latest one.
- **Code.** `Vault.reconcile` in [state.ts].
- **Test.** **Untested** in the repository.
- **Remaining risk.** Revocations made after the restore point are lost. Storage from before the [upgrade that sealed the list of tokens](#p-20) goes through that upgrade again, so its token rows are accepted as stored. After any restore, upload a policy with no tenants to end every connection, [confirm that the change is active](../proxy/operate.md#confirm-that-a-change-is-active), and then restore the policy. Deleted records can also remain in Cloudflare's recovery history for that period, encrypted under the storage key.

<a id="x-09"></a>
### X-09 Cloudflare settings that weaken a control

*Denial of service, information disclosure*

- **Attack.** A setting outside the code changes what the proxy receives, or a log keeps what it should not.
- **Control.** The template has no public route, no `workers.dev` address, no preview addresses, and Workers observability turned off. That setting does not control [other logs][cf-logs] an operator can turn on, such as live tailing, Logpush or logs for the zone. Requests for any other host are refused.
- **Code.** [apps/m365/wrangler.jsonc] and `Broker.#route` in [oauth.ts].
- **Test.** The host check is covered by "SF1 the issuer serves one exact public native document, independent of host headers and request fields" in [clients.test.mjs]. Cloudflare settings are **untested**.
- **Remaining risk.**
    - "Remove visitor IP headers" [removes the address header][cf-transform]. Only the total limits in [P-24](#p-24) and [P-25](#p-25) then apply.
    - Pseudo IPv4 with "Overwrite Headers" [replaces an IPv6 address with an IPv4 one][cf-pseudo], so counting by /48 no longer works as described. The effect on a deployed installation was not tested.
    - A Worker in the operator's own zone [can set the address][cf-headers] that the proxy sees. Workers from other zones share one address.
    - Request logs that include addresses would record download links and sign-in values.
    - The code has no edge rate limit. Cloudflare offers [rate limiting rules][cf-rate] for this.

<a id="x-10"></a>
### X-10 Pinned binaries and data

*Tampering*

- **Attack.** The QuickJS binary for the optional JavaScript feature, or the files used to generate the endpoint catalog, are replaced.
- **Control.** The interpreter build accepts one exact QuickJS binary, adds an instruction counter and compares the result with a digest in the code. A second script inspects the compiled result without relying on that digest. It checks the imports, memory, counter and every function. The catalog generator accepts only inputs with known digests.
- **Code.** [meter-quickjs.mjs], [verify-quickjs.mjs], [guest.mjs], [program-version.ts], [generate.mjs].
- **Test.** "the build rejects even a single-byte change to the upstream interpreter" and "the activation digest names the exact metered interpreter" in [meter-quickjs.test.mjs]. "inspect the emitted interpreter independently of its digest" in [verify-quickjs.test.mjs]. The digest check of the catalog generator is **untested**.
- **Remaining risk.** A pin proves which binary is used. This project did not audit the upstream QuickJS binary or rebuild it from source. The catalog affects endpoint suggestions and tests, and it grants nothing.

## 7. Accepted risks and what the design does not protect against

### Accepted risks

- A person can approve a sign-in someone else started, and the page keeps the client's name and return address in closed details ([P-02](#p-02), [P-03](#p-03)).
- Anyone can register a client under any name ([P-27](#p-27)).
- Cancelling a sign-in still sends the browser to the client's address ([P-08](#p-08)).
- Access and refresh tokens work for whoever holds them. A stolen refresh token can stay useful for up to 90 days if the real client never returns ([P-11](#p-11), [P-12](#p-12)).
- A client that repeats a renewal after losing the reply ends its own connection ([P-12](#p-12)).
- Enough sources together can fill the sign-in slots or the metadata reads. One source can block its neighbors on a shared network for as long as it keeps going ([P-24](#p-24), [P-25](#p-25)).
- One invited member can hold every sign-in slot and keep others from connecting ([P-25](#p-25)).
- One Durable Object serves everyone, so one outage or flood affects everyone ([P-28](#p-28)).
- Whoever opens a download link first gets the file ([P-30](#p-30)).
- Removing a storage key too early, or a damaged connection record, stops the installation ([P-20](#p-20), [P-21](#p-21)).
- The connector alone enforces individual abilities, by reading the text of each request ([C-01](#c-01), [C-02](#c-02)).
- Four kinds of request have a meaning at Microsoft that is not settled ([C-05](#c-05)).
- The subscription rule compares names in the address and the body. A spelling it does not know would pass, text and file content are not read, and how Microsoft treats unusual spellings is unknown. It also refuses other items whose name is that word or starts with it followed by a space or most punctuation ([C-07](#c-07)).
- Token rows stored before the upgrade that sealed the list of tokens, or while an earlier version runs after a rollback, are accepted as they are ([P-20](#p-20)).
- Calendar and file editing can cause mail without mail Send, and mail settings can forward mail ([C-06](#c-06)).
- A policy or key change takes effect when the Durable Object restarts on the new version, which can be minutes after the upload. A change that is replaced quickly may never take effect ([P-17](#p-17), [P-21](#p-21)).
- Rolling back to a build before the `levels-v2:` marker ends every connection, and the marker takes effect only after the new build handles its first request or alarm ([C-14](#c-14)).

### What the design does not protect against

- A model that follows instructions in the content it reads, or data that leaves through the client's other tools ([C-08](#c-08)).
- Unwanted writes, when the client does not ask first ([C-09](#c-09)).
- Malware on the person's device, or a client that leaks its tokens.
- A dishonest operator, or anyone who can deploy the Worker ([X-01](#x-01), [X-03](#x-03)).
- Someone who can write to the Durable Object's storage. Without a key they can end connections, turn off replay detection and put back earlier copies of records. A copy from before the upgrade that sealed the list of tokens can still give them access to that connection until it expires or its key is removed ([P-20](#p-20), [X-08](#x-08)).
- Failure or compromise of Microsoft or Cloudflare.
- Malicious files ([C-11](#c-11)).
- Undoing what was done. Sent messages, invitations, sharing links, mail rules and deleted items are not reversed when a connection ends.
- Questions after an incident about which client did what ([C-16](#c-16)).

### Departures from published guidance

| Guidance | What the design does | Reason and cost |
| --- | --- | --- |
| MCP says the consent page must [name the client, show the return address and display the API scopes][mcp-confused], and must [clearly display the host][mcp-authsec] | The connector shows all of them in closed details, and describes each ability in plain words on the open page | Usability. See [P-03](#p-03) |
| MCP says a proxy must keep [a list of approved clients for each person][mcp-confused] and check it before the trip to Microsoft | No list. The page appears at every sign-in, after a trip to Microsoft that only identifies the person | Nothing is remembered that an attacker could reuse. People approve the same client again. See [P-01](#p-01) |
| MCP recommends [a warning for loopback-only clients][mcp-authsec] | No such warning | A local impostor is harder to notice. See [P-03](#p-03) |
| MCP says the `state` cookie must not be set [before approval][mcp-confused] | One is set for the identity trip | The page needs a verified account. See [P-04](#p-04) |
| MCP says return addresses must be [`localhost` or HTTPS][mcp-authsec]. RFC 8252 allows app schemes and says to [refuse those without a period][rfc8252-84] | App schemes are accepted, with or without a period | Some desktop clients use short ones. Two apps can claim the same one more easily. See [P-07](#p-07) |
| [RFC 9700][rfc9700] recommends automatic redirects only to trusted addresses | Any declared address is used | The proxy keeps no list of trusted clients. See [P-08](#p-08) |
| MCP requires clients to [send `resource`][mcp-auth] | A missing value is accepted, a wrong one is refused | The proxy issues tokens for one server. See [P-13](#p-13) |
| MCP says servers must [check `Origin`][mcp-http] | Any origin may call the MCP address | It needs a token and ignores cookies. See [P-32](#p-32) |
| MCP recommends [caching client metadata][mcp-reg] | No cache | The proxy holds no stale copy, at the cost of more reads. See [P-24](#p-24) |
| MCP describes [step-up through OAuth scopes][mcp-auth] | One scope named `mcp`. The person picks abilities on the page, and a refused call returns a tool error | Choices are finer than scopes. A client cannot ask for less in its request |
| MCP [deprecates dynamic registration][mcp-reg] | Still offered | Some clients need it. See [P-27](#p-27) |
| [NIST SP 800-57][nist-57] says one key should serve one purpose | The storage key also keys the address digest | Fewer secrets to manage. See [P-21](#p-21) |

## 8. Sources

This table says what each source is cited for.

| Source | Used for |
| --- | --- |
| [MCP authorization, 2026-07-28][mcp-auth] | `resource`, token audience, scopes, `iss` |
| [MCP authorization security considerations][mcp-authsec] | Return address rules, display of the host, loopback warning |
| [MCP client registration][mcp-reg] | Client metadata documents, caching, status of dynamic registration |
| [MCP Streamable HTTP transport][mcp-http] | `Origin` check |
| [MCP security best practices][mcp-best] | Confused deputy, consent page, cookies, token passthrough, server-side requests |
| [Client ID Metadata Document draft][cimd] | Client identity by address, phishing, request forgery, fetch privacy |
| [RFC 6749][rfc6749] | OAuth 2.0 |
| [RFC 6819][rfc6819] | OAuth threat model |
| [RFC 7009][rfc7009] | Token revocation |
| [RFC 7591][rfc7591] | Dynamic registration |
| [RFC 7636][rfc7636] | PKCE |
| [RFC 8252][rfc8252] | Native apps, loopback and app schemes |
| [RFC 8414][rfc8414] | Authorization server metadata |
| [RFC 8707][rfc8707] | Resource indicators |
| [RFC 9207][rfc9207] | Issuer in authorization responses |
| [RFC 9700][rfc9700] | OAuth security best current practice |
| [RFC 9728][rfc9728] | Protected resource metadata |
| [Fetch Metadata][fetch-metadata] and the [Fetch standard][fetch-purpose] | `Sec-Fetch-Dest`, `Sec-Purpose` |
| [`form-action` at MDN][mdn-form-action] | Browser differences after a form is sent |
| [NIST SP 800-38D][nist-38d] and [NIST SP 800-57 Part 1][nist-57] | AES-GCM limits, one purpose for each key |
| [STRIDE][ms-stride] | Threat categories |
| [ID token claims][ms-idtoken] and [optional claims][ms-optional] | `oid`, `tid`, `acct` |
| [Access tokens][ms-access] and [refresh tokens][ms-refresh] | Lifetimes, opaque tokens, what a refresh token is bound to |
| [Microsoft Graph activity logs][ms-activity] | What an administrator has to turn on |
| [Workload identity federation][ms-fic] | Issuer and subject matching |
| [revokeSignInSessions][ms-revoke] | Ending sessions at Microsoft |
| [Subscriptions][ms-subscription], [mail rules][ms-rules], [event forwarding][ms-event-forward], [file invitations][ms-invite], [sharing links][ms-link], [copying][ms-copy], [file content][ms-content], [upload sessions][ms-upload], [To Do list deletion][ms-todo-delete], [shared insights][ms-insights] | Behavior of the Graph requests named above |
| [Compatibility flags][cf-flags] and [outbound fetch][cf-fetch] | Zone routing and blocked destinations |
| [Worker identity][cf-oidc] and [custom provider gateways][cf-gateway] | Assertion claims, previews, separating credentials |
| [Durable Object data security][cf-do-security], [limits][cf-do-limits] and [recovery][cf-pitr] | Encryption at rest, request limit, 30-day recovery |
| [Durable Object code updates][cf-do-updates] and [update strategy][cf-do-strategy] | How long an active object can run an earlier version, and skipped versions |
| [HTTP headers][cf-headers], [managed transforms][cf-transform], [Pseudo IPv4][cf-pseudo] and [rate limiting rules][cf-rate] | Source address and edge controls |
| [npm ci][npm-ci], [npm config][npm-config] and [npm audit][npm-audit] | Lockfile, install scripts, signatures |
| [Workers logs][cf-logs] | Kinds of logs |
| [GitHub Actions security][gh-actions] and [job tokens][gh-token] | Pinning actions, the automatic token |

[advisory]: https://github.com/novotnyllc/m365mcp/security/advisories/GHSA-7hr2-26gg-fjff
[mcp-auth]: https://modelcontextprotocol.io/specification/2026-07-28/basic/authorization
[mcp-authsec]: https://modelcontextprotocol.io/specification/2026-07-28/basic/authorization/security-considerations
[mcp-reg]: https://modelcontextprotocol.io/specification/2026-07-28/basic/authorization/client-registration
[mcp-http]: https://modelcontextprotocol.io/specification/2026-07-28/basic/transports/streamable-http
[mcp-best]: https://modelcontextprotocol.io/docs/2026-07-28/tutorials/security/security_best_practices
[mcp-confused]: https://modelcontextprotocol.io/docs/2026-07-28/tutorials/security/security_best_practices#confused-deputy-problem
[cimd]: https://datatracker.ietf.org/doc/draft-ietf-oauth-client-id-metadata-document/
[rfc6749]: https://www.rfc-editor.org/rfc/rfc6749.html
[rfc6819]: https://www.rfc-editor.org/rfc/rfc6819.html
[rfc7009]: https://www.rfc-editor.org/rfc/rfc7009.html
[rfc7591]: https://www.rfc-editor.org/rfc/rfc7591.html
[rfc7636]: https://www.rfc-editor.org/rfc/rfc7636.html
[rfc8252]: https://www.rfc-editor.org/rfc/rfc8252.html
[rfc8252-84]: https://www.rfc-editor.org/rfc/rfc8252.html#section-8.4
[rfc8414]: https://www.rfc-editor.org/rfc/rfc8414.html
[rfc8707]: https://www.rfc-editor.org/rfc/rfc8707.html
[rfc9207]: https://www.rfc-editor.org/rfc/rfc9207.html
[rfc9700]: https://www.rfc-editor.org/rfc/rfc9700.html
[rfc9728]: https://www.rfc-editor.org/rfc/rfc9728.html
[fetch-metadata]: https://www.w3.org/TR/fetch-metadata/
[fetch-purpose]: https://fetch.spec.whatwg.org/#sec-purpose-header
[mdn-form-action]: https://developer.mozilla.org/en-US/docs/Web/HTTP/Reference/Headers/Content-Security-Policy/form-action
[nist-38d]: https://csrc.nist.gov/pubs/sp/800/38/d/final
[nist-57]: https://csrc.nist.gov/pubs/sp/800/57/pt1/r5/final
[ms-stride]: https://learn.microsoft.com/en-us/azure/security/develop/threat-modeling-tool-threats
[ms-idtoken]: https://learn.microsoft.com/en-us/entra/identity-platform/id-token-claims-reference
[ms-optional]: https://learn.microsoft.com/en-us/entra/identity-platform/optional-claims-reference
[ms-access]: https://learn.microsoft.com/en-us/entra/identity-platform/access-tokens
[ms-refresh]: https://learn.microsoft.com/en-us/entra/identity-platform/refresh-tokens
[ms-fic]: https://learn.microsoft.com/en-us/entra/workload-id/workload-identity-federation
[ms-revoke]: https://learn.microsoft.com/en-us/graph/api/user-revokesigninsessions?view=graph-rest-1.0
[ms-subscription]: https://learn.microsoft.com/en-us/graph/api/subscription-post-subscriptions?view=graph-rest-1.0
[ms-rules]: https://learn.microsoft.com/en-us/graph/api/mailfolder-post-messagerules?view=graph-rest-1.0
[ms-event-forward]: https://learn.microsoft.com/en-us/graph/api/event-forward?view=graph-rest-1.0
[ms-invite]: https://learn.microsoft.com/en-us/graph/api/driveitem-invite?view=graph-rest-1.0
[ms-link]: https://learn.microsoft.com/en-us/graph/api/driveitem-createlink?view=graph-rest-1.0
[ms-copy]: https://learn.microsoft.com/en-us/graph/api/driveitem-copy?view=graph-rest-1.0
[ms-content]: https://learn.microsoft.com/en-us/graph/api/driveitem-get-content?view=graph-rest-1.0
[ms-upload]: https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0
[ms-todo-delete]: https://learn.microsoft.com/en-us/graph/api/todotasklist-delete?view=graph-rest-1.0
[ms-activity]: https://learn.microsoft.com/en-us/graph/microsoft-graph-activity-logs-overview
[ms-insights]: https://learn.microsoft.com/en-us/graph/api/insights-list-shared?view=graph-rest-1.0
[cf-flags]: https://developers.cloudflare.com/workers/configuration/compatibility-flags/#global-fetch-strictly-public
[cf-fetch]: https://developers.cloudflare.com/workers/runtime-apis/fetch/#outbound-fetch-ip-protections
[cf-oidc]: https://developers.cloudflare.com/workers/configuration/federated-credentials/oidc-identity/
[cf-gateway]: https://developers.cloudflare.com/workers/configuration/federated-credentials/custom-provider-gateways/
[cf-do-security]: https://developers.cloudflare.com/durable-objects/reference/data-security/
[cf-do-updates]: https://developers.cloudflare.com/durable-objects/platform/known-issues/#code-updates
[cf-do-strategy]: https://developers.cloudflare.com/durable-objects/deployments/durable-objects-code-updates/
[cf-do-limits]: https://developers.cloudflare.com/durable-objects/platform/limits/
[cf-pitr]: https://developers.cloudflare.com/durable-objects/api/sqlite-storage-api/#pitr-point-in-time-recovery-api
[cf-headers]: https://developers.cloudflare.com/fundamentals/reference/http-headers/
[cf-transform]: https://developers.cloudflare.com/rules/transform/managed-transforms/reference/
[cf-pseudo]: https://developers.cloudflare.com/network/pseudo-ipv4/
[cf-rate]: https://developers.cloudflare.com/waf/rate-limiting-rules/
[cf-logs]: https://developers.cloudflare.com/workers/observability/logs/
[npm-ci]: https://docs.npmjs.com/cli/v11/commands/npm-ci/
[npm-config]: https://docs.npmjs.com/cli/v11/using-npm/config/#ignore-scripts
[npm-audit]: https://docs.npmjs.com/cli/v11/commands/npm-audit/
[gh-actions]: https://docs.github.com/en/actions/reference/security/secure-use
[gh-token]: https://docs.github.com/en/actions/concepts/security/github_token
[body.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/src/body.ts
[browser.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/src/browser.ts
[clients.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/src/clients.ts
[entra.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/src/entra.ts
[grants.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/src/grants.ts
[messages.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/src/messages.ts
[oauth.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/src/oauth.ts
[screen.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/src/screen.ts
[signals.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/src/signals.ts
[state.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/src/state.ts
[oauth.test.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/test/oauth.test.mjs
[state.test.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/test/state.test.mjs
[clients.test.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/test/clients.test.mjs
[any-client.test.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/test/any-client.test.mjs
[screen.test.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/test/screen.test.mjs
[signals.test.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/test/signals.test.mjs
[broker/download.test.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/test/download.test.mjs
[flow.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/test/flow.mjs
[entra.test.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/test/entra.test.ts
[body.test.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/test/body.test.ts
[abilities.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/graph/src/abilities.ts
[transport.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/graph/src/transport.ts
[scopes.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/graph/src/scopes.ts
[profile.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/graph/src/profile.ts
[generate.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/packages/graph/generate.mjs
[abilities.test.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/graph/test/abilities.test.ts
[profile.test.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/graph/test/profile.test.ts
[transport.test.ts]: https://github.com/novotnyllc/m365mcp/blob/main/packages/graph/test/transport.test.ts
[consent.ts]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/src/consent.ts
[connection.ts]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/src/connection.ts
[mcp.ts]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/src/mcp.ts
[tools.ts]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/src/tools.ts
[loader.ts]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/src/loader.ts
[bridge.ts]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/src/bridge.ts
[guest.ts]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/src/guest.ts
[program-version.ts]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/src/program-version.ts
[apps/m365/src/index.ts]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/src/index.ts
[apps/m365/wrangler.jsonc]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/wrangler.jsonc
[apps/m365/package.json]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/package.json
[packages/broker/package.json]: https://github.com/novotnyllc/m365mcp/blob/main/packages/broker/package.json
[consent.test.ts]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/test/consent.test.ts
[application.test.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/test/application.test.mjs
[protocol.test.ts]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/test/protocol.test.ts
[download.test.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/test/download.test.mjs
[isolation.test.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/apps/m365/test/isolation.test.mjs
[gateway/wrangler.jsonc]: https://github.com/novotnyllc/m365mcp/blob/main/examples/entra-mcp/gateway/wrangler.jsonc
[binding.test.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/examples/entra-mcp/gateway/test/binding.test.mjs
[backend.ts]: https://github.com/novotnyllc/m365mcp/blob/main/examples/entra-mcp/gateway/src/backend.ts
[backend.test.ts]: https://github.com/novotnyllc/m365mcp/blob/main/examples/entra-mcp/gateway/test/backend.test.ts
[gateway-identity.ts]: https://github.com/novotnyllc/m365mcp/blob/main/examples/entra-mcp/backend/gateway-identity.ts
[index.test.ts]: https://github.com/novotnyllc/m365mcp/blob/main/examples/entra-mcp/backend/index.test.ts
[package.json]: https://github.com/novotnyllc/m365mcp/blob/main/package.json
[package-lock.json]: https://github.com/novotnyllc/m365mcp/blob/main/package-lock.json
[ci.yml]: https://github.com/novotnyllc/m365mcp/blob/main/.github/workflows/ci.yml
[docs.yml]: https://github.com/novotnyllc/m365mcp/blob/main/.github/workflows/docs.yml
[requirements-docs.txt]: https://github.com/novotnyllc/m365mcp/blob/main/requirements-docs.txt
[workspace.test.ts]: https://github.com/novotnyllc/m365mcp/blob/main/scripts/workspace.test.ts
[setup-entra.ts]: https://github.com/novotnyllc/m365mcp/blob/main/scripts/setup-entra.ts
[setup-entra.test.ts]: https://github.com/novotnyllc/m365mcp/blob/main/scripts/setup-entra.test.ts
[meter-quickjs.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/scripts/meter-quickjs.mjs
[meter-quickjs.test.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/scripts/meter-quickjs.test.mjs
[verify-quickjs.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/scripts/verify-quickjs.mjs
[verify-quickjs.test.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/scripts/verify-quickjs.test.mjs
[guest.mjs]: https://github.com/novotnyllc/m365mcp/blob/main/scripts/guest.mjs
