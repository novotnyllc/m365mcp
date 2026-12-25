# Your security duties

The proxy handles sign-in, consent and tokens. The rest of the security of your server depends on you. This page lists your part. The [threat model](../security/threat-model.md#4-the-proxy) covers the proxy without assuming Microsoft Graph, and the [split of responsibilities](../security/threat-model.md#3-assumptions-and-responsibilities) names every party.

## In your code

| Duty | Why | More |
| --- | --- | --- |
| Enforce every choice finer than a level | Microsoft's token carries the whole level. The proxy passes on `selected` and does not interpret it | [P-31](../security/threat-model.md#p-31) |
| Offer a fixed list of operations where you can | A handler that lets the client choose the destination can be made to do something else | [P-31](../security/threat-model.md#p-31) |
| Never return the Microsoft token, and never log it | Results go to the client and its model. Return your own error text in place of raw errors from the API | [P-14](../security/threat-model.md#p-14) |
| Send requests only through `dispatch`, and call `recheck` before releasing a delayed result | A connection can end while a call is running | [P-17](../security/threat-model.md#p-17) |
| Limit the size of the request body in your handler, and the time to read it | The proxy passes the body of `/mcp` on as it arrives | [P-28](../security/threat-model.md#p-28) |
| Escape everything you put in `renderChoices` | The page is where a person gives consent. `details` is already escaped | [P-05](../security/threat-model.md#p-05) |
| Show `details` and the scopes you request where people can see them | `details` holds the client's name and return address. MCP guidance says a consent page must show all three | [P-03](../security/threat-model.md#p-03) |
| Say on the page what each choice can do | People decide with those words | [P-02](../security/threat-model.md#p-02) |
| Treat what your API returns as untrusted | Stored text can carry instructions for the model | [C-08](../security/threat-model.md#c-08) |

## In your API

Validate every token as described in [step 7](your-api.md#7-validate-the-token-in-your-api). The proxy cannot do this for you. An API that trusts the network accepts any caller that reaches it.

## In Entra

- Keep passwords and certificates off the client applications. A secret added later would let its holder [redeem stolen codes without the Worker](../security/threat-model.md#x-07).
- Limit who can administer the applications, and compare them with your record regularly. The connector's setup script does this for Microsoft Graph only.
- Trust exactly one Worker subject. Never match a prefix, because [previews use a longer subject](https://developers.cloudflare.com/workers/configuration/federated-credentials/oidc-identity/).

## Keys and invitations

These two secrets are yours to create and guard. The proxy only checks their form.

- **`BROKER_KEYS` encrypts stored record bodies,** including Microsoft credentials, and dynamic registrations. [Create each key](operate.md#create-the-secrets) from a secure random source, keep it in a secret manager and out of Git, logs and shell history, and never share it between servers. Someone with a key and a copy of the storage can [read every stored token](../security/threat-model.md#p-19). If you lose a key, nobody can connect until you restore it, because the server does not start while a record needs it. [Replace a key](operate.md#rotate-storage-keys) in the documented order.
- **`BROKER_POLICY` is your list of who may connect.** The proxy checks that Microsoft signed the person in and that they are a member. Only this list says which members you want, so a wrong entry lets the wrong person in. Start with nobody invited, list people by object ID, [remove them](operate.md#change-access) when they no longer need access, and [confirm that the change is active](operate.md#confirm-that-a-change-is-active).

## In Cloudflare

- Protect the account. Anyone who can deploy the Worker can [reach every connected person's access](../security/threat-model.md#x-01), and anyone who can write to its storage can end connections or [put back earlier copies of records](../security/threat-model.md#p-20).
- Keep all three compatibility flags, and keep "Remove visitor IP headers" off. See [P-23](../security/threat-model.md#p-23) and [X-09](../security/threat-model.md#x-09).
- Consider [a rate limit on `/authorize`](operate.md#limit-sign-ins-at-the-edge) at the edge if strangers can reach it. The proxy's own limits can be [filled by many sources together, or by one invited member](../security/threat-model.md#p-25).
- Leave request paths, bodies and tokens out of logs.
- Use a Durable Object namespace, keys and registrations that belong only to this server.

## What the proxy does not solve

- A person can [approve a sign-in that someone else started](../security/threat-model.md#p-02).
- Whoever holds a client's token can use the connection. Tokens are [not bound to a device](../security/threat-model.md#p-11).
- The proxy [keeps no record](../security/threat-model.md#p-29) of who approved which client or what a client did. Log what you need in your API.
- One Durable Object serves everyone, so [an outage or flood affects everyone](../security/threat-model.md#p-28).

The example is a template. It has had no deployment, and it has had no independent human security audit.
