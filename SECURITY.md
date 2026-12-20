# Security

For a code vulnerability, use **Security → Report a vulnerability** in the source repository if available. Otherwise contact a repository maintainer through a verified private channel. If none is listed, request a private contact without disclosing the issue. Never put incident details in a public issue. Include the affected component, revision, expected behavior and a synthetic reproduction. Omit real identifiers, credentials, links to private resources and raw logs.

For suspected exposure in a running installation, contact its operator privately first. The operator controls containment and [recovery](docs/recovery.md). Involve the tenant administrator for consent or identity changes and the backend operator for independent ingress or downstream effects. One person may hold several roles. Establish those contacts before enrollment.

## Review gates

Read the [shared broker and standalone Scope Ferry model](docs/security/scope-ferry.md) for **both** installations. Apply the [M365 model](docs/security/m365.md) as well for the embedded broker. These are acceptance criteria. All scenarios start unverified. A missing control, signal or recovery step blocks the affected path. A shared boundary failure blocks both products until resolved.

Likelihood describes exposure before controls. **High** means routine contact with untrusted input or ordinary user actions. **Medium** needs timing, drift, failure or deliberate manipulation. **Low** requires privileged compromise. Impact appears in each scenario.

For each ID, link the enforcing tests as they land. Record the build, installation type, fixture, expected and actual dispatch counts, output visibility and destination state privately. Use synthetic data. Exercise the deployed boundary separately wherever platform isolation, client behavior, federation, backend ingress or provider semantics matter. Local tests alone cannot qualify those boundaries.
