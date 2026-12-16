# Microsoft 365 Code Mode

## Context baseline

These are the serialized tool arrays from the Full and Read-Only HTTP listeners in
`ghcr.io/softeria/ms-365-mcp-server@sha256:2016892088786b65182b5d92abc2b92bdd222eb24a0b2657d7cf8b977b04c85f`.
The paired descriptor SHA256 is `dc2cc46677a4b630c26a37d430a365bd6ab40e84cde96910b06d57b71dffdb22`.
With an extracted, verified image, run the following without cloud credentials.

```sh
CAPTURE_DESCRIPTORS=/tmp/listeners.json node scripts/test/pinned-upstream.mjs /absolute/path/to/dist/index.js
node scripts/test/context-budget.mjs /tmp/listeners.json
```

The first command requires an unused output path. Counts use compact JSON, UTF-8,
gzip and o200k_base on the raw text. Actual model input depends on the client's
tool formatting, caching and deferred loading.

| Access | Tools | Bytes | Gzip | Tokens |
| --- | ---: | ---: | ---: | ---: |
| Full | 379 | 2,133,262 | 201,610 | 524,813 |
| Read | 191 | 555,267 | 43,728 | 122,918 |
| Standard read | 185 | 533,387 | 38,904 | 118,247 |
| Standard write | 367 | 2,082,083 | 192,252 | 513,932 |
| Mail read | 12 | 39,033 | 6,185 | 8,629 |
| Mail read and calendar write | 45 | 238,034 | 24,284 | 56,181 |

Representative tasks include finding unread mail, reading one calendar page
and counting unread messages and meetings by UTC day for a week. Compare the
complete client-visible transcript, including discovery and fallback text.

## Capacity and cost assumptions

Search and direct calls start zero guests. One program uses one disposable XS
sandbox after its authorized reads. No warm pool or retained state. For East US 2,
assume USD 0.000024 per active vCPU-second and 0.000003 per GiB-second.
XS at 0.25 vCPU and 0.5 GiB costs 0.0000075 per second at these rates.
At two billed seconds each, 10,000 programs cost $0.15 for guests and $0.75
including a similarly sized controller and the 0.75 vCPU / 1.5 GiB broker.
At the initial 1,000 monthly launch limit that example totals $0.075.
These are scenarios. Verify [rates](https://azure.microsoft.com/en-us/pricing/details/container-apps/)
and [sandbox meters](https://sandboxes.azure.com/docs/sandboxes/cost) when tuning.
Add idle and startup time, cleanup, storage, network, monitoring, rounding and
any applicable grants separately. Do not assume grants or instantaneous alerts.
Track create, exec, delete, identity, listener and end-to-end p50 and p95,
separating cold from warm calls. Compare against direct calls for the same task.

Require [Full inspection with default Deny](https://learn.microsoft.com/en-us/azure/container-apps/sandboxes-egress-policies),
no exceptions, ingress, storage, identities or credentials. Only transmit input
after matching the running instance to the reservation and pinned disk image.
Delete explicitly even on cancellation. A lost create response keeps its lease
and budget reserved. Reconcile late arrivals independently of request lifetime.
