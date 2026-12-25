# Why it exists and where it fits

Many people want an AI client to work with their mail, calendar and files at work, and to decide themselves how far that goes. Microsoft now offers its own MCP servers for this, and several AI vendors ship their own Microsoft 365 apps. This project fills the gap that is left between them for now.

> [!NOTE]
> This comparison was checked in December 2026 against the vendors' own documentation. No product other than this one was tested. These products change often, so expect this page to age and follow the links before you decide.

## The gap

Connector for M365 suits you when all of these matter.

- **You want to run the endpoint yourself,** in your own Cloudflare account, with your own Entra applications.
- **Each person should choose what each client can do.** They tick single abilities at sign-in, such as reading mail or editing the calendar. Microsoft enforces one of three permission sets, and the connector refuses requests that need anything left off.
- **You want plain Microsoft Graph,** including contacts, tasks, OneNote and Planner, through one general tool and a set of named lookups.
- **You want one server for several clients,** including clients that have no Microsoft 365 app of their own.

The [proxy](proxy/index.md) fills a different gap. It lets MCP clients connect to an API protected by Entra when those clients cannot register with Entra directly.

## Microsoft's current options

| Option | What it covers | How it compares |
| --- | --- | --- |
| [Work IQ MCP][workiq] | Mail, calendar, Teams, OneDrive, SharePoint, people, Office documents and Viva Engage | The closest match. Microsoft runs it. Use is [billed by consumption][workiq-billing] and does not need a Microsoft 365 Copilot license. Changes are [off by default][workiq-policy] until an administrator allows them for the tenant. It uses [a few broad permissions][workiq], and tenant policy decides per path and operation |
| [Microsoft MCP Server for IT Admins][itadmins] | Entra administration and reading Intune data | Made for administrators. It does not cover mail, files or Teams. It asks the user to confirm every change, and has no extra charge |
| [Dataverse MCP server][dataverse] | Tables and records in Power Platform | For business data. Its tools consume Copilot Credits |
| [Agent 365 tool catalog][agent365] | Separate servers for single workloads, managed in the Microsoft 365 admin center | For organizations that govern agents centrally |

[Work IQ lists its supported entities][workiq-entities]. Outlook contacts, Planner, To Do and OneNote were not on that list when this page was checked. That does not prove they are unavailable, so check the operations you need.

## Apps from AI vendors

These connect one vendor's client to Microsoft 365. If you use a single client and its app does what you need, it is less work than running a server.

| App | What its documentation describes |
| --- | --- |
| [Claude][claude-m365] | A Microsoft 365 connector on all plans. Work accounts need Entra administrator consent, and tools that write are enabled separately |
| ChatGPT, for [Outlook][chatgpt-outlook] and [Teams][chatgpt-teams] | Separate apps for mail and calendar, and for Teams. Available actions depend on the plan, workspace settings and Entra consent |
| [Gemini Enterprise][gemini-m365] | A Microsoft 365 connector for SharePoint, OneDrive, Outlook and Teams, managed by an administrator |

## Use Microsoft's option instead

- **You want Microsoft to operate and support the service.** This is a community project under the MIT license with no support commitment.
- **You need central policy or a record of each call.** Microsoft says Work IQ [logs and evaluates every tool call][workiq-billing]. The connector keeps [no record of requests](security/threat-model.md#c-16).
- **You administer Entra or Intune.** The IT Admins server is made for that and confirms every change.
- **Your work happens in Copilot.** Copilot Studio and Copilot connectors reach people where they already are.
- **You do not want to run a Worker, keep storage keys or handle an incident.** Those are your duties here. See [who is responsible for what](security/threat-model.md#3-assumptions-and-responsibilities).

## What you take on by running this

You register the Entra applications, deploy the Worker, keep its keys, decide who is invited and respond when something goes wrong. You also depend on the connector to enforce each person's choices, because [Microsoft's token often allows more](security/threat-model.md#c-01). Read the [security overview](security/index.md) before you invite anyone.

[workiq]: https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/mcp/overview
[workiq-billing]: https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/
[workiq-policy]: https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/mcp/policy-governance-mcp
[workiq-entities]: https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/mcp/entity-model
[itadmins]: https://learn.microsoft.com/en-us/graph/mcp-server/overview
[dataverse]: https://learn.microsoft.com/en-us/power-apps/maker/data-platform/data-platform-mcp
[agent365]: https://learn.microsoft.com/en-us/microsoft-agent-365/tooling-servers-overview
[claude-m365]: https://support.claude.com/en/articles/12542951-set-up-the-microsoft-365-connector
[chatgpt-outlook]: https://help.openai.com/en/articles/12512241-outlook-email-and-calendar-apps-in-chatgpt
[chatgpt-teams]: https://help.openai.com/en/articles/12552368-microsoft-teams-app-and-setup-in-chatgpt
[gemini-m365]: https://docs.cloud.google.com/gemini/enterprise/docs/connectors/ms-365
