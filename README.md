# ews-graph-exit

Exchange Online turns EWS off for good on **April 1, 2027**. Code written against EWS keeps compiling and then
starts failing at runtime. This repo tries to get existing EWS call sites running on Microsoft Graph without a
rewrite, and to tell you before you start which call sites can't move as-is.

- **ews-graph-transport** (Node). [ews-javascript-api](https://github.com/gautamsi/ews-javascript-api) gets about
  68k downloads a week and hasn't had a release since May 2024. This package plugs into the library's own
  `ConfigureXHR` hook. The library still builds the SOAP request and parses the SOAP response, but the transport
  answers each request from Graph REST calls. Your `FindItems`, `EmailMessage.Bind`, `FindAppointments` and
  `SyncFolderItems` calls stay as they are.
- **EwsGraph.Compat** (C#). The same namespace and type names as the EWS Managed API
  (`Microsoft.Exchange.WebServices.Data`), running on the official Microsoft Graph SDK.
- **ews-graph-audit** (Node) and **ews-doctor** (C#, Roslyn). Both scan a code base, list every EWS call site and
  say whether it is mapped, refused on purpose, or not covered yet.

> **Status: alpha, stub-tested only.** Everything here runs against local stubs built from Microsoft's EWS and
> Graph reference docs, with the real client libraries (ews-javascript-api 0.15.3, EWS Managed API 2.2.0) as the
> baseline. None of it has been run against a real Microsoft 365 tenant. Commercial drop-in replacements exist
> that are tested against live Exchange Online. This is an MIT-licensed subset you verify yourself.

## Node: what "compatible" means here

Twenty call-site programs, written the way the Node projects in our census call the library, run twice from
the same file:

1. stock ews-javascript-api 0.15.3, talking SOAP to an EWS stub;
2. the same library with `GraphXhrApi` as its transport, talking to a Graph v1.0 stub.

Both stubs serve the same seeded mailbox, and the printed results are compared line by line.

| result | scenarios |
|---|---|
| identical output | 17 |
| refused on purpose | 1 |
| runs, with a documented difference | 2 |

Covered: inbox paging, unread + sort, And/Or/Not filters, bind with text and with stored-format bodies,
`LoadPropertiesForItems`, attachment download, send HTML, send with attachment, save draft then `Send()`,
mark read + categorise + move, folder search, folder bind, calendar view + appointment bind, sync, not-found
errors, delete modes, impersonation.

The refusal is a case-sensitive `ContainsSubstring`. Graph's `contains()` ignores case, so translating it would
quietly return extra mail. Instead you get a `ServiceResponseException` whose message starts with
`Not supported on Microsoft Graph:` and says what to do.

The two differences come from Graph itself. Deep `FindFolders` under the root doesn't return Calendar, and
`SyncFolderItems` reports a read/unread flip as `Update` instead of `ReadFlagChange`.

With the Graph stub answering every third request with `429` and `Retry-After: 1`, inbox paging still gives
identical output (4 throttled responses, each waited out). If the stub throttles every request, you get
`ErrorServerBusy` after `maxRetries`.

### Quick start (Node)

```js
const ews = require("ews-javascript-api");
const { GraphXhrApi } = require("ews-graph-transport");

const service = new ews.ExchangeService(ews.ExchangeVersion.Exchange2013_SP1);
service.Credentials = new ews.WebCredentials("unused", "unused"); // the library insists; never sent
service.Url = new ews.Uri("https://outlook.office365.com/EWS/Exchange.asmx"); // never contacted
service.XHRApi = new GraphXhrApi({
  getToken: () => tokens.getGraphToken(), // e.g. MSAL, scope https://graph.microsoft.com/.default
  mailbox: "orders@contoso.com",          // app-only tokens; omit for delegated (/me)
});
// or for every service in the process: ews.ConfigurationApi.ConfigureXHR(new GraphXhrApi({...}))

// the code you already have
const view = new ews.ItemView(50);
const unread = await service.FindItems(ews.WellKnownFolderName.Inbox,
  new ews.SearchFilter.IsEqualTo(ews.EmailMessageSchema.IsRead, false), view);
```

`ExchangeImpersonation` still works: the transport sends those requests to `/users/{smtp}`.

### Audit your Node code first

```
npx ews-graph-audit path/to/repo
```

```
files importing ews-javascript-api: 1
EWS call sites: 6  mapped 2  differs 0  messages-only 1  not-mapped 1  setup 2
mapped by ews-graph-transport (excluding setup): 50% (messages-only sites count as not mapped until checked)
  sync.js:10  Save  -> CreateItem  [messages-only]  creating appointments/contacts/folders is not mapped
  sync.js:11  ResolveName  -> ResolveNames  [not-mapped]  Graph: /users?$filter or /me/people
```

It works on tokens, not types, so `Save`/`Update`/`Delete` show up as "messages-only" until you check whether
they're called on a message or an appointment. Exit code 2 means there's work to do.

## C#: EwsGraph.Compat

Seventeen call-site programs are compiled twice from the same source: once against the real
`Microsoft.Exchange.WebServices` 2.2.0 (SOAP to the EWS stub), once against `EwsGraph.Compat` (REST to the Graph
stub). 14 give identical output, 1 is refused (the same case-sensitive filter) and 2 show the same documented
differences as Node.

```csharp
using Microsoft.Exchange.WebServices.Data;   // unchanged
using EwsGraph.Compat;                         // new

var service = new ExchangeService(ExchangeVersion.Exchange2013_SP1);
service.UseMicrosoftGraph(new GraphCompatOptions
{
    Mailbox = "orders@contoso.com",
    TokenProvider = ct => tokens.GetGraphTokenAsync(ct),
});
```

`ews-doctor path/to/repo --md report.md` binds symbols against the real EWS assembly, so a class that just
happens to be called `ExchangeService` doesn't count. It checks "supported" by reflection against the shim's
public surface.

## Permissions

The app registration needs Graph permissions, not EWS ones. A daemon that reads, sends and syncs mail needs
`Mail.ReadWrite` and `Mail.Send`. Add `Calendars.Read` for calendar views and `User.Read.All` for app-only
`translateExchangeIds`. Limit mailbox access with RBAC for Applications in Exchange Online. An EWS token
(audience `outlook.office365.com`) won't work against Graph.

## How the hard parts are handled (both languages)

- **Ids.** Apps store EWS item ids in databases. Ids at your call sites stay in EWS format. They are converted
  with Graph's `translateExchangeIds`, one batch per response, cached both ways. In the Node suite that's 32 of
  the Graph requests. `translateExchangeIds` isn't available in the US Government L4/L5 clouds.
- **Filters.** `SearchFilter` becomes OData `$filter`. A construct either has an exact Graph form or it's refused.
  That covers extended properties, `Exists`, word-prefix matching, property-to-property comparisons and AQS
  strings. Graph wants `$orderby` properties to lead the `$filter`; for date sorts that's handled.
- **Body type.** EWS returns bodies in their stored format by default; Graph returns HTML. Both shims read
  `PidTagNativeBody` and fetch plain-text mail as text.
- **`Send()` without a copy.** Graph's `/send` always files a copy in Sent Items. The Node transport sets
  `PidTagDeleteAfterSubmit` on the draft first, which is how MAPI clients ask Exchange to drop the copy. It's
  verified on the stub only.
- **Sync state.** An EWS `SyncState` can't be resumed on Graph, so the first sync after the switch starts over.
  Graph delta doesn't say whether an item is new or changed. The state carries a created-time watermark so new
  items still arrive as `Create`.
- **Attachment ids** handed out by the Node transport are opaque and only valid for it. `GetAttachment` needs
  the parent message id on Graph, and EWS doesn't send one.

## What public EWS code actually looks like

I wanted to know which EWS calls real projects make before deciding what to build, so I collected public
GitHub repos that call EWS and were pushed in 2026, labelled them, and split them into a dev half (used to pick
features) and a held-out half that was measured once, after the analysis script was fixed. The held-out half
is 82 repos plus 16 control repos that don't use EWS. Per-repo results with commit hashes are in
[`census/heldout.json`](census/heldout.json).

- **Only 27 of 82 (33%) authenticate with OAuth.** 39 (48%) only use Basic, NTLM or default Windows credentials,
  and 16 build credentials somewhere the scan can't see. Exchange Online stopped accepting Basic auth for EWS
  in October 2022, so a lot of this code talks to on-prem Exchange, which the April 2027 date doesn't touch.
  For ews-javascript-api it's 2 OAuth repos out of 11.
- **C# (EWS Managed API, 23 repos):** ews-doctor finds call sites in 22. Median coverage by EwsGraph.Compat is
  84% of non-setup sites, 5 repos are at 100%. Most used: FindItem (13 repos), GetItem (12), GetFolder and
  FindFolder (9 each). Most common gaps: `Folder.Save`, MIME content, `ResolveName`, extended properties and
  appointment writes.
- **Node (ews-javascript-api, 11 repos):** 10 have call sites, median coverage 100%, 6 at 100%. CalendarView
  is the most common call (6 repos). The gaps are calendar writes (4 repos) and one each for reply, forward
  and availability.
- **Most Node EWS code doesn't use the library.** 32 of the 43 Node repos build the SOAP by hand.
- **Control:** 0 of the 16 non-EWS repos produced a call site.

The auth split comes from a regex scan of the source, not from running anything, so read it as a rough share.

## Not covered yet

Creating, updating or deleting appointments, `CreateReply`/`Forward`, streaming/pull/push notifications (Graph
uses webhooks), `ResolveName`, availability, room lists, contacts, tasks, extended MAPI properties, attachments
over 3 MB (upload sessions) and item attachments. These are refused with a message that names the Graph
alternative, or flagged by the audit tools.

## Run the tests

```
dotnet test                                   # C# shim, stubs, parity, ews-doctor
cd node/ews-graph-transport && npm ci && npm test   # Node transport, parity (starts the stubs via dotnet)
```

Needs the .NET 8 SDK and Node 18+. No tenant, no credentials, no network beyond package restore.

## License

MIT
