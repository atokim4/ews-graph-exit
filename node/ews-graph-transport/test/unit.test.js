"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const { DOMParser } = require("@xmldom/xmldom");
const ews = require("ews-javascript-api");
const { El } = require("../dist/xml");
const { translateQuery } = require("../dist/restriction");
const { parseRetryAfter } = require("../dist/graph");
const { GraphXhrApi } = require("../dist");
const { encodeAttachmentId, decodeAttachmentId, decodeSyncState, encodeSyncState } = require("../dist/ids");

const T = 'xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types" xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages"';
function el(xml) { return new El(new DOMParser().parseFromString(`<m:Wrap ${T}>${xml}</m:Wrap>`, "text/xml").documentElement); }
const f = (uri) => `<t:FieldURI FieldURI="${uri}"/>`;
const c = (v) => `<t:FieldURIOrConstant><t:Constant Value="${v}"/></t:FieldURIOrConstant>`;

test("restriction: And/Or/Not with De Morgan keeps negation on leaves", () => {
  const r = el(`<t:Not><t:And><t:IsEqualTo>${f("message:IsRead")}${c("true")}</t:IsEqualTo><t:IsLessThan>${f("item:DateTimeReceived")}${c("2026-11-05T00:00:00Z")}</t:IsLessThan></t:And></t:Not>`);
  assert.deepEqual(translateQuery(r, undefined), { filter: "(isRead ne true or receivedDateTime ge 2026-11-05T00:00:00Z)", orderBy: undefined });
});

test("restriction: date sort with a filter gets the documented leading tautology", () => {
  const q = translateQuery(el(`<t:IsEqualTo>${f("message:IsRead")}${c("false")}</t:IsEqualTo>`),
    el(`<t:FieldOrder Order="Descending">${f("item:DateTimeReceived")}</t:FieldOrder>`));
  assert.deepEqual(q, { filter: "receivedDateTime ge 1900-01-01T00:00:00Z and (isRead eq false)", orderBy: "receivedDateTime desc" });
});

test("restriction: unzoned EWS dates are read as UTC; quotes are doubled", () => {
  assert.equal(translateQuery(el(`<t:IsGreaterThan>${f("item:DateTimeSent")}${c("2026-12-01T10:00:00")}</t:IsGreaterThan>`)).filter, "sentDateTime gt 2026-12-01T10:00:00Z");
  assert.equal(translateQuery(el(`<t:Contains ContainmentMode="Prefixed" ContainmentComparison="IgnoreCase">${f("item:Subject")}<t:Constant Value="O'Brien"/></t:Contains>`)).filter, "startswith(subject,'O''Brien')");
});

for (const [name, xml, construct] of [
  ["case-sensitive substring", `<t:Contains ContainmentMode="Substring" ContainmentComparison="Exact">${f("item:Subject")}<t:Constant Value="x"/></t:Contains>`, "ContainsSubstring:ComparisonMode.Exact"],
  ["word prefix", `<t:Contains ContainmentMode="PrefixOnWords" ContainmentComparison="IgnoreCase">${f("item:Subject")}<t:Constant Value="x"/></t:Contains>`, "ContainsSubstring:ContainmentMode.PrefixOnWords"],
  ["Exists", `<t:Exists>${f("item:Subject")}</t:Exists>`, "Exists:item:Subject"],
  ["extended property", `<t:IsEqualTo><t:ExtendedFieldURI PropertyTag="0x1000" PropertyType="String"/>${c("x")}</t:IsEqualTo>`, "IsEqualTo:ExtendedFieldURI"],
  ["unfilterable property", `<t:IsEqualTo>${f("item:Size")}${c("10")}</t:IsEqualTo>`, "IsEqualTo:item:Size"],
  ["property-to-property", `<t:IsEqualTo>${f("item:DateTimeSent")}<t:FieldURIOrConstant>${f("item:DateTimeReceived")}</t:FieldURIOrConstant></t:IsEqualTo>`, "IsEqualTo:PropertyToProperty"],
]) {
  test(`restriction refuses ${name}`, () => {
    assert.throws(() => translateQuery(el(xml)), (e) => e.code === "ErrorUnsupportedQueryFilter" && e.message.includes("Not supported on Microsoft Graph: " + construct));
  });
}

test("restriction refuses a non-date sort combined with a filter", () => {
  assert.throws(() => translateQuery(el(`<t:IsEqualTo>${f("message:IsRead")}${c("false")}</t:IsEqualTo>`), el(`<t:FieldOrder Order="Ascending">${f("item:Subject")}</t:FieldOrder>`)),
    /SortOrder\+Restriction:item:Subject/);
});

test("Retry-After: seconds, zero, HTTP date, garbage", () => {
  assert.equal(parseRetryAfter("7"), 7);
  assert.equal(parseRetryAfter("0"), 0); // 0 means retry now, not "absent"
  assert.equal(parseRetryAfter(null), undefined);
  assert.equal(parseRetryAfter("soon"), undefined);
  const inTen = new Date(Date.now() + 10_000).toUTCString();
  assert.ok([9, 10, 11].includes(parseRetryAfter(inTen)));
});

test("attachment ids and sync states round-trip and reject foreign values", () => {
  const id = encodeAttachmentId("AAMk-_x", "AAMkAtt=");
  assert.deepEqual(decodeAttachmentId(id), { message: "AAMk-_x", attachment: "AAMkAtt=" });
  assert.equal(decodeAttachmentId("AAMkAGI2TGEwAAA="), null);
  assert.deepEqual(decodeSyncState(encodeSyncState({ link: "https://g/delta?$deltatoken=1", watermark: 5, initial: false })), { link: "https://g/delta?$deltatoken=1", watermark: 5, initial: false });
  assert.equal(decodeSyncState("H4sIAAAAAAAEAO29B2AcSZY"), "foreign");
  assert.equal(decodeSyncState(undefined), null);
});

function service(fetchImpl) {
  const s = new ews.ExchangeService(ews.ExchangeVersion.Exchange2013_SP1);
  s.Credentials = new ews.WebCredentials("a", "b");
  s.Url = new ews.Uri("https://outlook.office365.com/EWS/Exchange.asmx");
  const calls = [];
  s.XHRApi = new GraphXhrApi({ getToken: () => "t", graphBaseUrl: "https://graph.test/v1.0", fetch: async (url, init) => { calls.push(`${init.method} ${url}`); return fetchImpl(url, init); } });
  return { s, calls };
}

test("unmapped operation (ResolveName) is refused with the Graph alternative and no Graph call", async () => {
  const { s, calls } = service(() => { throw new Error("must not be called"); });
  await assert.rejects(s.ResolveName("ava"), (e) => /Not supported on Microsoft Graph: ResolveNames.*\/users/.test(e.message));
  assert.deepEqual(calls, []);
});

test("streaming notifications are refused explicitly", async () => {
  const { s } = service(() => { throw new Error("must not be called"); });
  await assert.rejects(s.SubscribeToStreamingNotifications([new ews.FolderId(ews.WellKnownFolderName.Inbox)], [ews.EventType.NewMail]), /Not supported on Microsoft Graph: Subscribe/);
});

test("FindItems with AQS is refused (Graph $search is a different engine)", async () => {
  const { s, calls } = service(() => { throw new Error("must not be called"); });
  await assert.rejects(s.FindItems(ews.WellKnownFolderName.Inbox, "subject:invoice", new ews.ItemView(5)), /QueryString \(AQS\)/);
  assert.deepEqual(calls, []);
});

test("Graph 401 surfaces as an HTTP 401 to the library, not as a fake EWS result", async () => {
  const { s } = service(async () => new Response(JSON.stringify({ error: { code: "InvalidAuthenticationToken", message: "expired" } }), { status: 401 }));
  await assert.rejects(s.FindItems(ews.WellKnownFolderName.Inbox, new ews.ItemView(5)));
});

test("app-only mailbox option routes to /users/{upn}", async () => {
  const calls = [];
  const s = new ews.ExchangeService(ews.ExchangeVersion.Exchange2013_SP1);
  s.Credentials = new ews.WebCredentials("ignored", "ignored"); // the library insists on credentials; the transport never sends them
  s.Url = new ews.Uri("https://outlook.office365.com/EWS/Exchange.asmx");
  s.XHRApi = new GraphXhrApi({ getToken: () => "t", mailbox: "room1@contoso.test", graphBaseUrl: "https://graph.test/v1.0",
    fetch: async (url, init) => { calls.push(`${init.method} ${decodeURIComponent(url)}`); return new Response(JSON.stringify({ value: [], "@odata.count": 0 }), { status: 200 }); } });
  const r = await s.FindItems(ews.WellKnownFolderName.Inbox, new ews.ItemView(5));
  assert.equal(r.TotalCount, 0);
  assert.match(calls[0], /^GET https:\/\/graph\.test\/v1\.0\/users\/room1@contoso\.test\/mailFolders\/inbox\/messages\?\$top=5&\$count=true/);
});

test("audit: classifies a legacy file's call sites", () => {
  const { audit } = require("../dist/audit");
  const r = audit(require("path").join(__dirname, "fixtures", "legacy-app"));
  const by = Object.fromEntries(r.sites.map((s) => [s.member, s.status]));
  assert.equal(r.files, 1);
  assert.deepEqual(by, { "new ExchangeService": "setup", "new WebCredentials": "setup", FindItems: "mapped", FindAppointments: "mapped", Save: "messages-only", ResolveName: "not-mapped" });
  assert.equal(r.coveragePercent, 50);
});
