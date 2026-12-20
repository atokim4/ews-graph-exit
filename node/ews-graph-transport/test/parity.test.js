"use strict";
/**
 * The Node parity measurement: every scenario runs (a) with the stock ews-javascript-api 0.15.3 transport against
 * the EWS stub and (b) with GraphXhrApi against the Graph stub, each on a fresh copy of the same seeded mailbox.
 * Transcripts must match line for line, except the documented differences below, where the shim transcript must
 * show the documented refusal / difference. A baseline that throws fails the test (a crash on both sides is not parity).
 */
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const { StubHost } = require("./stubhost");
const { baseline, shim } = require("./parity");
const { SCENARIOS } = require("./scenarios");

const EXPECTED_DIFFERENCES = {
  // Graph string matching ignores case: an exact-case substring filter is refused, never approximated
  contains_case_sensitive: "error: ErrorUnsupportedQueryFilter | Not supported on Microsoft Graph: ContainsSubstring:ComparisonMode.Exact",
  // Graph mailFolders lists mail folders only; EWS deep FindFolders under MsgFolderRoot also returns Calendar
  find_folders_deep: "folders: 7\n",
  // Graph delta has no read-flag-only change type: the flip arrives as an Update carrying the item
  sync_folder_items: "change: Update | Fwd: Meeting notes",
};

let host;
const results = [];
test.before(async () => { host = await StubHost.start(); });
test.after(async () => {
  await host.stop();
  if (process.env.PARITY_OUT) fs.writeFileSync(process.env.PARITY_OUT, JSON.stringify(results, null, 1));
});

for (const name of Object.keys(SCENARIOS)) {
  test(`parity: ${name}`, async () => {
    const b = await baseline(name, await host.fresh());
    const s = await shim(name, await host.fresh());
    const expected = EXPECTED_DIFFERENCES[name];
    const verdict = b === s.transcript ? "match" : expected && s.transcript.includes(expected) ? "documented" : "FAIL";
    results.push({ scenario: name, verdict, graphRequests: s.stats.requests, idTranslations: s.stats.idTranslations, baselineLines: b.split("\n").length - 1 });
    assert.ok(!b.includes("exception:"), `baseline threw:\n${b}`);
    assert.ok(b.trim().length > 0, "empty baseline transcript proves nothing");
    if (expected) assert.ok(s.transcript.includes(expected), `expected documented difference not found.\n--- baseline\n${b}--- shim\n${s.transcript}`);
    else assert.equal(s.transcript, b);
  });
}

test("throttling: 429 + Retry-After on every 3rd Graph request still matches the baseline", async () => {
  const b = await baseline("find_inbox_paged", await host.fresh());
  const t0 = Date.now();
  const s = await shim("find_inbox_paged", await host.fresh(3, 1));
  const ms = Date.now() - t0;
  const calls = await host.calls();
  assert.equal(s.transcript, b);
  assert.ok(calls.throttled >= 3, `throttled ${calls.throttled}`);
  assert.equal(s.stats.throttled, calls.throttled);
  assert.ok(ms >= calls.throttled * 1000, `waited ${ms} ms for ${calls.throttled} Retry-After: 1 responses`);
  results.push({ scenario: "throttled:find_inbox_paged", verdict: "match", graphRequests: s.stats.requests, throttled: calls.throttled, ms });
});

test("throttling: constant 429 surfaces as ErrorServerBusy after maxRetries", async () => {
  const s = await shim("find_inbox_paged", await host.fresh(1, 0), { maxRetries: 1 });
  assert.match(s.transcript, /exception: ServiceResponseException \| .*ApplicationThrottled/);
  assert.equal(s.stats.requests, 2);
});
