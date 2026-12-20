"use strict";
const ews = require("ews-javascript-api");
const { GraphXhrApi } = require("../dist");
const { run } = require("./scenarios");

/** Baseline: stock ews-javascript-api transport -> EWS stub. */
async function baseline(name, urls) {
  const s = new ews.ExchangeService(ews.ExchangeVersion.Exchange2013_SP1);
  s.Credentials = new ews.WebCredentials("svc.mailbox@example.com", "not-a-real-password");
  s.Url = new ews.Uri(urls.ews);
  return run(name, ews, s);
}

/** Shim: the same call sites; the only change is the transport line. The Exchange URL is never contacted. */
async function shim(name, urls, extra = {}) {
  const s = new ews.ExchangeService(ews.ExchangeVersion.Exchange2013_SP1);
  s.Credentials = new ews.WebCredentials("svc.mailbox@example.com", "not-a-real-password");
  s.Url = new ews.Uri("https://outlook.office365.com/EWS/Exchange.asmx");
  const xhr = new GraphXhrApi({ getToken: () => urls.token, graphBaseUrl: urls.graph, ...extra });
  s.XHRApi = xhr;
  const transcript = await run(name, ews, s);
  return { transcript, stats: { ...xhr.stats } };
}

module.exports = { baseline, shim };
