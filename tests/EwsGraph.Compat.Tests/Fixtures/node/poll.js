// Fixture: ews-javascript-api usage (lexical scan only)
const ews = require('ews-javascript-api');
const svc = new ews.ExchangeService(ews.ExchangeVersion.Exchange2013_SP1);
svc.Url = new ews.Uri('https://outlook.office365.com/EWS/Exchange.asmx');
async function poll() {
  const res = await svc.FindItems(ews.WellKnownFolderName.Inbox, new ews.ItemView(10));
  for (const item of res.Items) { await item.Load(); }
}
