// sample legacy call sites (fixture for the audit test, not a real app)
const ews = require("ews-javascript-api");
const exch = new ews.ExchangeService(ews.ExchangeVersion.Exchange2013);
exch.Credentials = new ews.WebCredentials("user", "pass");
exch.Url = new ews.Uri("https://outlook.office365.com/EWS/Exchange.asmx");
async function run() {
  const res = await exch.FindItems(ews.WellKnownFolderName.Inbox, new ews.ItemView(10));
  const appts = await exch.FindAppointments(ews.WellKnownFolderName.Calendar, new ews.CalendarView(ews.DateTime.Now, ews.DateTime.Now.AddDays(7)));
  const appt = new ews.Appointment(exch);
  await appt.Save(ews.SendInvitationsMode.SendToNone);
  const who = await exch.ResolveName("ava");
  return [res, appts, who];
}
module.exports = { run };
