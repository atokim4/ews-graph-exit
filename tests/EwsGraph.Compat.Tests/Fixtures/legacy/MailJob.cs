using System;
using Microsoft.Exchange.WebServices.Data;

// Fixture: a typical legacy EWS mail job (not compiled into the tests; scanned by ews-doctor).
public class MailJob
{
    public void Run(string user, string password)
    {
        var service = new ExchangeService(ExchangeVersion.Exchange2013_SP1);
        service.Credentials = new WebCredentials(user, password);
        service.Url = new Uri("https://outlook.office365.com/EWS/Exchange.asmx");
        var unread = service.FindItems(WellKnownFolderName.Inbox, new SearchFilter.IsEqualTo(EmailMessageSchema.IsRead, false), new ItemView(50));
        foreach (var item in unread)
        {
            item.Load();
            var msg = (EmailMessage)item;
            msg.IsRead = true;
            msg.Update(ConflictResolutionMode.AutoResolve);
        }
        var aqs = service.FindItems(WellKnownFolderName.Inbox, "subject:invoice", new ItemView(10));
        var who = service.ResolveName("ava");
    }
}
