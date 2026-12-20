using System.Text;

namespace EwsGraph.Mailbox;

/// <summary>
/// Deterministic sample mailbox (fake people on example.com). Both stubs start from exactly this state, so a
/// scenario's transcript over EWS and over Graph can be compared byte for byte.
/// </summary>
public static class Seed
{
    public static readonly DateTimeOffset Epoch = new(2026, 11, 2, 8, 0, 0, TimeSpan.Zero);

    private static readonly MailAddress[] People =
    {
        new("Ava Stone", "ava.stone@example.com"),
        new("Billing Bot", "billing@vendor.example.net"),
        new("Chen Wu", "chen.wu@example.com"),
        new("Dana Ortiz", "dana@partner.example.org"),
        new("Eli Novak", "eli.novak@example.com"),
    };

    private static readonly string[] Subjects =
    {
        "Invoice INV-{0} for November", "Re: Q4 roadmap review", "Weekly status #{0}", "Contract draft v{0}",
        "Your order {0} has shipped", "Lunch on Thursday?", "[Alert] Disk usage {0}%", "Fwd: Meeting notes",
    };

    public static Mailbox Create(DateTimeOffset? clockStart = null)
    {
        var mb = new Mailbox("svc.mailbox@example.com", "Service Mailbox", clockStart ?? new DateTimeOffset(2026, 12, 1, 12, 0, 0, TimeSpan.Zero));
        var root = mb.AddFolder("Top of Information Store", null, WellKnown.MsgFolderRoot, "IPF");
        var inbox = mb.AddFolder("Inbox", root.Key, WellKnown.Inbox);
        mb.AddFolder("Sent Items", root.Key, WellKnown.SentItems);
        mb.AddFolder("Drafts", root.Key, WellKnown.Drafts);
        mb.AddFolder("Deleted Items", root.Key, WellKnown.DeletedItems);
        var cal = mb.AddFolder("Calendar", root.Key, WellKnown.Calendar, "IPF.Appointment");
        var invoices = mb.AddFolder("Invoices", inbox.Key);
        mb.AddFolder("2026", invoices.Key);
        mb.AddFolder("Support", inbox.Key);

        for (var n = 0; n < 24; n++)
        {
            var sender = People[n % People.Length];
            var subject = string.Format(Subjects[n % Subjects.Length], 1000 + n * 7);
            var received = Epoch.AddHours(n * 13 + (n % 3) * 5).AddMinutes(n * 11 % 60);
            var folder = subject.StartsWith("Invoice", StringComparison.Ordinal) && n % 2 == 0 ? invoices.Key : inbox.Key;
            var item = mb.AddItem(ItemKind.Message, folder, i =>
            {
                i.Subject = subject;
                i.From = sender;
                i.To = new() { mb.Owner };
                if (n % 4 == 1) i.Cc = new() { People[(n + 2) % People.Length] };
                i.Body = n % 5 == 3
                    ? $"Plain text body #{n}.\r\nLine two."
                    : $"<html><body><p>Hello,</p><p>Message <b>#{n}</b> from {sender.Name}.</p></body></html>";
                i.BodyIsHtml = n % 5 != 3;
                i.Received = received; i.Sent = received.AddSeconds(-30); i.Created = received;
                i.IsRead = n % 3 == 0;
                i.Importance = n % 7 == 2 ? "High" : n % 11 == 4 ? "Low" : "Normal";
                if (n % 6 == 0) i.Categories = new() { "Finance" };
            }, log: false);
            if (n % 4 == 0)
                mb.AddAttachment(item.Key, $"report-{n}.pdf", "application/pdf", Bytes(n, 900 + n * 13));
            if (n % 8 == 3)
                mb.AddAttachment(item.Key, $"photo-{n}.png", "image/png", Bytes(n + 100, 300 + n));
        }

        for (var n = 0; n < 9; n++)
        {
            var start = new DateTimeOffset(2026, 12, 14, 9, 0, 0, TimeSpan.Zero).AddDays(n).AddHours(n % 4);
            mb.AddItem(ItemKind.Event, cal.Key, i =>
            {
                i.Subject = n % 3 == 0 ? $"Standup #{n}" : n % 3 == 1 ? $"Customer call {n}" : $"Planning block {n}";
                i.Start = start; i.End = start.AddMinutes(n % 3 == 2 ? 120 : 30);
                i.IsAllDay = false;
                i.Location = n % 2 == 0 ? "Room 2" : "Teams";
                i.Organizer = People[n % People.Length];
                i.Received = Epoch.AddDays(n); i.Created = i.Received;
                i.Body = $"<p>Agenda item {n}</p>"; i.BodyIsHtml = true;
            }, log: false);
        }
        return mb;
    }

    /// <summary>Deterministic pseudo-random bytes (xorshift) so attachments have stable content and size.</summary>
    public static byte[] Bytes(int seed, int length)
    {
        var x = (uint)(seed * 2654435761u) | 1u;
        var b = new byte[length];
        for (var i = 0; i < length; i++) { x ^= x << 13; x ^= x >> 17; x ^= x << 5; b[i] = (byte)x; }
        return b;
    }

    public static string Describe(Mailbox mb) => mb.Read(m =>
    {
        var sb = new StringBuilder();
        foreach (var wk in new[] { WellKnown.Inbox, WellKnown.Calendar })
        {
            var f = m.RequireWellKnown(wk);
            sb.Append(f.DisplayName).Append(": ").Append(m.TotalCount(f.Key)).Append(" items\n");
        }
        return sb.ToString();
    });
}
