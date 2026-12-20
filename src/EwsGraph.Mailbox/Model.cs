namespace EwsGraph.Mailbox;

/// <summary>Well-known folders shared by the EWS stub (distinguished folder ids) and the Graph stub (well-known names).</summary>
public enum WellKnown { None, MsgFolderRoot, Inbox, SentItems, Drafts, DeletedItems, Calendar }

public sealed record MailAddress(string Name, string Address);

public sealed class MailFolder
{
    public required int Key { get; init; }
    public required string DisplayName { get; set; }
    public int? ParentKey { get; init; }
    public WellKnown WellKnown { get; init; }
    public string FolderClass { get; init; } = "IPF.Note";
    public int Version { get; set; } = 1;
}

public sealed class MailAttachment
{
    public required int Key { get; init; }
    public required string Name { get; init; }
    public required string ContentType { get; init; }
    public required byte[] Content { get; init; }
    public bool IsInline { get; init; }
    public string? ContentId { get; init; }
    public DateTimeOffset LastModified { get; init; }
}

public enum ItemKind { Message, Event }

public sealed class MailItem
{
    public required int Key { get; init; }
    public required ItemKind Kind { get; init; }
    public required int FolderKey { get; set; }
    public int Version { get; set; } = 1;
    public string Subject { get; set; } = "";
    public string Body { get; set; } = "";
    public bool BodyIsHtml { get; set; } = true;
    public MailAddress? From { get; set; }
    public List<MailAddress> To { get; set; } = new();
    public List<MailAddress> Cc { get; set; } = new();
    public List<MailAddress> Bcc { get; set; } = new();
    public DateTimeOffset Received { get; set; }
    public DateTimeOffset Sent { get; set; }
    public DateTimeOffset Created { get; set; }
    public bool IsRead { get; set; }
    public bool IsDraft { get; set; }
    /// <summary>"Low" | "Normal" | "High" (EWS spelling; Graph lowercases).</summary>
    public string Importance { get; set; } = "Normal";
    public List<string> Categories { get; set; } = new();
    public string InternetMessageId { get; set; } = "";
    public List<MailAttachment> Attachments { get; } = new();
    /// <summary>MAPI PidTagDeleteAfterSubmit (0x0E01): delete instead of saving to Sent Items when submitted.</summary>
    public bool DeleteAfterSubmit { get; set; }
    // calendar
    public DateTimeOffset Start { get; set; }
    public DateTimeOffset End { get; set; }
    public string Location { get; set; } = "";
    public bool IsAllDay { get; set; }
    public MailAddress? Organizer { get; set; }

    public int Size => System.Text.Encoding.UTF8.GetByteCount(Subject + Body) + Attachments.Sum(a => a.Content.Length) + 512;
}

public enum ChangeKind { Create, Update, ReadFlag, Delete }

public sealed record Change(long Seq, int FolderKey, int ItemKey, ChangeKind Kind);
