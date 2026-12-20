namespace EwsDoctor;

/// <summary>How a call site fares on Graph through the shim.</summary>
public enum SiteStatus
{
    /// <summary>Compiles against the shim and runs with matching results (per the parity scenarios).</summary>
    Supported,
    /// <summary>Compiles, but the shim throws GraphUnsupportedException by design (no exact Graph form).</summary>
    Refused,
    /// <summary>Compiles and runs, with a documented semantic difference.</summary>
    Differs,
    /// <summary>Member not present in the shim: the call site will not compile after the package swap.</summary>
    Missing,
    /// <summary>Connection setup that has to change once (credentials/URL/autodiscover).</summary>
    Setup,
}

public sealed record OpInfo(string Op, string Graph);

/// <summary>EWS member -> Graph operation, plus members the shim deliberately refuses or treats differently.</summary>
public static class Catalog
{
    private static readonly (string Name, string Op, string Graph)[] Ops =
    {
        ("ExchangeService.FindItems", "FindItem", "GET /users/{id}/mailFolders/{folder}/messages ($filter,$orderby,$top,$skip)"),
        ("Folder.FindItems", "FindItem", "GET /users/{id}/mailFolders/{folder}/messages"),
        ("ExchangeService.FindAppointments", "FindItem(CalendarView)", "GET /users/{id}/calendarView"),
        ("CalendarFolder.FindAppointments", "FindItem(CalendarView)", "GET /users/{id}/calendarView"),
        ("ExchangeService.FindFolders", "FindFolder", "GET /users/{id}/mailFolders/{folder}/childFolders (recursive for Deep)"),
        ("Folder.FindFolders", "FindFolder", "GET .../childFolders"),
        ("ExchangeService.SyncFolderItems", "SyncFolderItems", "GET .../mailFolders/{folder}/messages/delta"),
        ("ExchangeService.SyncFolderHierarchy", "SyncFolderHierarchy", "GET /users/{id}/mailFolders/delta"),
        ("ExchangeService.LoadPropertiesForItems", "GetItem(batch)", "GET /messages/{id} per item or JSON $batch"),
        ("ExchangeService.BindToItems", "GetItem(batch)", "GET /messages/{id} per item or JSON $batch"),
        ("EmailMessage.Bind", "GetItem", "GET /users/{id}/messages/{id}"),
        ("Item.Bind", "GetItem", "GET /users/{id}/messages/{id}"),
        ("Appointment.Bind", "GetItem(calendar)", "GET /users/{id}/events/{id}"),
        ("ServiceObject.Load", "GetItem", "GET /messages/{id} ($select)"),
        ("Item.Load", "GetItem", "GET /messages/{id} ($select)"),
        ("Folder.Bind", "GetFolder", "GET /users/{id}/mailFolders/{folder}"),
        ("CalendarFolder.Bind", "GetFolder(calendar)", "GET /users/{id}/calendar"),
        ("EmailMessage.SendAndSaveCopy", "CreateItem(SendAndSaveCopy)", "POST /users/{id}/sendMail"),
        ("EmailMessage.Send", "SendItem", "POST /users/{id}/sendMail or /messages/{id}/send"),
        ("EmailMessage.Save", "CreateItem(SaveOnly)", "POST /users/{id}/mailFolders/{folder}/messages"),
        ("EmailMessage.Reply", "CreateItem(Reply)", "POST /messages/{id}/reply"),
        ("EmailMessage.Forward", "CreateItem(Forward)", "POST /messages/{id}/forward"),
        ("EmailMessage.CreateReply", "CreateItem(Reply)", "POST /messages/{id}/createReply"),
        ("EmailMessage.CreateForward", "CreateItem(Forward)", "POST /messages/{id}/createForward"),
        ("Item.Update", "UpdateItem", "PATCH /users/{id}/messages/{id}"),
        ("Item.Delete", "DeleteItem", "POST .../move(deleteditems) | DELETE | POST .../permanentDelete"),
        ("Item.Move", "MoveItem", "POST /messages/{id}/move"),
        ("Item.Copy", "CopyItem", "POST /messages/{id}/copy"),
        ("FileAttachment.Load", "GetAttachment", "GET /messages/{id}/attachments/{id}"),
        ("AttachmentCollection.AddFileAttachment", "CreateAttachment", "attachments[] in sendMail or POST /messages/{id}/attachments"),
        ("ItemAttachment", "GetAttachment(item)", "GET .../attachments/{id}?$expand=microsoft.graph.itemattachment/item"),
        ("ExchangeService.ResolveName", "ResolveNames", "GET /users?$filter or /people"),
        ("ExchangeService.GetUserAvailability", "GetUserAvailability", "POST /users/{id}/calendar/getSchedule"),
        ("ExchangeService.SubscribeToStreamingNotifications", "Subscribe(Streaming)", "POST /subscriptions (webhook change notifications)"),
        ("ExchangeService.SubscribeToPullNotifications", "Subscribe(Pull)", "POST /subscriptions or delta polling"),
        ("ExchangeService.SubscribeToPushNotifications", "Subscribe(Push)", "POST /subscriptions"),
        ("StreamingSubscriptionConnection", "GetStreamingEvents", "webhook change notifications"),
        ("ExchangeService.ConvertId", "ConvertId", "POST /users/{id}/translateExchangeIds"),
        ("ExchangeService.ConvertIds", "ConvertId", "POST /users/{id}/translateExchangeIds"),
        ("ExchangeService.GetAttachments", "GetAttachment", "GET .../attachments/{id}"),
        ("ExchangeService.AutodiscoverUrl", "Autodiscover", "(none: Graph endpoint is fixed)"),
        ("Appointment", "CreateItem/UpdateItem(calendar)", "POST/PATCH /users/{id}/events"),
        ("Contact", "Contacts", "/users/{id}/contacts"),
        ("Task", "Tasks", "Microsoft To Do API (/todo/lists)"),
        ("Folder.Save", "CreateFolder", "POST /mailFolders/{folder}/childFolders"),
        ("Folder.Delete", "DeleteFolder", "DELETE /mailFolders/{id}"),
        ("Folder.Empty", "EmptyFolder", "(no single call: list + delete)"),
        ("ExtendedPropertyDefinition", "ExtendedProperty", "singleValueExtendedProperties"),
        ("ExchangeService.ArchiveItems", "ArchiveItem", "POST /messages/{id}/move(archive)"),
        ("ExchangeService.GetInboxRules", "GetInboxRules", "GET /mailFolders/inbox/messageRules"),
        ("ExchangeService.GetUserOofSettings", "GetUserOofSettings", "GET /users/{id}/mailboxSettings/automaticRepliesSetting"),
        ("ExchangeService.SetUserOofSettings", "SetUserOofSettings", "PATCH /users/{id}/mailboxSettings"),
        ("ExchangeService.ExpandGroup", "ExpandDL", "GET /groups/{id}/members"),
        ("ExchangeService.GetRoomLists", "GetRoomLists", "GET /places/microsoft.graph.roomlist"),
        ("ExchangeService.FindConversation", "FindConversation", "GET /messages?$filter=conversationId eq ..."),
    };

    /// <summary>Constructs that compile against the shim but are refused at run time (explicit, documented).</summary>
    public static readonly Dictionary<string, string> Refused = new()
    {
        ["ExchangeService.FindItems(FolderId,String,ViewBase)"] = "AQS query string: no exact Graph equivalent",
        ["ExchangeService.FindItems(WellKnownFolderName,String,ViewBase)"] = "AQS query string: no exact Graph equivalent",
        ["ComparisonMode.Exact"] = "Graph string matching is case-insensitive",
        ["ComparisonMode.IgnoreNonSpacingCharacters"] = "Graph does not fold diacritics",
        ["ComparisonMode.IgnoreCaseAndNonSpacingCharacters"] = "Graph does not fold diacritics",
        ["ContainmentMode.PrefixOnWords"] = "no word-prefix match in $filter",
        ["ContainmentMode.ExactPhrase"] = "no exact-phrase match in $filter",
        ["Exists..ctor"] = "no existence test in Graph $filter",
        ["ExcludesBitmask..ctor"] = "bitmask filters are MAPI-only",
        ["FolderTraversal.SoftDeleted"] = "Graph does not list soft-deleted folders",
        ["ItemTraversal.SoftDeleted"] = "Graph does not list soft-deleted items",
        ["ItemTraversal.Associated"] = "Graph does not expose FAI items",
        ["OffsetBasePoint.End"] = "Graph pages from the start only",
        ["ConflictResolutionMode.NeverOverwrite"] = "Graph PATCH has no change-key precondition",
        ["SyncFolderItemsScope.NormalAndAssociatedItems"] = "Graph delta omits FAI items",
        ["WebCredentials..ctor"] = "Graph needs OAuth (setup change)",
    };

    public static readonly Dictionary<string, string> Differs = new()
    {
        ["ChangeType.ReadFlagChange"] = "Graph delta reports read-flag flips as Update",
        ["FolderTraversal.Deep"] = "FindFolders lists mail folders only (no Calendar/Contacts/Tasks)",
    };

    public static readonly string[] SetupMembers =
    {
        "ExchangeService.Url", "ExchangeService.Credentials", "ExchangeService.AutodiscoverUrl", "ExchangeService.UseDefaultCredentials",
        "OAuthCredentials..ctor", "WebCredentials..ctor", "ExchangeService.TraceEnabled", "ExchangeService.TraceFlags", "ExchangeService.TraceListener",
        "ExchangeService.HttpHeaders", "ExchangeService.UserAgent", "ExchangeService.Timeout", "ExchangeService.PreAuthenticate",
        "ExchangeService.WebProxy", "ExchangeService.ImpersonatedUserId", "ImpersonatedUserId..ctor", "ExchangeService..ctor",
    };

    public static OpInfo? OpFor(string typeMember)
    {
        foreach (var (name, op, graph) in Ops)
            if (typeMember == name) return new OpInfo(op, graph);
        return null;
    }
}
