namespace Microsoft.Exchange.WebServices.Data;

public abstract class PropertyDefinitionBase
{
    public abstract string Name { get; }
    public override string ToString() => Name;
}

/// <summary>
/// A first-class EWS property. <see cref="GraphPath"/> is its Microsoft Graph equivalent ($select/$filter/$orderby),
/// or null when Graph v1.0 has no equivalent, in which case using it in a filter or sort fails loudly.
/// </summary>
public sealed class PropertyDefinition : PropertyDefinitionBase
{
    internal PropertyDefinition(string name, string ewsUri, string? graphSelect, string? graphPath, Type valueType)
    {
        Name = name; Uri = ewsUri; GraphSelect = graphSelect; GraphPath = graphPath; ValueType = valueType;
    }

    public override string Name { get; }
    /// <summary>EWS FieldURI, e.g. item:Subject.</summary>
    public string Uri { get; }
    internal string? GraphSelect { get; }
    internal string? GraphPath { get; }
    internal Type ValueType { get; }
}

public static class ItemSchema
{
    public static readonly PropertyDefinition Id = new("Id", "item:ItemId", "id", null, typeof(ItemId));
    public static readonly PropertyDefinition Subject = new("Subject", "item:Subject", "subject", "subject", typeof(string));
    public static readonly PropertyDefinition Body = new("Body", "item:Body", "body", null, typeof(MessageBody));
    public static readonly PropertyDefinition DateTimeReceived = new("DateTimeReceived", "item:DateTimeReceived", "receivedDateTime", "receivedDateTime", typeof(DateTime));
    public static readonly PropertyDefinition DateTimeSent = new("DateTimeSent", "item:DateTimeSent", "sentDateTime", "sentDateTime", typeof(DateTime));
    public static readonly PropertyDefinition DateTimeCreated = new("DateTimeCreated", "item:DateTimeCreated", "createdDateTime", "createdDateTime", typeof(DateTime));
    public static readonly PropertyDefinition Importance = new("Importance", "item:Importance", "importance", "importance", typeof(Importance));
    public static readonly PropertyDefinition HasAttachments = new("HasAttachments", "item:HasAttachments", "hasAttachments", "hasAttachments", typeof(bool));
    public static readonly PropertyDefinition Categories = new("Categories", "item:Categories", "categories", null, typeof(StringList));
    public static readonly PropertyDefinition ParentFolderId = new("ParentFolderId", "item:ParentFolderId", "parentFolderId", null, typeof(FolderId));
    public static readonly PropertyDefinition IsDraft = new("IsDraft", "item:IsDraft", "isDraft", "isDraft", typeof(bool));
    public static readonly PropertyDefinition ItemClass = new("ItemClass", "item:ItemClass", null, null, typeof(string));
    public static readonly PropertyDefinition Size = new("Size", "item:Size", null, null, typeof(int));
    public static readonly PropertyDefinition Attachments = new("Attachments", "item:Attachments", "hasAttachments", null, typeof(AttachmentCollection));
}

public static class EmailMessageSchema
{
    public static readonly PropertyDefinition IsRead = new("IsRead", "message:IsRead", "isRead", "isRead", typeof(bool));
    public static readonly PropertyDefinition From = new("From", "message:From", "from", "from/emailAddress/address", typeof(EmailAddress));
    public static readonly PropertyDefinition Sender = new("Sender", "message:Sender", "sender", "sender/emailAddress/address", typeof(EmailAddress));
    public static readonly PropertyDefinition ToRecipients = new("ToRecipients", "message:ToRecipients", "toRecipients", null, typeof(EmailAddressCollection));
    public static readonly PropertyDefinition CcRecipients = new("CcRecipients", "message:CcRecipients", "ccRecipients", null, typeof(EmailAddressCollection));
    public static readonly PropertyDefinition BccRecipients = new("BccRecipients", "message:BccRecipients", "bccRecipients", null, typeof(EmailAddressCollection));
    public static readonly PropertyDefinition InternetMessageId = new("InternetMessageId", "message:InternetMessageId", "internetMessageId", "internetMessageId", typeof(string));
}

public static class AppointmentSchema
{
    public static readonly PropertyDefinition Start = new("Start", "calendar:Start", "start", "start/dateTime", typeof(DateTime));
    public static readonly PropertyDefinition End = new("End", "calendar:End", "end", "end/dateTime", typeof(DateTime));
    public static readonly PropertyDefinition Location = new("Location", "calendar:Location", "location", null, typeof(string));
    public static readonly PropertyDefinition IsAllDayEvent = new("IsAllDayEvent", "calendar:IsAllDayEvent", "isAllDay", null, typeof(bool));
    public static readonly PropertyDefinition Organizer = new("Organizer", "calendar:Organizer", "organizer", null, typeof(EmailAddress));
}

public static class FolderSchema
{
    public static readonly PropertyDefinition Id = new("Id", "folder:FolderId", "id", null, typeof(FolderId));
    public static readonly PropertyDefinition DisplayName = new("DisplayName", "folder:DisplayName", "displayName", "displayName", typeof(string));
    public static readonly PropertyDefinition TotalCount = new("TotalCount", "folder:TotalCount", "totalItemCount", null, typeof(int));
    public static readonly PropertyDefinition UnreadCount = new("UnreadCount", "folder:UnreadCount", "unreadItemCount", null, typeof(int));
    public static readonly PropertyDefinition ChildFolderCount = new("ChildFolderCount", "folder:ChildFolderCount", "childFolderCount", null, typeof(int));
    public static readonly PropertyDefinition FolderClass = new("FolderClass", "folder:FolderClass", null, null, typeof(string));
    public static readonly PropertyDefinition ParentFolderId = new("ParentFolderId", "folder:ParentFolderId", "parentFolderId", null, typeof(FolderId));
}

public sealed class PropertySet : IEnumerable<PropertyDefinitionBase>
{
    private readonly List<PropertyDefinitionBase> _additional = new();

    public PropertySet() : this(BasePropertySet.IdOnly) { }
    public PropertySet(BasePropertySet basePropertySet) { BasePropertySet = basePropertySet; }
    public PropertySet(params PropertyDefinitionBase[] additionalProperties) : this(BasePropertySet.IdOnly, additionalProperties) { }
    public PropertySet(BasePropertySet basePropertySet, params PropertyDefinitionBase[] additionalProperties)
    {
        BasePropertySet = basePropertySet;
        _additional.AddRange(additionalProperties);
    }
    public PropertySet(BasePropertySet basePropertySet, IEnumerable<PropertyDefinitionBase> additionalProperties)
        : this(basePropertySet, additionalProperties.ToArray()) { }

    public static PropertySet IdOnly => new(BasePropertySet.IdOnly);
    public static PropertySet FirstClassProperties => new(BasePropertySet.FirstClassProperties);

    public BasePropertySet BasePropertySet { get; set; }
    public BodyType? RequestedBodyType { get; set; }
    public int Count => _additional.Count;

    public void Add(PropertyDefinitionBase property) => _additional.Add(property);
    public void AddRange(IEnumerable<PropertyDefinitionBase> properties) => _additional.AddRange(properties);
    public bool Contains(PropertyDefinitionBase property) => _additional.Contains(property);
    public IEnumerator<PropertyDefinitionBase> GetEnumerator() => _additional.GetEnumerator();
    System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
}
