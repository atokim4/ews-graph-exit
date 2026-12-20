namespace Microsoft.Exchange.WebServices.Data;

/// <summary>Property bag with EWS semantics: reading a property that was neither loaded nor assigned throws.</summary>
public abstract class ServiceObject
{
    private readonly Dictionary<PropertyDefinition, object?> _values = new();
    private readonly HashSet<PropertyDefinition> _dirty = new();

    private protected ServiceObject(ExchangeService service) { Service = service ?? throw new ArgumentNullException(nameof(service)); }

    public ExchangeService Service { get; }
    internal bool IsNewObject { get; set; } = true;
    internal IReadOnlyCollection<PropertyDefinition> DirtyProperties => _dirty;

    private protected T Get<T>(PropertyDefinition p)
    {
        if (_values.TryGetValue(p, out var v)) return (T)v!;
        if (IsNewObject) return default!;
        throw new ServiceObjectPropertyException("You must load or assign this property before you can read its value.", p);
    }

    private protected void Set(PropertyDefinition p, object? value) { _values[p] = value; _dirty.Add(p); }
    internal void SetLoaded(PropertyDefinition p, object? value) => _values[p] = value;
    internal bool IsLoaded(PropertyDefinition p) => _values.ContainsKey(p);
    internal void ClearDirty() => _dirty.Clear();

    public bool TryGetProperty<T>(PropertyDefinition propertyDefinition, out T? value)
    {
        if (_values.TryGetValue(propertyDefinition, out var v) && v is T t) { value = t; return true; }
        value = default; return false;
    }

    public void Load() => Load(PropertySet.FirstClassProperties);
    public abstract void Load(PropertySet propertySet);
}

public class Item : ServiceObject
{
    internal Item(ExchangeService service) : base(service) { Attachments = new AttachmentCollection(this); }

    public ItemId Id { get => Get<ItemId>(ItemSchema.Id); internal set => SetLoaded(ItemSchema.Id, value); }
    public string Subject { get => Get<string>(ItemSchema.Subject); set => Set(ItemSchema.Subject, value); }
    public MessageBody Body { get => Get<MessageBody>(ItemSchema.Body); set => Set(ItemSchema.Body, value); }
    public DateTime DateTimeReceived => Get<DateTime>(ItemSchema.DateTimeReceived);
    public DateTime DateTimeSent => Get<DateTime>(ItemSchema.DateTimeSent);
    public DateTime DateTimeCreated => Get<DateTime>(ItemSchema.DateTimeCreated);
    public Importance Importance { get => Get<Importance>(ItemSchema.Importance); set => Set(ItemSchema.Importance, value); }
    public bool HasAttachments => Get<bool>(ItemSchema.HasAttachments);
    public bool IsDraft => Get<bool>(ItemSchema.IsDraft);
    public string ItemClass => Get<string>(ItemSchema.ItemClass);
    public int Size => Get<int>(ItemSchema.Size);
    public FolderId ParentFolderId => Get<FolderId>(ItemSchema.ParentFolderId);
    public StringList Categories
    {
        get { if (IsNewObject && !IsLoaded(ItemSchema.Categories)) Set(ItemSchema.Categories, new StringList()); return Get<StringList>(ItemSchema.Categories); }
        set => Set(ItemSchema.Categories, value);
    }

    private readonly AttachmentCollection _attachments = null!;
    public AttachmentCollection Attachments
    {
        get
        {
            if (!IsNewObject && !IsLoaded(ItemSchema.Attachments))
                throw new ServiceObjectPropertyException("You must load or assign this property before you can read its value.", ItemSchema.Attachments);
            return _attachments;
        }
        private init => _attachments = value;
    }
    internal AttachmentCollection AttachmentsUnchecked => _attachments;

    public static Item Bind(ExchangeService service, ItemId id) => Bind(service, id, PropertySet.FirstClassProperties);
    public static Item Bind(ExchangeService service, ItemId id, PropertySet propertySet) => service.Gateway.BindItem<Item>(id, propertySet);

    public override void Load(PropertySet propertySet)
    {
        if (IsNewObject) throw new InvalidOperationException("This operation can't be performed because this service object doesn't have an Id.");
        Service.Gateway.LoadItem(this, propertySet);
    }

    public void Delete(DeleteMode deleteMode) => Service.Gateway.DeleteItem(Id, deleteMode);
    public void Delete(DeleteMode deleteMode, bool suppressReadReceipts) => Delete(deleteMode);

    public Item Move(WellKnownFolderName destinationFolderName) => Move(new FolderId(destinationFolderName));
    public Item Move(FolderId destinationFolderId) => Service.Gateway.MoveItem(Id, destinationFolderId);

    public void Update(ConflictResolutionMode conflictResolutionMode) => Service.Gateway.UpdateItem(this, conflictResolutionMode);
    public void Update(ConflictResolutionMode conflictResolutionMode, bool suppressReadReceipts) => Update(conflictResolutionMode);

    internal void LoadAttachments(IEnumerable<Attachment> list) { _attachments.SetLoaded(list); SetLoaded(ItemSchema.Attachments, _attachments); }
}

public class EmailMessage : Item
{
    public EmailMessage(ExchangeService service) : base(service)
    {
        Set(EmailMessageSchema.ToRecipients, new EmailAddressCollection());
        Set(EmailMessageSchema.CcRecipients, new EmailAddressCollection());
        Set(EmailMessageSchema.BccRecipients, new EmailAddressCollection());
        ClearDirty();
    }

    internal static EmailMessage Existing(ExchangeService service) => new(service) { IsNewObject = false };

    public EmailAddress From { get => Get<EmailAddress>(EmailMessageSchema.From); set => Set(EmailMessageSchema.From, value); }
    public EmailAddress Sender { get => Get<EmailAddress>(EmailMessageSchema.Sender); set => Set(EmailMessageSchema.Sender, value); }
    public EmailAddressCollection ToRecipients => Get<EmailAddressCollection>(EmailMessageSchema.ToRecipients);
    public EmailAddressCollection CcRecipients => Get<EmailAddressCollection>(EmailMessageSchema.CcRecipients);
    public EmailAddressCollection BccRecipients => Get<EmailAddressCollection>(EmailMessageSchema.BccRecipients);
    public bool IsRead { get => Get<bool>(EmailMessageSchema.IsRead); set => Set(EmailMessageSchema.IsRead, value); }
    public string InternetMessageId => Get<string>(EmailMessageSchema.InternetMessageId);

    public static new EmailMessage Bind(ExchangeService service, ItemId id) => Bind(service, id, PropertySet.FirstClassProperties);
    public static new EmailMessage Bind(ExchangeService service, ItemId id, PropertySet propertySet) => service.Gateway.BindItem<EmailMessage>(id, propertySet);

    /// <summary>Saves a draft in Drafts.</summary>
    public void Save() => Save(new FolderId(WellKnownFolderName.Drafts));
    public void Save(WellKnownFolderName parentFolderName) => Save(new FolderId(parentFolderName));
    public void Save(FolderId parentFolderId)
    {
        if (!IsNewObject) throw new InvalidOperationException("This operation can't be performed because this service object already has an ID. To update this service object, use the Update() method instead.");
        Service.Gateway.SaveDraft(this, parentFolderId);
    }

    public void Send() => Service.Gateway.Send(this, saveCopyIn: null, saveCopy: false);
    public void SendAndSaveCopy() => Service.Gateway.Send(this, saveCopyIn: new FolderId(WellKnownFolderName.SentItems), saveCopy: true);
    public void SendAndSaveCopy(WellKnownFolderName destinationFolderName) => SendAndSaveCopy(new FolderId(destinationFolderName));
    public void SendAndSaveCopy(FolderId destinationFolderId) => Service.Gateway.Send(this, destinationFolderId, saveCopy: true);
}

public class Appointment : Item
{
    internal Appointment(ExchangeService service) : base(service) { }
    internal static Appointment Existing(ExchangeService service) => new(service) { IsNewObject = false };

    public DateTime Start { get => Get<DateTime>(AppointmentSchema.Start); set => Set(AppointmentSchema.Start, value); }
    public DateTime End { get => Get<DateTime>(AppointmentSchema.End); set => Set(AppointmentSchema.End, value); }
    public string Location { get => Get<string>(AppointmentSchema.Location); set => Set(AppointmentSchema.Location, value); }
    public bool IsAllDayEvent { get => Get<bool>(AppointmentSchema.IsAllDayEvent); set => Set(AppointmentSchema.IsAllDayEvent, value); }
    public EmailAddress Organizer => Get<EmailAddress>(AppointmentSchema.Organizer);

    public static new Appointment Bind(ExchangeService service, ItemId id) => Bind(service, id, PropertySet.FirstClassProperties);
    public static new Appointment Bind(ExchangeService service, ItemId id, PropertySet propertySet) => service.Gateway.BindItem<Appointment>(id, propertySet);
}

public class Folder : ServiceObject
{
    internal Folder(ExchangeService service) : base(service) { IsNewObject = false; }

    public FolderId Id { get => Get<FolderId>(FolderSchema.Id); internal set => SetLoaded(FolderSchema.Id, value); }
    public string DisplayName { get => Get<string>(FolderSchema.DisplayName); set => Set(FolderSchema.DisplayName, value); }
    public int TotalCount => Get<int>(FolderSchema.TotalCount);
    public int UnreadCount => Get<int>(FolderSchema.UnreadCount);
    public int ChildFolderCount => Get<int>(FolderSchema.ChildFolderCount);
    public string FolderClass => Get<string>(FolderSchema.FolderClass);
    public FolderId ParentFolderId => Get<FolderId>(FolderSchema.ParentFolderId);

    internal FolderId? BoundAs { get; set; }

    public static Folder Bind(ExchangeService service, WellKnownFolderName name) => Bind(service, new FolderId(name), PropertySet.FirstClassProperties);
    public static Folder Bind(ExchangeService service, WellKnownFolderName name, PropertySet propertySet) => Bind(service, new FolderId(name), propertySet);
    public static Folder Bind(ExchangeService service, FolderId id) => Bind(service, id, PropertySet.FirstClassProperties);
    public static Folder Bind(ExchangeService service, FolderId id, PropertySet propertySet) => service.Gateway.BindFolder<Folder>(id, propertySet);

    public override void Load(PropertySet propertySet) => Service.Gateway.LoadFolder(this, propertySet);

    public FindItemsResults<Item> FindItems(ItemView view) => Service.FindItems(Id, view);
    public FindItemsResults<Item> FindItems(SearchFilter searchFilter, ItemView view) => Service.FindItems(Id, searchFilter, view);
    public FindFoldersResults FindFolders(FolderView view) => Service.FindFolders(Id, view);
    public FindFoldersResults FindFolders(SearchFilter searchFilter, FolderView view) => Service.FindFolders(Id, searchFilter, view);
}

public class CalendarFolder : Folder
{
    internal CalendarFolder(ExchangeService service) : base(service) { }

    public static new CalendarFolder Bind(ExchangeService service, WellKnownFolderName name) => Bind(service, new FolderId(name), PropertySet.FirstClassProperties);
    public static new CalendarFolder Bind(ExchangeService service, WellKnownFolderName name, PropertySet propertySet) => Bind(service, new FolderId(name), propertySet);
    public static new CalendarFolder Bind(ExchangeService service, FolderId id) => Bind(service, id, PropertySet.FirstClassProperties);
    public static new CalendarFolder Bind(ExchangeService service, FolderId id, PropertySet propertySet) => service.Gateway.BindFolder<CalendarFolder>(id, propertySet);

    public FindItemsResults<Appointment> FindAppointments(CalendarView view) => Service.FindAppointments(Id, view);
}
