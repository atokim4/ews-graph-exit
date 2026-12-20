namespace Microsoft.Exchange.WebServices.Data;

public abstract class ServiceId
{
    protected ServiceId() { }
    protected ServiceId(string uniqueId) { UniqueId = uniqueId ?? throw new ArgumentNullException(nameof(uniqueId)); }

    /// <summary>EWS-format id (standard base64). The shim translates to/from Graph REST ids internally.</summary>
    public string UniqueId { get; internal set; } = "";
    public string? ChangeKey { get; internal set; }

    public override string ToString() => UniqueId;
    public override bool Equals(object? obj) => obj is ServiceId o && o.GetType() == GetType() && o.UniqueId == UniqueId && UniqueId.Length > 0;
    public override int GetHashCode() => UniqueId.GetHashCode(StringComparison.Ordinal);
}

public sealed class ItemId : ServiceId
{
    public ItemId(string uniqueId) : base(uniqueId) { }
    internal ItemId(string uniqueId, string? changeKey) : base(uniqueId) { ChangeKey = changeKey; }
    public static implicit operator ItemId(string uniqueId) => new(uniqueId);
}

public sealed class Mailbox
{
    public Mailbox() { }
    public Mailbox(string smtpAddress) { Address = smtpAddress; }
    public string? Address { get; set; }
    public static implicit operator Mailbox(string smtpAddress) => new(smtpAddress);
}

public sealed class FolderId : ServiceId
{
    public FolderId(string uniqueId) : base(uniqueId) { }
    public FolderId(WellKnownFolderName folderName) { FolderName = folderName; }
    public FolderId(WellKnownFolderName folderName, Mailbox mailbox) { FolderName = folderName; Mailbox = mailbox; }
    internal FolderId(string uniqueId, string? changeKey) : base(uniqueId) { ChangeKey = changeKey; }

    public WellKnownFolderName? FolderName { get; }
    public Mailbox? Mailbox { get; }

    public static implicit operator FolderId(WellKnownFolderName folderName) => new(folderName);
    public static implicit operator FolderId(string uniqueId) => new(uniqueId);

    public override string ToString() => FolderName?.ToString() ?? UniqueId;
    public override bool Equals(object? obj) =>
        obj is FolderId o && (FolderName is not null ? o.FolderName == FolderName && o.Mailbox?.Address == Mailbox?.Address : base.Equals(obj));
    public override int GetHashCode() => FolderName?.GetHashCode() ?? base.GetHashCode();
}

public sealed class AttachmentId : ServiceId
{
    internal AttachmentId(string uniqueId) : base(uniqueId) { }
}

public sealed class ImpersonatedUserId
{
    public ImpersonatedUserId() { }
    public ImpersonatedUserId(ConnectingIdType idType, string id) { IdType = idType; Id = id; }
    public ConnectingIdType IdType { get; set; }
    public string? Id { get; set; }
}
