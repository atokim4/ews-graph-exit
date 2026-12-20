using System.Collections;

namespace Microsoft.Exchange.WebServices.Data;

public sealed class MessageBody
{
    public MessageBody() { }
    public MessageBody(string text) : this(BodyType.HTML, text) { }
    public MessageBody(BodyType bodyType, string text) { BodyType = bodyType; Text = text; }
    public BodyType BodyType { get; set; } = BodyType.HTML;
    public string? Text { get; set; }
    public static implicit operator MessageBody(string textBody) => new(BodyType.HTML, textBody);
    public static implicit operator string?(MessageBody? messageBody) => messageBody?.Text;
    public override string ToString() => Text ?? "";
}

public class EmailAddress
{
    public EmailAddress() { }
    public EmailAddress(string smtpAddress) { Address = smtpAddress; }
    public EmailAddress(string name, string smtpAddress) { Name = name; Address = smtpAddress; }
    public EmailAddress(string name, string address, string routingType) { Name = name; Address = address; RoutingType = routingType; }
    public string? Name { get; set; }
    public string? Address { get; set; }
    public string? RoutingType { get; set; } = "SMTP";
    public static implicit operator EmailAddress(string smtpAddress) => new(smtpAddress);
    public override string ToString() => string.IsNullOrEmpty(Name) ? Address ?? "" : $"{Name} <{Address}>";
}

public sealed class EmailAddressCollection : IEnumerable<EmailAddress>
{
    private readonly List<EmailAddress> _items = new();
    internal EmailAddressCollection() { }
    internal EmailAddressCollection(IEnumerable<EmailAddress> items) { _items.AddRange(items); }
    internal bool IsDirty { get; private set; }

    public int Count => _items.Count;
    public EmailAddress this[int index] => _items[index];
    public void Add(EmailAddress emailAddress) { _items.Add(emailAddress); IsDirty = true; }
    public EmailAddress Add(string smtpAddress) { var a = new EmailAddress(smtpAddress); Add(a); return a; }
    public EmailAddress Add(string name, string smtpAddress) { var a = new EmailAddress(name, smtpAddress); Add(a); return a; }
    public void AddRange(IEnumerable<EmailAddress> emailAddresses) { foreach (var a in emailAddresses) Add(a); }
    public void AddRange(IEnumerable<string> smtpAddresses) { foreach (var a in smtpAddresses) Add(a); }
    public void Clear() { _items.Clear(); IsDirty = true; }
    public bool Remove(EmailAddress emailAddress) { IsDirty = true; return _items.Remove(emailAddress); }
    public void RemoveAt(int index) { _items.RemoveAt(index); IsDirty = true; }
    public IEnumerator<EmailAddress> GetEnumerator() => _items.GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}

public sealed class StringList : IEnumerable<string>
{
    private readonly List<string> _items = new();
    public StringList() { }
    public StringList(IEnumerable<string> strings) { _items.AddRange(strings); }
    internal bool IsDirty { get; private set; }
    public int Count => _items.Count;
    public string this[int index] => _items[index];
    public void Add(string s) { _items.Add(s); IsDirty = true; }
    public void AddRange(IEnumerable<string> strings) { _items.AddRange(strings); IsDirty = true; }
    public bool Contains(string s) => _items.Contains(s);
    public bool Remove(string s) { IsDirty = true; return _items.Remove(s); }
    public void Clear() { _items.Clear(); IsDirty = true; }
    public IEnumerator<string> GetEnumerator() => _items.GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    public override string ToString() => string.Join(",", _items);
}

public abstract class Attachment
{
    private protected Attachment(Item owner) { Owner = owner; }
    internal Item Owner { get; }
    public string? Id { get; internal set; }
    public string? Name { get; set; }
    public string? ContentType { get; set; }
    public string? ContentId { get; set; }
    public int Size { get; internal set; }
    internal void SetSize(int size) => Size = size;
    public bool IsInline { get; set; }
    public DateTime LastModifiedTime { get; internal set; }
    internal bool IsNew => Id is null;
}

public sealed class FileAttachment : Attachment
{
    internal FileAttachment(Item owner) : base(owner) { }
    private byte[]? _content;
    public byte[]? Content { get => _content; internal set { _content = value; if (value is not null) Size = value.Length; } }
    public bool IsContactPhoto { get; set; }

    /// <summary>Downloads the attachment content (GET .../attachments/{id}).</summary>
    public void Load()
    {
        if (IsNew) throw new InvalidOperationException("This operation isn't supported on attachments that haven't been saved.");
        Owner.Service.Gateway.LoadAttachment(this);
    }

    public void Load(string fileName) { Load(); File.WriteAllBytes(fileName, Content!); }
    public void Load(Stream stream) { Load(); stream.Write(Content!, 0, Content!.Length); }
}

public sealed class AttachmentCollection : IEnumerable<Attachment>
{
    private readonly List<Attachment> _items = new();
    internal AttachmentCollection(Item owner) { Owner = owner; }
    internal Item Owner { get; }
    internal IEnumerable<FileAttachment> Unsaved => _items.OfType<FileAttachment>().Where(a => a.IsNew);
    internal void SetLoaded(IEnumerable<Attachment> attachments) { _items.Clear(); _items.AddRange(attachments); }

    public int Count => _items.Count;
    public Attachment this[int index] => _items[index];

    public FileAttachment AddFileAttachment(string fileName) => AddFileAttachment(Path.GetFileName(fileName), File.ReadAllBytes(fileName));
    public FileAttachment AddFileAttachment(string name, string fileName) => AddFileAttachment(name, File.ReadAllBytes(fileName));
    public FileAttachment AddFileAttachment(string name, Stream contentStream)
    {
        using var ms = new MemoryStream();
        contentStream.CopyTo(ms);
        return AddFileAttachment(name, ms.ToArray());
    }
    public FileAttachment AddFileAttachment(string name, byte[] content)
    {
        var a = new FileAttachment(Owner) { Name = name, Content = content };
        _items.Add(a);
        return a;
    }

    public void Clear()
    {
        if (_items.Any(a => !a.IsNew)) throw new GraphUnsupportedLocal("AttachmentCollection.Clear on a saved item");
        _items.Clear();
    }

    public IEnumerator<Attachment> GetEnumerator() => _items.GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}

internal sealed class GraphUnsupportedLocal(string construct)
    : ServiceLocalException($"Not supported by the shim yet: {construct}.");
