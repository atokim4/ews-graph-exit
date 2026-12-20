using System.Buffers.Binary;

namespace EwsGraph.Mailbox;

/// <summary>
/// Deterministic Exchange-shaped identifiers. An EWS id is standard base64; the REST (Graph) id of the same
/// object is the URL-safe form ('/' -> '-', '+' -> '_'), which is how Exchange Online relates the two formats.
/// The prefix bytes are chosen so that real ids contain '+' and '/' and a naive client that skips translation
/// sends ids the Graph stub does not know.
/// </summary>
public static class Ids
{
    private static readonly byte[] ItemPrefix = { 0x00, 0x03, 0x24, 0xFB, 0xEF, 0xBE, 0xFF, 0x3E };
    private static readonly byte[] FolderPrefix = { 0x00, 0x2E, 0x00, 0xFB, 0xEF, 0xBE, 0xFF, 0x01 };
    private static readonly byte[] AttachPrefix = { 0x00, 0x03, 0x24, 0xFF, 0xFE, 0xFB, 0xBF, 0x12 };

    public static string EwsItemId(int key) => Encode(ItemPrefix, key, 0);
    public static string EwsFolderId(int key) => Encode(FolderPrefix, key, 0);
    public static string EwsAttachmentId(int itemKey, int attKey) => Encode(AttachPrefix, itemKey, attKey);

    public static string ToRest(string ewsId) => ewsId.Replace('/', '-').Replace('+', '_');
    public static string ToEws(string restId) => restId.Replace('-', '/').Replace('_', '+');

    public static string RestItemId(int key) => ToRest(EwsItemId(key));
    public static string RestFolderId(int key) => ToRest(EwsFolderId(key));
    public static string RestAttachmentId(int itemKey, int attKey) => ToRest(EwsAttachmentId(itemKey, attKey));

    public static string ChangeKey(int key, int version)
    {
        Span<byte> b = stackalloc byte[12];
        BinaryPrimitives.WriteInt32BigEndian(b, 0x09000000);
        BinaryPrimitives.WriteInt32BigEndian(b[4..], key);
        BinaryPrimitives.WriteInt32BigEndian(b[8..], version);
        return Convert.ToBase64String(b);
    }

    public static bool TryItemKey(string id, out int key) => TryDecode(id, ItemPrefix, out key, out _);
    public static bool TryFolderKey(string id, out int key) => TryDecode(id, FolderPrefix, out key, out _);
    public static bool TryAttachmentKey(string id, out int itemKey, out int attKey) => TryDecode(id, AttachPrefix, out itemKey, out attKey);

    /// <summary>True when the id is in EWS (standard base64) format, false when REST (url-safe).</summary>
    public static bool IsRestFormat(string id) => id.IndexOfAny(new[] { '-', '_' }) >= 0;

    private static string Encode(byte[] prefix, int a, int b)
    {
        var buf = new byte[prefix.Length + 8 + 1];
        prefix.CopyTo(buf, 0);
        BinaryPrimitives.WriteInt32BigEndian(buf.AsSpan(prefix.Length), a);
        BinaryPrimitives.WriteInt32BigEndian(buf.AsSpan(prefix.Length + 4), b);
        buf[^1] = 0xFF;
        return Convert.ToBase64String(buf);
    }

    private static bool TryDecode(string id, byte[] prefix, out int a, out int b)
    {
        a = b = 0;
        byte[] buf;
        try { buf = Convert.FromBase64String(id); }
        catch (FormatException) { return false; }
        if (buf.Length != prefix.Length + 9 || !buf.AsSpan(0, prefix.Length).SequenceEqual(prefix)) return false;
        a = BinaryPrimitives.ReadInt32BigEndian(buf.AsSpan(prefix.Length));
        b = BinaryPrimitives.ReadInt32BigEndian(buf.AsSpan(prefix.Length + 4));
        return true;
    }
}
