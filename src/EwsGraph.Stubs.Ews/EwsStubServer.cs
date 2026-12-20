using System.Collections.Concurrent;
using System.Xml.Linq;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.Logging;

namespace EwsGraph.Stubs.Ews;

/// <summary>
/// Local EWS endpoint (POST /EWS/Exchange.asmx) for tests and demos. It is NOT Exchange: it implements the
/// subset of operations listed in <see cref="EwsOperations"/>, with response shapes taken from Microsoft's EWS
/// reference, and rejects anything else with an explicit error.
/// </summary>
public sealed class EwsStubServer : IAsyncDisposable
{
    private readonly WebApplication _app;
    private readonly EwsOperations _ops;

    private EwsStubServer(WebApplication app, Mailbox.Mailbox mb) { _app = app; _ops = new EwsOperations(mb); Mailbox = mb; }

    public Mailbox.Mailbox Mailbox { get; }
    public Uri Url { get; private set; } = null!;

    /// <summary>Operation names received, in order (used to count round trips per scenario).</summary>
    public ConcurrentQueue<string> Calls { get; } = new();

    public static async Task<EwsStubServer> StartAsync(Mailbox.Mailbox mb, int port = 0)
    {
        var builder = WebApplication.CreateSlimBuilder();
        builder.Logging.ClearProviders();
        builder.WebHost.UseUrls($"http://127.0.0.1:{port}");
        var app = builder.Build();
        var server = new EwsStubServer(app, mb);
        app.MapPost("/EWS/Exchange.asmx", server.HandleAsync);
        await app.StartAsync();
        server.Url = new Uri(app.Urls.First() + "/EWS/Exchange.asmx");
        return server;
    }

    private async Task HandleAsync(HttpContext ctx)
    {
        XDocument doc;
        try { doc = await XDocument.LoadAsync(ctx.Request.Body, LoadOptions.None, ctx.RequestAborted); }
        catch (System.Xml.XmlException e) { await WriteFault(ctx, "ErrorSchemaValidation", e.Message); return; }

        var op = doc.Root?.Element(Ns.Soap + "Body")?.Elements().FirstOrDefault();
        if (op is null) { await WriteFault(ctx, "ErrorInvalidRequest", "SOAP body is empty."); return; }
        Calls.Enqueue(op.Name.LocalName);
        if (Environment.GetEnvironmentVariable("EWS_STUB_TRACE") is { Length: > 0 } trace)
            await File.AppendAllTextAsync(trace, op.ToString() + "\n----\n");

        IReadOnlyList<ResponseMessage> messages;
        try { messages = _ops.Dispatch(op); }
        catch (EwsFault f) { await WriteFault(ctx, f.Code, f.Message); return; }
        catch (Mailbox.MailboxException f) { await WriteFault(ctx, f.Code, f.Message); return; }

        var name = op.Name.LocalName;
        var body = new XElement(Ns.M + (name + "Response"),
            new XAttribute(XNamespace.Xmlns + "m", Ns.M), new XAttribute(XNamespace.Xmlns + "t", Ns.T),
            new XElement(Ns.M + "ResponseMessages", messages.Select(m =>
            {
                var el = new XElement(Ns.M + (name + "ResponseMessage"), new XAttribute("ResponseClass", m.ErrorCode is null ? "Success" : "Error"));
                if (m.ErrorCode is not null)
                {
                    el.Add(new XElement(Ns.M + "MessageText", m.ErrorText), new XElement(Ns.M + "ResponseCode", m.ErrorCode),
                        new XElement(Ns.M + "DescriptiveLinkKey", 0));
                    return el;
                }
                el.Add(new XElement(Ns.M + "ResponseCode", "NoError"));
                el.Add(m.Content);
                return el;
            })));
        await WriteEnvelope(ctx, 200, body);
    }

    private static XElement ServerVersion() => new(Ns.T + "ServerVersionInfo",
        new XAttribute("MajorVersion", 15), new XAttribute("MinorVersion", 20),
        new XAttribute("MajorBuildNumber", 8000), new XAttribute("MinorBuildNumber", 0),
        new XAttribute("Version", "V2018_01_08"));

    private static async Task WriteEnvelope(HttpContext ctx, int status, XElement body)
    {
        var env = new XElement(Ns.Soap + "Envelope", new XAttribute(XNamespace.Xmlns + "s", Ns.Soap),
            new XElement(Ns.Soap + "Header", ServerVersion()), new XElement(Ns.Soap + "Body", body));
        ctx.Response.StatusCode = status;
        ctx.Response.ContentType = "text/xml; charset=utf-8";
        await ctx.Response.WriteAsync(new XDeclaration("1.0", "utf-8", null) + env.ToString(SaveOptions.DisableFormatting));
    }

    private static Task WriteFault(HttpContext ctx, string code, string message) =>
        WriteEnvelope(ctx, 500, new XElement(Ns.Soap + "Fault",
            new XElement("faultcode", "a:" + code),
            new XElement("faultstring", message),
            new XElement("detail",
                new XElement(Ns.M + "ResponseCode", code), new XElement(Ns.M + "Message", message))));

    public async ValueTask DisposeAsync() => await _app.DisposeAsync();
}
