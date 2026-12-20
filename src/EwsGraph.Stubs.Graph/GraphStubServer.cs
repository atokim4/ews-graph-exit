using System.Collections.Concurrent;
using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;
using EwsGraph.Mailbox;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.Logging;

namespace EwsGraph.Stubs.Graph;

/// <summary>Decides whether a request is throttled. Return the Retry-After seconds to throttle, or null.</summary>
public delegate int? ThrottlePolicy(int requestNumber, HttpRequest request);

/// <summary>
/// Local Microsoft Graph v1.0 endpoint for the mail and calendar calls the shim makes. It is NOT Microsoft Graph:
/// shapes and documented rules (paging, the $filter/$orderby rule, REST-format ids in URLs, 429 + Retry-After)
/// follow the Graph reference; anything outside the subset returns a Graph-style error.
/// </summary>
public sealed class GraphStubServer : IAsyncDisposable
{
    public const string Token = "stub-token";
    private readonly WebApplication _app;
    private int _requests;

    private GraphStubServer(WebApplication app, Mailbox.Mailbox mb) { _app = app; Mailbox = mb; }

    public Mailbox.Mailbox Mailbox { get; }
    public Uri BaseUrl { get; private set; } = null!;
    public ThrottlePolicy? Throttle { get; set; }

    /// <summary>"METHOD /path" of every request (including throttled ones), in order.</summary>
    public ConcurrentQueue<string> Calls { get; } = new();
    public ConcurrentQueue<DateTimeOffset> ThrottledAt { get; } = new();

    public static async Task<GraphStubServer> StartAsync(Mailbox.Mailbox mb, int port = 0)
    {
        var builder = WebApplication.CreateSlimBuilder();
        builder.Logging.ClearProviders();
        builder.WebHost.UseUrls($"http://127.0.0.1:{port}");
        var app = builder.Build();
        var server = new GraphStubServer(app, mb);
        app.Map("/v1.0/{**rest}", server.HandleAsync);
        await app.StartAsync();
        server.BaseUrl = new Uri(app.Urls.First() + "/v1.0");
        return server;
    }

    private async Task HandleAsync(HttpContext ctx)
    {
        var n = Interlocked.Increment(ref _requests);
        var req = ctx.Request;
        Calls.Enqueue($"{req.Method} {req.Path}{(req.QueryString.HasValue ? "?" + Uri.UnescapeDataString(req.QueryString.Value![1..]) : "")}");
        try
        {
            var auth = (string?)req.Headers.Authorization;
            if (auth != "Bearer " + Token) throw new GraphError(401, "InvalidAuthenticationToken", "Access token is empty or invalid.");
            if (Throttle?.Invoke(n, req) is int retryAfter)
            {
                ThrottledAt.Enqueue(DateTimeOffset.UtcNow);
                ctx.Response.Headers.RetryAfter = retryAfter.ToString(CultureInfo.InvariantCulture);
                throw new GraphError(429, "ApplicationThrottled", "Application is over its MailboxConcurrency limit.");
            }
            var segs = req.Path.Value!.Split('/', StringSplitOptions.RemoveEmptyEntries).Skip(1).Select(Uri.UnescapeDataString).ToArray();
            var body = await ReadBody(req);
            if (Environment.GetEnvironmentVariable("GRAPH_STUB_TRACE") is { Length: > 0 } trace)
                await File.AppendAllTextAsync(trace, $"{req.Method} {req.Path} enc={req.Headers.ContentEncoding} {body?.ToJsonString()}\n");
            var result = new GraphRouter(Mailbox, ctx, BaseUrl).Route(segs, body);
            ctx.Response.StatusCode = result.Status;
            if (result.Body is not null)
            {
                ctx.Response.ContentType = "application/json; odata.metadata=minimal; odata.streaming=true";
                await ctx.Response.WriteAsync(result.Body.ToJsonString());
            }
        }
        catch (Exception e) when (e is GraphError or MailboxException or JsonException)
        {
            var (status, code) = e switch
            {
                GraphError g => (g.Status, g.Code),
                MailboxException { Code: "ErrorItemNotFound" or "ErrorFolderNotFound" } m => (404, m.Code),
                MailboxException m => (400, m.Code),
                _ => (400, "BadRequest"),
            };
            ctx.Response.StatusCode = status;
            ctx.Response.ContentType = "application/json";
            await ctx.Response.WriteAsync(new JsonObject
            {
                ["error"] = new JsonObject
                {
                    ["code"] = code, ["message"] = e.Message,
                    ["innerError"] = new JsonObject { ["date"] = DateTime.UtcNow.ToString("s", CultureInfo.InvariantCulture), ["request-id"] = Guid.NewGuid().ToString() },
                },
            }.ToJsonString());
        }
    }

    /// <summary>Reads a JSON body; the Graph SDK gzips request bodies (Content-Encoding: gzip), which Graph accepts.</summary>
    private static async Task<JsonObject?> ReadBody(HttpRequest req)
    {
        if (req.Method is "GET" or "DELETE") return null;
        Stream s = req.Body;
        if (string.Equals(req.Headers.ContentEncoding, "gzip", StringComparison.OrdinalIgnoreCase))
            s = new System.IO.Compression.GZipStream(req.Body, System.IO.Compression.CompressionMode.Decompress);
        using var ms = new MemoryStream();
        await s.CopyToAsync(ms);
        if (ms.Length == 0) return null;
        return JsonNode.Parse(ms.ToArray()) as JsonObject ?? throw new GraphError(400, "BadRequest", "Body must be a JSON object.");
    }

    public async ValueTask DisposeAsync() => await _app.DisposeAsync();
}

internal sealed record Result(int Status, JsonNode? Body);
