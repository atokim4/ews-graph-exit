using System.Diagnostics;
using Microsoft.Exchange.WebServices.Data;
using Microsoft.Graph;
using Microsoft.Graph.Users.Item;
using Microsoft.Graph.Users.Item.TranslateExchangeIds;
using Microsoft.Graph.Models;
using Microsoft.Kiota.Abstractions;
using Microsoft.Kiota.Abstractions.Authentication;
using Microsoft.Kiota.Http.HttpClientLibrary.Middleware;
using Microsoft.Kiota.Http.HttpClientLibrary.Middleware.Options;

namespace EwsGraph.Compat.Graph;

/// <summary>
/// Everything that touches Microsoft Graph goes through here: client construction (official SDK, its retry
/// handler honours Retry-After), mailbox resolution, EWS id &lt;-&gt; REST id translation via translateExchangeIds
/// (cached both ways), and Graph error -&gt; ServiceResponseException mapping.
/// </summary>
internal sealed partial class GraphGateway
{
    private readonly ExchangeService _service;
    private readonly GraphCompatOptions _options;
    private readonly GraphServiceClient _client;
    private readonly Dictionary<string, string> _ewsToRest = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _restToEws = new(StringComparer.Ordinal);
    private readonly object _idGate = new();
    private string? _mailbox;

    public GraphGateway(ExchangeService service, GraphCompatOptions options)
    {
        _service = service;
        _options = options;
        if (options.MaxRetries is < 0 or > 10) throw new ArgumentOutOfRangeException(nameof(options), "MaxRetries must be 0..10.");
        var handlers = GraphClientFactory.CreateDefaultHandlers().ToList();
        var i = handlers.FindIndex(h => h is RetryHandler);
        var retry = new RetryHandler(new RetryHandlerOption { MaxRetry = options.MaxRetries, Delay = 3 });
        if (i >= 0) handlers[i] = retry; else handlers.Add(retry);
        handlers.Add(new StatsHandler(this)); // innermost: sees every attempt, including retries
        var http = GraphClientFactory.Create(handlers, finalHandler: options.InnerHandler ?? new HttpClientHandler(), disposeHandler: true);
        http.BaseAddress = options.BaseUrl;
        http.Timeout = TimeSpan.FromSeconds(Math.Max(100, options.MaxRetryAfterSeconds * (options.MaxRetries + 1) + 30));
        _client = new GraphServiceClient(http, new TokenAuth(service, options), options.BaseUrl.ToString().TrimEnd('/'));
    }

    /// <summary>HTTP requests sent (including retries), for measurements.</summary>
    public int RequestCount;
    public int ThrottledCount;
    public int TranslateCalls;

    // ---------- plumbing ----------
    internal T Run<T>(Func<Task<T>> call)
    {
        try { return Task.Run(call).GetAwaiter().GetResult(); }
        catch (Exception e) { throw ErrorMap.ToEws(e); }
    }

    internal void Run(Func<Task> call) => Run(async () => { await call().ConfigureAwait(false); return 0; });

    internal UserItemRequestBuilder User => _client.Users[ResolveMailbox()];

    private string ResolveMailbox()
    {
        if (_mailbox is not null) return _mailbox;
        var m = _options.Mailbox
            ?? (_service.ImpersonatedUserId is { Id: { Length: > 0 } id } ? id : null)
            ?? _service.AutodiscoverAddress;
        if (m is null)
        {
            var me = Run(() => _client.Me.GetAsync(rc => rc.QueryParameters.Select = new[] { "id", "userPrincipalName" }));
            m = me?.Id ?? throw new ServiceRequestException("Could not resolve the signed-in user via /me.");
        }
        return _mailbox = m;
    }

    // ---------- ids ----------
    /// <summary>EWS ids to REST ids, one translateExchangeIds call per uncached batch of up to 1000.</summary>
    internal IReadOnlyList<string> ToRest(IReadOnlyList<string> ewsIds) => Translate(ewsIds, ExchangeIdFormat.EwsId, ExchangeIdFormat.RestId, _ewsToRest, _restToEws);
    internal IReadOnlyList<string> ToEws(IReadOnlyList<string> restIds) => Translate(restIds, ExchangeIdFormat.RestId, ExchangeIdFormat.EwsId, _restToEws, _ewsToRest);
    internal string ToRest(string ewsId) => ToRest(new[] { ewsId })[0];
    internal string ToEws(string restId) => ToEws(new[] { restId })[0];

    private IReadOnlyList<string> Translate(IReadOnlyList<string> ids, ExchangeIdFormat from, ExchangeIdFormat to,
        Dictionary<string, string> forward, Dictionary<string, string> backward)
    {
        List<string> missing;
        lock (_idGate) missing = ids.Where(x => !forward.ContainsKey(x)).Distinct(StringComparer.Ordinal).ToList();
        foreach (var chunk in missing.Chunk(1000))
        {
            Interlocked.Increment(ref TranslateCalls);
            var resp = Run(() => User.TranslateExchangeIds.PostAsTranslateExchangeIdsPostResponseAsync(new TranslateExchangeIdsPostRequestBody
            {
                InputIds = chunk.ToList(), SourceIdType = from, TargetIdType = to,
            }));
            lock (_idGate)
            {
                foreach (var r in resp?.Value ?? new List<ConvertIdResult>())
                {
                    if (r.SourceId is null || r.TargetId is null)
                        throw new ServiceResponseException(ServiceError.ErrorInvalidIdMalformed, r.ErrorDetails?.Message ?? "Id is malformed.", r.ErrorDetails?.Code, 400, null);
                    forward[r.SourceId] = r.TargetId;
                    backward[r.TargetId] = r.SourceId;
                }
            }
        }
        lock (_idGate)
            return ids.Select(x => forward.TryGetValue(x, out var t) ? t
                : throw new ServiceResponseException(ServiceError.ErrorInvalidIdMalformed, "Id is malformed.", null, 400, null)).ToList();
    }

    /// <summary>Graph segment for a folder: a well-known name or the REST id.</summary>
    internal string FolderSegment(FolderId id)
    {
        if (id.Mailbox?.Address is { } other && !string.Equals(other, ResolveMailbox(), StringComparison.OrdinalIgnoreCase))
            throw new GraphUnsupportedException("FolderId:OtherMailbox", "Folders of another mailbox need their own ExchangeService (set GraphCompatOptions.Mailbox).");
        if (id.FolderName is { } wk)
            return wk switch
            {
                WellKnownFolderName.Inbox => "inbox", WellKnownFolderName.SentItems => "sentitems",
                WellKnownFolderName.Drafts => "drafts", WellKnownFolderName.DeletedItems => "deleteditems",
                WellKnownFolderName.MsgFolderRoot => "msgfolderroot", WellKnownFolderName.JunkEmail => "junkemail",
                WellKnownFolderName.Outbox => "outbox", WellKnownFolderName.ArchiveMsgFolderRoot => "archive",
                WellKnownFolderName.ConversationHistory => "conversationhistory", WellKnownFolderName.SyncIssues => "syncissues",
                WellKnownFolderName.Conflicts => "conflicts", WellKnownFolderName.LocalFailures => "localfailures",
                WellKnownFolderName.ServerFailures => "serverfailures", WellKnownFolderName.SearchFolders => "searchfolders",
                WellKnownFolderName.RecoverableItemsDeletions => "recoverableitemsdeletions",
                WellKnownFolderName.Calendar => throw new InvalidOperationException("calendar is not a mail folder"),
                _ => throw new GraphUnsupportedException("WellKnownFolderName." + wk, "Graph v1.0 mailFolders has no well-known name for this folder."),
            };
        return ToRest(id.UniqueId);
    }

    internal static bool IsCalendar(FolderId id) => id.FolderName == WellKnownFolderName.Calendar;

    // ---------- pipeline helpers ----------
    private sealed class TokenAuth(ExchangeService service, GraphCompatOptions options) : IAuthenticationProvider
    {
        public async Task AuthenticateRequestAsync(RequestInformation request, Dictionary<string, object>? additionalAuthenticationContext = null, CancellationToken cancellationToken = default)
        {
            string token;
            if (options.TokenProvider is not null) token = await options.TokenProvider(cancellationToken).ConfigureAwait(false);
            else if (service.Credentials is OAuthCredentials o) token = o.Token;
            else if (service.Credentials is WebCredentials)
                throw new GraphUnsupportedException("WebCredentials", "Microsoft Graph accepts only OAuth tokens. Set GraphCompatOptions.TokenProvider (MSAL client credentials or delegated).");
            else throw new ServiceLocalException("No credentials: set GraphCompatOptions.TokenProvider.");
            request.Headers.Add("Authorization", "Bearer " + token);
        }
    }

    private sealed class StatsHandler(GraphGateway gw) : DelegatingHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            Interlocked.Increment(ref gw.RequestCount);
            var sw = Stopwatch.StartNew();
            var resp = await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
            if ((int)resp.StatusCode == 429) Interlocked.Increment(ref gw.ThrottledCount);
            if (resp.Headers.RetryAfter?.Delta is { } d && d.TotalSeconds > gw._options.MaxRetryAfterSeconds)
                throw new ServiceResponseException(ServiceError.ErrorServerBusy, $"Graph asked to wait {d.TotalSeconds}s, above MaxRetryAfterSeconds.", "TooManyRequests", 429, null);
            gw._options.Trace?.Invoke($"{request.Method} {request.RequestUri?.PathAndQuery} -> {(int)resp.StatusCode} {sw.ElapsedMilliseconds}ms");
            return resp;
        }
    }
}
