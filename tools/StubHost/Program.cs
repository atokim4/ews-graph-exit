using System.Text.Json;
using EwsGraph.Mailbox;
using EwsGraph.Stubs.Ews;
using EwsGraph.Stubs.Graph;

// Line protocol on stdin/stdout, one JSON object per reply:
//   fresh [throttleEvery]  -> dispose previous stubs, start both on fresh copies of the seeded mailbox
//   calls                  -> request log of the current Graph and EWS stubs
//   quit
EwsStubServer? ews = null;
GraphStubServer? graph = null;

async Task Stop()
{
    if (ews is not null) await ews.DisposeAsync();
    if (graph is not null) await graph.DisposeAsync();
    ews = null; graph = null;
}

void Reply(object o) { Console.Out.WriteLine(JsonSerializer.Serialize(o)); Console.Out.Flush(); }

Reply(new { ready = true });
while (Console.In.ReadLine() is { } line)
{
    var parts = line.Trim().Split(' ', StringSplitOptions.RemoveEmptyEntries);
    if (parts.Length == 0) continue;
    try
    {
        switch (parts[0])
        {
            case "fresh":
                await Stop();
                ews = await EwsStubServer.StartAsync(Seed.Create());
                graph = await GraphStubServer.StartAsync(Seed.Create());
                if (parts.Length > 1 && int.TryParse(parts[1], out var every) && every > 0)
                {
                    var retryAfter = parts.Length > 2 && int.TryParse(parts[2], out var ra) ? ra : 1;
                    graph.Throttle = (n, _) => n % every == 0 ? retryAfter : null;
                }
                Reply(new { ews = ews.Url.ToString(), graph = graph.BaseUrl.ToString(), token = GraphStubServer.Token });
                break;
            case "calls":
                Reply(new { graph = graph?.Calls.ToArray() ?? [], ews = ews?.Calls.ToArray() ?? [], throttled = graph?.ThrottledAt.Count ?? 0 });
                break;
            case "quit":
                await Stop();
                return 0;
            default:
                Reply(new { error = "unknown command " + parts[0] });
                break;
        }
    }
    catch (Exception e) { Reply(new { error = e.Message }); }
}
await Stop();
return 0;
