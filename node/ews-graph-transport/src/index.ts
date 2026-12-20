import { envelope, fault, parseSoap, ProtocolError, x, xt } from "./xml";
import { GraphClient, GraphClientOptions, GraphHttpError, GraphStats, TokenProvider } from "./graph";
import { Operations } from "./ops";
import { EwsError, ewsCodeForGraph } from "./errors";

export { GraphHttpError, UnsupportedOnGraph } from "./exports";
export type { GraphStats, TokenProvider };

export interface GraphTransportOptions {
  /** Returns a Microsoft Graph access token (Mail.ReadWrite, Mail.Send, Calendars.Read; User.Read.All for translateExchangeIds with app-only). */
  getToken: TokenProvider;
  /** Mailbox for app-only tokens (UPN or user id). Omit with delegated tokens to use /me. ExchangeImpersonation overrides it per request. */
  mailbox?: string;
  /** Default https://graph.microsoft.com/v1.0 */
  graphBaseUrl?: string;
  /** Retries after 429/503/504, honouring Retry-After. Default 3. */
  maxRetries?: number;
  maxRetryAfterSeconds?: number;
  fetch?: typeof fetch;
  /** Called with every SOAP operation name and the Graph requests it cost (for migration dashboards / tests). */
  onOperation?: (op: string, graphRequests: number) => void;
}

interface XhrOptions {
  type?: string;
  url?: string;
  data?: string;
  headers?: Record<string, string>;
}

interface XhrResponse {
  status: number;
  statusText: string;
  responseText: string;
  response: string;
  readyState: 4;
  headers: Record<string, string>;
  getAllResponseHeaders(): string;
  getResponseHeader(name: string): string | null;
}

/**
 * An IXHRApi for ews-javascript-api that answers EWS SOAP requests from Microsoft Graph. The library builds the
 * SOAP request and parses the SOAP response exactly as it does against Exchange, so call sites, types and errors
 * stay the same:
 *
 *   ConfigurationApi.ConfigureXHR(new GraphXhrApi({ getToken }))   // or service.XHRApi = new GraphXhrApi(...)
 */
export class GraphXhrApi {
  readonly graph: GraphClient;
  private readonly ops: Operations;

  constructor(private readonly options: GraphTransportOptions) {
    const g: GraphClientOptions = { getToken: options.getToken, baseUrl: options.graphBaseUrl, maxRetries: options.maxRetries, maxRetryAfterSeconds: options.maxRetryAfterSeconds, fetch: options.fetch };
    this.graph = new GraphClient(g);
    this.ops = new Operations(this.graph, { mailbox: options.mailbox });
  }

  get apiName(): string {
    return "ews-graph-transport";
  }

  get stats(): GraphStats {
    return this.graph.stats;
  }

  async xhr(xhroptions: XhrOptions): Promise<XhrResponse> {
    const before = this.graph.stats.requests;
    let opName = "?";
    try {
      const req = parseSoap(xhroptions.data ?? "");
      opName = req.op.name;
      try {
        return respond(200, envelope(await this.ops.handle(req)));
      } catch (e) {
        // request-level refusal or Graph error: one error ResponseMessage, which the library raises as ServiceResponseException
        if (e instanceof EwsError) return respond(200, envelope(errorResponse(opName, e.code, e.message)));
        if (e instanceof GraphHttpError) {
          if (e.status === 401) return respond(401, "");
          return respond(200, envelope(errorResponse(opName, ewsCodeForGraph(e.status, e.code), `${e.message} (Graph ${e.status} ${e.code})`)));
        }
        throw e;
      }
    } catch (e) {
      if (e instanceof ProtocolError) return respond(500, fault("ErrorInvalidRequest", e.message));
      throw e;
    } finally {
      this.options.onOperation?.(opName, this.graph.stats.requests - before);
    }
  }

  xhrStream(): Promise<XhrResponse> {
    return Promise.reject(new Error("Not supported on Microsoft Graph: streaming notifications. Use Graph change notifications (POST /subscriptions) or delta queries."));
  }

  disconnect(): void {
    /* nothing to close: requests are plain fetch calls */
  }
}

function errorResponse(op: string, code: string, text: string): string {
  return x(`m:${op}Response`, { "xmlns:m": "http://schemas.microsoft.com/exchange/services/2006/messages", "xmlns:t": "http://schemas.microsoft.com/exchange/services/2006/types" },
    x("m:ResponseMessages", null, x(`m:${op}ResponseMessage`, { ResponseClass: "Error" }, xt("m:MessageText", text), xt("m:ResponseCode", code), xt("m:DescriptiveLinkKey", 0))));
}

function respond(status: number, body: string): XhrResponse {
  const headers: Record<string, string> = { "content-type": "text/xml; charset=utf-8" };
  return {
    status,
    statusText: status === 200 ? "OK" : status === 401 ? "Unauthorized" : "Internal Server Error",
    responseText: body,
    response: body,
    readyState: 4,
    headers,
    getAllResponseHeaders: () => Object.entries(headers).map(([k, v]) => `${k}: ${v}`).join("\r\n"),
    getResponseHeader: (name: string) => headers[name.toLowerCase()] ?? null,
  };
}
