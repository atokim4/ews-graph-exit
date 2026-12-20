/** Thin Microsoft Graph v1.0 REST client: bearer token, JSON, Retry-After aware retries, request counters. */

export type TokenProvider = () => string | Promise<string>;

export interface GraphClientOptions {
  /** Default https://graph.microsoft.com/v1.0 */
  baseUrl?: string;
  getToken: TokenProvider;
  /** Retries after 429/503/504 (each waits Retry-After, or exponential backoff when absent). Default 3. */
  maxRetries?: number;
  /** Upper bound for a single Retry-After wait, in seconds. Default 120. */
  maxRetryAfterSeconds?: number;
  fetch?: typeof fetch;
  /** Injected for tests. */
  sleep?: (ms: number) => Promise<void>;
}

export interface GraphResponse {
  status: number;
  json: any;
  headers: Headers;
}

export class GraphHttpError extends Error {
  constructor(readonly status: number, readonly code: string, message: string, readonly retryAfter?: number) {
    super(message);
  }
}

export interface GraphStats {
  requests: number;
  throttled: number;
  idTranslations: number;
}

export class GraphClient {
  readonly baseUrl: string;
  readonly stats: GraphStats = { requests: 0, throttled: 0, idTranslations: 0 };
  private readonly fetchImpl: typeof fetch;
  private readonly sleep: (ms: number) => Promise<void>;

  constructor(private readonly opts: GraphClientOptions) {
    this.baseUrl = (opts.baseUrl ?? "https://graph.microsoft.com/v1.0").replace(/\/+$/, "");
    this.fetchImpl = opts.fetch ?? globalThis.fetch;
    if (!this.fetchImpl) throw new Error("No fetch implementation: use Node 18+ or pass options.fetch.");
    this.sleep = opts.sleep ?? ((ms) => new Promise((r) => setTimeout(r, ms)));
  }

  /** `path` is relative to the base URL (e.g. "/me/messages") or an absolute nextLink/deltaLink. */
  async request(method: string, path: string, init: { query?: Record<string, string | number | boolean | undefined>; body?: unknown; prefer?: string[] } = {}): Promise<GraphResponse> {
    let url = /^https?:\/\//i.test(path) ? path : this.baseUrl + path;
    if (init.query) {
      const q = Object.entries(init.query)
        .filter(([, v]) => v !== undefined)
        .map(([k, v]) => `${k}=${encodeURIComponent(String(v))}`)
        .join("&");
      if (q) url += (url.includes("?") ? "&" : "?") + q;
    }
    const maxRetries = this.opts.maxRetries ?? 3;
    for (let attempt = 0; ; attempt++) {
      const headers: Record<string, string> = { Authorization: "Bearer " + (await this.opts.getToken()), Accept: "application/json" };
      if (init.body !== undefined) headers["Content-Type"] = "application/json";
      if (init.prefer?.length) headers["Prefer"] = init.prefer.join(", ");
      this.stats.requests++;
      const res = await this.fetchImpl(url, { method, headers, body: init.body === undefined ? undefined : JSON.stringify(init.body) });
      const text = await res.text();
      let json: any = null;
      if (text) {
        try { json = JSON.parse(text); } catch { json = null; }
      }
      if (res.ok) return { status: res.status, json, headers: res.headers };

      const retryAfter = parseRetryAfter(res.headers.get("retry-after"));
      if ((res.status === 429 || res.status === 503 || res.status === 504) && attempt < maxRetries) {
        if (res.status === 429) this.stats.throttled++;
        const waitS = Math.min(retryAfter ?? 2 ** attempt, this.opts.maxRetryAfterSeconds ?? 120);
        await this.sleep(waitS * 1000);
        continue;
      }
      if (res.status === 429) this.stats.throttled++;
      const code = json?.error?.code ?? `Http${res.status}`;
      const message = json?.error?.message ?? (text.slice(0, 300) || res.statusText);
      throw new GraphHttpError(res.status, code, message, retryAfter);
    }
  }

  /** GET that follows @odata.nextLink until `limit` values are collected (or the collection ends). */
  async getAll(path: string, query: Record<string, string | number | boolean | undefined>, prefer?: string[], limit = Infinity): Promise<any[]> {
    const out: any[] = [];
    let r = await this.request("GET", path, { query, prefer });
    for (;;) {
      out.push(...(r.json?.value ?? []));
      const next = r.json?.["@odata.nextLink"];
      if (!next || out.length >= limit) return out;
      r = await this.request("GET", next, { prefer });
    }
  }
}

/** Retry-After is either delta-seconds or an HTTP date. "0" is a valid value (retry now) and must not read as absent. */
export function parseRetryAfter(v: string | null): number | undefined {
  if (v === null || v.trim() === "") return undefined;
  if (/^\d+$/.test(v.trim())) return parseInt(v.trim(), 10);
  const t = Date.parse(v);
  return Number.isNaN(t) ? undefined : Math.max(0, Math.ceil((t - Date.now()) / 1000));
}
