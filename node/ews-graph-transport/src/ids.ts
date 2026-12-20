import { GraphClient } from "./graph";

/**
 * EWS-format <-> REST-format ids through POST /translateExchangeIds (the documented way; Microsoft does not
 * document a local conversion). Calls are batched per SOAP response and cached in both directions, so ids an
 * app stored from EWS keep working and ids handed back to the app stay in EWS format.
 */
export class IdTranslator {
  private readonly toRestCache = new Map<string, string>();
  private readonly toEwsCache = new Map<string, string>();

  constructor(private readonly graph: GraphClient, private readonly userPath: () => string) {}

  async toRest(ewsIds: string[]): Promise<string[]> {
    return this.translate(ewsIds, "ewsId", "restId", this.toRestCache, this.toEwsCache);
  }

  async toEws(restIds: string[]): Promise<string[]> {
    return this.translate(restIds, "restId", "ewsId", this.toEwsCache, this.toRestCache);
  }

  private async translate(ids: string[], src: string, dst: string, fwd: Map<string, string>, back: Map<string, string>): Promise<string[]> {
    const missing = [...new Set(ids.filter((id) => id && !fwd.has(id)))];
    for (let i = 0; i < missing.length; i += 1000) {
      const batch = missing.slice(i, i + 1000);
      this.graph.stats.idTranslations++;
      const r = await this.graph.request("POST", this.userPath() + "/translateExchangeIds", {
        body: { inputIds: batch, sourceIdType: src, targetIdType: dst },
      });
      for (const v of r.json?.value ?? []) {
        if (typeof v?.sourceId === "string" && typeof v?.targetId === "string") {
          fwd.set(v.sourceId, v.targetId);
          back.set(v.targetId, v.sourceId);
        }
      }
    }
    return ids.map((id) => {
      const t = fwd.get(id);
      if (t === undefined) throw new Error(`translateExchangeIds returned no ${dst} for ${src} ${id}`);
      return t;
    });
  }
}

/**
 * Attachment ids handed to the app are opaque and carry the Graph message id + attachment id, because EWS
 * GetAttachment passes only the attachment id while Graph needs both. They are valid for this transport only.
 */
const ATT_PREFIX = "egA1.";
export function encodeAttachmentId(restMessageId: string, restAttachmentId: string): string {
  return ATT_PREFIX + Buffer.from(JSON.stringify([restMessageId, restAttachmentId]), "utf8").toString("base64");
}
export function decodeAttachmentId(id: string): { message: string; attachment: string } | null {
  if (!id.startsWith(ATT_PREFIX)) return null;
  try {
    const [message, attachment] = JSON.parse(Buffer.from(id.slice(ATT_PREFIX.length), "base64").toString("utf8"));
    return typeof message === "string" && typeof attachment === "string" ? { message, attachment } : null;
  } catch {
    return null;
  }
}

/** SyncFolderItems state: the Graph delta/next link plus a created-time watermark (Graph delta has no create/update flag). */
export interface SyncState {
  link: string;
  watermark: number;
  initial: boolean;
}
const SYNC_PREFIX = "egS1.";
export function encodeSyncState(s: SyncState): string {
  return SYNC_PREFIX + Buffer.from(JSON.stringify(s), "utf8").toString("base64");
}
export function decodeSyncState(s: string | undefined): SyncState | null | "foreign" {
  if (!s) return null;
  if (!s.startsWith(SYNC_PREFIX)) return "foreign";
  try {
    const v = JSON.parse(Buffer.from(s.slice(SYNC_PREFIX.length), "base64").toString("utf8"));
    return typeof v?.link === "string" ? v : "foreign";
  } catch {
    return "foreign";
  }
}
