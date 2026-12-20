import { DOMParser } from "@xmldom/xmldom";

export const NS = {
  soap: "http://schemas.xmlsoap.org/soap/envelope/",
  m: "http://schemas.microsoft.com/exchange/services/2006/messages",
  t: "http://schemas.microsoft.com/exchange/services/2006/types",
} as const;

/** Minimal read-only view over an xmldom element: children by local name + namespace, attributes, text. */
export class El {
  constructor(readonly node: Element) {}

  get name(): string {
    return this.node.localName ?? this.node.nodeName;
  }

  get ns(): string | null {
    return this.node.namespaceURI;
  }

  attr(name: string): string | undefined {
    return this.node.hasAttribute(name) ? this.node.getAttribute(name) ?? undefined : undefined;
  }

  get text(): string {
    return this.node.textContent ?? "";
  }

  /** Element children, optionally filtered by local name. */
  children(name?: string): El[] {
    const out: El[] = [];
    for (let c = this.node.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      const e = new El(c as Element);
      if (name === undefined || e.name === name) out.push(e);
    }
    return out;
  }

  child(name: string): El | undefined {
    return this.children(name)[0];
  }

  /** Text of a child element, or undefined when absent. */
  childText(name: string): string | undefined {
    const c = this.child(name);
    return c === undefined ? undefined : c.text;
  }

  require(name: string): El {
    const c = this.child(name);
    if (!c) throw new ProtocolError(`<${this.name}> has no <${name}> element.`);
    return c;
  }
}

/** The request could not be understood (malformed SOAP or an element we never expect from the client library). */
export class ProtocolError extends Error {}

export interface SoapRequest {
  op: El;
  /** SMTP address from ExchangeImpersonation, if any. */
  impersonate?: string;
  version?: string;
}

export function parseSoap(xml: string): SoapRequest {
  const errors: string[] = [];
  const doc = new DOMParser({ errorHandler: { error: (m: string) => errors.push(m), fatalError: (m: string) => errors.push(m) } })
    .parseFromString(xml, "text/xml");
  if (errors.length > 0 || !doc.documentElement) throw new ProtocolError("Request is not well-formed XML: " + (errors[0] ?? "empty"));
  const env = new El(doc.documentElement);
  if (env.name !== "Envelope") throw new ProtocolError("Request is not a SOAP envelope.");
  const body = env.require("Body");
  const op = body.children()[0];
  if (!op) throw new ProtocolError("SOAP body is empty.");
  const header = env.child("Header");
  const smtp = header?.child("ExchangeImpersonation")?.child("ConnectingSID")?.childText("SmtpAddress");
  const version = header?.child("RequestServerVersion")?.attr("Version");
  return { op, impersonate: smtp, version };
}

// ---------- writing ----------

const ESC: Record<string, string> = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" };
export function esc(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ESC[c]);
}

export type Child = string | null | undefined | false | Child[];

/** Builds `<prefix:name attr="...">children</prefix:name>`; null/undefined/false children and attributes are skipped. */
export function x(name: string, attrs: Record<string, string | number | boolean | null | undefined> | null, ...children: Child[]): string {
  let s = "<" + name;
  if (attrs) for (const [k, v] of Object.entries(attrs)) if (v !== null && v !== undefined) s += ` ${k}="${esc(String(v))}"`;
  const inner = flatten(children);
  return inner.length === 0 ? s + "/>" : s + ">" + inner + "</" + name + ">";
}

/** Element with escaped text content. */
export function xt(name: string, text: string | number | boolean | null | undefined, attrs?: Record<string, string | number | null | undefined>): string {
  if (text === null || text === undefined) return "";
  return x(name, attrs ?? null, esc(String(text)));
}

function flatten(children: Child[]): string {
  let s = "";
  for (const c of children) {
    if (c === null || c === undefined || c === false) continue;
    s += Array.isArray(c) ? flatten(c) : c;
  }
  return s;
}

export function envelope(body: string): string {
  return (
    '<?xml version="1.0" encoding="utf-8"?>' +
    `<s:Envelope xmlns:s="${NS.soap}">` +
    `<s:Header><h:ServerVersionInfo xmlns:h="${NS.t}" MajorVersion="15" MinorVersion="20" MajorBuildNumber="8000" MinorBuildNumber="0" Version="V2018_01_08"/></s:Header>` +
    `<s:Body>${body}</s:Body></s:Envelope>`
  );
}

export function fault(code: string, message: string): string {
  return (
    '<?xml version="1.0" encoding="utf-8"?>' +
    `<s:Envelope xmlns:s="${NS.soap}"><s:Body><s:Fault>` +
    `<faultcode xmlns:a="${NS.t}">a:${esc(code)}</faultcode><faultstring xml:lang="en-US">${esc(message)}</faultstring>` +
    `<detail><e:ResponseCode xmlns:e="${NS.t}">${esc(code)}</e:ResponseCode><e:Message xmlns:e="${NS.t}">${esc(message)}</e:Message></detail>` +
    `</s:Fault></s:Body></s:Envelope>`
  );
}
