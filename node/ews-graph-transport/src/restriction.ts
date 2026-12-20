import { El } from "./xml";
import { UnsupportedOnGraph } from "./errors";
import { FieldMap, MESSAGE_FIELDS } from "./schema";

/**
 * EWS <m:Restriction> + <m:SortOrder> -> OData $filter / $orderby for Graph messages.
 * 1. Every construct either has an exact Graph equivalent or is refused (UnsupportedOnGraph); nothing is
 *    approximated, so a query can never silently return a different set of items than EWS would.
 * 2. Graph's documented rule for messages (properties in $orderby must also appear first in $filter, in the same
 *    order) is satisfied by prefixing a tautology for date sorts (receivedDateTime ge 1900-01-01T00:00:00Z).
 */
export interface ODataQuery {
  filter?: string;
  orderBy?: string;
}

const REL: Record<string, [string, string]> = {
  IsEqualTo: ["eq", "ne"],
  IsNotEqualTo: ["ne", "eq"],
  IsGreaterThan: ["gt", "le"],
  IsGreaterThanOrEqualTo: ["ge", "lt"],
  IsLessThan: ["lt", "ge"],
  IsLessThanOrEqualTo: ["le", "gt"],
};

export function translateQuery(restriction: El | undefined, sortOrder: El | undefined): ODataQuery {
  let filter = restriction ? expr(single(restriction), false) : undefined;
  const sorts = (sortOrder?.children("FieldOrder") ?? []).map((fo) => {
    const uri = fieldUri(fo, "SortOrder");
    const f = field(uri, "SortOrder");
    return { uri, f, desc: fo.attr("Order") === "Descending" };
  });
  const orderBy = sorts.length ? sorts.map((s) => s.f.path + (s.desc ? " desc" : "")).join(",") : undefined;
  if (filter && sorts.length) {
    const leading = sorts.map((s) => {
      if (s.f.type !== "date")
        throw new UnsupportedOnGraph(`SortOrder+Restriction:${s.uri}`,
          "Graph requires $orderby properties to also lead the $filter; the transport only adds that safely for date properties. Sort by a date, or sort the page locally.",
          "ErrorUnsupportedQueryFilter");
      return `${s.f.path} ge 1900-01-01T00:00:00Z`;
    });
    filter = leading.join(" and ") + " and (" + filter + ")";
  }
  return { filter, orderBy };
}

function single(e: El): El {
  const c = e.children();
  if (c.length !== 1) throw new UnsupportedOnGraph("Restriction", "Expected exactly one root search expression.", "ErrorUnsupportedQueryFilter");
  return c[0];
}

function fieldUri(e: El, where: string): string {
  const f = e.child("FieldURI");
  if (!f) {
    const other = e.children().find((c) => c.name === "ExtendedFieldURI" || c.name === "IndexedFieldURI");
    throw new UnsupportedOnGraph(`${where}:${other?.name ?? "path"}`, "Only FieldURI paths are mapped; extended and indexed properties have no exact $filter form here.", "ErrorUnsupportedQueryFilter");
  }
  return f.attr("FieldURI") ?? "";
}

function field(uri: string, where: string): FieldMap & { path: string } {
  const f = MESSAGE_FIELDS[uri];
  if (!f || f.path === null) throw new UnsupportedOnGraph(`${where}:${uri}`, `Graph v1.0 cannot filter or sort messages on ${uri}.`, "ErrorUnsupportedQueryFilter");
  return f as FieldMap & { path: string };
}

function expr(e: El, negate: boolean): string {
  switch (e.name) {
    case "And":
    case "Or": {
      const parts = e.children().map((c) => expr(c, negate));
      if (parts.length === 0) throw new UnsupportedOnGraph("EmptySearchFilterCollection", "An empty filter collection has no OData form.", "ErrorUnsupportedQueryFilter");
      // De Morgan keeps negation on the leaves, where every operator has an exact negated form
      const and = (e.name === "And") !== negate;
      return parts.length === 1 ? parts[0] : "(" + parts.join(and ? " and " : " or ") + ")";
    }
    case "Not":
      return expr(single(e), !negate);
    case "IsEqualTo":
    case "IsNotEqualTo":
    case "IsGreaterThan":
    case "IsGreaterThanOrEqualTo":
    case "IsLessThan":
    case "IsLessThanOrEqualTo": {
      const uri = fieldUri(e, e.name);
      const f = field(uri, e.name);
      const rhs = e.child("FieldURIOrConstant");
      const constant = rhs?.child("Constant");
      if (!constant) throw new UnsupportedOnGraph(`${e.name}:PropertyToProperty`, "OData on messages cannot compare two properties.", "ErrorUnsupportedQueryFilter");
      const op = REL[e.name][negate ? 1 : 0];
      if (f.type === "bool" && op !== "eq" && op !== "ne")
        throw new UnsupportedOnGraph(`${e.name}:${uri}`, "Ordering comparisons on booleans have no exact OData form.", "ErrorUnsupportedQueryFilter");
      return `${f.path} ${op} ${literal(uri, f, constant.attr("Value") ?? "")}`;
    }
    case "Contains": {
      const uri = fieldUri(e, "Contains");
      const f = field(uri, "Contains");
      if (f.type !== "string" && f.type !== "address")
        throw new UnsupportedOnGraph(`ContainsSubstring:${uri}`, "Substring match is only mapped for text properties.", "ErrorUnsupportedQueryFilter");
      const cmp = e.attr("ContainmentComparison") ?? "Exact";
      if (cmp !== "IgnoreCase")
        throw new UnsupportedOnGraph(`ContainsSubstring:ComparisonMode.${cmp}`,
          "Graph string matching is case-insensitive and does not fold diacritics, so only ComparisonMode.IgnoreCase is exact. Use IgnoreCase and post-filter if you need case-sensitive matches.",
          "ErrorUnsupportedQueryFilter");
      const value = quote(e.child("Constant")?.attr("Value") ?? "");
      const mode = e.attr("ContainmentMode") ?? "Substring";
      let s: string;
      switch (mode) {
        case "Substring": s = `contains(${f.path},${value})`; break;
        case "Prefixed": s = `startswith(${f.path},${value})`; break;
        case "FullString": return `${f.path} ${negate ? "ne" : "eq"} ${value}`;
        default:
          throw new UnsupportedOnGraph(`ContainsSubstring:ContainmentMode.${mode}`,
            "Graph has no word-prefix or exact-phrase matching in $filter ($search is a different, ranked engine).", "ErrorUnsupportedQueryFilter");
      }
      return negate ? `not ${s}` : s;
    }
    case "Exists":
      throw new UnsupportedOnGraph(`Exists:${e.child("FieldURI")?.attr("FieldURI") ?? "?"}`, "Graph $filter has no property-existence test for message properties.", "ErrorUnsupportedQueryFilter");
    case "Excludes":
      throw new UnsupportedOnGraph("ExcludesBitmask", "Bitmask filters apply to MAPI properties that Graph does not expose in $filter.", "ErrorUnsupportedQueryFilter");
    default:
      throw new UnsupportedOnGraph(`Restriction:${e.name}`, "Unknown search expression.", "ErrorUnsupportedQueryFilter");
  }
}

export function quote(s: string): string {
  return "'" + s.replace(/'/g, "''") + "'";
}

function literal(uri: string, f: FieldMap, raw: string): string {
  switch (f.type) {
    case "date": {
      const t = Date.parse(/[zZ]|[+-]\d\d:?\d\d$/.test(raw) ? raw : raw + "Z"); // EWS reads unzoned times as UTC
      if (Number.isNaN(t)) throw new UnsupportedOnGraph(`Restriction:${uri}`, `'${raw}' is not a date.`, "ErrorUnsupportedQueryFilter");
      return new Date(t).toISOString().replace(/\.\d{3}Z$/, "Z");
    }
    case "bool":
      if (!/^(true|false)$/i.test(raw)) throw new UnsupportedOnGraph(`Restriction:${uri}`, `'${raw}' is not a boolean.`, "ErrorUnsupportedQueryFilter");
      return raw.toLowerCase();
    case "importance":
      return quote(raw.toLowerCase());
    case "int":
      return String(parseInt(raw, 10));
    default:
      return quote(raw);
  }
}
