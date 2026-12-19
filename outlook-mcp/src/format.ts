import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";

// ---------------------------------------------------------------------------
// Tool results
// ---------------------------------------------------------------------------

export function json(data: unknown): CallToolResult {
  return { content: [{ type: "text", text: JSON.stringify(data, null, 2) }] };
}

export function text(message: string): CallToolResult {
  return { content: [{ type: "text", text: message }] };
}

export function truncate(value: string | undefined | null, max: number): { text: string; truncated: boolean } {
  const s = (value ?? "").replace(/\r\n/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
  if (s.length <= max) return { text: s, truncated: false };
  return { text: `${s.slice(0, max)}\n…[truncated ${s.length - max} more characters]`, truncated: true };
}

/** Removes undefined, null, empty-string and empty-array values so results stay compact. */
export function compact<T extends Record<string, unknown>>(obj: T): Partial<T> {
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(obj)) {
    if (v === undefined || v === null || v === "") continue;
    if (Array.isArray(v) && v.length === 0) continue;
    out[k] = v;
  }
  return out as Partial<T>;
}

// ---------------------------------------------------------------------------
// Recipients
// ---------------------------------------------------------------------------

export interface GraphEmailAddress {
  name?: string;
  address?: string;
}
export interface GraphRecipient {
  emailAddress?: GraphEmailAddress;
}

const EMAIL_RE = /^[^\s@<>()",;]+@[^\s@<>()",;]+\.[^\s@<>()",;]+$/;

/** Accepts "alice@contoso.com" or "Alice Smith <alice@contoso.com>". */
export function parseRecipient(input: string): GraphRecipient {
  const trimmed = input.trim();
  const angle = /^(.*?)\s*<([^<>]+)>$/.exec(trimmed);
  const name = angle ? angle[1].trim().replace(/^"(.*)"$/, "$1") : undefined;
  const address = (angle ? angle[2] : trimmed).trim();
  if (!EMAIL_RE.test(address)) {
    throw new Error(`"${input}" is not a valid email address. Use find_people to look up someone's address.`);
  }
  return { emailAddress: name ? { name, address } : { address } };
}

export function parseRecipients(list: string[] | undefined): GraphRecipient[] | undefined {
  return list?.map(parseRecipient);
}

export function fmtAddress(r: GraphRecipient | undefined | null): string | undefined {
  const e = r?.emailAddress;
  if (!e) return undefined;
  if (e.name && e.address && e.name !== e.address) return `${e.name} <${e.address}>`;
  return e.address ?? e.name;
}

export function fmtAddresses(list: GraphRecipient[] | undefined | null): string[] {
  return (list ?? []).map(fmtAddress).filter((x): x is string => Boolean(x));
}

// ---------------------------------------------------------------------------
// Dates and time zones
// ---------------------------------------------------------------------------

const OFFSET_RE = /(Z|[+-]\d{2}:?\d{2})$/i;
const LOCAL_RE = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?)?$/;

/** Offset of `tz` from UTC at the given instant, in ms (local = utc + offset). */
export function tzOffsetMs(utcMs: number, tz: string): number {
  const dtf = new Intl.DateTimeFormat("en-US", {
    timeZone: tz,
    hourCycle: "h23",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
  });
  const p: Record<string, number> = {};
  for (const part of dtf.formatToParts(new Date(utcMs))) {
    if (part.type !== "literal") p[part.type] = Number(part.value);
  }
  const asUtc = Date.UTC(p.year, p.month - 1, p.day, p.hour % 24, p.minute, p.second);
  return asUtc - (utcMs - (((utcMs % 1000) + 1000) % 1000));
}

function parseLocal(input: string): number[] | undefined {
  const m = LOCAL_RE.exec(input.trim());
  if (!m) return undefined;
  const [y, mo, d, h = "0", mi = "0", s = "0"] = m.slice(1);
  const parts = [y, mo, d, h, mi, s].map(Number);
  if (parts[1] < 1 || parts[1] > 12 || parts[2] < 1 || parts[2] > 31 || parts[3] > 23 || parts[4] > 59 || parts[5] > 59) {
    return undefined;
  }
  return parts;
}

/** Converts a wall-clock time in `tz` to a UTC epoch (ms). */
export function zonedTimeToUtcMs(parts: number[], tz: string): number {
  const [y, mo, d, h, mi, s] = parts;
  const guess = Date.UTC(y, mo - 1, d, h, mi, s);
  const first = tzOffsetMs(guess, tz);
  let result = guess - first;
  const second = tzOffsetMs(result, tz);
  if (second !== first) result = guess - second;
  return result;
}

/**
 * Parses an ISO date/time. Values with "Z" or an offset are absolute; values without are taken
 * as wall-clock time in `tz`. Returns an ISO UTC string ("2026-11-05T17:00:00Z").
 */
export function toUtcIso(input: string, tz: string): string {
  const trimmed = input.trim();
  if (OFFSET_RE.test(trimmed)) {
    const ms = Date.parse(trimmed);
    if (Number.isNaN(ms)) throw new Error(`Invalid date/time "${input}". Use ISO 8601, e.g. 2026-11-05T14:30:00.`);
    return new Date(ms).toISOString().replace(/\.\d{3}Z$/, "Z");
  }
  const parts = parseLocal(trimmed);
  if (!parts) throw new Error(`Invalid date/time "${input}". Use ISO 8601, e.g. 2026-11-05T14:30:00.`);
  return new Date(zonedTimeToUtcMs(parts, tz)).toISOString().replace(/\.\d{3}Z$/, "Z");
}

/** Builds a Graph dateTimeTimeZone value for event start/end. */
export function toGraphDateTime(input: string, tz: string, allDay = false): { dateTime: string; timeZone: string } {
  const trimmed = input.trim();
  if (allDay) {
    const parts = parseLocal(trimmed.replace(OFFSET_RE, ""));
    if (!parts) throw new Error(`Invalid date "${input}" for an all-day event. Use YYYY-MM-DD.`);
    return { dateTime: `${pad(parts[0], 4)}-${pad(parts[1])}-${pad(parts[2])}T00:00:00`, timeZone: tz };
  }
  if (OFFSET_RE.test(trimmed)) {
    return { dateTime: toUtcIso(trimmed, tz).replace(/Z$/, ""), timeZone: "UTC" };
  }
  const parts = parseLocal(trimmed);
  if (!parts) throw new Error(`Invalid date/time "${input}". Use ISO 8601, e.g. 2026-11-05T14:30:00.`);
  const [y, mo, d, h, mi, s] = parts;
  return { dateTime: `${pad(y, 4)}-${pad(mo)}-${pad(d)}T${pad(h)}:${pad(mi)}:${pad(s)}`, timeZone: tz };
}

export function addDays(dateOnly: string, days: number): string {
  const parts = parseLocal(dateOnly);
  if (!parts) throw new Error(`Invalid date "${dateOnly}"`);
  const d = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2] + days));
  return d.toISOString().slice(0, 10);
}

/** An instant rendered as wall-clock time in `tz` with its offset, e.g. 2026-11-05T09:12:00-06:00. */
export function isoInZone(tz: string, instant: number | string = Date.now()): string {
  const epoch = typeof instant === "string" ? Date.parse(instant) : instant;
  if (Number.isNaN(epoch)) return String(instant);
  const ms = epoch - (((epoch % 1000) + 1000) % 1000);
  const offset = tzOffsetMs(ms, tz);
  const local = new Date(ms + offset).toISOString().replace(/\.\d{3}Z$/, "");
  const sign = offset >= 0 ? "+" : "-";
  const abs = Math.abs(offset) / 60000;
  return `${local}${sign}${pad(Math.floor(abs / 60))}:${pad(abs % 60)}`;
}

/** Graph returns "2026-11-05T09:00:00.0000000"; trim the fractional seconds. */
export function fmtGraphDateTime(dt: { dateTime?: string; timeZone?: string } | undefined): string | undefined {
  if (!dt?.dateTime) return undefined;
  return dt.dateTime.replace(/\.0+$/, "").replace(/(\.\d{3})\d+$/, "$1");
}

function pad(n: number, width = 2): string {
  return String(n).padStart(width, "0");
}
