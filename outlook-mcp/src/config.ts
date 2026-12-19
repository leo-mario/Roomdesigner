import os from "node:os";
import path from "node:path";

/**
 * How much the server lets Claude do.
 *  - read:  read mail, calendar and contacts only.
 *  - draft: read everything, plus create/edit drafts and organize mail
 *           (move, mark read, flag, delete to Deleted Items). Nothing is
 *           ever sent and the calendar stays read-only.
 *  - full:  everything, including sending mail and creating/updating events
 *           (which sends invitations to attendees).
 */
export type AccessMode = "read" | "draft" | "full";

export interface Config {
  clientId?: string;
  tenantId: string;
  /** True when signing in only with personal Microsoft accounts (Outlook.com, Hotmail, Live). */
  personalAccount: boolean;
  authorityHost: string;
  graphBaseUrl: string;
  access: AccessMode;
  timeZone: string;
  tokenCachePath: string;
  /** Pre-acquired bearer token; bypasses MSAL entirely (handy for quick trials and tests). */
  staticAccessToken?: string;
  maxBodyChars: number;
  maxAttachmentBytes: number;
  /** Where get_attachment saves files when asked to (saveToDisk: true). */
  downloadDir: string;
}

function parseAccess(raw: string | undefined): AccessMode {
  const value = (raw ?? "full").trim().toLowerCase();
  if (value === "read" || value === "read-only" || value === "readonly") return "read";
  if (value === "draft" || value === "drafts") return "draft";
  if (value === "full" || value === "") return "full";
  throw new Error(`OUTLOOK_ACCESS must be one of read | draft | full (got "${raw}")`);
}

function parsePositiveInt(raw: string | undefined, fallback: number, name: string): number {
  if (raw === undefined || raw.trim() === "") return fallback;
  const n = Number(raw);
  if (!Number.isInteger(n) || n <= 0) throw new Error(`${name} must be a positive integer (got "${raw}")`);
  return n;
}

function systemTimeZone(): string {
  try {
    return Intl.DateTimeFormat().resolvedOptions().timeZone || "UTC";
  } catch {
    return "UTC";
  }
}

export function isValidTimeZone(tz: string): boolean {
  try {
    new Intl.DateTimeFormat("en-US", { timeZone: tz });
    return true;
  } catch {
    return false;
  }
}

/** "consumers", or the fixed tenant id Microsoft uses for all personal accounts. */
const PERSONAL_TENANTS = new Set(["consumers", "9188040d-6c67-4c5b-b112-36a304b66dad"]);

export function loadConfig(env: NodeJS.ProcessEnv = process.env): Config {
  const timeZone = env.OUTLOOK_TIMEZONE?.trim() || systemTimeZone();
  if (!isValidTimeZone(timeZone)) {
    throw new Error(`OUTLOOK_TIMEZONE "${timeZone}" is not a valid IANA time zone (e.g. America/Chicago)`);
  }
  const graphBaseUrl = (env.OUTLOOK_GRAPH_BASE_URL?.trim() || "https://graph.microsoft.com/v1.0").replace(/\/+$/, "");
  const authorityHost = (env.OUTLOOK_AUTHORITY_HOST?.trim() || "https://login.microsoftonline.com").replace(/\/+$/, "");
  const tenantId = env.OUTLOOK_TENANT_ID?.trim() || "common";
  return {
    clientId: env.OUTLOOK_CLIENT_ID?.trim() || undefined,
    tenantId,
    personalAccount: PERSONAL_TENANTS.has(tenantId.toLowerCase()),
    authorityHost,
    graphBaseUrl,
    access: parseAccess(env.OUTLOOK_ACCESS),
    timeZone,
    tokenCachePath:
      env.OUTLOOK_TOKEN_CACHE?.trim() || path.join(os.homedir(), ".outlook-mcp", "token-cache.json"),
    staticAccessToken: env.OUTLOOK_ACCESS_TOKEN?.trim() || undefined,
    maxBodyChars: parsePositiveInt(env.OUTLOOK_MAX_BODY_CHARS, 20_000, "OUTLOOK_MAX_BODY_CHARS"),
    maxAttachmentBytes: parsePositiveInt(
      env.OUTLOOK_MAX_ATTACHMENT_BYTES,
      5 * 1024 * 1024,
      "OUTLOOK_MAX_ATTACHMENT_BYTES",
    ),
    downloadDir: env.OUTLOOK_DOWNLOAD_DIR?.trim() || path.join(os.homedir(), "Downloads", "outlook-mcp"),
  };
}

/** Delegated Microsoft Graph scopes needed for each access mode (least privilege). */
export function scopesFor(access: AccessMode): string[] {
  const base = ["User.Read", "Contacts.Read", "People.Read"];
  switch (access) {
    case "read":
      return [...base, "Mail.Read", "Calendars.Read"];
    case "draft":
      return [...base, "Mail.ReadWrite", "Calendars.Read"];
    case "full":
      return [...base, "Mail.ReadWrite", "Mail.Send", "Calendars.ReadWrite"];
  }
}
