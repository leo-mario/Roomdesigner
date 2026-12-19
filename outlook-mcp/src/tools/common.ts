import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import { AuthRequiredError, type TokenProvider } from "../auth.js";
import { scopesFor, type AccessMode, type Config } from "../config.js";
import { GraphError, odataString, seg, type GraphClient, type GraphPage } from "../graph.js";

export interface ToolContext {
  server: McpServer;
  graph: GraphClient;
  config: Config;
  tokens: TokenProvider;
}

const RANK: Record<AccessMode, number> = { read: 0, draft: 1, full: 2 };

/** Whether tools that need `required` are enabled under the configured access mode. */
export function allows(config: Config, required: AccessMode): boolean {
  return RANK[config.access] >= RANK[required];
}

/** Wraps a tool implementation so failures come back as readable tool errors instead of protocol errors. */
export function handler<A>(ctx: ToolContext, fn: (args: A) => Promise<CallToolResult>) {
  return async (args: A): Promise<CallToolResult> => {
    try {
      return await fn(args);
    } catch (err) {
      return { isError: true, content: [{ type: "text", text: describeError(err, ctx.config) }] };
    }
  };
}

export function describeError(err: unknown, config: Config): string {
  if (err instanceof AuthRequiredError) return err.message;
  if (err instanceof GraphError) {
    const lines = [`Microsoft Graph returned ${err.status} ${err.code}: ${err.message}`];
    if (err.status === 401) {
      lines.push(
        config.staticAccessToken
          ? "The OUTLOOK_ACCESS_TOKEN is expired or invalid. Get a new token, or unset it and sign in with outlook-mcp login."
          : "The sign-in is no longer valid. Run outlook-mcp login, or call sign_in.",
      );
    } else if (err.status === 403 || err.code === "ErrorAccessDenied") {
      lines.push(
        `The signed-in account or app registration is missing a permission for this operation. ` +
          `Access mode "${config.access}" needs these delegated permissions: ${scopesFor(config.access).join(", ")}. ` +
          `If you changed OUTLOOK_ACCESS or the app's API permissions, sign in again (outlook-mcp login).`,
      );
    } else if (err.status === 404 || err.code === "ErrorItemNotFound") {
      lines.push("The item was not found. It may have been deleted, or the id is incorrect.");
    } else if (err.code === "MailboxNotEnabledForRESTAPI" || err.code === "MailboxNotHostedInExchangeOnline") {
      lines.push("This account has no Exchange Online mailbox that Microsoft Graph can reach.");
    } else if (err.status === 429) {
      lines.push("Outlook is throttling requests. Wait a minute and try again.");
    }
    return lines.join("\n");
  }
  if (err instanceof Error) return err.message;
  return String(err);
}

// ---------------------------------------------------------------------------
// Mail folders
// ---------------------------------------------------------------------------

const WELL_KNOWN: Record<string, string> = {
  inbox: "inbox",
  drafts: "drafts",
  draft: "drafts",
  sent: "sentitems",
  sentitems: "sentitems",
  "sent items": "sentitems",
  deleted: "deleteditems",
  deleteditems: "deleteditems",
  "deleted items": "deleteditems",
  trash: "deleteditems",
  archive: "archive",
  junk: "junkemail",
  junkemail: "junkemail",
  "junk email": "junkemail",
  spam: "junkemail",
  outbox: "outbox",
  root: "msgfolderroot",
  msgfolderroot: "msgfolderroot",
  scheduled: "scheduled",
  conversationhistory: "conversationhistory",
};

interface FolderRef {
  id: string;
  displayName?: string;
}

/**
 * Turns a user-friendly folder reference into something Graph accepts: a well-known folder name
 * ("inbox", "sent", "archive"…), a folder id, or a folder display name (top level or under Inbox).
 */
export async function resolveFolder(graph: GraphClient, ref: string | undefined): Promise<string> {
  const value = (ref ?? "inbox").trim();
  const known = WELL_KNOWN[value.toLowerCase()];
  if (known) return known;
  // Graph folder ids are long base64-like tokens without spaces.
  if (value.length >= 40 && !/\s/.test(value)) return value;

  const filter = `displayName eq ${odataString(value)}`;
  for (const parent of ["/me/mailFolders", "/me/mailFolders/inbox/childFolders"]) {
    const page = await graph.get<GraphPage<FolderRef>>(parent, {
      query: { $filter: filter, $select: "id,displayName", $top: 2 },
    });
    if (page.value[0]) return page.value[0].id;
  }
  throw new Error(`No mail folder named "${value}" was found. Use list_mail_folders to see folder names and ids.`);
}

export function messagesPath(folder: string | undefined): string {
  return folder ? `/me/mailFolders/${seg(folder)}/messages` : "/me/messages";
}

// ---------------------------------------------------------------------------
// Shared schema descriptions
// ---------------------------------------------------------------------------

export const PAGE_TOKEN_DESC =
  "Opaque token from a previous call's nextPageToken to fetch the next page. When given, other filters are ignored.";
