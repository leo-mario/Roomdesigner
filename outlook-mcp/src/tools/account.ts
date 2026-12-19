import { MsalTokenProvider, signInInstructions } from "../auth.js";
import type { AccessMode } from "../config.js";
import { compact, isoInZone, json, text } from "../format.js";
import { handler, type ToolContext } from "./common.js";

export const MODE_SUMMARY: Record<AccessMode, string> = {
  read: "read: can read mail, calendar and contacts; cannot change or send anything",
  draft: "draft: can read, create and edit drafts, and organize mail; cannot send mail or change the calendar",
  full: "full: can read, draft, send mail and manage calendar events",
};

interface GraphUser {
  displayName?: string;
  mail?: string;
  userPrincipalName?: string;
  jobTitle?: string;
  officeLocation?: string;
}

export function registerAccountTools(ctx: ToolContext): void {
  const { server, graph, config, tokens } = ctx;

  server.registerTool(
    "get_profile",
    {
      title: "Get the signed-in user",
      description:
        "Who is signed in, their email address, the current date and time in their time zone, and what this connector is allowed to do. " +
        "Call this first when you need today's date or the user's own address.",
      inputSchema: {},
      annotations: { readOnlyHint: true, openWorldHint: true },
    },
    handler(ctx, async () => {
      const me = await graph.get<GraphUser>("/me", {
        query: {
          $select: config.personalAccount
            ? "displayName,mail,userPrincipalName"
            : "displayName,mail,userPrincipalName,jobTitle,officeLocation",
        },
      });
      return json(
        compact({
          name: me.displayName,
          email: me.mail || me.userPrincipalName,
          jobTitle: me.jobTitle,
          office: me.officeLocation,
          now: isoInZone(config.timeZone),
          timeZone: config.timeZone,
          accountType: config.personalAccount ? "personal Microsoft account (Outlook.com)" : undefined,
          accessMode: MODE_SUMMARY[config.access],
        }),
      );
    }),
  );

  server.registerTool(
    "sign_in",
    {
      title: "Sign in to Outlook",
      description:
        "Connect this server to the user's Microsoft account. Returns a link and a one-time code for the user to enter. " +
        "Only needed when another tool says sign-in is required.",
      inputSchema: {},
      annotations: { readOnlyHint: true, openWorldHint: true },
    },
    handler(ctx, async () => {
      if (config.staticAccessToken) {
        return text(
          "This server uses a fixed access token from OUTLOOK_ACCESS_TOKEN, so there is nothing to sign in to. " +
            "If requests fail with 401, the token has expired: replace it, or remove OUTLOOK_ACCESS_TOKEN to use normal sign-in.",
        );
      }
      if (tokens instanceof MsalTokenProvider) {
        if (await tokens.tryGetTokenSilently()) {
          return text(`Already signed in as ${(await tokens.describeAccount()) ?? "the current account"}.`);
        }
        return text(signInInstructions(await tokens.startDeviceCodeSignIn()));
      }
      await tokens.getToken();
      return text("Already signed in.");
    }),
  );
}
