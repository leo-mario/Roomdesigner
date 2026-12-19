#!/usr/bin/env node
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { MisconfiguredTokenProvider, MsalTokenProvider, StaticTokenProvider, type TokenProvider } from "./auth.js";
import { loadConfig, scopesFor, type Config } from "./config.js";
import { createServer, SERVER_VERSION } from "./server.js";

const HELP = `outlook-mcp ${SERVER_VERSION}: MCP server that connects Claude to Outlook through Microsoft Graph

Usage:
  outlook-mcp [serve]          Run the MCP server on stdio (what Claude starts)
  outlook-mcp login            Sign in with a device code (open a link, enter a code)
  outlook-mcp login --browser  Sign in through the browser instead
  outlook-mcp logout           Forget the saved sign-in
  outlook-mcp status           Show configuration and who is signed in

Environment:
  OUTLOOK_CLIENT_ID     Application (client) ID of your Entra app registration (required)
  OUTLOOK_TENANT_ID     "consumers" for personal Outlook.com accounts; "common" (default), "organizations", or a tenant ID
  OUTLOOK_ACCESS        read | draft | full (default full)
  OUTLOOK_TIMEZONE      IANA time zone, e.g. America/Chicago (default: system zone)
  OUTLOOK_TOKEN_CACHE   Token cache file (default ~/.outlook-mcp/token-cache.json)
  OUTLOOK_DOWNLOAD_DIR  Where get_attachment saves files (default ~/Downloads/outlook-mcp)
  OUTLOOK_ACCESS_TOKEN  Use this bearer token instead of signing in (testing)

See README.md for setup.`;

function makeTokens(config: Config): TokenProvider {
  if (config.staticAccessToken) return new StaticTokenProvider(config.staticAccessToken);
  if (!config.clientId) {
    return new MisconfiguredTokenProvider(
      "OUTLOOK_CLIENT_ID is not set. Register an app in Microsoft Entra ID, then add its Application (client) ID to this " +
        "server's env settings in the Claude config and restart (see outlook-mcp/README.md, Setup).",
    );
  }
  return new MsalTokenProvider(config);
}

function msal(config: Config): MsalTokenProvider {
  if (!config.clientId) {
    throw new Error("OUTLOOK_CLIENT_ID is not set. Register an app in Microsoft Entra ID and set its Application (client) ID (see README.md).");
  }
  return new MsalTokenProvider(config);
}

async function serve(config: Config): Promise<void> {
  const server = createServer({ config, tokens: makeTokens(config) });
  await server.connect(new StdioServerTransport());
  console.error(`[outlook-mcp] ${SERVER_VERSION} running on stdio (access: ${config.access}, time zone: ${config.timeZone})`);
}

async function login(config: Config, browser: boolean): Promise<void> {
  const provider = msal(config);
  const print = (msg: string) => console.log(msg);
  console.log(`Requesting access to: ${scopesFor(config.access).join(", ")}`);
  const result = browser ? await provider.loginWithBrowser(print) : await provider.loginWithDeviceCode(print);
  console.log(`\nSigned in as ${result.account?.username ?? "unknown account"}. Token cache: ${config.tokenCachePath}`);
}

async function logout(config: Config): Promise<void> {
  await msal(config).logout();
  console.log("Signed out; the saved sign-in was removed.");
}

async function status(config: Config): Promise<void> {
  const tenant = config.personalAccount ? `${config.tenantId} (personal Microsoft accounts)` : config.tenantId;
  console.log(`Client ID:   ${config.clientId ?? "(not set)"}`);
  console.log(`Tenant:      ${tenant}`);
  console.log(`Access mode: ${config.access} (${scopesFor(config.access).join(", ")})`);
  console.log(`Time zone:   ${config.timeZone}`);
  console.log(`Token cache: ${config.tokenCachePath}`);
  if (config.staticAccessToken) {
    console.log("Signed in:   using OUTLOOK_ACCESS_TOKEN");
    return;
  }
  if (!config.clientId) {
    console.log("Signed in:   no (set OUTLOOK_CLIENT_ID first)");
    return;
  }
  const account = await new MsalTokenProvider(config).describeAccount();
  console.log(`Signed in:   ${account ?? "no (run outlook-mcp login)"}`);
}

async function main(argv: string[]): Promise<void> {
  const [command = "serve", ...rest] = argv;
  if (command === "--help" || command === "-h" || command === "help") {
    console.log(HELP);
    return;
  }
  if (command === "--version" || command === "-v") {
    console.log(SERVER_VERSION);
    return;
  }
  const config = loadConfig();
  switch (command) {
    case "serve":
      return serve(config);
    case "login":
      return login(config, rest.includes("--browser"));
    case "logout":
      return logout(config);
    case "status":
      return status(config);
    default:
      throw new Error(`Unknown command "${command}". Run outlook-mcp --help.`);
  }
}

main(process.argv.slice(2)).catch((err: unknown) => {
  console.error(`outlook-mcp: ${err instanceof Error ? err.message : String(err)}`);
  process.exit(1);
});
