import { spawn } from "node:child_process";
import { promises as fs } from "node:fs";
import path from "node:path";
import {
  InteractionRequiredAuthError,
  LogLevel,
  PublicClientApplication,
  type AccountInfo,
  type AuthenticationResult,
  type ICachePlugin,
  type TokenCacheContext,
} from "@azure/msal-node";
import { scopesFor, type Config } from "./config.js";

/** Thrown when the user has to finish signing in before the request can proceed. */
export class AuthRequiredError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "AuthRequiredError";
  }
}

export interface DeviceCodeInfo {
  userCode: string;
  verificationUri: string;
  expiresIn: number;
  message: string;
}

export interface TokenProvider {
  getToken(options?: { forceRefresh?: boolean }): Promise<string>;
  /** Username of the signed-in account, if known. */
  describeAccount(): Promise<string | undefined>;
}

/** Uses a pre-acquired access token (e.g. copied from Graph Explorer). Tokens expire after ~1 hour. */
export class StaticTokenProvider implements TokenProvider {
  constructor(private readonly token: string) {}
  async getToken(): Promise<string> {
    return this.token;
  }
  async describeAccount(): Promise<string | undefined> {
    return undefined;
  }
}

/** Stands in when the server is misconfigured, so the problem is explained in the chat instead of a crash. */
export class MisconfiguredTokenProvider implements TokenProvider {
  constructor(private readonly problem: string) {}
  async getToken(): Promise<string> {
    throw new Error(`The Outlook connector isn't set up yet: ${this.problem}`);
  }
  async describeAccount(): Promise<string | undefined> {
    return undefined;
  }
}

/** Persists the MSAL token cache to a file readable only by the current user. */
export function fileCachePlugin(file: string): ICachePlugin {
  return {
    async beforeCacheAccess(ctx: TokenCacheContext) {
      try {
        ctx.tokenCache.deserialize(await fs.readFile(file, "utf8"));
      } catch (err) {
        if ((err as NodeJS.ErrnoException).code !== "ENOENT") throw err;
      }
    },
    async afterCacheAccess(ctx: TokenCacheContext) {
      if (!ctx.cacheHasChanged) return;
      await fs.mkdir(path.dirname(file), { recursive: true, mode: 0o700 });
      const tmp = `${file}.${process.pid}.tmp`;
      await fs.writeFile(tmp, ctx.tokenCache.serialize(), { mode: 0o600 });
      await fs.rename(tmp, file);
    },
  };
}

interface PendingDeviceFlow {
  info: Promise<DeviceCodeInfo>;
  done: Promise<void>;
}

export class MsalTokenProvider implements TokenProvider {
  private readonly pca: PublicClientApplication;
  private readonly scopes: string[];
  private pending?: PendingDeviceFlow;
  private lastSignInError?: string;

  constructor(private readonly config: Config) {
    if (!config.clientId) {
      throw new Error(
        "OUTLOOK_CLIENT_ID is not set. Register an app in Microsoft Entra ID and set its Application (client) ID — see README.md.",
      );
    }
    this.scopes = scopesFor(config.access);
    this.pca = new PublicClientApplication({
      auth: {
        clientId: config.clientId,
        authority: `${config.authorityHost}/${config.tenantId}`,
      },
      cache: { cachePlugin: fileCachePlugin(config.tokenCachePath) },
      system: {
        loggerOptions: {
          logLevel: LogLevel.Error,
          piiLoggingEnabled: false,
          // stdout carries the MCP protocol, so diagnostics must go to stderr.
          loggerCallback: (_level, message) => console.error(`[msal] ${message}`),
        },
      },
    });
  }

  get requestedScopes(): string[] {
    return [...this.scopes];
  }

  async getAccount(): Promise<AccountInfo | undefined> {
    const accounts = await this.pca.getAllAccounts();
    return accounts[0];
  }

  async describeAccount(): Promise<string | undefined> {
    return (await this.getAccount())?.username;
  }

  /** Returns a token if one can be obtained without user interaction, otherwise undefined. */
  async tryGetTokenSilently(forceRefresh = false): Promise<string | undefined> {
    const account = await this.getAccount();
    if (!account) return undefined;
    try {
      const result = await this.pca.acquireTokenSilent({ account, scopes: this.scopes, forceRefresh });
      return result.accessToken;
    } catch (err) {
      if (err instanceof InteractionRequiredAuthError) return undefined;
      throw err;
    }
  }

  async getToken(options: { forceRefresh?: boolean } = {}): Promise<string> {
    const token = await this.tryGetTokenSilently(options.forceRefresh ?? false);
    if (token) return token;
    const info = await this.startDeviceCodeSignIn();
    throw new AuthRequiredError(signInInstructions(info, this.lastSignInError));
  }

  /**
   * Starts (or re-uses) a device-code sign-in that completes in the background once the user
   * enters the code in their browser. Resolves as soon as the code is available.
   */
  startDeviceCodeSignIn(): Promise<DeviceCodeInfo> {
    if (this.pending) return this.pending.info;

    let resolveInfo!: (info: DeviceCodeInfo) => void;
    let rejectInfo!: (err: unknown) => void;
    const info = new Promise<DeviceCodeInfo>((resolve, reject) => {
      resolveInfo = resolve;
      rejectInfo = reject;
    });

    let delivered = false;
    const done = this.pca
      .acquireTokenByDeviceCode({
        scopes: this.scopes,
        deviceCodeCallback: (response) => {
          // On a configuration error MSAL still calls back, with an empty object.
          if (!response?.userCode || !response?.verificationUri) return;
          delivered = true;
          resolveInfo({
            userCode: response.userCode,
            verificationUri: response.verificationUri,
            expiresIn: response.expiresIn,
            message: response.message,
          });
        },
      })
      .then(async (result) => {
        this.lastSignInError = undefined;
        if (result?.account) await this.keepOnlyAccount(result.account);
        console.error(`[outlook-mcp] Signed in as ${result?.account?.username ?? "unknown account"}`);
      })
      .catch(async (err: unknown) => {
        const message = delivered ? errorText(err) : await this.explainSetupFailure(err);
        this.lastSignInError = message;
        console.error(`[outlook-mcp] Device-code sign-in did not complete: ${message}`);
        rejectInfo(new Error(message)); // no-op if the code was already delivered
      })
      .finally(() => {
        this.pending = undefined;
      });

    this.pending = { info, done };
    return info;
  }

  /** Interactive sign-in for the CLI: prints a device code and waits for completion. */
  async loginWithDeviceCode(print: (msg: string) => void): Promise<AuthenticationResult> {
    let delivered = false;
    let result: AuthenticationResult | null;
    try {
      result = await this.pca.acquireTokenByDeviceCode({
        scopes: this.scopes,
        deviceCodeCallback: (response) => {
          if (!response?.userCode) return;
          delivered = true;
          print(response.message);
        },
      });
    } catch (err) {
      throw new Error(delivered ? errorText(err) : await this.explainSetupFailure(err));
    }
    if (!result) throw new Error("Sign-in was cancelled.");
    if (result.account) await this.keepOnlyAccount(result.account);
    return result;
  }

  /**
   * MSAL reports device-code setup problems only as a generic "invalid_grant". Ask the endpoint
   * directly so the user sees Microsoft's actual reason (unknown app, wrong tenant, …) and a fix.
   */
  private async explainSetupFailure(err: unknown): Promise<string> {
    const fallback = `Could not start Outlook sign-in (${errorText(err)}). Check OUTLOOK_CLIENT_ID and OUTLOOK_TENANT_ID.`;
    try {
      const res = await fetch(`${this.config.authorityHost}/${encodeURIComponent(this.config.tenantId)}/oauth2/v2.0/devicecode`, {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body: new URLSearchParams({ client_id: this.config.clientId!, scope: [...this.scopes, "offline_access"].join(" ") }),
        signal: AbortSignal.timeout(10_000),
      });
      const data = (await res.json()) as { error_description?: string; error_codes?: number[] };
      if (!data.error_description) return fallback;
      const description = data.error_description.split(/\r?\n/)[0].replace(/\s*Trace ID:.*$/s, "");
      const hint = SETUP_HINTS[data.error_codes?.[0] ?? 0];
      return `Could not start Outlook sign-in: ${description}${hint ? `\n${hint}` : ""}`;
    } catch {
      return fallback;
    }
  }

  /**
   * Interactive sign-in for the CLI using the system browser and a loopback redirect. Requires the
   * app registration to have the "Mobile and desktop applications" platform with redirect URI
   * http://localhost. Use this when your organization blocks the device-code flow.
   */
  async loginWithBrowser(print: (msg: string) => void): Promise<AuthenticationResult> {
    const result = await this.pca.acquireTokenInteractive({
      scopes: this.scopes,
      openBrowser: async (url) => {
        print(`Opening your browser to sign in. If it doesn't open, visit:\n${url}`);
        openInBrowser(url);
      },
      successTemplate: "<h2>Signed in to Outlook MCP.</h2><p>You can close this tab and return to the terminal.</p>",
      errorTemplate: "<h2>Sign-in failed.</h2><p>Return to the terminal for details.</p>",
    });
    if (result.account) await this.keepOnlyAccount(result.account);
    return result;
  }

  async logout(): Promise<void> {
    for (const account of await this.pca.getAllAccounts()) {
      await this.pca.getTokenCache().removeAccount(account);
    }
    await fs.rm(this.config.tokenCachePath, { force: true });
  }

  /** The server works with a single mailbox; drop any other cached accounts. */
  private async keepOnlyAccount(keep: AccountInfo): Promise<void> {
    const cache = this.pca.getTokenCache();
    for (const account of await cache.getAllAccounts()) {
      if (account.homeAccountId !== keep.homeAccountId) await cache.removeAccount(account);
    }
  }
}

const SETUP_HINTS: Record<number, string> = {
  50059: "OUTLOOK_CLIENT_ID doesn't match any app registration. Copy the Application (client) ID from the app's Overview page in the Entra admin center.",
  700016: "No app with this OUTLOOK_CLIENT_ID exists in that tenant. Check OUTLOOK_CLIENT_ID and OUTLOOK_TENANT_ID.",
  50194: 'The app registration is single-tenant. Set OUTLOOK_TENANT_ID to your Directory (tenant) ID, or change "Supported account types".',
  7000218: 'Enable "Allow public client flows" under Authentication → Advanced settings in the app registration.',
  70002: 'Enable "Allow public client flows" under Authentication → Advanced settings in the app registration.',
  9002331: "The app only allows personal Microsoft accounts. Set OUTLOOK_TENANT_ID=consumers.",
  50020: "This account isn't allowed by the app's supported account types or tenant. Check OUTLOOK_TENANT_ID.",
};

function errorText(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

export function signInInstructions(info: DeviceCodeInfo, previousError?: string): string {
  const minutes = Math.max(1, Math.round(info.expiresIn / 60));
  return [
    "Outlook is not connected yet (or the sign-in expired).",
    `Ask the user to open ${info.verificationUri} and enter the code ${info.userCode} to sign in with their Microsoft account.`,
    `The code is valid for about ${minutes} minutes. Once they have finished, retry the request.`,
    previousError ? `(The previous sign-in attempt failed: ${previousError})` : "",
  ]
    .filter(Boolean)
    .join("\n");
}

function openInBrowser(url: string): void {
  // Arguments are passed as an array (no shell), so the URL can't be interpreted as a command.
  const [cmd, args] =
    process.platform === "darwin"
      ? ["open", [url]]
      : process.platform === "win32"
        ? ["rundll32", ["url.dll,FileProtocolHandler", url]]
        : ["xdg-open", [url]];
  try {
    const child = spawn(cmd, args, { stdio: "ignore", detached: true });
    child.on("error", () => {
      /* the URL was printed; the user can open it manually */
    });
    child.unref();
  } catch {
    /* ignore — URL already printed */
  }
}
