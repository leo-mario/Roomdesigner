import type { TokenProvider } from "./auth.js";

export class GraphError extends Error {
  constructor(
    readonly status: number,
    readonly code: string,
    message: string,
  ) {
    super(message);
    this.name = "GraphError";
  }
}

export type Query = Record<string, string | number | boolean | undefined>;

export interface RequestOptions {
  query?: Query;
  body?: unknown;
  /** Ask Graph to return message/event bodies as plain text instead of HTML. */
  textBody?: boolean;
  headers?: Record<string, string>;
}

export interface GraphPage<T> {
  value: T[];
  "@odata.nextLink"?: string;
}

export interface GraphClientOptions {
  baseUrl: string;
  tokens: TokenProvider;
  timeZone: string;
  fetchImpl?: typeof fetch;
  maxRetries?: number;
  /** Upper bound on how long a single Retry-After wait may be, in ms. */
  maxRetryDelayMs?: number;
  /** Per-request timeout, in ms. */
  timeoutMs?: number;
}

const RETRYABLE = new Set([429, 502, 503, 504]);

export class GraphClient {
  private readonly baseUrl: string;
  private readonly fetchImpl: typeof fetch;
  private readonly maxRetries: number;
  private readonly maxRetryDelayMs: number;
  private readonly timeoutMs: number;

  constructor(private readonly options: GraphClientOptions) {
    this.baseUrl = options.baseUrl.replace(/\/+$/, "");
    this.fetchImpl = options.fetchImpl ?? fetch;
    this.maxRetries = options.maxRetries ?? 3;
    this.maxRetryDelayMs = options.maxRetryDelayMs ?? 30_000;
    this.timeoutMs = options.timeoutMs ?? 60_000;
  }

  get timeZone(): string {
    return this.options.timeZone;
  }

  /**
   * Resolves a Graph path ("/me/messages") or a previously returned @odata.nextLink. Absolute URLs
   * are only accepted when they point at the configured Graph endpoint, so a page token can never
   * be used to send the user's access token to another host.
   */
  resolveUrl(pathOrUrl: string, query?: Query): string {
    let url: string;
    if (/^https?:\/\//i.test(pathOrUrl)) {
      if (!isUnder(pathOrUrl, this.baseUrl)) {
        throw new GraphError(400, "InvalidPageToken", "pageToken must be a value previously returned by this server.");
      }
      url = pathOrUrl;
    } else {
      url = this.baseUrl + (pathOrUrl.startsWith("/") ? pathOrUrl : `/${pathOrUrl}`);
    }
    const qs = buildQuery(query);
    if (qs) url += (url.includes("?") ? "&" : "?") + qs;
    return url;
  }

  async request<T = unknown>(method: string, pathOrUrl: string, options: RequestOptions = {}): Promise<T> {
    const url = this.resolveUrl(pathOrUrl, options.query);
    const prefer = [`outlook.timezone="${this.options.timeZone}"`, 'IdType="ImmutableId"'];
    if (options.textBody) prefer.push('outlook.body-content-type="text"');

    let forcedRefresh = false;
    for (let attempt = 0; ; attempt++) {
      const token = await this.options.tokens.getToken({ forceRefresh: forcedRefresh });
      const headers: Record<string, string> = {
        Authorization: `Bearer ${token}`,
        Accept: "application/json",
        Prefer: prefer.join(", "),
        ...options.headers,
      };
      let body: string | undefined;
      if (options.body !== undefined) {
        headers["Content-Type"] = "application/json";
        body = JSON.stringify(options.body);
      }

      let res: Response;
      try {
        res = await this.fetchImpl(url, { method, headers, body, signal: AbortSignal.timeout(this.timeoutMs) });
      } catch (err) {
        // Network blips and timeouts: retry reads, and writes only when nothing could have been sent.
        if (attempt < this.maxRetries && (method === "GET" || isConnectError(err))) {
          await sleep(Math.min(500 * 2 ** attempt, this.maxRetryDelayMs));
          continue;
        }
        const reason = err instanceof Error && err.name === "TimeoutError" ? `timed out after ${this.timeoutMs / 1000}s` : errorMessage(err);
        throw new Error(`Could not reach Microsoft Graph (${reason}).`);
      }

      if (res.status === 401 && !forcedRefresh) {
        // Token may have been revoked or expired early; refresh once.
        forcedRefresh = true;
        await res.body?.cancel();
        continue;
      }
      if (RETRYABLE.has(res.status) && attempt < this.maxRetries) {
        await res.body?.cancel();
        await sleep(this.retryDelay(res, attempt));
        continue;
      }
      if (!res.ok) throw await toGraphError(res);
      if (res.status === 202 || res.status === 204) return undefined as T;

      const text = await res.text();
      return (text ? JSON.parse(text) : undefined) as T;
    }
  }

  get<T = unknown>(path: string, options?: Omit<RequestOptions, "body">): Promise<T> {
    return this.request<T>("GET", path, options);
  }
  post<T = unknown>(path: string, body?: unknown, options?: Omit<RequestOptions, "body">): Promise<T> {
    return this.request<T>("POST", path, { ...options, body: body ?? {} });
  }
  patch<T = unknown>(path: string, body: unknown, options?: Omit<RequestOptions, "body">): Promise<T> {
    return this.request<T>("PATCH", path, { ...options, body });
  }
  delete(path: string): Promise<void> {
    return this.request<void>("DELETE", path);
  }

  private retryDelay(res: Response, attempt: number): number {
    const header = res.headers.get("retry-after");
    if (header) {
      const seconds = Number(header);
      if (Number.isFinite(seconds)) return Math.min(seconds * 1000, this.maxRetryDelayMs);
      const date = Date.parse(header);
      if (!Number.isNaN(date)) return Math.min(Math.max(0, date - Date.now()), this.maxRetryDelayMs);
    }
    return Math.min(500 * 2 ** attempt, this.maxRetryDelayMs);
  }
}

function isUnder(candidate: string, base: string): boolean {
  try {
    const c = new URL(candidate);
    const b = new URL(base);
    return c.origin === b.origin && (c.pathname === b.pathname || c.pathname.startsWith(`${b.pathname}/`));
  } catch {
    return false;
  }
}

/** OData-friendly query string: spaces become %20 (not "+"), and "$" keys stay literal. */
export function buildQuery(query?: Query): string {
  if (!query) return "";
  return Object.entries(query)
    .filter(([, v]) => v !== undefined && v !== "")
    .map(([k, v]) => `${k}=${encodeURIComponent(String(v))}`)
    .join("&");
}

/** Escapes a value for use inside a single-quoted OData string literal. */
export function odataString(value: string): string {
  return `'${value.replace(/'/g, "''")}'`;
}

/** Encodes an id for use as a URL path segment. */
export function seg(id: string): string {
  return encodeURIComponent(id);
}

async function toGraphError(res: Response): Promise<GraphError> {
  let code = `HTTP${res.status}`;
  let message = res.statusText || "Request failed";
  try {
    const data = (await res.json()) as { error?: { code?: string; message?: string } };
    if (data?.error) {
      code = data.error.code ?? code;
      message = data.error.message ?? message;
    }
  } catch {
    /* non-JSON error body */
  }
  return new GraphError(res.status, code, message);
}

function errorMessage(err: unknown): string {
  const cause = (err as { cause?: { code?: string; message?: string } })?.cause;
  return cause?.code ?? cause?.message ?? (err instanceof Error ? err.message : String(err));
}

/** Errors raised before a request reached the server, so retrying a write can't duplicate it. */
function isConnectError(err: unknown): boolean {
  const code = (err as { cause?: { code?: string } })?.cause?.code ?? "";
  return ["ECONNREFUSED", "ENOTFOUND", "EAI_AGAIN", "ENETUNREACH", "EHOSTUNREACH", "UND_ERR_CONNECT_TIMEOUT"].includes(code);
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}
