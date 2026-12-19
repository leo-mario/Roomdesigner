import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { StaticTokenProvider } from "../dist/auth.js";
import { loadConfig } from "../dist/config.js";
import { createServer } from "../dist/server.js";

export const GRAPH = "https://graph.microsoft.com/v1.0";

/**
 * A fake Microsoft Graph. `routes` maps "METHOD /path" (no query string) to either a JSON body,
 * a { status, body, headers } object, or a function (req) => one of those. Unmatched requests get 404.
 * Every request is recorded in `calls`.
 */
export function fakeGraph(routes = {}) {
  const calls = [];
  const fetchImpl = async (input, init = {}) => {
    const url = new URL(String(input));
    const method = (init.method ?? "GET").toUpperCase();
    const path = url.pathname.replace(/^\/v1\.0/, "");
    const query = Object.fromEntries(url.searchParams.entries());
    const body = init.body ? JSON.parse(init.body) : undefined;
    const req = { url: String(input), method, path, query, headers: init.headers ?? {}, body };
    calls.push(req);

    let route = routes[`${method} ${path}`];
    if (typeof route === "function") route = await route(req);
    if (route === undefined) {
      return jsonResponse(404, { error: { code: "ErrorItemNotFound", message: `No fake route for ${method} ${path}` } });
    }
    if (route && typeof route === "object" && "status" in route) {
      return jsonResponse(route.status, route.body, route.headers);
    }
    return jsonResponse(200, route);
  };
  return { fetchImpl, calls };
}

function jsonResponse(status, body, headers = {}) {
  const text = body === undefined ? "" : JSON.stringify(body);
  return new Response(status === 204 || status === 202 ? null : text, {
    status,
    headers: { "Content-Type": "application/json", ...headers },
  });
}

/** Starts the server in-process with a fake Graph and returns a connected MCP client. */
export async function connect({ env = {}, routes = {}, tokens, wrapFetch } = {}) {
  const config = loadConfig({
    OUTLOOK_TIMEZONE: "America/Chicago",
    OUTLOOK_ACCESS_TOKEN: "test-token",
    OUTLOOK_DOWNLOAD_DIR: env.OUTLOOK_DOWNLOAD_DIR,
    ...env,
  });
  const graph = fakeGraph(routes);
  const fetchImpl = wrapFetch ? wrapFetch(graph.fetchImpl) : graph.fetchImpl;
  const server = createServer({
    config,
    tokens: tokens ?? new StaticTokenProvider("test-token"),
    fetchImpl,
    graphOptions: { maxRetryDelayMs: 1 },
  });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  const client = new Client({ name: "test", version: "0.0.0" });
  await Promise.all([server.connect(serverTransport), client.connect(clientTransport)]);

  async function call(name, args = {}) {
    const result = await client.callTool({ name, arguments: args });
    const text = result.content?.find((c) => c.type === "text")?.text ?? "";
    let data;
    try {
      data = JSON.parse(text);
    } catch {
      data = undefined;
    }
    return { result, text, data, isError: Boolean(result.isError) };
  }

  return {
    client,
    server,
    config,
    calls: graph.calls,
    call,
    close: async () => {
      await client.close();
      await server.close();
    },
  };
}
