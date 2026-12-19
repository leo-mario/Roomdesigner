import assert from "node:assert/strict";
import { mkdtemp, rm } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";

const entry = fileURLToPath(new URL("../dist/index.js", import.meta.url));

test("the built server starts over stdio and explains missing setup", async () => {
  const home = await mkdtemp(path.join(os.tmpdir(), "outlook-mcp-home-"));
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [entry],
    env: { PATH: process.env.PATH ?? "", HOME: home, OUTLOOK_ACCESS: "read", OUTLOOK_TIMEZONE: "UTC" },
    stderr: "pipe",
  });
  const client = new Client({ name: "stdio-test", version: "0.0.0" });
  try {
    await client.connect(transport);
    assert.equal(client.getServerVersion()?.name, "outlook");
    const { tools } = await client.listTools();
    assert.equal(tools.length, 14);
    const result = await client.callTool({ name: "list_messages", arguments: {} });
    assert.equal(result.isError, true);
    assert.match(result.content[0].text, /OUTLOOK_CLIENT_ID is not set/);
  } finally {
    await client.close();
    await rm(home, { recursive: true, force: true });
  }
});
