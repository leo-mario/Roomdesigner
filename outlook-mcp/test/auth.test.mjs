import assert from "node:assert/strict";
import { mkdtemp, rm, stat } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { test } from "node:test";
import { fileCachePlugin, MsalTokenProvider } from "../dist/auth.js";
import { loadConfig } from "../dist/config.js";

test("token cache file is private to the user", async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), "outlook-mcp-cache-"));
  try {
    const file = path.join(dir, "nested", "cache.json");
    const plugin = fileCachePlugin(file);
    await plugin.afterCacheAccess({ cacheHasChanged: true, tokenCache: { serialize: () => '{"a":1}' } });
    if (process.platform !== "win32") {
      assert.equal((await stat(file)).mode & 0o777, 0o600);
      assert.equal((await stat(path.dirname(file))).mode & 0o777, 0o700);
    }
    let loaded;
    await plugin.beforeCacheAccess({ tokenCache: { deserialize: (data) => (loaded = data) } });
    assert.equal(loaded, '{"a":1}');

    // A missing cache file is fine.
    const empty = fileCachePlugin(path.join(dir, "missing.json"));
    await empty.beforeCacheAccess({ tokenCache: { deserialize: () => assert.fail("should not deserialize") } });
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test("MSAL provider without a saved account has no silent token", async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), "outlook-mcp-msal-"));
  try {
    const config = loadConfig({
      OUTLOOK_CLIENT_ID: "00000000-0000-0000-0000-000000000000",
      OUTLOOK_TENANT_ID: "consumers",
      OUTLOOK_TOKEN_CACHE: path.join(dir, "cache.json"),
      OUTLOOK_TIMEZONE: "UTC",
      OUTLOOK_ACCESS: "draft",
    });
    assert.equal(config.personalAccount, true);
    const provider = new MsalTokenProvider(config);
    assert.equal(await provider.describeAccount(), undefined);
    assert.equal(await provider.tryGetTokenSilently(), undefined);
    assert.deepEqual(provider.requestedScopes, ["User.Read", "Contacts.Read", "People.Read", "Mail.ReadWrite", "Calendars.Read"]);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});
