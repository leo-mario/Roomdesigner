import assert from "node:assert/strict";
import { test } from "node:test";
import {
  addDays,
  compact,
  fmtAddress,
  isoInZone,
  parseRecipient,
  toGraphDateTime,
  toUtcIso,
  truncate,
} from "../dist/format.js";

test("parseRecipient accepts bare and named addresses", () => {
  assert.deepEqual(parseRecipient("alice@contoso.com"), { emailAddress: { address: "alice@contoso.com" } });
  assert.deepEqual(parseRecipient('"Alice Smith" <alice@contoso.com>'), {
    emailAddress: { name: "Alice Smith", address: "alice@contoso.com" },
  });
  assert.throws(() => parseRecipient("Alice Smith"), /not a valid email address/);
});

test("fmtAddress shows name and address", () => {
  assert.equal(fmtAddress({ emailAddress: { name: "Bob", address: "bob@x.com" } }), "Bob <bob@x.com>");
  assert.equal(fmtAddress({ emailAddress: { name: "bob@x.com", address: "bob@x.com" } }), "bob@x.com");
  assert.equal(fmtAddress(undefined), undefined);
});

test("compact drops empty values", () => {
  assert.deepEqual(compact({ a: 1, b: undefined, c: null, d: "", e: [], f: false, g: 0 }), { a: 1, f: false, g: 0 });
});

test("truncate cuts long text and reports it", () => {
  assert.deepEqual(truncate("short", 10), { text: "short", truncated: false });
  const t = truncate("x".repeat(50), 10);
  assert.equal(t.truncated, true);
  assert.match(t.text, /truncated 40 more characters/);
});

test("toUtcIso reads offset-less times in the given zone, across DST", () => {
  assert.equal(toUtcIso("2026-07-01T09:00", "America/Chicago"), "2026-07-01T14:00:00Z"); // CDT, UTC-5
  assert.equal(toUtcIso("2026-12-01T09:00", "America/Chicago"), "2026-12-01T15:00:00Z"); // CST, UTC-6
  assert.equal(toUtcIso("2026-12-01T09:00:00+01:00", "America/Chicago"), "2026-12-01T08:00:00Z");
  assert.equal(toUtcIso("2026-12-01", "Europe/London"), "2026-12-01T00:00:00Z");
  assert.throws(() => toUtcIso("next tuesday", "UTC"), /Invalid date/);
});

test("toGraphDateTime keeps wall-clock time with its zone", () => {
  assert.deepEqual(toGraphDateTime("2026-11-05T14:30", "America/Chicago"), {
    dateTime: "2026-11-05T14:30:00",
    timeZone: "America/Chicago",
  });
  assert.deepEqual(toGraphDateTime("2026-11-05T14:30:00Z", "America/Chicago"), {
    dateTime: "2026-11-05T14:30:00",
    timeZone: "UTC",
  });
  assert.deepEqual(toGraphDateTime("2026-11-05", "America/Chicago", true), {
    dateTime: "2026-11-05T00:00:00",
    timeZone: "America/Chicago",
  });
});

test("isoInZone renders an instant with its offset", () => {
  assert.equal(isoInZone("America/Chicago", "2026-11-05T15:00:00Z"), "2026-11-05T09:00:00-06:00");
  assert.equal(isoInZone("Asia/Kolkata", "2026-11-05T15:00:00Z"), "2026-11-05T20:30:00+05:30");
});

test("addDays handles month and year ends", () => {
  assert.equal(addDays("2026-12-31", 1), "2027-01-01");
  assert.equal(addDays("2028-02-28", 1), "2028-02-29");
});
