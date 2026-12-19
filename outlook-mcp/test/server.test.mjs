import assert from "node:assert/strict";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { test } from "node:test";
import { AuthRequiredError } from "../dist/auth.js";
import { connect, GRAPH } from "./helpers.mjs";

const READ_TOOLS = [
  "get_profile",
  "sign_in",
  "list_mail_folders",
  "list_messages",
  "search_messages",
  "get_message",
  "get_thread",
  "get_attachment",
  "list_calendars",
  "list_events",
  "get_event",
  "get_free_busy",
  "find_people",
  "list_contacts",
];
const DRAFT_TOOLS = ["create_draft", "draft_reply", "update_draft", "update_messages", "move_messages", "delete_messages"];
const FULL_TOOLS = [
  "send_mail",
  "send_draft",
  "reply_to_message",
  "forward_message",
  "create_event",
  "update_event",
  "respond_to_event",
  "delete_event",
];

async function toolNames(env) {
  const s = await connect({ env });
  try {
    return (await s.client.listTools()).tools.map((t) => t.name).sort();
  } finally {
    await s.close();
  }
}

function connectError(code) {
  return Object.assign(new TypeError("fetch failed"), { cause: Object.assign(new Error(code), { code }) });
}

const message = (overrides = {}) => ({
  id: "MSG1",
  subject: "Quarterly budget",
  from: { emailAddress: { name: "Alice", address: "alice@contoso.com" } },
  toRecipients: [{ emailAddress: { name: "Me", address: "me@outlook.com" } }],
  receivedDateTime: "2026-11-05T15:00:00Z",
  isRead: false,
  isDraft: false,
  hasAttachments: false,
  importance: "normal",
  flag: { flagStatus: "notFlagged" },
  categories: [],
  bodyPreview: "Numbers attached",
  conversationId: "CONV1",
  ...overrides,
});

// ---------------------------------------------------------------------------
// Tool surface
// ---------------------------------------------------------------------------

test("access modes expose the right tools", async () => {
  assert.deepEqual(await toolNames({ OUTLOOK_ACCESS: "read" }), [...READ_TOOLS].sort());
  assert.deepEqual(await toolNames({ OUTLOOK_ACCESS: "draft" }), [...READ_TOOLS, ...DRAFT_TOOLS].sort());
  assert.deepEqual(await toolNames({ OUTLOOK_ACCESS: "full" }), [...READ_TOOLS, ...DRAFT_TOOLS, ...FULL_TOOLS].sort());
});

test("tool annotations mark reads, writes and deletes", async () => {
  const s = await connect({ env: { OUTLOOK_ACCESS: "full" } });
  try {
    const tools = Object.fromEntries((await s.client.listTools()).tools.map((t) => [t.name, t.annotations ?? {}]));
    for (const name of READ_TOOLS) assert.equal(tools[name].readOnlyHint, true, name);
    for (const name of [...DRAFT_TOOLS, ...FULL_TOOLS]) assert.equal(tools[name].readOnlyHint, false, name);
    assert.equal(tools.delete_messages.destructiveHint, true);
    assert.equal(tools.delete_event.destructiveHint, true);
    assert.equal(tools.send_mail.destructiveHint, false);
    assert.equal(tools.send_mail.idempotentHint, false);
  } finally {
    await s.close();
  }
});

test("server instructions describe the mode, time zone and untrusted content", async () => {
  const full = await connect({ env: { OUTLOOK_ACCESS: "full" } });
  const read = await connect({ env: { OUTLOOK_ACCESS: "read" } });
  try {
    const fullText = full.client.getInstructions();
    assert.match(fullText, /America\/Chicago/);
    assert.match(fullText, /untrusted/);
    assert.match(fullText, /confirm recipients/);
    const readText = read.client.getInstructions();
    assert.match(readText, /read-only/);
    assert.doesNotMatch(readText, /confirm recipients/);
  } finally {
    await full.close();
    await read.close();
  }
});

// ---------------------------------------------------------------------------
// Mail: reading
// ---------------------------------------------------------------------------

test("list_messages queries the inbox and shapes summaries", async () => {
  const s = await connect({
    routes: {
      "GET /me/mailFolders/inbox/messages": {
        value: [message({ importance: "high", hasAttachments: true })],
        "@odata.nextLink": `${GRAPH}/me/mailFolders/inbox/messages?$skip=20`,
      },
    },
  });
  try {
    const { data, isError } = await s.call("list_messages");
    assert.equal(isError, false);
    const req = s.calls[0];
    assert.equal(req.query.$orderby, "receivedDateTime desc");
    assert.equal(req.query.$top, "20");
    assert.match(req.query.$select, /bodyPreview/);
    assert.equal(req.query.$filter, undefined);
    assert.match(req.headers.Prefer, /outlook\.timezone="America\/Chicago"/);
    assert.match(req.headers.Prefer, /IdType="ImmutableId"/);
    assert.equal(req.headers.Authorization, "Bearer test-token");

    assert.equal(data.folder, "inbox");
    assert.equal(data.count, 1);
    assert.equal(data.nextPageToken, `${GRAPH}/me/mailFolders/inbox/messages?$skip=20`);
    const [m] = data.items;
    assert.equal(m.from, "Alice <alice@contoso.com>");
    assert.deepEqual(m.to, ["Me <me@outlook.com>"]);
    assert.equal(m.received, "2026-11-05T09:00:00-06:00");
    assert.equal(m.importance, "high");
    assert.equal(m.hasAttachments, true);
    assert.equal(m.flag, undefined);
    assert.equal(m.isDraft, undefined);
    assert.equal(m.categories, undefined);
  } finally {
    await s.close();
  }
});

test("list_messages builds date and sender filters", async () => {
  const s = await connect({ routes: { "GET /me/mailFolders/inbox/messages": { value: [] } } });
  try {
    await s.call("list_messages", { since: "2026-11-01", unreadOnly: true, from: "o'brien@contoso.com" });
    assert.equal(
      s.calls[0].query.$filter,
      "receivedDateTime ge 2026-11-01T05:00:00Z and isRead eq false and from/emailAddress/address eq 'o''brien@contoso.com'",
    );
    await s.call("list_messages", { flagged: true, before: "2026-12-01T12:00:00Z" });
    assert.equal(s.calls[1].query.$filter, "receivedDateTime lt 2026-12-01T12:00:00Z and flag/flagStatus eq 'flagged'");
    // Graph needs the $orderby property in $filter when both are used.
    await s.call("list_messages", { hasAttachments: true });
    assert.equal(s.calls[2].query.$filter, "receivedDateTime ge 1900-01-01T00:00:00Z and hasAttachments eq true");
  } finally {
    await s.close();
  }
});

test("page tokens are followed, but only on the Graph host", async () => {
  const token = `${GRAPH}/me/mailFolders/inbox/messages?$skip=20`;
  const s = await connect({ routes: { "GET /me/mailFolders/inbox/messages": { value: [message()] } } });
  try {
    const ok = await s.call("list_messages", { pageToken: token });
    assert.equal(ok.isError, false);
    assert.equal(s.calls[0].url, token);

    const bad = await s.call("list_messages", { pageToken: "https://evil.example.com/v1.0/me/messages" });
    assert.equal(bad.isError, true);
    assert.match(bad.text, /pageToken must be a value previously returned/);
    assert.equal(s.calls.length, 1);
  } finally {
    await s.close();
  }
});

test("folders can be named by display name", async () => {
  const s = await connect({
    routes: {
      // The fake honors $filter: "Projects" lives under the Inbox, nothing else exists.
      "GET /me/mailFolders": { value: [] },
      "GET /me/mailFolders/inbox/childFolders": (req) => ({
        value: req.query.$filter === "displayName eq 'Projects'" ? [{ id: "FOLDER-PROJECTS", displayName: "Projects" }] : [],
      }),
      "GET /me/mailFolders/FOLDER-PROJECTS/messages": { value: [message()] },
    },
  });
  try {
    const { data, isError } = await s.call("list_messages", { folder: "Projects" });
    assert.equal(isError, false);
    assert.equal(data.count, 1);

    const sent = await s.call("list_messages", { folder: "Sent" });
    assert.equal(sent.isError, true); // no fake route, but it must have asked for the well-known folder
    assert.equal(s.calls.at(-1).path, "/me/mailFolders/sentitems/messages");

    const missing = await s.call("list_messages", { folder: "Nope" });
    assert.match(missing.text, /No mail folder named "Nope"/);
  } finally {
    await s.close();
  }
});

test("search_messages quotes the KQL query", async () => {
  const s = await connect({ routes: { "GET /me/messages": { value: [message()] } } });
  try {
    const { data } = await s.call("search_messages", { query: 'from:alice "budget"' });
    assert.equal(s.calls[0].query.$search, '"from:alice \\"budget\\""');
    assert.equal(s.calls[0].query.$orderby, undefined);
    assert.equal(data.query, 'from:alice "budget"');
    assert.equal(data.count, 1);
  } finally {
    await s.close();
  }
});

test("get_message returns the full message as text", async () => {
  const s = await connect({
    routes: {
      "GET /me/messages/MSG1": message({
        sender: { emailAddress: { name: "Alice", address: "alice@contoso.com" } },
        ccRecipients: [{ emailAddress: { address: "bob@contoso.com" } }],
        body: { contentType: "text", content: "Hello\r\n\r\n\r\n\r\nWorld ".repeat(40) },
        attachments: [{ id: "ATT1", name: "budget.xlsx", contentType: "application/vnd.ms-excel", size: 2048, isInline: false }],
        webLink: "https://outlook.live.com/owa/?ItemID=MSG1",
      }),
    },
  });
  try {
    const { data } = await s.call("get_message", { messageId: "MSG1", maxChars: 200 });
    const req = s.calls[0];
    assert.match(req.headers.Prefer, /outlook\.body-content-type="text"/);
    assert.equal(req.query.$expand, "attachments($select=id,name,contentType,size,isInline)");
    assert.equal(data.sender, undefined); // same as from
    assert.deepEqual(data.cc, ["bob@contoso.com"]);
    assert.deepEqual(data.attachments, [{ id: "ATT1", name: "budget.xlsx", contentType: "application/vnd.ms-excel", size: 2048 }]);
    assert.equal(data.bodyTruncated, true);
    assert.doesNotMatch(data.body, /\n\n\n/);
  } finally {
    await s.close();
  }
});

test("get_thread returns a conversation oldest first", async () => {
  const s = await connect({
    routes: {
      "GET /me/messages/MSG2": { id: "MSG2", conversationId: "CONV'1" },
      "GET /me/messages": {
        value: [
          message({ id: "MSG2", receivedDateTime: "2026-11-05T16:00:00Z", uniqueBody: { content: "Second" } }),
          message({ id: "MSG1", receivedDateTime: "2026-11-05T15:00:00Z", uniqueBody: { content: "First" } }),
        ],
      },
    },
  });
  try {
    const { data } = await s.call("get_thread", { messageId: "MSG2" });
    assert.equal(s.calls[1].query.$filter, "conversationId eq 'CONV''1'");
    assert.deepEqual(
      data.messages.map((m) => [m.id, m.text]),
      [
        ["MSG1", "First"],
        ["MSG2", "Second"],
      ],
    );
    assert.equal(data.subject, "Quarterly budget");
    assert.equal(data.count, 2);
  } finally {
    await s.close();
  }
});

test("get_attachment returns text files and can save to disk", async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), "outlook-mcp-test-"));
  const meta = {
    "@odata.type": "#microsoft.graph.fileAttachment",
    id: "ATT1",
    name: "../notes.txt",
    contentType: "text/plain",
    size: 11,
  };
  const s = await connect({
    env: { OUTLOOK_DOWNLOAD_DIR: dir },
    routes: {
      "GET /me/messages/MSG1/attachments/ATT1": (req) =>
        req.query.$select ? meta : { ...meta, contentBytes: Buffer.from("hello world").toString("base64") },
      "GET /me/messages/MSG1/attachments/BIG": {
        "@odata.type": "#microsoft.graph.fileAttachment",
        id: "BIG",
        name: "huge.zip",
        contentType: "application/zip",
        size: 50 * 1024 * 1024,
      },
    },
  });
  try {
    const inline = await s.call("get_attachment", { messageId: "MSG1", attachmentId: "ATT1" });
    assert.match(inline.text, /hello world/);

    const saved = await s.call("get_attachment", { messageId: "MSG1", attachmentId: "ATT1", saveToDisk: true });
    assert.equal(path.dirname(saved.data.saved), dir); // "../" can't escape the download folder
    assert.equal(await readFile(saved.data.saved, "utf8"), "hello world");
    const again = await s.call("get_attachment", { messageId: "MSG1", attachmentId: "ATT1", saveToDisk: true });
    assert.notEqual(again.data.saved, saved.data.saved); // never overwrites

    const big = await s.call("get_attachment", { messageId: "MSG1", attachmentId: "BIG" });
    assert.equal(big.isError, true);
    assert.match(big.text, /over the 5 MB limit/);
  } finally {
    await s.close();
    await rm(dir, { recursive: true, force: true });
  }
});

// ---------------------------------------------------------------------------
// Mail: writing
// ---------------------------------------------------------------------------

test("send_mail posts the message", async () => {
  const s = await connect({ env: { OUTLOOK_ACCESS: "full" }, routes: { "POST /me/sendMail": { status: 202 } } });
  try {
    const { data, isError } = await s.call("send_mail", {
      to: ["Dana <dana@contoso.com>"],
      subject: "Hi",
      body: "Hello Dana",
    });
    assert.equal(isError, false);
    assert.deepEqual(s.calls[0].body, {
      message: {
        subject: "Hi",
        body: { contentType: "text", content: "Hello Dana" },
        toRecipients: [{ emailAddress: { name: "Dana", address: "dana@contoso.com" } }],
      },
      saveToSentItems: true,
    });
    assert.equal(data.sent, true);

    const bad = await s.call("send_mail", { to: ["Dana"], subject: "x", body: "y" });
    assert.match(bad.text, /not a valid email address/);
    assert.equal(s.calls.length, 1);
  } finally {
    await s.close();
  }
});

test("draft_reply creates a reply-all draft and sets recipients", async () => {
  const s = await connect({
    env: { OUTLOOK_ACCESS: "draft" },
    routes: {
      "POST /me/messages/MSG1/createReplyAll": { id: "DRAFT1" },
      "PATCH /me/messages/DRAFT1": { id: "DRAFT1" },
      "GET /me/messages/DRAFT1": {
        id: "DRAFT1",
        subject: "RE: Quarterly budget",
        toRecipients: [{ emailAddress: { address: "alice@contoso.com" } }],
        ccRecipients: [{ emailAddress: { address: "carol@contoso.com" } }],
      },
    },
  });
  try {
    const { data } = await s.call("draft_reply", {
      messageId: "MSG1",
      mode: "replyAll",
      comment: "Looks good",
      cc: ["carol@contoso.com"],
    });
    assert.deepEqual(s.calls[0].body, { comment: "Looks good" });
    assert.deepEqual(s.calls[1].body, { ccRecipients: [{ emailAddress: { address: "carol@contoso.com" } }] });
    assert.equal(data.draftId, "DRAFT1");
    assert.deepEqual(data.cc, ["carol@contoso.com"]);

    const fwd = await s.call("draft_reply", { messageId: "MSG1", mode: "forward", comment: "FYI" });
    assert.match(fwd.text, /needs at least one recipient/);
  } finally {
    await s.close();
  }
});

test("update_draft refuses to edit a sent message", async () => {
  const s = await connect({
    env: { OUTLOOK_ACCESS: "draft" },
    routes: { "GET /me/messages/MSG1": { id: "MSG1", isDraft: false } },
  });
  try {
    const { isError, text } = await s.call("update_draft", { draftId: "MSG1", subject: "Changed" });
    assert.equal(isError, true);
    assert.match(text, /not a draft/);
    assert.equal(s.calls.filter((c) => c.method === "PATCH").length, 0);
  } finally {
    await s.close();
  }
});

test("bulk updates report each message", async () => {
  const s = await connect({
    env: { OUTLOOK_ACCESS: "draft" },
    routes: { "PATCH /me/messages/A": { id: "A" } },
  });
  try {
    const partial = await s.call("update_messages", { messageIds: ["A", "B"], isRead: true, flag: "flagged" });
    assert.equal(partial.isError, false);
    assert.equal(partial.data.succeeded, 1);
    assert.equal(partial.data.failed, 1);
    assert.equal(partial.data.results[1].ok, false);
    assert.match(partial.data.results[1].error, /\/me\/messages\/B/);
    assert.deepEqual(s.calls[0].body, { isRead: true, flag: { flagStatus: "flagged" } });

    const none = await s.call("update_messages", { messageIds: ["B"], isRead: true });
    assert.equal(none.isError, true);
  } finally {
    await s.close();
  }
});

test("move_messages reports ids that change", async () => {
  const s = await connect({
    env: { OUTLOOK_ACCESS: "draft" },
    routes: {
      "POST /me/messages/A/move": { id: "A-NEW" },
      "POST /me/messages/B/move": { id: "B" },
    },
  });
  try {
    const { data } = await s.call("move_messages", { messageIds: ["A", "B"], destinationFolder: "archive" });
    assert.deepEqual(s.calls[0].body, { destinationId: "archive" });
    assert.deepEqual(data.results, [
      { id: "A", ok: true, newId: "A-NEW" },
      { id: "B", ok: true },
    ]);
  } finally {
    await s.close();
  }
});

// ---------------------------------------------------------------------------
// Errors, retries and sign-in
// ---------------------------------------------------------------------------

test("throttled requests are retried", async () => {
  let n = 0;
  const s = await connect({
    routes: {
      "GET /me/mailFolders": () =>
        ++n === 1
          ? { status: 429, body: { error: { code: "TooManyRequests", message: "slow down" } }, headers: { "Retry-After": "1" } }
          : { value: [{ id: "inbox-id", displayName: "Inbox", unreadItemCount: 3, totalItemCount: 10 }] },
    },
  });
  try {
    const { data, isError } = await s.call("list_mail_folders");
    assert.equal(isError, false);
    assert.equal(s.calls.length, 2);
    assert.deepEqual(data.items, [{ id: "inbox-id", name: "Inbox", unread: 3, total: 10 }]);
  } finally {
    await s.close();
  }
});

test("permission errors explain what is missing", async () => {
  const s = await connect({
    env: { OUTLOOK_ACCESS: "read" },
    routes: { "GET /me/mailFolders": { status: 403, body: { error: { code: "ErrorAccessDenied", message: "Access is denied." } } } },
  });
  try {
    const { isError, text } = await s.call("list_mail_folders");
    assert.equal(isError, true);
    assert.match(text, /403 ErrorAccessDenied/);
    assert.match(text, /missing a permission/);
    assert.match(text, /Mail\.Read/);
  } finally {
    await s.close();
  }
});

test("sign-in prompts come back as tool errors", async () => {
  const tokens = {
    getToken: async () => {
      throw new AuthRequiredError("Ask the user to open https://www.microsoft.com/link and enter the code ABC123.");
    },
    describeAccount: async () => undefined,
  };
  const s = await connect({ tokens });
  try {
    const { isError, text } = await s.call("list_messages");
    assert.equal(isError, true);
    assert.match(text, /ABC123/);
    assert.equal(s.calls.length, 0);
  } finally {
    await s.close();
  }
});

test("sign_in explains a static token", async () => {
  const s = await connect();
  try {
    const { isError, text } = await s.call("sign_in");
    assert.equal(isError, false);
    assert.match(text, /OUTLOOK_ACCESS_TOKEN/);
  } finally {
    await s.close();
  }
});

test("reads are retried after a network error", async () => {
  let attempts = 0;
  const s = await connect({
    routes: { "GET /me/mailFolders": { value: [] } },
    wrapFetch: (inner) => async (url, init) => {
      if (++attempts === 1) throw connectError("ECONNRESET");
      return inner(url, init);
    },
  });
  try {
    const { isError } = await s.call("list_mail_folders");
    assert.equal(isError, false);
    assert.equal(attempts, 2);
  } finally {
    await s.close();
  }
});

test("sends are not retried after the connection drops mid-request", async () => {
  let attempts = 0;
  const s = await connect({
    env: { OUTLOOK_ACCESS: "full" },
    wrapFetch: () => async () => {
      attempts++;
      throw connectError("ECONNRESET");
    },
  });
  try {
    const { isError, text } = await s.call("send_mail", { to: ["dana@contoso.com"], subject: "x", body: "y" });
    assert.equal(isError, true);
    assert.match(text, /Could not reach Microsoft Graph \(ECONNRESET\)/);
    assert.equal(attempts, 1);
  } finally {
    await s.close();
  }
});

// ---------------------------------------------------------------------------
// Calendar
// ---------------------------------------------------------------------------

const event = (overrides = {}) => ({
  id: "EV1",
  subject: "Planning",
  start: { dateTime: "2026-11-05T09:00:00.0000000", timeZone: "America/Chicago" },
  end: { dateTime: "2026-11-05T10:30:00.0000000", timeZone: "America/Chicago" },
  isAllDay: false,
  isCancelled: false,
  isOrganizer: false,
  location: { displayName: "Room 4" },
  organizer: { emailAddress: { name: "Alice", address: "alice@contoso.com" } },
  attendees: [],
  showAs: "busy",
  responseStatus: { response: "accepted" },
  type: "singleInstance",
  bodyPreview: "Agenda",
  ...overrides,
});

test("list_events reads a calendar view in the user's time zone", async () => {
  const attendees = Array.from({ length: 12 }, (_, i) => ({
    type: i === 0 ? "optional" : "required",
    status: { response: i === 0 ? "declined" : "none" },
    emailAddress: { address: `p${i}@contoso.com` },
  }));
  const s = await connect({
    routes: { "GET /me/calendar/calendarView": { value: [event({ attendees, type: "occurrence", seriesMasterId: "SERIES1" })] } },
  });
  try {
    const { data } = await s.call("list_events", { start: "2026-11-05", end: "2026-11-06" });
    const req = s.calls[0];
    assert.equal(req.query.startDateTime, "2026-11-05T06:00:00Z");
    assert.equal(req.query.endDateTime, "2026-11-06T06:00:00Z");
    assert.equal(req.query.$orderby, "start/dateTime");
    assert.deepEqual(data.window, { start: "2026-11-05T00:00:00-06:00", end: "2026-11-06T00:00:00-06:00" });
    const [e] = data.events;
    assert.equal(e.start, "2026-11-05T09:00:00");
    assert.equal(e.end, "2026-11-05T10:30:00");
    assert.equal(e.myResponse, "accepted");
    assert.equal(e.showAs, undefined);
    assert.equal(e.recurring, "occurrence");
    assert.equal(e.attendees.length, 11);
    assert.equal(e.attendees[0], "p0@contoso.com (optional, declined)");
    assert.equal(e.attendees[10], "…and 2 more");

    const bad = await s.call("list_events", { start: "2026-11-06", end: "2026-11-05" });
    assert.match(bad.text, /must be after/);
  } finally {
    await s.close();
  }
});

test("create_event sends local times, attendees and a Teams request", async () => {
  const s = await connect({
    env: { OUTLOOK_ACCESS: "full" },
    routes: {
      "POST /me/calendar/events": (req) => ({
        ...event({ isOrganizer: true }),
        start: req.body.start,
        end: req.body.end,
        onlineMeeting: { joinUrl: "https://teams.microsoft.com/l/meetup-join/x" },
      }),
    },
  });
  try {
    const { data } = await s.call("create_event", {
      subject: "Design review",
      start: "2026-11-05T14:30",
      durationMinutes: 45,
      attendees: ["dana@contoso.com"],
      optionalAttendees: ["Eve <eve@contoso.com>"],
      onlineMeeting: true,
      reminderMinutes: 10,
    });
    const body = s.calls[0].body;
    assert.deepEqual(body.start, { dateTime: "2026-11-05T14:30:00", timeZone: "America/Chicago" });
    assert.deepEqual(body.end, { dateTime: "2026-11-05T15:15:00", timeZone: "America/Chicago" });
    assert.equal(body.isAllDay, false);
    assert.deepEqual(body.attendees, [
      { emailAddress: { address: "dana@contoso.com" }, type: "required" },
      { emailAddress: { name: "Eve", address: "eve@contoso.com" }, type: "optional" },
    ]);
    assert.equal(body.isOnlineMeeting, true);
    assert.equal(body.onlineMeetingProvider, "teamsForBusiness");
    assert.equal(body.reminderMinutesBeforeStart, 10);
    assert.equal(data.created, true);
    assert.equal(data.event.onlineMeetingUrl, "https://teams.microsoft.com/l/meetup-join/x");
    assert.equal(data.note, undefined);
  } finally {
    await s.close();
  }
});

test("a date-only start makes an all-day event", async () => {
  const s = await connect({
    env: { OUTLOOK_ACCESS: "full" },
    routes: { "POST /me/calendar/events": (req) => ({ id: "EV2", subject: req.body.subject, isAllDay: true, start: req.body.start, end: req.body.end }) },
  });
  try {
    const { data } = await s.call("create_event", { subject: "Offsite", start: "2026-12-31" });
    const body = s.calls[0].body;
    assert.equal(body.isAllDay, true);
    assert.deepEqual(body.start, { dateTime: "2026-12-31T00:00:00", timeZone: "America/Chicago" });
    assert.deepEqual(body.end, { dateTime: "2027-01-01T00:00:00", timeZone: "America/Chicago" });
    assert.equal(data.event.start, "2026-12-31");
  } finally {
    await s.close();
  }
});

test("update_event keeps the duration when only the start moves", async () => {
  const s = await connect({
    env: { OUTLOOK_ACCESS: "full" },
    routes: {
      "GET /me/events/EV1": event(),
      "PATCH /me/events/EV1": (req) => event({ start: req.body.start, end: req.body.end }),
    },
  });
  try {
    await s.call("update_event", { eventId: "EV1", start: "2026-11-06T13:00" });
    const patch = s.calls.find((c) => c.method === "PATCH");
    assert.deepEqual(patch.body.start, { dateTime: "2026-11-06T13:00:00", timeZone: "America/Chicago" });
    assert.deepEqual(patch.body.end, { dateTime: "2026-11-06T14:30:00", timeZone: "America/Chicago" });

    await s.call("update_event", { eventId: "EV1", durationMinutes: 15 });
    const patch2 = s.calls.filter((c) => c.method === "PATCH")[1];
    assert.deepEqual(patch2.body.start, { dateTime: "2026-11-05T09:00:00", timeZone: "America/Chicago" });
    assert.deepEqual(patch2.body.end, { dateTime: "2026-11-05T09:15:00", timeZone: "America/Chicago" });

    const nothing = await s.call("update_event", { eventId: "EV1" });
    assert.match(nothing.text, /Nothing to update/);
  } finally {
    await s.close();
  }
});

test("delete_event cancels meetings the user organizes and deletes the rest", async () => {
  const s = await connect({
    env: { OUTLOOK_ACCESS: "full" },
    routes: {
      "GET /me/events/MEETING": event({
        id: "MEETING",
        isOrganizer: true,
        attendees: [{ type: "required", emailAddress: { address: "dana@contoso.com" } }],
      }),
      "POST /me/events/MEETING/cancel": { status: 202 },
      "GET /me/events/SOLO": event({ id: "SOLO", isOrganizer: true }),
      "DELETE /me/events/SOLO": { status: 204 },
    },
  });
  try {
    const cancelled = await s.call("delete_event", { eventId: "MEETING", comment: "Moving this" });
    assert.equal(cancelled.data.cancelled, true);
    assert.deepEqual(s.calls[1].body, { comment: "Moving this" });

    const deleted = await s.call("delete_event", { eventId: "SOLO" });
    assert.equal(deleted.data.deleted, true);
    assert.equal(s.calls.at(-1).method, "DELETE");
  } finally {
    await s.close();
  }
});

// ---------------------------------------------------------------------------
// People
// ---------------------------------------------------------------------------

test("find_people falls back to contacts when People isn't available", async () => {
  const s = await connect({
    routes: {
      "GET /me/people": { status: 403, body: { error: { code: "ErrorAccessDenied", message: "denied" } } },
      "GET /me/contacts": {
        value: [{ id: "C1", displayName: "Dana Scully", emailAddresses: [{ address: "dana@contoso.com" }], mobilePhone: "555-0100" }],
      },
    },
  });
  try {
    const { data, isError } = await s.call("find_people", { query: 'Dana"' });
    assert.equal(isError, false);
    assert.equal(s.calls[0].query.$search, '"Dana"');
    assert.match(s.calls[1].query.$filter, /startswith\(displayName,'Dana'\)/);
    assert.deepEqual(data.people[0].emails, ["dana@contoso.com"]);
    assert.equal(data.people[0].source, "contacts");
  } finally {
    await s.close();
  }
});

// ---------------------------------------------------------------------------
// Personal accounts
// ---------------------------------------------------------------------------

test("personal accounts skip free/busy and business-only meeting options", async () => {
  const s = await connect({
    env: { OUTLOOK_ACCESS: "full", OUTLOOK_TENANT_ID: "consumers" },
    routes: {
      "GET /me": { displayName: "Leo", userPrincipalName: "someone@outlook.com" },
      "POST /me/calendar/events": (req) => ({ id: "EV3", subject: req.body.subject, start: req.body.start, end: req.body.end }),
    },
  });
  try {
    const names = (await s.client.listTools()).tools.map((t) => t.name);
    assert.ok(!names.includes("get_free_busy"));
    assert.match(s.client.getInstructions(), /personal Outlook\.com/);

    const profile = await s.call("get_profile");
    assert.equal(s.calls[0].query.$select, "displayName,mail,userPrincipalName");
    assert.equal(profile.data.email, "someone@outlook.com");
    assert.match(profile.data.accountType, /personal/);

    const { data } = await s.call("create_event", { subject: "Call", start: "2026-11-05T10:00", onlineMeeting: true });
    const body = s.calls[1].body;
    assert.equal(body.isOnlineMeeting, true);
    assert.equal(body.onlineMeetingProvider, undefined);
    assert.match(data.note, /did not add an online meeting link/);
  } finally {
    await s.close();
  }
});
