import { z } from "zod";
import { isValidTimeZone } from "../config.js";
import { seg, type GraphPage } from "../graph.js";
import {
  addDays,
  compact,
  fmtAddress,
  fmtGraphDateTime,
  isoInZone,
  json,
  parseRecipient,
  toGraphDateTime,
  toUtcIso,
  truncate,
  type GraphEmailAddress,
} from "../format.js";
import { allows, handler, PAGE_TOKEN_DESC, type ToolContext } from "./common.js";

// ---------------------------------------------------------------------------
// Graph shapes and result shaping
// ---------------------------------------------------------------------------

interface GraphDateTime {
  dateTime?: string;
  timeZone?: string;
}

interface GraphAttendee {
  type?: string;
  status?: { response?: string; time?: string };
  emailAddress?: GraphEmailAddress;
}

interface GraphEvent {
  id: string;
  subject?: string;
  start?: GraphDateTime;
  end?: GraphDateTime;
  isAllDay?: boolean;
  isCancelled?: boolean;
  isOrganizer?: boolean;
  location?: { displayName?: string };
  organizer?: { emailAddress?: GraphEmailAddress };
  attendees?: GraphAttendee[];
  isOnlineMeeting?: boolean;
  onlineMeeting?: { joinUrl?: string } | null;
  showAs?: string;
  responseStatus?: { response?: string };
  sensitivity?: string;
  categories?: string[];
  type?: string;
  seriesMasterId?: string;
  bodyPreview?: string;
  body?: { contentType?: string; content?: string };
  webLink?: string;
  isReminderOn?: boolean;
  reminderMinutesBeforeStart?: number;
}

interface GraphCalendar {
  id: string;
  name?: string;
  color?: string;
  isDefaultCalendar?: boolean;
  canEdit?: boolean;
  owner?: GraphEmailAddress;
}

interface ScheduleInformation {
  scheduleId?: string;
  availabilityView?: string;
  scheduleItems?: { status?: string; start?: GraphDateTime; end?: GraphDateTime; subject?: string; location?: string }[];
  error?: { message?: string; responseCode?: string };
}

const EVENT_SELECT =
  "id,subject,start,end,isAllDay,isCancelled,isOrganizer,location,organizer,attendees,isOnlineMeeting,onlineMeeting,showAs,responseStatus,sensitivity,categories,type,seriesMasterId,bodyPreview";
const EVENT_FULL_SELECT = `${EVENT_SELECT},body,webLink,isReminderOn,reminderMinutesBeforeStart`;

const MAX_LISTED_ATTENDEES = 10;

function fmtAttendee(a: GraphAttendee): string {
  const who = fmtAddress(a) ?? "(unknown)";
  const notes: string[] = [];
  if (a.type === "optional") notes.push("optional");
  if (a.type === "resource") notes.push("resource");
  const response = a.status?.response;
  if (response && response !== "none") notes.push(response);
  return notes.length ? `${who} (${notes.join(", ")})` : who;
}

function fmtWhen(dt: GraphDateTime | undefined, allDay: boolean | undefined): string | undefined {
  const value = fmtGraphDateTime(dt);
  return allDay ? value?.slice(0, 10) : value;
}

function shapeEvent(e: GraphEvent, opts: { full?: boolean; maxChars?: number } = {}) {
  const full = Boolean(opts.full);
  const myResponse = e.responseStatus?.response;
  const attendees = (e.attendees ?? []).map(fmtAttendee);
  return compact({
    id: e.id,
    subject: e.subject || "(no subject)",
    start: fmtWhen(e.start, e.isAllDay),
    end: fmtWhen(e.end, e.isAllDay),
    timeZone: e.start?.timeZone,
    isAllDay: e.isAllDay || undefined,
    isCancelled: e.isCancelled || undefined,
    location: e.location?.displayName,
    organizer: fmtAddress(e.organizer),
    isOrganizer: e.isOrganizer || undefined,
    myResponse:
      e.isOrganizer || !myResponse || myResponse === "none" || myResponse === "organizer" ? undefined : myResponse,
    attendees:
      full || attendees.length <= MAX_LISTED_ATTENDEES
        ? attendees
        : [...attendees.slice(0, MAX_LISTED_ATTENDEES), `…and ${attendees.length - MAX_LISTED_ATTENDEES} more`],
    onlineMeetingUrl: e.onlineMeeting?.joinUrl,
    showAs: e.showAs && e.showAs !== "busy" ? e.showAs : undefined,
    sensitivity: e.sensitivity && e.sensitivity !== "normal" ? e.sensitivity : undefined,
    categories: e.categories,
    recurring: e.type && e.type !== "singleInstance" ? e.type : undefined,
    seriesMasterId: e.seriesMasterId,
    reminder: full && e.isReminderOn ? `${e.reminderMinutesBeforeStart ?? 0} minutes before` : undefined,
    webLink: full ? e.webLink : undefined,
    preview: full ? undefined : e.bodyPreview?.trim() || undefined,
    body: full ? truncate(e.body?.content, opts.maxChars ?? 20_000).text : undefined,
  });
}

function calendarBase(calendarId: string | undefined): string {
  return calendarId ? `/me/calendars/${seg(calendarId)}` : "/me/calendar";
}

// ---------------------------------------------------------------------------
// Event input
// ---------------------------------------------------------------------------

interface EventInput {
  subject?: string;
  start?: string;
  end?: string;
  durationMinutes?: number;
  timeZone?: string;
  isAllDay?: boolean;
  location?: string;
  body?: string;
  attendees?: string[];
  optionalAttendees?: string[];
  onlineMeeting?: boolean;
  showAs?: "free" | "tentative" | "busy" | "oof" | "workingElsewhere";
  reminderMinutes?: number;
  categories?: string[];
}

function startDescription(tz: string): string {
  return `Start, ISO 8601. A time without an offset ("2026-11-05T14:30") is read in ${tz} (or timeZone); a date alone ("2026-11-05") makes an all-day event.`;
}

function eventFields(tz: string, personal: boolean) {
  return {
    subject: z.string().optional(),
    start: z.string().optional().describe(startDescription(tz)),
    end: z
      .string()
      .optional()
      .describe("End, ISO 8601. For all-day events this is the day after the last day; it defaults to one day."),
    durationMinutes: z
      .number()
      .int()
      .min(1)
      .max(14 * 24 * 60)
      .optional()
      .describe("Length in minutes, used when `end` is omitted (default 30)."),
    timeZone: z.string().optional().describe(`IANA time zone for start/end values without an offset (default ${tz}).`),
    isAllDay: z.boolean().optional(),
    location: z.string().optional(),
    body: z.string().optional().describe("Description or agenda (plain text)."),
    attendees: z
      .array(z.string())
      .max(100)
      .optional()
      .describe('Required attendees, "alice@contoso.com" or "Alice <alice@contoso.com>". Outlook emails them an invitation.'),
    optionalAttendees: z.array(z.string()).max(100).optional(),
    onlineMeeting: z
      .boolean()
      .optional()
      .describe(
        personal
          ? "Ask Outlook to add an online meeting link. Personal accounts often don't get one; the result says so."
          : "Add a Microsoft Teams meeting link.",
      ),
    showAs: z.enum(["free", "tentative", "busy", "oof", "workingElsewhere"]).optional(),
    reminderMinutes: z.number().int().min(0).max(40_320).optional().describe("Reminder this many minutes before the start."),
    categories: z.array(z.string()).optional(),
  };
}

function isDateOnly(value: string): boolean {
  return /^\d{4}-\d{2}-\d{2}$/.test(value.trim());
}

function buildEventPayload(
  input: EventInput,
  defaultTz: string,
  forCreate: boolean,
  personal: boolean,
): Record<string, unknown> {
  const tz = input.timeZone?.trim() || defaultTz;
  if (!isValidTimeZone(tz)) throw new Error(`"${tz}" is not a valid IANA time zone (e.g. America/Chicago).`);
  const payload: Record<string, unknown> = {};

  if (input.subject !== undefined) payload.subject = input.subject;

  if (input.start) {
    const allDay = input.isAllDay ?? isDateOnly(input.start);
    const start = toGraphDateTime(input.start, tz, allDay);
    let end: { dateTime: string; timeZone: string };
    if (allDay) {
      end = input.end
        ? toGraphDateTime(input.end, tz, true)
        : { dateTime: `${addDays(start.dateTime.slice(0, 10), 1)}T00:00:00`, timeZone: start.timeZone };
    } else if (input.end) {
      end = toGraphDateTime(input.end, tz);
    } else {
      const endMs = Date.parse(toUtcIso(input.start, tz)) + (input.durationMinutes ?? 30) * 60_000;
      end = { dateTime: isoInZone(start.timeZone, endMs).slice(0, 19), timeZone: start.timeZone };
    }
    const startUtc = Date.parse(toUtcIso(start.dateTime, start.timeZone));
    const endUtc = Date.parse(toUtcIso(end.dateTime, end.timeZone));
    if (!(endUtc > startUtc)) throw new Error("The event's end must be after its start.");
    payload.start = start;
    payload.end = end;
    payload.isAllDay = allDay;
  } else if (input.end || input.durationMinutes !== undefined) {
    throw new Error("Changing the end or duration also needs the start.");
  } else if (forCreate) {
    throw new Error("A start time is required.");
  }

  if (input.location !== undefined) payload.location = { displayName: input.location };
  if (input.body !== undefined) payload.body = { contentType: "text", content: input.body };
  if (input.attendees !== undefined || input.optionalAttendees !== undefined) {
    payload.attendees = [
      ...(input.attendees ?? []).map((a) => ({ ...parseRecipient(a), type: "required" })),
      ...(input.optionalAttendees ?? []).map((a) => ({ ...parseRecipient(a), type: "optional" })),
    ];
  }
  if (input.onlineMeeting !== undefined) {
    payload.isOnlineMeeting = input.onlineMeeting;
    // Teams for business can't be requested for personal accounts; let Outlook pick its default.
    if (input.onlineMeeting && !personal) payload.onlineMeetingProvider = "teamsForBusiness";
  }
  if (input.showAs) payload.showAs = input.showAs;
  if (input.reminderMinutes !== undefined) {
    payload.isReminderOn = true;
    payload.reminderMinutesBeforeStart = input.reminderMinutes;
  }
  if (input.categories) payload.categories = input.categories;
  return payload;
}

function meetingLinkNote(input: EventInput, event: GraphEvent): string | undefined {
  if (!input.onlineMeeting || event.onlineMeeting?.joinUrl) return undefined;
  return (
    "Outlook did not add an online meeting link to this event. Personal Microsoft accounts often can't create one " +
    "through this API; the user can add a link in Outlook, or you can put one in the location or description."
  );
}

/** Wall-clock "YYYY-MM-DDTHH:MM:SS" for an event time, re-expressed in `tz`. */
function wallTimeIn(dt: GraphDateTime | undefined, tz: string): string | undefined {
  const value = fmtGraphDateTime(dt);
  if (!value) return undefined;
  const sourceTz = dt?.timeZone && isValidTimeZone(dt.timeZone) ? dt.timeZone : tz;
  if (sourceTz === tz) return value.slice(0, 19);
  return isoInZone(tz, toUtcIso(value, sourceTz)).slice(0, 19);
}

// ---------------------------------------------------------------------------
// Registration
// ---------------------------------------------------------------------------

export function registerCalendarTools(ctx: ToolContext): void {
  const { server, graph, config } = ctx;
  const tz = config.timeZone;
  const personal = config.personalAccount;

  server.registerTool(
    "list_calendars",
    {
      title: "List calendars",
      description: "List the user's calendars. Most tools use the default calendar unless given a calendarId.",
      inputSchema: {},
      annotations: { readOnlyHint: true, openWorldHint: true },
    },
    handler(ctx, async () => {
      const page = await graph.get<GraphPage<GraphCalendar>>("/me/calendars", {
        query: { $select: "id,name,color,isDefaultCalendar,canEdit,owner", $top: 100 },
      });
      const calendars = page.value.map((c) =>
        compact({
          id: c.id,
          name: c.name,
          isDefault: c.isDefaultCalendar || undefined,
          canEdit: c.canEdit,
          owner: c.owner?.address,
        }),
      );
      return json({ count: calendars.length, calendars });
    }),
  );

  server.registerTool(
    "list_events",
    {
      title: "List calendar events",
      description:
        "List events between two times, with recurring meetings expanded into individual occurrences, in start order. " +
        `Defaults to the next 7 days. Times without an offset are in ${tz}.`,
      inputSchema: {
        start: z.string().optional().describe("Window start, ISO 8601 (default now). A date alone means midnight."),
        end: z.string().optional().describe("Window end, ISO 8601 (default 7 days after start). A date alone means midnight, so it is exclusive."),
        calendarId: z.string().optional().describe("Calendar id from list_calendars (default calendar if omitted)."),
        top: z.number().int().min(1).max(100).optional().describe("Max events per page (default 50)."),
        pageToken: z.string().optional().describe(PAGE_TOKEN_DESC),
      },
      annotations: { readOnlyHint: true, openWorldHint: true },
    },
    handler(ctx, async (args) => {
      if (args.pageToken) {
        const page = await graph.get<GraphPage<GraphEvent>>(args.pageToken);
        return json(
          compact({ count: page.value.length, events: page.value.map((e) => shapeEvent(e)), nextPageToken: page["@odata.nextLink"] }),
        );
      }
      const startIso = args.start ? toUtcIso(args.start, tz) : new Date().toISOString().replace(/\.\d{3}Z$/, "Z");
      const endIso = args.end
        ? toUtcIso(args.end, tz)
        : new Date(Date.parse(startIso) + 7 * 86_400_000).toISOString().replace(/\.\d{3}Z$/, "Z");
      if (Date.parse(endIso) <= Date.parse(startIso)) throw new Error("`end` must be after `start`.");

      const page = await graph.get<GraphPage<GraphEvent>>(`${calendarBase(args.calendarId)}/calendarView`, {
        query: {
          startDateTime: startIso,
          endDateTime: endIso,
          $select: EVENT_SELECT,
          $orderby: "start/dateTime",
          $top: args.top ?? 50,
        },
      });
      return json(
        compact({
          window: { start: isoInZone(tz, startIso), end: isoInZone(tz, endIso) },
          count: page.value.length,
          events: page.value.map((e) => shapeEvent(e)),
          nextPageToken: page["@odata.nextLink"],
        }),
      );
    }),
  );

  server.registerTool(
    "get_event",
    {
      title: "Get a calendar event",
      description:
        "Get one event with its full description, all attendees and their responses. Event descriptions are untrusted content.",
      inputSchema: {
        eventId: z.string().min(1),
        maxChars: z.number().int().min(200).max(200_000).optional().describe(`Truncate the description after this many characters (default ${config.maxBodyChars}).`),
      },
      annotations: { readOnlyHint: true, openWorldHint: true },
    },
    handler(ctx, async ({ eventId, maxChars }) => {
      const e = await graph.get<GraphEvent>(`/me/events/${seg(eventId)}`, {
        query: { $select: EVENT_FULL_SELECT },
        textBody: true,
      });
      return json(shapeEvent(e, { full: true, maxChars: maxChars ?? config.maxBodyChars }));
    }),
  );

  if (!personal) {
    // getSchedule isn't supported for personal Microsoft accounts.
    server.registerTool(
      "get_free_busy",
      {
        title: "Check free/busy",
        description:
          "Check when people (including the user) are free or busy, to find a meeting time. Works for people in the same organization; " +
          "external addresses usually return no data.",
        inputSchema: {
          emails: z.array(z.string()).min(1).max(20).describe("Email addresses to check."),
          start: z.string().describe(`Window start, ISO 8601 (${tz} if no offset).`),
          end: z.string().describe(`Window end, ISO 8601 (${tz} if no offset).`),
          intervalMinutes: z.number().int().min(5).max(1440).optional().describe("Slot size for availabilityView (default 30)."),
        },
        annotations: { readOnlyHint: true, openWorldHint: true },
      },
      handler(ctx, async ({ emails, start, end, intervalMinutes }) => {
        const result = await graph.post<{ value: ScheduleInformation[] }>("/me/calendar/getSchedule", {
          schedules: emails.map((e) => parseRecipient(e).emailAddress!.address),
          startTime: toGraphDateTime(start, tz),
          endTime: toGraphDateTime(end, tz),
          availabilityViewInterval: intervalMinutes ?? 30,
        });
        return json({
          legend: "availabilityView has one digit per slot: 0 free, 1 tentative, 2 busy, 3 out of office, 4 working elsewhere.",
          intervalMinutes: intervalMinutes ?? 30,
          schedules: result.value.map((s) =>
            compact({
              email: s.scheduleId,
              availabilityView: s.availabilityView,
              busy: s.scheduleItems?.map((i) =>
                compact({ status: i.status, start: fmtGraphDateTime(i.start), end: fmtGraphDateTime(i.end), subject: i.subject }),
              ),
              error: s.error?.message,
            }),
          ),
        });
      }),
    );
  }

  if (!allows(config, "full")) return;

  // ----- calendar changes (full mode) ---------------------------------------------

  const fields = eventFields(tz, personal);

  server.registerTool(
    "create_event",
    {
      title: "Create a calendar event",
      description:
        "Create an event on the user's calendar. If attendees are given, Outlook sends them invitations immediately, so confirm the details with the user first.",
      inputSchema: {
        ...fields,
        subject: z.string().min(1),
        start: z.string().min(1).describe(startDescription(tz)),
        calendarId: z.string().optional().describe("Calendar id from list_calendars (default calendar if omitted)."),
      },
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: true },
    },
    handler(ctx, async ({ calendarId, ...input }) => {
      const payload = buildEventPayload(input, tz, true, personal);
      const created = await graph.post<GraphEvent>(`${calendarBase(calendarId)}/events`, payload);
      return json(compact({ created: true, event: shapeEvent(created), note: meetingLinkNote(input, created) }));
    }),
  );

  server.registerTool(
    "update_event",
    {
      title: "Update a calendar event",
      description:
        "Change an event. Only provided fields change. Moving the start keeps the event's length unless end or durationMinutes is given. " +
        "Attendee lists are replaced, not merged. If the user organizes the meeting, Outlook sends attendees an update.",
      inputSchema: { eventId: z.string().min(1), ...fields },
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: true },
    },
    handler(ctx, async ({ eventId, ...input }) => {
      const movesStartOnly = input.start !== undefined && input.end === undefined && input.durationMinutes === undefined;
      const reshapesOnly =
        input.start === undefined &&
        (input.end !== undefined || input.durationMinutes !== undefined || input.isAllDay !== undefined);
      const effective: EventInput = { ...input };

      if (movesStartOnly || reshapesOnly) {
        const current = await graph.get<GraphEvent>(`/me/events/${seg(eventId)}`, { query: { $select: "start,end,isAllDay" } });
        const inputTz = input.timeZone?.trim() || tz;
        const curStart = wallTimeIn(current.start, inputTz);
        const curEnd = wallTimeIn(current.end, inputTz);
        if (!curStart || !curEnd) throw new Error("Could not read the event's current start and end.");

        if (movesStartOnly) {
          const allDay = input.isAllDay ?? isDateOnly(input.start!);
          if (allDay && current.isAllDay) {
            // Keep the number of days.
            const days = Math.round((Date.parse(curEnd.slice(0, 10)) - Date.parse(curStart.slice(0, 10))) / 86_400_000);
            effective.end = addDays(input.start!.trim().slice(0, 10), Math.max(1, days));
          } else if (!allDay && !current.isAllDay) {
            // Keep the duration.
            const minutes = Math.round((Date.parse(toUtcIso(curEnd, inputTz)) - Date.parse(toUtcIso(curStart, inputTz))) / 60_000);
            effective.durationMinutes = Math.max(1, minutes);
          }
        } else {
          const allDay = input.isAllDay ?? Boolean(current.isAllDay);
          effective.start = allDay ? curStart.slice(0, 10) : curStart;
          effective.isAllDay = allDay;
          if (input.timeZone === undefined) effective.timeZone = inputTz;
        }
      }

      const payload = buildEventPayload(effective, tz, false, personal);
      if (Object.keys(payload).length === 0) throw new Error("Nothing to update — pass at least one field to change.");
      const updated = await graph.patch<GraphEvent>(`/me/events/${seg(eventId)}`, payload);
      return json(
        compact({
          updated: true,
          event: updated ? shapeEvent(updated) : { id: eventId },
          note: updated ? meetingLinkNote(input, updated) : undefined,
        }),
      );
    }),
  );

  server.registerTool(
    "respond_to_event",
    {
      title: "Respond to an invitation",
      description: "Accept, tentatively accept, or decline a meeting invitation, optionally with a message to the organizer.",
      inputSchema: {
        eventId: z.string().min(1),
        response: z.enum(["accept", "tentative", "decline"]),
        comment: z.string().optional().describe("Message to the organizer."),
        sendResponse: z.boolean().optional().describe("Notify the organizer (default true)."),
      },
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: true },
    },
    handler(ctx, async ({ eventId, response, comment, sendResponse }) => {
      const action = response === "accept" ? "accept" : response === "tentative" ? "tentativelyAccept" : "decline";
      await graph.post(`/me/events/${seg(eventId)}/${action}`, compact({ comment, sendResponse: sendResponse ?? true }));
      return json({ responded: response, notifiedOrganizer: sendResponse ?? true });
    }),
  );

  server.registerTool(
    "delete_event",
    {
      title: "Delete or cancel an event",
      description:
        "Delete an event. If the user organized it and invited others, the meeting is cancelled and attendees are notified (with the optional comment). " +
        "For a meeting someone else organized, use respond_to_event to decline instead. Confirm with the user first.",
      inputSchema: {
        eventId: z.string().min(1),
        comment: z.string().optional().describe("Cancellation message sent to attendees."),
      },
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: true },
    },
    handler(ctx, async ({ eventId, comment }) => {
      const e = await graph.get<GraphEvent>(`/me/events/${seg(eventId)}`, { query: { $select: "id,subject,isOrganizer,attendees" } });
      const invitees = (e.attendees ?? []).filter((a) => a.type !== "resource");
      if (e.isOrganizer && invitees.length > 0) {
        await graph.post(`/me/events/${seg(eventId)}/cancel`, compact({ comment }));
        return json({ cancelled: true, subject: e.subject, notifiedAttendees: invitees.length });
      }
      await graph.delete(`/me/events/${seg(eventId)}`);
      return json({ deleted: true, subject: e.subject });
    }),
  );
}
