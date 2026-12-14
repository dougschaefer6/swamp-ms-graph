import { z } from "npm:zod@4.3.6";
import {
  type CalendarEvent,
  type DataHandle,
  deltaStateSchema,
  GRAPH_BASE,
  graphList,
  graphRequest,
  mapEvent,
  type MethodContext,
  MsGraphGlobalArgsSchema,
  runDelta,
  slugify,
} from "./_client.ts";

/** A normalized meeting, the {@link CalendarEvent} shape from `mapEvent`. */
const MeetingSchema = z.object({
  subject: z.string(),
  start: z.string(),
  end: z.string(),
  isAllDay: z.boolean(),
  organizer: z.object({ name: z.string(), email: z.string() }),
  attendees: z.array(
    z.object({ name: z.string(), email: z.string(), type: z.string() }),
  ),
  attendeeCount: z.number(),
});

/**
 * Parse a Graph event dateTime that was requested in UTC (`Prefer:
 * outlook.timezone="UTC"`). Graph returns it without an offset, e.g.
 * `2026-01-05T15:00:00.0000000`; `new Date()` would read that in the host's
 * local zone, so the offset is made explicit here. Graph's seven fractional
 * digits are cut to milliseconds. Returns NaN for an empty or unparseable value.
 *
 * @param dateTime - an event's start.dateTime or end.dateTime
 */
export function graphUtcMs(dateTime: string): number {
  if (!dateTime) return NaN;
  const m =
    /^(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2})?)(\.\d+)?(Z|[+-]\d{2}:?\d{2})?$/
      .exec(dateTime.trim());
  if (!m) return NaN;
  const frac = m[2] ? m[2].slice(0, 4) : "";
  return Date.parse(`${m[1]}${frac}${m[3] ?? "Z"}`);
}

/**
 * A meeting read in UTC, with start and end rewritten as ISO-8601 UTC
 * instants (`...Z`) so the stored times carry their zone. Returns null when
 * either time cannot be parsed.
 */
function utcMeeting(
  ev: unknown,
): { meeting: CalendarEvent; startMs: number; endMs: number } | null {
  const meeting = mapEvent(ev);
  const startMs = graphUtcMs(meeting.start);
  const endMs = graphUtcMs(meeting.end);
  if (Number.isNaN(startMs) || Number.isNaN(endMs)) return null;
  return {
    meeting: {
      ...meeting,
      start: new Date(startMs).toISOString(),
      end: new Date(endMs).toISOString(),
    },
    startMs,
    endMs,
  };
}

/**
 * Prefer header for the "now"-relative methods: event times come back in UTC
 * so they can be compared with the clock without knowing the host's zone or
 * converting a Windows zone name such as "Eastern Standard Time".
 */
const PREFER_UTC = 'outlook.timezone="UTC"';

/**
 * True when a stored calendarView deltaLink path reads the same mailbox the
 * method was asked for. The mailbox segment is compared percent-decoded and
 * case-insensitively, so a deltaLink issued for mailbox B is rejected when the
 * caller passes roomEmail A rather than read B's calendar into A's record.
 */
function calendarDeltaPathMatches(pathname: string, mailbox: string): boolean {
  const m = /^\/v1\.0\/users\/([^/]+)\/calendarView\/delta$/i.exec(pathname);
  if (!m) return false;
  let segment: string;
  try {
    segment = decodeURIComponent(m[1]);
  } catch {
    return false;
  }
  return segment.toLowerCase() === mailbox.toLowerCase();
}

/** A changed event in a calendarView delta round: a meeting plus its id. */
const EventDeltaItemSchema = MeetingSchema.extend({
  id: z.string(),
  isCancelled: z.boolean(),
});

/**
 * `@dougschaefer/ms-graph-calendar` model — wraps Microsoft Graph v1.0 calendar
 * endpoints to read room and user mailbox schedules.
 *
 * This is the calendar member of the broad `@dougschaefer/ms-graph-*` family. It
 * powers a meeting-room agent: the agent calls
 * `getCurrentMeeting` or `getNextMeeting` on a room mailbox to learn what meeting
 * is in progress (or coming up), who is on the invite, and what the subject is —
 * so the room can prepare ahead of time (load the right AV scene, surface context,
 * greet attendees by name). `listEventsDelta` tracks a mailbox's calendarView
 * window with Graph delta queries, returning only events added, changed or
 * removed since the previous run.
 *
 * Authentication uses the shared app-only client-credentials client from
 * `_client.ts` against the configured Entra app vault. The required application
 * permission is `Calendars.Read` (admin consent required):
 *
 *   client_id:     ${{ vault.get(<vault>, client_id) }}
 *   client_secret: ${{ vault.get(<vault>, client_secret) }}
 *   tenant_id:     ${{ vault.get(<vault>, tenant_id) }}
 */
export const model = {
  type: "@dougschaefer/ms-graph-calendar",
  version: "2026.12.14.2",
  globalArguments: MsGraphGlobalArgsSchema,
  upgrades: [
    {
      toVersion: "2026.12.14.1",
      description:
        "globalArguments unchanged. Instance names keep the mailbox domain: '@' becomes '-at-' (conf-b@contoso.com now writes conf-b-at-contoso-com, not conf-b), so mailboxes in different domains no longer share an instance; slugs over 48 characters end in a short hash. Records under the old local-part-only names are not migrated; re-run to repopulate. listEventsDelta binds a stored deltaLink to roomEmail; a delta record under the old name must be restarted without a deltaLink.",
      upgradeAttributes: (old: Record<string, unknown>) => old,
    },
    {
      toVersion: "2026.12.14.2",
      description:
        "License metadata only. No change to globalArguments, methods or resource data.",
      upgradeAttributes: (old: Record<string, unknown>) => old,
    },
  ],
  resources: {
    calendarView: {
      description:
        "Ordered list of meetings for a mailbox within a time window (from /users/{mailbox}/calendarView). Normalized to {subject, start, end, organizer, attendees, attendeeCount}.",
      schema: z.object({
        mailbox: z.string(),
        start: z.string(),
        end: z.string(),
        meetings: z.array(MeetingSchema),
        count: z.number(),
        capturedAt: z.iso.datetime(),
      }),
      lifetime: "5m",
      garbageCollection: 20,
    },
    event: {
      description:
        "A single calendar event fetched by id from /users/{mailbox}/events/{id}, normalized to the standard meeting shape.",
      schema: z.object({
        mailbox: z.string(),
        id: z.string(),
        meeting: MeetingSchema.nullable(),
        capturedAt: z.iso.datetime(),
      }),
      lifetime: "5m",
      garbageCollection: 20,
    },
    currentMeeting: {
      description:
        "The meeting in progress right now for the mailbox, or null if none. Derived from a narrow calendarView window centered on the current time. A meeting-room agent's primary calendar signal.",
      schema: z.object({
        mailbox: z.string(),
        found: z.boolean(),
        meeting: MeetingSchema.nullable(),
        capturedAt: z.iso.datetime(),
      }),
      lifetime: "2m",
      garbageCollection: 30,
    },
    nextMeeting: {
      description:
        "The next upcoming meeting for the mailbox (the first meeting starting after now). Null if nothing is on the calendar in the look-ahead window. Used by a meeting-room agent to prepare the room ahead of time.",
      schema: z.object({
        mailbox: z.string(),
        found: z.boolean(),
        meeting: MeetingSchema.nullable(),
        minutesUntilStart: z.number(),
        capturedAt: z.iso.datetime(),
      }),
      lifetime: "2m",
      garbageCollection: 30,
    },
    delta: {
      description:
        "One delta round over /users/{mailbox}/calendarView/delta: changed events (normalized, with id and isCancelled), removed event ids, and the deltaLink that starts the next round.",
      schema: deltaStateSchema(EventDeltaItemSchema),
      lifetime: "infinite",
      garbageCollection: 20,
    },
  },
  methods: {
    listEvents: {
      description:
        "GET /users/{roomEmail}/calendarView — return all meetings for a room or user mailbox within a caller-supplied time window, ordered by start time. " +
        "Normalized output: {subject, start, end, organizer, attendees:[{name,email,type}], attendeeCount}. " +
        "The Prefer: outlook.timezone header ensures start/end are returned in the mailbox's local timezone (default: Eastern Standard Time). " +
        "Use this for bulk schedule inspection; use getCurrentMeeting / getNextMeeting for a meeting-room agent's hot path. (Permission: Calendars.Read)",
      arguments: z.object({
        roomEmail: z.string().describe(
          "Room or user mailbox address, e.g. conf-b@example.com",
        ),
        startDateTime: z.string().describe(
          "Window start in ISO-8601 format, e.g. 2026-06-29T00:00:00",
        ),
        endDateTime: z.string().describe(
          "Window end in ISO-8601 format, e.g. 2026-06-29T23:59:59",
        ),
        top: z.number().int().default(50).describe(
          "Max events per page (1-999). The method auto-follows @odata.nextLink.",
        ),
      }),
      execute: async (
        args: {
          roomEmail: string;
          startDateTime: string;
          endDateTime: string;
          top: number;
        },
        context: MethodContext,
      ): Promise<{ dataHandles: DataHandle[] }> => {
        context.logger.info(
          "calendarView for {room} [{start} -> {end}]",
          {
            room: args.roomEmail,
            start: args.startDateTime,
            end: args.endDateTime,
          },
        );
        const select =
          "subject,start,end,organizer,attendees,isAllDay,isCancelled";
        const url =
          `${GRAPH_BASE}/users/${
            encodeURIComponent(args.roomEmail)
          }/calendarView` +
          `?startDateTime=${encodeURIComponent(args.startDateTime)}` +
          `&endDateTime=${encodeURIComponent(args.endDateTime)}` +
          `&$select=${select}` +
          `&$orderby=start/dateTime` +
          `&$top=${Math.min(999, Math.max(1, args.top))}`;
        const prefer = `outlook.timezone="${context.globalArgs.timezone}"`;
        const raw =
          (await graphList(context.globalArgs, url, { prefer })).items;
        const meetings: CalendarEvent[] = [];
        for (const ev of raw) {
          const mapped = ev as Record<string, unknown>;
          if (!mapped.isCancelled) meetings.push(mapEvent(ev));
        }
        const instanceName = `${slugify(args.roomEmail)}-${
          args.startDateTime.slice(0, 10)
        }`;
        const handle = await context.writeResource(
          "calendarView",
          instanceName,
          {
            mailbox: args.roomEmail,
            start: args.startDateTime,
            end: args.endDateTime,
            meetings,
            count: meetings.length,
            capturedAt: new Date().toISOString(),
          },
        );
        context.logger.info("Found {n} meeting(s) for {room}", {
          n: meetings.length,
          room: args.roomEmail,
        });
        return { dataHandles: [handle] };
      },
    },

    getEvent: {
      description:
        "GET /users/{roomEmail}/events/{id} — fetch a single calendar event by its Graph event id, normalized to the standard meeting shape. (Permission: Calendars.Read)",
      arguments: z.object({
        roomEmail: z.string().describe(
          "Room or user mailbox address that owns the event, e.g. conf-b@example.com",
        ),
        eventId: z.string().describe("Graph event id"),
      }),
      execute: async (
        args: { roomEmail: string; eventId: string },
        context: MethodContext,
      ): Promise<{ dataHandles: DataHandle[] }> => {
        context.logger.info("getEvent {id} for {room}", {
          id: args.eventId,
          room: args.roomEmail,
        });
        const { data } = await graphRequest(
          context.globalArgs,
          "GET",
          `${GRAPH_BASE}/users/${encodeURIComponent(args.roomEmail)}/events/${
            encodeURIComponent(args.eventId)
          }`,
          { prefer: `outlook.timezone="${context.globalArgs.timezone}"` },
        );
        const handle = await context.writeResource(
          "event",
          `${slugify(args.roomEmail)}-${slugify(args.eventId)}`,
          {
            mailbox: args.roomEmail,
            id: args.eventId,
            meeting: data ? mapEvent(data) : null,
            capturedAt: new Date().toISOString(),
          },
        );
        return { dataHandles: [handle] };
      },
    },

    getCurrentMeeting: {
      description:
        "Convenience method: returns the meeting currently in progress for the room, or null if the room is free. " +
        "Queries calendarView with a narrow window around now and returns the first non-cancelled event whose start <= now < end. " +
        "This is a meeting-room agent's primary calendar signal: it tells the room what meeting is happening right now, who the attendees are, and what the subject is. Event times are requested and compared in UTC, so the host's timezone never shifts the answer; the stored start and end are UTC instants (ending in Z), not the configured timezone. (Permission: Calendars.Read)",
      arguments: z.object({
        roomEmail: z.string().describe(
          "Room mailbox address, e.g. conf-b@example.com",
        ),
      }),
      execute: async (
        args: { roomEmail: string },
        context: MethodContext,
      ): Promise<{ dataHandles: DataHandle[] }> => {
        const now = new Date();
        // Widen the window slightly so a meeting that just started (< 1 min ago)
        // is caught even if the clock skews a bit.
        const windowStart = new Date(now.getTime() - 2 * 60 * 1000);
        const windowEnd = new Date(now.getTime() + 1 * 60 * 1000);
        const fmt = (d: Date): string =>
          d.toISOString().replace(/\.\d{3}Z$/, "");
        context.logger.info("getCurrentMeeting for {room}", {
          room: args.roomEmail,
        });
        const { data } = await graphRequest(
          context.globalArgs,
          "GET",
          `${GRAPH_BASE}/users/${
            encodeURIComponent(args.roomEmail)
          }/calendarView` +
            `?startDateTime=${encodeURIComponent(fmt(windowStart))}` +
            `&endDateTime=${encodeURIComponent(fmt(windowEnd))}` +
            `&$select=subject,start,end,organizer,attendees,isAllDay,isCancelled` +
            `&$orderby=start/dateTime` +
            `&$top=10`,
          { prefer: PREFER_UTC },
        );
        const d = (data ?? {}) as Record<string, unknown>;
        const events = Array.isArray(d.value) ? d.value : [];
        const nowMs = now.getTime();
        let current: CalendarEvent | null = null;
        for (const ev of events) {
          const evObj = (ev ?? {}) as Record<string, unknown>;
          if (evObj.isCancelled) continue;
          const u = utcMeeting(ev);
          if (u && u.startMs <= nowMs && nowMs < u.endMs) {
            current = u.meeting;
            break;
          }
        }
        const handle = await context.writeResource(
          "currentMeeting",
          slugify(args.roomEmail),
          {
            mailbox: args.roomEmail,
            found: current !== null,
            meeting: current,
            capturedAt: now.toISOString(),
          },
        );
        if (current) {
          context.logger.info("Current meeting: {subject} ({n} attendee(s))", {
            subject: current.subject,
            n: current.attendeeCount,
          });
        } else {
          context.logger.info("Room is free (no current meeting)", {});
        }
        return { dataHandles: [handle] };
      },
    },

    getNextMeeting: {
      description:
        "Convenience method: returns the next upcoming meeting for the room — the first meeting that starts after now (within the look-ahead window). " +
        "Returns null if nothing is on the calendar. Also returns minutesUntilStart so a meeting-room agent can decide how early to prepare the room. " +
        "Pair with getCurrentMeeting: if the room is free, use getNextMeeting to know what to stage. Event times are requested and compared in UTC; the stored start and end are UTC instants (ending in Z). (Permission: Calendars.Read)",
      arguments: z.object({
        roomEmail: z.string().describe(
          "Room mailbox address, e.g. conf-b@example.com",
        ),
        lookAheadHours: z.number().default(8).describe(
          "How many hours ahead to search for the next meeting (default 8 — remainder of the workday)",
        ),
      }),
      execute: async (
        args: { roomEmail: string; lookAheadHours: number },
        context: MethodContext,
      ): Promise<{ dataHandles: DataHandle[] }> => {
        const now = new Date();
        const windowEnd = new Date(
          now.getTime() + args.lookAheadHours * 3600 * 1000,
        );
        const fmt = (d: Date): string =>
          d.toISOString().replace(/\.\d{3}Z$/, "");
        context.logger.info(
          "getNextMeeting for {room} (look-ahead {h}h)",
          { room: args.roomEmail, h: args.lookAheadHours },
        );
        const { data } = await graphRequest(
          context.globalArgs,
          "GET",
          `${GRAPH_BASE}/users/${
            encodeURIComponent(args.roomEmail)
          }/calendarView` +
            `?startDateTime=${encodeURIComponent(fmt(now))}` +
            `&endDateTime=${encodeURIComponent(fmt(windowEnd))}` +
            `&$select=subject,start,end,organizer,attendees,isAllDay,isCancelled` +
            `&$orderby=start/dateTime` +
            `&$top=10`,
          { prefer: PREFER_UTC },
        );
        const d = (data ?? {}) as Record<string, unknown>;
        const events = Array.isArray(d.value) ? d.value : [];
        const nowMs = now.getTime();
        let next: CalendarEvent | null = null;
        let minutesUntilStart = 0;
        for (const ev of events) {
          const evObj = (ev ?? {}) as Record<string, unknown>;
          if (evObj.isCancelled) continue;
          const u = utcMeeting(ev);
          if (u && u.startMs > nowMs) {
            next = u.meeting;
            minutesUntilStart = Math.round((u.startMs - nowMs) / 60000);
            break;
          }
        }
        const handle = await context.writeResource(
          "nextMeeting",
          slugify(args.roomEmail),
          {
            mailbox: args.roomEmail,
            found: next !== null,
            meeting: next,
            minutesUntilStart,
            capturedAt: now.toISOString(),
          },
        );
        if (next) {
          context.logger.info(
            "Next meeting: {subject} in {m} minute(s)",
            { subject: next.subject, m: minutesUntilStart },
          );
        } else {
          context.logger.info("No upcoming meetings in the next {h}h", {
            h: args.lookAheadHours,
          });
        }
        return { dataHandles: [handle] };
      },
    },

    listEventsDelta: {
      description:
        "GET /users/{roomEmail}/calendarView/delta — return only events added, changed or removed in a mailbox's calendarView window since the previous run. " +
        "The first round (no deltaLink) needs startDateTime and endDateTime; later rounds pass the deltaLink from the last run's delta resource, which carries the original window and mailbox. Graph returns the full event on each change, normalized here with id and isCancelled. " +
        "Removed events include ones deleted inside the window and ones that moved out of it; Graph does not distinguish them. An expired deltaLink (HTTP 410) falls back to a full resync of the window, which needs startDateTime and endDateTime. (Permission: Calendars.Read)",
      arguments: z.object({
        roomEmail: z.string().describe(
          "Room or user mailbox address, e.g. conf-b@example.com",
        ),
        startDateTime: z.string().optional().describe(
          "Window start, ISO-8601 (required without a deltaLink)",
        ),
        endDateTime: z.string().optional().describe(
          "Window end, ISO-8601 (required without a deltaLink)",
        ),
        deltaLink: z.string().optional().describe(
          "The @odata.deltaLink from the previous run",
        ),
        maxPageSize: z.number().int().min(1).max(1000).default(100).describe(
          "Prefer: odata.maxpagesize for each page; the method follows nextLink",
        ),
      }),
      execute: async (
        args: {
          roomEmail: string;
          startDateTime?: string;
          endDateTime?: string;
          deltaLink?: string;
          maxPageSize: number;
        },
        context: MethodContext,
      ): Promise<{ dataHandles: DataHandle[] }> => {
        context.logger.info(
          "calendarView delta round for {room} ({kind}; maxPageSize {cap})",
          {
            room: args.roomEmail,
            kind: args.deltaLink ? "incremental" : "full",
            cap: args.maxPageSize,
          },
        );
        const haveWindow = Boolean(args.startDateTime && args.endDateTime);
        if (!args.deltaLink && !haveWindow) {
          throw new Error(
            "listEventsDelta needs startDateTime and endDateTime for an initial round",
          );
        }
        const initialUrl = haveWindow
          ? `${GRAPH_BASE}/users/${
            encodeURIComponent(args.roomEmail)
          }/calendarView/delta` +
            `?startDateTime=${encodeURIComponent(args.startDateTime!)}` +
            `&endDateTime=${encodeURIComponent(args.endDateTime!)}`
          : "";
        const prefer = `outlook.timezone="${context.globalArgs.timezone}", ` +
          `odata.maxpagesize=${args.maxPageSize}`;
        const round = await runDelta(
          context.globalArgs,
          initialUrl,
          args.deltaLink,
          (path) => calendarDeltaPathMatches(path, args.roomEmail),
          { prefer, requireInitialForResync: !haveWindow },
        );
        const changed = round.changed.map((ev) => ({
          id: String(ev.id ?? ""),
          isCancelled: Boolean(ev.isCancelled),
          ...mapEvent(ev),
        }));
        context.logger.info(
          "calendarView delta for {room}: {changed} changed, {removed} removed{full}",
          {
            room: args.roomEmail,
            changed: changed.length,
            removed: round.removed.length,
            full: round.fullSync ? ` (full sync: ${round.resyncReason})` : "",
          },
        );
        const handle = await context.writeResource(
          "delta",
          `${slugify(args.roomEmail)}-delta`,
          {
            resource: `calendarView:${args.roomEmail}`,
            fullSync: round.fullSync,
            resyncReason: round.resyncReason,
            deltaLink: round.deltaLink,
            changedCount: changed.length,
            removedCount: round.removed.length,
            changed,
            removed: round.removed,
            syncedAt: new Date().toISOString(),
          },
        );
        return { dataHandles: [handle] };
      },
    },
  },
};
