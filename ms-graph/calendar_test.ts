import { assert, assertEquals, assertRejects } from "jsr:@std/assert@1.0.13";
import { graphUtcMs, model } from "./calendar.ts";
import { retryPolicy } from "./_client.ts";

// Transient-error retries are covered in _client_test.ts; here a 5xx or 429
// fixture must surface on the first response.
retryPolicy.maxRetries = 0;

const GLOBAL_ARGS = {
  clientId: "client",
  clientSecret: "secret",
  tenantId: "tenant",
  timezone: "UTC",
  timeoutMs: 5000,
};

interface Call {
  method: string;
  url: string;
  headers: Record<string, string>;
  body: unknown;
}

/**
 * Replace fetch with a router. Token requests get a canned token; every Graph
 * request is recorded and answered by `respond`. Returns the recorded calls and
 * a restore function.
 */
function mockGraph(
  respond: (call: Call) => { status: number; body?: unknown },
): { calls: Call[]; restore: () => void } {
  const original = globalThis.fetch;
  const calls: Call[] = [];
  globalThis.fetch = ((input: string | URL | Request, init?: RequestInit) => {
    const url = String(input instanceof Request ? input.url : input);
    if (url.startsWith("https://login.microsoftonline.com/")) {
      return Promise.resolve(
        new Response(JSON.stringify({ access_token: "tok", expires_in: 3600 })),
      );
    }
    const call: Call = {
      method: init?.method ?? "GET",
      url,
      headers: (init?.headers ?? {}) as Record<string, string>,
      body: init?.body ? JSON.parse(String(init.body)) : undefined,
    };
    calls.push(call);
    const r = respond(call);
    return Promise.resolve(
      new Response(r.body === undefined ? null : JSON.stringify(r.body), {
        status: r.status,
      }),
    );
  }) as typeof fetch;
  return { calls, restore: () => (globalThis.fetch = original) };
}

function makeContext() {
  const written: Array<
    { spec: string; name: string; data: Record<string, unknown> }
  > = [];
  return {
    written,
    context: {
      globalArgs: GLOBAL_ARGS,
      logger: { info: () => {}, warning: () => {} },
      writeResource: (
        spec: string,
        name: string,
        data: Record<string, unknown>,
      ) => {
        written.push({ spec, name, data });
        return Promise.resolve({ specName: spec, name });
      },
    },
  };
}

const BASE = "https://graph.microsoft.com/v1.0";
const MAILBOX = "conf-b@example.com";
const SELECT = "subject,start,end,organizer,attendees,isAllDay,isCancelled";

/** A raw Graph event with one attendee. */
function rawEvent(
  subject: string,
  start: string,
  end: string,
  extra: Record<string, unknown> = {},
): Record<string, unknown> {
  return {
    subject,
    start: { dateTime: start, timeZone: "UTC" },
    end: { dateTime: end, timeZone: "UTC" },
    isAllDay: false,
    organizer: {
      emailAddress: { name: "Alice Example", address: "alice@example.com" },
    },
    attendees: [{
      type: "required",
      emailAddress: { name: "Bob Example", address: "bob@example.com" },
    }],
    ...extra,
  };
}

const listEvents = model.methods.listEvents.execute;
const getEvent = model.methods.getEvent.execute;
const getCurrentMeeting = model.methods.getCurrentMeeting.execute;
const getNextMeeting = model.methods.getNextMeeting.execute;
const listEventsDelta = model.methods.listEventsDelta.execute;

Deno.test("listEvents: calendarView request carries window, $select, $orderby, $top and Prefer", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [
        rawEvent("Standup", "2026-06-29T09:00:00", "2026-06-29T09:15:00"),
        rawEvent("Cancelled", "2026-06-29T10:00:00", "2026-06-29T11:00:00", {
          isCancelled: true,
        }),
      ],
    },
  }));
  const { context, written } = makeContext();
  try {
    await listEvents({
      roomEmail: MAILBOX,
      startDateTime: "2026-06-29T00:00:00",
      endDateTime: "2026-06-29T23:59:59",
      top: 5000,
    }, context);
    assertEquals(m.calls.length, 1);
    const u = new URL(m.calls[0].url);
    assertEquals(u.pathname, "/v1.0/users/conf-b%40example.com/calendarView");
    assertEquals(u.searchParams.get("startDateTime"), "2026-06-29T00:00:00");
    assertEquals(u.searchParams.get("endDateTime"), "2026-06-29T23:59:59");
    assertEquals(u.searchParams.get("$select"), SELECT);
    assertEquals(u.searchParams.get("$orderby"), "start/dateTime");
    assertEquals(u.searchParams.get("$top"), "999");
    assertEquals(m.calls[0].headers.Prefer, 'outlook.timezone="UTC"');
    assertEquals(written[0].spec, "calendarView");
    assertEquals(written[0].name, "conf-b-at-example-com-2026-06-29");
    const d = written[0].data;
    assertEquals(d.count, 1);
    assertEquals(d.meetings, [{
      subject: "Standup",
      start: "2026-06-29T09:00:00",
      end: "2026-06-29T09:15:00",
      isAllDay: false,
      organizer: { name: "Alice Example", email: "alice@example.com" },
      attendees: [{
        name: "Bob Example",
        email: "bob@example.com",
        type: "required",
      }],
      attendeeCount: 1,
    }]);
    model.resources.calendarView.schema.strict().parse(d);
  } finally {
    m.restore();
  }
});

Deno.test("listEvents: a 403 surfaces and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 403,
    body: { error: { message: "Missing Calendars.Read" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () =>
        listEvents({
          roomEmail: MAILBOX,
          startDateTime: "2026-06-29T00:00:00",
          endDateTime: "2026-06-29T23:59:59",
          top: 50,
        }, context),
      Error,
      "HTTP 403: Missing Calendars.Read",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("getEvent: GETs /users/{mailbox}/events/{id} and writes the normalized meeting", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: rawEvent("Review", "2026-06-29T13:00:00", "2026-06-29T14:00:00"),
  }));
  const { context, written } = makeContext();
  try {
    await getEvent({ roomEmail: MAILBOX, eventId: "AAMk=" }, context);
    assertEquals(
      m.calls[0].url,
      `${BASE}/users/conf-b%40example.com/events/AAMk%3D`,
    );
    assertEquals(m.calls[0].headers.Prefer, 'outlook.timezone="UTC"');
    assertEquals(written[0].spec, "event");
    assertEquals(written[0].name, "conf-b-at-example-com-AAMk");
    const d = written[0].data;
    assertEquals(d.id, "AAMk=");
    assertEquals((d.meeting as Record<string, unknown>).subject, "Review");
    model.resources.event.schema.strict().parse(d);
  } finally {
    m.restore();
  }
});

Deno.test("getEvent: a 404 surfaces and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 404,
    body: { error: { message: "The specified object was not found" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => getEvent({ roomEmail: MAILBOX, eventId: "x" }, context),
      Error,
      "HTTP 404",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

const iso = (offsetMin: number) =>
  new Date(Date.now() + offsetMin * 60000).toISOString();

Deno.test("getCurrentMeeting: picks the non-cancelled event spanning now", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [
        rawEvent("Cancelled", iso(-10), iso(20), { isCancelled: true }),
        rawEvent("Ended", iso(-60), iso(-5)),
        rawEvent("Live", iso(-10), iso(20)),
      ],
    },
  }));
  const { context, written } = makeContext();
  try {
    await getCurrentMeeting({ roomEmail: MAILBOX }, context);
    const u = new URL(m.calls[0].url);
    assertEquals(u.pathname, "/v1.0/users/conf-b%40example.com/calendarView");
    assertEquals(u.searchParams.get("$select"), SELECT);
    assertEquals(u.searchParams.get("$top"), "10");
    // The window is about now-2m .. now+1m, sent without milliseconds or Z.
    const start = Date.parse(u.searchParams.get("startDateTime")! + "Z");
    const end = Date.parse(u.searchParams.get("endDateTime")! + "Z");
    assertEquals(Math.round((end - start) / 60000), 3);
    assertEquals(m.calls[0].headers.Prefer, 'outlook.timezone="UTC"');
    assertEquals(written[0].spec, "currentMeeting");
    assertEquals(written[0].name, "conf-b-at-example-com");
    const d = written[0].data;
    assertEquals(d.found, true);
    assertEquals((d.meeting as Record<string, unknown>).subject, "Live");
    model.resources.currentMeeting.schema.strict().parse(d);
  } finally {
    m.restore();
  }
});

Deno.test("getCurrentMeeting: a free room writes found=false and a null meeting", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: { value: [rawEvent("Later", iso(30), iso(60))] },
  }));
  const { context, written } = makeContext();
  try {
    await getCurrentMeeting({ roomEmail: MAILBOX }, context);
    assertEquals(written[0].data.found, false);
    assertEquals(written[0].data.meeting, null);
    model.resources.currentMeeting.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

Deno.test("getCurrentMeeting: a Graph error surfaces and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 403,
    body: { error: { message: "denied" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => getCurrentMeeting({ roomEmail: MAILBOX }, context),
      Error,
      "HTTP 403: denied",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("getNextMeeting: first future non-cancelled meeting with minutesUntilStart", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [
        rawEvent("Now", iso(-5), iso(25)),
        rawEvent("Cancelled", iso(15), iso(45), { isCancelled: true }),
        rawEvent("Next", iso(30), iso(60)),
      ],
    },
  }));
  const { context, written } = makeContext();
  try {
    await getNextMeeting({ roomEmail: MAILBOX, lookAheadHours: 4 }, context);
    const u = new URL(m.calls[0].url);
    const start = Date.parse(u.searchParams.get("startDateTime")! + "Z");
    const end = Date.parse(u.searchParams.get("endDateTime")! + "Z");
    assertEquals(Math.round((end - start) / 3600000), 4);
    assertEquals(u.searchParams.get("$orderby"), "start/dateTime");
    assertEquals(written[0].spec, "nextMeeting");
    const d = written[0].data;
    assertEquals(d.found, true);
    assertEquals((d.meeting as Record<string, unknown>).subject, "Next");
    assertEquals(d.minutesUntilStart, 30);
    model.resources.nextMeeting.schema.strict().parse(d);
  } finally {
    m.restore();
  }
});

Deno.test("getNextMeeting: nothing ahead writes found=false", async () => {
  const m = mockGraph(() => ({ status: 200, body: { value: [] } }));
  const { context, written } = makeContext();
  try {
    await getNextMeeting({ roomEmail: MAILBOX, lookAheadHours: 8 }, context);
    assertEquals(written[0].data.found, false);
    assertEquals(written[0].data.meeting, null);
    assertEquals(written[0].data.minutesUntilStart, 0);
  } finally {
    m.restore();
  }
});

Deno.test("getNextMeeting: a Graph error surfaces and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 500,
    body: { error: { message: "boom" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => getNextMeeting({ roomEmail: MAILBOX, lookAheadHours: 8 }, context),
      Error,
      "HTTP 500: boom",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

const WINDOW = {
  startDateTime: "2026-06-29T00:00:00Z",
  endDateTime: "2026-06-30T00:00:00Z",
};
const INITIAL = `${BASE}/users/conf-b%40example.com/calendarView/delta` +
  `?startDateTime=2026-06-29T00%3A00%3A00Z&endDateTime=2026-06-30T00%3A00%3A00Z`;
const STORED =
  `${BASE}/users/conf-b%40example.com/calendarView/delta?$deltatoken=old`;
const NEXT =
  `${BASE}/users/conf-b%40example.com/calendarView/delta?$deltatoken=new`;

Deno.test("listEventsDelta: full round needs a window and normalizes events", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [
        {
          id: "e-1",
          ...rawEvent("Kickoff", "2026-06-29T09:00:00", "2026-06-29T10:00:00"),
          bodyPreview: "not declared",
        },
        { id: "e-2", "@removed": { reason: "deleted" } },
      ],
      "@odata.deltaLink": NEXT,
    },
  }));
  const { context, written } = makeContext();
  try {
    await listEventsDelta(
      { roomEmail: MAILBOX, ...WINDOW, maxPageSize: 50 },
      context,
    );
    assertEquals(m.calls.map((c) => c.url), [INITIAL]);
    assertEquals(
      m.calls[0].headers.Prefer,
      'outlook.timezone="UTC", odata.maxpagesize=50',
    );
    assertEquals(written[0].spec, "delta");
    assertEquals(written[0].name, "conf-b-at-example-com-delta");
    const d = written[0].data;
    assertEquals(d.resource, `calendarView:${MAILBOX}`);
    assertEquals(d.fullSync, true);
    assertEquals(d.resyncReason, "no deltaLink supplied");
    assertEquals(d.deltaLink, NEXT);
    const changed = d.changed as Array<Record<string, unknown>>;
    assertEquals(changed.length, 1);
    assertEquals(changed[0].id, "e-1");
    assertEquals(changed[0].isCancelled, false);
    assertEquals(changed[0].subject, "Kickoff");
    assertEquals("bodyPreview" in changed[0], false);
    assertEquals(d.removed, [{ id: "e-2", reason: "deleted" }]);
    model.resources.delta.schema.strict().parse(d);
  } finally {
    m.restore();
  }
});

Deno.test("listEventsDelta: refuses an initial round without a window, before any request", async () => {
  const m = mockGraph(() => ({ status: 200, body: {} }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () =>
        listEventsDelta({
          roomEmail: MAILBOX,
          startDateTime: "2026-06-29T00:00:00Z",
          maxPageSize: 100,
        }, context),
      Error,
      "needs startDateTime and endDateTime",
    );
    assertEquals(m.calls.length, 0);
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("listEventsDelta: incremental round from a stored deltaLink", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [{
        id: "e-3",
        isCancelled: true,
        ...rawEvent("Moved", "2026-06-29T15:00:00", "2026-06-29T16:00:00"),
      }],
      "@odata.deltaLink": NEXT,
    },
  }));
  const { context, written } = makeContext();
  try {
    await listEventsDelta(
      { roomEmail: MAILBOX, deltaLink: STORED, maxPageSize: 100 },
      context,
    );
    assertEquals(m.calls.map((c) => c.url), [STORED]);
    const d = written[0].data;
    assertEquals(d.fullSync, false);
    assertEquals(d.resyncReason, null);
    const changed = d.changed as Array<Record<string, unknown>>;
    assertEquals(changed[0].isCancelled, true);
    model.resources.delta.schema.strict().parse(d);
  } finally {
    m.restore();
  }
});

Deno.test("listEventsDelta: 410 with a window resyncs from the initial URL", async () => {
  const m = mockGraph((c) =>
    c.url === STORED
      ? { status: 410, body: { error: { message: "sync state gone" } } }
      : { status: 200, body: { value: [], "@odata.deltaLink": NEXT } }
  );
  const { context, written } = makeContext();
  try {
    await listEventsDelta(
      { roomEmail: MAILBOX, deltaLink: STORED, ...WINDOW, maxPageSize: 100 },
      context,
    );
    assertEquals(m.calls.map((c) => c.url), [STORED, INITIAL]);
    const d = written[0].data;
    assertEquals(d.fullSync, true);
    assertEquals(d.resyncReason, "deltaLink expired (HTTP 410); full resync");
  } finally {
    m.restore();
  }
});

Deno.test("listEventsDelta: 410 without a window refuses to resync and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 410,
    body: { error: { message: "sync state gone" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () =>
        listEventsDelta(
          { roomEmail: MAILBOX, deltaLink: STORED, maxPageSize: 100 },
          context,
        ),
      Error,
      "no initial window was supplied",
    );
    assertEquals(m.calls.map((c) => c.url), [STORED]);
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("listEventsDelta: a foreign-host or wrong-path deltaLink is refused before any request", async () => {
  const m = mockGraph(() => ({ status: 200, body: {} }));
  const { context, written } = makeContext();
  try {
    for (
      const bad of [
        "https://evil.example.com/v1.0/users/x/calendarView/delta?$deltatoken=t",
        `${BASE}/users/x/messages/delta?$deltatoken=t`,
        `${BASE}/users/delta?$deltatoken=t`,
      ]
    ) {
      await assertRejects(
        () =>
          listEventsDelta(
            { roomEmail: MAILBOX, deltaLink: bad, ...WINDOW, maxPageSize: 100 },
            context,
          ),
        Error,
        "deltaLink does not match",
      );
    }
    assertEquals(m.calls.length, 0);
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("listEventsDelta: another mailbox's deltaLink is refused under this roomEmail", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: { value: [], "@odata.deltaLink": NEXT },
  }));
  const { context, written } = makeContext();
  try {
    // A deltaLink issued for mailbox conf-a, replayed with roomEmail conf-b.
    const otherMailbox =
      `${BASE}/users/conf-a%40example.com/calendarView/delta?$deltatoken=t`;
    await assertRejects(
      () =>
        listEventsDelta(
          {
            roomEmail: MAILBOX,
            deltaLink: otherMailbox,
            ...WINDOW,
            maxPageSize: 100,
          },
          context,
        ),
      Error,
      "deltaLink does not match",
    );
    assertEquals(m.calls.length, 0);
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("listEventsDelta: the mailbox match ignores case and percent-encoding", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: { value: [], "@odata.deltaLink": NEXT },
  }));
  const { context, written } = makeContext();
  try {
    const sameMailbox =
      `${BASE}/users/Conf-B@Example.com/calendarView/delta?$deltatoken=t`;
    await listEventsDelta(
      { roomEmail: MAILBOX, deltaLink: sameMailbox, maxPageSize: 100 },
      context,
    );
    assertEquals(m.calls.length, 1);
    assertEquals(written[0].data.resource, `calendarView:${MAILBOX}`);
  } finally {
    m.restore();
  }
});

// ---------------------------------------------------------------------------
// Host timezone differs from the configured one
// ---------------------------------------------------------------------------

/** Graph's offset-free UTC form: `2026-01-05T15:00:00.0000000`, no Z. */
const graphUtc = (offsetMin: number) =>
  new Date(Date.now() + offsetMin * 60000).toISOString().replace(
    /\.\d{3}Z$/,
    ".0000000",
  );

/** Run `fn` with the process timezone set to `tz`, restoring it afterwards. */
async function withHostTz(tz: string, fn: () => Promise<void>) {
  const original = Deno.env.get("TZ");
  Deno.env.set("TZ", tz);
  try {
    await fn();
  } finally {
    if (original === undefined) Deno.env.delete("TZ");
    else Deno.env.set("TZ", original);
  }
}

function makeEasternContext() {
  const c = makeContext();
  c.context.globalArgs = { ...GLOBAL_ARGS, timezone: "Eastern Standard Time" };
  return c;
}

Deno.test("getCurrentMeeting: host in Asia/Tokyo, configured Eastern: picks the meeting live in UTC", async () => {
  await withHostTz("Asia/Tokyo", async () => {
    // Sanity: the host really is not UTC, so an offset-free string read as
    // local time lands nine hours early.
    assertEquals(new Date("2026-01-05T15:00:00").getTimezoneOffset(), -540);
    const m = mockGraph(() => ({
      status: 200,
      body: {
        value: [
          // Read as Tokyo local time this one would span now; in UTC it is
          // nine hours ahead. The old code picked it.
          rawEvent("Decoy", graphUtc(540 - 10), graphUtc(540 + 20)),
          rawEvent("Live", graphUtc(-10), graphUtc(20)),
        ],
      },
    }));
    const { context, written } = makeEasternContext();
    try {
      await getCurrentMeeting({ roomEmail: MAILBOX }, context);
      // UTC is requested whatever timezone is configured.
      assertEquals(m.calls[0].headers.Prefer, 'outlook.timezone="UTC"');
      const meeting = written[0].data.meeting as Record<string, unknown>;
      assertEquals(written[0].data.found, true);
      assertEquals(meeting.subject, "Live");
      // Stored times are explicit UTC instants.
      const start = String(meeting.start);
      assert(start.endsWith("Z"));
      assert(Math.abs(Date.parse(start) - (Date.now() - 10 * 60000)) < 5000);
      model.resources.currentMeeting.schema.strict().parse(written[0].data);
    } finally {
      m.restore();
    }
  });
});

Deno.test("getCurrentMeeting: host in America/Los_Angeles: a meeting live only in local reading is not current", async () => {
  await withHostTz("America/Los_Angeles", async () => {
    const m = mockGraph(() => ({
      status: 200,
      body: {
        // UTC wall clock eight hours behind now: in UTC it ended long ago,
        // but read as Los Angeles local time it would span now.
        value: [rawEvent("Ended", graphUtc(-480 - 10), graphUtc(-480 + 20))],
      },
    }));
    const { context, written } = makeEasternContext();
    try {
      await getCurrentMeeting({ roomEmail: MAILBOX }, context);
      assertEquals(written[0].data.found, false);
      assertEquals(written[0].data.meeting, null);
    } finally {
      m.restore();
    }
  });
});

Deno.test("getNextMeeting: host in Asia/Tokyo: picks the next meeting in UTC with the right minutesUntilStart", async () => {
  await withHostTz("Asia/Tokyo", async () => {
    const m = mockGraph(() => ({
      status: 200,
      body: {
        value: [
          // Already running in UTC, so not "next".
          rawEvent("Running", graphUtc(-5), graphUtc(25)),
          // 45 minutes out in UTC. Read as Tokyo local time it would look
          // 8h15m in the past and be skipped.
          rawEvent("Next", graphUtc(45), graphUtc(75)),
        ],
      },
    }));
    const { context, written } = makeEasternContext();
    try {
      await getNextMeeting({ roomEmail: MAILBOX, lookAheadHours: 4 }, context);
      assertEquals(m.calls[0].headers.Prefer, 'outlook.timezone="UTC"');
      const d = written[0].data;
      assertEquals(d.found, true);
      assertEquals((d.meeting as Record<string, unknown>).subject, "Next");
      assertEquals(d.minutesUntilStart, 45);
      assert(String((d.meeting as Record<string, unknown>).end).endsWith("Z"));
      model.resources.nextMeeting.schema.strict().parse(d);
    } finally {
      m.restore();
    }
  });
});

Deno.test("graphUtcMs: offset-free values are UTC; explicit offsets are honoured; junk is NaN", async () => {
  await withHostTz("Asia/Tokyo", () => {
    assertEquals(
      graphUtcMs("2026-01-05T15:00:00.0000000"),
      Date.UTC(2026, 0, 5, 15, 0, 0),
    );
    assertEquals(
      graphUtcMs("2026-01-05T15:00:00.1234567"),
      Date.UTC(2026, 0, 5, 15, 0, 0, 123),
    );
    assertEquals(graphUtcMs("2026-01-05T15:00"), Date.UTC(2026, 0, 5, 15, 0));
    assertEquals(
      graphUtcMs("2026-01-05T15:00:00-05:00"),
      Date.UTC(2026, 0, 5, 20, 0, 0),
    );
    assert(Number.isNaN(graphUtcMs("")));
    assert(Number.isNaN(graphUtcMs("next tuesday")));
    return Promise.resolve();
  });
});
