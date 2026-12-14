import { assert, assertEquals, assertRejects } from "jsr:@std/assert@1.0.13";
import { model } from "./groups.ts";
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

// deno-lint-ignore no-explicit-any
type AnyExecute = (args: any, context: any) => Promise<unknown>;
const list = model.methods.list.execute as AnyExecute;
const get = model.methods.get.execute as AnyExecute;
const listMembers = model.methods.listMembers.execute as AnyExecute;
const delta = model.methods.delta.execute as AnyExecute;

const SELECT = "id,displayName,description,mail,mailEnabled,securityEnabled," +
  "groupTypes,visibility,membershipRule";
const BASE = "https://graph.microsoft.com/v1.0";
const GROUP_A = {
  id: "00000000-0000-0000-0000-00000000000a",
  displayName: "Acme AV Team",
  description: "Placeholder group",
  mail: "av-team@example.com",
  mailEnabled: true,
  securityEnabled: false,
  groupTypes: ["Unified"],
  visibility: "Private",
  membershipRule: null,
  "@odata.etag": 'W/"1"',
  renewedDateTime: "2026-01-01T00:00:00Z",
};
const GROUP_B = {
  id: "00000000-0000-0000-0000-00000000000b",
  displayName: "B",
};

Deno.test("groups.list: selects standard fields, filters, pages, and projects", async () => {
  const page2 = `${BASE}/groups?$skiptoken=p2`;
  const m = mockGraph((c) =>
    c.url === page2
      ? { status: 200, body: { value: [GROUP_B] } }
      : { status: 200, body: { value: [GROUP_A], "@odata.nextLink": page2 } }
  );
  const { context, written } = makeContext();
  try {
    const r = await list(
      { filter: "securityEnabled eq true", maxItems: 200 },
      context,
    ) as { dataHandles: unknown[] };
    assertEquals(m.calls.map((c) => c.method), ["GET", "GET"]);
    assertEquals(
      m.calls[0].url,
      `${BASE}/groups?$select=${SELECT}&$top=100&$filter=securityEnabled%20eq%20true`,
    );
    assertEquals(m.calls[1].url, page2);
    assertEquals(written.map((w) => [w.spec, w.name]), [
      ["listSummary", "list-filtered"],
      ["group", "00000000-0000-0000-0000-00000000000a"],
      ["group", "00000000-0000-0000-0000-00000000000b"],
    ]);
    const summary = model.resources.listSummary.schema.strict().parse(
      written[0].data,
    );
    assertEquals(summary.count, 2);
    assertEquals(summary.truncated, false);
    const groups = written.slice(1);
    assertEquals(groups[0].data.displayName, "Acme AV Team");
    assertEquals(groups[0].data.groupTypes, ["Unified"]);
    // Undeclared Graph properties are not written.
    assertEquals("@odata.etag" in groups[0].data, false);
    assertEquals("renewedDateTime" in groups[0].data, false);
    for (const w of groups) {
      model.resources.group.schema.strict().parse(w.data);
    }
    assertEquals(r.dataHandles.length, 3);
  } finally {
    m.restore();
  }
});

Deno.test("groups.list: maxItems caps collection without fetching the next page", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [GROUP_A, GROUP_B],
      "@odata.nextLink": `${BASE}/groups?$skiptoken=x`,
    },
  }));
  const { context, written } = makeContext();
  try {
    await list({ maxItems: 1 }, context);
    assertEquals(m.calls.length, 1);
    assert(!m.calls[0].url.includes("filter"));
    assertEquals(written.map((w) => w.spec), ["listSummary", "group"]);
    assertEquals(written[0].name, "list-all");
    assertEquals(written[0].data.truncated, true);
    assertEquals(written[0].data.maxItems, 1);
  } finally {
    m.restore();
  }
});

Deno.test("groups.list: a Graph 403 rejects and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 403,
    body: { error: { message: "Insufficient privileges" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => list({ maxItems: 10 }, context),
      Error,
      "HTTP 403: Insufficient privileges",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("groups.get: GETs one group by id with $select and writes it", async () => {
  const m = mockGraph(() => ({ status: 200, body: GROUP_A }));
  const { context, written } = makeContext();
  try {
    await get({ id: GROUP_A.id }, context);
    assertEquals(m.calls[0].method, "GET");
    assertEquals(
      m.calls[0].url,
      `${BASE}/groups/${GROUP_A.id}?$select=${SELECT}`,
    );
    assertEquals(written.length, 1);
    assertEquals(written[0].spec, "group");
    assertEquals(written[0].name, GROUP_A.id);
    assertEquals(written[0].data.mail, "av-team@example.com");
    model.resources.group.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

Deno.test("groups.get: a 404 rejects and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 404,
    body: { error: { message: "Resource does not exist" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => get({ id: "missing" }, context),
      Error,
      "HTTP 404: Resource does not exist",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("groups.listMembers: pages members and writes each one projected", async () => {
  const page2 = `${BASE}/groups/g1/members?$skiptoken=p2`;
  const m = mockGraph((c) =>
    c.url === page2
      ? {
        status: 200,
        body: {
          value: [{
            "@odata.type": "#microsoft.graph.group",
            id: "nested-1",
            displayName: "Nested",
          }],
        },
      }
      : {
        status: 200,
        body: {
          value: [{
            "@odata.type": "#microsoft.graph.user",
            id: "user-1",
            displayName: "Alice Example",
            userPrincipalName: "alice@example.com",
            mail: "alice@example.com",
            jobTitle: "Engineer",
          }],
          "@odata.nextLink": page2,
        },
      }
  );
  const { context, written } = makeContext();
  try {
    await listMembers({ id: "g1", maxItems: 500 }, context);
    assertEquals(m.calls[0].url, `${BASE}/groups/g1/members?$top=100`);
    assertEquals(m.calls[1].url, page2);
    assertEquals(written.map((w) => [w.spec, w.name]), [
      ["listSummary", "listMembers-g1"],
      ["member", "user-1"],
      ["member", "nested-1"],
    ]);
    assertEquals(written[0].data.truncated, false);
    const members = written.slice(1);
    assertEquals(members[0].data.userPrincipalName, "alice@example.com");
    assertEquals(members[0].data["@odata.type"], "#microsoft.graph.user");
    assertEquals("jobTitle" in members[0].data, false);
    for (const w of members) {
      model.resources.member.schema.strict().parse(w.data);
    }
  } finally {
    m.restore();
  }
});

Deno.test("groups.listMembers: a Graph error rejects and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 400,
    body: { error: { message: "Invalid object identifier" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => listMembers({ id: "bad", maxItems: 5 }, context),
      Error,
      "HTTP 400",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

const INITIAL = `${BASE}/groups/delta?$select=${SELECT}`;
const INITIAL_MEMBERS = `${BASE}/groups/delta?$select=${SELECT},members`;
const DELTA_LINK = `${BASE}/groups/delta?$deltatoken=d1`;

/** Graph URLs are compared decoded, since URL() re-encodes the query. */
function decoded(url: string): string {
  return decodeURIComponent(url);
}

Deno.test("groups.delta: no deltaLink runs a full round and drops undeclared properties", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [
        GROUP_A,
        { id: "gone-1", "@removed": { reason: "deleted" } },
      ],
      "@odata.deltaLink": DELTA_LINK,
    },
  }));
  const { context, written } = makeContext();
  try {
    await delta({ includeMembers: false, maxPages: 500 }, context);
    assertEquals(m.calls.length, 1);
    assertEquals(decoded(m.calls[0].url), decoded(INITIAL));
    assert(!/,members(&|$)/.test(decoded(m.calls[0].url)));
    assertEquals(written.length, 1);
    assertEquals(written[0].spec, "delta");
    assertEquals(written[0].name, "groups-delta");
    const d = written[0].data;
    assertEquals(d.resource, "groups");
    assertEquals(d.fullSync, true);
    assertEquals(d.resyncReason, "no deltaLink supplied");
    assertEquals(d.deltaLink, DELTA_LINK);
    assertEquals(d.changedCount, 1);
    assertEquals(d.removedCount, 1);
    assertEquals(d.removed, [{ id: "gone-1", reason: "deleted" }]);
    const changed = d.changed as Array<Record<string, unknown>>;
    assertEquals(changed[0].displayName, "Acme AV Team");
    assertEquals("@odata.etag" in changed[0], false);
    assertEquals("renewedDateTime" in changed[0], false);
    model.resources.delta.schema.strict().parse(d);
  } finally {
    m.restore();
  }
});

Deno.test("groups.delta: includeMembers selects members and writes members@delta in the declared shape", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [{
        id: GROUP_A.id,
        "members@delta": [
          { "@odata.type": "#microsoft.graph.user", id: "user-1", extra: 1 },
          {
            "@odata.type": "#microsoft.graph.user",
            id: "user-2",
            "@removed": { reason: "deleted" },
          },
          { id: "user-3" },
        ],
      }],
      "@odata.deltaLink": DELTA_LINK,
    },
  }));
  const { context, written } = makeContext();
  try {
    await delta({ includeMembers: true, maxPages: 500 }, context);
    assertEquals(decoded(m.calls[0].url), decoded(INITIAL_MEMBERS));
    const changed = written[0].data.changed as Array<Record<string, unknown>>;
    assertEquals(changed[0]["members@delta"], [
      { "@odata.type": "#microsoft.graph.user", id: "user-1" },
      {
        "@odata.type": "#microsoft.graph.user",
        id: "user-2",
        "@removed": { reason: "deleted" },
      },
      { id: "user-3" },
    ]);
    model.resources.delta.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

Deno.test("groups.delta: a stored deltaLink runs an incremental round against it", async () => {
  const next = `${BASE}/groups/delta?$deltatoken=d2`;
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [{ id: GROUP_B.id, displayName: "Renamed" }],
      "@odata.deltaLink": next,
    },
  }));
  const { context, written } = makeContext();
  try {
    await delta(
      { deltaLink: DELTA_LINK, includeMembers: false, maxPages: 500 },
      context,
    );
    assertEquals(m.calls.length, 1);
    assertEquals(decoded(m.calls[0].url), decoded(DELTA_LINK));
    const d = written[0].data;
    assertEquals(d.fullSync, false);
    assertEquals(d.resyncReason, null);
    assertEquals(d.deltaLink, next);
    assertEquals(d.changed, [{ id: GROUP_B.id, displayName: "Renamed" }]);
    model.resources.delta.schema.strict().parse(d);
  } finally {
    m.restore();
  }
});

Deno.test("groups.delta: an expired deltaLink (410) resyncs from the initial URL", async () => {
  const m = mockGraph((c) =>
    decoded(c.url) === decoded(DELTA_LINK)
      ? { status: 410, body: { error: { message: "Sync state expired" } } }
      : {
        status: 200,
        body: {
          value: [GROUP_A],
          "@odata.deltaLink": `${BASE}/groups/delta?$deltatoken=fresh`,
        },
      }
  );
  const { context, written } = makeContext();
  try {
    await delta(
      { deltaLink: DELTA_LINK, includeMembers: false, maxPages: 500 },
      context,
    );
    assertEquals(m.calls.length, 2);
    assertEquals(decoded(m.calls[0].url), decoded(DELTA_LINK));
    assertEquals(decoded(m.calls[1].url), decoded(INITIAL));
    const d = written[0].data;
    assertEquals(d.fullSync, true);
    assertEquals(d.resyncReason, "deltaLink expired (HTTP 410); full resync");
    assertEquals(d.deltaLink, `${BASE}/groups/delta?$deltatoken=fresh`);
    model.resources.delta.schema.strict().parse(d);
  } finally {
    m.restore();
  }
});

Deno.test("groups.delta: a non-410 error propagates and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 500,
    body: { error: { message: "Service unavailable" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () =>
        delta(
          { deltaLink: DELTA_LINK, includeMembers: false, maxPages: 500 },
          context,
        ),
      Error,
      "HTTP 500",
    );
    assertEquals(m.calls.length, 1);
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("groups.delta: a foreign-host or wrong-path deltaLink is refused before any Graph call", async () => {
  const m = mockGraph(() => ({ status: 200, body: { value: [] } }));
  const { context, written } = makeContext();
  try {
    for (
      const bad of [
        "https://attacker.example.com/v1.0/groups/delta?$deltatoken=x",
        `${BASE}/users/delta?$deltatoken=x`,
        "http://graph.microsoft.com/v1.0/groups/delta?$deltatoken=x",
      ]
    ) {
      await assertRejects(
        () =>
          delta(
            { deltaLink: bad, includeMembers: false, maxPages: 500 },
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

Deno.test("groups.delta: a round that never yields a deltaLink within maxPages throws", async () => {
  let n = 0;
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [],
      "@odata.nextLink": `${BASE}/groups/delta?$skiptoken=${++n}`,
    },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => delta({ includeMembers: false, maxPages: 2 }, context),
      Error,
      "exceeded 2 pages",
    );
    assertEquals(m.calls.length, 2);
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});
