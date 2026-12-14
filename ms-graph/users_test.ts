import { assertEquals, assertRejects } from "jsr:@std/assert@1.0.13";
import { model } from "./users.ts";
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

const SELECT =
  "id,displayName,userPrincipalName,givenName,surname,jobTitle,department," +
  "mail,mobilePhone,officeLocation,businessPhones,preferredLanguage,accountEnabled";
const BASE = "https://graph.microsoft.com/v1.0";
const ALICE = {
  id: "00000000-0000-0000-0000-00000000000a",
  displayName: "Alice Example",
  userPrincipalName: "alice@example.com",
  mail: "alice@example.com",
  businessPhones: ["555-0100"],
  accountEnabled: true,
};

const get = model.methods.get.execute;
const list = model.methods.list.execute;
const getManager = model.methods.getManager.execute;
const memberOf = model.methods.memberOf.execute;
const delta = model.methods.delta.execute;

Deno.test("get: GETs /users/{id} with the standard $select and drops undeclared fields", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: { "@odata.context": "ctx", ...ALICE },
  }));
  const { context, written } = makeContext();
  try {
    await get({ idOrUpn: "alice@example.com" }, context);
    assertEquals(m.calls.length, 1);
    assertEquals(m.calls[0].method, "GET");
    assertEquals(
      m.calls[0].url,
      `${BASE}/users/alice%40example.com?$select=${SELECT}`,
    );
    assertEquals(written[0].spec, "user");
    assertEquals(written[0].name, "00000000-0000-0000-0000-00000000000a");
    assertEquals(written[0].data, ALICE);
    model.resources.user.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

Deno.test("get: a 404 surfaces and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 404,
    body: { error: { message: "Resource 'x' does not exist" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => get({ idOrUpn: "x" }, context),
      Error,
      "HTTP 404: Resource 'x' does not exist",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("list: applies $filter, follows nextLink, honours maxItems", async () => {
  const page2 = `${BASE}/users?$skiptoken=p2`;
  const bob = { id: "b", displayName: "Bob Example", extra: 1 };
  const svc = { id: "c", displayName: "Acme Service Account" };
  const m = mockGraph((c) =>
    c.url === page2 ? { status: 200, body: { value: [svc, { id: "d" }] } } : {
      status: 200,
      body: { value: [ALICE, bob], "@odata.nextLink": page2 },
    }
  );
  const { context, written } = makeContext();
  try {
    const r = await list(
      { filter: "accountEnabled eq true", maxItems: 3 },
      context,
    );
    const first = new URL(m.calls[0].url);
    assertEquals(first.pathname, "/v1.0/users");
    assertEquals(first.searchParams.get("$select"), SELECT);
    assertEquals(first.searchParams.get("$top"), "100");
    assertEquals(first.searchParams.get("$filter"), "accountEnabled eq true");
    assertEquals(m.calls.length, 2);
    assertEquals(written.map((w) => w.name), [
      "list-filtered",
      "00000000-0000-0000-0000-00000000000a",
      "b",
      "c",
    ]);
    // The cap stopped mid-page with "d" unread, so the summary says truncated.
    const summary = model.resources.listSummary.schema.strict().parse(
      written[0].data,
    );
    assertEquals(summary.count, 3);
    assertEquals(summary.maxItems, 3);
    assertEquals(summary.truncated, true);
    const users = written.slice(1);
    assertEquals(users[1].data, { id: "b", displayName: "Bob Example" });
    for (const w of users) model.resources.user.schema.strict().parse(w.data);
    assertEquals(r.dataHandles.length, 4);
  } finally {
    m.restore();
  }
});

Deno.test("list: no filter sends no $filter; a 403 writes nothing", async () => {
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
    assertEquals(new URL(m.calls[0].url).searchParams.has("$filter"), false);
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("getManager: GETs /users/{id}/manager and writes the manager as a user", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: { "@odata.type": "#microsoft.graph.user", ...ALICE },
  }));
  const { context, written } = makeContext();
  try {
    await getManager({ idOrUpn: "bob@example.com" }, context);
    assertEquals(
      m.calls[0].url,
      `${BASE}/users/bob%40example.com/manager?$select=${SELECT}`,
    );
    assertEquals(written[0].spec, "user");
    assertEquals(written[0].data, ALICE);
    model.resources.user.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

Deno.test("getManager: no manager assigned (404) throws and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 404,
    body: { error: { message: "Resource 'manager' does not exist" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => getManager({ idOrUpn: "bob@example.com" }, context),
      Error,
      "HTTP 404",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("memberOf: writes one membership per group or role, projected", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [
        {
          "@odata.type": "#microsoft.graph.group",
          id: "g-1",
          displayName: "Acme Staff",
          securityEnabled: true,
          groupTypes: [],
          renewedDateTime: "2026-01-01T00:00:00Z",
        },
        {
          "@odata.type": "#microsoft.graph.directoryRole",
          id: "r-1",
          displayName: "Global Reader",
          roleTemplateId: "00000000-0000-0000-0000-000000000001",
        },
      ],
    },
  }));
  const { context, written } = makeContext();
  try {
    await memberOf({ idOrUpn: "alice@example.com" }, context);
    assertEquals(
      m.calls[0].url,
      `${BASE}/users/alice%40example.com/memberOf?$top=100`,
    );
    assertEquals(written.map((w) => [w.spec, w.name]), [
      ["membership", "g-1"],
      ["membership", "r-1"],
    ]);
    assertEquals("renewedDateTime" in written[0].data, false);
    assertEquals(
      written[1].data.roleTemplateId,
      "00000000-0000-0000-0000-000000000001",
    );
    for (const w of written) {
      model.resources.membership.schema.strict().parse(w.data);
    }
  } finally {
    m.restore();
  }
});

Deno.test("memberOf: a 403 writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 403,
    body: { error: { message: "denied" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => memberOf({ idOrUpn: "alice@example.com" }, context),
      Error,
      "HTTP 403: denied",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

const INITIAL = `${BASE}/users/delta?$select=${SELECT}`;
const STORED = `${BASE}/users/delta?$deltatoken=old`;
const NEXT = `${BASE}/users/delta?$deltatoken=new`;

Deno.test("delta: full round without a deltaLink, projected and split", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [
        { ...ALICE, "@odata.type": "#microsoft.graph.user", ageGroup: null },
        { id: "gone", "@removed": { reason: "deleted" } },
      ],
      "@odata.deltaLink": NEXT,
    },
  }));
  const { context, written } = makeContext();
  try {
    await delta({ maxPages: 500 }, context);
    assertEquals(m.calls.map((c) => c.url), [INITIAL]);
    assertEquals(written[0].spec, "delta");
    assertEquals(written[0].name, "users-delta");
    const d = written[0].data;
    assertEquals(d.resource, "users");
    assertEquals(d.fullSync, true);
    assertEquals(d.resyncReason, "no deltaLink supplied");
    assertEquals(d.deltaLink, NEXT);
    assertEquals(d.changed, [ALICE]);
    assertEquals(d.removed, [{ id: "gone", reason: "deleted" }]);
    assertEquals(d.changedCount, 1);
    assertEquals(d.removedCount, 1);
    model.resources.delta.schema.strict().parse(d);
  } finally {
    m.restore();
  }
});

Deno.test("delta: incremental round from a stored deltaLink keeps partial items", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [{ id: "a", jobTitle: "Engineer" }],
      "@odata.deltaLink": NEXT,
    },
  }));
  const { context, written } = makeContext();
  try {
    await delta({ deltaLink: STORED, maxPages: 500 }, context);
    assertEquals(m.calls.map((c) => c.url), [STORED]);
    const d = written[0].data;
    assertEquals(d.fullSync, false);
    assertEquals(d.resyncReason, null);
    assertEquals(d.changed, [{ id: "a", jobTitle: "Engineer" }]);
    model.resources.delta.schema.strict().parse(d);
  } finally {
    m.restore();
  }
});

Deno.test("delta: 410 on the stored deltaLink falls back to a full resync", async () => {
  const m = mockGraph((c) =>
    c.url === STORED
      ? { status: 410, body: { error: { message: "token expired" } } }
      : {
        status: 200,
        body: { value: [{ id: "a" }], "@odata.deltaLink": NEXT },
      }
  );
  const { context, written } = makeContext();
  try {
    await delta({ deltaLink: STORED, maxPages: 500 }, context);
    assertEquals(m.calls.map((c) => c.url), [STORED, INITIAL]);
    const d = written[0].data;
    assertEquals(d.fullSync, true);
    assertEquals(d.resyncReason, "deltaLink expired (HTTP 410); full resync");
    assertEquals(d.deltaLink, NEXT);
  } finally {
    m.restore();
  }
});

Deno.test("delta: a non-410 error propagates and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 500,
    body: { error: { message: "boom" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => delta({ deltaLink: STORED, maxPages: 500 }, context),
      Error,
      "HTTP 500: boom",
    );
    assertEquals(m.calls.length, 1);
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("delta: a foreign-host or wrong-path deltaLink is refused before any request", async () => {
  const m = mockGraph(() => ({ status: 200, body: {} }));
  const { context, written } = makeContext();
  try {
    for (
      const bad of [
        "https://evil.example.com/v1.0/users/delta?$deltatoken=x",
        "http://graph.microsoft.com/v1.0/users/delta?$deltatoken=x",
        `${BASE}/groups/delta?$deltatoken=x`,
        `${BASE}/users/someone/messages`,
        "not a url",
      ]
    ) {
      await assertRejects(
        () => delta({ deltaLink: bad, maxPages: 500 }, context),
        Error,
        "deltaLink",
      );
    }
    assertEquals(m.calls.length, 0);
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("delta: the delta() function form of the path is accepted", async () => {
  const link = `${BASE}/users/delta()?$deltatoken=x`;
  const m = mockGraph(() => ({
    status: 200,
    body: { value: [], "@odata.deltaLink": NEXT },
  }));
  const { context, written } = makeContext();
  try {
    await delta({ deltaLink: link, maxPages: 500 }, context);
    assertEquals(m.calls.length, 1);
    assertEquals(written[0].data.fullSync, false);
  } finally {
    m.restore();
  }
});

Deno.test("delta: exceeding maxPages throws and writes nothing", async () => {
  const m = mockGraph((c) => ({
    status: 200,
    body: { value: [], "@odata.nextLink": `${c.url.split("&n=")[0]}&n=1` },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => delta({ maxPages: 2 }, context),
      Error,
      "exceeded 2 pages",
    );
    assertEquals(m.calls.length, 2);
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});
