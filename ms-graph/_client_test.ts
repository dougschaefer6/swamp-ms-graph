import { assertEquals, assertRejects, assertThrows } from "jsr:@std/assert@1.0.13";
import { z } from "npm:zod@4.3.6";
import {
  acquireToken,
  assertDeltaLink,
  assertGraphHost,
  clearTokenCache,
  deltaStateSchema,
  graphDelta,
  graphList,
  graphRequest,
  type MsGraphGlobalArgs,
  pickDeclared,
  retryPolicy,
  runDelta,
  slugify,
} from "./_client.ts";

const g: MsGraphGlobalArgs = {
  clientId: "client",
  clientSecret: "secret",
  tenantId: "tenant",
  timezone: "UTC",
  timeoutMs: 5000,
};

const USERS_PATH = /^\/v1\.0\/users\/delta$/i;

/**
 * Replace fetch with a router: token requests get a token, Graph requests are
 * answered from `pages` by full URL. Returns the list of Graph URLs requested.
 */
function mockFetch(
  pages: Record<string, { status: number; body: unknown }>,
): { calls: string[]; restore: () => void } {
  const original = globalThis.fetch;
  const calls: string[] = [];
  globalThis.fetch = ((input: string | URL | Request) => {
    const url = String(input instanceof Request ? input.url : input);
    if (url.startsWith("https://login.microsoftonline.com/")) {
      return Promise.resolve(
        new Response(JSON.stringify({ access_token: "t", expires_in: 3600 })),
      );
    }
    calls.push(url);
    const page = pages[url];
    if (!page) {
      return Promise.resolve(new Response("not mocked", { status: 599 }));
    }
    return Promise.resolve(
      new Response(JSON.stringify(page.body), { status: page.status }),
    );
  }) as typeof fetch;
  return { calls, restore: () => (globalThis.fetch = original) };
}

const INITIAL = "https://graph.microsoft.com/v1.0/users/delta?$select=id";
const PAGE2 = "https://graph.microsoft.com/v1.0/users/delta?$skiptoken=p2";
const DELTA = "https://graph.microsoft.com/v1.0/users/delta?$deltatoken=d1";
const DELTA2 = "https://graph.microsoft.com/v1.0/users/delta?$deltatoken=d2";

Deno.test("graphDelta follows nextLink to deltaLink and splits @removed", async () => {
  const m = mockFetch({
    [INITIAL]: {
      status: 200,
      body: {
        value: [{ id: "a", displayName: "A" }],
        "@odata.nextLink": PAGE2,
      },
    },
    [PAGE2]: {
      status: 200,
      body: {
        value: [{ id: "b", "@removed": { reason: "changed" } }, { id: "c" }],
        "@odata.deltaLink": DELTA,
      },
    },
  });
  try {
    const r = await graphDelta(g, INITIAL);
    assertEquals(r.pages, 2);
    assertEquals(r.changed.map((x) => x.id), ["a", "c"]);
    assertEquals(r.removed, [{ id: "b", reason: "changed" }]);
    assertEquals(r.deltaLink, DELTA);
  } finally {
    m.restore();
  }
});

Deno.test("runDelta without a deltaLink is a full sync", async () => {
  const m = mockFetch({
    [INITIAL]: {
      status: 200,
      body: { value: [{ id: "a" }], "@odata.deltaLink": DELTA },
    },
  });
  try {
    const r = await runDelta(g, INITIAL, undefined, USERS_PATH);
    assertEquals(r.fullSync, true);
    assertEquals(r.deltaLink, DELTA);
  } finally {
    m.restore();
  }
});

Deno.test("runDelta with a valid deltaLink is incremental", async () => {
  const m = mockFetch({
    [DELTA]: {
      status: 200,
      body: { value: [], "@odata.deltaLink": DELTA2 },
    },
  });
  try {
    const r = await runDelta(g, INITIAL, DELTA, USERS_PATH);
    assertEquals(r.fullSync, false);
    assertEquals(r.resyncReason, null);
    assertEquals(r.deltaLink, DELTA2);
    assertEquals(m.calls, [DELTA]);
  } finally {
    m.restore();
  }
});

Deno.test("runDelta resyncs from the initial URL on 410 Gone", async () => {
  const m = mockFetch({
    [DELTA]: {
      status: 410,
      body: { error: { code: "syncStateNotFound", message: "expired" } },
    },
    [INITIAL]: {
      status: 200,
      body: { value: [{ id: "a" }], "@odata.deltaLink": DELTA2 },
    },
  });
  try {
    const r = await runDelta(g, INITIAL, DELTA, USERS_PATH);
    assertEquals(r.fullSync, true);
    assertEquals(r.changed.length, 1);
    assertEquals(m.calls, [DELTA, INITIAL]);
  } finally {
    m.restore();
  }
});

Deno.test("runDelta refuses to resync without an initial window", async () => {
  const m = mockFetch({
    [DELTA]: { status: 410, body: { error: { message: "expired" } } },
  });
  try {
    await assertRejects(
      () =>
        runDelta(g, "", DELTA, USERS_PATH, { requireInitialForResync: true }),
      Error,
      "no initial window",
    );
  } finally {
    m.restore();
  }
});

Deno.test("runDelta does not swallow non-410 errors", async () => {
  const m = mockFetch({
    [DELTA]: { status: 403, body: { error: { message: "denied" } } },
  });
  try {
    await assertRejects(
      () => runDelta(g, INITIAL, DELTA, USERS_PATH),
      Error,
      "HTTP 403",
    );
    assertEquals(m.calls, [DELTA]);
  } finally {
    m.restore();
  }
});

Deno.test("assertDeltaLink rejects other hosts and other endpoints", () => {
  assertThrows(
    () =>
      assertDeltaLink(
        "https://evil.example.com/v1.0/users/delta?x=1",
        USERS_PATH,
      ),
    Error,
    "does not match",
  );
  assertThrows(
    () =>
      assertDeltaLink(
        "https://graph.microsoft.com/v1.0/groups/delta?x=1",
        USERS_PATH,
      ),
    Error,
    "does not match",
  );
  assertThrows(
    () =>
      assertDeltaLink(
        "http://graph.microsoft.com/v1.0/users/delta",
        USERS_PATH,
      ),
    Error,
  );
  assertThrows(
    () => assertDeltaLink("not a url", USERS_PATH),
    Error,
    "valid URL",
  );
  assertDeltaLink(DELTA, USERS_PATH);
  assertDeltaLink(
    "https://graph.microsoft.com/v1.0/users/abc-123/calendarView/delta?$deltatoken=x",
    /^\/v1\.0\/users\/[^/]+\/calendarView\/delta$/i,
  );
});

Deno.test("pickDeclared keeps only declared keys that are present", () => {
  assertEquals(
    pickDeclared(
      { id: "a", displayName: null, "@odata.context": "x", extra: 1 },
      ["id", "displayName", "mail"],
    ),
    { id: "a", displayName: null },
  );
});

Deno.test("deltaStateSchema is closed and types its changed items", () => {
  const schema = deltaStateSchema(z.object({ id: z.string() }));
  const base = {
    resource: "users",
    fullSync: true,
    resyncReason: null,
    deltaLink: DELTA,
    changedCount: 1,
    removedCount: 0,
    changed: [{ id: "a" }],
    removed: [],
    syncedAt: new Date().toISOString(),
  };
  schema.strict().parse(base);
  assertThrows(() => schema.strict().parse({ ...base, extra: true }));
  assertThrows(() => schema.parse({ ...base, changed: [{ name: "no id" }] }));
});

/**
 * Run `fn` with retries enabled (other test modules switch them off) and a
 * sleep that records the requested delays instead of waiting.
 */
async function withRetries(
  fn: (delays: number[]) => Promise<void>,
): Promise<void> {
  const saved = { ...retryPolicy };
  const delays: number[] = [];
  retryPolicy.maxRetries = 3;
  retryPolicy.sleep = (ms: number) => {
    delays.push(ms);
    return Promise.resolve();
  };
  try {
    await fn(delays);
  } finally {
    Object.assign(retryPolicy, saved);
  }
}

/**
 * Replace fetch with a scripted sequence of Graph responses (token requests
 * answered separately). Records method and URL of every Graph call.
 */
function scriptFetch(
  responses: Array<{ status: number; body?: unknown; headers?: HeadersInit }>,
): { calls: Array<{ method: string; url: string }>; restore: () => void } {
  const original = globalThis.fetch;
  const calls: Array<{ method: string; url: string }> = [];
  let i = 0;
  globalThis.fetch = ((input: string | URL | Request, init?: RequestInit) => {
    const url = String(input instanceof Request ? input.url : input);
    if (url.startsWith("https://login.microsoftonline.com/")) {
      return Promise.resolve(
        new Response(JSON.stringify({ access_token: "t", expires_in: 3600 })),
      );
    }
    calls.push({ method: init?.method ?? "GET", url });
    const r = responses[Math.min(i++, responses.length - 1)];
    return Promise.resolve(
      new Response(r.body === undefined ? null : JSON.stringify(r.body), {
        status: r.status,
        headers: r.headers,
      }),
    );
  }) as typeof fetch;
  return { calls, restore: () => (globalThis.fetch = original) };
}

const ME = "https://graph.microsoft.com/v1.0/users/u1";

Deno.test("acquireToken caches per tenant and client, never across them", async () => {
  clearTokenCache();
  const original = globalThis.fetch;
  const tokenUrls: string[] = [];
  let n = 0;
  globalThis.fetch = ((input: string | URL | Request) => {
    tokenUrls.push(String(input));
    n++;
    return Promise.resolve(
      new Response(
        JSON.stringify({ access_token: `tok-${n}`, expires_in: 3600 }),
      ),
    );
  }) as typeof fetch;
  try {
    const a1 = await acquireToken({ ...g, tenantId: "tenant-a" });
    const a2 = await acquireToken({ ...g, tenantId: "tenant-a" });
    const b = await acquireToken({ ...g, tenantId: "tenant-b" });
    const c = await acquireToken({
      ...g,
      tenantId: "tenant-a",
      clientId: "client-2",
    });
    assertEquals(a1, "tok-1");
    assertEquals(a2, "tok-1");
    assertEquals(b, "tok-2");
    assertEquals(c, "tok-3");
    assertEquals(tokenUrls, [
      "https://login.microsoftonline.com/tenant-a/oauth2/v2.0/token",
      "https://login.microsoftonline.com/tenant-b/oauth2/v2.0/token",
      "https://login.microsoftonline.com/tenant-a/oauth2/v2.0/token",
    ]);
  } finally {
    globalThis.fetch = original;
    clearTokenCache();
  }
});

Deno.test("acquireToken rejects a response with no access_token and caches nothing", async () => {
  clearTokenCache();
  const original = globalThis.fetch;
  globalThis.fetch =
    (() =>
      Promise.resolve(
        new Response(JSON.stringify({ expires_in: 3600 })),
      )) as typeof fetch;
  try {
    await assertRejects(
      () => acquireToken({ ...g, tenantId: "tenant-empty" }),
      Error,
      "no access_token",
    );
  } finally {
    globalThis.fetch = original;
    clearTokenCache();
  }
});

Deno.test("graphRequest retries a GET on 429 honouring Retry-After", async () => {
  await withRetries(async (delays) => {
    const m = scriptFetch([
      { status: 429, headers: { "Retry-After": "2" } },
      { status: 503 },
      { status: 200, body: { id: "u1" } },
    ]);
    try {
      const r = await graphRequest(g, "GET", ME);
      assertEquals(r.data, { id: "u1" });
      assertEquals(m.calls.length, 3);
      // Retry-After seconds first, then exponential backoff from the base.
      assertEquals(delays, [2000, retryPolicy.baseDelayMs * 2]);
    } finally {
      m.restore();
    }
  });
});

Deno.test("graphRequest gives up after maxRetries and surfaces the 429", async () => {
  await withRetries(async (delays) => {
    const m = scriptFetch([{
      status: 429,
      body: { error: { message: "Too many requests" } },
    }]);
    try {
      await assertRejects(
        () => graphRequest(g, "GET", ME),
        Error,
        "HTTP 429: Too many requests",
      );
      assertEquals(m.calls.length, 4);
      assertEquals(delays.length, 3);
    } finally {
      m.restore();
    }
  });
});

Deno.test("graphRequest never retries a POST", async () => {
  await withRetries(async (delays) => {
    const m = scriptFetch([
      { status: 429, body: { error: { message: "slow down" } } },
      { status: 200, body: {} },
    ]);
    try {
      await assertRejects(
        () =>
          graphRequest(g, "POST", `${ME}/sendMail`, { body: { message: {} } }),
        Error,
        "HTTP 429",
      );
      assertEquals(m.calls.map((c) => c.method), ["POST"]);
      assertEquals(delays, []);
    } finally {
      m.restore();
    }
  });
});

Deno.test("graphList reports truncated only when the cap leaves items unread", async () => {
  const P1 = "https://graph.microsoft.com/v1.0/users?$top=2";
  const P2 = "https://graph.microsoft.com/v1.0/users?$skiptoken=p2";
  const pages = {
    [P1]: {
      status: 200,
      body: { value: [{ id: "a" }, { id: "b" }], "@odata.nextLink": P2 },
    },
    [P2]: { status: 200, body: { value: [{ id: "c" }] } },
  };
  let m = mockFetch(pages);
  try {
    const all = await graphList(g, P1, { maxItems: 10 });
    assertEquals(all.items.length, 3);
    assertEquals(all.truncated, false);
  } finally {
    m.restore();
  }
  m = mockFetch(pages);
  try {
    const exact = await graphList(g, P1, { maxItems: 3 });
    assertEquals(exact.items.length, 3);
    assertEquals(exact.truncated, false);
  } finally {
    m.restore();
  }
  m = mockFetch(pages);
  try {
    const capped = await graphList(g, P1, { maxItems: 2 });
    assertEquals(capped.items.map((x) => (x as { id: string }).id), ["a", "b"]);
    assertEquals(capped.truncated, true);
    assertEquals(m.calls, [P1]);
  } finally {
    m.restore();
  }
});

Deno.test("graphList refuses a nextLink that leaves the Graph host", async () => {
  const P1 = "https://graph.microsoft.com/v1.0/users?$top=1";
  const EVIL = "https://attacker.example.com/v1.0/users?$skiptoken=x";
  const m = mockFetch({
    [P1]: {
      status: 200,
      body: { value: [{ id: "a" }], "@odata.nextLink": EVIL },
    },
  });
  try {
    await assertRejects(
      () => graphList(g, P1),
      Error,
      "nextLink points outside Microsoft Graph",
    );
    assertEquals(m.calls, [P1]);
  } finally {
    m.restore();
  }
});

Deno.test("graphDelta refuses a nextLink that leaves the Graph host", async () => {
  const m = mockFetch({
    [INITIAL]: {
      status: 200,
      body: {
        value: [],
        "@odata.nextLink": "http://graph.microsoft.com/v1.0/users/delta?x=1",
      },
    },
  });
  try {
    await assertRejects(
      () => graphDelta(g, INITIAL),
      Error,
      "nextLink points outside Microsoft Graph",
    );
    assertEquals(m.calls, [INITIAL]);
  } finally {
    m.restore();
  }
});

Deno.test("assertGraphHost accepts Graph https links only", () => {
  assertGraphHost("https://graph.microsoft.com/beta/x?$skiptoken=1");
  assertThrows(() => assertGraphHost("not a url"), Error, "not a valid URL");
  assertThrows(
    () => assertGraphHost("https://graph.microsoft.com.example.com/v1.0/x"),
    Error,
    "outside Microsoft Graph",
  );
});

Deno.test("slugify keeps the mailbox domain so different domains never share an instance", () => {
  assertEquals(slugify("conf-b@contoso.com"), "conf-b-at-contoso-com");
  assertEquals(slugify("conf-b@fabrikam.com"), "conf-b-at-fabrikam-com");
  assertEquals(slugify("Region/A"), "Region-A");
  assertEquals(slugify("@@", "mailbox"), "at-at");
  assertEquals(slugify("///", "mailbox"), "mailbox");
});

Deno.test("slugify bounds long values and keeps them distinct with a hash", () => {
  const a = slugify(`${"x".repeat(60)}-one@example.com`);
  const b = slugify(`${"x".repeat(60)}-two@example.com`);
  assertEquals(a.length <= 48, true);
  assertEquals(b.length <= 48, true);
  assertEquals(a === b, false);
  assertEquals(/^x+-[0-9a-f]{8}$/.test(a), true);
});
