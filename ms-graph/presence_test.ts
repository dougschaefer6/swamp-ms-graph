import { assertEquals, assertRejects } from "jsr:@std/assert@1.0.13";
import { model } from "./presence.ts";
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

const getPresence = model.methods.getPresence.execute;

Deno.test("getPresence: GETs /users/{id}/presence and writes availability", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: { id: "u-1", availability: "Busy", activity: "InAMeeting" },
  }));
  const { context, written } = makeContext();
  try {
    const r = await getPresence({ userId: "alice@example.com" }, context);
    assertEquals(m.calls.length, 1);
    assertEquals(m.calls[0].method, "GET");
    assertEquals(
      m.calls[0].url,
      "https://graph.microsoft.com/v1.0/users/alice%40example.com/presence",
    );
    assertEquals(m.calls[0].headers.Authorization, "Bearer tok");
    assertEquals(written.length, 1);
    assertEquals(written[0].spec, "presence");
    assertEquals(written[0].name, "alice-at-example-com");
    assertEquals(written[0].data.id, "u-1");
    assertEquals(written[0].data.availability, "Busy");
    assertEquals(written[0].data.activity, "InAMeeting");
    // The resource is closed: every written key is declared.
    model.resources.presence.schema.strict().parse(written[0].data);
    assertEquals(r.dataHandles, [{ specName: "presence", name: "alice-at-example-com" }]);
  } finally {
    m.restore();
  }
});

Deno.test("getPresence: falls back to the userId when Graph omits id", async () => {
  const m = mockGraph(() => ({ status: 200, body: {} }));
  const { context, written } = makeContext();
  try {
    await getPresence({ userId: "u-2" }, context);
    assertEquals(written[0].data.id, "u-2");
    assertEquals(written[0].data.availability, "");
  } finally {
    m.restore();
  }
});

Deno.test("getPresence: a 403 surfaces Graph's error and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 403,
    body: { error: { code: "Forbidden", message: "Missing Presence.Read.All" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => getPresence({ userId: "alice@example.com" }, context),
      Error,
      "HTTP 403: Missing Presence.Read.All",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});
