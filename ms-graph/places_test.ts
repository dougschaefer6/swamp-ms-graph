import { assertEquals, assertRejects } from "jsr:@std/assert@1.0.13";
import { model } from "./places.ts";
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

const listRooms = model.methods.listRooms.execute;
const getRoom = model.methods.getRoom.execute;
const ROOMS = "https://graph.microsoft.com/v1.0/places/microsoft.graph.room";

Deno.test("listRooms: pages /places/microsoft.graph.room and writes a projected list", async () => {
  const page2 = `${ROOMS}?$skiptoken=p2`;
  const m = mockGraph((c) =>
    c.url === page2
      ? {
        status: 200,
        body: {
          value: [{ displayName: "Room B", emailAddress: "b@example.com" }],
        },
      }
      : {
        status: 200,
        body: {
          value: [{
            displayName: "Room A",
            emailAddress: "a@example.com",
            "@odata.type": "#microsoft.graph.room",
          }],
          "@odata.nextLink": page2,
        },
      }
  );
  const { context, written } = makeContext();
  try {
    const r = await listRooms({ top: 25 }, context);
    assertEquals(m.calls.map((c) => c.url), [
      `${ROOMS}?$top=25&$select=displayName,emailAddress`,
      page2,
    ]);
    assertEquals(m.calls[0].method, "GET");
    assertEquals(written.length, 1);
    assertEquals(written[0].spec, "roomList");
    assertEquals(written[0].name, "list");
    assertEquals(written[0].data.count, 2);
    // Undeclared Graph properties are dropped from each room.
    assertEquals(written[0].data.rooms, [
      { displayName: "Room A", emailAddress: "a@example.com" },
      { displayName: "Room B", emailAddress: "b@example.com" },
    ]);
    model.resources.roomList.schema.strict().parse(written[0].data);
    assertEquals(r.dataHandles, [{ specName: "roomList", name: "list" }]);
  } finally {
    m.restore();
  }
});

Deno.test("listRooms: top is clamped to 1..100", async () => {
  const m = mockGraph(() => ({ status: 200, body: { value: [] } }));
  const { context } = makeContext();
  try {
    await listRooms({ top: 500 }, context);
    await listRooms({ top: 0 }, context);
    assertEquals(new URL(m.calls[0].url).searchParams.get("$top"), "100");
    assertEquals(new URL(m.calls[1].url).searchParams.get("$top"), "1");
  } finally {
    m.restore();
  }
});

Deno.test("listRooms: a 403 surfaces Graph's error and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 403,
    body: { error: { message: "Missing Place.Read.All" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => listRooms({ top: 100 }, context),
      Error,
      "HTTP 403: Missing Place.Read.All",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("getRoom: GETs /places/{idOrEmail} and normalizes detail", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      id: "p-1",
      displayName: "Conf B",
      emailAddress: "conf-b@example.com",
      capacity: 12,
      building: "HQ",
      floorNumber: 3,
      isWheelChairAccessible: true,
      phone: "555",
      nickname: "B",
      audioDeviceName: "Mic",
      videoDeviceName: "Cam",
      displayDeviceName: "TV",
      tags: ["av", 7],
      bookingType: "standard",
    },
  }));
  const { context, written } = makeContext();
  try {
    await getRoom({ idOrEmail: "conf-b@example.com" }, context);
    assertEquals(m.calls.length, 1);
    assertEquals(
      m.calls[0].url,
      "https://graph.microsoft.com/v1.0/places/conf-b%40example.com",
    );
    assertEquals(written[0].spec, "roomDetail");
    assertEquals(written[0].name, "conf-b-at-example-com");
    const d = written[0].data;
    assertEquals(d.capacity, 12);
    assertEquals(d.floorNumber, 3);
    assertEquals(d.isWheelChairAccessible, true);
    assertEquals(d.tags, ["av", "7"]);
    assertEquals("bookingType" in d, false);
    model.resources.roomDetail.schema.strict().parse(d);
  } finally {
    m.restore();
  }
});

Deno.test("getRoom: missing properties default instead of failing", async () => {
  const m = mockGraph(() => ({ status: 200, body: { id: "p-2" } }));
  const { context, written } = makeContext();
  try {
    await getRoom({ idOrEmail: "p-2" }, context);
    const d = written[0].data;
    assertEquals(d.capacity, 0);
    assertEquals(d.displayName, "");
    assertEquals(d.tags, []);
    model.resources.roomDetail.schema.strict().parse(d);
  } finally {
    m.restore();
  }
});

Deno.test("getRoom: a 404 surfaces and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 404,
    body: { error: { message: "Place not found" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => getRoom({ idOrEmail: "nope@example.com" }, context),
      Error,
      "HTTP 404: Place not found",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});
