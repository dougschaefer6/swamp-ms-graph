import { assertEquals, assertRejects } from "jsr:@std/assert@1.0.13";
import { model } from "./teams.ts";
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
const listChats = model.methods.listChats.execute as AnyExecute;
const listJoinedTeams = model.methods.listJoinedTeams.execute as AnyExecute;
const listChannels = model.methods.listChannels.execute as AnyExecute;
const listMessages = model.methods.listMessages.execute as AnyExecute;

const BASE = "https://graph.microsoft.com/v1.0";

/** Assert a 4xx from Graph rejects `run` and nothing is written. */
async function assertGraphErrorWritesNothing(
  run: (context: ReturnType<typeof makeContext>["context"]) => Promise<unknown>,
) {
  const m = mockGraph(() => ({
    status: 403,
    body: { error: { message: "Missing role permissions" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => run(context),
      Error,
      "HTTP 403: Missing role permissions",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
}

Deno.test("teams.listChats: pages a user's chats and writes each one projected", async () => {
  const page2 = `${BASE}/users/alice%40example.com/chats?$skiptoken=p2`;
  const m = mockGraph((c) =>
    c.url === page2
      ? {
        status: 200,
        body: { value: [{ id: "19:chat-2", chatType: "group" }] },
      }
      : {
        status: 200,
        body: {
          value: [{
            id: "19:chat-1",
            topic: "Acme planning",
            chatType: "oneOnOne",
            createdDateTime: "2026-01-01T00:00:00Z",
            lastUpdatedDateTime: "2026-01-02T00:00:00Z",
            webUrl: "https://teams.example.com/chat-1",
            tenantId: "00000000-0000-0000-0000-000000000000",
            viewpoint: { isHidden: false },
          }],
          "@odata.nextLink": page2,
        },
      }
  );
  const { context, written } = makeContext();
  try {
    await listChats({ userId: "alice@example.com", maxItems: 100 }, context);
    assertEquals(m.calls.map((c) => c.method), ["GET", "GET"]);
    assertEquals(
      m.calls[0].url,
      `${BASE}/users/alice%40example.com/chats?$top=50`,
    );
    assertEquals(m.calls[1].url, page2);
    assertEquals(written.map((w) => [w.spec, w.name]), [
      ["listSummary", "listChats-alice-at-example-com"],
      ["chat", "19-chat-1"],
      ["chat", "19-chat-2"],
    ]);
    model.resources.listSummary.schema.strict().parse(written[0].data);
    assertEquals(written[0].data.truncated, false);
    const chats = written.slice(1);
    assertEquals(chats[0].data.topic, "Acme planning");
    assertEquals("tenantId" in chats[0].data, false);
    assertEquals("viewpoint" in chats[0].data, false);
    for (const w of chats) model.resources.chat.schema.strict().parse(w.data);
  } finally {
    m.restore();
  }
});

Deno.test("teams.listChats: maxItems stops paging", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [{ id: "c1" }, { id: "c2" }],
      "@odata.nextLink": `${BASE}/users/u/chats?$skiptoken=more`,
    },
  }));
  const { context, written } = makeContext();
  try {
    await listChats({ userId: "u", maxItems: 1 }, context);
    assertEquals(m.calls.length, 1);
    assertEquals(written.map((w) => w.spec), ["listSummary", "chat"]);
    assertEquals(written[0].data.truncated, true);
  } finally {
    m.restore();
  }
});

Deno.test("teams.listChats: a Graph error rejects and writes nothing", async () => {
  await assertGraphErrorWritesNothing((context) =>
    listChats({ userId: "alice@example.com", maxItems: 5 }, context)
  );
});

Deno.test("teams.listJoinedTeams: GETs joinedTeams and writes each team", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [{
        id: "team-1",
        displayName: "Acme Engineering",
        description: "Placeholder team",
        isArchived: false,
        tenantId: "00000000-0000-0000-0000-000000000000",
      }],
    },
  }));
  const { context, written } = makeContext();
  try {
    await listJoinedTeams({ userId: "alice@example.com" }, context);
    assertEquals(m.calls.length, 1);
    assertEquals(m.calls[0].method, "GET");
    assertEquals(
      m.calls[0].url,
      `${BASE}/users/alice%40example.com/joinedTeams?$top=100`,
    );
    assertEquals(written.length, 1);
    assertEquals(written[0].spec, "team");
    assertEquals(written[0].name, "team-1");
    assertEquals(written[0].data.displayName, "Acme Engineering");
    assertEquals("tenantId" in written[0].data, false);
    model.resources.team.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

Deno.test("teams.listJoinedTeams: a Graph error rejects and writes nothing", async () => {
  await assertGraphErrorWritesNothing((context) =>
    listJoinedTeams({ userId: "alice@example.com" }, context)
  );
});

Deno.test("teams.listChannels: GETs a team's channels and writes each channel", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [{
        id: "19:general@thread.tacv2",
        displayName: "General",
        description: null,
        membershipType: "standard",
        email: "general@example.com",
        webUrl: "https://teams.example.com/general",
        createdDateTime: "2026-01-01T00:00:00Z",
        isFavoriteByDefault: true,
      }],
    },
  }));
  const { context, written } = makeContext();
  try {
    await listChannels({ teamId: "team/1" }, context);
    assertEquals(m.calls[0].url, `${BASE}/teams/team%2F1/channels`);
    assertEquals(written[0].spec, "channel");
    assertEquals(written[0].name, "19-general-at-thread-tacv2");
    assertEquals(written[0].data.membershipType, "standard");
    assertEquals("isFavoriteByDefault" in written[0].data, false);
    model.resources.channel.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

Deno.test("teams.listChannels: a Graph error rejects and writes nothing", async () => {
  await assertGraphErrorWritesNothing((context) =>
    listChannels({ teamId: "team-1" }, context)
  );
});

const CHAT_MESSAGE = {
  "@odata.etag": "1",
  id: "m1",
  messageType: "message",
  createdDateTime: "2026-01-02T10:00:00Z",
  from: { user: { id: "u1", displayName: "Bob Example" } },
  body: { contentType: "text", content: "Hello" },
  chatId: "19:chat-1",
  attachments: [],
  mentions: [],
  reactions: [{ reactionType: "like" }],
  policyViolation: null,
};

Deno.test("teams.listMessages: chatId reads chat messages, pages and projects", async () => {
  const page2 = `${BASE}/chats/19%3Achat-1/messages?$skiptoken=p2`;
  const m = mockGraph((c) =>
    c.url === page2
      ? { status: 200, body: { value: [{ ...CHAT_MESSAGE, id: "m2" }] } }
      : {
        status: 200,
        body: { value: [CHAT_MESSAGE], "@odata.nextLink": page2 },
      }
  );
  const { context, written } = makeContext();
  try {
    await listMessages({ chatId: "19:chat-1", maxItems: 50 }, context);
    assertEquals(m.calls[0].url, `${BASE}/chats/19%3Achat-1/messages?$top=50`);
    assertEquals(m.calls[1].url, page2);
    assertEquals(written.length, 1);
    assertEquals(written[0].spec, "messageList");
    assertEquals(written[0].name, "chat-19-chat-1");
    const d = written[0].data;
    assertEquals(d.source, "chat-19:chat-1");
    assertEquals(d.count, 2);
    assertEquals(d.truncated, false);
    const msgs = d.messages as Array<Record<string, unknown>>;
    assertEquals(msgs[0].body, { contentType: "text", content: "Hello" });
    assertEquals("reactions" in msgs[0], false);
    assertEquals("@odata.etag" in msgs[0], false);
    model.resources.messageList.schema.strict().parse(d);
    for (const x of msgs) {
      model.resources.messageList.schema.shape.messages.element.strict()
        .parse(x);
    }
  } finally {
    m.restore();
  }
});

Deno.test("teams.listMessages: hitting maxItems with more pages marks the snapshot truncated", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [CHAT_MESSAGE, { ...CHAT_MESSAGE, id: "m2" }],
      "@odata.nextLink": `${BASE}/chats/19%3Achat-1/messages?$skiptoken=more`,
    },
  }));
  const { context, written } = makeContext();
  try {
    await listMessages({ chatId: "19:chat-1", maxItems: 2 }, context);
    assertEquals(m.calls.length, 1);
    assertEquals(written[0].data.count, 2);
    assertEquals(written[0].data.truncated, true);
  } finally {
    m.restore();
  }
});

Deno.test("teams.listMessages: teamId + channelId reads channel messages", async () => {
  const m = mockGraph(() => ({ status: 200, body: { value: [CHAT_MESSAGE] } }));
  const { context, written } = makeContext();
  try {
    await listMessages(
      { teamId: "team-1", channelId: "19:general", maxItems: 50 },
      context,
    );
    assertEquals(
      m.calls[0].url,
      `${BASE}/teams/team-1/channels/19%3Ageneral/messages?$top=50`,
    );
    assertEquals(written[0].data.source, "channel-19:general");
    assertEquals(written[0].name, "channel-19-general");
  } finally {
    m.restore();
  }
});

Deno.test("teams.listMessages: neither chatId nor teamId+channelId is refused before any call", async () => {
  const m = mockGraph(() => ({ status: 200, body: { value: [] } }));
  const { context, written } = makeContext();
  try {
    for (const args of [{ maxItems: 5 }, { teamId: "team-1", maxItems: 5 }]) {
      await assertRejects(
        () => listMessages(args, context),
        Error,
        "requires either chatId, or both teamId and channelId",
      );
    }
    assertEquals(m.calls.length, 0);
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("teams.listMessages: a Graph error rejects and writes nothing", async () => {
  await assertGraphErrorWritesNothing((context) =>
    listMessages({ chatId: "19:chat-1", maxItems: 5 }, context)
  );
});
