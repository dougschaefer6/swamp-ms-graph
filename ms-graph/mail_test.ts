import { assert, assertEquals, assertRejects } from "jsr:@std/assert@1.0.13";
import { model } from "./mail.ts";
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
  respond: (
    call: Call,
  ) => {
    status: number;
    body?: unknown;
    raw?: string;
    headers?: Record<string, string>;
  },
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
    const payload = r.raw ??
      (r.body === undefined ? null : JSON.stringify(r.body));
    return Promise.resolve(
      new Response(payload, { status: r.status, headers: r.headers }),
    );
  }) as typeof fetch;
  return { calls, restore: () => (globalThis.fetch = original) };
}

function makeContext() {
  const written: Array<
    { spec: string; name: string; data: Record<string, unknown> }
  > = [];
  const files: Array<{
    spec: string;
    name: string;
    opts: { contentType: string; tags?: Record<string, string> };
    bytes?: Uint8Array;
  }> = [];
  const infos: string[] = [];
  return {
    written,
    files,
    infos,
    context: {
      globalArgs: GLOBAL_ARGS,
      logger: {
        info: (msg: string) => {
          infos.push(msg);
        },
        warning: () => {},
      },
      writeResource: (
        spec: string,
        name: string,
        data: Record<string, unknown>,
      ) => {
        written.push({ spec, name, data });
        return Promise.resolve({ specName: spec, name });
      },
      createFileWriter: (
        spec: string,
        name: string,
        opts: { contentType: string; tags?: Record<string, string> },
      ) => {
        const entry: (typeof files)[number] = { spec, name, opts };
        files.push(entry);
        return {
          writeAll: (bytes: Uint8Array) => {
            entry.bytes = bytes;
            return Promise.resolve({ specName: spec, name });
          },
        };
      },
    },
  };
}

// deno-lint-ignore no-explicit-any
type AnyExecute = (args: any, context: any) => Promise<unknown>;
const listMessages = model.methods.listMessages.execute as AnyExecute;
const getMessage = model.methods.getMessage.execute as AnyExecute;
const getMimeContent = model.methods.getMimeContent.execute as AnyExecute;

const BASE = "https://graph.microsoft.com/v1.0";
const SELECT = "id,subject,from,toRecipients,receivedDateTime,sentDateTime," +
  "isRead,hasAttachments,importance,bodyPreview,webLink";
const MSG = {
  "@odata.etag": 'W/"1"',
  id: "msg-1",
  subject: "Quarterly review",
  from: { emailAddress: { name: "Bob Example", address: "bob@example.com" } },
  toRecipients: [{ emailAddress: { address: "alice@example.com" } }],
  receivedDateTime: "2026-01-02T10:00:00Z",
  sentDateTime: "2026-01-02T09:59:00Z",
  isRead: false,
  hasAttachments: false,
  importance: "normal",
  bodyPreview: "Hello",
  webLink: "https://outlook.example.com/msg-1",
};

Deno.test("mail.listMessages: selects, orders, filters, pages and projects", async () => {
  const page2 = `${BASE}/users/alice%40example.com/messages?$skiptoken=p2`;
  const m = mockGraph((c) =>
    c.url === page2
      ? { status: 200, body: { value: [{ ...MSG, id: "msg-2" }] } }
      : { status: 200, body: { value: [MSG], "@odata.nextLink": page2 } }
  );
  const { context, written, infos } = makeContext();
  try {
    await listMessages(
      { userId: "alice@example.com", filter: "isRead eq false", maxItems: 50 },
      context,
    );
    assertEquals(m.calls.length, 2);
    assertEquals(m.calls[0].method, "GET");
    const first = new URL(m.calls[0].url);
    assertEquals(first.pathname, "/v1.0/users/alice%40example.com/messages");
    assertEquals(first.searchParams.get("$select"), SELECT);
    assertEquals(first.searchParams.get("$orderby"), "receivedDateTime desc");
    assertEquals(first.searchParams.get("$top"), "50");
    // The $orderby property leads the $filter, or Graph returns
    // InefficientFilter; the caller's clause is kept, parenthesised.
    assertEquals(
      first.searchParams.get("$filter"),
      "receivedDateTime ge 1900-01-01T00:00:00Z and (isRead eq false)",
    );
    assertEquals(m.calls[1].url, page2);
    assertEquals(written.length, 1);
    assertEquals(written[0].spec, "messageList");
    assertEquals(written[0].name, "alice-at-example-com");
    const d = written[0].data;
    assertEquals(d.userId, "alice@example.com");
    assertEquals(d.count, 2);
    const msgs = d.messages as Array<Record<string, unknown>>;
    assertEquals(msgs.map((x) => x.id), ["msg-1", "msg-2"]);
    assertEquals(msgs[0].subject, "Quarterly review");
    assertEquals("@odata.etag" in msgs[0], false);
    model.resources.messageList.schema.strict().parse(d);
    for (const x of msgs) {
      model.resources.messageList.schema.shape.messages.element.strict()
        .parse(x);
    }
    assertEquals(d.truncated, false);
    assert(!infos.some((i) => i.includes("TRUNCATED")));
  } finally {
    m.restore();
  }
});

Deno.test("mail.listMessages: a filter already leading with receivedDateTime is sent unchanged; no filter sends none", async () => {
  const m = mockGraph(() => ({ status: 200, body: { value: [] } }));
  const { context, infos } = makeContext();
  try {
    await listMessages({
      userId: "alice@example.com",
      filter: "receivedDateTime ge 2026-01-01T00:00:00Z and importance eq 'high'",
      maxItems: 5,
    }, context);
    assertEquals(
      new URL(m.calls[0].url).searchParams.get("$filter"),
      "receivedDateTime ge 2026-01-01T00:00:00Z and importance eq 'high'",
    );
    await listMessages({ userId: "alice@example.com", maxItems: 5 }, context);
    assertEquals(new URL(m.calls[1].url).searchParams.has("$filter"), false);
    // The entry line names the mailbox, filter and cap before any request.
    assert(infos[0].startsWith("Listing messages in"));
  } finally {
    m.restore();
  }
});

Deno.test("mail.listMessages: hitting maxItems logs a truncation notice", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [MSG, { ...MSG, id: "msg-2" }],
      "@odata.nextLink": `${BASE}/users/x/messages?$skiptoken=more`,
    },
  }));
  const { context, written, infos } = makeContext();
  try {
    await listMessages({ userId: "alice@example.com", maxItems: 2 }, context);
    assertEquals(m.calls.length, 1);
    assert(!m.calls[0].url.includes("$filter"));
    assertEquals(written[0].data.count, 2);
    assertEquals(written[0].data.truncated, true);
    assert(infos.some((i) => i.startsWith("WARNING: TRUNCATED at maxItems")));
  } finally {
    m.restore();
  }
});

Deno.test("mail.listMessages: a 403 rejects and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 403,
    body: { error: { message: "Access is denied" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => listMessages({ userId: "alice@example.com", maxItems: 5 }, context),
      Error,
      "HTTP 403: Access is denied",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("mail.getMessage: GETs one message and writes the declared fields with body", async () => {
  const full = {
    ...MSG,
    body: { contentType: "html", content: "<p>Hello</p>" },
    sender: { emailAddress: { address: "bob@example.com" } },
    ccRecipients: [],
    internetMessageId: "<id-1@example.com>",
    conversationId: "conv-1",
    flag: { flagStatus: "notFlagged" },
    inferenceClassification: "focused",
  };
  const m = mockGraph(() => ({ status: 200, body: full }));
  const { context, written } = makeContext();
  try {
    await getMessage(
      { userId: "alice@example.com", messageId: "msg/1" },
      context,
    );
    assertEquals(m.calls[0].method, "GET");
    assertEquals(
      m.calls[0].url,
      `${BASE}/users/alice%40example.com/messages/msg%2F1`,
    );
    assertEquals(written[0].spec, "message");
    assertEquals(written[0].name, "alice-at-example-com-msg-1");
    const d = written[0].data;
    assertEquals(d.body, { contentType: "html", content: "<p>Hello</p>" });
    assertEquals(d.internetMessageId, "<id-1@example.com>");
    assertEquals("flag" in d, false);
    assertEquals("inferenceClassification" in d, false);
    model.resources.message.schema.strict().parse(d);
  } finally {
    m.restore();
  }
});

Deno.test("mail.getMessage: a 404 rejects and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 404,
    body: { error: { message: "The specified object was not found" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () =>
        getMessage({ userId: "alice@example.com", messageId: "x" }, context),
      Error,
      "HTTP 404",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("mail.getMimeContent: downloads $value bytes and labels text/plain as message/rfc822", async () => {
  const eml = "Received: from mx.example.com\r\nSubject: Hi\r\n\r\nBody";
  const m = mockGraph(() => ({
    status: 200,
    raw: eml,
    headers: { "content-type": "text/plain; charset=utf-8" },
  }));
  const { context, files, written } = makeContext();
  try {
    const r = await getMimeContent(
      { userId: "alice@example.com", messageId: "msg-1" },
      context,
    ) as { dataHandles: unknown[] };
    assertEquals(
      m.calls[0].url,
      `${BASE}/users/alice%40example.com/messages/msg-1/$value`,
    );
    assertEquals(m.calls[0].headers.Authorization, "Bearer tok");
    assertEquals(files.length, 1);
    assertEquals(files[0].spec, "messageMime");
    assertEquals(files[0].name, "alice-at-example-com-msg-1");
    assertEquals(files[0].opts.contentType, "message/rfc822");
    assertEquals(files[0].opts.tags, {
      userId: "alice@example.com",
      messageId: "msg-1",
    });
    assertEquals(new TextDecoder().decode(files[0].bytes), eml);
    assertEquals(written.length, 0);
    assertEquals(r.dataHandles, [{
      specName: "messageMime",
      name: "alice-at-example-com-msg-1",
    }]);
  } finally {
    m.restore();
  }
});

Deno.test("mail.getMimeContent: resultName names the artifact and other content types pass through", async () => {
  const m = mockGraph(() => ({
    status: 200,
    raw: "x",
    headers: { "content-type": "message/rfc822" },
  }));
  const { context, files } = makeContext();
  try {
    await getMimeContent(
      {
        userId: "alice@example.com",
        messageId: "msg-1",
        resultName: "evidence 01",
      },
      context,
    );
    assertEquals(files[0].name, "evidence-01");
    assertEquals(files[0].opts.contentType, "message/rfc822");
  } finally {
    m.restore();
  }
});

Deno.test("mail.getMimeContent: a download failure rejects and writes no file", async () => {
  const m = mockGraph(() => ({ status: 404, raw: "ErrorItemNotFound" }));
  const { context, files } = makeContext();
  try {
    await assertRejects(
      () =>
        getMimeContent(
          { userId: "alice@example.com", messageId: "gone" },
          context,
        ),
      Error,
      "HTTP 404: ErrorItemNotFound",
    );
    assertEquals(files.length, 0);
  } finally {
    m.restore();
  }
});
