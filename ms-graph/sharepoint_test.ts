import { assert, assertEquals, assertRejects } from "jsr:@std/assert@1.0.13";
import { model } from "./sharepoint.ts";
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
  siteHostPath: "contoso.sharepoint.com:/sites/Documents",
};

const G = "https://graph.microsoft.com/v1.0";
const SITE_URL = `${G}/sites/contoso.sharepoint.com:/sites/Documents`;
const SID = "site-0001";
const SELECT =
  "$select=id,name,folder,file,size,lastModifiedDateTime,webUrl,parentReference";

interface Call {
  method: string;
  url: string;
  headers: Record<string, string>;
  body: unknown;
}

interface Reply {
  status: number;
  body?: unknown;
  /** Raw bytes for content downloads, sent instead of a JSON body. */
  raw?: Uint8Array<ArrayBuffer>;
  contentType?: string;
}

/**
 * Replace fetch with a router. Token requests get a canned token; every Graph
 * request is recorded and answered by `respond`. Returns the recorded calls and
 * a restore function.
 */
function mockGraph(
  respond: (call: Call) => Reply,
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
      url: decodeURI(url),
      headers: (init?.headers ?? {}) as Record<string, string>,
      body: init?.body ? JSON.parse(String(init.body)) : undefined,
    };
    calls.push(call);
    const r = respond(call);
    if (r.raw) {
      return Promise.resolve(
        new Response(r.raw, {
          status: r.status,
          headers: { "content-type": r.contentType ?? "" },
        }),
      );
    }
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
  const files: Array<{
    spec: string;
    name: string;
    opts: { contentType: string; tags?: Record<string, string> };
    bytes?: Uint8Array;
  }> = [];
  const warnings: string[] = [];
  const infos: string[] = [];
  return {
    written,
    files,
    warnings,
    infos,
    context: {
      globalArgs: GLOBAL_ARGS,
      logger: {
        info: (m: string) => {
          infos.push(m);
        },
        warning: (m: string) => {
          warnings.push(m);
        },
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

function driveItem(id: string, name: string, folder = false) {
  return {
    id,
    name,
    ...(folder ? { folder: { childCount: 1 } } : { file: {}, size: 42 }),
    lastModifiedDateTime: "2026-01-01T00:00:00Z",
    webUrl: `https://contoso.sharepoint.com/${name}`,
    parentReference: { path: "/drive/root:" },
    "@microsoft.graph.downloadUrl": "https://example.com/should-not-persist",
  };
}

const R = model.resources;
const { getSite, listFolder, searchDriveItems, downloadDriveItem } =
  model.methods;

Deno.test("getSite: resolves the configured host:path and writes declared fields only", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#sites",
      id: SID,
      name: "Documents",
      displayName: "Documents",
      webUrl: "https://contoso.sharepoint.com/sites/Documents",
      siteCollection: { hostname: "contoso.sharepoint.com" },
    },
  }));
  const { context, written } = makeContext();
  try {
    const r = await getSite.execute({}, context);
    assertEquals(m.calls.length, 1);
    assertEquals(m.calls[0].method, "GET");
    assertEquals(m.calls[0].url, SITE_URL);
    assertEquals(m.calls[0].headers.Authorization, "Bearer tok");
    assertEquals(written[0].spec, "site");
    assertEquals(written[0].name, "Documents");
    assertEquals(written[0].data, {
      id: SID,
      name: "Documents",
      displayName: "Documents",
      webUrl: "https://contoso.sharepoint.com/sites/Documents",
    });
    R.site.schema.strict().parse(written[0].data);
    assertEquals(r.dataHandles, [{ specName: "site", name: "Documents" }]);
  } finally {
    m.restore();
  }
});

Deno.test("getSite: a 403 surfaces Graph's error and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 403,
    body: { error: { message: "Access denied" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => getSite.execute({}, context),
      Error,
      "HTTP 403: Access denied",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("listFolder: encodes the path, pages children and slims each item", async () => {
  const first =
    `${G}/sites/${SID}/drive/root:/Region/A/Acme Corporation:/children?${SELECT}&$top=999`;
  const second = `${G}/sites/${SID}/drive/root:/x:/children?$skiptoken=p2`;
  const m = mockGraph((c) => {
    if (c.url === SITE_URL) return { status: 200, body: { id: SID } };
    if (c.url === first) {
      return {
        status: 200,
        body: {
          value: [driveItem("i1", "Sub", true)],
          "@odata.nextLink": second,
        },
      };
    }
    if (c.url === second) {
      return { status: 200, body: { value: [driveItem("i2", "a.pdf")] } };
    }
    return { status: 599, body: "unexpected" };
  });
  const { context, written } = makeContext();
  try {
    await listFolder.execute(
      { path: "/Region/A/Acme Corporation/", maxItems: 999 },
      context,
    );
    assertEquals(m.calls.map((c) => c.url), [SITE_URL, first, second]);
    // The raw path segment is percent-encoded on the wire.
    assertEquals(
      m.calls[1].url.includes("Acme Corporation"),
      true,
    );
    assertEquals(written[0].spec, "folderListing");
    assertEquals(written[0].name, "Region-A-Acme-Corporation");
    assertEquals(written[0].data.count, 2);
    assertEquals(written[0].data.truncated, false);
    assertEquals(written[0].data.items, [
      {
        id: "i1",
        name: "Sub",
        isFolder: true,
        size: null,
        lastModified: "2026-01-01T00:00:00Z",
        webUrl: "https://contoso.sharepoint.com/Sub",
        parentPath: "/drive/root:",
      },
      {
        id: "i2",
        name: "a.pdf",
        isFolder: false,
        size: 42,
        lastModified: "2026-01-01T00:00:00Z",
        webUrl: "https://contoso.sharepoint.com/a.pdf",
        parentPath: "/drive/root:",
      },
    ]);
    R.folderListing.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

Deno.test("listFolder: empty path lists the library root and honours maxItems", async () => {
  const m = mockGraph((c) => {
    if (c.url === SITE_URL) return { status: 200, body: { id: SID } };
    return {
      status: 200,
      body: { value: [driveItem("i1", "a"), driveItem("i2", "b")] },
    };
  });
  const { context, written } = makeContext();
  try {
    await listFolder.execute({ path: "", maxItems: 1 }, context);
    assertEquals(
      m.calls[1].url,
      `${G}/sites/${SID}/drive/root/children?${SELECT}&$top=999`,
    );
    assertEquals(written[0].name, "root");
    assertEquals(written[0].data.count, 1);
    // One child was left unread on the page, so the listing is a floor.
    assertEquals(written[0].data.truncated, true);
  } finally {
    m.restore();
  }
});

Deno.test("listFolder: a failed children read rejects and writes nothing", async () => {
  const m = mockGraph((c) =>
    c.url === SITE_URL
      ? { status: 200, body: { id: SID } }
      : { status: 404, body: { error: { message: "itemNotFound" } } }
  );
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => listFolder.execute({ path: "missing", maxItems: 10 }, context),
      Error,
      "HTTP 404: itemNotFound",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("searchDriveItems: graph strategy builds a scoped search(q=) with escaped quotes", async () => {
  const m = mockGraph((c) => {
    if (c.url === SITE_URL) return { status: 200, body: { id: SID } };
    return { status: 200, body: { value: [driveItem("h1", "O'Brien.pdf")] } };
  });
  const { context, written } = makeContext();
  try {
    await searchDriveItems.execute(
      {
        query: "O'Brien",
        scopePath: "Projects/Acme",
        maxItems: 50,
        strategy: "graph",
        maxScan: 2000,
      },
      context,
    );
    assertEquals(
      m.calls[1].url,
      `${G}/sites/${SID}/drive/root:/Projects/Acme:/search(q='O''Brien')?${SELECT}&$top=200`,
    );
    assertEquals(written[0].spec, "searchResult");
    assertEquals(written[0].name, "O-Brien-Projects-Acme");
    assertEquals(written[0].data.matchedOn, "content+name");
    assertEquals(written[0].data.truncated, false);
    assertEquals(written[0].data.count, 1);
    assertEquals(written[0].data.scopePath, "Projects/Acme");
    R.searchResult.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

Deno.test("searchDriveItems: graph search capped by maxItems with more pages is truncated", async () => {
  const m = mockGraph((c) => {
    if (c.url === SITE_URL) return { status: 200, body: { id: SID } };
    return {
      status: 200,
      body: {
        value: [driveItem("h1", "a.pdf"), driveItem("h2", "b.pdf")],
        "@odata.nextLink": `${G}/sites/${SID}/drive/root/search?$skiptoken=p2`,
      },
    };
  });
  const { context, written, infos } = makeContext();
  try {
    await searchDriveItems.execute(
      { query: "a", maxItems: 2, strategy: "graph", maxScan: 2000 },
      context,
    );
    assertEquals(m.calls.length, 2);
    assertEquals(written[0].data.count, 2);
    assertEquals(written[0].data.truncated, true);
    assert(infos.some((i) => i.startsWith("Search '{q}' matched")));
  } finally {
    m.restore();
  }
});

Deno.test("searchDriveItems: graph strategy fails loudly instead of falling back", async () => {
  const m = mockGraph((c) =>
    c.url === SITE_URL ? { status: 200, body: { id: SID } } : {
      status: 500,
      body: { error: { message: "General exception while processing" } },
    }
  );
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () =>
        searchDriveItems.execute(
          { query: "x", maxItems: 50, strategy: "graph", maxScan: 2000 },
          context,
        ),
      Error,
      "HTTP 500",
    );
    assertEquals(written.length, 0);
    assertEquals(m.calls.length, 2);
  } finally {
    m.restore();
  }
});

Deno.test("searchDriveItems: auto falls back to a name-only walk on a search 500", async () => {
  const rootChildren =
    `${G}/sites/${SID}/drive/root/children?${SELECT}&$top=999`;
  const subChildren =
    `${G}/sites/${SID}/drive/root:/Projects:/children?${SELECT}&$top=999`;
  const m = mockGraph((c) => {
    if (c.url === SITE_URL) return { status: 200, body: { id: SID } };
    if (c.url.includes("/search(")) {
      return { status: 500, body: { error: { message: "General exception" } } };
    }
    if (c.url === rootChildren) {
      return {
        status: 200,
        body: {
          value: [
            driveItem("f1", "Projects", true),
            driveItem("d1", "notes.txt"),
          ],
        },
      };
    }
    if (c.url === subChildren) {
      return {
        status: 200,
        body: { value: [driveItem("d2", "12-3456 Quote.pdf")] },
      };
    }
    return { status: 599, body: "unexpected" };
  });
  const { context, written, warnings, infos } = makeContext();
  try {
    await searchDriveItems.execute(
      { query: "QUOTE", maxItems: 50, strategy: "auto", maxScan: 2000 },
      context,
    );
    // Operator notices ride info with a WARNING: prefix; warning level is
    // hidden at swamp's default log level.
    assertEquals(warnings.length, 0);
    assert(
      infos.some((i) => i.startsWith("WARNING: Graph drive search failed")),
    );
    assertEquals(written[0].data.matchedOn, "name");
    assertEquals(written[0].data.truncated, false);
    assertEquals(written[0].data.scopePath, "");
    assertEquals(
      (written[0].data.items as Array<{ id: string }>).map((i) => i.id),
      ["d2"],
    );
    assertEquals(written[0].name, "QUOTE-site");
    R.searchResult.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

Deno.test("searchDriveItems: walk flags truncation when maxScan stops it with folders queued", async () => {
  const m = mockGraph((c) => {
    if (c.url === SITE_URL) return { status: 200, body: { id: SID } };
    return {
      status: 200,
      body: {
        value: [
          driveItem("f1", "A", true),
          driveItem("f2", "B", true),
          driveItem("f3", "C", true),
        ],
      },
    };
  });
  const { context, written } = makeContext();
  try {
    await searchDriveItems.execute(
      { query: "zzz", maxItems: 50, strategy: "walk", maxScan: 2 },
      context,
    );
    // walk skips Graph search entirely
    assertEquals(m.calls.some((c) => c.url.includes("/search(")), false);
    assertEquals(written[0].data.truncated, true);
    assertEquals(written[0].data.count, 0);
  } finally {
    m.restore();
  }
});

Deno.test("downloadDriveItem: GETs :/content and persists the bytes as a file artifact", async () => {
  const bytes = new Uint8Array([1, 2, 3, 4]);
  const m = mockGraph((c) => {
    if (c.url === SITE_URL) return { status: 200, body: { id: SID } };
    return { status: 200, raw: bytes, contentType: "application/pdf" };
  });
  const { context, files, written } = makeContext();
  try {
    const r = await downloadDriveItem.execute(
      { path: "Projects/Acme/signed quote.pdf" },
      context,
    );
    assertEquals(
      m.calls[1].url,
      `${G}/sites/${SID}/drive/root:/Projects/Acme/signed quote.pdf:/content`,
    );
    assertEquals(written.length, 0);
    assertEquals(files.length, 1);
    assertEquals(files[0].spec, "document");
    assertEquals(files[0].name, "signed-quote-pdf");
    assertEquals(files[0].opts.contentType, "application/pdf");
    assertEquals(files[0].opts.tags, {
      path: "Projects/Acme/signed quote.pdf",
      filename: "signed quote.pdf",
    });
    assertEquals(files[0].bytes, bytes);
    assertEquals(r.dataHandles, [
      { specName: "document", name: "signed-quote-pdf" },
    ]);
  } finally {
    m.restore();
  }
});

Deno.test("downloadDriveItem: resultName names the artifact", async () => {
  const m = mockGraph((c) =>
    c.url === SITE_URL
      ? { status: 200, body: { id: SID } }
      : { status: 200, raw: new Uint8Array([9]) }
  );
  const { context, files } = makeContext();
  try {
    await downloadDriveItem.execute(
      { path: "a/b.docx", resultName: "Acme Contract" },
      context,
    );
    assertEquals(files[0].name, "Acme-Contract");
  } finally {
    m.restore();
  }
});

Deno.test("downloadDriveItem: a 404 surfaces and no file is written", async () => {
  const m = mockGraph((c) =>
    c.url === SITE_URL
      ? { status: 200, body: { id: SID } }
      : { status: 404, body: { error: { message: "itemNotFound" } } }
  );
  const { context, files } = makeContext();
  try {
    await assertRejects(
      () => downloadDriveItem.execute({ path: "missing.pdf" }, context),
      Error,
      "HTTP 404",
    );
    assertEquals(files.length, 0);
  } finally {
    m.restore();
  }
});
