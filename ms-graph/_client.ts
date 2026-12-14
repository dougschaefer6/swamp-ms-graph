import { z } from "npm:zod@4.3.6";

/**
 * Shared client, schema, and context types for the `@dougschaefer/ms-graph-*`
 * model family.
 *
 * This is the broad Microsoft Graph extension for the org catalog. All nine
 * model types (calendar, places, users, groups, mail, teams, presence,
 * sharepoint, intune) share this one client: token acquisition, in-memory token
 * caching, a low-level Graph REST request helper, an automatic
 * `@odata.nextLink` paging helper, and a raw-bytes downloader for file content.
 *
 * Authentication: app-only client-credentials flow against Microsoft Graph v1.0,
 * using an Entra app registration whose application permissions are admin-consented.
 *
 * Credentials are resolved from a local vault and passed in as the model's
 * globalArguments (extensions have NO vault API in model context — the workflow or
 * the model instance definition supplies them via CEL):
 *   client_id:     ${{ vault.get(<vault>, client_id) }}
 *   client_secret: ${{ vault.get(<vault>, client_secret) }}
 *   tenant_id:     ${{ vault.get(<vault>, tenant_id) }}
 *
 * Plain `fetch` is used throughout — no native-addon npm libs (those break
 * `deno bundle`). Model entry files export ONLY `model`; every helper lives here
 * so deno-doc fast-check passes on each entry .ts.
 */

/** Microsoft Graph v1.0 base URL. */
export const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

/**
 * Microsoft Graph beta base URL.
 *
 * Used only where a resource has no v1.0 equivalent — chiefly parts of the
 * Intune `deviceManagement` surface (settings-catalog configuration policies,
 * remediation health scripts, on-demand remediation). Beta resources are not
 * covered by Graph's API contract: shapes can change without notice, so any
 * method built on this base should tolerate missing fields rather than assume
 * them.
 */
export const GRAPH_BETA = "https://graph.microsoft.com/beta";

/**
 * GlobalArgs shared by every `@dougschaefer/ms-graph-*` model: one Entra app
 * registration targeting Microsoft Graph via app-only client credentials.
 */
export const MsGraphGlobalArgsSchema = z.object({
  clientId: z.string().describe(
    "Entra app registration client ID. Use: ${{ vault.get(<vault>, client_id) }}",
  ),
  clientSecret: z.string().meta({ sensitive: true }).describe(
    "Entra app registration client secret. Use: ${{ vault.get(<vault>, client_secret) }}",
  ),
  tenantId: z.string().describe(
    "Entra tenant ID. Use: ${{ vault.get(<vault>, tenant_id) }}",
  ),
  timezone: z.string().default("Eastern Standard Time").describe(
    "IANA or Windows timezone name sent as the Prefer: outlook.timezone header on calendarView calls",
  ),
  timeoutMs: z.number().int().default(30000).describe(
    "Per-request timeout in milliseconds",
  ),
});

/** Resolved connection + credentials for one Graph app registration. */
export type MsGraphGlobalArgs = z.infer<typeof MsGraphGlobalArgsSchema>;

/** Minimal shape of the swamp method context this model family uses. */
export interface MethodContext {
  globalArgs: MsGraphGlobalArgs;
  logger: {
    info: (msg: string, props?: Record<string, unknown>) => void;
    warning: (msg: string, props?: Record<string, unknown>) => void;
  };
  writeResource: (
    spec: string,
    instance: string,
    data: Record<string, unknown>,
  ) => Promise<DataHandle>;
}

/** Reference returned by `writeResource`, returned from a method's execute. */
export interface DataHandle {
  name: string;
  specName: string;
}

/** Normalized calendar meeting/event returned by the calendar model methods. */
export interface CalendarEvent {
  subject: string;
  start: string;
  end: string;
  isAllDay: boolean;
  organizer: { name: string; email: string };
  attendees: Array<{ name: string; email: string; type: string }>;
  attendeeCount: number;
}

/** Coerce any value to a string, treating null/undefined as "". */
export function str(v: unknown): string {
  return v === undefined || v === null ? "" : String(v);
}

/** Map a raw Graph event object to the normalized {@link CalendarEvent} shape. */
export function mapEvent(raw: unknown): CalendarEvent {
  const e = (raw ?? {}) as Record<string, unknown>;
  const startObj = (e.start ?? {}) as Record<string, unknown>;
  const endObj = (e.end ?? {}) as Record<string, unknown>;
  const orgObj = (e.organizer ?? {}) as Record<string, unknown>;
  const orgEmail = (orgObj.emailAddress ?? {}) as Record<string, unknown>;
  const rawAttendees = Array.isArray(e.attendees) ? e.attendees : [];
  const attendees = rawAttendees.map((a: unknown) => {
    const att = (a ?? {}) as Record<string, unknown>;
    const email = (att.emailAddress ?? {}) as Record<string, unknown>;
    return {
      name: str(email.name),
      email: str(email.address),
      type: str(att.type),
    };
  });
  return {
    subject: str(e.subject),
    start: str(startObj.dateTime),
    end: str(endObj.dateTime),
    isAllDay: Boolean(e.isAllDay),
    organizer: {
      name: str(orgEmail.name),
      email: str(orgEmail.address),
    },
    attendees,
    attendeeCount: attendees.length,
  };
}

/**
 * In-memory token cache (single-process lifetime), keyed by
 * `tenantId|clientId` so two app registrations or two tenants used in one
 * process never share a token.
 */
const _tokenCache = new Map<string, { token: string; expiresAt: number }>();

/** Clear the in-memory token cache. Exported for tests. */
export function clearTokenCache(): void {
  _tokenCache.clear();
}

/**
 * Retry policy for idempotent Graph requests that come back 429 or 5xx.
 * `sleep` is a seam so tests can run without real delays; `maxRetries` bounds
 * the attempts after the first one.
 */
export const retryPolicy = {
  maxRetries: 3,
  baseDelayMs: 1000,
  maxDelayMs: 60000,
  sleep: (ms: number): Promise<void> =>
    new Promise((resolve) => setTimeout(resolve, ms)),
};

/** HTTP verbs that are safe to retry (never POST or PATCH). */
const IDEMPOTENT_METHODS = new Set(["GET", "HEAD", "PUT", "DELETE"]);

/**
 * Delay before the next retry: Retry-After (seconds or HTTP date) when the
 * response carries one, otherwise exponential backoff; capped at maxDelayMs.
 */
function retryDelayMs(res: Response, attempt: number): number {
  const header = res.headers.get("retry-after");
  let ms = retryPolicy.baseDelayMs * 2 ** attempt;
  if (header) {
    const secs = Number(header);
    if (Number.isFinite(secs)) {
      ms = secs * 1000;
    } else {
      const at = Date.parse(header);
      if (!Number.isNaN(at)) ms = Math.max(0, at - Date.now());
    }
  }
  return Math.min(Math.max(0, ms), retryPolicy.maxDelayMs);
}

/**
 * fetch with the per-request timeout, retrying idempotent verbs on 429 and
 * 5xx with Retry-After or exponential backoff. Non-idempotent verbs are sent
 * exactly once.
 */
async function fetchWithRetry(
  g: MsGraphGlobalArgs,
  url: string,
  init: RequestInit & { method: string },
): Promise<Response> {
  const retryable = IDEMPOTENT_METHODS.has(init.method.toUpperCase());
  for (let attempt = 0;; attempt++) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), g.timeoutMs);
    let res: Response;
    try {
      res = await fetch(url, { ...init, signal: ctrl.signal });
    } finally {
      clearTimeout(timer);
    }
    const transient = res.status === 429 || res.status >= 500;
    if (!retryable || !transient || attempt >= retryPolicy.maxRetries) {
      return res;
    }
    await res.body?.cancel();
    await retryPolicy.sleep(retryDelayMs(res, attempt));
  }
}

/**
 * Check that a server-supplied paging link (`@odata.nextLink`) stays on the
 * Graph host over https before the bearer token is sent to it.
 *
 * @param link - the next-page URL Graph returned
 */
export function assertGraphHost(link: string): void {
  let parsed: URL;
  try {
    parsed = new URL(link);
  } catch {
    throw new Error("nextLink is not a valid URL");
  }
  const base = new URL(GRAPH_BASE);
  if (parsed.protocol !== "https:" || parsed.host !== base.host) {
    throw new Error(
      `nextLink points outside Microsoft Graph (got ${parsed.protocol}//${parsed.host})`,
    );
  }
}

/**
 * Acquire a client-credentials Bearer token for Microsoft Graph.
 * The token is cached in memory per tenant and client ID until 60 s before
 * expiry so we don't re-authenticate on every method call.
 *
 * @param g - resolved globalArgs
 */
export async function acquireToken(g: MsGraphGlobalArgs): Promise<string> {
  const now = Date.now();
  const key = `${g.tenantId}|${g.clientId}`;
  const cached = _tokenCache.get(key);
  if (cached && cached.expiresAt > now) {
    return cached.token;
  }
  const url = `https://login.microsoftonline.com/${
    encodeURIComponent(g.tenantId)
  }/oauth2/v2.0/token`;
  const body = new URLSearchParams({
    client_id: g.clientId,
    client_secret: g.clientSecret,
    scope: "https://graph.microsoft.com/.default",
    grant_type: "client_credentials",
  });
  const res = await fetchWithRetry(g, url, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: body.toString(),
  });
  const text = await res.text();
  let data: Record<string, unknown> = {};
  try {
    data = JSON.parse(text);
  } catch {
    // fall through
  }
  if (!res.ok) {
    const desc = str(
      data.error_description ?? data.error ?? text.slice(0, 300),
    );
    throw new Error(`Graph token request failed HTTP ${res.status}: ${desc}`);
  }
  const token = str(data.access_token);
  if (!token) {
    throw new Error("Graph token response carried no access_token");
  }
  const expiresIn = Number(data.expires_in ?? 3600);
  _tokenCache.set(key, { token, expiresAt: now + (expiresIn - 60) * 1000 });
  return token;
}

/** Extract Graph's `{ error: { message } }` detail from a response body. */
function graphErrorMessage(data: unknown): string | undefined {
  if (data && typeof data === "object") {
    const d = data as Record<string, unknown>;
    const err = d.error as Record<string, unknown> | undefined;
    if (err && typeof err.message === "string") return err.message;
  }
  return undefined;
}

/**
 * Low-level Microsoft Graph REST request.
 * Acquires a token, appends Accept and optional Prefer headers, and throws on
 * non-2xx, surfacing Graph's `error.message`. Idempotent verbs (GET, HEAD,
 * PUT, DELETE) are retried on 429 and 5xx, honouring Retry-After; POST and
 * PATCH are sent once.
 *
 * @param g - resolved globalArgs
 * @param method - HTTP verb
 * @param url - full URL (Graph v1.0 base is `https://graph.microsoft.com/v1.0`)
 * @param opts - optional Prefer header value, additional query params, and a
 *   JSON request body for POST/PATCH/PUT calls. A body of `null` is sent as a
 *   literal JSON `null`; omit the key entirely for a bodyless request. Graph
 *   device actions such as `syncDevice` take no body at all, so passing
 *   `undefined` there is correct rather than an empty object.
 */
export async function graphRequest(
  g: MsGraphGlobalArgs,
  method: string,
  url: string,
  opts: {
    query?: Record<string, string>;
    prefer?: string;
    body?: unknown;
  } = {},
): Promise<{ status: number; data: unknown }> {
  const token = await acquireToken(g);
  const parsed = new URL(url);
  if (opts.query) {
    for (const [k, v] of Object.entries(opts.query)) {
      if (v !== undefined && v !== "") parsed.searchParams.set(k, v);
    }
  }
  const headers: Record<string, string> = {
    Authorization: `Bearer ${token}`,
    Accept: "application/json",
  };
  if (opts.prefer) {
    headers["Prefer"] = opts.prefer;
  }
  const hasBody = Object.prototype.hasOwnProperty.call(opts, "body");
  if (hasBody) {
    headers["Content-Type"] = "application/json";
  }
  const res = await fetchWithRetry(g, parsed.toString(), {
    method,
    headers,
    body: hasBody ? JSON.stringify(opts.body) : undefined,
  });
  const text = await res.text();
  let data: unknown = null;
  if (text) {
    try {
      data = JSON.parse(text);
    } catch {
      data = text;
    }
  }
  if (!res.ok) {
    const msg = graphErrorMessage(data) ?? text.slice(0, 400);
    throw new Error(
      `Graph ${method} ${parsed.pathname} -> HTTP ${res.status}: ${msg}`,
    );
  }
  return { status: res.status, data };
}

/** Result of {@link graphList}: the items plus whether the cap cut it short. */
export interface ListResult {
  /** Items collected, at most `maxItems`. */
  items: unknown[];
  /** True when `maxItems` was reached and Graph had more items to return. */
  truncated: boolean;
}

/**
 * Page a Graph collection endpoint, auto-following `@odata.nextLink` until the
 * collection is exhausted or `maxItems` is reached. Returns the accumulated
 * `value` array and a `truncated` flag that is true only when the cap stopped
 * collection while more items remained. The first `url` should already carry
 * any `$select`/`$filter`/`$top`/`$orderby` query parameters. Each nextLink is
 * checked to stay on the Graph host before the token is sent to it.
 *
 * @param g - resolved globalArgs
 * @param url - first page URL (Graph v1.0)
 * @param opts - optional Prefer header and a hard cap on total items collected
 */
export async function graphList(
  g: MsGraphGlobalArgs,
  url: string,
  opts: { prefer?: string; maxItems?: number } = {},
): Promise<ListResult> {
  const out: unknown[] = [];
  const cap = opts.maxItems ?? Number.POSITIVE_INFINITY;
  let nextLink: string | null = url;
  let first = true;
  while (nextLink) {
    if (!first) assertGraphHost(nextLink);
    first = false;
    const { data } = await graphRequest(g, "GET", nextLink, {
      prefer: opts.prefer,
    });
    const d = (data ?? {}) as Record<string, unknown>;
    const page = Array.isArray(d.value) ? d.value : [];
    nextLink = typeof d["@odata.nextLink"] === "string"
      ? d["@odata.nextLink"]
      : null;
    for (let i = 0; i < page.length; i++) {
      out.push(page[i]);
      if (out.length >= cap) {
        return {
          items: out,
          truncated: i < page.length - 1 || nextLink !== null,
        };
      }
    }
  }
  return { items: out, truncated: false };
}

/**
 * Summary record written by list methods that store one resource per item, so
 * a capped list is distinguishable from a complete one in data.
 */
export const ListSummarySchema = z.object({
  method: z.string(),
  scope: z.string(),
  count: z.number(),
  maxItems: z.number().nullable(),
  truncated: z.boolean(),
  listedAt: z.iso.datetime(),
});

/** Resource definition for {@link ListSummarySchema}, shared by list methods. */
export const listSummaryResource = {
  description:
    "Summary of one list call: item count, the maxItems cap, and truncated (true when the cap stopped paging while Graph had more items).",
  schema: ListSummarySchema,
  lifetime: "infinite" as const,
  garbageCollection: 10,
};

/**
 * Write the list summary record for a per-item list method.
 *
 * @param context - method context
 * @param method - the method name, e.g. `list`
 * @param scope - what was listed (e.g. a group id), used in the instance name
 * @param res - the graphList result
 * @param maxItems - the cap that was applied, if any
 */
export async function writeListSummary(
  context: MethodContext,
  method: string,
  scope: string,
  res: ListResult,
  maxItems?: number,
): Promise<DataHandle> {
  if (res.truncated) {
    context.logger.info(
      "WARNING: {method} hit the maxItems cap ({cap}); results are truncated",
      { method, cap: maxItems ?? null },
    );
  }
  return await context.writeResource(
    "listSummary",
    slugify(`${method}-${scope}`, method),
    {
      method,
      scope,
      count: res.items.length,
      maxItems: maxItems ?? null,
      truncated: res.truncated,
      listedAt: new Date().toISOString(),
    },
  );
}

/**
 * Download a Graph URL's raw bytes with the app-only token. Used for file
 * content endpoints, which return the bytes themselves rather than JSON and so
 * cannot go through the JSON-parsing request helper.
 *
 * @param g - resolved globalArgs
 * @param url - full Graph URL returning file content
 */
export async function graphBytes(
  g: MsGraphGlobalArgs,
  url: string,
): Promise<{ bytes: Uint8Array; contentType: string }> {
  const token = await acquireToken(g);
  const res = await fetchWithRetry(g, url, {
    method: "GET",
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!res.ok) {
    const text = await res.text();
    throw new Error(
      `Graph download ${new URL(url).pathname} -> HTTP ${res.status}: ${
        text.slice(0, 300)
      }`,
    );
  }
  return {
    bytes: new Uint8Array(await res.arrayBuffer()),
    contentType: res.headers.get("content-type") ?? "application/octet-stream",
  };
}

/** FNV-1a 32-bit hash as 8 hex digits; used to keep truncated slugs unique. */
function shortHash(value: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < value.length; i++) {
    h ^= value.charCodeAt(i);
    h = Math.imul(h, 0x01000193) >>> 0;
  }
  return h.toString(16).padStart(8, "0");
}

/**
 * Turn an email address or arbitrary identifier into a short, file-name-safe
 * slug used to name the data instance a method writes.
 *
 * The domain is kept: `@` becomes `-at-`, so `conf-b@contoso.com` and
 * `conf-b@fabrikam.com` name different instances
 * (`conf-b-at-contoso-com`, `conf-b-at-fabrikam-com`). A slug longer than 48
 * characters is cut to 39 and suffixed with a hash of the full input, so two
 * long values that share a prefix still differ.
 */
export function slugify(value: string, fallback = "item"): string {
  const slug = value
    .replace(/@/g, "-at-")
    .replace(/[^a-zA-Z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "");
  if (!slug) return fallback;
  if (slug.length <= 48) return slug;
  return `${slug.slice(0, 39).replace(/-+$/, "")}-${shortHash(value)}`;
}

/** Result of one delta round: every change since the last deltaLink. */
export interface DeltaRound {
  /** Changed or added items, with `@removed` stripped off. */
  changed: Array<Record<string, unknown>>;
  /** Items Graph reported under `@removed`, with the reason it gave. */
  removed: Array<{ id: string; reason: string }>;
  /** The `@odata.deltaLink` to pass on the next run. */
  deltaLink: string;
  /** Number of pages fetched in this round. */
  pages: number;
}

/**
 * Build the schema for the delta state resource a delta method writes: the
 * change set of one round plus the deltaLink that starts the next. Each model
 * passes the schema of its own changed items, declared from the `$select` it
 * sends, so the resource is closed: every method projects Graph's items onto
 * those declared fields before writing (incremental rounds may carry only a
 * subset of them, so item fields other than `id` are optional).
 *
 * @param item - schema of one changed item
 */
export function deltaStateSchema<T extends z.ZodType>(item: T) {
  return z.object({
    resource: z.string(),
    fullSync: z.boolean(),
    resyncReason: z.string().nullable(),
    deltaLink: z.string(),
    changedCount: z.number(),
    removedCount: z.number(),
    changed: z.array(item),
    removed: z.array(z.object({ id: z.string(), reason: z.string() })),
    syncedAt: z.iso.datetime(),
  });
}

/**
 * Copy only the listed keys that are present on `item`. Delta items are
 * projected through this before they are written, so a property Graph adds
 * outside the requested `$select` never lands in the closed delta schema.
 *
 * @param item - one changed item from a delta round
 * @param keys - the declared item fields
 */
export function pickDeclared(
  item: Record<string, unknown>,
  keys: readonly string[],
): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  for (const k of keys) {
    if (Object.prototype.hasOwnProperty.call(item, k)) out[k] = item[k];
  }
  return out;
}

/** Raised when Graph rejects a deltaLink as expired (HTTP 410 Gone). */
export class DeltaTokenExpiredError extends Error {
  /** @param message - Graph's error text */
  constructor(message: string) {
    super(message);
    this.name = "DeltaTokenExpiredError";
  }
}

/**
 * Check that a caller-supplied deltaLink points at the expected Graph delta
 * endpoint before a bearer token is sent to it. Without this, a tampered
 * deltaLink in stored data could send the app token to another host or to a
 * different Graph resource than the method claims to read.
 *
 * @param deltaLink - the stored `@odata.deltaLink`
 * @param expectedPath - pattern the URL path must match, e.g.
 *   `/^\/v1\.0\/users\/delta$/i`, or a predicate over the path for checks
 *   a pattern cannot express (such as binding a path segment to a mailbox)
 */
export function assertDeltaLink(
  deltaLink: string,
  expectedPath: RegExp | ((pathname: string) => boolean),
) {
  let parsed: URL;
  try {
    parsed = new URL(deltaLink);
  } catch {
    throw new Error("deltaLink is not a valid URL");
  }
  const base = new URL(GRAPH_BASE);
  if (
    parsed.protocol !== "https:" || parsed.host !== base.host ||
    !(typeof expectedPath === "function"
      ? expectedPath(parsed.pathname)
      : expectedPath.test(parsed.pathname))
  ) {
    throw new Error(
      `deltaLink does not match the expected Graph delta endpoint (got ${parsed.host}${parsed.pathname})`,
    );
  }
}

/**
 * Run one Graph delta round: follow `@odata.nextLink` until a page carries
 * `@odata.deltaLink`, splitting items into changed and `@removed`. A 410 Gone
 * (the delta token expired or was invalidated) surfaces as
 * {@link DeltaTokenExpiredError} so the caller can restart with a full sync.
 *
 * @param g - resolved globalArgs
 * @param url - the initial delta URL, or a stored deltaLink
 * @param opts - optional Prefer header and a page cap (default 500)
 */
export async function graphDelta(
  g: MsGraphGlobalArgs,
  url: string,
  opts: { prefer?: string; maxPages?: number } = {},
): Promise<DeltaRound> {
  const maxPages = opts.maxPages ?? 500;
  const changed: Array<Record<string, unknown>> = [];
  const removed: Array<{ id: string; reason: string }> = [];
  let next: string | null = url;
  let pages = 0;
  while (next) {
    if (pages > 0) assertGraphHost(next);
    if (pages >= maxPages) {
      throw new Error(
        `Delta round exceeded ${maxPages} pages without a deltaLink`,
      );
    }
    let data: unknown;
    try {
      ({ data } = await graphRequest(g, "GET", next, { prefer: opts.prefer }));
    } catch (err) {
      if (/-> HTTP 410:/.test(String(err))) {
        throw new DeltaTokenExpiredError(String(err));
      }
      throw err;
    }
    pages++;
    const d = (data ?? {}) as Record<string, unknown>;
    for (const item of Array.isArray(d.value) ? d.value : []) {
      const rec = { ...(item as Record<string, unknown>) };
      const rem = rec["@removed"] as Record<string, unknown> | undefined;
      if (rem) {
        removed.push({ id: str(rec.id), reason: str(rem.reason) || "deleted" });
      } else {
        changed.push(rec);
      }
    }
    if (typeof d["@odata.deltaLink"] === "string") {
      return { changed, removed, deltaLink: d["@odata.deltaLink"], pages };
    }
    next = typeof d["@odata.nextLink"] === "string"
      ? d["@odata.nextLink"]
      : null;
  }
  throw new Error("Delta round ended without an @odata.deltaLink");
}

/**
 * Run a delta round from a stored deltaLink when one is given, otherwise from
 * the initial URL; on an expired token, restart from the initial URL (a full
 * resync). Returns the round plus whether it was a full sync and why.
 *
 * @param g - resolved globalArgs
 * @param initialUrl - the delta URL that starts a fresh round
 * @param deltaLink - the deltaLink from the previous run, if any
 * @param expectedPath - pattern or predicate a stored deltaLink's path must
 *   match
 * @param opts - optional Prefer header, page cap, and whether a resync is
 *   impossible because the caller gave no initial URL
 */
export async function runDelta(
  g: MsGraphGlobalArgs,
  initialUrl: string,
  deltaLink: string | undefined,
  expectedPath: RegExp | ((pathname: string) => boolean),
  opts: {
    prefer?: string;
    maxPages?: number;
    requireInitialForResync?: boolean;
  } = {},
): Promise<DeltaRound & { fullSync: boolean; resyncReason: string | null }> {
  if (!deltaLink) {
    const round = await graphDelta(g, initialUrl, opts);
    return { ...round, fullSync: true, resyncReason: "no deltaLink supplied" };
  }
  assertDeltaLink(deltaLink, expectedPath);
  try {
    const round = await graphDelta(g, deltaLink, opts);
    return { ...round, fullSync: false, resyncReason: null };
  } catch (err) {
    if (!(err instanceof DeltaTokenExpiredError)) throw err;
    if (opts.requireInitialForResync || !initialUrl) {
      throw new Error(
        "deltaLink expired (HTTP 410) and no initial window was supplied to resync from; pass startDateTime and endDateTime",
      );
    }
    const round = await graphDelta(g, initialUrl, opts);
    return {
      ...round,
      fullSync: true,
      resyncReason: "deltaLink expired (HTTP 410); full resync",
    };
  }
}
