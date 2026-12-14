import { assert, assertEquals, assertRejects } from "jsr:@std/assert@1.0.13";
import { model } from "./intune.ts";
import { retryPolicy } from "./_client.ts";

// Transient-error retries are covered in _client_test.ts; here a 5xx or 429
// fixture must surface on the first response.
retryPolicy.maxRetries = 0;

// timeoutMs deliberately differs from the 5000 ms export poll interval, so the
// poll-delay shortcut below never shortens the per-request abort timer.
const GLOBAL_ARGS = {
  clientId: "client",
  clientSecret: "secret",
  tenantId: "tenant",
  timezone: "UTC",
  timeoutMs: 7000,
};

const V1 = "https://graph.microsoft.com/v1.0";
const BETA = "https://graph.microsoft.com/beta";
const DEVICE_SELECT =
  "id,deviceName,managedDeviceName,userPrincipalName,userDisplayName," +
  "operatingSystem,osVersion,complianceState,managementState,managementAgent," +
  "managedDeviceOwnerType,deviceEnrollmentType,deviceRegistrationState," +
  "enrolledDateTime,lastSyncDateTime,model,manufacturer,serialNumber," +
  "azureADDeviceId,isEncrypted,isSupervised,jailBroken";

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
      url: decodeURIComponent(url),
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

/** Run `fn` with the 5 s export poll delay collapsed to 0 ms. */
async function withFastPoll(fn: () => Promise<unknown>): Promise<void> {
  const original = globalThis.setTimeout;
  globalThis.setTimeout =
    ((cb: () => void, ms?: number) =>
      original(cb, ms === 5000 ? 0 : ms)) as typeof setTimeout;
  try {
    await fn();
  } finally {
    globalThis.setTimeout = original;
  }
}

/**
 * Recording context. `written` holds item records; the listSummary record each
 * list method writes is collected separately in `summaries` so item assertions
 * stay positional.
 */
function makeContext() {
  const written: Array<
    { spec: string; name: string; data: Record<string, unknown> }
  > = [];
  const summaries: Array<{ name: string; data: Record<string, unknown> }> =
    [];
  const infos: string[] = [];
  return {
    written,
    summaries,
    infos,
    context: {
      globalArgs: GLOBAL_ARGS,
      logger: {
        info: (m: string) => {
          infos.push(m);
        },
        warning: () => {},
      },
      writeResource: (
        spec: string,
        name: string,
        data: Record<string, unknown>,
      ) => {
        if (spec === "listSummary") {
          R.listSummary.schema.strict().parse(data);
          summaries.push({ name, data });
        } else {
          written.push({ spec, name, data });
        }
        return Promise.resolve({ specName: spec, name });
      },
    },
  };
}

function device(id: string, complianceState: string) {
  return {
    id,
    deviceName: `DESKTOP-${id}`,
    userPrincipalName: "alice@example.com",
    operatingSystem: "Windows",
    complianceState,
    serialNumber: "SN-TEST-0001",
    isEncrypted: true,
    jailBroken: "Unknown",
  };
}

const R = model.resources;
const M = model.methods;
const FORBIDDEN = {
  status: 403,
  body: { error: { message: "Insufficient privileges" } },
};

Deno.test("listDevices: selects inventory fields, applies $filter, pages, writes each device", async () => {
  const first =
    `${V1}/deviceManagement/managedDevices?$select=${DEVICE_SELECT}&$top=100&$filter=complianceState eq 'noncompliant'`;
  const next = `${V1}/deviceManagement/managedDevices?$skiptoken=p2`;
  const m = mockGraph((c) => {
    if (c.url === first) {
      return {
        status: 200,
        body: {
          value: [device("d1", "noncompliant")],
          "@odata.nextLink": next,
        },
      };
    }
    if (c.url === next) {
      return {
        status: 200,
        body: {
          value: [{ ...device("d2", "compliant"), unexpectedProp: "x" }],
        },
      };
    }
    return { status: 599, body: "unexpected" };
  });
  const { context, written, summaries } = makeContext();
  try {
    const r = await M.listDevices.execute(
      { filter: "complianceState eq 'noncompliant'", maxItems: 500 },
      context,
    );
    assertEquals(m.calls.map((c) => c.url), [first, next]);
    assertEquals(m.calls[0].method, "GET");
    assertEquals(written.map((w) => [w.spec, w.name]), [
      ["managedDevice", "d1"],
      ["managedDevice", "d2"],
    ]);
    assertEquals(written[1].data.unexpectedProp, undefined);
    for (const w of written) R.managedDevice.schema.strict().parse(w.data);
    assertEquals(summaries.map((x) => [x.name, x.data.truncated]), [
      ["listDevices-filtered", false],
    ]);
    assertEquals(r.dataHandles.length, 3);
  } finally {
    m.restore();
  }
});

Deno.test("listDevices: maxItems caps collection across pages", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [device("d1", "compliant"), device("d2", "compliant")],
      "@odata.nextLink": `${V1}/deviceManagement/managedDevices?$skiptoken=p2`,
    },
  }));
  const { context, written, summaries, infos } = makeContext();
  try {
    await M.listDevices.execute({ maxItems: 1 }, context);
    assertEquals(m.calls.length, 1);
    assertEquals(written.length, 1);
    assertEquals(summaries[0].data.truncated, true);
    assertEquals(summaries[0].data.count, 1);
    assert(infos.some((i) => i.startsWith("WARNING: {method} hit the maxItems")));
  } finally {
    m.restore();
  }
});

Deno.test("listDevices: an unsupported $filter 400 surfaces and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 400,
    body: { error: { message: "Invalid filter clause" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => M.listDevices.execute({ filter: "foo eq 1", maxItems: 5 }, context),
      Error,
      "HTTP 400: Invalid filter clause",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("getDevice: GETs one device with $select and drops @odata.context", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#x",
      ...device("00000000-0000-0000-0000-000000000001", "compliant"),
    },
  }));
  const { context, written } = makeContext();
  try {
    await M.getDevice.execute(
      { id: "00000000-0000-0000-0000-000000000001" },
      context,
    );
    assertEquals(
      m.calls[0].url,
      `${V1}/deviceManagement/managedDevices/00000000-0000-0000-0000-000000000001?$select=${DEVICE_SELECT}`,
    );
    assertEquals(written[0].spec, "managedDevice");
    assertEquals(written[0].name, "00000000-0000-0000-0000-000000000001");
    assertEquals(written[0].data["@odata.context"], undefined);
    assertEquals(written[0].data.serialNumber, "SN-TEST-0001");
    R.managedDevice.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

Deno.test("getDevice: a 404 surfaces and writes nothing", async () => {
  const m = mockGraph(() => ({
    status: 404,
    body: { error: { message: "ResourceNotFound" } },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () => M.getDevice.execute({ id: "missing" }, context),
      Error,
      "HTTP 404",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("listCompliancePolicies: expands assignments and gathers platform settings", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [{
        "@odata.type": "#microsoft.graph.windows10CompliancePolicy",
        id: "p1",
        displayName: "Windows baseline",
        version: 3,
        passwordRequired: true,
        osMinimumVersion: "10.0.19045",
        assignments: [{ id: "a1", target: { groupId: "g1" } }],
      }],
    },
  }));
  const { context, written } = makeContext();
  try {
    await M.listCompliancePolicies.execute(
      { includeAssignments: true, maxItems: 200 },
      context,
    );
    assertEquals(
      m.calls[0].url,
      `${V1}/deviceManagement/deviceCompliancePolicies?$top=100&$expand=assignments`,
    );
    assertEquals(written[0].spec, "compliancePolicy");
    assertEquals(written[0].name, "p1");
    assertEquals(
      written[0].data["@odata.type"],
      "#microsoft.graph.windows10CompliancePolicy",
    );
    assertEquals(written[0].data.settings, {
      passwordRequired: true,
      osMinimumVersion: "10.0.19045",
    });
    assertEquals((written[0].data.assignments as unknown[]).length, 1);
    R.compliancePolicy.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

Deno.test("listCompliancePolicies: no $expand by default; a 403 writes nothing", async () => {
  const m = mockGraph(() => FORBIDDEN);
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () =>
        M.listCompliancePolicies.execute(
          { includeAssignments: false, maxItems: 200 },
          context,
        ),
      Error,
      "HTTP 403: Insufficient privileges",
    );
    assertEquals(
      m.calls[0].url,
      `${V1}/deviceManagement/deviceCompliancePolicies?$top=100`,
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("listConfigurationProfiles: reads v1.0 templates and beta settings catalog, tagged by profileKind", async () => {
  const m = mockGraph((c) => {
    if (c.url === `${V1}/deviceManagement/deviceConfigurations?$top=100`) {
      return {
        status: 200,
        body: {
          value: [{
            "@odata.type": "#microsoft.graph.windows10GeneralConfiguration",
            id: "t1",
            displayName: "Restrictions",
            version: 1,
            cameraBlocked: true,
          }],
        },
      };
    }
    if (c.url === `${BETA}/deviceManagement/configurationPolicies?$top=100`) {
      return {
        status: 200,
        body: {
          value: [{
            id: "c1",
            name: "Edge baseline",
            platforms: "windows10",
            technologies: "mdm",
            settingCount: 4,
            templateReference: { templateId: "" },
          }],
        },
      };
    }
    return { status: 599, body: "unexpected" };
  });
  const { context, written, summaries } = makeContext();
  try {
    const r = await M.listConfigurationProfiles.execute(
      { includeSettingsCatalog: true, maxItems: 200 },
      context,
    );
    assertEquals(m.calls.length, 2);
    assertEquals(written.map((w) => [w.name, w.data.profileKind]), [
      ["t1", "deviceConfiguration"],
      ["c1", "configurationPolicy"],
    ]);
    assertEquals(written[0].data.settings, { cameraBlocked: true });
    assertEquals(written[1].data.settings, {
      templateReference: { templateId: "" },
    });
    assertEquals(written[1].data.settingCount, 4);
    for (const w of written) {
      R.configurationProfile.schema.strict().parse(w.data);
    }
    assertEquals(summaries.map((x) => x.name), [
      "listConfigurationProfiles-deviceConfigurations",
      "listConfigurationProfiles-configurationPolicies",
    ]);
    assertEquals(r.dataHandles.length, 4);
  } finally {
    m.restore();
  }
});

Deno.test("listConfigurationProfiles: includeSettingsCatalog=false never calls beta", async () => {
  const m = mockGraph(() => ({ status: 200, body: { value: [] } }));
  const { context, written } = makeContext();
  try {
    await M.listConfigurationProfiles.execute(
      { includeSettingsCatalog: false, maxItems: 200 },
      context,
    );
    assertEquals(m.calls.map((c) => c.url), [
      `${V1}/deviceManagement/deviceConfigurations?$top=100`,
    ]);
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("listConfigurationProfiles: a beta failure rejects the run", async () => {
  const m = mockGraph((c) =>
    c.url.startsWith(BETA) ? FORBIDDEN : { status: 200, body: { value: [] } }
  );
  const { context } = makeContext();
  try {
    await assertRejects(
      () =>
        M.listConfigurationProfiles.execute(
          { includeSettingsCatalog: true, maxItems: 200 },
          context,
        ),
      Error,
      "HTTP 403",
    );
  } finally {
    m.restore();
  }
});

Deno.test("listHealthScripts: defaults to beta and writes declared script fields", async () => {
  const m = mockGraph(() => ({
    status: 200,
    body: {
      value: [{
        id: "s1",
        displayName: "Fix spooler",
        publisher: "Acme",
        runAsAccount: "system",
        detectionScriptContent: "ZGV0ZWN0",
        undocumented: 1,
      }],
    },
  }));
  const { context, written } = makeContext();
  try {
    await M.listHealthScripts.execute(
      { apiVersion: "beta", maxItems: 200 },
      context,
    );
    assertEquals(
      m.calls[0].url,
      `${BETA}/deviceManagement/deviceHealthScripts?$top=100`,
    );
    assertEquals(written[0].spec, "healthScript");
    assertEquals(written[0].name, "s1");
    assertEquals(written[0].data.detectionScriptContent, "ZGV0ZWN0");
    assertEquals(written[0].data.undocumented, undefined);
    R.healthScript.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

Deno.test("listHealthScripts: apiVersion v1.0 reads v1.0; a 403 writes nothing", async () => {
  const m = mockGraph(() => FORBIDDEN);
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () =>
        M.listHealthScripts.execute(
          { apiVersion: "v1.0", maxItems: 200 },
          context,
        ),
      Error,
      "HTTP 403",
    );
    assertEquals(
      m.calls[0].url,
      `${V1}/deviceManagement/deviceHealthScripts?$top=100`,
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("runDeviceAction: sync is safe and POSTs without confirm or body", async () => {
  const m = mockGraph(() => ({ status: 204 }));
  const { context, written } = makeContext();
  try {
    await M.runDeviceAction.execute(
      {
        deviceIds: ["d1", "d2"],
        action: "sync",
        confirm: false,
        keepUserData: false,
      },
      context,
    );
    assertEquals(m.calls.map((c) => [c.method, c.url, c.body]), [
      [
        "POST",
        `${V1}/deviceManagement/managedDevices/d1/syncDevice`,
        undefined,
      ],
      [
        "POST",
        `${V1}/deviceManagement/managedDevices/d2/syncDevice`,
        undefined,
      ],
    ]);
    assertEquals(written[0].spec, "deviceAction");
    assertEquals(written[0].name.startsWith("sync-"), true);
    assertEquals(written[0].data.dispatched, true);
    assertEquals(written[0].data.tier, "safe");
    assertEquals(written[0].data.succeeded, ["d1", "d2"]);
    assertEquals(written[0].data.skipped, []);
    R.deviceAction.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

for (
  const action of [
    "reboot",
    "shutDown",
    "remoteLock",
    "retire",
    "wipe",
  ] as const
) {
  Deno.test(`runDeviceAction: ${action} without confirm previews and makes no POST`, async () => {
    const m = mockGraph(() => ({ status: 204 }));
    const { context, written, infos } = makeContext();
    try {
      await M.runDeviceAction.execute(
        {
          deviceIds: ["d1"],
          action,
          confirm: false,
          keepUserData: false,
        },
        context,
      );
      assertEquals(m.calls.length, 0);
      assertEquals(written[0].data.dispatched, false);
      assertEquals(written[0].data.skipped, ["d1"]);
      assertEquals(written[0].data.succeeded, []);
      assertEquals(infos.some((i) => i.startsWith("PREVIEW ONLY")), true);
      R.deviceAction.schema.strict().parse(written[0].data);
    } finally {
      m.restore();
    }
  });
}

Deno.test("runDeviceAction: confirmed wipe sends keepUserData and records per-device failures", async () => {
  const m = mockGraph((c) =>
    c.url.includes("/d2/")
      ? {
        status: 403,
        body: { error: { message: "Multi Admin Approval required" } },
      }
      : { status: 204 }
  );
  const { context, written, infos } = makeContext();
  try {
    await M.runDeviceAction.execute(
      {
        deviceIds: ["d1", "d2"],
        action: "wipe",
        confirm: true,
        keepUserData: true,
      },
      context,
    );
    assertEquals(m.calls.length, 2);
    assertEquals(
      m.calls[0].url,
      `${V1}/deviceManagement/managedDevices/d1/wipe`,
    );
    assertEquals(m.calls[0].body, { keepUserData: true });
    assertEquals(written[0].data.tier, "destructive");
    assertEquals(written[0].data.succeeded, ["d1"]);
    const failed = written[0].data.failed as Array<
      { id: string; error: string }
    >;
    assertEquals(failed.length, 1);
    assertEquals(failed[0].id, "d2");
    assertEquals(
      failed[0].error.includes("Multi Admin Approval required"),
      true,
    );
    R.deviceAction.schema.strict().parse(written[0].data);
    // The per-device failure is visible at the default (info) log level.
    assert(infos.includes("WARNING: {action} failed on {id}: {error}"));
    // The batch is announced before the first device is touched.
    assertEquals(infos[0], "Dispatching {action} ({tier}) to {count} device(s)");
  } finally {
    m.restore();
  }
});

Deno.test("runDeviceAction: arguments refuse an empty device list and unknown actions", () => {
  const schema = M.runDeviceAction.arguments;
  assertEquals(
    schema.safeParse({ deviceIds: [], action: "sync" }).success,
    false,
  );
  assertEquals(
    schema.safeParse({ deviceIds: ["d1"], action: "factoryReset" }).success,
    false,
  );
  const ok = schema.parse({ deviceIds: ["d1"], action: "wipe" });
  assertEquals(ok.confirm, false);
  assertEquals(ok.keepUserData, false);
});

Deno.test("exportReport: POSTs the job, polls to completed and writes the export", async () => {
  let polls = 0;
  const m = mockGraph((c) => {
    if (c.method === "POST") {
      return {
        status: 201,
        body: {
          id: "Devices_0001",
          reportName: "Devices",
          status: "notStarted",
        },
      };
    }
    polls++;
    return {
      status: 200,
      body: polls < 2 ? { id: "Devices_0001", status: "inProgress" } : {
        "@odata.context": "x",
        id: "Devices_0001",
        reportName: "Devices",
        format: "csv",
        select: ["DeviceName"],
        status: "completed",
        url: "https://example.com/report.zip?sig=fake",
      },
    };
  });
  const { context, written } = makeContext();
  try {
    await withFastPoll(() =>
      M.exportReport.execute(
        {
          reportName: "Devices",
          format: "csv",
          filter: "(OwnerType eq '1')",
          select: ["DeviceName"],
          apiVersion: "beta",
          timeoutSeconds: 60,
        },
        context,
      ).then(() => {})
    );
    assertEquals(m.calls[0].method, "POST");
    assertEquals(m.calls[0].url, `${BETA}/deviceManagement/reports/exportJobs`);
    assertEquals(m.calls[0].body, {
      reportName: "Devices",
      format: "csv",
      filter: "(OwnerType eq '1')",
      select: ["DeviceName"],
    });
    assertEquals(m.calls[1].method, "GET");
    assertEquals(
      m.calls[1].url,
      `${BETA}/deviceManagement/reports/exportJobs('Devices_0001')`,
    );
    assertEquals(polls, 2);
    assertEquals(written[0].spec, "reportExport");
    assertEquals(written[0].name, "Devices");
    assertEquals(written[0].data.status, "completed");
    assertEquals(written[0].data["@odata.context"], undefined);
    // The SAS-bearing URL is never stored: only its host and a digest.
    assertEquals(written[0].data.url, undefined);
    assert(!JSON.stringify(written[0].data).includes("sig=fake"));
    assertEquals(written[0].data.urlHost, "example.com");
    const expected = Array.from(
      new Uint8Array(
        await crypto.subtle.digest(
          "SHA-256",
          new TextEncoder().encode("https://example.com/report.zip?sig=fake"),
        ),
      ),
    ).map((b) => b.toString(16).padStart(2, "0")).join("");
    assertEquals(written[0].data.urlSha256, expected);
    R.reportExport.schema.strict().parse(written[0].data);
  } finally {
    m.restore();
  }
});

Deno.test("exportReport: a failed job throws and writes nothing", async () => {
  const m = mockGraph((c) =>
    c.method === "POST"
      ? { status: 201, body: { id: "j1", status: "notStarted" } }
      : { status: 200, body: { id: "j1", status: "failed" } }
  );
  const { context, written } = makeContext();
  try {
    await withFastPoll(() =>
      assertRejects(
        () =>
          M.exportReport.execute(
            {
              reportName: "Devices",
              format: "json",
              apiVersion: "v1.0",
              timeoutSeconds: 60,
            },
            context,
          ),
        Error,
        "failed server-side",
      )
    );
    assertEquals(m.calls[0].url, `${V1}/deviceManagement/reports/exportJobs`);
    assertEquals(m.calls[0].body, { reportName: "Devices", format: "json" });
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("exportReport: a job still pending at the deadline times out", async () => {
  const m = mockGraph(() => ({
    status: 201,
    body: { id: "j1", status: "inProgress" },
  }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () =>
        M.exportReport.execute(
          {
            reportName: "Devices",
            format: "csv",
            apiVersion: "v1.0",
            timeoutSeconds: 0,
          },
          context,
        ),
      Error,
      "still inProgress after 0s",
    );
    assertEquals(m.calls.length, 1);
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("exportReport: an accepted job without an id is refused", async () => {
  const m = mockGraph(() => ({ status: 201, body: {} }));
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () =>
        M.exportReport.execute(
          {
            reportName: "Devices",
            format: "csv",
            apiVersion: "v1.0",
            timeoutSeconds: 60,
          },
          context,
        ),
      Error,
      "returned no job id",
    );
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});

Deno.test("exportReport: a submit 403 surfaces before any poll", async () => {
  const m = mockGraph(() => FORBIDDEN);
  const { context, written } = makeContext();
  try {
    await assertRejects(
      () =>
        M.exportReport.execute(
          {
            reportName: "Devices",
            format: "csv",
            apiVersion: "v1.0",
            timeoutSeconds: 60,
          },
          context,
        ),
      Error,
      "HTTP 403",
    );
    assertEquals(m.calls.length, 1);
    assertEquals(written.length, 0);
  } finally {
    m.restore();
  }
});
