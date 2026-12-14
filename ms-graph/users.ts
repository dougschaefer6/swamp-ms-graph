import { z } from "npm:zod@4.3.6";
import {
  type DataHandle,
  deltaStateSchema,
  GRAPH_BASE,
  graphList,
  graphRequest,
  listSummaryResource,
  type MethodContext,
  MsGraphGlobalArgsSchema,
  pickDeclared,
  runDelta,
  slugify,
  str,
  writeListSummary,
} from "./_client.ts";

/** Standard set of user properties selected on every Graph user read. */
const USER_SELECT =
  "id,displayName,userPrincipalName,givenName,surname,jobTitle,department," +
  "mail,mobilePhone,officeLocation,businessPhones,preferredLanguage,accountEnabled";

const UserSchema = z
  .object({
    id: z.string(),
    displayName: z.string().nullish(),
    userPrincipalName: z.string().nullish(),
    givenName: z.string().nullish(),
    surname: z.string().nullish(),
    jobTitle: z.string().nullish(),
    department: z.string().nullish(),
    mail: z.string().nullish(),
    mobilePhone: z.string().nullish(),
    officeLocation: z.string().nullish(),
    businessPhones: z.array(z.string()).optional(),
    preferredLanguage: z.string().nullish(),
    accountEnabled: z.boolean().optional(),
  });

/** Declared user fields; Graph user objects are projected onto these. */
const USER_FIELDS = Object.keys(UserSchema.shape);

/** Declared fields of a changed user in a delta round (the delta $select). */
const USER_DELTA_FIELDS = USER_SELECT.split(",");

/**
 * A changed user in a delta round. Incremental rounds can carry only the
 * changed properties plus id, so everything except id is optional.
 */
const UserDeltaItemSchema = z.object({
  id: z.string(),
  displayName: z.string().nullish(),
  userPrincipalName: z.string().nullish(),
  givenName: z.string().nullish(),
  surname: z.string().nullish(),
  jobTitle: z.string().nullish(),
  department: z.string().nullish(),
  mail: z.string().nullish(),
  mobilePhone: z.string().nullish(),
  officeLocation: z.string().nullish(),
  businessPhones: z.array(z.string()).nullish(),
  preferredLanguage: z.string().nullish(),
  accountEnabled: z.boolean().nullish(),
});

/**
 * A group or directory role from memberOf. Graph returns different property
 * sets per object type, so everything beyond id is optional.
 */
const DirectoryObjectSchema = z.object({
  id: z.string(),
  displayName: z.string().nullish(),
  "@odata.type": z.string().nullish(),
  description: z.string().nullish(),
  mail: z.string().nullish(),
  mailEnabled: z.boolean().nullish(),
  securityEnabled: z.boolean().nullish(),
  groupTypes: z.array(z.string()).nullish(),
  roleTemplateId: z.string().nullish(),
});

/** Declared directory-object fields; memberOf entries are projected onto these. */
const DIRECTORY_OBJECT_FIELDS = Object.keys(DirectoryObjectSchema.shape);

/**
 * `@dougschaefer/ms-graph-users` model — Entra ID (Azure AD) user directory reads
 * over Microsoft Graph v1.0 with app-only client credentials.
 *
 * This model absorbs the lookup half of the older `@dougschaefer/azure-ad-user`
 * type (which wrapped the `az ad user` CLI under an interactive login). Here the
 * read path is pure Graph REST against the app registration, so it runs unattended
 * inside workflows with no `az login` session. `get` resolves one user by object id
 * or UPN — the reverse-lookup signal for room-presence workflows — and writes the full user object under a
 * slug of the object id (the user fields land under the data instance's `content`).
 * `list` enumerates the directory (optionally narrowed by an OData `$filter`),
 * `getManager` returns a user's manager, and `memberOf` returns the groups and
 * directory roles a user belongs to for access review. `delta` runs a Graph
 * delta round over /users/delta and returns only what changed since the
 * deltaLink of the previous run, so a scheduled sync does not re-page the
 * whole directory.
 *
 * Authentication uses the shared app-only client from `_client.ts` against the
 * configured Entra app vault. Required application permission: `User.Read.All`
 * (admin-consented and live-verified in the tenant). `getManager` and
 * `memberOf` also resolve under `User.Read.All`.
 *
 *   client_id:     ${{ vault.get(<vault>, client_id) }}
 *   client_secret: ${{ vault.get(<vault>, client_secret) }}
 *   tenant_id:     ${{ vault.get(<vault>, tenant_id) }}
 */
export const model = {
  type: "@dougschaefer/ms-graph-users",
  version: "2026.12.14.2",
  globalArguments: MsGraphGlobalArgsSchema,
  upgrades: [
    {
      toVersion: "2026.12.14.1",
      description:
        "globalArguments unchanged. list writes a listSummary record carrying truncated.",
      upgradeAttributes: (old: Record<string, unknown>) => old,
    },
    {
      toVersion: "2026.12.14.2",
      description:
        "License metadata only. No change to globalArguments, methods or resource data.",
      upgradeAttributes: (old: Record<string, unknown>) => old,
    },
  ],
  resources: {
    user: {
      description:
        "An Entra ID user from GET /users/{id}, selected to the standard profile fields. Written under a slug of the object id; the user fields land under the data instance's content.",
      schema: UserSchema,
      lifetime: "infinite",
      garbageCollection: 10,
    },
    membership: {
      description:
        "A directory object (group or directory role) a user is a member of, from /users/{id}/memberOf.",
      schema: DirectoryObjectSchema,
      lifetime: "infinite",
      garbageCollection: 10,
    },
    listSummary: listSummaryResource,
    delta: {
      description:
        "One delta round over /users/delta: changed users, removed ids, and the deltaLink that starts the next round.",
      schema: deltaStateSchema(UserDeltaItemSchema),
      lifetime: "infinite",
      garbageCollection: 20,
    },
  },
  methods: {
    get: {
      description:
        "GET /users/{idOrUpn} — resolve one user by Entra object id or userPrincipalName, selected to the standard profile fields (displayName, department, jobTitle, officeLocation, mail, etc.). Writes the user under a slug of the object id. This is the reverse-lookup signal for room-presence workflows — pass the object id. (Permission: User.Read.All)",
      arguments: z.object({
        idOrUpn: z.string().describe(
          "Entra object id (GUID) or userPrincipalName (user@example.com)",
        ),
      }),
      execute: async (
        args: { idOrUpn: string },
        context: MethodContext,
      ): Promise<{ dataHandles: DataHandle[] }> => {
        context.logger.info("Resolving user {id}", { id: args.idOrUpn });
        const { data } = await graphRequest(
          context.globalArgs,
          "GET",
          `${GRAPH_BASE}/users/${encodeURIComponent(args.idOrUpn)}` +
            `?$select=${USER_SELECT}`,
        );
        const u = (data ?? {}) as Record<string, unknown>;
        const handle = await context.writeResource(
          "user",
          slugify(str(u.id) || args.idOrUpn, "user"),
          pickDeclared(u, USER_FIELDS),
        );
        context.logger.info("Resolved {name} ({upn})", {
          name: str(u.displayName),
          upn: str(u.userPrincipalName),
        });
        return { dataHandles: [handle] };
      },
    },

    list: {
      description:
        "GET /users — enumerate directory users, selected to the standard profile fields. Optionally narrow with an OData $filter and cap the total with maxItems. Auto-follows @odata.nextLink. (Permission: User.Read.All)",
      arguments: z.object({
        filter: z.string().optional().describe(
          'OData $filter, e.g. "startswith(displayName,\'A\')" or "accountEnabled eq true"',
        ),
        maxItems: z.number().int().default(200).describe(
          "Hard cap on total users collected across pages (default 200).",
        ),
      }),
      execute: async (
        args: { filter?: string; maxItems: number },
        context: MethodContext,
      ): Promise<{ dataHandles: DataHandle[] }> => {
        context.logger.info(
          "Listing users (filter: {filter}; maxItems {cap})",
          { filter: args.filter ?? "none", cap: args.maxItems },
        );
        let url = `${GRAPH_BASE}/users?$select=${USER_SELECT}&$top=100`;
        if (args.filter) {
          url += `&$filter=${encodeURIComponent(args.filter)}`;
        }
        const listed = await graphList(context.globalArgs, url, {
          maxItems: args.maxItems,
        });
        const users = listed.items;
        context.logger.info("Found {count} user(s)", { count: users.length });
        const handles: DataHandle[] = [
          await writeListSummary(
            context,
            "list",
            args.filter ? "filtered" : "all",
            listed,
            args.maxItems,
          ),
        ];
        for (const u of users) {
          const uo = (u ?? {}) as Record<string, unknown>;
          handles.push(
            await context.writeResource(
              "user",
              slugify(str(uo.id), "user"),
              pickDeclared(uo, USER_FIELDS),
            ),
          );
        }
        return { dataHandles: handles };
      },
    },

    getManager: {
      description:
        "GET /users/{idOrUpn}/manager — return a user's manager as a user record. Throws if the user has no manager assigned. (Permission: User.Read.All)",
      arguments: z.object({
        idOrUpn: z.string().describe(
          "Entra object id (GUID) or userPrincipalName of the user whose manager to fetch",
        ),
      }),
      execute: async (
        args: { idOrUpn: string },
        context: MethodContext,
      ): Promise<{ dataHandles: DataHandle[] }> => {
        context.logger.info("Fetching manager of {id}", { id: args.idOrUpn });
        const { data } = await graphRequest(
          context.globalArgs,
          "GET",
          `${GRAPH_BASE}/users/${encodeURIComponent(args.idOrUpn)}/manager` +
            `?$select=${USER_SELECT}`,
        );
        const m = (data ?? {}) as Record<string, unknown>;
        const handle = await context.writeResource(
          "user",
          slugify(str(m.id), "manager"),
          pickDeclared(m, USER_FIELDS),
        );
        context.logger.info("Manager is {name}", { name: str(m.displayName) });
        return { dataHandles: [handle] };
      },
    },

    memberOf: {
      description:
        "GET /users/{idOrUpn}/memberOf — list the groups and directory roles a user is a member of, for access review. Auto-follows @odata.nextLink. (Permission: User.Read.All)",
      arguments: z.object({
        idOrUpn: z.string().describe(
          "Entra object id (GUID) or userPrincipalName of the user",
        ),
      }),
      execute: async (
        args: { idOrUpn: string },
        context: MethodContext,
      ): Promise<{ dataHandles: DataHandle[] }> => {
        context.logger.info(
          "Listing directory memberships of {id}",
          { id: args.idOrUpn },
        );
        const objs = (await graphList(
          context.globalArgs,
          `${GRAPH_BASE}/users/${
            encodeURIComponent(args.idOrUpn)
          }/memberOf?$top=100`,
        )).items;
        context.logger.info("User {id} is a member of {count} object(s)", {
          id: args.idOrUpn,
          count: objs.length,
        });
        const handles: DataHandle[] = [];
        for (const o of objs) {
          const oo = (o ?? {}) as Record<string, unknown>;
          handles.push(
            await context.writeResource(
              "membership",
              slugify(str(oo.id), "member"),
              pickDeclared(oo, DIRECTORY_OBJECT_FIELDS),
            ),
          );
        }
        return { dataHandles: handles };
      },
    },

    delta: {
      description:
        "GET /users/delta — return only users added, changed or removed since the previous run. Pass the deltaLink from the last run's delta resource (CEL: data.latest(<name>, \"users-delta\").attributes.deltaLink); omit it for an initial full round. An expired deltaLink (HTTP 410) falls back to a full resync, flagged in the output. Changed users carry the standard profile fields; on incremental rounds Graph may return only the changed properties plus id. Removed users (deleted, or soft-deleted and restorable) are listed with Graph's reason. (Permission: User.Read.All)",
      arguments: z.object({
        deltaLink: z.string().optional().describe(
          "The @odata.deltaLink from the previous run; omit for a full initial round",
        ),
        maxPages: z.number().int().min(1).max(5000).default(500).describe(
          "Safety cap on pages fetched in one round",
        ),
      }),
      execute: async (
        args: { deltaLink?: string; maxPages: number },
        context: MethodContext,
      ): Promise<{ dataHandles: DataHandle[] }> => {
        context.logger.info(
          "Users delta round ({kind}; maxPages {cap})",
          { kind: args.deltaLink ? "incremental" : "full", cap: args.maxPages },
        );
        const round = await runDelta(
          context.globalArgs,
          `${GRAPH_BASE}/users/delta?$select=${USER_SELECT}`,
          args.deltaLink,
          /^\/v1\.0\/users\/delta(\(\))?$/i,
          { maxPages: args.maxPages },
        );
        context.logger.info(
          "Users delta: {changed} changed, {removed} removed over {pages} page(s){full}",
          {
            changed: round.changed.length,
            removed: round.removed.length,
            pages: round.pages,
            full: round.fullSync ? ` (full sync: ${round.resyncReason})` : "",
          },
        );
        const changed = round.changed.map((u) =>
          pickDeclared(u, USER_DELTA_FIELDS)
        );
        const handle = await context.writeResource("delta", "users-delta", {
          resource: "users",
          fullSync: round.fullSync,
          resyncReason: round.resyncReason,
          deltaLink: round.deltaLink,
          changedCount: changed.length,
          removedCount: round.removed.length,
          changed,
          removed: round.removed,
          syncedAt: new Date().toISOString(),
        });
        return { dataHandles: [handle] };
      },
    },
  },
};
