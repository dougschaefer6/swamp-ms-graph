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

/** Standard set of group properties selected on every Graph group read. */
const GROUP_SELECT =
  "id,displayName,description,mail,mailEnabled,securityEnabled," +
  "groupTypes,visibility,membershipRule";

const GroupSchema = z
  .object({
    id: z.string(),
    displayName: z.string().nullish(),
    description: z.string().nullish(),
    mail: z.string().nullish(),
    mailEnabled: z.boolean().optional(),
    securityEnabled: z.boolean().optional(),
    groupTypes: z.array(z.string()).optional(),
    visibility: z.string().nullish(),
    membershipRule: z.string().nullish(),
  });

/** Keys of {@link GroupSchema}: group reads are projected onto these. */
const GROUP_FIELDS = Object.keys(GroupSchema.shape);

/**
 * Declared fields of a changed group in a delta round: the delta $select plus
 * members@delta, present only when includeMembers is set.
 */
const GROUP_DELTA_FIELDS = [...GROUP_SELECT.split(","), "members@delta"];

/**
 * A changed group in a delta round. Incremental rounds can carry only the
 * changed properties plus id, so everything except id is optional.
 * `members@delta` lists member ids (with their OData type) that joined, and
 * those that left carry `@removed`.
 */
const GroupDeltaItemSchema = z.object({
  id: z.string(),
  displayName: z.string().nullish(),
  description: z.string().nullish(),
  mail: z.string().nullish(),
  mailEnabled: z.boolean().nullish(),
  securityEnabled: z.boolean().nullish(),
  groupTypes: z.array(z.string()).nullish(),
  visibility: z.string().nullish(),
  membershipRule: z.string().nullish(),
  "members@delta": z
    .array(
      z.object({
        "@odata.type": z.string().optional(),
        id: z.string(),
        "@removed": z.object({ reason: z.string().optional() }).optional(),
      }),
    )
    .optional(),
});

const MemberSchema = z
  .object({
    id: z.string(),
    displayName: z.string().nullish(),
    userPrincipalName: z.string().nullish(),
    mail: z.string().nullish(),
    "@odata.type": z.string().nullish(),
  });

/** Keys of {@link MemberSchema}: member reads are projected onto these. */
const MEMBER_FIELDS = Object.keys(MemberSchema.shape);

/**
 * `@dougschaefer/ms-graph-groups` model — Entra ID group directory reads over
 * Microsoft Graph v1.0 with app-only client credentials.
 *
 * Part of the broad `@dougschaefer/ms-graph-*` family. `list` enumerates groups
 * (optionally OData-filtered), `get` resolves one group by object id, and
 * `listMembers` returns a group's members (users, devices, nested groups).
 * `delta` runs a Graph delta round over /groups/delta, optionally including
 * membership changes, and returns only what changed since the previous run.
 *
 * Authentication uses the shared app-only client from `_client.ts` against the
 * configured Entra app vault. Required application permission: `Group.Read.All`.
 * These methods return HTTP 403 until an admin grants and consents that scope
 * on your app registration. See the README "Scopes to grant" section.
 *
 *   client_id:     ${{ vault.get(<vault>, client_id) }}
 *   client_secret: ${{ vault.get(<vault>, client_secret) }}
 *   tenant_id:     ${{ vault.get(<vault>, tenant_id) }}
 */
export const model = {
  type: "@dougschaefer/ms-graph-groups",
  version: "2026.12.14.2",
  globalArguments: MsGraphGlobalArgsSchema,
  upgrades: [
    {
      toVersion: "2026.12.14.1",
      description:
        "globalArguments unchanged. list and listMembers write a listSummary record carrying truncated.",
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
    group: {
      description:
        "An Entra ID group from GET /groups/{id}, selected to the standard fields (displayName, mail, securityEnabled, groupTypes, membershipRule, etc.).",
      schema: GroupSchema,
      lifetime: "infinite",
      garbageCollection: 10,
    },
    member: {
      description:
        "A member of a group (user, device, or nested group) from /groups/{id}/members.",
      schema: MemberSchema,
      lifetime: "infinite",
      garbageCollection: 10,
    },
    listSummary: listSummaryResource,
    delta: {
      description:
        "One delta round over /groups/delta: changed groups (with members@delta when requested), removed ids, and the deltaLink that starts the next round.",
      schema: deltaStateSchema(GroupDeltaItemSchema),
      lifetime: "infinite",
      garbageCollection: 20,
    },
  },
  methods: {
    list: {
      description:
        "GET /groups — enumerate directory groups, selected to the standard fields. Optionally narrow with an OData $filter and cap the total with maxItems. Auto-follows @odata.nextLink. (Permission: Group.Read.All)",
      arguments: z.object({
        filter: z.string().optional().describe(
          'OData $filter, e.g. "securityEnabled eq true" or "startswith(displayName,\'AV\')"',
        ),
        maxItems: z.number().int().default(200).describe(
          "Hard cap on total groups collected across pages (default 200).",
        ),
      }),
      execute: async (
        args: { filter?: string; maxItems: number },
        context: MethodContext,
      ): Promise<{ dataHandles: DataHandle[] }> => {
        context.logger.info(
          "Listing groups (filter: {filter}; maxItems {cap})",
          { filter: args.filter ?? "none", cap: args.maxItems },
        );
        let url = `${GRAPH_BASE}/groups?$select=${GROUP_SELECT}&$top=100`;
        if (args.filter) url += `&$filter=${encodeURIComponent(args.filter)}`;
        const listed = await graphList(context.globalArgs, url, {
          maxItems: args.maxItems,
        });
        const groups = listed.items;
        context.logger.info("Found {count} group(s)", { count: groups.length });
        const handles: DataHandle[] = [
          await writeListSummary(
            context,
            "list",
            args.filter ? "filtered" : "all",
            listed,
            args.maxItems,
          ),
        ];
        for (const g of groups) {
          const go = (g ?? {}) as Record<string, unknown>;
          handles.push(
            await context.writeResource(
              "group",
              slugify(str(go.id), "group"),
              pickDeclared(go, GROUP_FIELDS),
            ),
          );
        }
        return { dataHandles: handles };
      },
    },

    get: {
      description:
        "GET /groups/{id} — resolve one group by Entra object id, selected to the standard fields. (Permission: Group.Read.All)",
      arguments: z.object({
        id: z.string().describe("Entra group object id (GUID)"),
      }),
      execute: async (
        args: { id: string },
        context: MethodContext,
      ): Promise<{ dataHandles: DataHandle[] }> => {
        context.logger.info("Resolving group {id}", { id: args.id });
        const { data } = await graphRequest(
          context.globalArgs,
          "GET",
          `${GRAPH_BASE}/groups/${encodeURIComponent(args.id)}` +
            `?$select=${GROUP_SELECT}`,
        );
        const g = (data ?? {}) as Record<string, unknown>;
        const handle = await context.writeResource(
          "group",
          slugify(str(g.id), "group"),
          pickDeclared(g, GROUP_FIELDS),
        );
        context.logger.info("Resolved group {name}", {
          name: str(g.displayName),
        });
        return { dataHandles: [handle] };
      },
    },

    listMembers: {
      description:
        "GET /groups/{id}/members — list the members of a group (users, devices, nested groups). Auto-follows @odata.nextLink. (Permission: Group.Read.All)",
      arguments: z.object({
        id: z.string().describe("Entra group object id (GUID)"),
        maxItems: z.number().int().default(500).describe(
          "Hard cap on total members collected across pages (default 500).",
        ),
      }),
      execute: async (
        args: { id: string; maxItems: number },
        context: MethodContext,
      ): Promise<{ dataHandles: DataHandle[] }> => {
        context.logger.info(
          "Listing members of group {id} (maxItems {cap})",
          { id: args.id, cap: args.maxItems },
        );
        const listed = await graphList(
          context.globalArgs,
          `${GRAPH_BASE}/groups/${
            encodeURIComponent(args.id)
          }/members?$top=100`,
          { maxItems: args.maxItems },
        );
        const members = listed.items;
        context.logger.info("Group {id} has {count} member(s)", {
          id: args.id,
          count: members.length,
        });
        const handles: DataHandle[] = [
          await writeListSummary(
            context,
            "listMembers",
            args.id,
            listed,
            args.maxItems,
          ),
        ];
        for (const m of members) {
          const mo = (m ?? {}) as Record<string, unknown>;
          handles.push(
            await context.writeResource(
              "member",
              slugify(str(mo.id), "member"),
              pickDeclared(mo, MEMBER_FIELDS),
            ),
          );
        }
        return { dataHandles: handles };
      },
    },

    delta: {
      description:
        'GET /groups/delta — return only groups added, changed or removed since the previous run. Pass the deltaLink from the last run\'s delta resource (CEL: data.latest(<name>, "groups-delta").attributes.deltaLink); omit it for an initial full round. ' +
        "includeMembers adds members to $select, so membership changes arrive as members@delta (ids only, with @removed on members that left). The deltaLink remembers the $select it started with: switching includeMembers needs a fresh round without a deltaLink. " +
        "An expired deltaLink (HTTP 410) falls back to a full resync. (Permission: Group.Read.All)",
      arguments: z.object({
        deltaLink: z.string().optional().describe(
          "The @odata.deltaLink from the previous run; omit for a full initial round",
        ),
        includeMembers: z.boolean().default(false).describe(
          "Track membership changes (members@delta) as well as group properties",
        ),
        maxPages: z.number().int().min(1).max(5000).default(500).describe(
          "Safety cap on pages fetched in one round",
        ),
      }),
      execute: async (
        args: { deltaLink?: string; includeMembers: boolean; maxPages: number },
        context: MethodContext,
      ): Promise<{ dataHandles: DataHandle[] }> => {
        context.logger.info(
          "Groups delta round ({kind}; includeMembers={members}; maxPages {cap})",
          {
            kind: args.deltaLink ? "incremental" : "full",
            members: args.includeMembers,
            cap: args.maxPages,
          },
        );
        const select = args.includeMembers
          ? `${GROUP_SELECT},members`
          : GROUP_SELECT;
        const round = await runDelta(
          context.globalArgs,
          `${GRAPH_BASE}/groups/delta?$select=${select}`,
          args.deltaLink,
          /^\/v1\.0\/groups\/delta(\(\))?$/i,
          { maxPages: args.maxPages },
        );
        context.logger.info(
          "Groups delta: {changed} changed, {removed} removed over {pages} page(s){full}",
          {
            changed: round.changed.length,
            removed: round.removed.length,
            pages: round.pages,
            full: round.fullSync ? ` (full sync: ${round.resyncReason})` : "",
          },
        );
        const changed = round.changed.map((grp) => {
          const item = pickDeclared(grp, GROUP_DELTA_FIELDS);
          const members = item["members@delta"];
          if (Array.isArray(members)) {
            item["members@delta"] = members.map((raw) => {
              const m = raw as Record<string, unknown>;
              const rem = m["@removed"] as Record<string, unknown> | undefined;
              return {
                ...(typeof m["@odata.type"] === "string"
                  ? { "@odata.type": m["@odata.type"] }
                  : {}),
                id: str(m.id),
                ...(rem ? { "@removed": { reason: str(rem.reason) } } : {}),
              };
            });
          }
          return item;
        });
        const handle = await context.writeResource("delta", "groups-delta", {
          resource: "groups",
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
