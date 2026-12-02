import { Router, type Request, type Response } from "express";
import { timingSafeEqual, createHash } from "node:crypto";
import { z } from "zod";
import { getSecretStore } from "../config/secrets.js";
import { createGraphClientForConnection, toGraphErrorInfo } from "../graph/client.js";
import { setCurrentWorkLocation, setWorkLocationForDate } from "../graph/m365/calendar.js";
import { ConnectionsRepo } from "../storage/connectionsRepo.js";
import { audit } from "../logging/audit.js";
import { childLogger } from "../logging/logger.js";

/**
 * Inbound trigger that sets the owner's Outlook work location, for external
 * callers such as a Power Automate flow at ATP that keeps two accounts in sync.
 *
 *   POST /hooks/work-location/{alias}
 *   Authorization: Bearer <shared secret>
 *   { "location": "office" | "remote", "date"?: "YYYY-MM-DD", "scope"?: "day" | "segment", "place_id"?: "<guid>" }
 *   With "date" any day can be set; without it only today (and "scope" applies).
 *
 * Deliberately not OAuth: a flow cannot run the MCP OAuth dance, so this is a
 * single static secret (Key Vault `work-location-hook-token`, or the
 * WORK_LOCATION_HOOK_TOKEN env var locally) that can do exactly one thing —
 * mark today's work location on the connections listed in
 * WORK_LOCATION_HOOK_ALIASES. With no aliases configured the route does not exist.
 */

export const HOOK_TOKEN_SECRET_NAME = "work-location-hook-token";

const bodySchema = z
  .object({
    location: z.enum(["office", "remote"]),
    // Any calendar day (YYYY-MM-DD, also in the future). Omitted = today via setCurrentLocation.
    date: z.string().regex(/^\d{4}-\d{2}-\d{2}$/, "date must be YYYY-MM-DD").optional(),
    scope: z.enum(["day", "segment"]).default("day"),
    place_id: z.string().min(1).max(200).optional(),
  })
  .strict();

/**
 * Outlook only shows a named place for "office" markings, so when
 * WORK_LOCATION_HOOK_REMOTE_PLACE_ID is set (the id of a "Hjemme" place) a
 * "remote" request is stored as office + that place. Callers keep sending "remote".
 * WORK_LOCATION_HOOK_OFFICE_PLACE_ID does the same for "office" requests without a place_id.
 */
export function effectiveLocation(
  location: "office" | "remote",
  placeId: string | undefined,
  env: NodeJS.ProcessEnv = process.env
): { location: "office" | "remote"; placeId?: string } {
  const remotePlace = env.WORK_LOCATION_HOOK_REMOTE_PLACE_ID?.trim();
  if (location === "remote" && remotePlace) return { location: "office", placeId: remotePlace };
  // An office request without its own place gets the default office (e.g. the "ATP" building).
  const officePlace = env.WORK_LOCATION_HOOK_OFFICE_PLACE_ID?.trim();
  if (location === "office" && !placeId && officePlace) return { location, placeId: officePlace };
  return { location, placeId };
}

export function allowedAliases(env: NodeJS.ProcessEnv = process.env): Set<string> {
  return new Set(
    (env.WORK_LOCATION_HOOK_ALIASES ?? "")
      .split(",")
      .map((a) => a.trim())
      .filter(Boolean)
  );
}

async function expectedToken(): Promise<string | undefined> {
  if (process.env.WORK_LOCATION_HOOK_TOKEN) return process.env.WORK_LOCATION_HOOK_TOKEN;
  try {
    return await getSecretStore().getSecret(HOOK_TOKEN_SECRET_NAME);
  } catch {
    return undefined;
  }
}

/** Constant-time comparison; hashing first makes the lengths equal. */
export function tokensMatch(presented: string, expected: string): boolean {
  const a = createHash("sha256").update(presented).digest();
  const b = createHash("sha256").update(expected).digest();
  return timingSafeEqual(a, b);
}

export const workLocationHookRouter = Router();

workLocationHookRouter.post("/hooks/work-location/:alias", async (req: Request, res: Response) => {
  const alias = req.params.alias ?? "";
  const correlationId = req.correlationId ?? "n/a";
  const log = childLogger({ correlationId, route: "/hooks/work-location", profileAlias: alias });

  // Unknown alias and "hook disabled" look the same, so the route cannot be probed.
  if (!allowedAliases().has(alias)) {
    res.status(404).json({ error: "not_found" });
    return;
  }

  const header = req.header("authorization");
  const presented = header?.startsWith("Bearer ") ? header.slice(7).trim() : "";
  const expected = await expectedToken();
  if (!expected) {
    log.error("work location hook has no token configured");
    res.status(503).json({ error: "hook_not_configured" });
    return;
  }
  if (!presented || !tokensMatch(presented, expected)) {
    log.warn({ rejectReason: "bad_hook_token" }, "work location hook rejected");
    audit({ action: "m365.work_location", correlationId, profileAlias: alias, outcome: "denied" });
    res.status(401).json({ error: "invalid_token" });
    return;
  }

  const parsed = bodySchema.safeParse(req.body);
  if (!parsed.success) {
    res.status(400).json({ error: "invalid_request", issues: parsed.error.issues.map((i) => `${i.path.join(".")}: ${i.message}`) });
    return;
  }
  const { scope, date } = parsed.data;
  const { location, placeId: place_id } = effectiveLocation(parsed.data.location, parsed.data.place_id);

  const connection = await new ConnectionsRepo().findByAlias(alias);
  if (!connection || connection.status !== "active") {
    res.status(404).json({ error: "connection_not_found" });
    return;
  }

  try {
    const client = createGraphClientForConnection(connection.connectionId, "calendar");
    const result = date
      ? await setWorkLocationForDate(client, { date, location, placeId: place_id, timeZone: process.env.DEFAULT_TIMEZONE ?? "Europe/Copenhagen" })
      : await setCurrentWorkLocation(client, {
          location,
          scope: scope === "day" ? "currentDay" : "currentSegment",
          placeId: place_id,
        });
    audit({ action: "m365.work_location", correlationId, connectionId: connection.connectionId, profileAlias: alias, outcome: "success", detail: `${parsed.data.location}/${date ?? scope}` });
    res.status(200).json({ ok: true, ...result });
  } catch (err) {
    const info = toGraphErrorInfo(err);
    log.warn({ graphStatus: info.statusCode, graphCode: info.code }, "work location hook failed");
    audit({ action: "m365.work_location", correlationId, connectionId: connection.connectionId, profileAlias: alias, outcome: "error", detail: String(info.statusCode) });
    // 4xx from Graph (e.g. personal account) is the caller's configuration problem; the rest is upstream.
    res.status(info.statusCode >= 400 && info.statusCode < 500 ? 422 : 502).json({ error: "graph_error", message: (err as Error).message });
  }
});
