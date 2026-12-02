import { afterAll, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import express from "express";
import type { Server } from "node:http";
import type { AddressInfo } from "node:net";

const shared = vi.hoisted(() => ({
  posts: [] as Array<{ path: string; body: unknown }>,
  puts: [] as Array<{ path: string; body: unknown }>,
  view: [] as unknown[],
  graphError: undefined as undefined | { statusCode: number; message: string },
  connection: { connectionId: "c-1", alias: "work", status: "active" } as { connectionId: string; alias: string; status: string } | undefined,
}));

vi.mock("../../src/config/secrets.js", () => ({ getSecretStore: () => ({ getSecret: async () => "kv-secret" }) }));
vi.mock("../../src/logging/audit.js", () => ({ audit: () => undefined }));
vi.mock("../../src/storage/connectionsRepo.js", () => ({
  ConnectionsRepo: class {
    async findByAlias(alias: string) {
      return shared.connection && shared.connection.alias === alias ? shared.connection : undefined;
    }
  },
}));
vi.mock("../../src/graph/client.js", async (importOriginal) => ({
  ...(await importOriginal<typeof import("../../src/graph/client.js")>()),
  createGraphClientForConnection: () => ({
    api: (path: string) => ({
      header: () => ({ get: async () => ({ value: shared.view }) }),
      put: async (body: unknown) => {
        shared.puts.push({ path, body });
        if (shared.graphError) throw Object.assign(new Error(shared.graphError.message), { statusCode: shared.graphError.statusCode });
        return {};
      },
      post: async (body: unknown) => {
        shared.posts.push({ path, body });
        if (shared.graphError) throw Object.assign(new Error(shared.graphError.message), { statusCode: shared.graphError.statusCode });
        return undefined;
      },
    }),
  }),
}));

import { workLocationHookRouter, allowedAliases, tokensMatch, effectiveLocation } from "../../src/hooks/workLocationHook.js";

let server: Server;
let base: string;

beforeAll(() => {
  const app = express();
  app.use(express.json());
  app.use(workLocationHookRouter);
  server = app.listen(0);
  base = `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
});
afterAll(() => server.close());

beforeEach(() => {
  shared.posts.length = 0;
  shared.puts.length = 0;
  shared.view = [];
  shared.graphError = undefined;
  shared.connection = { connectionId: "c-1", alias: "work", status: "active" };
  process.env.WORK_LOCATION_HOOK_ALIASES = "work";
  process.env.WORK_LOCATION_HOOK_TOKEN = "s3cret";
});

function call(alias: string, body: unknown, token: string | undefined = "s3cret") {
  return fetch(`${base}/hooks/work-location/${alias}`, {
    method: "POST",
    headers: { "content-type": "application/json", ...(token ? { authorization: `Bearer ${token}` } : {}) },
    body: JSON.stringify(body),
  });
}

describe("work location hook", () => {
  it("sets remote for the day via setCurrentLocation", async () => {
    const res = await call("work", { location: "remote" });
    expect(res.status).toBe(200);
    expect(shared.posts).toEqual([
      { path: "/me/settings/workHoursAndLocations/occurrences/setCurrentLocation", body: { updateScope: "currentDay", workLocationType: "remote" } },
    ]);
  });

  it("passes scope and place id for office, drops place id for remote", async () => {
    await call("work", { location: "office", scope: "segment", place_id: "p-1" });
    await call("work", { location: "remote", place_id: "p-1" });
    expect(shared.posts[0]!.body).toEqual({ updateScope: "currentSegment", workLocationType: "office", placeId: "p-1" });
    expect(shared.posts[1]!.body).toEqual({ updateScope: "currentDay", workLocationType: "remote" });
  });

  it("is a 404 for aliases that are not enabled, or when disabled altogether", async () => {
    expect((await call("work-2", { location: "remote" })).status).toBe(404);
    process.env.WORK_LOCATION_HOOK_ALIASES = "";
    expect((await call("work", { location: "remote" })).status).toBe(404);
    expect(shared.posts).toHaveLength(0);
  });

  it("rejects a missing or wrong token without calling Graph", async () => {
    expect((await call("work", { location: "remote" }, "")).status).toBe(401);
    expect((await call("work", { location: "remote" }, "nope")).status).toBe(401);
    expect(shared.posts).toHaveLength(0);
  });

  it("validates the body strictly", async () => {
    expect((await call("work", { location: "beach" })).status).toBe(400);
    expect((await call("work", { location: "remote", extra: 1 })).status).toBe(400);
    expect(shared.posts).toHaveLength(0);
  });

  it("reports an inactive or missing connection as 404", async () => {
    shared.connection = { connectionId: "c-1", alias: "work", status: "revoked" };
    expect((await call("work", { location: "remote" })).status).toBe(404);
  });

  it("maps a Graph 4xx to 422 and a Graph 5xx to 502", async () => {
    shared.graphError = { statusCode: 400, message: "not supported" };
    expect((await call("work", { location: "remote" })).status).toBe(422);
    shared.graphError = { statusCode: 503, message: "down" };
    expect((await call("work", { location: "remote" })).status).toBe(502);
  });

  it("sets any day by PUTting that day's occurrences, skipping time off", async () => {
    const seg = (id: string, h: number, type = "unspecified") => ({
      id,
      workLocationType: type,
      recurrenceId: "rec-1",
      start: { dateTime: `2026-12-10T0${h}:00:00.0000000`, timeZone: "Romance Standard Time" },
      end: { dateTime: `2026-12-10T0${h + 1}:00:00.0000000`, timeZone: "Romance Standard Time" },
    });
    shared.view = [seg("a/b=", 7), seg("c", 8), seg("t", 9, "timeOff")];
    const res = await call("work", { location: "office", date: "2026-12-10", place_id: "p-1" });
    expect(res.status).toBe(200);
    expect(await res.json()).toMatchObject({ date: "2026-12-10", occurrences_updated: 2 });
    expect(shared.posts).toHaveLength(0);
    expect(shared.puts.map((p) => p.path)).toEqual([
      "/me/settings/workHoursAndLocations/occurrences/a%2Fb%3D",
      "/me/settings/workHoursAndLocations/occurrences/c",
    ]);
    expect(shared.puts[0]!.body).toMatchObject({ workLocationType: "office", placeId: "p-1", recurrenceId: "rec-1", start: { timeZone: "Romance Standard Time" } });
  });

  it("returns 422 for a day with no occurrence and 400 for a bad date", async () => {
    expect((await call("work", { location: "remote", date: "2026-12-12" })).status).toBe(422);
    expect((await call("work", { location: "remote", date: "12/12/2026" })).status).toBe(400);
  });

  it("stores remote as office + the configured Hjemme place", async () => {
    process.env.WORK_LOCATION_HOOK_REMOTE_PLACE_ID = "home-1";
    try {
      await call("work", { location: "remote" });
      await call("work", { location: "office" });
    } finally {
      delete process.env.WORK_LOCATION_HOOK_REMOTE_PLACE_ID;
    }
    expect(shared.posts[0]!.body).toEqual({ updateScope: "currentDay", workLocationType: "office", placeId: "home-1" });
    expect(shared.posts[1]!.body).toEqual({ updateScope: "currentDay", workLocationType: "office" });
    expect(effectiveLocation("remote", undefined, {})).toEqual({ location: "remote", placeId: undefined });
  });

  it("gives office requests the default office place unless they bring their own", async () => {
    process.env.WORK_LOCATION_HOOK_OFFICE_PLACE_ID = "atp-1";
    try {
      await call("work", { location: "office" });
      await call("work", { location: "office", place_id: "other" });
      await call("work", { location: "remote" });
    } finally {
      delete process.env.WORK_LOCATION_HOOK_OFFICE_PLACE_ID;
    }
    expect(shared.posts[0]!.body).toEqual({ updateScope: "currentDay", workLocationType: "office", placeId: "atp-1" });
    expect(shared.posts[1]!.body).toEqual({ updateScope: "currentDay", workLocationType: "office", placeId: "other" });
    expect(shared.posts[2]!.body).toEqual({ updateScope: "currentDay", workLocationType: "remote" });
  });

  it("helpers", () => {
    expect([...allowedAliases({ WORK_LOCATION_HOOK_ALIASES: " work , work-2 ," })]).toEqual(["work", "work-2"]);
    expect(tokensMatch("a", "a")).toBe(true);
    expect(tokensMatch("a", "ab")).toBe(false);
  });
});
