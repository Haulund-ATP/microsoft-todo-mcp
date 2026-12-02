# Operations

## Finding the owner's identity claim value

`ADMIN_OWNER_CLAIM_VALUE` must be a stable claim from the deployment
owner's Microsoft account id token — by default `oid` (object id), which
does not change even if the account's email/UPN is renamed.

To find it before the first deploy:

1. Temporarily set `ADMIN_OWNER_CLAIM_VALUE=DISCOVER` (any placeholder) and
   deploy, or run the server locally against a dev tenant.
2. Attempt an owner login (`/oauth/owner/login`); it will be denied, but
   the audit log (`admin.login_denied`) is emitted — however it
   intentionally does **not** log the claim value itself (no PII in logs).
3. Instead, use `scripts/provision.ps1`, which prompts you interactively
   to paste the value — retrieve it ahead of time via `az ad signed-in-user
   show --query id` (for a work/school account) or by inspecting the
   decoded id token from a manual OAuth test against the Entra app
   registration (for a personal Microsoft account, use
   `https://jwt.ms` after a manual sign-in test — never paste a real token
   into a third-party site in a production incident, only for initial
   setup with a throwaway test).
4. Update the Key Vault secret `admin-owner-claim-value` directly if you
   need to change it later:
   ```powershell
   az keyvault secret set --vault-name <kv-name> --name admin-owner-claim-value --value <new-value>
   ```
   Then restart the Container App revision so the new value takes effect
   (env values referencing Key Vault secrets are read at container start).

## Rotating secrets

| Secret | How to rotate | Blast radius if delayed |
|---|---|---|
| `mcp-oauth-signing-key` | Generate a new ES256 JWK (see `provision.ps1`'s `New-EcP256JwkJson`), update the Key Vault secret, restart the app. All previously issued MCP access tokens become invalid immediately (clients re-authorize via refresh token). | Low — short-lived tokens anyway. |
| `session-cookie-secret` / `csrf-cookie-secret` | Rotate via `az keyvault secret set` + restart. All active owner sessions are invalidated. | Low. |
| `msal-cache-encryption-key` | **Do not rotate casually** — rotating without re-encrypting existing cache blobs makes them undecryptable, forcing re-authentication of every connection. If rotating, plan a maintenance window and re-run the Microsoft sign-in for each connection afterward. | High if done carelessly. |
| `work-location-hook-token` | Generate a new random value (e.g. `openssl rand -base64 48`), `az keyvault secret set`, restart, then update the Authorization header in the calling flow. | Low — only lets a caller mark today's work location. |
| `graph-client-secret` | Rotate on the Entra app registration first, then update the Key Vault secret, then restart. | Medium — Graph calls fail with 401 until updated. |

## Work location trigger (for flows)

`POST /hooks/work-location/{alias}` marks the owner's Outlook work location for
today, so a flow (e.g. Power Automate at ATP) can keep two accounts in step.

- Enabled per connection alias through `WORK_LOCATION_HOOK_ALIASES` (comma list; set to `work`
  in `infra/modules/containerApp.bicep`). Empty means the route does not exist (404).
- Auth is one static secret, Key Vault `work-location-hook-token` (env `WORK_LOCATION_HOOK_TOKEN` locally),
  sent as `Authorization: Bearer <secret>`.
- Body: `{ "location": "office" | "remote", "date": "YYYY-MM-DD", "scope": "day" | "segment", "place_id": "<guid, office only>" }`.
  With `date` any day can be set (the hook PUTs that day's work plan occurrences, verified live); `scope` is then ignored.
  Without `date` only today is set (`scope` defaults to `day`).
- `WORK_LOCATION_HOOK_OFFICE_PLACE_ID` (optional): default place (e.g. the "ATP" building) for `office` requests that carry no `place_id`.
- A day with no occurrence (weekend, non-working day, time off) answers 422. Only office/remote can be set.
  Work/school accounts only; the connection needs the `calendar` module.
- Answers: 200 `{ok:true,...}`, 400 bad body, 401 bad token, 404 unknown alias/connection, 422 Graph refused, 502 Graph down.

```
curl -X POST https://<host>/hooks/work-location/work   -H "Authorization: Bearer $TOKEN" -H "Content-Type: application/json"   -d '{"location":"remote"}'
```

In Power Automate use the HTTP action: method POST, that URI, header `Authorization` = `Bearer <secret>`,
header `Content-Type` = `application/json`, and the JSON body.

## Reading logs

Logs go to the Log Analytics workspace (`enableLogAnalytics`, on by
default). Without it they exist only in the live console stream, which is
lost every time the replica scales to zero — an incident that is noticed a
few minutes late can't be investigated (2026-10-13). For live tailing,
`az containerapp logs show --follow` still works.

Audit events (`src/logging/audit.ts`) are structured `pino` lines with
`"audit": true` and an `action` field (see the `AuditAction` union):

```kusto
ContainerAppConsoleLogs_CL
| where Log_s has "\"audit\":true"
| project TimeGenerated, Log_s
| order by TimeGenerated desc
```

### "ChatGPT asks me to reconnect" — why was a token rejected?

Every rejected OAuth/MCP request is logged at `warn` with an
`rejectReason`:

| Category | Meaning |
|---|---|
| `refresh_reuse` | A used refresh token was replayed after the grace window; the session was revoked. Expect a reconnect. |
| `refresh_expired` / `refresh_revoked` / `refresh_unknown` / `refresh_client_mismatch` | The client's refresh token is no longer usable. |
| `code_unknown` / `code_consumed` / `code_expired` / `code_client_mismatch` / `code_redirect_mismatch` / `pkce_mismatch` | The authorization-code exchange after "Giv adgang" failed. |
| `bearer_expired` / `bearer_audience_mismatch` / `bearer_issuer_mismatch` / `bearer_bad_signature` / `bearer_malformed` | `/mcp` rejected the access token. |
| `authorize_*` / `approve_*` | The consent page request itself was invalid. |

`oauth.refresh_concurrent` audit lines are parallel refreshes absorbed by
the grace window — normal for ChatGPT, not a problem.

```kusto
ContainerAppConsoleLogs_CL
| where Log_s has "rejectReason" or Log_s has "oauth.refresh"
| project TimeGenerated, Log_s
| order by TimeGenerated desc
```

Request lines carry method, redacted URL, user agent, client IP and
status only; `/health` and `/ready` probes are not logged.

## Expired OAuth rows

Authorization codes, refresh tokens and pending sign-ins expired for more
than a day are deleted at startup and then daily
(`src/storage/cleanup.ts`); the count is logged as `expired oauth rows
cleaned up`.

## Diagnosing a stuck/erroring connection

1. Check `/accounts` — the status badge (`active` / `expired` / `revoked`
   / `consent_required` / `error`) is the first signal.
2. `consent_required` — a tenant admin needs to grant consent; the admin
   consent URL is included in the error text surfaced both in `/accounts`
   activity and in any tool call that hits it (`src/tools/errors.ts`).
3. `error` — check `errorDetail` on the connection record (only generic
   markers like `silent_token_acquisition_failed` are stored, never raw
   Graph error bodies) and the correlated structured logs by
   `correlationId`.
4. When in doubt, use the "Reauth" action on `/accounts` — it re-runs the
   Microsoft sign-in and updates the connection in place.

## Live checklist verification

`tests/unit/todoApi.test.ts`, `tests/unit/verification.test.ts`, and
`tests/unit/diagnostics.test.ts` cover everything that can be verified
against a mocked Graph client: request shapes, field-scoping, PATCH-payload
construction, read-after-write verification logic (verified/delayed/
inconsistent), and per-call diagnostics. None of these can reproduce
Microsoft's own shared-list sync behavior between real participants, or
prove/disprove a Microsoft-side data-loss bug — see `docs/security.md` for
the current root-cause status and classification rule.

### Single-account live test (opt-in, not run in CI)

`scripts/live-checklist-test.ts` exercises the real, deployed request path
end-to-end against one real, already-connected Microsoft account and one
dedicated test list it creates itself (never an existing list). It creates a
task, adds three checklist items, updates the task title, completes and
reopens the task, updates one checklist item, and verifies after each step
that the expected items are still present — logging each step's
`verificationStatus` and any Graph `request-id` captured. It deletes the test
list when done, whether or not the run passed.

Requires the same environment/credentials as the running server (Key Vault,
Table Storage) — run it from a shell where `loadEnv()` already succeeds, or
via `az containerapp exec`:

```powershell
npm run test:live-checklist -- --connection-id <connectionId>
```

This is **not** part of `npm test` (vitest is configured to only pick up
`tests/unit/**`) and must not be added to any CI pipeline that runs against
production data — it's a manual diagnostic tool.

### Manual two-account cross-check (optional, no credential access required)

If a second Microsoft account/participant on the same shared list is
available, they can independently confirm what they see **without** being
given any credentials or taking part in fixing anything — this is a
read-only comparison, not a prerequisite for the tool to work:

1. Share a Microsoft To Do list from Account A to Account B (in the To Do
   app, not via this server).
2. From Account A's connection, call `get_task_with_checklist` on a task in
   that list (or run the live test above against it) — note the returned
   `task.etag`, `task.lastModifiedDateTime`, and checklist item IDs.
3. Ask the Account B participant to open the same task in the To Do app (or,
   if they also have a connection to this server, call
   `get_task_with_checklist` themselves) and report what they see.
4. Compare: if Account A's own fresh Graph read is correct but Account B's
   fresh Graph read (not just their To Do client's cached view) disagrees,
   that points at Microsoft's shared-list backend rather than this server —
   see the classification rule in `docs/security.md`.

## Known TODOs left for a human / live-Azure step

- **Exact managed-identity RBAC role assignment propagation timing**: role
  assignments can take a few minutes to propagate; if the very first
  deploy's container fails readiness checks with authorization errors
  against Key Vault/Storage, wait ~5 minutes and restart the revision
  before assuming something is misconfigured.
- **Admin-UI form for pre-registering a static OAuth client** (see
  `docs/oauth.md` "pre-registered" path) is not built — currently requires
  directly inserting a row into the `oauthclients` Table via `az storage
  entity insert` or the Storage Explorer if you need this fallback.
- **CIMD (Client ID Metadata Documents) support** is not implemented — see
  `docs/oauth.md` for why DCR was chosen instead, and what a future CIMD
  add-on would touch.
