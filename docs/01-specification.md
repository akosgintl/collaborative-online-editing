# 01 — Functional & Technical Specification

## 1. Purpose

`collab-edit` is a demo Python application that automates a short-lived
**collaborative editing** workflow for a single Word document on **SharePoint
Online**, driven entirely through the **Microsoft Graph API**.

It demonstrates the full lifecycle:

1. **Upload** a `.docx` to a SharePoint site / document library / folder.
2. **Invite** one or more users to co-author the document, granting them edit
   permission.
3. **Notify** each invitee by email with **two** ways to open the document:
   - **Word for the web** (browser, real-time co-authoring), and
   - the **installed Word desktop app** (via an `ms-word:` protocol link).
4. **Enforce a deadline**: after it passes, **revoke** the invitees' access,
   **download** an archival copy of the final document, and **delete** it from
   SharePoint.

## 2. Actors

| Actor | Description |
|-------|-------------|
| **Operator** | Runs the CLI (or schedules it). Owns the document and the deadline. |
| **Invitee** | A person invited to co-author. Receives the email, edits in web or desktop Word. |
| **The app (daemon)** | Authenticates as an Entra ID application (app-only) and performs all Graph operations. |

## 3. Functional requirements

| ID | Requirement |
|----|-------------|
| FR-1 | Upload a local `.docx` to a configurable SharePoint site, library, and optional folder. |
| FR-2 | Support files > 4 MiB via a resumable upload session. |
| FR-3 | Grant edit (or read) permission to a list of invitees by email. |
| FR-4 | Produce both an online edit URL and an `ms-word:` desktop URL for the document. |
| FR-5 | Send each invitee an HTML email containing both links and the deadline. |
| FR-6 | Persist a session record (item id, drive id, granted permission ids, links, deadline). |
| FR-7 | On/after the deadline: revoke every granted permission for the session. |
| FR-8 | Download an archival copy of the document to local disk before deletion. |
| FR-9 | Delete the document from SharePoint after archiving. |
| FR-10 | A `cleanup-due` command processes all sessions whose deadline passed (cron-friendly). |
| FR-11 | All operations idempotent / safe to re-run (e.g. cleanup of an already-clean session is a no-op). |

## 4. Non-functional requirements

| ID | Requirement |
|----|-------------|
| NFR-1 | **Auth**: app-only (client credentials) using a client secret *or* certificate. |
| NFR-2 | **Resilience**: automatic retry with backoff on Graph throttling (429) and 503/504, honouring `Retry-After`. |
| NFR-3 | **Config**: 12-factor — all settings from environment / `.env`, validated at startup. |
| NFR-4 | **Observability**: structured logging at each lifecycle step. |
| NFR-5 | **Testability**: business logic unit-tested with no network; a gated live integration test. |
| NFR-6 | **Security**: secrets never logged; least-privilege Graph permissions; HTTPS only. |
| NFR-7 | **Portability**: pure Python ≥ 3.10, Windows/macOS/Linux. |

## 5. The two edit links — how they work

| Link | Format | Behaviour |
|------|--------|-----------|
| **Online** | sharing URL from `createLink` `type=edit`, e.g. `https://…sharepoint.com/:w:/s/<site>/<token>` | Opens in **Word for the web**; multiple users co-author live. |
| **Desktop** | `ms-word:ofe\|u\|<same sharing URL>` | The `ms-word:` protocol handler (installed with Office) launches **Word desktop**; `ofe` = *open for edit*, `u` = the document URL. Word resolves the sharing link and joins the same co-authoring session. |

Both links point at the **same** SharePoint-hosted document (and both use the
**same `createLink` sharing URL**), so edits in web and desktop are merged in
real time by SharePoint's co-authoring engine.

> ⚠️ **Don't use `driveItem.webUrl` for the desktop link.** For Office files
> Graph's `webUrl` is a WOPI/Office-Online redirect (`…/_layouts/15/Doc.aspx?sourcedoc=…`)
> that the `ms-word:` handler **cannot** open. Per Microsoft's Office URI Schemes
> docs the URL must be a *direct link to the file (not a redirect)*. The
> `createLink` **sharing URL** satisfies this — it carries the access grant, so
> Word can resolve it — which is why the app prefixes that same URL with
> `ms-word:ofe|u|` for the desktop button.

## 6. Permissions model

- Invitees are granted access via the driveItem **`invite`** action with
  `roles: ["write"]` and `requireSignIn: true` (each invitee must sign in with
  their own M365 / guest account — required for genuine co-authoring identity).
- The app additionally creates an **organization-scoped edit link**
  (`createLink`) used as the *online* URL in the email.
- On cleanup, the app deletes exactly the permission objects it recorded at
  invite time (it does not touch inherited or pre-existing permissions).

## 7. Microsoft Graph endpoints used

| Step | Method | Endpoint |
|------|--------|----------|
| Resolve site | `GET` | `/sites/{host}:/{site-path}` |
| Resolve library (drive) | `GET` | `/sites/{site-id}/drives` |
| Upload (small) | `PUT` | `/drives/{drive-id}/root:/{path}:/content` |
| Upload (large) | `POST` + `PUT` | `/drives/{drive-id}/root:/{path}:/createUploadSession` then chunked `PUT` |
| Invite users | `POST` | `/drives/{drive-id}/items/{item-id}/invite` |
| Create edit link | `POST` | `/drives/{drive-id}/items/{item-id}/createLink` |
| List permissions | `GET` | `/drives/{drive-id}/items/{item-id}/permissions` |
| Revoke permission | `DELETE` | `/drives/{drive-id}/items/{item-id}/permissions/{perm-id}` |
| Download | `GET` | `/drives/{drive-id}/items/{item-id}/content` |
| Delete | `DELETE` | `/drives/{drive-id}/items/{item-id}` |
| Send email | `POST` | `/users/{sender}/sendMail` |

## 8. Required application (app-only) Graph permissions

| Permission | Why |
|------------|-----|
| `Sites.ReadWrite.All` (or `Files.ReadWrite.All`) | Upload / share / download / delete files. |
| `Mail.Send` | Send invitation emails from a mailbox. |

> All are **Application** permissions and require **admin consent**. See
> [04-tenant-setup.md](04-tenant-setup.md). For tighter scope, consider
> `Sites.Selected` with per-site grants (noted in the setup doc).

### Auth alternatives

The app supports three credential modes (see [04-tenant-setup.md](04-tenant-setup.md)):
1. **Client secret** (app-only, MSAL).
2. **Certificate** (app-only, MSAL).
3. **Pre-generated access token** (`COLLAB_ACCESS_TOKEN` / `--token`) — bypasses
   MSAL; ideal for quick trials with a Graph Explorer / `az` token. A *delegated*
   token sends mail as the signed-in user (`COLLAB_MAIL_SENDER=me`). Tokens are
   short-lived and unrefreshed, so the delayed `cleanup-due` run still needs
   mode 1 or 2.

## 9. Out of scope (demo simplifications)

- No web UI; CLI only.
- Session state stored as JSON files (no database).
- The scheduler is external (cron / Task Scheduler invoking `cleanup-due`);
  no long-running daemon is bundled.
- Conflict resolution / version history beyond what SharePoint provides natively.
- Multi-document batch campaigns (one document per session).

## 10. Acceptance criteria

- `collab-edit invite …` uploads the doc, returns a session id, and (unless
  `--no-email`) sends each invitee an email with both links.
- Invitees can open and co-edit the document in both web and desktop Word.
- `collab-edit cleanup <id>` (after the deadline) revokes access, writes a copy
  to the download dir, and deletes the SharePoint item.
- The full unit-test suite passes offline; the gated integration test passes
  against a configured tenant.
