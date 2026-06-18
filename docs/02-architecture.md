# 02 — Architecture

## 1. Overview

`collab-edit` is a layered, dependency-injected Python application. Each layer
has one responsibility and depends only on the layer below it, which keeps the
business logic testable without a network.

```
┌──────────────────────────────────────────────────────────────┐
│  CLI  (cli.py — typer)                                         │
│  parses args, sets up logging, prints results                 │
└───────────────┬───────────────────────────────────────────────┘
                │ calls
┌───────────────▼───────────────────────────────────────────────┐
│  Orchestrator (orchestrator.py)                                │
│  start_collaboration() / cleanup() / cleanup_due()             │
│  sequences the services and persists sessions                  │
└───┬───────────────┬───────────────┬───────────────┬───────────┘
    │               │               │               │
┌───▼────────┐ ┌────▼──────┐ ┌──────▼─────┐ ┌────────▼────────┐
│ SharePoint │ │  Sharing  │ │   Mail     │ │  SessionStore   │
│  service   │ │  service  │ │  service   │ │ (JSON on disk)  │
└───┬────────┘ └────┬──────┘ └──────┬─────┘ └─────────────────┘
    │               │               │
    └───────────────┴───────────────┘
                    │ uses
        ┌───────────▼────────────┐
        │  GraphClient            │   HTTP + retry + error mapping
        │  (graph_client.py)      │
        └───────────┬────────────┘
                    │ token
        ┌───────────▼────────────┐
        │  MsalTokenProvider      │   MSAL client-credentials flow
        │  (auth.py)              │
        └───────────┬────────────┘
                    │
            Microsoft Graph API  ◀── Entra ID (token) / SharePoint / Exchange
```

## 2. Modules

| Module | Responsibility |
|--------|----------------|
| `config.py` | `Settings` (pydantic-settings). Validates credentials & target at load. |
| `errors.py` | Exception hierarchy (`CollabEditError` → `ConfigError`, `AuthError`, `GraphError`/`NotFoundError`, `SessionNotFoundError`). |
| `auth.py` | `MsalTokenProvider` — app-only token acquisition; `TokenProvider` Protocol for substitution in tests. |
| `graph_client.py` | `GraphClient` — bearer injection, URL building, retry/backoff, Graph-error parsing, paging, upload/download helpers. |
| `models.py` | Domain models: `DriveItemRef`, `EditLinks`, `Invitee`, `GrantedPermission`, `CollaborationSession`. |
| `store.py` | `SessionStore` — JSON persistence of sessions. |
| `services/sharepoint.py` | Resolve site/drive; upload (simple + chunked); download; delete. |
| `services/sharing.py` | `invite`, `createLink`, list/revoke permissions; build the two edit links. |
| `services/mail.py` | Render (Jinja2) and send the invitation email via `sendMail`. |
| `orchestrator.py` | Lifecycle workflows + service wiring (`from_settings`). |
| `cli.py` | Typer command surface. |
| `templates/` | `invitation.html.j2`, `invitation.txt.j2`. |

## 3. Key design decisions

### 3.1 Dependency injection over globals
Every collaborator is passed in (`GraphClient` takes a `TokenProvider` and a
`requests.Session`; services take a `GraphClient`; the orchestrator takes the
services). This is what makes the unit tests fast and network-free: a
`FakeGraphClient` is substituted at the seam.

### 3.2 A thin, generic Graph client
`GraphClient` knows nothing about SharePoint. It only does HTTP + auth + retry +
error mapping. SharePoint/sharing/mail semantics live in the services. This
keeps retry/throttling logic in exactly one place (NFR-2).

### 3.3 App-only auth (with a token escape hatch)
The cleanup phase runs unattended (after a deadline, likely from a scheduler),
so a signed-in user can't be assumed. Client-credentials (app-only) is the
correct grant. MSAL caches tokens in memory and refreshes as needed.

Because `GraphClient` depends only on the `TokenProvider` Protocol, a second
implementation — `StaticTokenProvider` — lets an operator paste a pre-generated
token (`COLLAB_ACCESS_TOKEN` / `--token`) and skip MSAL entirely. This is ideal
for quick trials with a Graph Explorer / `az` token. `from_settings` (via
`_default_token_provider`) selects `StaticTokenProvider` when a token is present
and `MsalTokenProvider` otherwise — no other layer is aware of the difference.
The trade-off (documented for operators): static tokens are short-lived and
unrefreshed, so the delayed `cleanup-due` path still needs the MSAL flow.

### 3.4 Idempotency
- Uploads use `@microsoft.graph.conflictBehavior=replace`.
- `cleanup` on an already-cleaned session is a no-op.
- `revoke_all` tolerates permissions that are already gone (404 swallowed).

### 3.5 Session as the unit of state
A `CollaborationSession` JSON file captures everything cleanup needs, so the
revoke/download/delete phase requires **no rediscovery** and can run in a
separate process much later.

## 4. Data model

```
CollaborationSession
├── session_id        : str (12-hex)
├── created_at        : datetime (UTC)
├── deadline          : datetime (UTC)
├── item              : DriveItemRef { drive_id, item_id, name, web_url }
├── links             : EditLinks   { online_url, desktop_url }
├── invitees          : [ Invitee { email, display_name? } ]
├── permissions       : [ GrantedPermission { email, permission_id, role } ]
├── status            : "active" | "cleaned_up"
├── cleaned_up_at     : datetime?
└── downloaded_path   : str?
```

## 5. Sequence — invite phase

```
Operator → CLI : invite --file --invitee --deadline
CLI → Orchestrator : start_collaboration(...)
Orchestrator → SharePoint : upload(docx)
  SharePoint → Graph : resolve site, resolve drive, PUT content
Orchestrator → Sharing : build_links(item)
  Sharing → Graph : POST createLink (edit, organization)
  Sharing        : desktop_url = ms-word:ofe|u|<web_url>
Orchestrator → Sharing : invite(item, invitees)
  Sharing → Graph : POST invite (roles=[write], requireSignIn)
Orchestrator → Store : save(session)
Orchestrator → Mail : send_invitation(...) per invitee
  Mail → Graph : POST users/{sender}/sendMail
CLI ← Orchestrator : session
```

## 6. Sequence — cleanup phase

```
Scheduler → CLI : cleanup-due   (or: cleanup <id>)
CLI → Orchestrator : cleanup_due()
Orchestrator → Store : list_sessions()
  for each active & past-deadline session:
    Orchestrator → Sharing : revoke_all(item, permission_ids)
      Sharing → Graph : DELETE permissions/{id}  (404-tolerant)
    Orchestrator → SharePoint : download(item, download_dir)
      SharePoint → Graph : GET items/{id}/content
    Orchestrator → SharePoint : delete(item)
      SharePoint → Graph : DELETE items/{id}
    Orchestrator → Store : save(session status=cleaned_up)
```

## 7. Error handling strategy

| Failure | Behaviour |
|---------|-----------|
| Bad/missing config | `ConfigError` at startup; CLI exits 2. |
| Token failure | `AuthError`; CLI exits 1. |
| Graph 404 | `NotFoundError` (subclass of `GraphError`); cleanup treats missing permissions as already-revoked. |
| Graph 429/503/504 | Transparent retry with backoff (max 3) honouring `Retry-After`. |
| Other Graph 4xx/5xx | `GraphError` with status/code/request-id surfaced for support. |

## 8. Extensibility notes

- **Real scheduler**: wrap `cleanup_due()` in APScheduler or run via cron /
  Windows Task Scheduler / an Azure Function timer trigger.
- **Sites.Selected**: swap the tenant-wide grant for per-site app permissions
  with no code change (only consent differs).
- **Storage backend**: `SessionStore` is a single seam — replace the JSON
  implementation with a DB/table-storage adapter behind the same interface.
- **Templating/branding**: edit the Jinja2 templates only.
