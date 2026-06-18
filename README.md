# collab-edit

> Demo Python app for **collaborative online editing of a Word document on
> SharePoint**, end-to-end, via the Microsoft Graph API.

Upload a `.docx` to SharePoint → invite people to co-author it (in **Word for
the web** *or* the **Word desktop app**) → email them both links → and when the
**deadline** passes, automatically **revoke access, download an archival copy,
and delete** the document.

```
   invite                                   deadline reached
 ┌────────┐   upload    ┌─────────────┐   ┌──────────────────────────┐
 │ .docx  │ ──────────▶ │ SharePoint  │   │ revoke → download → delete│
 └────────┘             │  (Graph)    │   └──────────────────────────┘
      │  grant edit + createLink + sendMail        ▲
      ▼                                            │ cleanup / cleanup-due
 ┌──────────────────────────────────────────┐     │
 │ email to each invitee:                    │     │
 │  🌐 Edit in Word for the web              │     │
 │  💻 Open in the Word desktop app (ms-word)│ ────┘  (co-author live)
 └──────────────────────────────────────────┘
```

## Why two links?

| Link | Opens | Format |
|------|-------|--------|
| 🌐 Online | Word for the web (browser) | `…/:w:/s/<site>/<token>` (Graph `createLink`) |
| 💻 Desktop | Installed Word app | `ms-word:ofe\|u\|<same sharing URL>` (`ofe` = open for edit) |

Both target the **same** SharePoint document and use the **same `createLink`
sharing URL**, so web and desktop edits merge in real time via co-authoring. The
desktop link prefixes that sharing URL with `ms-word:ofe|u|` — note `webUrl` is a
WOPI/`Doc.aspx` redirect the `ms-word:` handler can't open.

## Quickstart

```bash
# 1. Install
python -m venv .venv && . .venv/bin/activate      # Windows: .\.venv\Scripts\Activate.ps1
pip install -e ".[dev]"

# 2. Configure (one-time tenant setup in docs/04-tenant-setup.md)
cp .env.example .env       # then edit .env

# 3. Render the email locally — no tenant needed:
collab-edit preview-email --doc Demo.docx

# 4. Real run:
collab-edit invite -f ./Demo.docx -i alice@contoso.com:Alice -d 3d
collab-edit list
collab-edit cleanup <session-id>          # after the deadline (or --force)
```

### Fastest start: paste a token (no app secret)

Have a Graph token already (e.g. Graph Explorer or `az account get-access-token
--scope https://graph.microsoft.com/.default`)? Skip MSAL setup entirely:

```bash
export COLLAB_ACCESS_TOKEN="<token>"            # or pass --token per command
collab-edit invite -f ./Demo.docx -i you@contoso.com:You -d 1h --no-email
```

A *delegated* token sends mail as you — set `COLLAB_MAIL_SENDER=me`. Tokens are
short-lived (~60–90 min), so use the secret/cert flow for the delayed
`cleanup-due` job. See [docs/04](docs/04-tenant-setup.md) → *Option C*.

## Commands

| Command | Purpose |
|---------|---------|
| `invite` | Upload, grant edit, email both links, persist a session. |
| `cleanup` | Revoke / download / delete one session (post-deadline, or `--force`). |
| `cleanup-due` | Clean up every expired session — cron / Task Scheduler entry point. |
| `status` / `list` | Inspect sessions. |
| `preview-email` | Render the invitation email offline. |

Full reference: [docs/06-operations-runbook.md](docs/06-operations-runbook.md).

## How it works

- **App-only auth** (MSAL client-credentials; secret *or* certificate).
- A thin, retrying **Graph client** (handles 429/503 backoff, error mapping).
- **Services** for SharePoint files, sharing/permissions, and mail.
- An **orchestrator** that sequences the lifecycle and persists each session as
  JSON, so cleanup can run later/elsewhere with no rediscovery.

Architecture diagram and rationale: [docs/02-architecture.md](docs/02-architecture.md).

## Required Graph permissions (application)

- `Sites.ReadWrite.All` (or `Sites.Selected`) — file upload/share/download/delete
- `Mail.Send` — invitation emails (constrain with an Application Access Policy)

## Testing

```bash
pytest -m "not integration"                 # offline unit suite
pytest -m "not integration" --cov           # with coverage
COLLAB_RUN_INTEGRATION=1 pytest -m integration   # live, self-cleaning
```

See [docs/05-testing.md](docs/05-testing.md).

## Documentation

| Doc | |
|-----|--|
| [01 — Specification](docs/01-specification.md) | Requirements, endpoints, acceptance criteria. |
| [02 — Architecture](docs/02-architecture.md) | Layers, modules, sequences, decisions. |
| [03 — Implementation plan](docs/03-implementation-plan.md) | Build phases & conventions. |
| [04 — Tenant setup](docs/04-tenant-setup.md) | Entra app, permissions, SharePoint, mail policy. |
| [05 — Testing](docs/05-testing.md) | Unit + integration strategy. |
| [06 — Operations runbook](docs/06-operations-runbook.md) | Running & scheduling. |

## Project layout

```
src/collab_edit/        # package
  config.py auth.py graph_client.py models.py store.py orchestrator.py cli.py
  services/             # sharepoint.py sharing.py mail.py
  templates/            # invitation.html.j2 / .txt.j2
tests/unit/             # offline unit tests
tests/integration/      # gated live test
docs/                   # specification, architecture, setup, testing, runbook
```

## Disclaimer

This is a **demo**. For production, harden as noted in the docs: certificate
auth, `Sites.Selected`, Application Access Policy for mail, a real scheduler,
and a durable session store.

## License

MIT.
