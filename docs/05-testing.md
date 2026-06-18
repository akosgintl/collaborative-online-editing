# 05 — Testing

## Strategy

Two tiers, clearly separated:

| Tier | What | Network? | When |
|------|------|----------|------|
| **Unit** | Every module's logic in isolation. Graph is replaced by a `FakeGraphClient`; MSAL by a fake app; HTTP by the `responses` library. | No | Every commit / CI. |
| **Integration** | Full lifecycle against a real M365 tenant. Self-cleaning. | Yes | On demand / nightly with creds. |

The architecture's dependency injection is what makes the unit tier possible
without mocking the world: substitution happens at three clean seams —
`TokenProvider`, `GraphClient`, and the service constructors.

## Layout

```
tests/
├── conftest.py                 # shared fixtures + FakeGraphClient + sample .docx
├── unit/
│   ├── test_config.py          # credential validation, path normalization
│   ├── test_auth.py            # MSAL token success/failure (fake app)
│   ├── test_graph_client.py    # retry/backoff, error mapping, paging (responses)
│   ├── test_models.py          # deadline logic
│   ├── test_store.py           # JSON persistence round-trip
│   ├── test_sharepoint.py      # site/drive resolution, simple+chunked upload, dl, delete
│   ├── test_sharing.py         # invite body, createLink scope, revoke tolerance
│   ├── test_mail.py            # template render (both links), sendMail body
│   ├── test_orchestrator.py    # full invite + cleanup flows, idempotency, cleanup_due
│   └── test_cli.py             # command wiring, parsers, exit codes
└── integration/
    ├── conftest.py             # gating fixtures (skips unless enabled)
    └── test_live_workflow.py   # upload→invite→links→revoke→download→delete
```

## What the unit tests prove

- **Config**: refuses zero or two credential types; computes authority; normalizes site path.
- **Auth**: returns the token; raises `AuthError` on MSAL error/!dict; requests `.default` scope.
  `StaticTokenProvider` returns the (stripped) pasted token, rejects empty, and warns on an
  expired JWT; `token_expiry` parses `exp` and returns `None` for malformed input.
- **Config (token mode)**: a pre-generated `access_token` is a valid standalone credential
  (no tenant/client/secret); it may coexist with other creds; MSAL mode still requires
  tenant + client. `_default_token_provider` selects static vs MSAL by config.
- **Mail (delegated)**: `mail_sender="me"` posts to `me/sendMail`; an explicit UPN posts to
  `users/{upn}/sendMail`.
- **CLI (`--token`)**: the flag and `COLLAB_ACCESS_TOKEN` env both propagate into settings;
  an absent token is omitted (never clobbers `.env`).
- **GraphClient**: sends `Bearer`; maps 404→`NotFoundError`, other 4xx/5xx→`GraphError`
  (status/code captured); retries 429/503 honouring `Retry-After`, then gives up after
  `max_retries`; follows `@odata.nextLink`; passes absolute URLs through unchanged.
- **SharePoint**: path-addressed site resolution (and root-site case); drive match by name
  (and not-found error); simple PUT upload with `conflictBehavior=replace`; **chunked**
  upload session for > 4 MiB; download writes bytes; delete hits the right URL.
- **Sharing**: invite request body (`roles`, `requireSignIn`, `sendInvitation`, recipients);
  empty-invitee no-op; `createLink` organization vs anonymous scope; desktop URL format;
  `revoke_all` tolerates already-deleted permissions; permission-email extraction fallbacks.
- **Mail**: HTML & text render contain **both** links + deadline + name; `sendMail` payload
  shape; missing-sender guard; render-only construction with no client.
- **Orchestrator**: end-to-end invite (upload→links→invite→persist→email); `--no-email`;
  invitee-required guard; cleanup revokes+downloads+deletes; skip-before-deadline; `--force`;
  idempotent re-cleanup; `cleanup_due` only processes expired sessions.
- **CLI**: deadline parsing (relative + ISO + bad); invitee parsing; each command's output and
  exit codes; config-error → exit 2.

## Running

```bash
# Install dev deps
pip install -e ".[dev]"

# Unit tests only (default, offline)
pytest -m "not integration"

# With coverage
pytest -m "not integration" --cov --cov-report=term-missing

# Lint & type-check
ruff check src tests
mypy src
```

### On Windows (PowerShell)

```powershell
.\.venv\Scripts\python.exe -m pytest -m "not integration"
```

## Running the integration tier

Requires a configured tenant (see [04-tenant-setup.md](04-tenant-setup.md)) and
opt-in env vars. It **forces cleanup** in a `finally` block so it never leaves
artifacts in SharePoint.

```bash
export COLLAB_RUN_INTEGRATION=1
export COLLAB_TEST_INVITEE=you@contoso.com   # an address you control
# plus all COLLAB_* tenant settings (or a populated .env)
pytest -m integration
```

If the gating vars are absent the integration test **skips** (it never fails a
normal CI run).

## CI recommendation

```yaml
# unit job — always
- run: pip install -e ".[dev]"
- run: ruff check src tests
- run: mypy src
- run: pytest -m "not integration" --cov --cov-report=xml

# integration job — only where tenant secrets are available (e.g. nightly)
- run: pytest -m integration
  env:
    COLLAB_RUN_INTEGRATION: "1"
    COLLAB_TENANT_ID: ${{ secrets.COLLAB_TENANT_ID }}
    # ... remaining COLLAB_* secrets
```

## Coverage goal

Business logic (services, orchestrator, graph client, config) targets **≥ 90 %**
line+branch. The `cli.py` thin layer and templates are exercised via
`test_cli.py` and `preview-email`.
