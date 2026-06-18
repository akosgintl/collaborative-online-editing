# 03 — Implementation Plan

This is the plan the codebase was built against, retained as a record and a
guide for extending it.

## Phase 0 — Project scaffolding ✅
- `pyproject.toml` (setuptools, `src/` layout, console entry point `collab-edit`).
- `.env.example`, `.gitignore`, dev tooling (pytest, responses, freezegun, mypy, ruff).
- Package skeleton under `src/collab_edit/`.

## Phase 1 — Configuration & errors ✅
- `errors.py`: exception hierarchy.
- `config.py`: `Settings` with pydantic-settings; validate that exactly one
  credential type is configured; helpers (`authority`, `uses_certificate`,
  `normalized_site_path`).
- Tests: `test_config.py`.

## Phase 2 — Auth & Graph client ✅
- `auth.py`: `MsalTokenProvider` (secret or certificate); `TokenProvider`
  Protocol.
- `graph_client.py`: generic HTTP client — bearer injection, URL resolution,
  retry/backoff with `Retry-After`, Graph error → `GraphError`/`NotFoundError`,
  `iter_paged`, `put_bytes`, `download`.
- Tests: `test_auth.py` (fake MSAL app), `test_graph_client.py` (`responses`).

## Phase 3 — Domain models & persistence ✅
- `models.py`: pydantic models incl. `CollaborationSession.is_past_deadline`.
- `store.py`: JSON `SessionStore`.
- Tests: `test_models.py`, `test_store.py`.

## Phase 4 — Services ✅
- `services/sharepoint.py`: site/drive resolution, simple + resumable upload,
  download, delete.
- `services/sharing.py`: `invite`, `createLink`, list/revoke permissions,
  `build_desktop_url`, `build_links`.
- `services/mail.py`: Jinja2 render + `sendMail`.
- `templates/invitation.html.j2`, `invitation.txt.j2`.
- Tests: `test_sharepoint.py`, `test_sharing.py`, `test_mail.py`.

## Phase 5 — Orchestration & CLI ✅
- `orchestrator.py`: `start_collaboration`, `cleanup`, `cleanup_due`,
  `from_settings` wiring.
- `cli.py`: `invite`, `cleanup`, `cleanup-due`, `status`, `list`,
  `preview-email`; deadline & invitee parsers.
- Tests: `test_orchestrator.py`, `test_cli.py`.

## Phase 6 — Integration & docs ✅
- `tests/integration/`: gated live end-to-end test that self-cleans.
- `docs/`: specification, architecture, this plan, tenant setup, testing,
  operations runbook. `README.md` quickstart.

## Build order & rationale

The order is strictly bottom-up so every layer is testable the moment it's
written:

```
config/errors → auth → graph_client → models/store → services → orchestrator → cli → integration
```

Each phase ships with its own unit tests; nothing depends on a layer that isn't
already proven.

## Coding conventions

- Python ≥ 3.10, `from __future__ import annotations`, full type hints.
- Pure functions where practical (`build_desktop_url`, `parse_deadline`,
  `parse_invitee`) for trivial unit testing.
- No secrets in logs; log IDs and counts, not tokens or content.
- Dependency injection at every layer boundary.

## Definition of done

- [x] All FRs/NFRs in the spec implemented.
- [x] `pytest -m "not integration"` green, offline.
- [x] `ruff` and `mypy` clean.
- [x] Docs complete and consistent with code.
- [x] Live integration test passes against a configured tenant (operator step).
