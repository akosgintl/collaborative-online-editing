# 06 — Operations Runbook

How to run `collab-edit` day to day, and how to schedule the deadline cleanup.

## Commands

| Command | Purpose |
|---------|---------|
| `collab-edit invite -f DOC -i EMAIL[:NAME] -d DEADLINE [-m MSG] [--no-email]` | Upload, grant edit, email both links, persist session. |
| `collab-edit cleanup SESSION_ID [--force]` | Revoke, download, delete one session (only past deadline unless `--force`). |
| `collab-edit cleanup-due` | Clean up **all** active sessions past their deadline. Cron/Task-Scheduler entry point. |
| `collab-edit status SESSION_ID` | Print a session as JSON. |
| `collab-edit list` | List all sessions (id, status, deadline, document). |
| `collab-edit preview-email [--doc NAME] [--to EMAIL[:NAME]]` | Render the email locally; no Graph calls. |

### Deadline formats
- Relative: `30m`, `2h`, `3d`.
- Absolute ISO-8601: `2026-06-20T17:00:00+00:00` (naive times are treated as UTC).

### Invitee formats
- `alice@contoso.com`
- `alice@contoso.com:Alice Smith` (display name after the colon)
- Repeat `-i` for multiple invitees.

## Typical lifecycle

```bash
# 1. Kick off a 3-day collaboration
collab-edit invite -f ./Q3-Report.docx \
  -i alice@contoso.com:Alice -i bob@contoso.com:Bob \
  -d 3d -m "Please finalize the Q3 numbers."
# -> session 9f2c1a4b7e30

# 2. (optional) check state any time
collab-edit status 9f2c1a4b7e30

# 3. After the deadline (manually, or via the scheduler below)
collab-edit cleanup 9f2c1a4b7e30
# -> archived copy in ./downloads/Q3-Report.docx, item deleted from SharePoint
```

## Scheduling the cleanup

The app intentionally ships **no daemon**. Schedule `cleanup-due` to run
periodically (e.g. hourly); it acts only on sessions whose deadline has passed.

### Windows — Task Scheduler
```powershell
$action  = New-ScheduledTaskAction -Execute "C:\path\collab\.venv\Scripts\collab-edit.exe" `
            -Argument "cleanup-due" -WorkingDirectory "C:\path\collab"
$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date) `
            -RepetitionInterval (New-TimeSpan -Hours 1)
Register-ScheduledTask -TaskName "collab-edit cleanup" -Action $action -Trigger $trigger `
  -Description "Revoke/download/delete expired collaboration sessions"
```

### Linux/macOS — cron
```cron
# hourly, at minute 5
5 * * * * cd /opt/collab && /opt/collab/.venv/bin/collab-edit cleanup-due >> /var/log/collab-edit.log 2>&1
```

### Azure Function (timer) — sketch
A timer-triggered Function running `cleanup_due()` with the same `.env`
provided as Application Settings; mount the `sessions/` dir on durable storage
(or swap `SessionStore` for Table Storage).

## Logs & observability

- Console logging at `COLLAB_LOG_LEVEL` (default `INFO`). Each step logs IDs and
  counts: site/drive resolution, upload size, invitees, sends, revokes,
  download path, deletes.
- Secrets and document contents are **never** logged.
- On Graph errors the log/exception includes `status`, Graph `code`, and the
  `request-id` — quote the `request-id` when raising a Microsoft support case.

## State & artifacts

| Path | Contents | Notes |
|------|----------|-------|
| `./sessions/<id>.json` | Session records | Source of truth for cleanup. Back these up if cleanup runs on a different host. |
| `./downloads/<name>.docx` | Archived final copies | Written before the SharePoint delete. |

Both dirs are configurable (`COLLAB_SESSION_DIR`, `COLLAB_DOWNLOAD_DIR`) and
git-ignored.

## Recovery scenarios

| Scenario | Action |
|----------|--------|
| Cleanup ran but `download` failed (network) | Re-run `cleanup <id>` — it's a no-op once `status=cleaned_up`; if it hadn't reached that state, it retries revoke (404-tolerant), download, delete. |
| Session file lost before cleanup | The document and permissions persist in SharePoint; recover the `item-id`/`drive-id` via Graph, hand-author a session JSON, then `cleanup --force`. |
| Secret expired mid-campaign | Rotate the secret in Entra (Step 2A), update `.env`; existing sessions are unaffected (state is local). |
| Need to extend a deadline | Edit `deadline` in the session JSON (ISO-8601), or simply don't run cleanup yet. |

## Security operations

- Rotate the client secret on its expiry (or prefer the certificate flow).
- Keep `Mail.Send` constrained with an Application Access Policy (tenant Step 4).
- Prefer `Sites.Selected` in production to limit blast radius.
- Treat `./downloads/` as sensitive — it contains final document copies.
