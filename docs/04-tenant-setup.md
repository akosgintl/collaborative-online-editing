# 04 — Microsoft Tenant Setup

This guide configures a Microsoft 365 / Entra ID (Azure AD) tenant so the demo
can run. You need **Global Administrator** (or Application Administrator +
Privileged Role Administrator) to grant admin consent.

> Time: ~15 minutes. You need an M365 tenant with SharePoint Online and at
> least one mailbox (Exchange Online) to send from.

---

## Step 1 — Register an application

1. Go to **Entra admin center** → <https://entra.microsoft.com> →
   **Identity → Applications → App registrations → New registration**.
2. **Name**: `collab-edit-demo`.
3. **Supported account types**: *Accounts in this organizational directory only
   (Single tenant)*.
4. Leave **Redirect URI** empty (this is a daemon app — no interactive sign-in).
5. **Register**.
6. On the **Overview** page, copy:
   - **Application (client) ID** → `COLLAB_CLIENT_ID`
   - **Directory (tenant) ID** → `COLLAB_TENANT_ID`

---

## Step 2 — Create a credential

You may use **either** a client secret (simplest) **or** a certificate
(recommended for production).

### Option A — Client secret (quickest for the demo)
1. **Certificates & secrets → Client secrets → New client secret**.
2. Description `collab-edit`, expiry e.g. 6 months → **Add**.
3. **Copy the secret *Value*** immediately → `COLLAB_CLIENT_SECRET`
   (it is shown only once).

### Option B — Certificate (recommended for production)
1. Create a self-signed cert (PowerShell):
   ```powershell
   $cert = New-SelfSignedCertificate -Subject "CN=collab-edit" `
     -CertStoreLocation "Cert:\CurrentUser\My" -KeySpec Signature -NotAfter (Get-Date).AddYears(1)
   $cert.Thumbprint   # -> COLLAB_CERTIFICATE_THUMBPRINT
   Export-Certificate -Cert $cert -FilePath collab-edit.cer    # public part to upload
   ```
2. Export the **private key** to a PEM file for MSAL (`COLLAB_CERTIFICATE_PATH`).
   (Convert the exported `.pfx` to PEM with `openssl pkcs12 -in cert.pfx -out cert.pem -nodes`.)
3. **Certificates & secrets → Certificates → Upload certificate** → upload the
   `.cer` (public part).

### Option C — Paste a pre-generated access token (fastest to try)
Skip the app secret/cert entirely and hand the app a token you already have.
Steps 1–4 (app registration, secret, mail policy) are **not** needed for this
option — but the token must carry the right Graph permissions/scopes.

Get a **delegated** token (acts as you):
- **Graph Explorer** (<https://developer.microsoft.com/graph/graph-explorer>):
  sign in, consent to `Files.ReadWrite.All` (or `Sites.ReadWrite.All`) and
  `Mail.Send`, then copy the **Access token** tab value; **or**
- **Azure CLI**:
  ```bash
  az login
  az account get-access-token --scope https://graph.microsoft.com/.default --query accessToken -o tsv
  ```

Then either:
```bash
export COLLAB_ACCESS_TOKEN="<token>"        # Windows: $env:COLLAB_ACCESS_TOKEN="<token>"
# or pass per command:  collab-edit invite ... --token "<token>"
```

> ⚠️ **Caveats**
> - Tokens are **short-lived (~60–90 min)** and the app does **not** refresh
>   them. Great for `invite` and an immediate `cleanup --force`; the
>   deadline-delayed `cleanup-due` run needs Option A or B.
> - A **delegated** token sends mail **as you** — set `COLLAB_MAIL_SENDER=me`
>   (uses `/me/sendMail`) or your own UPN, or run with `--no-email`.
> - The token's scopes must include file read/write and (for email) `Mail.Send`.

---

## Step 3 — Grant Microsoft Graph application permissions

1. **API permissions → Add a permission → Microsoft Graph →
   Application permissions**.
2. Add:
   - **`Sites.ReadWrite.All`**  *(upload / share / download / delete files)*
   - **`Mail.Send`**            *(send invitation emails)*
3. **Add permissions**, then **Grant admin consent for `<tenant>`** → **Yes**.
   The status column must show a green check for both.

> **Tighter alternative — `Sites.Selected`**
> Replace `Sites.ReadWrite.All` with **`Sites.Selected`** to scope the app to
> specific sites only, then grant write to your target site:
> ```http
> POST https://graph.microsoft.com/v1.0/sites/{site-id}/permissions
> { "roles": ["write"],
>   "grantedToIdentities": [{ "application": { "id": "<client-id>", "displayName": "collab-edit-demo" }}] }
> ```
> (Run as an admin via Graph Explorer.) No application code change is needed.

---

## Step 4 — Constrain mail sending (recommended)

`Mail.Send` (application) by default lets the app send as **any** mailbox.
Limit it to the single automation mailbox with an **Application Access Policy**
(Exchange Online PowerShell):

```powershell
# Connect first: Connect-ExchangeOnline
New-DistributionGroup -Name "CollabEditSenders" -Type Security `
  -Members automation@contoso.com

New-ApplicationAccessPolicy -AppId <client-id> `
  -PolicyScopeGroupId CollabEditSenders@contoso.com `
  -AccessRight RestrictAccess `
  -Description "Restrict collab-edit to the automation mailbox"

# Verify
Test-ApplicationAccessPolicy -AppId <client-id> -Identity automation@contoso.com   # AccessCheckResult: Granted
Test-ApplicationAccessPolicy -AppId <client-id> -Identity ceo@contoso.com          # Denied
```

Set `COLLAB_MAIL_SENDER=automation@contoso.com`.

---

## Step 5 — Prepare the SharePoint target

1. Create (or pick) a SharePoint site, e.g. `https://contoso.sharepoint.com/sites/Collab`.
   - `COLLAB_SHAREPOINT_HOST=contoso.sharepoint.com`
   - `COLLAB_SITE_PATH=/sites/Collab`
2. The default document library is **Documents** (`COLLAB_LIBRARY_NAME=Documents`).
3. Optionally create a folder, e.g. `Collaboration` → `COLLAB_TARGET_FOLDER=Collaboration`.
4. **External sharing**: if any invitee is outside the tenant, enable guest
   sharing for the site (SharePoint admin center → Sites → site → Sharing), and
   ensure your B2B/guest settings allow invitations. For internal-only demos,
   the default works.

---

## Step 6 — Fill in `.env`

```bash
cp .env.example .env
# edit .env with the values gathered above
```

Minimum for the demo (secret flow, internal invitees):

```
COLLAB_TENANT_ID=...
COLLAB_CLIENT_ID=...
COLLAB_CLIENT_SECRET=...
COLLAB_SHAREPOINT_HOST=contoso.sharepoint.com
COLLAB_SITE_PATH=/sites/Collab
COLLAB_TARGET_FOLDER=Collaboration
COLLAB_MAIL_SENDER=automation@contoso.com
```

---

## Step 7 — Smoke test

```bash
# Render the email locally (no Graph calls) — proves config + templates load:
collab-edit preview-email --doc Demo.docx

# Real run against the tenant (deadline 1 day out):
collab-edit invite -f ./Demo.docx -i you@contoso.com:You -d 1d

# Inspect, then clean up immediately:
collab-edit list
collab-edit cleanup <session-id> --force
```

---

## Troubleshooting

| Symptom | Likely cause / fix |
|---------|--------------------|
| `AADSTS7000215 invalid client secret` | Wrong/expired secret. Recreate in Step 2A. |
| `Authorization_RequestDenied` on file ops | Admin consent not granted, or wrong permission. Redo Step 3. |
| `ErrorAccessDenied` on `sendMail` | App Access Policy excludes the sender, or `Mail.Send` not consented. See Step 4. |
| `itemNotFound` resolving site | Check `COLLAB_SHAREPOINT_HOST` and `COLLAB_SITE_PATH` (use `/` for root site). |
| `Document library 'Documents' not found` | Library display name differs (e.g. localized). Set `COLLAB_LIBRARY_NAME` to the actual name. |
| Invitee can't co-author | Ensure `requireSignIn=true` and the invitee has an M365/guest identity; external sharing enabled for the site. |
| Desktop link won't open Word | `ms-word:` handler needs Office installed; the email also includes the web link as a fallback. |
