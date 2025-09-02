### SharePoint File Downloader

This utility downloads a SharePoint Online file to a local path.

#### 1) Install dependencies

```bash
python -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
```

On Windows PowerShell:

```powershell
python -m venv .venv; .\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

#### 2) Configure environment

Copy `.env.example` to `.env` and fill in values. Prefer `client_credentials` with an Azure AD app that has `Sites.Selected` or `Sites.Read.All` permissions and access to your site.

#### 3) Run

Using env vars from `.env`:

```bash
python scripts/download_sharepoint_file.py
```

Explicit CLI flags (Windows example):

```bash
python scripts/download_sharepoint_file.py \
  --site-url "https://contoso.sharepoint.com/sites/Finance" \
  --server-relative-url "/sites/Finance/Shared Documents/Reports/dailyfile1.xlsx" \
  --out "C:\\download\\dailyfile1.xlsx" \
  --auth client_credentials \
  --tenant-id "<tenant-guid>" \
  --client-id "<app-id>" \
  --client-secret "<secret>"
```

If you must use username/password (legacy, may fail with MFA):

```bash
python scripts/download_sharepoint_file.py \
  --site-url "https://contoso.sharepoint.com/sites/Finance" \
  --server-relative-url "/sites/Finance/Shared Documents/Reports/dailyfile1.xlsx" \
  --out "C:\\download\\dailyfile1.xlsx" \
  --auth username_password \
  --username user@contoso.com \
  --password "<password>"
```

#### Notes

- Server-relative URL typically starts with `/sites/<SiteName>/Shared Documents/...`.
- The script creates the output directory if it does not exist.
- For service principals with `Sites.Selected`, grant site access via Microsoft Graph or SharePoint Admin before running.
