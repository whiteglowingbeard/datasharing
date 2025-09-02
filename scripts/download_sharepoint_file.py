#!/usr/bin/env python3
"""
Download a file from SharePoint Online to a local path.

Supports two auth methods:
  - client_credentials (recommended): Azure AD app with Sites.Selected/Sites.Read.All
  - username_password (legacy): basic user creds, may be blocked by MFA/tenant policy

Environment variables (CLI flags override env):
  AUTH_METHOD                client_credentials | username_password
  TENANT_ID                  <your-tenant-id-guid>
  CLIENT_ID                  <app-client-id>
  CLIENT_SECRET              <app-client-secret>
  USERNAME                   <user@domain>
  PASSWORD                   <password>
  SHAREPOINT_SITE_URL        e.g. https://contoso.sharepoint.com/sites/YourSite
  SHAREPOINT_FILE_SERVER_RELATIVE_URL
                             e.g. /sites/YourSite/Shared Documents/Reports/dailyfile1.xlsx
  DOWNLOAD_PATH              e.g. C:\\download\\dailyfile1.xlsx (Windows) or /tmp/dailyfile1.xlsx

Examples:
  python scripts/download_sharepoint_file.py \
    --site-url "https://contoso.sharepoint.com/sites/Finance" \
    --server-relative-url "/sites/Finance/Shared Documents/Reports/dailyfile1.xlsx" \
    --out "C:\\download\\dailyfile1.xlsx" \
    --auth client_credentials \
    --tenant-id "<tenant-guid>" --client-id "<app-id>" --client-secret "<secret>"
"""

import argparse
import os
import sys
from pathlib import Path

from dotenv import load_dotenv

try:
    from office365.sharepoint.client_context import ClientContext
    from office365.runtime.auth.client_credential import ClientCredential
    from office365.runtime.auth.user_credential import UserCredential
except ImportError as exc:
    sys.stderr.write(
        "Missing dependency. Install requirements first: pip install -r requirements.txt\n"
    )
    raise


def resolve_output_path(output_path: str) -> Path:
    # Expand user and env vars and normalize path separators
    expanded = os.path.expandvars(os.path.expanduser(output_path))
    return Path(expanded)


def authenticate_context(site_url: str, auth_method: str, **creds) -> ClientContext:
    if auth_method == "client_credentials":
        required = ["tenant_id", "client_id", "client_secret"]
        missing = [k for k in required if not creds.get(k)]
        if missing:
            raise ValueError(
                f"Missing credentials for client_credentials: {', '.join(missing)}"
            )
        # Note: Tenant ID is not passed directly here; keep for future Graph flows
        credential = ClientCredential(creds["client_id"], creds["client_secret"])
        return ClientContext(site_url).with_credentials(credential)
    elif auth_method == "username_password":
        required = ["username", "password"]
        missing = [k for k in required if not creds.get(k)]
        if missing:
            raise ValueError(
                f"Missing credentials for username_password: {', '.join(missing)}"
            )
        credential = UserCredential(creds["username"], creds["password"])
        return ClientContext(site_url).with_credentials(credential)
    else:
        raise ValueError(
            "Unsupported auth method. Use 'client_credentials' or 'username_password'."
        )


def download_sharepoint_file(
    site_url: str,
    server_relative_url: str,
    output_path: Path,
    auth_method: str,
    tenant_id: str = "",
    client_id: str = "",
    client_secret: str = "",
    username: str = "",
    password: str = "",
) -> Path:
    ctx = authenticate_context(
        site_url,
        auth_method,
        tenant_id=tenant_id,
        client_id=client_id,
        client_secret=client_secret,
        username=username,
        password=password,
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)

    file = ctx.web.get_file_by_server_relative_path(server_relative_url)
    with open(output_path, "wb") as local_file:
        file.download(local_file).execute_query()
    return output_path


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Download a SharePoint Online file to a local path",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument(
        "--site-url",
        default=os.getenv("SHAREPOINT_SITE_URL", ""),
        required=False,
        help="SharePoint site URL, e.g. https://contoso.sharepoint.com/sites/YourSite",
    )
    parser.add_argument(
        "--server-relative-url",
        default=os.getenv("SHAREPOINT_FILE_SERVER_RELATIVE_URL", ""),
        required=False,
        help=(
            "Server-relative file path, e.g. /sites/YourSite/Shared Documents/Reports/dailyfile1.xlsx"
        ),
    )
    parser.add_argument(
        "--out",
        default=os.getenv("DOWNLOAD_PATH", "dailyfile1.xlsx"),
        help="Local output path",
    )
    parser.add_argument(
        "--auth",
        choices=["client_credentials", "username_password"],
        default=os.getenv("AUTH_METHOD", "client_credentials"),
        help="Authentication method",
    )
    parser.add_argument("--tenant-id", default=os.getenv("TENANT_ID", ""))
    parser.add_argument("--client-id", default=os.getenv("CLIENT_ID", ""))
    parser.add_argument("--client-secret", default=os.getenv("CLIENT_SECRET", ""))
    parser.add_argument("--username", default=os.getenv("USERNAME", ""))
    parser.add_argument("--password", default=os.getenv("PASSWORD", ""))
    return parser


def main() -> int:
    load_dotenv()
    parser = build_arg_parser()
    args = parser.parse_args()

    if not args.site_url:
        parser.error("--site-url is required (or set SHAREPOINT_SITE_URL)")
    if not args.server_relative_url:
        parser.error(
            "--server-relative-url is required (or set SHAREPOINT_FILE_SERVER_RELATIVE_URL)"
        )

    out_path = resolve_output_path(args.out)

    try:
        saved_to = download_sharepoint_file(
            site_url=args.site_url,
            server_relative_url=args.server_relative_url,
            output_path=out_path,
            auth_method=args.auth,
            tenant_id=args.tenant_id,
            client_id=args.client_id,
            client_secret=args.client_secret,
            username=args.username,
            password=args.password,
        )
        print(f"Downloaded to: {saved_to}")
        return 0
    except Exception as exc:
        sys.stderr.write(f"Error: {exc}\n")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())

