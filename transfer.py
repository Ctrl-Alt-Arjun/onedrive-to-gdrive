#!/usr/bin/env python3
"""Copy files from a personal OneDrive into Google Drive.

OneDrive is only read, never changed. Progress is saved after every file,
so the tool can be stopped (Ctrl+C) and run again to pick up where it left off.
"""

import argparse
import json
import os
import sqlite3
import sys
import tempfile
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import quote

import msal
import requests
from google.auth.exceptions import RefreshError
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from googleapiclient.http import MediaFileUpload

HERE = Path(__file__).resolve().parent
CONFIG_FILE = HERE / "config.json"
MS_CACHE_FILE = HERE / ".ms_token_cache.json"
GOOGLE_SECRET_FILE = HERE / "client_secret.json"
GOOGLE_TOKEN_FILE = HERE / ".google_token.json"
STATE_DB = HERE / "transfer_state.db"
DEFAULT_TEMP_DIR = HERE / ".tmp"
FAILED_LOG = HERE / "failed.log"

GRAPH = "https://graph.microsoft.com/v1.0"
MS_AUTHORITY = "https://login.microsoftonline.com/consumers"  # personal Microsoft accounts
MS_SCOPES = ["Files.Read"]  # read-only: OneDrive is never modified
# drive.file = the app can only see/edit files it created itself, nothing else in your Drive.
GOOGLE_SCOPES = ["https://www.googleapis.com/auth/drive.file"]
FOLDER_MIME = "application/vnd.google-apps.folder"
RESUMABLE_THRESHOLD = 5 * 1024 * 1024
UPLOAD_CHUNK = 32 * 1024 * 1024

print_lock = threading.Lock()


def log(msg):
    with print_lock:
        print(msg, flush=True)


def human(n):
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if n < 1024 or unit == "TB":
            return f"{n:.1f} {unit}" if unit != "B" else f"{n} B"
        n /= 1024


def write_private(path, text):
    path.write_text(text)
    os.chmod(path, 0o600)


# --------------------------------------------------------------------------- OneDrive


class OneDrive:
    def __init__(self, client_id):
        self.cache = msal.SerializableTokenCache()
        if MS_CACHE_FILE.exists():
            self.cache.deserialize(MS_CACHE_FILE.read_text())
        self.app = msal.PublicClientApplication(
            client_id, authority=MS_AUTHORITY, token_cache=self.cache
        )
        self.lock = threading.Lock()

    def token(self):
        with self.lock:
            result = None
            accounts = self.app.get_accounts()
            if accounts:
                result = self.app.acquire_token_silent(MS_SCOPES, account=accounts[0])
            if not result:
                log("Opening your browser to sign in to Microsoft (OneDrive)...")
                result = self.app.acquire_token_interactive(MS_SCOPES, prompt="select_account")
            if "access_token" not in result:
                sys.exit(f"Microsoft sign-in failed: {result.get('error_description', result)}")
            if self.cache.has_state_changed:
                write_private(MS_CACHE_FILE, self.cache.serialize())
            return result["access_token"]

    def _get(self, url, stream=False):
        last_error = None
        for attempt in range(8):
            try:
                r = requests.get(
                    url,
                    headers={"Authorization": f"Bearer {self.token()}"},
                    timeout=(30, 300),
                    stream=stream,
                )
            except requests.RequestException as e:
                last_error = e
                time.sleep(min(2**attempt, 60))
                continue
            if r.status_code in (429, 500, 502, 503, 504):
                last_error = f"HTTP {r.status_code}"
                wait = r.headers.get("Retry-After")
                r.close()
                time.sleep(int(wait) if wait and wait.isdigit() else min(2**attempt, 60))
                continue
            r.raise_for_status()
            return r
        raise RuntimeError(f"OneDrive request kept failing ({last_error}): {url}")

    def account_name(self):
        me = self._get(f"{GRAPH}/me/drive").json()
        return me.get("owner", {}).get("user", {}).get("displayName", "unknown")

    def get_item(self, path):
        path = path.strip("/")
        url = f"{GRAPH}/me/drive/root" if not path else f"{GRAPH}/me/drive/root:/{quote(path)}"
        return self._get(url).json()

    def children(self, item_id):
        url = f"{GRAPH}/me/drive/items/{item_id}/children?$top=200"
        while url:
            data = self._get(url).json()
            yield from data.get("value", [])
            url = data.get("@odata.nextLink")

    def download(self, item_id, dest):
        r = self._get(f"{GRAPH}/me/drive/items/{item_id}/content", stream=True)
        with r, open(dest, "wb") as f:
            for chunk in r.iter_content(1024 * 1024):
                f.write(chunk)


# ----------------------------------------------------------------------- Google Drive


def google_credentials():
    creds = None
    if GOOGLE_TOKEN_FILE.exists():
        creds = Credentials.from_authorized_user_file(str(GOOGLE_TOKEN_FILE), GOOGLE_SCOPES)
    if creds and creds.expired and creds.refresh_token:
        try:
            creds.refresh(Request())
        except RefreshError:
            creds = None  # e.g. refresh token expired; sign in again
    if not creds or not creds.valid:
        if not GOOGLE_SECRET_FILE.exists():
            sys.exit(f"Missing {GOOGLE_SECRET_FILE.name}. See README.md, step 2.")
        log("Opening your browser to sign in to Google (Drive)...")
        flow = InstalledAppFlow.from_client_secrets_file(str(GOOGLE_SECRET_FILE), GOOGLE_SCOPES)
        creds = flow.run_local_server(port=0)
    write_private(GOOGLE_TOKEN_FILE, creds.to_json())
    return creds


def q_escape(s):
    return s.replace("\\", "\\\\").replace("'", "\\'")


class GoogleDrive:
    def __init__(self, creds):
        self.creds = creds
        self.local = threading.local()  # the Drive client is not thread-safe: one per thread

    @property
    def svc(self):
        if not hasattr(self.local, "svc"):
            self.local.svc = build("drive", "v3", credentials=self.creds, cache_discovery=False)
        return self.local.svc

    def is_live_folder(self, folder_id):
        try:
            f = self.svc.files().get(fileId=folder_id, fields="trashed").execute(num_retries=5)
            return not f.get("trashed")
        except HttpError as e:
            if e.resp.status == 404:
                return False
            raise

    def find(self, name, parent_id, folder):
        q = f"name = '{q_escape(name)}' and trashed = false and "
        q += f"'{parent_id}' in parents and " if parent_id else "'root' in parents and "
        q += f"mimeType {'=' if folder else '!='} '{FOLDER_MIME}'"
        res = self.svc.files().list(
            q=q, fields="files(id,size)", spaces="drive", pageSize=10
        ).execute(num_retries=5)
        return res.get("files", [])

    def create_folder(self, name, parent_id):
        body = {"name": name, "mimeType": FOLDER_MIME}
        if parent_id:
            body["parents"] = [parent_id]
        return self.svc.files().create(body=body, fields="id").execute(num_retries=5)["id"]

    def upload(self, path, name, parent_id, mime, modified, size):
        body = {"name": name, "parents": [parent_id]}
        if modified:
            body["modifiedTime"] = modified
        resumable = size > RESUMABLE_THRESHOLD
        media = MediaFileUpload(
            path,
            mimetype=mime or "application/octet-stream",
            resumable=resumable,
            chunksize=UPLOAD_CHUNK if resumable else -1,
        )
        req = self.svc.files().create(body=body, media_body=media, fields="id,size")
        if not resumable:
            return req.execute(num_retries=5)
        resp = None
        while resp is None:
            _, resp = req.next_chunk(num_retries=5)
        return resp


# ------------------------------------------------------------------------------ State


class State:
    """Remembers which OneDrive items are already in Google Drive (per destination)."""

    def __init__(self, path):
        self.db = sqlite3.connect(path, check_same_thread=False)
        self.lock = threading.Lock()
        self.db.executescript(
            """
            CREATE TABLE IF NOT EXISTS dest (name TEXT PRIMARY KEY, g_id TEXT NOT NULL);
            CREATE TABLE IF NOT EXISTS folders (
                dest TEXT, od_id TEXT, g_id TEXT NOT NULL, PRIMARY KEY (dest, od_id));
            CREATE TABLE IF NOT EXISTS files (
                dest TEXT, od_id TEXT, g_id TEXT NOT NULL, path TEXT, size INTEGER,
                done_at TEXT, PRIMARY KEY (dest, od_id));
            """
        )

    def _one(self, sql, args):
        with self.lock:
            row = self.db.execute(sql, args).fetchone()
        return row[0] if row else None

    def _write(self, sql, args):
        with self.lock:
            self.db.execute(sql, args)
            self.db.commit()

    def dest_root(self, name):
        return self._one("SELECT g_id FROM dest WHERE name = ?", (name,))

    def set_dest_root(self, name, g_id):
        with self.lock:
            for table in ("folders", "files"):  # a new root invalidates old mappings
                self.db.execute(f"DELETE FROM {table} WHERE dest = ?", (name,))
            self.db.execute("INSERT OR REPLACE INTO dest VALUES (?, ?)", (name, g_id))
            self.db.commit()

    def folder(self, dest, od_id):
        return self._one("SELECT g_id FROM folders WHERE dest = ? AND od_id = ?", (dest, od_id))

    def set_folder(self, dest, od_id, g_id):
        self._write("INSERT OR REPLACE INTO folders VALUES (?, ?, ?)", (dest, od_id, g_id))

    def file_done(self, dest, od_id):
        return self._one("SELECT g_id FROM files WHERE dest = ? AND od_id = ?", (dest, od_id))

    def set_file_done(self, dest, od_id, g_id, path, size):
        now = datetime.now(timezone.utc).isoformat()
        self._write(
            "INSERT OR REPLACE INTO files VALUES (?, ?, ?, ?, ?, ?)",
            (dest, od_id, g_id, path, size, now),
        )


# --------------------------------------------------------------------------- Transfer


def ensure_dest_root(gd, state, dest_name):
    g_id = state.dest_root(dest_name)
    if g_id and gd.is_live_folder(g_id):
        return g_id
    existing = gd.find(dest_name, None, folder=True)
    g_id = existing[0]["id"] if existing else gd.create_folder(dest_name, None)
    state.set_dest_root(dest_name, g_id)
    return g_id


def plan(od, gd, state, dest, source_item, root_gid, dry_run):
    """Walk OneDrive, create matching Google folders, return the files still to copy."""
    jobs, skipped, done = [], [], 0
    stack = [(source_item, root_gid, "")]
    while stack:
        folder, g_parent, rel = stack.pop()
        log(f"Scanning /{rel}")
        for item in od.children(folder["id"]):
            path = f"{rel}{item['name']}"
            if "remoteItem" in item:
                skipped.append((path, "shared with you by someone else (not in your own OneDrive)"))
            elif "package" in item:
                skipped.append((path, "OneNote notebook / package (export it from OneNote instead)"))
            elif "folder" in item:
                g_id = None
                if not dry_run:
                    g_id = state.folder(dest, item["id"])
                    if not g_id:
                        found = gd.find(item["name"], g_parent, folder=True)
                        g_id = found[0]["id"] if found else gd.create_folder(item["name"], g_parent)
                        state.set_folder(dest, item["id"], g_id)
                stack.append((item, g_id, f"{path}/"))
            elif "file" in item:
                if not dry_run and state.file_done(dest, item["id"]):
                    done += 1
                else:
                    jobs.append((item, g_parent, path))
            else:
                skipped.append((path, "not a regular file"))
    return jobs, skipped, done


def copy_one(od, gd, state, dest, job, temp_dir):
    item, g_parent, path = job
    size = item.get("size", 0)

    # A previous run may have uploaded it but been stopped before saving progress.
    for f in gd.find(item["name"], g_parent, folder=False):
        if int(f.get("size", -1)) == size:
            state.set_file_done(dest, item["id"], f["id"], path, size)
            return "already there"

    fd, tmp = tempfile.mkstemp(dir=temp_dir)
    os.close(fd)
    try:
        for attempt in range(3):
            try:
                od.download(item["id"], tmp)
                break
            except (requests.RequestException, RuntimeError):
                if attempt == 2:
                    raise
                time.sleep(5 * (attempt + 1))
        got = os.path.getsize(tmp)
        if got != size:
            raise RuntimeError(f"download size mismatch ({got} != {size} bytes)")

        resp = gd.upload(
            tmp,
            item["name"],
            g_parent,
            item.get("file", {}).get("mimeType"),
            item.get("fileSystemInfo", {}).get("lastModifiedDateTime"),
            size,
        )
        if int(resp.get("size", size)) != size:
            raise RuntimeError(f"Google reports {resp.get('size')} bytes, expected {size}")
        state.set_file_done(dest, item["id"], resp["id"], path, size)
        return "copied"
    finally:
        os.unlink(tmp)


def load_client_id():
    if os.environ.get("ONEDRIVE_CLIENT_ID"):
        return os.environ["ONEDRIVE_CLIENT_ID"]
    if CONFIG_FILE.exists():
        cid = json.loads(CONFIG_FILE.read_text()).get("onedrive_client_id", "")
        if cid and not cid.startswith("PASTE"):
            return cid
    sys.exit(f"No OneDrive client id. Put it in {CONFIG_FILE.name} (see README.md, step 1).")


def main():
    p = argparse.ArgumentParser(description="Copy files from OneDrive to Google Drive.")
    p.add_argument("--source", default="/", help="OneDrive folder to copy, e.g. /Pictures (default: everything)")
    p.add_argument("--dest", default="From OneDrive", help="Google Drive folder to copy into (created in My Drive)")
    p.add_argument("--workers", type=int, default=4, help="files copied in parallel (default: 4)")
    p.add_argument("--temp-dir", default=str(DEFAULT_TEMP_DIR), help="where files are staged while copying")
    p.add_argument("--dry-run", action="store_true", help="only list what would be copied")
    p.add_argument("--login", action="store_true", help="sign in to both accounts and exit")
    args = p.parse_args()

    od = OneDrive(load_client_id())
    log(f"OneDrive account: {od.account_name()}")
    gd = None
    if not args.dry_run:
        gd = GoogleDrive(google_credentials())
        about = gd.svc.about().get(fields="user(emailAddress)").execute()
        log(f"Google account:   {about['user']['emailAddress']}")
    if args.login:
        log("Signed in. You're ready to copy.")
        return

    try:
        source = od.get_item(args.source)
    except requests.HTTPError as e:
        if e.response is not None and e.response.status_code == 404:
            sys.exit(f"OneDrive folder not found: {args.source}")
        raise
    if "folder" not in source:
        sys.exit(f"{args.source} is a file, not a folder. Give its parent folder.")

    state = State(STATE_DB)
    root_gid = None if args.dry_run else ensure_dest_root(gd, state, args.dest)
    jobs, skipped, done = plan(od, gd, state, args.dest, source, root_gid, args.dry_run)
    total = sum(j[0].get("size", 0) for j in jobs)

    log("")
    log(f"Already copied earlier: {done} files")
    log(f"To copy now:            {len(jobs)} files, {human(total)}")
    for path, why in skipped:
        log(f"Skipped: {path} - {why}")
    if args.dry_run or not jobs:
        if not jobs:
            log("Nothing left to copy.")
        return

    temp_dir = Path(args.temp_dir)
    temp_dir.mkdir(parents=True, exist_ok=True)
    stop = threading.Event()
    failed, copied_bytes, count = [], 0, 0

    def worker(job):
        if stop.is_set():
            return "cancelled"
        return copy_one(od, gd, state, args.dest, job, temp_dir)

    log(f"Copying into Google Drive folder '{args.dest}' (Ctrl+C to pause; run again to resume)\n")
    pool = ThreadPoolExecutor(max_workers=max(1, args.workers))
    futures = {pool.submit(worker, job): job for job in jobs}
    try:
        for fut in as_completed(futures):
            item, _, path = futures[fut]
            count += 1
            try:
                result = fut.result()
            except Exception as e:  # keep going; report at the end
                failed.append((path, str(e)))
                log(f"[{count}/{len(jobs)}] FAILED {path}: {e}")
                continue
            if result == "cancelled":
                continue
            copied_bytes += item.get("size", 0)
            log(f"[{count}/{len(jobs)}] {human(copied_bytes)} / {human(total)}  {result}: {path}")
    except KeyboardInterrupt:
        stop.set()
        log("\nStopping after the files in progress finish...")
        pool.shutdown(wait=True, cancel_futures=True)
        log("Paused. Run the same command again to continue.")
        sys.exit(130)
    pool.shutdown()

    log("")
    if failed:
        with open(FAILED_LOG, "w") as f:
            for path, err in failed:
                f.write(f"{path}\t{err}\n")
        log(f"Done with {len(failed)} failures (listed in {FAILED_LOG.name}). Run again to retry them.")
        sys.exit(1)
    log("All done. Every file was copied and its size checked.")


if __name__ == "__main__":
    main()
