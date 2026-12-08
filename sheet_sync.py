"""
Keeps the official master sheets on this deployment identical to GitHub `main`.

Both live links (Streamlit Community Cloud and the Windows server) read the same six
official sheets from templates/. An Admin upload is saved to GitHub `main` by the deployment
that has GITHUB_TOKEN; this module brings that copy to every other deployment within a few
minutes, so both links always show the same sheets.

Rules:
- Git checkout (normal case): `git fetch origin main`, then for each sheet whose working
  copy differs from the fetched commit, take the fetched copy when it is newer than HEAD,
  or always when this deployment has no GITHUB_TOKEN (its local uploads were never saved).
  Files are taken with `git checkout <sha> -- <path>`, which also updates the index, so the
  server's own later `git pull` still fast-forwards cleanly.
- No git checkout: download from raw.githubusercontent.com (public repo, no token needed).
- A locally changed sheet that is about to be replaced is copied to .sheet_sync_backup/ first.
- Every error is logged and swallowed: the app never crashes because of syncing.
"""

import datetime
import hashlib
import json
import logging
import os
import shutil
import subprocess
import sys
import threading
import time
import urllib.parse
import urllib.request

import billing_manager as bm

_log = logging.getLogger("telecom_portal.sheet_sync")

REPO = "KAIF431/telecom-rate-portal"
BRANCH = "main"
INTERVAL_SECONDS = 300
FIRST_RUN_DELAY_SECONDS = 30
GIT_TIMEOUT_SECONDS = 90
BACKUP_DIR_NAME = ".sheet_sync_backup"
MAX_BACKUPS = 20

_STARTED = False
_START_LOCK = threading.Lock()
_RUN_LOCK = threading.Lock()


def sync_enabled(mode_value=None):
    """Off when SHEET_SYNC_FROM_GITHUB=off, and never inside the verification script."""
    mode = str(mode_value if mode_value is not None else os.environ.get("SHEET_SYNC_FROM_GITHUB", "")).strip().lower()
    if mode == "off":
        return False
    if "verify_portal_rules" in os.path.basename(sys.argv[0] if sys.argv else ""):
        return False
    return True


def _sheet_rels(root):
    return [_rel(bm.path_for(k), root) for k in bm.SHEET_REGISTRY]


def _derived_rels(root):
    # Derived files travel together with the sheets so no local rebuild leaves them modified.
    return [_rel(p, root) for p in (bm.MASTER_JSON_PATH, bm.MASTER_DEST_JSON, bm.MASTER_CODE_MAP_JSON, bm.MANIFEST_PATH)]


def _rel(path, root):
    return os.path.relpath(path, root).replace(os.sep, "/")


def _git(root, args, timeout=GIT_TIMEOUT_SECONDS):
    kwargs = {}
    if os.name == "nt":
        kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    env = dict(os.environ, GIT_TERMINAL_PROMPT="0")
    return subprocess.run(
        ["git", *args], cwd=root, capture_output=True, text=True, timeout=timeout, env=env, **kwargs
    )


def is_git_checkout(root):
    if not os.path.exists(os.path.join(root, ".git")):
        return False
    try:
        r = _git(root, ["rev-parse", "--is-inside-work-tree"], timeout=30)
        return r.returncode == 0 and r.stdout.strip() == "true"
    except Exception:
        return False


def _exists_in(root, rev, rel):
    return _git(root, ["cat-file", "-e", f"{rev}:{rel}"], timeout=30).returncode == 0


def _differs(root, rev_a, rel, rev_b=None):
    """True when `rel` differs between rev_a and rev_b (or the working copy when rev_b is None)."""
    args = ["diff", "--quiet", rev_a] + ([rev_b] if rev_b else []) + ["--", rel]
    r = _git(root, args, timeout=60)
    if r.returncode in (0, 1):
        return r.returncode == 1
    raise RuntimeError(f"git diff failed for {rel}: {r.stderr.strip()[:200]}")


def _index_differs(root, rev, rel):
    """True when git's index entry for `rel` differs from rev."""
    r = _git(root, ["diff", "--quiet", "--cached", rev, "--", rel], timeout=60)
    if r.returncode in (0, 1):
        return r.returncode == 1
    raise RuntimeError(f"git diff --cached failed for {rel}: {r.stderr.strip()[:200]}")


def fetch_remote_sha(root, remote="origin", branch=BRANCH):
    r = _git(root, ["fetch", "--quiet", "--no-tags", remote, branch])
    if r.returncode != 0:
        raise RuntimeError(f"git fetch failed: {r.stderr.strip()[:200]}")
    r = _git(root, ["rev-parse", "FETCH_HEAD"], timeout=30)
    if r.returncode != 0:
        raise RuntimeError("git rev-parse FETCH_HEAD failed")
    return r.stdout.strip()


def plan_git_sync(root, remote_sha, has_token):
    """Returns the repo-relative paths to take from remote_sha (empty when already in sync)."""
    to_sync = []
    sheet_rels = _sheet_rels(root)
    for rel in sheet_rels + _derived_rels(root):
        if not _exists_in(root, remote_sha, rel):
            continue
        if not _differs(root, remote_sha, rel):
            # Working copy already equals GitHub (e.g. this link uploaded it and saved it via the API).
            # Still stage it when git's index is behind, or the server's own git pull refuses to run.
            if _index_differs(root, remote_sha, rel):
                to_sync.append(rel)
            continue
        remote_is_newer = _differs(root, "HEAD", rel, remote_sha)
        if remote_is_newer or not has_token:
            to_sync.append(rel)
    if any(r in sheet_rels for r in to_sync):
        # Derived files always travel with a synced sheet so they match it exactly
        for rel in _derived_rels(root):
            if rel not in to_sync and _exists_in(root, remote_sha, rel) and _differs(root, remote_sha, rel):
                to_sync.append(rel)
    return to_sync


def _backup_local_changes(root, rels):
    """Copies sheets that differ from HEAD (local, unsaved uploads) before they are replaced."""
    saved = []
    bdir = os.path.join(root, BACKUP_DIR_NAME)
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    sheet_rels = set(_sheet_rels(root))
    for rel in rels:
        if rel not in sheet_rels:
            continue
        src = os.path.join(root, rel)
        try:
            if os.path.exists(src) and _differs(root, "HEAD", rel):
                os.makedirs(bdir, exist_ok=True)
                dst = os.path.join(bdir, f"{stamp}_{os.path.basename(rel)}")
                shutil.copy2(src, dst)
                saved.append(dst)
        except Exception:
            _log.warning("Could not back up %s before sheet sync", rel, exc_info=True)
    try:
        files = sorted(
            (os.path.join(bdir, f) for f in os.listdir(bdir)), key=os.path.getmtime, reverse=True
        ) if os.path.isdir(bdir) else []
        for old in files[MAX_BACKUPS:]:
            os.remove(old)
    except Exception:
        pass
    return saved


def apply_git_sync(root, remote_sha, rels):
    if not rels:
        return []
    # Back up only files whose content will really change (not index-only refreshes)
    _backup_local_changes(root, [r for r in rels if _differs(root, remote_sha, r)])
    with bm._LOCK:
        r = _git(root, ["checkout", remote_sha, "--", *rels])
        if r.returncode != 0:
            raise RuntimeError(f"git checkout failed: {r.stderr.strip()[:200]}")
        bm.clear_all_module_caches()
    return list(rels)


def _http_get(url, timeout=60):
    req = urllib.request.Request(url, headers={"User-Agent": "telecom-portal-sheet-sync", "Cache-Control": "no-cache"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def _raw_url(rel):
    return f"https://raw.githubusercontent.com/{REPO}/{BRANCH}/" + urllib.parse.quote(rel)


def sync_via_raw(root, has_token, http_get=_http_get):
    """Fallback for deployments without a git checkout. Sheets only; derived JSONs rebuild locally."""
    remote_man = json.loads(http_get(_raw_url(_rel(bm.MANIFEST_PATH, root))).decode("utf-8"))
    local_man = bm.read_manifest()
    if has_token and str(remote_man.get("updated_at", "")) <= str(local_man.get("updated_at", "")):
        return []
    synced = []
    remote_files = remote_man.get("files") or {}
    for key, meta in bm.SHEET_REGISTRY.items():
        want = (remote_files.get(key) or {}).get("sha256")
        path = bm.path_for(key)
        if not want or bm.file_signature(path)["sha256"] == want:
            continue
        data = http_get(_raw_url(_rel(path, root)))
        if hashlib.sha256(data).hexdigest() != want:
            _log.info("Sheet sync: GitHub copy of %s not refreshed yet; will retry", meta["file"])
            continue
        bm.validate_sheet_bytes(data, meta["file"], meta["file"])
        with bm._LOCK:
            bm._atomic_write_bytes(path, data)
        synced.append(_rel(path, root))
    if synced:
        bm.clear_all_module_caches()
    return synced


def sync_once(has_token, root=None):
    """One sync pass. Returns the list of updated paths; never raises."""
    root = root or bm.APP_DIR
    if not _RUN_LOCK.acquire(blocking=False):
        return []
    try:
        if is_git_checkout(root):
            sha = fetch_remote_sha(root)
            synced = apply_git_sync(root, sha, plan_git_sync(root, sha, has_token))
        else:
            synced = sync_via_raw(root, has_token)
        if synced:
            _log.info("Sheet sync: updated from GitHub: %s", ", ".join(synced))
        return synced
    except Exception as ex:
        _log.warning("Sheet sync skipped this round: %s", ex)
        return []
    finally:
        _RUN_LOCK.release()


def start_background_sync(has_token, mode=None, interval=INTERVAL_SECONDS, first_delay=FIRST_RUN_DELAY_SECONDS):
    """Starts one daemon thread per process. Returns True when started (or already running)."""
    global _STARTED
    with _START_LOCK:
        if _STARTED:
            return True
        if not sync_enabled(mode):
            return False

        def _loop():
            time.sleep(first_delay)
            while True:
                sync_once(bool(has_token))
                time.sleep(interval)

        threading.Thread(target=_loop, name="sheet-sync-from-github", daemon=True).start()
        _STARTED = True
        return True
