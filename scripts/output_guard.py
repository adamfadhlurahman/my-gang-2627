#!/usr/bin/env python3
"""Anti-overwrite checksum guard for generated DOCX and PPTX deliverables.

Tracks SHA-256 digests of every machine-generated `.docx` and `.pptx` file in
`.kit_output_manifest.json`. Before any build script overwrites an existing
output file, `check_overwrite_allowed` verifies whether the file matches its last
recorded generated checksum. If a user edited the file manually (checksum
mismatch) or if an existing file has no manifest entry yet, execution aborts with
exit code 2 so the AI agent must ask the student for explicit confirmation before
re-running with `--force` (or saving to a new filename).
"""

from __future__ import annotations

import argparse
import datetime
import hashlib
import json
import pathlib
import shutil
import sys
from typing import Any

MANIFEST_NAME = ".kit_output_manifest.json"
BACKUP_DIR_NAME = ".kit_backup_outputs"


def resolve_workspace_root(workspace_root: pathlib.Path | str | None = None) -> pathlib.Path:
    if workspace_root is not None:
        return pathlib.Path(workspace_root).resolve()
    return pathlib.Path(__file__).resolve().parent.parent


def _manifest_key(target: pathlib.Path, ws_root: pathlib.Path) -> str:
    abs_target = target.resolve()
    try:
        return abs_target.relative_to(ws_root.resolve()).as_posix()
    except ValueError:
        return abs_target.as_posix()


def compute_sha256(file_path: pathlib.Path) -> str:
    h = hashlib.sha256()
    with file_path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def load_manifest(ws_root: pathlib.Path) -> dict[str, Any]:
    mpath = ws_root / MANIFEST_NAME
    if not mpath.exists():
        return {"version": 1, "files": {}}
    try:
        data = json.loads(mpath.read_text(encoding="utf-8-sig"))
        if isinstance(data, dict) and isinstance(data.get("files"), dict):
            return data
    except Exception:
        pass
    return {"version": 1, "files": {}}


def save_manifest(ws_root: pathlib.Path, data: dict[str, Any]) -> None:
    mpath = ws_root / MANIFEST_NAME
    mpath.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def _needs_confirmation(out_path: pathlib.Path, ws_root: pathlib.Path) -> tuple[bool, str, str, str]:
    """Return (blocked, reason, current_sha, recorded_sha)."""
    if not out_path.exists():
        return False, "new_file", "", ""
    cur_sha = compute_sha256(out_path)
    manifest = load_manifest(ws_root)
    key = _manifest_key(out_path, ws_root)
    entry = manifest["files"].get(key)
    if not entry:
        return True, "untracked_existing_file", cur_sha, ""
    rec_sha = str(entry.get("sha256", ""))
    if rec_sha != cur_sha:
        return True, "manual_edit_detected", cur_sha, rec_sha
    return False, "clean_match", cur_sha, rec_sha


def check_overwrite_allowed(
    out_path: pathlib.Path | str,
    workspace_root: pathlib.Path | str | None = None,
    force: bool = False,
) -> None:
    """Abort with exit code 2 if overwriting `out_path` would clobber unconfirmed edits."""
    target = pathlib.Path(out_path)
    ws_root = resolve_workspace_root(workspace_root)
    blocked, reason, cur_sha, rec_sha = _needs_confirmation(target, ws_root)
    if not blocked:
        return

    key = _manifest_key(target, ws_root)
    if force:
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_dir = ws_root / BACKUP_DIR_NAME
        backup_dir.mkdir(parents=True, exist_ok=True)
        backup_path = backup_dir / f"{target.stem}_{ts}{target.suffix}"
        shutil.copy2(target, backup_path)
        print(f"[GUARD_OVERRIDE] --force accepted for {key} ({reason}). Snapshot saved -> {backup_path.name}")
        return

    detail = (
        f"File modified outside build scripts (recorded sha256={rec_sha[:12]}..., current={cur_sha[:12]}...)."
        if reason == "manual_edit_detected"
        else "Existing file has no prior generated checksum record (may contain manual edits)."
    )
    print(f"[GUARD_BLOCKED] Refusing to overwrite '{key}' without explicit user confirmation.", file=sys.stderr)
    print(f"                Reason: {reason} | {detail}", file=sys.stderr)
    print(
        "                Action: Inform the user what changes would be overwritten, ask whether to overwrite (--force) or use a new output path.",
        file=sys.stderr,
    )
    raise SystemExit(2)


def record_output(
    out_path: pathlib.Path | str,
    workspace_root: pathlib.Path | str | None = None,
    generator: str = "",
) -> None:
    """Record the post-build SHA-256 fingerprint of `out_path` into `.kit_output_manifest.json`."""
    target = pathlib.Path(out_path)
    if not target.exists():
        return
    ws_root = resolve_workspace_root(workspace_root)
    stat = target.stat()
    manifest = load_manifest(ws_root)
    key = _manifest_key(target, ws_root)
    manifest["files"][key] = {
        "sha256": compute_sha256(target),
        "size": int(stat.st_size),
        "mtime_ns": int(stat.st_mtime_ns),
        "built_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "generator": generator,
    }
    save_manifest(ws_root, manifest)


def main() -> int:
    parser = argparse.ArgumentParser(description="Inspect `.kit_output_manifest.json` overwrite protection state.")
    parser.add_argument("action", choices=("status", "check"), nargs="?", default="status")
    parser.add_argument("target", type=pathlib.Path, nargs="?", default=None)
    parser.add_argument("--workspace", type=pathlib.Path, default=None)
    args = parser.parse_args()

    ws_root = resolve_workspace_root(args.workspace)
    if args.action == "check":
        if not args.target:
            print("ERROR: Specify target path for 'check'.", file=sys.stderr)
            return 1
        check_overwrite_allowed(args.target, ws_root, force=False)
        print(f"[GUARD_OK] Safe to build -> {_manifest_key(args.target, ws_root)}")
        return 0

    manifest = load_manifest(ws_root)
    files = manifest.get("files", {})
    if not files:
        print("No generated outputs recorded yet in .kit_output_manifest.json.")
        return 0
    for key, meta in sorted(files.items()):
        p = ws_root / key
        if not p.exists():
            state = "MISSING"
        elif compute_sha256(p) == meta.get("sha256"):
            state = "CLEAN"
        else:
            state = "USER_MODIFIED"
        print(f"[{state:13s}] {key} (built_at={meta.get('built_at', '?')}, gen={meta.get('generator', '?')})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
