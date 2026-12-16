"""GitHub zip hot update. No git binary. Local data, reference files and config stay put."""
from __future__ import annotations

import hashlib
import io
import json
import os
import re
import subprocess
import sys
import zipfile
from datetime import datetime
from pathlib import Path

import httpx

BASE_DIR = Path(__file__).resolve().parent.parent
PROTECTED_NAMES = frozenset({"data", "reference", "venv", ".git", "update_config.json", "__pycache__"})
DEFAULT_CONFIG = {
    "repo": "Meacle/standard-diff-workbench",
    "branch": "main",
    "auto_check": True,
}

_last_check_cache: dict | None = None


def parse_version(value: str) -> tuple[int, ...]:
    nums = [int(part) for part in re.findall(r"\d+", str(value or ""))]
    return tuple(nums) if nums else (0,)


def is_newer(remote: str, local: str) -> bool:
    remote_parts, local_parts = parse_version(remote), parse_version(local)
    width = max(len(remote_parts), len(local_parts))
    remote_parts = remote_parts + (0,) * (width - len(remote_parts))
    local_parts = local_parts + (0,) * (width - len(local_parts))
    return remote_parts > local_parts


def get_version(base_dir: Path = BASE_DIR) -> str:
    path = base_dir / "VERSION"
    if path.is_file():
        return path.read_text(encoding="utf-8").strip() or "0.0.0"
    return "0.0.0"


def get_changelog(base_dir: Path = BASE_DIR) -> str:
    path = base_dir / "CHANGELOG.md"
    if path.is_file():
        return path.read_text(encoding="utf-8").strip()
    return ""


def get_config(base_dir: Path = BASE_DIR) -> dict:
    config = dict(DEFAULT_CONFIG)
    path = base_dir / "update_config.json"
    if path.is_file():
        try:
            loaded = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                config.update({key: value for key, value in loaded.items() if key in DEFAULT_CONFIG})
        except Exception:
            pass
    config["repo"] = str(config.get("repo") or DEFAULT_CONFIG["repo"]).strip().strip("/")
    config["branch"] = str(config.get("branch") or DEFAULT_CONFIG["branch"]).strip()
    config["auto_check"] = bool(config.get("auto_check", True))
    return config


def save_config(new_cfg: dict, base_dir: Path = BASE_DIR) -> dict:
    current = get_config(base_dir)
    if "repo" in new_cfg and str(new_cfg["repo"]).strip():
        repo = str(new_cfg["repo"]).strip().strip("/")
        if not re.fullmatch(r"[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+", repo):
            raise ValueError("仓库格式无效，请使用 owner/repo")
        current["repo"] = repo
    if "branch" in new_cfg and str(new_cfg["branch"]).strip():
        branch = str(new_cfg["branch"]).strip()
        if not re.fullmatch(r"[A-Za-z0-9_./-]+", branch) or ".." in branch:
            raise ValueError("分支名称无效")
        current["branch"] = branch
    if "auto_check" in new_cfg:
        current["auto_check"] = bool(new_cfg["auto_check"])
    (base_dir / "update_config.json").write_text(
        json.dumps(current, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return current


def is_protected(rel_path: str, protected=PROTECTED_NAMES) -> bool:
    normalized = rel_path.replace("\\", "/").strip("/")
    parts = [part for part in normalized.split("/") if part and part != "."]
    if not parts:
        return True
    if parts[0] in protected:
        return True
    return any(part in {".git", "__pycache__"} for part in parts)


def _sha256_file(path: Path) -> str:
    if not path.is_file():
        return ""
    return hashlib.sha256(path.read_bytes()).hexdigest()


def safe_extract_zip(zip_bytes: bytes, target_dir: Path, protected=PROTECTED_NAMES) -> dict:
    target_root = target_dir.resolve()
    requirements_before = _sha256_file(target_root / "requirements.txt")
    updated_files: list[str] = []
    skipped_files: list[str] = []

    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as archive:
        names = [info.filename.replace("\\", "/") for info in archive.infolist() if info.filename]
        top_dirs = {name.split("/")[0] for name in names if "/" in name}
        strip_prefix = ""
        if len(top_dirs) == 1:
            prefix = next(iter(top_dirs))
            if all(name == prefix or name.startswith(prefix + "/") for name in names):
                strip_prefix = prefix + "/"

        for info in archive.infolist():
            raw_name = info.filename.replace("\\", "/")
            if not raw_name or raw_name.endswith("/"):
                continue
            if raw_name.startswith("/") or ".." in raw_name.split("/"):
                raise ValueError(f"检测到非法压缩包路径（Zip-Slip 拦截）：{raw_name}")
            relative = raw_name[len(strip_prefix):] if strip_prefix and raw_name.startswith(strip_prefix) else raw_name
            relative = relative.lstrip("/")
            if not relative or ".." in relative.split("/"):
                raise ValueError(f"检测到非法相对路径（Zip-Slip 拦截）：{relative}")
            if is_protected(relative, protected):
                skipped_files.append(relative)
                continue
            destination = (target_root / relative).resolve()
            try:
                destination.relative_to(target_root)
            except ValueError as exc:
                raise ValueError(f"目标路径越界（Zip-Slip 拦截）：{relative}") from exc
            destination.parent.mkdir(parents=True, exist_ok=True)
            with archive.open(info, "r") as source, open(destination, "wb") as target:
                target.write(source.read())
            updated_files.append(relative)

    requirements_after = _sha256_file(target_root / "requirements.txt")
    return {
        "updated_files": updated_files,
        "skipped_files": skipped_files,
        "requirements_changed": requirements_before != requirements_after,
        "new_version": get_version(target_root),
    }


def check_update(base_dir: Path = BASE_DIR, client: httpx.Client | None = None) -> dict:
    global _last_check_cache
    config = get_config(base_dir)
    local_version = get_version(base_dir)
    repo, branch = config["repo"], config["branch"]
    checked_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    version_url = f"https://raw.githubusercontent.com/{repo}/{branch}/VERSION"
    log_url = f"https://raw.githubusercontent.com/{repo}/{branch}/CHANGELOG.md"
    owns_client = client is None
    try:
        http = client or httpx.Client(timeout=12.0, follow_redirects=True)
        try:
            response = http.get(version_url, headers={"Cache-Control": "no-cache"})
            if response.status_code != 200:
                raise RuntimeError(f"无法读取远端 VERSION（HTTP {response.status_code}）")
            remote_version = response.text.strip()
            remote_log = ""
            try:
                log_response = http.get(log_url, headers={"Cache-Control": "no-cache"})
                if log_response.status_code == 200:
                    remote_log = log_response.text.strip()
            except Exception:
                remote_log = ""
        finally:
            if owns_client:
                http.close()
        result = {
            "ok": True,
            "current_version": local_version,
            "latest_version": remote_version,
            "has_update": is_newer(remote_version, local_version),
            "changelog": remote_log or get_changelog(base_dir),
            "repo": repo,
            "branch": branch,
            "checked_at": checked_at,
            "error": "",
        }
    except Exception as exc:
        result = {
            "ok": False,
            "current_version": local_version,
            "latest_version": local_version,
            "has_update": False,
            "changelog": get_changelog(base_dir),
            "repo": repo,
            "branch": branch,
            "checked_at": checked_at,
            "error": f"检查更新失败：{exc}",
        }
    _last_check_cache = result
    return result


def get_status(base_dir: Path = BASE_DIR) -> dict:
    config = get_config(base_dir)
    local_version = get_version(base_dir)
    status = {
        "current_version": local_version,
        "latest_version": local_version,
        "has_update": False,
        "changelog": get_changelog(base_dir),
        "repo": config["repo"],
        "branch": config["branch"],
        "auto_check": config["auto_check"],
        "checked_at": "",
        "error": "",
    }
    if (
        _last_check_cache
        and _last_check_cache.get("repo") == config["repo"]
        and _last_check_cache.get("branch") == config["branch"]
    ):
        status.update(_last_check_cache)
        status["current_version"] = local_version
        status["auto_check"] = config["auto_check"]
        status["has_update"] = is_newer(status.get("latest_version", local_version), local_version)
    return status


def apply_update(base_dir: Path = BASE_DIR, spawn_restart: bool = True, zip_bytes: bytes | None = None) -> dict:
    config = get_config(base_dir)
    repo, branch = config["repo"], config["branch"]
    if zip_bytes is None:
        zip_url = f"https://github.com/{repo}/archive/refs/heads/{branch}.zip"
        with httpx.Client(timeout=120.0, follow_redirects=True) as client:
            response = client.get(zip_url)
            if response.status_code != 200:
                raise RuntimeError(f"下载更新包失败（HTTP {response.status_code}）")
            zip_bytes = response.content
    extracted = safe_extract_zip(zip_bytes, base_dir)
    restarting = False
    if spawn_restart and sys.platform == "win32":
        helper = base_dir / "restart_helper.bat"
        if helper.is_file():
            subprocess.Popen(
                ["cmd.exe", "/d", "/c", "start", "", str(helper), str(os.getpid())],
                cwd=str(base_dir),
                creationflags=getattr(subprocess, "CREATE_NEW_CONSOLE", 0),
                close_fds=True,
            )
            restarting = True
    return {
        "ok": True,
        "new_version": extracted["new_version"],
        "updated_count": len(extracted["updated_files"]),
        "skipped_protected": extracted["skipped_files"],
        "requirements_changed": extracted["requirements_changed"],
        "restarting": restarting,
    }
