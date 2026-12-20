# -*- coding: utf-8 -*-
"""
DataSniper Auto-Updater qua GitHub.
- Kiểm tra bản mới từ: https://raw.githubusercontent.com/<repo>/<branch>/app/version.json
- Tải gói cập nhật từ: https://github.com/<repo>/archive/refs/heads/<branch>.zip
- CHỈ cập nhật file code trong app/ (và README.md)
- KHÔNG BAO GIỜ chạm vào: output/, master_leads.xlsx, keywords.txt, venv/, browser_profile/, imported_blacklist.csv
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
import urllib.error
import urllib.request
import zipfile
from pathlib import Path
from typing import Tuple

APP_DIR = Path(__file__).resolve().parent
ROOT_DIR = APP_DIR.parent if APP_DIR.name.lower() == "app" else APP_DIR
VERSION_FILE = APP_DIR / "version.json"

DEFAULT_REPO = "zietwyyy/DataSniper"
DEFAULT_BRANCH = "main"

# Chỉ cho phép ghi đè đúng các file code/cấu hình ứng dụng này
_ALLOWED_APP_SUFFIXES = (".py", ".bat", ".ico", ".ps1")
_ALLOWED_APP_FILENAMES = {"requirements.txt", "version.json"}
# Các file dữ liệu cá nhân luôn được bảo vệ tuyệt đối
_PROTECTED_FILENAMES = {"keywords.txt", ".deps_ready", "imported_blacklist.csv"}


def load_local_meta() -> dict:
    """Đọc thông tin phiên bản hiện tại từ app/version.json."""
    fallback = {
        "version": "1.0.0",
        "repo": DEFAULT_REPO,
        "branch": DEFAULT_BRANCH,
        "changelog": "",
    }
    if not VERSION_FILE.exists():
        return fallback
    try:
        data = json.loads(VERSION_FILE.read_text(encoding="utf-8-sig"))
        if isinstance(data, dict):
            return {**fallback, **data}
    except Exception:
        pass
    return fallback


def get_local_version() -> str:
    return str(load_local_meta().get("version", "1.0.0")).strip()


def _parse_version(ver_str: str) -> Tuple[int, ...]:
    parts = []
    for chunk in str(ver_str).strip().lstrip("vV").split("."):
        digits = "".join(ch for ch in chunk if ch.isdigit())
        parts.append(int(digits) if digits else 0)
    while len(parts) < 3:
        parts.append(0)
    return tuple(parts[:4])


def check_for_update(timeout: int = 6) -> dict:
    """
    Kiểm tra xem trên GitHub có phiên bản mới hơn không.
    Trả về dict:
      {
        "ok": bool,
        "has_update": bool,
        "local_version": str,
        "remote_version": str,
        "changelog": str,
        "repo": str,
        "branch": str,
        "error": str
      }
    """
    meta = load_local_meta()
    local_ver = str(meta.get("version", "1.0.0")).strip()
    repo = str(meta.get("repo", DEFAULT_REPO)).strip()
    branch = str(meta.get("branch", DEFAULT_BRANCH)).strip()

    url = f"https://raw.githubusercontent.com/{repo}/{branch}/app/version.json"
    result = {
        "ok": False,
        "has_update": False,
        "local_version": local_ver,
        "remote_version": local_ver,
        "changelog": "",
        "repo": repo,
        "branch": branch,
        "error": "",
    }

    try:
        req = urllib.request.Request(
            url,
            headers={"User-Agent": "DataSniper-Updater/1.0", "Cache-Control": "no-cache"},
        )
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8-sig")
        remote = json.loads(raw)
        remote_ver = str(remote.get("version", local_ver)).strip()
        result["ok"] = True
        result["remote_version"] = remote_ver
        result["changelog"] = str(remote.get("changelog", "")).strip()
        result["has_update"] = _parse_version(remote_ver) > _parse_version(local_ver)
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            result["error"] = (
                f"Chưa tìm thấy repo GitHub '{repo}' (hoặc chưa đẩy app/version.json lên nhánh '{branch}')."
            )
        else:
            result["error"] = f"Không kết nối được GitHub (HTTP {exc.code})."
    except Exception as exc:
        result["error"] = f"Không thể kiểm tra cập nhật: {exc}"

    return result


def _is_updatable_app_file(file_path: Path) -> bool:
    name = file_path.name
    if name in _PROTECTED_FILENAMES:
        return False
    if name in _ALLOWED_APP_FILENAMES:
        return True
    return file_path.suffix.lower() in _ALLOWED_APP_SUFFIXES


def download_and_apply_update(repo: str | None = None, branch: str | None = None, timeout: int = 30) -> dict:
    """
    Tải mã nguồn mới nhất từ GitHub (.zip), chỉ cập nhật file code trong app/ và README.md.
    Tuyệt đối không ghi đè output/, keywords.txt, venv/, browser_profile/.
    """
    meta = load_local_meta()
    repo = (repo or meta.get("repo") or DEFAULT_REPO).strip()
    branch = (branch or meta.get("branch") or DEFAULT_BRANCH).strip()

    zip_url = f"https://github.com/{repo}/archive/refs/heads/{branch}.zip"
    req_file = APP_DIR / "requirements.txt"
    old_req = req_file.read_text(encoding="utf-8", errors="ignore") if req_file.exists() else ""

    updated_files = []
    deps_installed = False

    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        zip_path = tmp_path / "update.zip"

        req = urllib.request.Request(zip_url, headers={"User-Agent": "DataSniper-Updater/1.0"})
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            zip_path.write_bytes(resp.read())

        with zipfile.ZipFile(zip_path, "r") as zf:
            zf.extractall(tmp_path / "extracted")

        extracted_root = tmp_path / "extracted"
        top_dirs = [d for d in extracted_root.iterdir() if d.is_dir()]
        if not top_dirs:
            raise RuntimeError("Gói cập nhật GitHub không hợp lệ (trống).")
        repo_root = top_dirs[0]

        src_app = repo_root / "app"
        if not src_app.exists():
            raise RuntimeError("Không tìm thấy thư mục app/ trong gói cập nhật trên GitHub.")

        for src_file in src_app.iterdir():
            if not src_file.is_file():
                continue
            if not _is_updatable_app_file(src_file):
                continue
            dest_file = APP_DIR / src_file.name
            shutil.copy2(src_file, dest_file)
            updated_files.append(f"app/{src_file.name}")

        # Cập nhật README.md ở thư mục gốc nếu có
        src_readme = repo_root / "README.md"
        if src_readme.exists() and ROOT_DIR != APP_DIR:
            shutil.copy2(src_readme, ROOT_DIR / "README.md")
            updated_files.append("README.md")

    # Nếu requirements.txt có thay đổi -> tự động cài thêm thư viện mới
    new_req = req_file.read_text(encoding="utf-8", errors="ignore") if req_file.exists() else ""
    if new_req.strip() != old_req.strip():
        try:
            subprocess.run(
                [sys.executable, "-m", "pip", "install", "-r", str(req_file), "-q"],
                check=False,
                timeout=120,
            )
            deps_installed = True
        except Exception:
            pass

    return {
        "updated_files": updated_files,
        "new_version": get_local_version(),
        "deps_installed": deps_installed,
    }


def restart_app() -> None:
    """Khởi động lại DataSniper sau khi cập nhật xong."""
    launcher_exe = ROOT_DIR / "DataSniper.exe"
    if launcher_exe.exists():
        subprocess.Popen([str(launcher_exe)], cwd=str(ROOT_DIR))
    else:
        pyw = APP_DIR / "venv" / "Scripts" / "pythonw.exe"
        py_bin = str(pyw) if pyw.exists() else sys.executable
        subprocess.Popen([py_bin, str(APP_DIR / "gui.py")], cwd=str(APP_DIR))
