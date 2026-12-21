"""ตัวเรียกหลักของ skill (ใช้แค่ standard library รันด้วย Python ของเครื่องได้เลย)

สร้าง venv ใน data dir และติดตั้งแพ็กเกจให้เองครั้งแรก (และเมื่อ requirements.txt เปลี่ยน)
แล้วส่งต่อให้สคริปต์ใน venv

    python timesheet.py setup [--team-config P] [--excel P] [--person N] [--ot yes|no] [--show]
    python timesheet.py preview 2026-10 [--person N]
    python timesheet.py preview --week 2026-10-26
    python timesheet.py dryrun 2026-10 [--only-date D] [--skip-date D] [--accept-under-8h] [--ot yes|no]
    python timesheet.py fill 2026-10 --confirmed [ตัวเลือกเดียวกับ dryrun]
    python timesheet.py version        เวอร์ชันที่ติดตั้ง และเวอร์ชันล่าสุดบน GitHub
    python timesheet.py update         แบบ clone: git pull ให้ / แบบ plugin: บอกวิธีอัปเดตใน Claude Code

fill ต้องใส่ --confirmed: ใส่ได้เฉพาะเมื่อผู้ใช้ยืนยันให้กรอกจริงแล้วเท่านั้น
ไม่มีคำสั่งใดกด Submit ใน Workday ผู้ใช้กด Submit เอง

ทุกครั้งที่รัน จะเช็คเวอร์ชันล่าสุดจาก GitHub (ไม่เกินทุก 6 ชั่วโมง, รอไม่เกิน 3 วินาที, ไม่มีเน็ตก็รันต่อได้)
ถ้ามีเวอร์ชันใหม่จะแจ้งวิธีอัปเดต แต่ไม่ดาวน์โหลดโค้ดใหม่มารันเอง ปิดการเช็คได้ด้วย TIMESHEET_NO_UPDATE_CHECK=1
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import time
import urllib.request
import venv
from pathlib import Path

HERE = Path(__file__).resolve().parent
REQUIREMENTS = HERE / "requirements.txt"
COMMANDS = {"setup": "setup_user.py", "preview": "parse_schedule.py", "dryrun": "fill_workday.py",
            "fill": "fill_workday.py"}

# เวอร์ชันอยู่ใน plugin.json ของ plugin (ทั้งแบบ clone และแบบ plugin ที่ Claude Code ติดตั้งไว้ใน cache)
MANIFEST = HERE.parents[2] / ".claude-plugin" / "plugin.json"
MANIFEST_IN_REPO = "plugins/workday-timesheet/.claude-plugin/plugin.json"
BRANCH = "main"
MARKETPLACE, PLUGIN_ID = "team-timesheet", "workday-timesheet@team-timesheet"
CHECK_EVERY = 6 * 3600     # วินาที
FETCH_TIMEOUT = 3          # วินาที


def home_dir() -> Path:
    # ต้องตรงกับ parse_schedule.home_dir (ไฟล์นี้ import แพ็กเกจใน venv ไม่ได้)
    if os.environ.get("TIMESHEET_HOME"):
        return Path(os.environ["TIMESHEET_HOME"])
    if os.environ.get("LOCALAPPDATA"):
        return Path(os.environ["LOCALAPPDATA"]) / "workday-timesheet"
    return Path.home() / ".workday-timesheet"


def venv_python(env: Path) -> Path:
    return env / ("Scripts/python.exe" if os.name == "nt" else "bin/python")


def ensure_venv() -> Path:
    env = home_dir() / ".venv"
    py = venv_python(env)
    stamp = env / "requirements.sha256"
    digest = hashlib.sha256(REQUIREMENTS.read_bytes()).hexdigest()
    if py.exists() and stamp.exists() and stamp.read_text().strip() == digest:
        return py
    if not py.exists():
        print(f"สร้าง venv ที่ {env} ...", flush=True)
        venv.EnvBuilder(with_pip=True).create(env)
    print("ติดตั้งแพ็กเกจ (ครั้งแรกใช้เวลาสักครู่) ...", flush=True)
    subprocess.run([str(py), "-m", "pip", "install", "--disable-pip-version-check", "-q", "-r", str(REQUIREMENTS)],
                   check=True)
    stamp.write_text(digest)
    return py


# ---------------------------------------------------------------- version / update

def manifest() -> dict:
    try:
        return json.loads(MANIFEST.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def installed_version() -> str:
    return str(manifest().get("version") or "?")


def parse_version(value) -> tuple[int, ...]:
    return tuple(int(n) for n in re.findall(r"\d+", str(value or ""))[:3])


def latest_url() -> str | None:
    """URL ของ plugin.json บน GitHub จาก repository ใน plugin.json (ทับได้ด้วย TIMESHEET_UPDATE_URL)"""
    url = os.environ.get("TIMESHEET_UPDATE_URL")
    if url:
        return url if url.startswith("https://") else None
    m = re.fullmatch(r"https://github\.com/([\w.-]+)/([\w.-]+?)(?:\.git)?/?", str(manifest().get("repository") or ""))
    return f"https://raw.githubusercontent.com/{m[1]}/{m[2]}/{BRANCH}/{MANIFEST_IN_REPO}" if m else None


def fetch_latest() -> str | None:
    """เวอร์ชันล่าสุดบน GitHub (None = เช็คไม่ได้ เช่นไม่มีเน็ต) ส่งแค่ GET ไม่ส่งข้อมูลของผู้ใช้"""
    url = latest_url()
    if not url:
        return None
    request = urllib.request.Request(url, headers={"User-Agent": "workday-timesheet-update-check"})
    try:
        with urllib.request.urlopen(request, timeout=FETCH_TIMEOUT) as response:
            version = json.loads(response.read(65536).decode("utf-8")).get("version")
    except Exception:  # noqa: BLE001 เช็คเวอร์ชันไม่ได้ต้องไม่ทำให้คำสั่งหลักล้ม
        return None
    return str(version) if parse_version(version) else None


def latest_version(force: bool = False) -> str | None:
    """เวอร์ชันล่าสุด จำผลไว้ใน data dir ไม่เช็คซ้ำภายใน CHECK_EVERY (force = เช็คเลย)"""
    cache = home_dir() / "update_check.json"
    try:
        data = json.loads(cache.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        data = {}
    if not force and time.time() - float(data.get("checked") or 0) < CHECK_EVERY:
        return data.get("latest")
    latest = fetch_latest()
    data = {"checked": time.time(), "latest": latest or data.get("latest")}  # เช็คไม่ได้ก็จำเวลาไว้ ไม่ลองทุกรอบ
    try:
        cache.parent.mkdir(parents=True, exist_ok=True)
        cache.write_text(json.dumps(data), encoding="utf-8")
    except OSError:
        pass
    return latest if force else data["latest"]


def git_root() -> Path | None:
    """โฟลเดอร์ repo ถ้าเป็นแบบ clone (None = plugin ที่ Claude Code ติดตั้ง หรือไม่มี git)"""
    git = shutil.which("git")
    if not git:
        return None
    try:
        out = subprocess.run([git, "-C", str(HERE), "rev-parse", "--show-toplevel"], capture_output=True, text=True,
                             timeout=10)
    except (OSError, subprocess.SubprocessError):
        return None
    if out.returncode or not out.stdout.strip():
        return None
    root = Path(out.stdout.strip()).resolve()
    plugins = (Path.home() / ".claude" / "plugins").resolve()
    return None if root == plugins or plugins in root.parents else root


def how_to_update(root: Path | None) -> str:
    if root:
        return f"อัปเดต: python timesheet.py update  (หรือ cd /d \"{root}\" แล้ว git pull)"
    return (f"อัปเดตใน Claude Code: /plugin > Marketplaces > {MARKETPLACE} > Update marketplace แล้วพิมพ์ /reload-plugins\n"
            f"  หรือในเทอร์มินัล: claude plugin marketplace update {MARKETPLACE} แล้ว claude plugin update {PLUGIN_ID}\n"
            f"  ให้อัปเดตเองทุกครั้ง: /plugin > Marketplaces > {MARKETPLACE} > เปิด auto-update")


def is_newer(latest: str | None, current: str) -> bool:
    return bool(latest) and parse_version(latest) > parse_version(current)


def notice_if_outdated() -> None:
    if os.environ.get("TIMESHEET_NO_UPDATE_CHECK"):
        return
    current, latest = installed_version(), latest_version()
    if is_newer(latest, current):
        print(f"** มี workday-timesheet เวอร์ชันใหม่ {latest} (เครื่องนี้ {current}) **\n  {how_to_update(git_root())}\n",
              flush=True)


def cmd_version() -> int:
    current, latest, root = installed_version(), latest_version(force=True), git_root()
    print(f"workday-timesheet {current}  ({'clone: ' + str(root) if root else 'plugin: ' + str(HERE.parents[2])})")
    if not latest:
        print("เช็คเวอร์ชันล่าสุดบน GitHub ไม่ได้ (ไม่มีอินเทอร์เน็ต หรือ GitHub ไม่ตอบ)")
    elif is_newer(latest, current):
        print(f"มีเวอร์ชันใหม่บน GitHub: {latest}\n  {how_to_update(root)}")
    elif is_newer(current, latest):
        print(f"เครื่องนี้ใหม่กว่าบน GitHub ({latest}) เช่นยังไม่ได้ push")
    else:
        print(f"เป็นเวอร์ชันล่าสุดแล้ว (GitHub: {latest})")
    return 0


def cmd_update() -> int:
    root = git_root()
    if not root:
        print(f"plugin ที่ Claude Code ติดตั้งอัปเดตผ่าน Claude Code:\n  {how_to_update(None)}")
        return 0
    git = shutil.which("git")
    changed = subprocess.run([git, "-C", str(root), "status", "--porcelain", "--untracked-files=no"],
                             capture_output=True, text=True).stdout.rstrip()
    if changed:
        print(f"มีไฟล์ใน {root} ที่ถูกแก้ไว้ อัปเดตให้ไม่ได้ (กันทับงานที่แก้):\n{changed}\n"
              "ดูด้วย git status แล้วจัดการเองก่อน")
        return 1
    before = installed_version()
    result = subprocess.run([git, "-C", str(root), "pull", "--ff-only"])
    if result.returncode:
        return result.returncode
    after = installed_version()
    print(f"อัปเดตแล้ว: {before} -> {after}" if after != before else f"เป็นเวอร์ชันล่าสุดแล้ว ({after})")
    return 0


def translate(argv: list[str]) -> tuple[str, list[str]]:
    """แปลงคำสั่งของ skill เป็น (สคริปต์, argument)"""
    if not argv or argv[0] not in COMMANDS:
        raise SystemExit(__doc__)
    command, rest = argv[0], list(argv[1:])
    if command != "setup" and rest and not rest[0].startswith("-"):
        rest = ["--month", rest[0], *rest[1:]]  # preview 2026-10 -> --month 2026-10
    if command == "dryrun":
        rest.append("--dry-run")
    if command == "fill":
        if "--confirmed" not in rest:
            raise SystemExit("fill ต้องใส่ --confirmed (ให้ผู้ใช้ยืนยันกรอกจริงก่อน)")
        rest.remove("--confirmed")
        if "--dry-run" in rest:
            raise SystemExit("fill ใส่ --dry-run ไม่ได้ ใช้ dryrun แทน")
    return COMMANDS[command], rest


def main(argv=None) -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    if sys.version_info < (3, 10):
        raise SystemExit(f"ต้องใช้ Python 3.10 ขึ้นไป (เครื่องนี้ {sys.version.split()[0]})")
    args = list(sys.argv[1:] if argv is None else argv)
    if args[:1] == ["version"]:
        return cmd_version()
    if args[:1] == ["update"]:
        return cmd_update()
    script, rest = translate(args)
    notice_if_outdated()
    py = ensure_venv()
    env = {**os.environ, "PYTHONIOENCODING": "utf-8", "PYTHONUTF8": "1"}
    return subprocess.run([str(py), str(HERE / script), *rest], env=env).returncode


if __name__ == "__main__":
    sys.exit(main())
