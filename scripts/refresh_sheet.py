"""Refresh the shared progress sheet in place, keeping everything people typed.

    python refresh_sheet.py "C:/Users/anshb/OneDrive/Documents(1)/WePrepare_Progress.xlsx"

What it changes, and only this:
  - Module progress, column G "Pushed but not merged": recomputed from GitHub (every branch with commits main
    lacks, and its PR state). Rows are matched by column J (WePrepare/<repo>), so renamed rows still match.
  - Module progress, column B "% done" and I "Where the % comes from": only when the completion figure in that
    module's TODO on GitHub has changed since the last run (an owner recounted). Otherwise the sheet's value stays.
  - The Branches sheet: rebuilt (it is all GitHub's).
  - A3: when it was last refreshed.
Everything else (names, pending, estimates, affected modules, the laptop column, notes) is left exactly as is.

Safety: the file is copied, changed and written back only if nobody changed it in between; if it is open and locked,
it waits and then gives up until the next run. A workbook with threaded comments or drawings is not touched (the
library would lose them). After writing, the same file is committed to the Progress_Tracker repo.
"""
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys
import time
import zipfile
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font

HERE = Path(__file__).resolve().parent
WORK = HERE / "_work"
REPO = HERE.parent
F = "Arial"
AUTHORS = {"Ansh Bajpai": "Ansh", "AnshBajpai05": "Ansh", "Ansh Bajpai (AB05)": "Ansh", "abhinav": "Abhinav",
           "Abhinav Nair": "Abhinav", "GS ADITHYA KRISHNA": "Adithya", "ADI-KRISH": "Adithya", "dependabot[bot]": "dependabot"}
DEC10 = "kept unmerged on purpose (dec-10-ui rule)"
# Run from the scheduler with pythonw (no window). Helpers get python.exe in a hidden console, so the hundreds of gh
# calls they make share it instead of each flashing a window.
NOWIN = getattr(subprocess, "CREATE_NO_WINDOW", 0)
PY = str(Path(sys.executable).with_name("python.exe")) if Path(sys.executable).name.lower() == "pythonw.exe" else sys.executable


def log(msg):
    line = f"{dt.datetime.now():%Y-%m-%d %H:%M:%S} {msg}"
    print(line)
    with open(WORK / "refresh.log", "a", encoding="utf-8") as f:
        f.write(line + "\n")


def gather():
    for script, args in [("gather_remote.py", ["remote.json"]), ("gather_prs.py", []), ("gather_branches.py", [])]:
        r = subprocess.run([PY, str(HERE / script), *args], cwd=WORK, capture_output=True, text=True, encoding="utf-8", errors="replace", creationflags=NOWIN)
        if r.returncode:
            raise RuntimeError(f"{script} failed: {r.stderr[-500:]}")
    load = lambda n: json.load(open(WORK / n, encoding="utf-8"))
    return load("remote.json"), load("prs.json"), load("branches.json")


def todo_pct(line):
    m = re.search(r"Completion:\**\s*~?(\d+(?:\.\d+)?)\s*%", line or "")
    return float(m.group(1)) / 100 if m else None


def branch_rows(branches, prs):
    def pr_for(repo, branch):
        hits = [p for p in prs.get(repo, []) if p["headRefName"] == branch]
        for state in ("OPEN", "MERGED", "CLOSED"):
            for p in hits:
                if p["state"] == state:
                    return p
        return None

    rows = []
    for repo, info in branches.items():
        for b in info["branches"]:
            if not b["ahead"] or b["branch"] in ("todo", "ai-daily-data") or b["branch"].startswith("dependabot/"):
                continue
            p = pr_for(repo, b["branch"])
            if b["branch"] == "dec-10-ui":
                status, open_ = DEC10, True
            elif p and p["state"] == "MERGED":
                status, open_ = f"PR #{p['number']} merged; branch left over", False
            elif p and p["state"] == "OPEN":
                status, open_ = f"open PR #{p['number']}", True
            elif p and p["state"] == "CLOSED":
                status, open_ = f"PR #{p['number']} closed without merging", True
            else:
                status, open_ = "no PR", True
            rows.append([repo, b["branch"], AUTHORS.get(b["author"], b["author"]), b["last"], b["ahead"], b["behind"], status, open_])
    return sorted(rows, key=lambda x: (x[0], not x[7], -x[4]))


def summary(rows, repo):
    mine = sorted([r for r in rows if r[0] == repo and r[7]], key=lambda r: -r[4])
    if not mine:
        return "Nothing: main has everything"
    parts = [f"{r[1]} ({r[2]}, {r[4]} commit{'s' if r[4] != 1 else ''}, {r[6]})" for r in mine]
    return f"{len(mine)} branch{'es' if len(mine) != 1 else ''}: " + "; ".join(parts)


def unsafe_parts(path):
    names = zipfile.ZipFile(path).namelist()
    return [n for n in names if "threadedComments" in n or "/drawings/" in n or "/slicers/" in n]


def apply(path, remote, rows):
    wb = load_workbook(path)
    ws = wb["Module progress"]
    head = next(r for r in range(1, 10) if ws.cell(r, 1).value and str(ws.cell(r, 1).value).startswith("Module"))
    cols = {str(ws.cell(head, c).value).strip(): c for c in range(1, ws.max_column + 1) if ws.cell(head, c).value}
    cG, cB, cI, cJ = cols["Pushed but not merged"], cols["% done"], cols["Where the % comes from"], cols["Repo"]

    seen = wb["_auto"] if "_auto" in wb.sheetnames else None
    last = {}
    if seen:
        for r in seen.iter_rows(min_row=2, values_only=True):
            if r and r[0]:
                last[r[0]] = r[1]
    changed, today = [], f"{dt.date.today():%d %b %Y}"
    for r in range(head + 1, ws.max_row + 1):
        ref = ws.cell(r, cJ).value
        if not ref or not str(ref).startswith("WePrepare/"):
            continue
        repo = str(ref).split("/", 1)[1]
        if repo not in remote:
            continue
        ws.cell(r, cG).value = summary(rows, repo)
        now = todo_pct(remote[repo].get("todo"))
        if seen is not None and now is not None and repo in last and last[repo] is not None and abs(now - last[repo]) > 1e-9:
            ws.cell(r, cB).value = now
            ws.cell(r, cI).value = f"Repo TODO, recounted (seen {today}): {remote[repo]['todo'][:160]}"
            changed.append(f"{repo} {last[repo]:.0%} -> {now:.0%}")
        last[repo] = now

    if seen is None:
        seen = wb.create_sheet("_auto")
        seen.sheet_state = "hidden"
    seen.delete_rows(1, seen.max_row)
    seen.append(["repo", "last TODO completion seen by the refresh (do not edit)"])
    for repo, v in sorted(last.items()):
        seen.append([repo, v])

    ws.cell(3, 1).value = f"Last refreshed from GitHub: {dt.datetime.now():%d %b %Y, %H:%M} (columns G, the Branches tab, and % only when a TODO is recounted)"
    ws.cell(3, 1).font = Font(name=F, size=9, italic=True, color="777777")

    bs = wb["Branches"]
    if bs.max_row > 1:
        bs.delete_rows(2, bs.max_row - 1)
    for row in rows:
        bs.append(row[:7] + ["Yes" if row[7] else "No (already merged)"])
    for row in bs.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name=F, size=10)
    bs.auto_filter.ref = f"A1:H{len(rows) + 1}"
    wb.save(path)
    return changed


def wait_unlocked(path, minutes=20):
    end = time.time() + minutes * 60
    while time.time() < end:
        try:
            with open(path, "r+b"):
                return True
        except PermissionError:
            time.sleep(30)
    return False


def git_publish(src):
    dst = REPO / "WePrepare_Progress.xlsx"
    shutil.copyfile(src, dst)
    g = lambda *a: subprocess.run(["git", "-C", str(REPO), *a], capture_output=True, text=True, creationflags=NOWIN)
    if not g("status", "--porcelain", "WePrepare_Progress.xlsx").stdout.strip():
        return "repo copy unchanged"
    g("add", "WePrepare_Progress.xlsx")
    g("commit", "-m", f"Refresh from GitHub, {dt.datetime.now():%d %b %Y %H:%M}")
    r = subprocess.run(["git", "-C", str(REPO), "-c", "credential.helper=", "-c", "credential.helper=!gh auth git-credential", "push", "-q"],
                       capture_output=True, text=True, env={**os.environ, "GIT_TERMINAL_PROMPT": "0"}, timeout=180, creationflags=NOWIN)
    return "repo pushed" if r.returncode == 0 else f"repo push failed: {r.stderr.strip()[-200:]}"


def ensure_onedrive():
    """The sheet only reaches the shared link if OneDrive is running. It does not start with Windows on this laptop
    (switched off in Task Manager), so start it here, in the background, when the target lives under OneDrive."""
    if os.name != "nt":
        return "not Windows"
    r = subprocess.run(["tasklist", "/FI", "IMAGENAME eq OneDrive.exe", "/NH"], capture_output=True, text=True, creationflags=NOWIN)
    if "OneDrive.exe" in r.stdout:
        return "already running"
    exe = Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "OneDrive" / "OneDrive.exe"
    if not exe.exists():
        return "OneDrive.exe not found; the file will upload when OneDrive next runs"
    subprocess.Popen([str(exe), "/background"], creationflags=NOWIN)
    time.sleep(60)                                            # let it sign in and pull any newer copy before we read it
    return "started"


def main(target):
    WORK.mkdir(exist_ok=True)
    target = Path(target)
    log(f"start: {target}")
    if "onedrive" in str(target).lower():
        log(f"OneDrive: {ensure_onedrive()}")
    remote, prs, branches = gather()
    rows = branch_rows(branches, prs)
    for attempt in range(3):
        if not wait_unlocked(target):
            log("the sheet stayed open and locked; trying again next run")
            return 1
        before = os.path.getmtime(target)
        copy = WORK / "sheet.xlsx"
        shutil.copyfile(target, copy)                         # also makes OneDrive download it if it was online-only
        bad = unsafe_parts(copy)
        if bad:
            log(f"not touched: the workbook now has parts this script would lose ({bad[:3]}); update by hand or remove them")
            return 1
        changed = apply(copy, remote, rows)
        if os.path.getmtime(target) != before:               # someone saved meanwhile: start again from their version
            log("the sheet changed while refreshing; starting again from the new version")
            continue
        shutil.copyfile(copy, target)
        log(f"written: {sum(1 for r in rows if r[7])} branches not merged; % changed: {changed or 'none'}; {git_publish(copy)}")
        return 0
    log("the sheet kept changing; gave up until the next run")
    return 1


if __name__ == "__main__":
    try:
        sys.exit(main(sys.argv[1]))
    except Exception as e:                                  # the scheduler shows no output: keep the reason in the log
        WORK.mkdir(exist_ok=True)
        log(f"failed: {type(e).__name__}: {e}")
        sys.exit(1)
