"""Per local repo folder: uncommitted files, commits not on any remote, local branches never pushed."""
import json, subprocess, sys
from pathlib import Path

ROOT = Path(sys.argv[1])
out = {}


def git(repo, *a):
    r = subprocess.run(["git", "-C", str(repo), *a], capture_output=True, text=True, encoding="utf-8", errors="replace")
    return r.stdout.strip() if r.returncode == 0 else ""


for d in sorted(ROOT.iterdir()):
    if not (d / ".git").exists():
        continue
    remote = git(d, "remote", "get-url", "origin")
    if "WePrepare" not in remote and "MNEMOS" not in remote:
        continue
    name = remote.rstrip("/").split("/")[-1].removesuffix(".git")
    status = [l for l in git(d, "status", "--porcelain").splitlines() if l]
    modified = [l for l in status if not l.startswith("??")]
    untracked = [l for l in status if l.startswith("??")]
    unpushed = git(d, "log", "--branches", "--not", "--remotes", "--oneline").splitlines()
    branches = git(d, "for-each-ref", "--format=%(refname:short)|%(upstream:short)|%(upstream:track)", "refs/heads").splitlines()
    never_pushed = [b.split("|")[0] for b in branches if b.split("|")[1] == ""]
    ahead = [b for b in branches if "ahead" in b]
    out.setdefault(name, []).append({"folder": d.name, "current": git(d, "branch", "--show-current"),
        "modified": len(modified), "untracked": len(untracked), "untracked_sample": [u[3:] for u in untracked[:6]],
        "unpushed_commits": len(unpushed), "unpushed_sample": unpushed[:5],
        "never_pushed_branches": never_pushed, "ahead": ahead})
    print(name, d.name, "mod", len(modified), "untr", len(untracked), "unpushed", len(unpushed), "local-only", never_pushed, file=sys.stderr)

json.dump(out, open(sys.argv[2], "w", encoding="utf-8"), indent=1)
