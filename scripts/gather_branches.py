"""For every non-default branch: commits ahead of / behind the default branch, last commit date and author."""
import json, subprocess, sys

data = json.load(open("remote.json", encoding="utf-8"))


def gh(*args):
    r = subprocess.run(["gh", *args], capture_output=True, text=True, encoding="utf-8")
    return r.stdout if r.returncode == 0 else None


out = {}
for repo, info in data.items():
    base = info["default"] or "main"
    rows = []
    head = json.loads(gh("api", f"repos/WePrepare/{repo}/commits/{base}") or "{}")
    main_last = (head.get("commit") or {}).get("committer", {}).get("date")
    count = gh("api", f"repos/WePrepare/{repo}/commits?sha={base}&per_page=1", "-i") or ""
    for b in info["branches"]:
        if b == base:
            continue
        cmp = json.loads(gh("api", f"repos/WePrepare/{repo}/compare/{base}...{b}") or "{}")
        if not cmp:
            continue
        commits = cmp.get("commits") or []
        last = commits[-1]["commit"] if commits else None
        rows.append({"branch": b, "ahead": cmp.get("ahead_by"), "behind": cmp.get("behind_by"),
                     "files": len(cmp.get("files") or []),
                     "last": last["committer"]["date"][:10] if last else None,
                     "author": (last or {}).get("author", {}).get("name") if last else None})
    out[repo] = {"main_last": main_last, "branches": rows}
    unmerged = [r for r in rows if r["ahead"]]
    print(repo, "main", (main_last or "")[:10], "unmerged:", [(r["branch"], r["ahead"], r["author"], r["last"]) for r in unmerged], file=sys.stderr)

json.dump(out, open("branches.json", "w", encoding="utf-8"), indent=1)
