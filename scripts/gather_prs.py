"""Every PR (open, merged, closed) for each repo in remote.json -> prs.json."""
import json, subprocess

data = json.load(open("remote.json", encoding="utf-8"))
out = {}
for repo in data:
    r = subprocess.run(["gh", "pr", "list", "-R", f"WePrepare/{repo}", "--state", "all", "--json",
                        "number,state,headRefName,title,author,mergedAt", "--limit", "200"],
                       capture_output=True, text=True, encoding="utf-8")
    out[repo] = json.loads(r.stdout or "[]")
json.dump(out, open("prs.json", "w", encoding="utf-8"), indent=1)
print(sum(len(v) for v in out.values()), "PRs")
