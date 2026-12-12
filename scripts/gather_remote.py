"""Gather per-repo facts from GitHub: TODO completion line (todo branch or default), open PRs, branches."""
import json, re, subprocess, base64, sys

REPOS = ["resume-ingestion", "jd-parser-coverage", "GitHub_Analyzer", "Memory", "Question_Intelligence",
         "Mock_Interview_Engine", "Live_Coding", "System_Design_Canvas", "AI_Research_Viva", "Aptitude_OA_Engine",
         "Voice_Engine", "Multimodal_Suite", "Evaluation_Engine", "GD_Arena", "Company_Guider", "Counselor",
         "Communication_Coach", "Integrity", "Reports_Dashboards", "Course_Viva", "Rovix", "Follow_Your_Goal",
         "Immersiveness", "Student_In_Depth_Analysis", "Platform_Core", "Platform_Shell", "Deployment_Analysis",
         "WePrepare_Webpage", "Job_portal", "Avatar_Lab", "Platform-Audit"]


def gh(*args):
    r = subprocess.run(["gh", *args], capture_output=True, text=True, encoding="utf-8")
    return r.stdout if r.returncode == 0 else None


out = {}
for repo in REPOS:
    full = f"WePrepare/{repo}"
    info = json.loads(gh("repo", "view", full, "--json", "defaultBranchRef,pushedAt") or "{}")
    default = (info.get("defaultBranchRef") or {}).get("name")
    branches = [b["name"] for b in json.loads(gh("api", f"repos/{full}/branches?per_page=100") or "[]")]
    prs = json.loads(gh("pr", "list", "-R", full, "--state", "open", "--json", "number,title,headRefName,author", "--limit", "100") or "[]")
    todo_line, todo_src = None, None
    for ref in ["todo", default, "main"]:
        if not ref or ref not in branches:
            continue
        tree = json.loads(gh("api", f"repos/{full}/git/trees/{ref}?recursive=1") or "{}")
        cands = [t["path"] for t in tree.get("tree", []) if re.search(r"TODO\.md$", t["path"]) and "node_modules" not in t["path"]]
        for path in cands:
            blob = json.loads(gh("api", f"repos/{full}/contents/{path}?ref={ref}") or "{}")
            if "content" not in blob:
                continue
            text = base64.b64decode(blob["content"]).decode("utf-8", "replace")
            m = re.search(r"\*\*Completion:[^\n]*", text)
            if m:
                todo_line, todo_src = m.group(0)[:400], f"{ref}:{path}"
                break
        if todo_line:
            break
    out[repo] = {"default": default, "pushedAt": info.get("pushedAt"), "branches": branches,
                 "open_prs": [{"n": p["number"], "title": p["title"], "head": p["headRefName"], "by": (p.get("author") or {}).get("login")} for p in prs],
                 "todo": todo_line, "todo_src": todo_src}
    print(repo, default, len(branches), "PRs", len(prs), "|", (todo_line or "-")[:120], file=sys.stderr)

json.dump(out, open(sys.argv[1], "w", encoding="utf-8"), indent=1)
