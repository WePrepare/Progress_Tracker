"""Build WePrepare_Progress.xlsx from the gathered GitHub facts plus the module notes below."""
import json, sys
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import DataBarRule

OUT = sys.argv[1]
branches = json.load(open("branches.json", encoding="utf-8"))
prs = json.load(open("prs.json", encoding="utf-8"))

AUTHORS = {"Ansh Bajpai": "Ansh", "AnshBajpai05": "Ansh", "Ansh Bajpai (AB05)": "Ansh", "abhinav": "Abhinav",
           "Abhinav Nair": "Abhinav", "GS ADITHYA KRISHNA": "Adithya", "ADI-KRISH": "Adithya", "dependabot[bot]": "dependabot"}

# (no, name, repo, pct or None, pct source, worked on by, pending, estimate, affected, laptop note)
M = [
 ("M01", "Resume Ingestion", "resume-ingestion", .92, "Audited: 17 of 20 FRs met, 3 partly", "Ansh",
  "FR-1.2 how long to keep the raw PDF (mechanism built, decision open) · FR-1.7 skill-to-concept mapping step 4 needs an embedding service · FR-1.9 claim scoring sub-terms simplified",
  "2–3 days", "M04 (claims feed the skill graph), M02 (tailoring), M06 (resume questions), M24"),
 ("M02", "JD Parser & Coverage", "jd-parser-coverage", .91, "Audited: 13 of 16 FRs met, 3 partly", "Ansh, Abhinav",
  "FR-2.1 upload formats partly · FR-2.3 alternative requirements (any-of groups) partly · FR-2.5 'grounded' vs 'testable' split partly",
  "2–3 days", "M06 (what to ask), M13 (coverage ledger), M15, M22"),
 ("M03", "GitHub Analyzer", "GitHub_Analyzer", .92, "Audited: 15 of 18 FRs met, 3 partly", "Ansh, Abhinav",
  "FR-3.1 GitHub OAuth (URL path works) · FR-3.2 'immutable storage' is local disk only · FR-3.9 model-written architecture summary deliberately not built",
  "2 days", "M06 (project questions), M09 (project round), M22 (Projects tab)"),
 ("M04", "Skill Graph & Memory", "Memory", .98, "Audited: 27 of 28 FRs met, 1 partly", "Ansh",
  "FR-4.10 hybrid retrieval score not built, and no embedder configured",
  "1–2 days (after choosing an embedder)", "Nearly all: M05, M06, M13, M16, M22, M24 read it"),
 ("M05", "Question Intelligence", "Question_Intelligence", .93, "Audited: 24 of 28 FRs met, 4 partly", "Ansh",
  "FR-5.8 IRT calibration, FR-5.17 nightly re-calibration, FR-5.18 item stats: all wait on outcomes being saved (kept in memory today) · FR-5.24 retraction waits on an M04 route",
  "3–4 days", "M06, M09, M13, M04"),
 ("M06", "Mock Interview Engine", "Mock_Interview_Engine", .92, "Audited: 22 of 26 FRs met, 4 partly", "Ansh, Adithya, Abhinav",
  "FR-6.10 voice mode partly · FR-6.11 switching modality waits on M11/M12 · FR-6.19 offline re-run · FR-6.22 voice latency (M11)",
  "3–5 days", "M11, M13, M04, M16, M24, M09 (viva runs on M06), M08 (system-design interview branch)"),
 ("M07", "Live Coding", "Live_Coding", .97, "Repo TODO: 17 of 18 FRs met, 1 partly", "Abhinav, Ansh",
  "FR-7.13 judge p99 for Java · three acceptance metrics need data: a 60-problem labelled set, field traces, a student survey",
  "2 days + data collection", "M06 (coding rounds), M10, M13, M22 (practice problems)"),
 ("M08", "System Design Canvas", "System_Design_Canvas", .50, "ESTIMATE, not counted: the TODO still says 0% from before the build. Owner to recount against the 15 FRs", "Adithya",
  "Recount against the spec · 30 problems all 'draft' (need a subject expert's review) · built as a standalone Node app: platform sign-in, shell route, M04/M13 hooks still to do · merge feat/system-design-interview (here and in M06)",
  "1–2 weeks", "M06, M13, M04, Platform_Shell"),
 ("M09", "AI Research Viva", "AI_Research_Viva", .74, "Repo TODO: recounted 12 Dec (11 met, 6 partly of 19)", "Ansh",
  "Viva returns 409 until a human approves real questions (AC-9.2) · M13 scoring of viva answers · remaining FRs per TODO",
  "~1 week (incl. question review)", "M06, M13, M05, M04, Platform_Shell (Today card), M21"),
 ("M10", "Aptitude & OA Engine", "Aptitude_OA_Engine", .92, "Branch aptitude-spec TODO (11 Dec): 16 of 19 met, 3 partly. main's TODO still says 0%", "Adithya, Ansh",
  "Partly: coding, spoken, company patterns · content inventory (spec §6.1) far from met, not in the % · aptitude-spec branch is not on main",
  "~1 week (mostly content)", "M15 (company patterns), M22, M24, M04"),
 ("M11", "Voice Engine", "Voice_Engine", .95, "Audited: 21 of 22 FRs met", "Ansh",
  "FR-11.20 the 1.2 s reply budget: p50 2.5 s on this laptop's CPU; needs a faster machine or GPU",
  "Waits on hardware", "M06, M09, M14, M16, M17"),
 ("M12", "Multimodal Suite", "Multimodal_Suite", 0.0, "Repo TODO: 0 of 18. Nothing built (repo untouched since 4 Oct)", "—",
  "Everything: all 18 FRs", "3–4 weeks", "M06 (FR-6.11), M13 (FR-13.21 degrades without it), M17, M18, M23"),
 ("M13", "Evaluation Engine", "Evaluation_Engine", 1.0, "Audited: 21 of 21 FRs met", "Ansh",
  "No FR open · 3 fix PRs to merge (idempotent scoring, erase-a-student, database path) · decision on parked outbox rows",
  "½ day (merges)", "Everything scored: M06, M09, M14, M04, M24"),
 ("M14", "GD Arena", "GD_Arena", .86, "Repo TODO (19 Oct): 17 of 21 met, 2 partly", "Abhinav, Adithya, Ansh",
  "main has only the first commit: all code is on branches (deployable / brand/weprepare-name, ~70 commits ahead) · FR-14.1 hybrid room · FR-14.2 formats · FR-14.8 speculative pre-generation · FR-14.21 latency (p95 4.5 s vs 0.8 s)",
  "1 day to merge; 1–2 weeks for the FRs", "M04, M11, M24, Platform_Shell"),
 ("M15", "Company Guider", "Company_Guider", 1.0, "Audited: 26 of 26 FRs met", "Ansh",
  "Runs on seeded + public drive data, not the placement cell's own · 3 PRs to merge (libraries, CI, database path)",
  "½ day + placement data", "M02, M06, M16, M22"),
 ("M16", "Counselor", "Counselor", .29, "Repo TODO (30 Oct): 3 of 19 met, 5 partly", "Ansh",
  "Not built: plateau/regression detection (FR-16.5), bottlenecks (16.6), cross-modal diagnosis (16.7), triage (16.10), the study plan proper, spaced repetition, readiness forecast",
  "2–3 weeks", "M04, M06, M13, M15, M22, M24, M21"),
 ("M17", "Communication Coach", "Communication_Coach", .60, "ESTIMATE, not counted: the TODO still says 0% from before the build. Owner to recount against the 17 FRs", "Adithya, Ansh",
  "Recount · merge feat/m17-spec (11 Dec: coaching items, rebuild, timeline chart, drills) · body-language parts wait on M12 · only 4 of 15 concepts are profiled (plan_in_depth/M17_TODO.md, open decision 4)",
  "~1 week", "M06, M11, M12, M24"),
 ("M18", "Integrity", "Integrity", .575, "8 met, 7 partly met of 20. FR-18.4 and FR-18.15 verified on local integration branches in the Platform Shell browser.", "Adithya / Abhinav (owner to confirm)",
  "7 partly met, 5 unstarted. Verify mode, indicator and focus lifecycle, then finish host signal wiring and retention.", "~2 weeks", "M06, M10, M11, M12, M13"),
 ("M19", "Reports & Dashboards", "Reports_Dashboards", .05, "Repo TODO: 0 of 21 met, 2 partly", "Abhinav",
  "Evidence Ledger built, but nothing writes to it and no report reads it · 19 FRs · overlaps M24: decide what stays here",
  "~3 weeks", "M13, M04, M24, Platform_Shell"),
 ("M20", "Course Viva", "Course_Viva", .95, "Audited: 19 of 21 FRs met, 2 partly", "Ansh",
  "FR-20.3 older regulation years (open decision 5) · FR-20.11 'my campus' needs a sign-in that carries a verified campus",
  "1–2 days after the decisions", "M04, M22, M24"),
 ("M21", "Rovix (guide & companion)", "Rovix", .85, "ESTIMATE: no FR count in the repo", "Ansh",
  "Count against the spec · erase-a-student PR open", "2–3 days", "Every page (tour words), M24 and M06 notifications"),
 ("M22", "Follow Your Goal", "Follow_Your_Goal", .90, "ESTIMATE: no FR count in the repo; everything merged 13 Nov, roadmap since", "Ansh, Abhinav",
  "Count against the spec · CI PR needs the WEPREPARE_READ_TOKEN secret · erase PR open · project-gap-what-to-learn branch not merged",
  "2–3 days", "M03, M04, M07, M15, M20, M06"),
 ("M23", "Immersiveness", "Immersiveness", .40, "Repo TODO: 3 of 25 done, 14 partly", "Ansh",
  "Logic only: nothing real feeds it yet (camera/gaze input) · 8 FRs not started, 14 partly", "2–3 weeks", "M06 (interview room), M12, M18"),
 ("M24", "Student In-Depth Analysis", "Student_In_Depth_Analysis", .86, "Audited: 26 of 33 FRs met, 5 partly, 2 not started", "Ansh",
  "5 FRs partly, 2 not started (per TODO)", "3–4 days", "Reads every module; notifies through M21"),
 ("Core", "Platform_Core (shared)", "Platform_Core", None, "Infrastructure, no FR %", "Ansh",
  "Time-zone-aware datetimes need a Core release · default DB path decision", "1–2 days", "Every module"),
 ("Shell", "Platform_Shell (the app)", "Platform_Shell", None, "Infrastructure, no FR %", "Ansh, Abhinav",
  "Many unmerged branches (see the Branches sheet): settings error loop, plain messages, delete-everywhere, contrast, production server · fan-out erase PR #35 to merge last",
  "2–3 days to review and merge", "Every module's screens"),
 ("Deploy", "Deployment_Analysis", "Deployment_Analysis", None, "Infrastructure, no FR %", "Abhinav, Ansh",
  "Production server not chosen · Alembic migrations · logs · CI gate branches unmerged", "~1 week", "Every module"),
]


def pr_for(repo, branch):
    hits = [p for p in prs.get(repo, []) if p["headRefName"] == branch]
    if not hits:
        return None
    for state in ("OPEN", "MERGED", "CLOSED"):
        for p in hits:
            if p["state"] == state:
                return p
    return hits[0]


def classify(repo, b):
    p = pr_for(repo, b["branch"])
    if b["branch"] == "dec-10-ui":
        return "kept unmerged on purpose (dec-10-ui rule)", True
    if p and p["state"] == "MERGED":
        return f"PR #{p['number']} merged; branch left over", False
    if p and p["state"] == "OPEN":
        return f"open PR #{p['number']}", True
    if p and p["state"] == "CLOSED":
        return f"PR #{p['number']} closed without merging", True
    return "no PR", True


branch_rows = []
for repo, info in branches.items():
    for b in info["branches"]:
        if not b["ahead"] or b["branch"] in ("todo", "ai-daily-data") or b["branch"].startswith("dependabot/"):
            continue
        status, counts = classify(repo, b)
        branch_rows.append([repo, b["branch"], AUTHORS.get(b["author"], b["author"]), b["last"], b["ahead"], b["behind"], status, counts])


def unmerged_summary(repo):
    rows = [r for r in branch_rows if r[0] == repo and r[7]]
    if not rows:
        return "Nothing: main has everything"
    parts = []
    for r in sorted(rows, key=lambda r: -r[4]):
        parts.append(f"{r[1]} ({r[2]}, {r[4]} commit{'s' if r[4] != 1 else ''}, {r[6]})")
    return f"{len(rows)} branch{'es' if len(rows) != 1 else ''}: " + "; ".join(parts)


LAPTOP = {
    "Memory": "Ansh's laptop: 2 uncommitted edits in the fix/keys-template worktree (dependencies.txt, required_keys.txt)",
    "Voice_Engine": "Ansh's laptop: 5 untracked research logs/results (not code)",
}

wb = Workbook()
ws = wb.active
ws.title = "Module progress"
F = "Arial"
thin = Side(style="thin", color="D0D0D0")
head_fill = PatternFill("solid", fgColor="1F3B5C")
fill_in = PatternFill("solid", fgColor="FFF4CC")

ws["A1"] = "WePrepare: module progress"
ws["A1"].font = Font(name=F, size=16, bold=True)
ws["A2"] = ("Snapshot 12 Dec 2026 from GitHub (WePrepare org: every branch, every PR) and Ansh's laptop. "
            "Yellow columns are for each owner to fill in from their own laptop. Estimates are one person, full time, rough.")
ws["A2"].font = Font(name=F, size=10, italic=True, color="555555")
ws.merge_cells("A2:J2")

headers = ["Module (number & name)", "% done", "What is pending", "Estimated time to finish", "Possibly affected modules",
           "Code only on a laptop (not pushed)", "Pushed but not merged", "Worked on by (from commits)", "Where the % comes from", "Repo"]
widths = [30, 9, 62, 18, 40, 40, 70, 22, 44, 24]
HR = 4
for i, (h, w) in enumerate(zip(headers, widths), 1):
    c = ws.cell(row=HR, column=i, value=h)
    c.font = Font(name=F, bold=True, color="FFFFFF", size=10)
    c.fill = head_fill
    c.alignment = Alignment(wrap_text=True, vertical="center")
    ws.column_dimensions[get_column_letter(i)].width = w
ws.row_dimensions[HR].height = 30

r = HR + 1
first = r
for no, name, repo, pct, src, who, pending, eta, affected in M:
    laptop = LAPTOP.get(repo, "None on Ansh's laptop") + " · Abhinav / Adithya: fill in"
    vals = [f"{no} {name}", pct, pending, eta, affected, laptop, unmerged_summary(repo), who, src, f"WePrepare/{repo}"]
    for i, v in enumerate(vals, 1):
        c = ws.cell(row=r, column=i, value=v)
        c.font = Font(name=F, size=10, color="0000FF" if i == 2 else "000000", italic=(i == 2 and "ESTIMATE" in src))
        c.alignment = Alignment(wrap_text=True, vertical="top")
        c.border = Border(bottom=thin)
    ws.cell(row=r, column=2).number_format = "0.0%" if no == "M18" else "0%"
    if pct is None:
        ws.cell(row=r, column=2, value="n/a")
    ws.cell(row=r, column=6).fill = fill_in
    r += 1
last = r - 1

ws.cell(row=r + 1, column=1, value="Average % over modules M01–M24").font = Font(name=F, bold=True, size=10)
avg = ws.cell(row=r + 1, column=2, value=f"=AVERAGE(B{first}:B{first + 23})")
avg.number_format = "0%"; avg.font = Font(name=F, bold=True, size=10)
ws.cell(row=r + 2, column=1, value="Modules at 90% or more").font = Font(name=F, size=10)
ws.cell(row=r + 2, column=2, value=f'=COUNTIF(B{first}:B{first + 23},">=0.9")').font = Font(name=F, size=10)
ws.cell(row=r + 3, column=1, value="Modules under 50%").font = Font(name=F, size=10)
ws.cell(row=r + 3, column=2, value=f'=COUNTIF(B{first}:B{first + 23},"<0.5")').font = Font(name=F, size=10)
ws.cell(row=r + 4, column=1, value="Branches not merged (excl. dec-10-ui)").font = Font(name=F, size=10)
ws.cell(row=r + 4, column=2, value="=COUNTIFS(Branches!H:H,\"Yes\",Branches!G:G,\"<>kept unmerged on purpose (dec-10-ui rule)\")").font = Font(name=F, size=10)
ws.cell(row=r + 1, column=3, value="Blue = the % figure; italic blue = an estimate the owner should replace with a count.").font = Font(name=F, size=9, italic=True, color="555555")

ws.conditional_formatting.add(f"B{first}:B{last}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="5B9BD5"))
ws.freeze_panes = ws.cell(row=HR + 1, column=2)
ws.auto_filter.ref = f"A{HR}:J{last}"

# Branches sheet
bs = wb.create_sheet("Branches")
bh = ["Repo", "Branch", "Last commit by", "Last commit", "Commits ahead of main", "Commits behind main", "Status", "Not merged?"]
for i, h in enumerate(bh, 1):
    c = bs.cell(row=1, column=i, value=h)
    c.font = Font(name=F, bold=True, color="FFFFFF", size=10); c.fill = head_fill
for j, w in enumerate([24, 38, 16, 13, 12, 12, 42, 12], 1):
    bs.column_dimensions[get_column_letter(j)].width = w
for k, row in enumerate(sorted(branch_rows, key=lambda x: (x[0], not x[7], -x[4])), 2):
    out = row[:7] + ["Yes" if row[7] else "No (already merged)"]
    for i, v in enumerate(out, 1):
        c = bs.cell(row=k, column=i, value=v); c.font = Font(name=F, size=10)
bs.freeze_panes = "A2"
bs.auto_filter.ref = f"A1:H{len(branch_rows) + 1}"

# How to update
hs = wb.create_sheet("How to update")
lines = [
    ("How to keep this sheet true", True),
    ("1. Each owner updates their own rows: % done, What is pending, Estimated time, and the yellow 'Code only on a laptop' column from their own machine.", False),
    ("2. On your laptop, in each repo, these two commands show what only you have:", False),
    ("     git status --short                      (changes not committed)", False),
    ("     git log --branches --not --remotes --oneline   (commits never pushed)", False),
    ("3. 'Pushed but not merged' comes from GitHub: every branch with commits main lacks, and its PR state. A squash-merged PR leaves its branch 'ahead'; those are marked 'merged; branch left over' and not counted.", False),
    ("4. % done = (FRs met + ½ × partly met) ÷ FRs in the spec, counted from each module's TODO. Where a TODO still says 0% from before the code was built, the % is an estimate, marked ESTIMATE in 'Where the % comes from'.", False),
    ("5. Example of a good row: 'M13 Evaluation Engine · 100% · No FR open; 3 fix PRs to merge · ½ day · M06, M09, M14, M04, M24 · None · 3 open PRs'.", False),
    ("Source: GitHub API over WePrepare/* on 12 Dec 2026; module TODO files (todo branch or main); Ansh's local clones.", False),
]
for k, (t, b) in enumerate(lines, 1):
    c = hs.cell(row=k, column=1, value=t); c.font = Font(name=F, size=11 if b else 10, bold=b)
hs.column_dimensions["A"].width = 150

wb.save(OUT)
print("rows", last - first + 1, "branches", len(branch_rows), "unmerged", sum(1 for x in branch_rows if x[7]))
