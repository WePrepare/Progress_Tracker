# WePrepare progress tracker

One place for where every module stands: how far along it is, what is left, how long that should take, what else it touches, and which code is not yet on `main`.

**The live sheet is the shared Excel on OneDrive:** https://1drv.ms/x/c/9caa6bbea925818a/IQDn0Kdba3PaRqkch8XR6nh_AUG4q64YMeWLDDr0poJFbs0?e=w7R7aG

Edit it there. It refreshes itself from GitHub twice a day (see below), and each refresh also lands here as [WePrepare_Progress.xlsx](WePrepare_Progress.xlsx), so this repo keeps its history.

| Tab | What it holds |
|---|---|
| Module progress | One row per module (M01 to M24) plus Core, Shell and Deployment: % done, what is pending, estimated time to finish, possibly affected modules, code only on a laptop, pushed but not merged, who worked on it, and where the % comes from |
| Branches | Every branch on GitHub with commits `main` does not have: who, when, how far ahead, and its PR state |
| How to update | The rules for keeping the sheet true |

## Snapshot: 12 Dec 2026

- Average across M01 to M24: **about 75%**. 13 modules are at 90% or more, and 4 are under 50% (M12 Multimodal 0%, M19 Reports 5%, M16 Counselor 29%, M23 Immersiveness 40%).
- **44 branches on GitHub are not merged.** That count leaves out the `dec-10-ui` branches, which stay unmerged on purpose. The biggest gap is **GD Arena: its `main` holds only the first commit**, and all of the code is on branches about 70 commits ahead.
- M08 System Design Canvas and M17 Communication Coach use estimates until their owners recount. M18 Integrity is **57.5%** after the probe-collapse and automatic re-probe flow passed in the local Platform Shell browser. The integration commits are pending merge.
- "Code only on a laptop" is filled in for Ansh's machine. **Abhinav and Adithya: please fill in your own** (the yellow column). The commands are in the sheet's "How to update" tab.

## How it refreshes itself

A scheduled task on Ansh's laptop runs `scripts/refresh_sheet.py` at 09:00 and 21:00, or at the next chance if the laptop was off. It writes to the OneDrive copy of the sheet, and OneDrive uploads it. It changes only:

- **Pushed but not merged** (column G), worked out again from GitHub: every branch with commits `main` lacks, and its PR state. Rows are matched by the **Repo** column, so renaming a row is fine.
- **% done** and **Where the % comes from**, only when the completion figure in that module's TODO on GitHub changes. In other words, only when an owner recounts. Otherwise the % typed in the sheet stays.
- The **Branches** tab, which is all GitHub data.
- The "Last refreshed" line under the title.

Everything typed by people stays as it is: names, what is pending, estimates, affected modules, the laptop column and notes.

The refresh skips a run, and tries again next time, if:
- the file is locked;
- someone saves it while the refresh is running;
- someone adds threaded comments or drawings. The Python library would drop them, so use plain cell notes instead.

Its log is `scripts/_work/refresh.log` on that laptop.

To run it by hand: `python scripts/refresh_sheet.py "<path to the OneDrive copy>"`.

`build_xlsx.py` builds a fresh sheet from scratch and **would wipe the team's edits**. Use it only to start over.

## The scripts, one by one

Needs `gh` signed in to the WePrepare org, and Python with `openpyxl`.

```
cd scripts
python gather_remote.py remote.json        # TODO completion line, branches, open PRs per repo
python gather_prs.py                        # every PR and its state
python gather_branches.py                   # each branch against main
python gather_local.py "<your projects folder>" local.json   # what only your laptop has
python build_xlsx.py ../WePrepare_Progress.xlsx
```

The written columns (pending, estimates, affected modules) are kept in `build_xlsx.py`'s module table. Edit the table there, or edit the sheet directly and commit it.
