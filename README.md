# WePrepare progress tracker

One place for where every module stands: how far along it is, what is left, how long that should take, what else it touches, and which code is not yet on `main`.

**The sheet:** [WePrepare_Progress.xlsx](WePrepare_Progress.xlsx)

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

## Refreshing the GitHub part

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
