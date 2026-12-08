# GitHub branch PR report

From this directory, run with Python 3.10 or later:

```powershell
python -m pip install -r requirements.txt
python pr_report.py
```

Enter your classic GitHub PAT at the hidden prompt, then enter a GitHub.com or GitHub Enterprise Server HTTPS repository URL and two exact target branch names. For example, the app accepts `https://github-ct.int.automotive-wan.com/HBS-EPB/IntegrationStream`. Use a PAT issued by the same GitHub host with access to the repository. The app uses it in memory and sends read requests to that host's API. The timestamped Excel workbook is saved in your current directory.

The CLI fetches up to 25 PRs and their first 40 changed paths together. Large changes and renames use additional file requests, with up to four in flight. In an interactive terminal, a single progress line shows completed PRs and estimated fetch time remaining. The workbook-writing stage follows the fetch.

**Comparison** shows all-time closed and merged PR counts, merge rates, median files per PR, median hours from opening to closure, and file changes summed across PRs. Differences are branch B minus branch A. Merge-rate differences are percentage points. Blank rates and medians mean the branch has no closed PRs. The shared-path ranking highlights files that may need coordination and counts a path at most once per PR per branch.

**Branch A** and **Branch B** show their actual target names at the top. Each PR number links to GitHub. The Labels column contains the PR's labels and is included in the table filter, so use Excel's text filter to find PRs containing a label name. Use **Jump to paths** to see each file's PR number, change type and previous path for renames. Long descriptions continue in additional columns.

Closed history includes merged and unmerged PRs, including their proposed file changes. The comparison covers PR activity rather than the current branch-tip diff. GitHub returns at most 3,000 paths per PR. The workbook records both the reported total and the number of paths retrieved and flags incomplete inventories. [GitHub pull request API](https://docs.github.com/en/rest/pulls/pulls#list-pull-requests-files)
