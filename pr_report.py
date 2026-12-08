"""Interactive GitHub closed-pull-request comparison. Requires Python 3.10+."""
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from getpass import getpass
import json
import os
from pathlib import Path
import re
from statistics import median
import sys
from tempfile import NamedTemporaryFile
from time import monotonic, sleep
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode, urlsplit
from urllib.request import build_opener, HTTPRedirectHandler, Request

import xlsxwriter


class NoRedirect(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None  # Never forward the token to a redirect target.


def repository(value):
    value = value.strip()
    if value.startswith("git@github.com:"):
        value = "https://github.com/" + value.removeprefix("git@github.com:")
    parsed = urlsplit(value)
    parts = parsed.path.strip("/").removesuffix(".git").split("/")
    if (parsed.scheme != "https" or not parsed.hostname or parsed.username or parsed.password
            or parsed.port or parsed.query or parsed.fragment or len(parts) != 2
            or any(not re.fullmatch(r"[\w.-]+", part, re.ASCII) or part in {".", ".."} for part in parts)):
        raise ValueError("Enter an HTTPS GitHub repository URL such as https://host/owner/repo.")
    return parsed.hostname.lower(), "/".join(parts)


class GitHub:
    def __init__(self, host, repo, token):
        if host == "github.com":
            self.root = f"https://api.github.com/repos/{repo}/"
            self.graphql = "https://api.github.com/graphql"
        else:
            self.root = f"https://{host}/api/v3/repos/{repo}/"
            self.graphql = f"https://{host}/api/graphql"
        self.headers = {"Authorization": f"Bearer {token}", "User-Agent": "branch-pr-report",
                        "Accept": "application/vnd.github+json"}
        self.http = build_opener(NoRedirect())

    def get(self, path, **params):
        url = self.root + path + ("?" + urlencode(params) if params else "")
        return self.request(Request(url, headers=self.headers), path)

    def batch(self, repo, branch, cursor=None):
        owner, name = repo.split("/")
        variables = dict(owner=owner, name=name, branch=branch, ref="refs/heads/"+branch, cursor=cursor)
        payload = json.dumps({"query": PR_QUERY, "variables": variables}).encode()
        request = Request(self.graphql, data=payload,
                          headers={**self.headers, "Content-Type": "application/json"})
        data, _ = self.request(request, "GraphQL")
        if data.get("errors"):
            raise ValueError("GitHub: " + data["errors"][0]["message"])
        result = data["data"]["repository"]
        if not result or not result["ref"] or result["ref"]["name"] != branch:
            raise ValueError(f"Check repository access and the exact branch name: {branch}")
        return result["pullRequests"]

    def request(self, request, path):
        for attempt in range(3):
            try:
                with self.http.open(request, timeout=45) as response:
                    return json.load(response), 'rel="next"' in response.headers.get("Link", "")
            except HTTPError as error:
                if error.code in {502, 503, 504} and attempt < 2:
                    sleep(2 ** attempt)
                    continue
                if error.headers.get("X-RateLimit-Remaining") == "0":
                    reset = error.headers.get("X-RateLimit-Reset", "")
                    when = datetime.fromtimestamp(int(reset), timezone.utc).isoformat() if reset.isdigit() else "the next reset"
                    reason = f"API rate limit reached. Retry after {when}."
                else:
                    reason = {401: "Check the PAT and its expiry.", 403: "Check repository permissions, SSO authorization and rate limits.",
                              404: "Check repository access and the exact branch spelling.",
                              301: "Use the current repository or branch name."}.get(error.code, error.reason)
                raise ValueError(f"GitHub HTTP {error.code} for {path}. {reason}") from None

    def pages(self, path, **params):
        page = 1
        while True:
            batch, more = self.get(path, page=page, per_page=100, **params)
            yield from batch
            if not more:
                return
            page += 1


PR_QUERY = """
query($owner:String!, $name:String!, $ref:String!, $branch:String!, $cursor:String) {
  repository(owner:$owner, name:$name) {
    ref(qualifiedName:$ref) { name }
    pullRequests(baseRefName:$branch, states:[MERGED,CLOSED], first:25, after:$cursor,
                 orderBy:{field:CREATED_AT,direction:ASC}) {
      totalCount pageInfo { hasNextPage endCursor }
      nodes {
        number title body created_at:createdAt closed_at:closedAt merged_at:mergedAt
        changed_files:changedFiles files(first:40) { nodes { path changeType } }
        labels(first:100) { nodes { name } pageInfo { hasNextPage } }
      }
    }
  }
}
"""


def full_paths(api, number):
    return [(f["filename"], f["status"], f.get("previous_filename", ""))
            for f in api.pages(f"pulls/{number}/files")]


def collect(api, repo, branches):
    started = monotonic()
    print("Checking branches and counting closed PRs...", flush=True)
    groups = [[], []]
    seen = [set(), set()]
    done = 0
    last_update = 0
    interactive = sys.stdout.isatty()
    with ThreadPoolExecutor(max_workers=4) as pool:
        first = [pool.submit(api.batch, repo, branch) for branch in branches]
        pages = [future.result() for future in first]
        total = sum(page["totalCount"] for page in pages)
        print(f"Fetching {total} closed PRs and their files...", flush=True)

        def progress():
            nonlocal last_update
            now = monotonic()
            if not interactive or (now - last_update < 0.35 and done < total):
                return
            seconds = round((now-started) * max(0, total-done) / done)
            eta = f"{seconds//60}m {seconds%60:02d}s"
            print(f"\rFetched {done}/{total} PRs | Fetch ETA {eta}      ", end="", flush=True)
            last_update = now

        try:
            for index, branch in enumerate(branches):
                page = pages[index]
                while True:
                    pending = {}
                    for pr in page["nodes"]:
                        number = pr["number"]
                        if number in seen[index]:
                            continue
                        seen[index].add(number)
                        connection = pr.pop("files")
                        label_connection = pr.pop("labels")
                        if label_connection["pageInfo"]["hasNextPage"]:
                            pr["label_names"] = [label["name"] for label in api.pages(f"issues/{number}/labels")]
                        else:
                            pr["label_names"] = [label["name"] for label in label_connection["nodes"]]
                        files = connection["nodes"] if connection else []
                        # REST supplies previous paths for renames and copies.
                        if len(files) != pr["changed_files"] or any(
                                f["changeType"] in {"RENAMED", "COPIED"} for f in files):
                            pending[pool.submit(full_paths, api, number)] = pr
                        else:
                            paths = [(f["path"], "removed" if f["changeType"] == "DELETED"
                                      else f["changeType"].lower(), "") for f in files]
                            groups[index].append((pr, paths))
                            done += 1
                    if done:
                        progress()
                    for future in as_completed(pending):
                        groups[index].append((pending[future], future.result()))
                        done += 1
                        progress()
                    if not page["pageInfo"]["hasNextPage"]:
                        break
                    page = api.batch(repo, branch, page["pageInfo"]["endCursor"])
                groups[index].sort(key=lambda entry: entry[0]["closed_at"], reverse=True)
        finally:
            if interactive and done:
                print()
    return groups


def instant(value):
    return datetime.fromisoformat(value.replace("Z", "+00:00"))


def close_hours(pr):
    return (instant(pr["closed_at"]) - instant(pr["created_at"])).total_seconds() / 3600


def report(path, host, repo, branches, groups):
    with xlsxwriter.Workbook(path, {"strings_to_formulas": False, "strings_to_urls": False}) as book:
        title = book.add_format({"bold": True, "font_size": 14, "font_color": "#173A4E"})
        header = book.add_format({"bold": True, "bg_color": "#244A5B", "font_color": "white"})
        wrap = book.add_format({"text_wrap": True, "valign": "top"})
        decimal = book.add_format({"num_format": "0.0"})
        percent = book.add_format({"num_format": "0.0%"})
        summary = book.add_worksheet("Comparison")
        summary.set_column("A:A", 52)
        summary.set_column("B:D", 23)
        summary.set_column("E:E", 81)
        summary.write("A2", "Closed pull request comparison", title)
        summary.write("A3", f"{repo}  |  All available closed PRs by target branch  |  {datetime.now(timezone.utc):%Y-%m-%d %H:%M UTC}")
        summary.write_row("A5", ["Measure", *branches, "B minus A", "How to use the comparison"], header)
        summary.freeze_panes(5, 1)
        tips = [
            ("Closed PRs", "Check sample sizes before interpreting differences in rates or medians."),
            ("Merged PRs", "Count changes accepted into each target branch."),
            ("Closed without merge", "Filter these PRs on the branch sheet to investigate abandoned work."),
            ("Merge rate", "Merged / closed. The difference is in percentage points."),
            ("Median files per PR", "Compare typical review scope across branches."),
            ("Median hours to close", "Compare elapsed time from opening to closure, including draft and idle time."),
            ("File changes across PRs", "Each changed path counts once per PR, including unmerged work."),
            ("PRs missing some file paths", "Counts use GitHub totals. Path rankings below use the returned names only.")
        ]
        for row, (label, tip) in enumerate(tips, 5):
            summary.write(row, 0, label)
            summary.write(row, 4, tip)
        all_counts = []
        for index, (branch, pulls) in enumerate(zip(branches, groups)):
            tab = "Branch " + "AB"[index]
            sheet = book.add_worksheet(tab)
            sheet.write("A2", branch, title)
            sheet.write("A3", f"{repo}  |  Closed PRs by date  |  Match PR numbers in column K for individual paths")
            sheet.freeze_panes(5, 1)
            for col, width in [("A:A", 12), ("B:B", 44), ("C:C", 64), ("D:D", 20), ("E:F", 17),
                               ("G:H", 24), ("I:I", 17), ("J:J", 40), ("K:K", 12), ("L:L", 70),
                               ("M:M", 15), ("N:N", 60)]:
                sheet.set_column(col, width)
            sheet.write_row("A5", ["PR number", "Title", "Description", "Outcome", "Files changed", "Paths returned",
                                    "Opened (UTC)", "Closed (UTC)", "Hours to close", "Labels"], header)
            sheet.write_row("K5", ["File PR no.", "Changed path", "Change", "Previous path"], header)
            freq = Counter()
            # Keep file rows below the filterable PR rows so filtering one PR
            # cannot hide unrelated entries in the file inventory.
            file_row = 5 + len(pulls) + 1
            sheet.write_url("K4", f"internal:'{tab}'!K{file_row+1}", string="Jump to paths")
            for row, (pr, files) in enumerate(pulls, 5):
                if row >= 1048576 or file_row + len(files) > 1048576:
                    raise ValueError(f"{branch} exceeds the Excel worksheet row limit.")
                if row < 65530:
                    sheet.write_url(row, 0, f"https://{host}/{repo}/pull/{pr['number']}", string=f"#{pr['number']}")
                else:
                    sheet.write_number(row, 0, pr["number"])
                body = pr["body"] or ""
                sheet.write(row, 1, pr["title"], wrap)
                sheet.write(row, 2, body[:16000], wrap)
                for part, start in enumerate(range(16000, len(body), 16000)):
                    col = 14 + part
                    sheet.set_column(col, col, 64)
                    sheet.write(4, col, f"Description (part {part+2})", header)
                    sheet.write(row, col, body[start:start+16000], wrap)
                sheet.set_row(row, 44)
                sheet.write_row(row, 3, ["Merged" if pr["merged_at"] else "Closed unmerged", pr["changed_files"],
                                         len(files), pr["created_at"], pr["closed_at"]])
                sheet.write_number(row, 8, close_hours(pr), decimal)
                sheet.write(row, 9, ", ".join(pr["label_names"]), wrap)
                for filename, status, previous in files:
                    sheet.write_row(file_row, 10, [pr["number"], filename, status, previous])
                    file_row += 1
                freq.update(set(f[0] for f in files))
            sheet.autofilter(4, 0, max(5, len(pulls)+4), 9)
            all_counts.append(freq)
            end = max(6, 5 + len(pulls))
            def cells(col):
                return f"'{tab}'!{col}6:{col}{end}"
            n = len(pulls)
            merged = sum(bool(pr["merged_at"]) for pr, _ in pulls)
            sizes = [pr["changed_files"] for pr, _ in pulls]
            c = "BC"[index]
            metrics = [
                (f"COUNTA({cells('A')})", n), (f'COUNTIF({cells("D")},"Merged")', merged),
                (f"{c}6-{c}7", n-merged),
                (f'IF({c}6=0,"",{c}7/{c}6)', merged/n if n else ""),
                (f'IF({c}6=0,"",MEDIAN({cells("E")}))', median(sizes) if n else ""),
                (f'IF({c}6=0,"",MEDIAN({cells("I")}))', median(close_hours(pr) for pr, _ in pulls) if n else ""),
                (f"SUM({cells('E')})", sum(sizes)),
                (f"SUMPRODUCT(--({cells('E')}>{cells('F')}))", sum(pr["changed_files"] > len(files) for pr, files in pulls))
            ]
            if index == 0:
                baseline = [v for _, v in metrics]
            for row, (formula, value) in enumerate(metrics, 5):
                fmt = percent if row == 8 else decimal if row in (9, 10) else None
                summary.write_formula(row, index+1, "="+formula, fmt, value)
                if index:
                    r = row + 1
                    factor = 100 if row == 8 else 1
                    delta = "" if "" in (value, baseline[row-5]) else (value-baseline[row-5])*factor
                    summary.write_formula(row, 3, f'=IF(COUNT(B{r}:C{r})=2,(C{r}-B{r})*{factor},"")',
                                          decimal if row in (8, 9, 10) else None, delta)
        a, b = all_counts
        summary.write("A16", "Shared files to review", title)
        summary.write("A17", "Top 20 shared paths by combined PR count. Check frequently touched files when coordinating changes.")
        summary.write_row("A19", ["Changed path", *branches, "B minus A", "Combined PR count"], header)
        paths = sorted(a.keys() & b.keys(), key=lambda p: (-(a[p]+b[p]), p))
        if not paths:
            summary.write("A20", "No shared paths among the returned files.")
        for row, p in enumerate(paths[:20], 19):
            summary.write_row(row, 0, [p, a[p], b[p], b[p]-a[p], a[p]+b[p]])


def main():
    token = getpass("GitHub classic PAT (hidden): ").strip()
    if not token:
        raise ValueError("A token is required.")
    host, repo = repository(input("GitHub repository URL: "))
    branches = [input(f"Target branch {label}: ").strip() for label in "AB"]
    if not all(branches) or branches[0] == branches[1]:
        raise ValueError("Enter two different, nonempty target branch names.")
    api = GitHub(host, repo, token)
    groups = collect(api, repo, branches)
    print("Writing Excel workbook...", flush=True)
    output = Path.cwd() / f"PR-comparison-{datetime.now():%Y%m%d-%H%M%S-%f}.xlsx"
    with NamedTemporaryFile(dir=output.parent, suffix=".xlsx", delete=False) as temp:
        staging = Path(temp.name)
    try:
        report(staging, host, repo, branches, groups)
        os.replace(staging, output)
    finally:
        staging.unlink(missing_ok=True)
    for branch, pulls in zip(branches, groups):
        print(f"{branch}: {len(pulls)} closed PRs")
        incomplete = sum(len(files) != pr["changed_files"] for pr, files in pulls)
        if incomplete:
            print(f"  Partial file lists for {incomplete} PR(s). See Paths returned in the workbook.")
    print(f"Saved {output}")


if __name__ == "__main__":
    try:
        main()
    except (ValueError, OSError, URLError, EOFError, xlsxwriter.exceptions.XlsxWriterException) as error:
        sys.exit(f"Report failed: {error}")
    except KeyboardInterrupt:
        sys.exit("Cancelled.")
