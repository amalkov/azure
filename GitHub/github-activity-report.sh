#!/usr/bin/env bash
# ==============================================================================
# GitHub Repository Activity Comparison Report (MS Excel .xlsx)
# ==============================================================================
# Uses the authenticated GitHub CLI (`gh api graphql`) and Python (`openpyxl`)
# to generate a multi-sheet MS Excel (.xlsx) workbook comparing repository
# activity month-by-month (Jan-Dec) with Full-Year and YTD summaries across
# two calendar years.
#
# READ-ONLY GUARANTEE:
#   Only executes read-only `gh api graphql` queries. No repository settings,
#   branches, tags, issues, or pull requests are ever created or modified.
# ==============================================================================

set -euo pipefail

REPO=""
YEAR="$(date -u +%Y)"
COMPARE_YEAR="$((YEAR - 1))"
BRANCH=""
OUTPUT_DIR="Output"
INCLUDE_MERGE_LINES="false"

usage() {
  cat <<'EOF'
Usage:
  ./GitHub/github-activity-report.sh [OPTIONS] [REPO]

Options:
  -r, --repo <url|owner/repo>   Target GitHub repository URL or owner/repo slug
  -y, --year <YYYY>             Primary (target) year (default: current UTC year)
  -c, --compare-year <YYYY>     Baseline (previous) year (default: YEAR - 1)
  -b, --branch <name>           Branch to analyze commits on (default: repo default branch)
  -o, --output-dir <dir>        Output directory for .xlsx report (default: Output)
      --include-merge-lines     Include line additions/deletions from merge commits
  -h, --help                    Show this help message

Examples:
  ./GitHub/github-activity-report.sh "https://github.com/alternativesoft/web"
  ./GitHub/github-activity-report.sh -r "https://github.com/alternativesoft/web" -c 2025 -y 2026
  ./GitHub/github-activity-report.sh --repo "alternativesoft/web" --branch "main" --output-dir "Output"
EOF
}

while [[ $# -gt 0 ]]; do
  case "$1" in
    -r|--repo)
      REPO="${2:-}"
      shift 2
      ;;
    -y|--year)
      YEAR="${2:-}"
      shift 2
      ;;
    -c|--compare-year)
      COMPARE_YEAR="${2:-}"
      shift 2
      ;;
    -b|--branch)
      BRANCH="${2:-}"
      shift 2
      ;;
    -o|--output-dir)
      OUTPUT_DIR="${2:-}"
      shift 2
      ;;
    --include-merge-lines)
      INCLUDE_MERGE_LINES="true"
      shift
      ;;
    -h|--help)
      usage
      exit 0
      ;;
    -*)
      echo "Error: Unknown option '$1'" >&2
      usage >&2
      exit 1
      ;;
    *)
      if [[ -z "$REPO" ]]; then
        REPO="$1"
        shift
      else
        echo "Error: Unexpected positional argument '$1'" >&2
        usage >&2
        exit 1
      fi
      ;;
  esac
done

# ------------------------------------------------------------------------------
# 1. Verify Prerequisites
# ------------------------------------------------------------------------------
if ! command -v gh >/dev/null 2>&1; then
  echo "Error: GitHub CLI ('gh') is not installed. Install from https://cli.github.com/ and run 'gh auth login'." >&2
  exit 1
fi

if ! gh auth status >/dev/null 2>&1; then
  echo "Error: GitHub CLI is not authenticated. Run 'gh auth login' first." >&2
  exit 1
fi

if ! command -v python3 >/dev/null 2>&1; then
  echo "Error: 'python3' is required but not found in PATH." >&2
  exit 1
fi

if [[ -z "$REPO" ]]; then
  read -r -p "Enter GitHub repository URL or owner/repo (e.g. https://github.com/alternativesoft/web): " REPO
fi

if [[ -z "$REPO" ]]; then
  echo "Error: Repository is required." >&2
  exit 1
fi

if ! [[ "$YEAR" =~ ^[0-9]{4}$ ]] || ! [[ "$COMPARE_YEAR" =~ ^[0-9]{4}$ ]]; then
  echo "Error: --year and --compare-year must be 4-digit years." >&2
  exit 1
fi

# Ensure openpyxl is available (auto-provision isolated venv in ~/.cache/a-tools/venv if needed)
PYTHON_BIN="python3"
if ! python3 -c "import openpyxl" >/dev/null 2>&1; then
  VENV_DIR="${HOME}/.cache/a-tools/venv"
  if [[ ! -x "${VENV_DIR}/bin/python" ]] || ! "${VENV_DIR}/bin/python" -c "import openpyxl" >/dev/null 2>&1; then
    echo "Setting up openpyxl in ${VENV_DIR}..."
    mkdir -p "$(dirname "$VENV_DIR")"
    python3 -m venv "$VENV_DIR"
    "${VENV_DIR}/bin/pip" install --quiet --upgrade pip
    "${VENV_DIR}/bin/pip" install --quiet openpyxl
  fi
  PYTHON_BIN="${VENV_DIR}/bin/python"
fi

# ------------------------------------------------------------------------------
# 2. Run Data Collection & Excel Report Builder
# ------------------------------------------------------------------------------
exec "$PYTHON_BIN" - "$REPO" "$COMPARE_YEAR" "$YEAR" "$BRANCH" "$OUTPUT_DIR" "$INCLUDE_MERGE_LINES" <<'PYEOF'
import datetime
import json
import os
import re
import statistics
import subprocess
import sys
import time
from collections import defaultdict

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

repo_input = sys.argv[1].strip()
compare_year = int(sys.argv[2])
target_year = int(sys.argv[3])
branch_arg = sys.argv[4].strip()
output_dir = sys.argv[5].strip() or "Output"
include_merge_lines = sys.argv[6].strip().lower() == "true"

MONTH_NAMES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def resolve_repo_slug(raw: str) -> tuple[str, str]:
    m = re.match(r"^git@[^:]+:([^/]+)/([^/]+?)(?:\.git)?/?$", raw)
    if m:
        return m.group(1), m.group(2)
    m = re.match(r"^https?://[^/]+/([^/]+)/([^/]+?)(?:\.git)?(?:/.*)?$", raw)
    if m:
        return m.group(1), m.group(2)
    m = re.match(r"^([^/\s]+)/([^/\s]+?)(?:\.git)?/?$", raw)
    if m:
        return m.group(1), m.group(2)
    raise SystemExit(f"Error: Could not parse repository '{raw}'. Expected 'https://github.com/owner/repo' or 'owner/repo'.")


def invoke_graphql(query: str, variables: dict) -> dict:
    cmd = ["gh", "api", "graphql", "-f", f"query={query}"]
    for k, v in variables.items():
        if v is None:
            continue
        if isinstance(v, int):
            cmd.extend(["-F", f"{k}={v}"])
        else:
            cmd.extend(["-f", f"{k}={v}"])

    max_attempts = 3
    for attempt in range(1, max_attempts + 1):
        proc = subprocess.run(cmd, capture_output=True, text=True)
        if proc.returncode == 0 and proc.stdout.strip():
            try:
                payload = json.loads(proc.stdout)
                if payload.get("errors"):
                    msgs = "; ".join(e.get("message", str(e)) for e in payload["errors"])
                    raise RuntimeError(f"GraphQL error: {msgs}")
                return payload["data"]
            except Exception as exc:
                if attempt == max_attempts:
                    raise RuntimeError(f"Failed to parse GraphQL response: {exc}\n{proc.stdout[:500]}") from exc
        else:
            if attempt == max_attempts:
                raise RuntimeError(f"gh api graphql failed (exit {proc.returncode}): {proc.stderr.strip() or proc.stdout.strip()}")
        delay = 2 ** attempt
        print(f"  [Retry {attempt}/{max_attempts}] Transient error, waiting {delay}s...", flush=True)
        time.sleep(delay)
    return {}


def parse_utc(value: str | None) -> datetime.datetime | None:
    if not value:
        return None
    s = value.strip()
    if s.endswith("Z"):
        s = s[:-1] + "+00:00"
    dt = datetime.datetime.fromisoformat(s)
    if dt.tzinfo is None:
        return dt.replace(tzinfo=datetime.timezone.utc)
    return dt.astimezone(datetime.timezone.utc)


def author_key(author_obj: dict | None) -> str:
    if not author_obj:
        return "unknown"
    user = author_obj.get("user")
    if user and user.get("login"):
        return user["login"].lower()
    if author_obj.get("email"):
        return author_obj["email"].lower()
    if author_obj.get("name"):
        return author_obj["name"].lower()
    return "unknown"


owner, repo_name = resolve_repo_slug(repo_input)
years_to_query = sorted({compare_year, target_year})
min_year = min(years_to_query)
buffer_start = datetime.datetime(min_year - 1, 11, 1, 0, 0, 0, tzinfo=datetime.timezone.utc)

print("\n=== GitHub Repository Activity Report ===", flush=True)
print(f"Repository : {owner}/{repo_name}", flush=True)
print(f"Comparison : {compare_year} (baseline) vs {target_year} (target)", flush=True)

REPO_META_QUERY = """
query($owner: String!, $name: String!) {
  repository(owner: $owner, name: $name) {
    nameWithOwner
    url
    isPrivate
    createdAt
    pushedAt
    stargazerCount
    forkCount
    diskUsage
    defaultBranchRef { name }
  }
}
"""
meta = invoke_graphql(REPO_META_QUERY, {"owner": owner, "name": repo_name}).get("repository")
if not meta:
    raise SystemExit(f"Error: Repository '{owner}/{repo_name}' not found or inaccessible.")

target_branch = branch_arg or (meta.get("defaultBranchRef") or {}).get("name")
if not target_branch:
    raise SystemExit(f"Error: Could not determine default branch for '{owner}/{repo_name}'.")
qualified_branch = target_branch if target_branch.startswith("refs/") else f"refs/heads/{target_branch}"
visibility = "Private" if meta.get("isPrivate") else "Public"
print(f"Branch     : {target_branch} ({visibility})", flush=True)

now_utc = datetime.datetime.now(datetime.timezone.utc)
use_ytd = (target_year == now_utc.year) and not (now_utc.month == 12 and now_utc.day == 31)
ytd_month, ytd_day = now_utc.month, now_utc.day
ytd_label = f"Jan 1 - {now_utc.strftime('%b')} {now_utc.day}" if use_ytd else ""
if use_ytd:
    print(f"YTD Cutoff : {ytd_label} (apples-to-apples comparison)", flush=True)

# ------------------------------------------------------------------------------
# Collect Commits
# ------------------------------------------------------------------------------
COMMIT_QUERY = """
query($owner: String!, $name: String!, $branch: String!, $since: GitTimestamp!, $until: GitTimestamp!, $cursor: String) {
  repository(owner: $owner, name: $name) {
    ref(qualifiedName: $branch) {
      target {
        ... on Commit {
          history(first: 100, since: $since, until: $until, after: $cursor) {
            totalCount
            pageInfo { hasNextPage endCursor }
            nodes {
              oid
              committedDate
              additions
              deletions
              changedFilesIfAvailable
              parents(first: 2) { totalCount }
              author { name email user { login } }
            }
          }
        }
      }
    }
  }
}
"""

all_commits = []
for y in years_to_query:
    since_str = f"{y:04d}-01-01T00:00:00Z"
    until_str = f"{y:04d}-12-31T23:59:59Z"
    cursor = None
    page = 0
    fetched = 0
    print(f"\nFetching commits for {y} on '{target_branch}'...", flush=True)
    while True:
        page += 1
        data = invoke_graphql(
            COMMIT_QUERY,
            {"owner": owner, "name": repo_name, "branch": qualified_branch, "since": since_str, "until": until_str, "cursor": cursor},
        )
        ref_node = (data.get("repository") or {}).get("ref")
        if not ref_node or not ref_node.get("target") or not ref_node["target"].get("history"):
            print(f"  Warning: No commit history found for '{target_branch}' in {y}.", flush=True)
            break
        hist = ref_node["target"]["history"]
        for n in hist["nodes"]:
            dt = parse_utc(n.get("committedDate"))
            if not dt or dt.year != y:
                continue
            p_count = (n.get("parents") or {}).get("totalCount", 1)
            all_commits.append({
                "dt": dt,
                "year": dt.year,
                "month": dt.month,
                "day": dt.day,
                "date_key": dt.strftime("%Y-%m-%d"),
                "author": author_key(n.get("author")),
                "is_merge": p_count > 1,
                "additions": int(n.get("additions") or 0),
                "deletions": int(n.get("deletions") or 0),
                "files": int(n.get("changedFilesIfAvailable") or 0),
            })
            fetched += 1
        print(f"  Page {page}: {fetched}/{hist.get('totalCount', fetched)} commits", flush=True)
        pi = hist["pageInfo"]
        if not pi["hasNextPage"] or not pi["endCursor"]:
            break
        cursor = pi["endCursor"]

# ------------------------------------------------------------------------------
# Collect GitHub Releases
# ------------------------------------------------------------------------------
RELEASES_QUERY = """
query($owner: String!, $name: String!, $cursor: String) {
  repository(owner: $owner, name: $name) {
    releases(first: 100, orderBy: {field: CREATED_AT, direction: DESC}, after: $cursor) {
      pageInfo { hasNextPage endCursor }
      nodes { tagName name createdAt publishedAt isDraft isPrerelease }
    }
  }
}
"""
all_releases = []
cursor = None
print("\nFetching GitHub Releases...", flush=True)
while True:
    data = invoke_graphql(RELEASES_QUERY, {"owner": owner, "name": repo_name, "cursor": cursor})
    conn = data["repository"]["releases"]
    stop = False
    for r in conn["nodes"]:
        if r.get("isDraft"):
            continue
        dt = parse_utc(r.get("publishedAt") or r.get("createdAt"))
        if not dt:
            continue
        if dt < buffer_start:
            stop = True
            continue
        if dt.year in years_to_query:
            all_releases.append({
                "dt": dt,
                "year": dt.year,
                "month": dt.month,
                "day": dt.day,
                "name": f"{r.get('tagName')} - {r.get('name')}" if r.get("name") else (r.get("tagName") or ""),
            })
    pi = conn["pageInfo"]
    if stop or not pi["hasNextPage"] or not pi["endCursor"]:
        break
    cursor = pi["endCursor"]
print(f"  Found {len(all_releases)} GitHub Releases in target years.", flush=True)

# ------------------------------------------------------------------------------
# Collect Git Tags
# ------------------------------------------------------------------------------
TAGS_QUERY = """
query($owner: String!, $name: String!, $cursor: String) {
  repository(owner: $owner, name: $name) {
    refs(refPrefix: "refs/tags/", first: 100, orderBy: {field: TAG_COMMIT_DATE, direction: DESC}, after: $cursor) {
      pageInfo { hasNextPage endCursor }
      nodes {
        name
        target {
          ... on Commit { committedDate }
          ... on Tag {
            tagger { date }
            target { ... on Commit { committedDate } }
          }
        }
      }
    }
  }
}
"""
all_tags = []
cursor = None
print("Fetching Git Tags...", flush=True)
while True:
    data = invoke_graphql(TAGS_QUERY, {"owner": owner, "name": repo_name, "cursor": cursor})
    conn = data["repository"]["refs"]
    stop = False
    for t in conn["nodes"]:
        tgt = t.get("target") or {}
        raw_dt = (tgt.get("tagger") or {}).get("date") or (tgt.get("target") or {}).get("committedDate") or tgt.get("committedDate")
        dt = parse_utc(raw_dt)
        if not dt:
            continue
        if dt < buffer_start:
            stop = True
            continue
        if dt.year in years_to_query:
            all_tags.append({"dt": dt, "year": dt.year, "month": dt.month, "day": dt.day, "name": t.get("name", "")})
    pi = conn["pageInfo"]
    if stop or not pi["hasNextPage"] or not pi["endCursor"]:
        break
    cursor = pi["endCursor"]
print(f"  Found {len(all_tags)} Git Tags in target years.", flush=True)

# ------------------------------------------------------------------------------
# Collect Pull Requests
# ------------------------------------------------------------------------------
PR_QUERY = """
query($owner: String!, $name: String!, $cursor: String) {
  repository(owner: $owner, name: $name) {
    pullRequests(first: 100, orderBy: {field: CREATED_AT, direction: DESC}, after: $cursor) {
      pageInfo { hasNextPage endCursor }
      nodes {
        number state createdAt mergedAt closedAt
        author { login }
        reviews { totalCount }
      }
    }
  }
}
"""
all_prs = []
cursor = None
page = 0
print("Fetching Pull Requests...", flush=True)
while True:
    page += 1
    data = invoke_graphql(PR_QUERY, {"owner": owner, "name": repo_name, "cursor": cursor})
    conn = data["repository"]["pullRequests"]
    stop = False
    for pr in conn["nodes"]:
        created = parse_utc(pr.get("createdAt"))
        merged = parse_utc(pr.get("mergedAt"))
        closed = parse_utc(pr.get("closedAt"))
        if created and created < buffer_start:
            stop = True
        if any(d and d.year in years_to_query for d in (created, merged, closed)):
            author = ((pr.get("author") or {}).get("login") or "unknown").lower()
            reviews = int((pr.get("reviews") or {}).get("totalCount") or 0)
            merge_hrs = (merged - created).total_seconds() / 3600.0 if (created and merged) else None
            all_prs.append({
                "state": pr.get("state"),
                "created": created,
                "merged": merged,
                "closed": closed,
                "author": author,
                "reviews": reviews,
                "merge_hrs": merge_hrs,
            })
    print(f"  Page {page}: {len(all_prs)} relevant PRs", flush=True)
    pi = conn["pageInfo"]
    if stop or not pi["hasNextPage"] or not pi["endCursor"]:
        break
    cursor = pi["endCursor"]

# ------------------------------------------------------------------------------
# Collect Issues
# ------------------------------------------------------------------------------
ISSUE_QUERY = """
query($owner: String!, $name: String!, $cursor: String) {
  repository(owner: $owner, name: $name) {
    issues(first: 100, orderBy: {field: CREATED_AT, direction: DESC}, after: $cursor) {
      pageInfo { hasNextPage endCursor }
      nodes { number state createdAt closedAt }
    }
  }
}
"""
all_issues = []
cursor = None
print("Fetching Issues...", flush=True)
while True:
    data = invoke_graphql(ISSUE_QUERY, {"owner": owner, "name": repo_name, "cursor": cursor})
    conn = data["repository"]["issues"]
    stop = False
    for iss in conn["nodes"]:
        created = parse_utc(iss.get("createdAt"))
        closed = parse_utc(iss.get("closedAt"))
        if created and created < buffer_start:
            stop = True
        if any(d and d.year in years_to_query for d in (created, closed)):
            all_issues.append({"created": created, "closed": closed})
    pi = conn["pageInfo"]
    if stop or not pi["hasNextPage"] or not pi["endCursor"]:
        break
    cursor = pi["endCursor"]
print(f"  Found {len(all_issues)} relevant Issues in target years.", flush=True)

# ------------------------------------------------------------------------------
# Aggregation
# ------------------------------------------------------------------------------
def in_scope(dt: datetime.datetime | None, y: int, m: int = 0, ytd_only: bool = False) -> bool:
    if dt is None or dt.year != y:
        return False
    if m > 0:
        return dt.month == m
    if ytd_only:
        return (dt.month < ytd_month) or (dt.month == ytd_month and dt.day <= ytd_day)
    return True


def bucket_metrics(y: int, m: int = 0, ytd_only: bool = False) -> dict:
    commits = [c for c in all_commits if in_scope(c["dt"], y, m, ytd_only)]
    total_commits = len(commits)
    merge_commits = sum(1 for c in commits if c["is_merge"])
    non_merge_commits = total_commits - merge_commits

    line_commits = commits if include_merge_lines else [c for c in commits if not c["is_merge"]]
    lines_added = sum(c["additions"] for c in line_commits)
    lines_deleted = sum(c["deletions"] for c in line_commits)
    lines_changed = lines_added + lines_deleted
    net_lines = lines_added - lines_deleted
    files_changed = sum(c["files"] for c in line_commits)
    avg_lines_commit = round(lines_changed / len(line_commits), 1) if line_commits else 0.0

    active_committers = len({c["author"] for c in commits})
    active_days = len({c["date_key"] for c in commits})

    releases = [r for r in all_releases if in_scope(r["dt"], y, m, ytd_only)]
    tags = sorted([t for t in all_tags if in_scope(t["dt"], y, m, ytd_only)], key=lambda x: x["dt"])
    tag_names = "; ".join(t["name"] for t in tags)

    prs_opened = [p for p in all_prs if in_scope(p["created"], y, m, ytd_only)]
    prs_merged = [p for p in all_prs if in_scope(p["merged"], y, m, ytd_only)]
    prs_closed_unmerged = [
        p for p in all_prs if p["state"] == "CLOSED" and p["merged"] is None and in_scope(p["closed"], y, m, ytd_only)
    ]
    pr_authors = len({p["author"] for p in prs_opened})
    pr_reviews = sum(p["reviews"] for p in prs_merged)
    merge_hrs = [p["merge_hrs"] for p in prs_merged if p["merge_hrs"] is not None]
    avg_merge_hrs = round(sum(merge_hrs) / len(merge_hrs), 1) if merge_hrs else 0.0
    median_merge_hrs = round(statistics.median(merge_hrs), 1) if merge_hrs else 0.0

    issues_opened = sum(1 for i in all_issues if in_scope(i["created"], y, m, ytd_only))
    issues_closed = sum(1 for i in all_issues if in_scope(i["closed"], y, m, ytd_only))

    return {
        "commits": total_commits,
        "non_merge_commits": non_merge_commits,
        "merge_commits": merge_commits,
        "lines_added": lines_added,
        "lines_deleted": lines_deleted,
        "lines_changed": lines_changed,
        "net_lines": net_lines,
        "files_changed": files_changed,
        "avg_lines_per_commit": avg_lines_commit,
        "active_committers": active_committers,
        "active_days": active_days,
        "releases": len(releases),
        "tags": len(tags),
        "tag_names": tag_names,
        "prs_opened": len(prs_opened),
        "prs_merged": len(prs_merged),
        "prs_closed_unmerged": len(prs_closed_unmerged),
        "pr_authors": pr_authors,
        "pr_reviews": pr_reviews,
        "avg_pr_merge_hrs": avg_merge_hrs,
        "median_pr_merge_hrs": median_merge_hrs,
        "issues_opened": issues_opened,
        "issues_closed": issues_closed,
    }


def yoy_ratio(base: float, curr: float):
    if base == 0:
        return 0.0 if curr == 0 else "N/A"
    return round((curr - base) / abs(base), 4)


def fmt_yoy_str(ratio) -> str:
    if ratio == "N/A":
        return "N/A"
    pct = ratio * 100.0
    return f"{'+' if pct > 0 else ''}{pct:.1f}%"


def top_contributors(y: int, limit: int = 10) -> list[dict]:
    y_commits = [c for c in all_commits if c["year"] == y]
    total = len(y_commits)
    if total == 0:
        return []
    by_author = defaultdict(list)
    for c in y_commits:
        by_author[c["author"]].append(c)
    rows = []
    for auth, items in by_author.items():
        subset = items if include_merge_lines else [c for c in items if not c["is_merge"]]
        add = sum(c["additions"] for c in subset)
        dele = sum(c["deletions"] for c in subset)
        rows.append({
            "year": y,
            "author": auth,
            "commits": len(items),
            "share": round(len(items) / total, 4),
            "added": add,
            "deleted": dele,
            "changed": add + dele,
        })
    rows.sort(key=lambda r: (r["commits"], r["changed"]), reverse=True)
    for idx, r in enumerate(rows[:limit], start=1):
        r["rank"] = idx
    return rows[:limit]


full1 = bucket_metrics(compare_year)
full2 = bucket_metrics(target_year)
ytd1 = bucket_metrics(compare_year, ytd_only=True) if use_ytd else None
ytd2 = bucket_metrics(target_year, ytd_only=True) if use_ytd else None

monthly_data = []
for m in range(1, 13):
    b1 = bucket_metrics(compare_year, m)
    b2 = bucket_metrics(target_year, m)
    monthly_data.append((f"{m:02d} ({MONTH_NAMES[m - 1]})", b1, b2))

top1 = top_contributors(compare_year)
top2 = top_contributors(target_year)

METRIC_DEFS = [
    ("Total Commits", "commits", 0),
    ("Non-Merge Commits", "non_merge_commits", 0),
    ("Merge Commits", "merge_commits", 0),
    ("Lines Added", "lines_added", 0),
    ("Lines Deleted", "lines_deleted", 0),
    ("Total Lines Changed (Added + Deleted)", "lines_changed", 0),
    ("Net Lines (Added - Deleted)", "net_lines", 0),
    ("Files Changed (Commit Touches)", "files_changed", 0),
    ("Avg Lines Changed / Commit", "avg_lines_per_commit", 1),
    ("Unique Active Committers", "active_committers", 0),
    ("Active Coding Days", "active_days", 0),
    ("GitHub Releases", "releases", 0),
    ("Git Tags", "tags", 0),
    ("Pull Requests Opened", "prs_opened", 0),
    ("Pull Requests Merged", "prs_merged", 0),
    ("Pull Requests Closed (Unmerged)", "prs_closed_unmerged", 0),
    ("Unique PR Authors", "pr_authors", 0),
    ("PR Reviews (on Merged PRs)", "pr_reviews", 0),
    ("Avg PR Time to Merge (Hours)", "avg_pr_merge_hrs", 1),
    ("Median PR Time to Merge (Hours)", "median_pr_merge_hrs", 1),
    ("Issues Opened", "issues_opened", 0),
    ("Issues Closed", "issues_closed", 0),
]

# ------------------------------------------------------------------------------
# Build MS Excel (.xlsx) Workbook
# ------------------------------------------------------------------------------
os.makedirs(output_dir, exist_ok=True)
ts_str = datetime.datetime.now().strftime("%Y%m%d_%H%M")
slug = re.sub(r"[^a-zA-Z0-9_-]", "_", f"{owner}_{repo_name}")
excel_path = os.path.join(output_dir, f"github_activity_{slug}_{compare_year}_vs_{target_year}_{ts_str}.xlsx")

wb = openpyxl.Workbook()

# Styles
FONT_NAME = "Calibri"
title_font = Font(name=FONT_NAME, size=14, bold=True, color="1F4E78")
subtitle_font = Font(name=FONT_NAME, size=10, italic=True, color="4A5568")
header_font = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
zebra_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
total_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
bold_font = Font(name=FONT_NAME, size=10, bold=True, color="000000")
reg_font = Font(name=FONT_NAME, size=10, color="000000")
pos_font = Font(name=FONT_NAME, size=10, bold=True, color="137333")
neg_font = Font(name=FONT_NAME, size=10, bold=True, color="C5221F")
thin_side = Side(style="thin", color="D0D7DE")
border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)


def style_yoy_cell(cell, val):
    cell.number_format = "+0.0%;-0.0%;0.0%"
    cell.alignment = Alignment(horizontal="right", vertical="center")
    if isinstance(val, (int, float)):
        if val > 0:
            cell.font = pos_font
        elif val < 0:
            cell.font = neg_font
        else:
            cell.font = reg_font
    else:
        cell.font = reg_font


def autofit_columns(ws, min_width=10, max_width=48):
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            if cell.row == 1 and ws.title == "Yearly Summary":
                continue
            if cell.row == 2 and ws.title == "Yearly Summary":
                continue
            val = cell.value
            if val is None:
                continue
            s = str(val)
            if len(s) > max_len:
                max_len = len(s)
        ws.column_dimensions[col_letter].width = max(min_width, min(max_len + 4, max_width))


# --- Sheet 1: Yearly Summary ---
ws1 = wb.active
ws1.title = "Yearly Summary"
ws1["A1"] = f"GitHub Activity Report: {meta['nameWithOwner']} ({compare_year} vs {target_year})"
ws1["A1"].font = title_font
merge_note = "Included" if include_merge_lines else "Excluded (prevents double-counting)"
subtitle = f"Branch: {target_branch} | Visibility: {visibility} | Merge Commit Line Stats: {merge_note}"
if use_ytd:
    subtitle += f" | YTD Cutoff: {ytd_label}"
ws1["A2"] = subtitle
ws1["A2"].font = subtitle_font

s1_headers = ["Metric", f"{compare_year} (Full)", f"{target_year} (Full/YTD)" if use_ytd else f"{target_year}", "Diff", "YoY %"]
if use_ytd:
    s1_headers.extend([f"{compare_year} (YTD)", f"{target_year} (YTD)", "YTD Diff", "YTD YoY %"])

header_row_idx = 4
for c_idx, h in enumerate(s1_headers, start=1):
    cell = ws1.cell(row=header_row_idx, column=c_idx, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="left" if c_idx == 1 else "right", vertical="center")
    cell.border = border_all
ws1.row_dimensions[header_row_idx].height = 22

for idx, (label, key, dec) in enumerate(METRIC_DEFS, start=header_row_idx + 1):
    v1 = full1[key]
    v2 = full2[key]
    diff = round(v2 - v1, dec)
    ratio = yoy_ratio(v1, v2)
    row_vals = [label, v1, v2, diff, ratio]
    if use_ytd:
        yv1 = ytd1[key]
        yv2 = ytd2[key]
        ydiff = round(yv2 - yv1, dec)
        yratio = yoy_ratio(yv1, yv2)
        row_vals.extend([yv1, yv2, ydiff, yratio])

    num_fmt = "#,##0.0" if dec == 1 else "#,##0"
    for c_idx, val in enumerate(row_vals, start=1):
        cell = ws1.cell(row=idx, column=c_idx, value=val)
        cell.border = border_all
        if idx % 2 == 0:
            cell.fill = zebra_fill
        if c_idx == 1:
            cell.font = reg_font
            cell.alignment = Alignment(horizontal="left", vertical="center")
        elif c_idx in (5, 9):
            style_yoy_cell(cell, val)
        else:
            cell.font = reg_font
            cell.number_format = num_fmt
            cell.alignment = Alignment(horizontal="right", vertical="center")

ws1.freeze_panes = "A5"
autofit_columns(ws1, min_width=13, max_width=42)

# --- Sheet 2: Monthly Comparison ---
ws2 = wb.create_sheet(title="Monthly Comparison")
s2_headers = [
    "Month",
    f"Commits {compare_year}", f"Commits {target_year}", "Commits Diff", "Commits YoY %",
    f"Lines Added {compare_year}", f"Lines Added {target_year}",
    f"Lines Deleted {compare_year}", f"Lines Deleted {target_year}",
    f"Lines Changed {compare_year}", f"Lines Changed {target_year}", "Lines Chg YoY %",
    f"Net Lines {compare_year}", f"Net Lines {target_year}",
    f"Files Changed {compare_year}", f"Files Changed {target_year}",
    f"Committers {compare_year}", f"Committers {target_year}",
    f"Active Days {compare_year}", f"Active Days {target_year}",
    f"Releases {compare_year}", f"Releases {target_year}",
    f"Tags {compare_year}", f"Tags {target_year}",
    f"PRs Opened {compare_year}", f"PRs Opened {target_year}",
    f"PRs Merged {compare_year}", f"PRs Merged {target_year}", "PRs Merged YoY %",
    f"PR Authors {compare_year}", f"PR Authors {target_year}",
    f"PR Reviews {compare_year}", f"PR Reviews {target_year}",
    f"Avg Merge Hrs {compare_year}", f"Avg Merge Hrs {target_year}",
    f"Issues Opened {compare_year}", f"Issues Opened {target_year}",
    f"Issues Closed {compare_year}", f"Issues Closed {target_year}",
    f"Tag Names {compare_year}", f"Tag Names {target_year}",
]

for c_idx, h in enumerate(s2_headers, start=1):
    cell = ws2.cell(row=1, column=c_idx, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="left" if c_idx in (1, 40, 41) else "right", vertical="center")
    cell.border = border_all
ws2.row_dimensions[1].height = 24

all_month_rows = monthly_data + [("TOTAL", full1, full2)]
YOY_COLS_S2 = {5, 12, 29}
DECIMAL_COLS_S2 = {34, 35}
TEXT_COLS_S2 = {1, 40, 41}

for r_idx, (m_label, b1, b2) in enumerate(all_month_rows, start=2):
    is_total = m_label == "TOTAL"
    vals = [
        m_label,
        b1["commits"], b2["commits"], b2["commits"] - b1["commits"], yoy_ratio(b1["commits"], b2["commits"]),
        b1["lines_added"], b2["lines_added"],
        b1["lines_deleted"], b2["lines_deleted"],
        b1["lines_changed"], b2["lines_changed"], yoy_ratio(b1["lines_changed"], b2["lines_changed"]),
        b1["net_lines"], b2["net_lines"],
        b1["files_changed"], b2["files_changed"],
        b1["active_committers"], b2["active_committers"],
        b1["active_days"], b2["active_days"],
        b1["releases"], b2["releases"],
        b1["tags"], b2["tags"],
        b1["prs_opened"], b2["prs_opened"],
        b1["prs_merged"], b2["prs_merged"], yoy_ratio(b1["prs_merged"], b2["prs_merged"]),
        b1["pr_authors"], b2["pr_authors"],
        b1["pr_reviews"], b2["pr_reviews"],
        b1["avg_pr_merge_hrs"], b2["avg_pr_merge_hrs"],
        b1["issues_opened"], b2["issues_opened"],
        b1["issues_closed"], b2["issues_closed"],
        b1["tag_names"] if not is_total else "",
        b2["tag_names"] if not is_total else "",
    ]
    for c_idx, val in enumerate(vals, start=1):
        cell = ws2.cell(row=r_idx, column=c_idx, value=val)
        cell.border = border_all
        if is_total:
            cell.fill = total_fill
        elif r_idx % 2 == 1:
            cell.fill = zebra_fill

        if c_idx in YOY_COLS_S2:
            style_yoy_cell(cell, val)
        elif c_idx in TEXT_COLS_S2:
            cell.font = bold_font if is_total else reg_font
            cell.alignment = Alignment(horizontal="left", vertical="center")
        elif c_idx in DECIMAL_COLS_S2:
            cell.font = bold_font if is_total else reg_font
            cell.number_format = "#,##0.0"
            cell.alignment = Alignment(horizontal="right", vertical="center")
        else:
            cell.font = bold_font if is_total else reg_font
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right", vertical="center")

ws2.freeze_panes = "B2"
autofit_columns(ws2, min_width=11, max_width=36)

# Embedded Excel Charts below row 16
def add_bar_chart(title: str, col1: int, col2: int, anchor: str):
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = title
    chart.style = 10
    chart.width = 16
    chart.height = 9
    chart.legend.position = "b"
    cats = Reference(ws2, min_col=1, min_row=2, max_row=13)
    d1 = Reference(ws2, min_col=col1, min_row=1, max_row=13)
    d2 = Reference(ws2, min_col=col2, min_row=1, max_row=13)
    chart.add_data(d1, titles_from_data=True)
    chart.add_data(d2, titles_from_data=True)
    chart.set_categories(cats)
    ws2.add_chart(chart, anchor)


add_bar_chart(f"Monthly Commits ({compare_year} vs {target_year})", 2, 3, "A17")
add_bar_chart(f"Monthly Lines Changed ({compare_year} vs {target_year})", 10, 11, "J17")
add_bar_chart(f"Monthly PRs Merged ({compare_year} vs {target_year})", 27, 28, "A36")

# --- Sheet 3: Releases & Tags ---
ws3 = wb.create_sheet(title="Releases & Tags")
s3_headers = ["Year", "Month", "Date (UTC)", "Type", "Name"]
for c_idx, h in enumerate(s3_headers, start=1):
    cell = ws3.cell(row=1, column=c_idx, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="left", vertical="center")
    cell.border = border_all

combined_rt = []
for r in all_releases:
    combined_rt.append((r["year"], f"{r['month']:02d} ({MONTH_NAMES[r['month'] - 1]})", r["dt"].strftime("%Y-%m-%d %H:%M:%S"), "GitHub Release", r["name"]))
for t in all_tags:
    combined_rt.append((t["year"], f"{t['month']:02d} ({MONTH_NAMES[t['month'] - 1]})", t["dt"].strftime("%Y-%m-%d %H:%M:%S"), "Git Tag", t["name"]))
combined_rt.sort(key=lambda x: x[2], reverse=True)

if combined_rt:
    for r_idx, row in enumerate(combined_rt, start=2):
        for c_idx, val in enumerate(row, start=1):
            cell = ws3.cell(row=r_idx, column=c_idx, value=val)
            cell.font = reg_font
            cell.border = border_all
            if r_idx % 2 == 1:
                cell.fill = zebra_fill
else:
    ws3.cell(row=2, column=1, value=f"No GitHub Releases or Git Tags found in {compare_year} or {target_year}.")

ws3.freeze_panes = "A2"
autofit_columns(ws3, min_width=12, max_width=48)

# --- Sheet 4: Top Contributors ---
ws4 = wb.create_sheet(title="Top Contributors")
s4_headers = ["Year", "Rank", "Author", "Commits", "Share %", "Lines Added", "Lines Deleted", "Lines Changed"]
for c_idx, h in enumerate(s4_headers, start=1):
    cell = ws4.cell(row=1, column=c_idx, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="left" if c_idx == 3 else "right", vertical="center")
    cell.border = border_all

for r_idx, c in enumerate(top2 + top1, start=2):
    vals = [c["year"], c["rank"], c["author"], c["commits"], c["share"], c["added"], c["deleted"], c["changed"]]
    for c_idx, val in enumerate(vals, start=1):
        cell = ws4.cell(row=r_idx, column=c_idx, value=val)
        cell.font = reg_font
        cell.border = border_all
        if r_idx % 2 == 1:
            cell.fill = zebra_fill
        if c_idx == 3:
            cell.alignment = Alignment(horizontal="left", vertical="center")
        elif c_idx == 5:
            cell.number_format = "0.0%"
            cell.alignment = Alignment(horizontal="right", vertical="center")
        elif c_idx in (1, 2):
            cell.number_format = "0"
            cell.alignment = Alignment(horizontal="right", vertical="center")
        else:
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right", vertical="center")

ws4.freeze_panes = "A2"
autofit_columns(ws4, min_width=10, max_width=36)

wb.save(excel_path)

# ------------------------------------------------------------------------------
# Console Summary
# ------------------------------------------------------------------------------
print(f"\n==================== YEARLY SUMMARY ({compare_year} vs {target_year}) ====================", flush=True)
if use_ytd:
    print(f"Note: {target_year} is in progress. Showing Full Year and YTD ({ytd_label}).", flush=True)
    print(f"{'Metric':<38} {compare_year:>10} {target_year:>10} {'YoY %':>9} | {'YTD '+str(compare_year):>10} {'YTD '+str(target_year):>10} {'YTD YoY':>9}")
    print("-" * 102)
    for label, key, dec in METRIC_DEFS:
        v1, v2 = full1[key], full2[key]
        yv1, yv2 = ytd1[key], ytd2[key]
        fmt = ",.1f" if dec == 1 else ",d"
        print(f"{label:<38} {v1:>10{fmt}} {v2:>10{fmt}} {fmt_yoy_str(yoy_ratio(v1, v2)):>9} | {yv1:>10{fmt}} {yv2:>10{fmt}} {fmt_yoy_str(yoy_ratio(yv1, yv2)):>9}")
else:
    print(f"{'Metric':<38} {compare_year:>12} {target_year:>12} {'YoY %':>10}")
    print("-" * 76)
    for label, key, dec in METRIC_DEFS:
        v1, v2 = full1[key], full2[key]
        fmt = ",.1f" if dec == 1 else ",d"
        print(f"{label:<38} {v1:>12{fmt}} {v2:>12{fmt}} {fmt_yoy_str(yoy_ratio(v1, v2)):>10}")

print(f"\n==================== MONTHLY BREAKDOWN ({compare_year} vs {target_year}) ====================", flush=True)
print(f"{'Month':<10} {'Commits':>15} {'Lines Chg':>21} {'PRs Merged':>15} {'Tags':>11} {'Committers':>13}")
print(f"{'':<10} {str(compare_year)+'/'+str(target_year):>15} {str(compare_year)+' / '+str(target_year):>21} {str(compare_year)+'/'+str(target_year):>15} {str(compare_year)+'/'+str(target_year):>11} {str(compare_year)+'/'+str(target_year):>13}")
print("-" * 90)
for m_label, b1, b2 in monthly_data + [("TOTAL", full1, full2)]:
    c_str = f"{b1['commits']}/{b2['commits']}"
    l_str = f"{b1['lines_changed']:,}/{b2['lines_changed']:,}"
    p_str = f"{b1['prs_merged']}/{b2['prs_merged']}"
    t_str = f"{b1['tags']}/{b2['tags']}"
    u_str = f"{b1['active_committers']}/{b2['active_committers']}"
    print(f"{m_label:<10} {c_str:>15} {l_str:>21} {p_str:>15} {t_str:>11} {u_str:>13}")

print(f"\nExcel report saved to: {excel_path}", flush=True)
PYEOF
