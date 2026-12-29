#!/usr/bin/env python3
"""Fail-closed preflight for the actually loaded teardown Skill.

Git checkouts: live git ls-remote + local HEAD + byte-for-byte tracked files.
ZIP installs: live read-only GitHub branch/tree API + byte-for-byte files.
A separate copied/installed Skill directory must also match every official
Skill file. Nothing is fetched, checked out, merged, or uploaded.
"""
import argparse
import hashlib
import json
import re
import subprocess
import sys
from pathlib import Path
from datetime import datetime, timezone
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

REPOSITORY = "ChenJiani0615/EV-teardown-analysis2"
BRANCH = "dev/benchmark-html"
SKILL_REL = ".github/skills/ev-teardown-benchmark"
WATCH = (SKILL_REL, "tools", "data/benchmark", "requirements.txt", "requirements-ppt.txt")


class CheckError(Exception):
    def __init__(self, kind, message):
        self.kind, self.message = kind, message
        super().__init__(message)


def git(repo, *args):
    try:
        run = subprocess.run(
            ["git", "-C", str(repo), *args],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=18, check=False, stdin=subprocess.DEVNULL,
        )
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise CheckError("UNVERIFIED", "Git invocation failed: " + str(exc))
    if run.returncode:
        detail = (run.stderr or run.stdout).strip().splitlines()
        raise CheckError("UNVERIFIED", "git " + " ".join(args[:2]) +
                         " failed: " + (detail[-1] if detail else "no response"))
    return run.stdout.strip()


def git_blob_sha(content):
    return hashlib.sha1(
        b"blob " + str(len(content)).encode("ascii") + b"\0" + content
    ).hexdigest()


def remote_repository(url):
    m = re.fullmatch(
        r"(?:https://github\.com/|ssh://git@github\.com/|git@github\.com:)"
        r"([A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+?)(?:\.git)?/?",
        url.strip(), flags=re.I,
    )
    return m.group(1).lower() if m else None


def watched(name):
    return any(name == path or name.startswith(path + "/") for path in WATCH)


def github_api(path):
    url = "https://api.github.com/repos/" + REPOSITORY + "/" + path
    request = Request(url, headers={
        "Accept": "application/vnd.github+json",
        "User-Agent": "ev-teardown-benchmark-skill-verifier",
    })
    try:
        with urlopen(request, timeout=16) as response:
            data = response.read(6_000_000)
        return json.loads(data.decode("utf-8"))
    except (HTTPError, URLError, TimeoutError, OSError, ValueError) as exc:
        raise CheckError(
            "UNVERIFIED",
            "Cannot confirm live GitHub branch and tree for ZIP installation: " + str(exc)
        )


def github_manifest(branch):
    # This is public repository metadata; no input evidence or local file bytes are sent.
    branch_data = github_api("branches/" + branch)
    remote_sha = branch_data.get("commit", {}).get("sha", "").lower()
    if not re.fullmatch("[a-f0-9]{40}", remote_sha):
        raise CheckError("UNVERIFIED", "GitHub returned no valid branch commit")
    commit = github_api("git/commits/" + remote_sha)
    if commit.get("sha", "").lower() != remote_sha:
        raise CheckError("UNVERIFIED", "GitHub commit metadata does not match branch")
    tree_sha = commit.get("tree", {}).get("sha")
    if not tree_sha:
        raise CheckError("UNVERIFIED", "GitHub commit metadata has no tree")
    tree = github_api("git/trees/" + tree_sha + "?recursive=1")
    if tree.get("truncated"):
        raise CheckError("UNVERIFIED", "GitHub tree response was truncated")
    entries = {
        item["path"]: item["sha"]
        for item in tree.get("tree", [])
        if item.get("type") == "blob" and watched(item.get("path", ""))
    }
    return remote_sha, entries


def git_manifest(repo, branch, expected_repository):
    top = Path(git(repo, "rev-parse", "--show-toplevel")).resolve()
    if top != repo:
        raise CheckError("WRONG_CHECKOUT", "repo-root is not the checkout root: " + str(top))
    origin = git(repo, "remote", "get-url", "origin")
    if remote_repository(origin) != expected_repository.lower():
        raise CheckError("WRONG_REPOSITORY", "origin does not match expected GitHub repository")
    local_sha = git(repo, "rev-parse", "HEAD").lower()
    remote = git(repo, "ls-remote", "--heads", "origin", "refs/heads/" + branch)
    matches = [line.split() for line in remote.splitlines() if line.strip()]
    if len(matches) != 1 or len(matches[0]) != 2 or matches[0][1] != "refs/heads/" + branch:
        raise CheckError("UNVERIFIED", "Remote development branch missing or ambiguous")
    remote_sha = matches[0][0].lower()
    if local_sha != remote_sha:
        raise CheckError(
            "OUTDATED", "Local HEAD differs from live development branch. "
            "Update the intended checkout, reload the Skill, and rerun."
        )
    tree = git(repo, "ls-tree", "-r", "--full-tree", "HEAD", "--", *WATCH)
    expected = {}
    for line in tree.splitlines():
        header, sep, name = line.partition("\t")
        parts = header.split()
        if sep and len(parts) == 3 and parts[1] == "blob":
            expected[name] = parts[2].lower()
    return local_sha, remote_sha, expected


def check(repo_root, active_skill, expected_repository=REPOSITORY, branch=BRANCH):
    repo = Path(repo_root).expanduser().resolve()
    active = Path(active_skill).expanduser().resolve()
    result = {
        "status": "UNVERIFIED", "installation_mode": None,
        "checked_at_utc": datetime.now(timezone.utc).isoformat(),
        "branch": branch, "repository": expected_repository,
        "repo_root": str(repo), "active_skill_path": str(active),
        "local_commit": None, "remote_commit": None,
        "checked_repo_files": 0, "checked_active_skill_files": 0,
        "mismatches": [], "errors": [],
    }
    try:
        if not repo.is_dir():
            raise CheckError("UNVERIFIED", "repo-root is not a directory")
        if active.name != "SKILL.md" or not active.is_file():
            raise CheckError("UNVERIFIED", "active-skill must name the SKILL.md actually loaded by the runner")
        if (repo / ".git").exists():
            result["installation_mode"] = "git"
            local, remote, expected = git_manifest(repo, branch, expected_repository)
        else:
            if expected_repository.lower() != REPOSITORY.lower():
                raise CheckError("WRONG_REPOSITORY", "ZIP verification is restricted to official repository")
            result["installation_mode"] = "zip"
            remote, expected = github_manifest(branch)
            local = None
        result["local_commit"] = local
        result["remote_commit"] = remote
        if not expected or SKILL_REL + "/SKILL.md" not in expected:
            raise CheckError("UNVERIFIED", "Official Git tree has no expected SKILL.md")
        active_relative = set()
        for path, expected_hash in sorted(expected.items()):
            expected_path = Path(path)
            if expected_path.is_absolute() or ".." in expected_path.parts:
                raise CheckError("UNVERIFIED", "Unexpected path in official file inventory")
            file_path = repo / path
            if not file_path.is_file() or git_blob_sha(file_path.read_bytes()) != expected_hash:
                result["mismatches"].append("repository file differs: " + path)
            else:
                result["checked_repo_files"] += 1
            if path.startswith(SKILL_REL + "/"):
                relative = path[len(SKILL_REL) + 1:]
                active_relative.add(relative)
                installed = active.parent / relative
                if not installed.is_file() or git_blob_sha(installed.read_bytes()) != expected_hash:
                    result["mismatches"].append("active Skill file differs: " + relative)
                else:
                    result["checked_active_skill_files"] += 1
        for extra in active.parent.rglob("*"):
            if extra.is_file() and extra.suffix.lower() in (".md", ".py"):
                if "__pycache__" not in extra.parts and extra.relative_to(active.parent).as_posix() not in active_relative:
                    result["mismatches"].append(
                        "unexpected active Skill file: " + extra.relative_to(active.parent).as_posix()
                    )
        if result["mismatches"]:
            raise CheckError("MISMATCH", "Files differ from the live branch or installed Skill is stale")
        result["status"] = "VERIFIED_LATEST"
    except CheckError as exc:
        result["status"] = exc.kind
        result["errors"].append(exc.message)
    except (OSError, ValueError, TypeError) as exc:
        result["status"] = "UNVERIFIED"
        result["errors"].append(str(exc))
    return result


def main(argv=None):
    parser = argparse.ArgumentParser(description="Read-only mandatory Skill-version preflight")
    parser.add_argument("--repo-root", required=True, help="repository root or extracted ZIP root")
    parser.add_argument("--active-skill", required=True,
                        help="SKILL.md path actually loaded by the agent/runtime")
    parser.add_argument("--json", action="store_true")
    trials = parser.add_mutually_exclusive_group()
    trials.add_argument("--delivery-trial", action="store_true")
    trials.add_argument("--native-trial", action="store_true",
                        help="Check only the isolated native trial branch. Never grants formal release.")
    args = parser.parse_args(argv)
    branch = "fix/benchmark-engineering" if args.delivery_trial else "fix/native-vision-review" if args.native_trial else BRANCH
    result = check(args.repo_root, args.active_skill, branch=branch)
    if args.native_trial and result["status"] == "VERIFIED_LATEST":
        result["status"] = "VERIFIED_NATIVE_TRIAL"
    if args.delivery_trial and result["status"] == "VERIFIED_LATEST":
        result["status"] = "VERIFIED_DELIVERY_TRIAL"
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(result["status"], "mode:", result["installation_mode"],
              "remote:", result["remote_commit"], "local:", result["local_commit"])
        for item in result["errors"] + result["mismatches"][:12]:
            print(" -", item)
    return 0 if result["status"] in ("VERIFIED_LATEST", "VERIFIED_NATIVE_TRIAL", "VERIFIED_DELIVERY_TRIAL") else 2


if __name__ == "__main__":
    sys.exit(main())
