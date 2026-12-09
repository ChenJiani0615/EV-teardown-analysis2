#!/usr/bin/env python3
"""Synthetic-only regression of the Skill-version startup gate."""
import contextlib
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / ".github/skills/ev-teardown-benchmark/scripts"))
import verify_skill_version as gate


def git(cwd, *args):
    r = subprocess.run(
        ["git", "-C", str(cwd), *args],
        capture_output=True, text=True, encoding="utf-8", check=False,
    )
    if r.returncode:
        raise AssertionError("git error: " + str(args) + ": " + r.stderr)
    return r.stdout.strip()


class VersionGateTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.bare = self.root / "origin.git"
        self.repo = self.root / "work"
        self.bare.mkdir()
        git(self.bare, "init", "--bare", "-q")
        self.repo.mkdir()
        git(self.repo, "init", "-q", "-b", "dev/benchmark-html")
        git(self.repo, "config", "user.email", "fixture@example.test")
        git(self.repo, "config", "user.name", "Fixture")
        git(self.repo, "remote", "add", "origin", str(self.bare))
        self.skill = self.repo / gate.SKILL_REL
        (self.skill / "scripts").mkdir(parents=True)
        (self.skill / "references").mkdir()
        (self.repo / "tools").mkdir()
        (self.repo / "data/benchmark").mkdir(parents=True)
        (self.skill / "SKILL.md").write_text("# Synthetic fixture\n", encoding="utf-8")
        (self.skill / "scripts/run.py").write_text("# test only\n", encoding="utf-8")
        (self.skill / "references/guide.md").write_text("# test guide\n", encoding="utf-8")
        (self.repo / "tools/run.py").write_text("# synthetic\n", encoding="utf-8")
        (self.repo / "data/benchmark/catalog.csv").write_text("test,only\n", encoding="utf-8")
        (self.repo / "requirements.txt").write_text("# synthetic\n", encoding="utf-8")
        git(self.repo, "add", ".")
        git(self.repo, "commit", "-qm", "synthetic")
        git(self.repo, "push", "-q", "-u", "origin", "HEAD:refs/heads/dev/benchmark-html")
        self.sha = git(self.repo, "rev-parse", "HEAD")

    def check(self, active=None):
        # Only override identity recognition, not the actual git/remote/ref checks.
        with mock.patch.object(gate, "remote_repository", return_value=gate.REPOSITORY.lower()):
            return gate.check(self.repo, active or self.skill / "SKILL.md")

    def test_live_branch_matching_skill_passes(self):
        result = self.check()
        self.assertEqual(result["status"], "VERIFIED_LATEST")
        self.assertEqual(result["local_commit"], self.sha)
        self.assertEqual(result["remote_commit"], self.sha)
        self.assertEqual(result["checked_repo_files"], 6)
        self.assertEqual(result["checked_active_skill_files"], 3)

    def test_remote_branch_ahead_blocks_stale_checkout(self):
        clone = self.root / "update"
        git(self.root, "clone", "-q", "-b", "dev/benchmark-html", str(self.bare), str(clone))
        git(clone, "config", "user.email", "fixture@example.test")
        git(clone, "config", "user.name", "Fixture")
        (clone / "tools/run.py").write_text("# next version\n", encoding="utf-8")
        git(clone, "commit", "-qam", "new release")
        git(clone, "push", "-q")
        result = self.check()
        self.assertEqual(result["status"], "OUTDATED")
        self.assertNotEqual(result["remote_commit"], self.sha)

    def test_locally_modified_source_blocks(self):
        (self.repo / "tools/run.py").write_text("# modified without commit\n", encoding="utf-8")
        result = self.check()
        self.assertEqual(result["status"], "MISMATCH")
        self.assertTrue(any("tools/run.py" in x for x in result["mismatches"]))

    def test_installed_skill_copy_is_checked(self):
        copied = self.root / "installed"
        shutil.copytree(self.skill, copied)
        self.assertEqual(self.check(copied / "SKILL.md")["status"], "VERIFIED_LATEST")
        (copied / "references/guide.md").write_text("# old copy\n", encoding="utf-8")
        result = self.check(copied / "SKILL.md")
        self.assertEqual(result["status"], "MISMATCH")
        self.assertTrue(any("references/guide.md" in x for x in result["mismatches"]))

    def test_unexpected_stale_skill_reference_blocks(self):
        (self.skill / "references/old.md").write_text("old instruction\n")
        result = self.check()
        self.assertEqual(result["status"], "MISMATCH")
        self.assertTrue(any("unexpected active Skill file" in x for x in result["mismatches"]))

    def test_wrong_remote_identity_blocks(self):
        result = gate.check(self.repo, self.skill / "SKILL.md")
        self.assertEqual(result["status"], "WRONG_REPOSITORY")

    def test_remote_network_unavailable_blocks(self):
        git(self.repo, "remote", "set-url", "origin", str(self.root / "missing.git"))
        result = self.check()
        self.assertEqual(result["status"], "UNVERIFIED")

    def test_nonexistent_skill_path_blocks(self):
        result = self.check(self.root / "no/SKILL.md")
        self.assertEqual(result["status"], "UNVERIFIED")

    def zip_fixture(self):
        extracted = self.root / "extracted"
        for name in ("SKILL.md", "scripts/run.py", "references/guide.md"):
            target = extracted / gate.SKILL_REL / name
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(self.skill / name, target)
        for name in ("tools/run.py", "data/benchmark/catalog.csv", "requirements.txt"):
            target = extracted / name
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(self.repo / name, target)
        tree = git(self.repo, "ls-tree", "-r", "--full-tree", "HEAD")
        entries = {}
        for line in tree.splitlines():
            head, path = line.split("\t", 1)
            entries[path] = head.split()[-1]
        return extracted, entries

    def test_zip_install_checks_remote_tree_hashes(self):
        root, hashes = self.zip_fixture()
        with mock.patch.object(gate, "github_manifest", return_value=(self.sha, hashes)):
            result = gate.check(root, root / gate.SKILL_REL / "SKILL.md")
        self.assertEqual(result["status"], "VERIFIED_LATEST")
        self.assertEqual(result["installation_mode"], "zip")
        self.assertEqual(result["local_commit"], None)

    def test_zip_install_stale_bytes_blocks(self):
        root, hashes = self.zip_fixture()
        (root / gate.SKILL_REL / "SKILL.md").write_text("old ZIP source\n")
        with mock.patch.object(gate, "github_manifest", return_value=(self.sha, hashes)):
            result = gate.check(root, root / gate.SKILL_REL / "SKILL.md")
        self.assertEqual(result["status"], "MISMATCH")

    def test_zip_without_network_blocks(self):
        root, hashes = self.zip_fixture()
        with mock.patch.object(gate, "github_manifest",
                               side_effect=gate.CheckError("UNVERIFIED", "network denied")):
            result = gate.check(root, root / gate.SKILL_REL / "SKILL.md")
        self.assertEqual(result["status"], "UNVERIFIED")


if __name__ == "__main__":
    unittest.main()
