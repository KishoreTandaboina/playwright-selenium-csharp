#!/usr/bin/env python3
"""Discover, run, and log repository test suites to Excel workbooks or HTML reports.

At start-up the script discovers:

* specs from the configured spec directory and naming conventions;
* JavaScript configs, Maven projects, Python test directories, .NET projects,
  and ``run.ps1``/``run.sh`` runners inside test directories.

Each test case is mapped to the spec whose artifacts reference the longest
matching path prefix, explicit mapping, or configured test metadata. Project
choices live in ``test-support/test-execution.config.json``.

Every execution writes one new workbook per spec:
``<output_dir>/<YYYYMMDD-HHMMSS>-<SpecId>-<scope>.xlsx`` (or ``.html`` with ``--format html``,
both with ``--format both``) plus raw console logs and runner results (JUnit XML, Jest JSON, or TRX)
under ``<output_dir>/raw/<YYYYMMDD-HHMMSS>-<scope>/``. The scope is ``--label``, ``all``,
the selected suite keys, or the selected groups, so same-day executions are easy to tell apart.

Usage (from the repository root; the folder containing this script is the default project root):
    python test-support/log_test_execution.py --list
    python test-support/log_test_execution.py --groups browser --format html

See ``test-support/TEST-EXECUTION-GUIDE.md`` for full usage.
"""

from __future__ import annotations

import argparse
import fnmatch
import importlib.util
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import time
import traceback
import unittest
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Iterable

# This script lives in <repo>/test-support/, next to its config; the repository root is one level up.
ROOT = Path(__file__).resolve().parents[1]
DEFAULT_CONFIG_PATH = Path(__file__).resolve().parent / "test-execution.config.json"

DEFAULT_CONFIG: dict = {
    "output_dir": "Test-Execution-Logs",
    "specs_dir": "specs",
    "spec_dir_pattern": r"^(?P<id>\d{4}-\d{3}(?:\.\d+)?)-[\w.-]+$",
    "spec_file": "spec.md",
    "spec_tasks_file": "tasks.md",
    "spec_id_field": "id",
    "spec_status_field": "status",
    "spec_title_field": "title",
    "spec_id_pattern": r"\d{4}-\d{3}(?:\.\d+)?",
    "story_heading_pattern": (
        r"^#{2,4}\s+(?P<id>(?:[A-Z][A-Z0-9]*-)*US-?\d+)\s*[:\u2013\u2014-]\s*"
        r"(?P<title>.+?)\s*(?:\(P\d+\))?\s*$"),
    "story_token_pattern": (
        r"(?<![A-Za-z0-9])(?P<id>(?:[A-Z][A-Z0-9]*-)*US-?0*\d+)(?![0-9])"),
    "default_groups": ["fast"],
    "unmapped_spec_id": "UNMAPPED",
    "unmapped_spec_name": "Unmapped (no spec)",
    "pre_implementation_statuses": ["draft", "defining", "planning", "ready"],
    "exclude_paths": [],
    "spec_overrides": [],
    "story_overrides": [],
    "group_overrides": [],
    "runner_args": [],
    "suite_env": [],
    "type_rules": [],
}

# Build, dependency, and generated-output directories never contain source tests.
ALWAYS_EXCLUDED_DIRS = {
    "node_modules", ".venv", "venv", "env", "target", "bin", "obj", "dist", "build", "out", ".git", "__pycache__",
    "test-results", "playwright-report", ".turbo", "coverage", "htmlcov", ".pytest_cache", ".mypy_cache",
}

COLUMNS = [
    "Spec Name",
    "Type of Test",
    "Test Case Id",
    "Test Case Path/Test Case Description",
    "Expected Result",
    "Actual Result",
    "Status",
    "Date of Execution",
    "Comments",
]
STATUSES = ["Passed", "Failed", "Error", "Skipped", "Not Run"]
STATUS_FILLS = {"Passed": "C6EFCE", "Failed": "FFC7CE", "Error": "FFC7CE", "Skipped": "FFEB9C", "Not Run": "D9D9D9"}
MAX_CELL = 2000

STORY_KEY_RE = re.compile(r"US-?0*(\d+)", re.IGNORECASE)
PATH_TOKEN_RE = re.compile(r"(?<![\w@/.-])(?:\.{1,2}/)*[\w.@-]+(?:/[\w.@*{},-]+)+/?")
CONFIG_FILE_RE = re.compile(r"^(?P<tool>vitest|vite|playwright|jest|selenium)(?:\.(?P<qual>[\w-]+))?\.config\.[cm]?[jt]s$")
TEST_FILE_RE = re.compile(
    r"(?:\.(?:test|spec)\.[cm]?[jt]sx?$)|(?:^test_.*\.py$)|(?:_test\.py$)|"
    r"(?:(?:Test|Tests|IT)\.java$)|(?:[A-Za-z0-9_]*(?:Tests?|IT)\.cs$)|(?:^Test[A-Za-z0-9_]*\.cs$)",
    re.IGNORECASE)
PY_TEST_FILE_RE = re.compile(r"^test_.*\.py$|_test\.py$")
SELENIUM_IMPORT_RE = re.compile(
    r"(?:selenium[-_]webdriver|org\.openqa\.selenium|OpenQA\.Selenium|"
    r"Selenium\.WebDriver|(?:from|import)\s+selenium\b)", re.IGNORECASE)
DOTNET_TEST_PROJECT_RE = re.compile(
    r"Microsoft\.NET\.Test\.Sdk|xunit|nunit|MSTest\.TestFramework|IsTestProject", re.IGNORECASE)
DOTNET_TEST_SOURCE_RE = re.compile(
    r"\[(?:Fact|Theory|Test|TestCase|TestMethod|DataTestMethod)\b", re.IGNORECASE)
RUNNER_NAMES = {"run.ps1", "run.sh"}

EXPECTED_SUITE = "Suite runs and produces test results"
EXPECTED_RUNNER = "Runner completes with exit code 0 and all checks pass"


# --------------------------------------------------------------------------- helpers

def rel(path: Path) -> str:
    """Repository-relative POSIX path ('.' for the root)."""
    value = os.path.relpath(os.path.normpath(path), ROOT).replace("\\", "/")
    return value


def matches(pattern: str, *values: str) -> bool:
    """fnmatch-style match; ``*`` also crosses directory separators."""
    return any(value and fnmatch.fnmatchcase(value, pattern) for value in values)


def slug(*parts: str) -> str:
    text = "-".join(p for p in parts if p and p != ".")
    return re.sub(r"-{2,}", "-", re.sub(r"[^a-z0-9]+", "-", text.lower())).strip("-") or "root"


def read_text(path: Path) -> str:
    try:
        return path.read_text(encoding="utf-8", errors="ignore")
    except OSError:
        return ""


def clip(text: str) -> str:
    text = re.sub(r"\x1b\[[0-9;]*m", "", text or "").strip()
    return text if len(text) <= MAX_CELL else text[:MAX_CELL] + " ..."


def first_line(text: str) -> str:
    cleaned = clip(text)
    return cleaned.splitlines()[0] if cleaned else ""


def load_config(path: Path) -> dict:
    config = json.loads(json.dumps(DEFAULT_CONFIG))
    if path.exists():
        user = json.loads(path.read_text(encoding="utf-8"))
        unknown = sorted(k for k in user if k not in DEFAULT_CONFIG and not k.startswith("$"))
        if unknown:
            print(f"[config] ignoring unknown keys: {', '.join(unknown)}", file=sys.stderr)
        config.update({k: v for k, v in user.items() if k in DEFAULT_CONFIG})
    return config


class Repo:
    """Cached, pruned view of repository files."""

    def __init__(self, config: dict):
        self.config = config
        self.excluded = ALWAYS_EXCLUDED_DIRS | {Path(config["output_dir"]).name}
        self.files: list[Path] = []
        for dirpath, dirnames, filenames in os.walk(ROOT):
            base = Path(dirpath)
            dirnames[:] = sorted(d for d in dirnames if self._keep_dir(base / d))
            self.files.extend(base / f for f in sorted(filenames) if not self._excluded(rel(base / f)))
        self.top_level = {p.name for p in ROOT.iterdir()}

    def _excluded(self, rel_path: str) -> bool:
        return any(matches(p, rel_path) for p in self.config["exclude_paths"])

    def _keep_dir(self, path: Path) -> bool:
        name = path.name
        if name in self.excluded or name.startswith(".next"):
            return False
        return not self._excluded(rel(path))

    def under(self, scope: str) -> Iterable[Path]:
        prefix = "" if scope in ("", ".") else scope.rstrip("/") + "/"
        return (f for f in self.files if rel(f).startswith(prefix))


# --------------------------------------------------------------------------- specs

@dataclass
class SpecInfo:
    spec_id: str
    dir_name: str
    path: str
    meta: dict[str, str]
    acceptance_owner: str
    stories: dict[str, tuple[str, str]]
    refs: set[str]
    # Test file path -> story keys, from tasks.md task lines and story sections.
    story_files: dict[str, set[str]] = field(default_factory=dict)


def parse_frontmatter(text: str) -> dict[str, str]:
    match = re.match(r"^---\s*\n(.*?)\n---\s*\n", text, re.DOTALL)
    meta: dict[str, str] = {}
    if match:
        for line in match.group(1).splitlines():
            key, sep, value = line.partition(":")
            if sep and key.strip() and not key.startswith(" "):
                meta[key.strip()] = value.strip().strip('"').strip("'")
    return meta


def extract_refs(text: str, top_level: set[str], specs_dir: str) -> set[str]:
    for variant in {str(ROOT), str(ROOT).replace("\\", "/")}:
        text = re.sub(re.escape(variant) + r"[\\/]", "", text, flags=re.IGNORECASE)
    text = re.sub(r"<[\w-]+>/", "", text).replace("\\", "/")
    refs = set()
    for match in PATH_TOKEN_RE.finditer(text):
        token = re.sub(r"^(\.{1,2}/)+", "", match.group(0))
        token = re.split(r"[*{]", token)[0].rstrip("/.,;:)'\"`")
        first = token.split("/")[0]
        if first in top_level and first != specs_dir.split("/")[0] and token:
            refs.add(token)
    return refs


def story_key(value: str) -> str:
    number = STORY_KEY_RE.search(value)
    return str(int(number.group(1))) if number else value.strip().casefold()


def extract_story_ids(text: str, config: dict) -> list[str]:
    pattern = re.compile(config["story_token_pattern"], re.IGNORECASE)
    story_ids = []
    for match in pattern.finditer(text):
        key = story_key(match.groupdict().get("id") or match.group(0))
        if key not in story_ids:
            story_ids.append(key)
    return story_ids


def task_story_files(tasks_text: str, top_level: set[str], specs_dir: str, config: dict) -> dict[str, set[str]]:
    """Map test files named in tasks.md to stories.

    A line links its test files to the stories in its own ``[USn]`` tags; otherwise, lines inside a
    story phase section (for example ``## Phase 3: US1 - Manage a Timer Session``) link to that story.
    Outside story sections only task checkbox lines with explicit story tags count.
    """
    mapping: dict[str, set[str]] = defaultdict(set)
    section: set[str] = set()
    in_fence = False
    for line in tasks_text.splitlines():
        if re.match(r"^\s*(`{3,}|~{3,})", line):
            in_fence = not in_fence
            continue
        if in_fence:
            continue
        heading = re.match(r"^#{1,3}\s+(.*)$", line)
        if heading:
            section = set(extract_story_ids(heading.group(1), config))
            continue
        tagged = set(extract_story_ids(line, config))
        is_task = re.match(r"^\s*[-*] \[[ xX]\] ", line) is not None
        numbers = tagged if tagged and is_task else section
        if not numbers:
            continue
        for ref in extract_refs(line, top_level, specs_dir):
            if TEST_FILE_RE.search(Path(ref).name):
                mapping[ref] |= numbers
    return dict(mapping)


def load_specs(repo: Repo) -> dict[str, SpecInfo]:
    specs_dir = repo.config["specs_dir"]
    specs_root = ROOT / specs_dir
    specs: dict[str, SpecInfo] = {}
    if not specs_root.is_dir():
        return specs
    directory_pattern = re.compile(repo.config["spec_dir_pattern"])
    story_heading_pattern = re.compile(repo.config["story_heading_pattern"], re.MULTILINE)
    for spec_file in sorted(specs_root.rglob(repo.config["spec_file"])):
        directory = spec_file.parent
        match = directory_pattern.match(directory.name)
        if not match:
            continue
        spec_text = read_text(spec_file)
        meta = parse_frontmatter(spec_text)
        match_id = match.groupdict().get("id") or (match.group(1) if match.groups() else directory.name)
        spec_id = meta.get(repo.config["spec_id_field"]) or match_id
        stories = {}
        for story in story_heading_pattern.finditer(spec_text):
            story_id = story.group("id")
            stories.setdefault(story_key(story_id), (story_id, story.group("title").strip()))
        owner = re.search(r"\*\*Acceptance owner[^*]*\*\*:\s*(.+?)(?:\.\s|\n|$)", spec_text)
        refs: set[str] = set()
        for artifact in directory.rglob("*.md"):
            refs |= extract_refs(read_text(artifact), repo.top_level, specs_dir)
        title = meta.get(repo.config["spec_title_field"]) or directory.name
        tasks_file = directory / repo.config["spec_tasks_file"]
        specs[spec_id] = SpecInfo(
            spec_id, title, rel(directory), meta, owner.group(1).strip("` ") if owner else "",
            stories, refs,
            task_story_files(read_text(tasks_file), repo.top_level, specs_dir, repo.config))
    return specs


class SpecMapper:
    def __init__(self, specs: dict[str, SpecInfo], config: dict):
        self.specs = specs
        self.config = config
        self.refs = sorted(((ref, sid) for sid, info in specs.items() for ref in info.refs),
                           key=lambda item: (-len(item[0]), item[1]))
        planning = {s.lower() for s in config["pre_implementation_statuses"]}
        self.implemented = {sid for sid, info in specs.items()
                            if info.meta.get(config["spec_status_field"], "").lower() not in planning}

    def name_for(self, spec_id: str) -> str:
        if spec_id in self.specs:
            return self.specs[spec_id].dir_name
        return self.config["unmapped_spec_name"] if spec_id == self.config["unmapped_spec_id"] else spec_id

    def map(self, path: str, test_name: str = "") -> tuple[str, str]:
        source_text = ""
        source_path = ROOT / path.split(" :: ", 1)[0]
        if source_path.is_file():
            source_text = read_text(source_path)
        for override in self.config["spec_overrides"]:
            if matches(override["match"], path, test_name, source_text):
                name = override.get("spec_name", "")
                spec_match = re.search(self.config["spec_id_pattern"], name)
                spec_id = override.get("spec_id") or (
                    spec_match.group(0) if spec_match else self.config["unmapped_spec_id"])
                return spec_id, name or self.name_for(spec_id)
        metadata_match = re.search(self.config["spec_id_pattern"], f"{test_name} {path} {source_text}")
        if metadata_match and metadata_match.group(0) in self.specs:
            spec_id = metadata_match.group(0)
            return spec_id, self.name_for(spec_id)
        exact = [sid for ref, sid in self.refs if ref == path]
        if exact:
            return min(exact), self.name_for(min(exact))
        # Existing tests belong to specs already in implementation; planning-stage specs only
        # claim a test when no implemented spec references its path.
        prefixed = [(ref, sid) for ref, sid in self.refs if path.startswith(ref + "/")]
        for candidates in ([c for c in prefixed if c[1] in self.implemented], prefixed):
            if candidates:
                return candidates[0][1], self.name_for(candidates[0][1])
        unmapped = self.config["unmapped_spec_id"]
        return unmapped, self.name_for(unmapped)


# --------------------------------------------------------------------------- suites

@dataclass
class Case:
    classname: str
    name: str
    status: str
    seconds: float
    message: str = ""
    attachments: list[Path] = field(default_factory=list)


@dataclass
class Suite:
    key: str
    kind: str
    group: str
    title: str
    source: str
    cwd: Path
    report: str  # junit | jest-json | surefire | trx | runner
    default_type: str
    command: Callable[[Path], list[str] | None]
    resolve: Callable[[Case], str]
    scope: list[str]
    report_dirs: list[Path] = field(default_factory=list)
    env: dict[str, str] = field(default_factory=dict)
    missing_hint: str = ""
    specs: set[str] = field(default_factory=set)


def find_node_module(start: Path, *parts: str) -> Path | None:
    current = start
    while True:
        candidate = current.joinpath("node_modules", *parts)
        if candidate.exists():
            return candidate
        if current == ROOT or current.parent == current:
            return None
        current = current.parent


def parse_js_string(text: str, key: str) -> str | None:
    match = re.search(rf"\b{key}\s*:\s*[\"'`]([^\"'`]+)[\"'`]", text)
    return match.group(1) if match else None


def parse_js_string_array(text: str, key: str) -> list[str]:
    match = re.search(rf"\b{key}\s*:\s*\[([^\]]*)\]", text)
    return re.findall(r"[\"'`]([^\"'`]+)[\"'`]", match.group(1)) if match else []


def static_prefix(pattern: str) -> str:
    return re.split(r"[*{?\[]", pattern)[0].rsplit("/", 1)[0] if re.search(r"[*{?\[]", pattern) else pattern


def is_test_file(path: Path) -> bool:
    if TEST_FILE_RE.search(path.name):
        return True
    return path.suffix.lower() == ".cs" and DOTNET_TEST_SOURCE_RE.search(read_text(path)) is not None


def test_files_in(repo: Repo, scopes: Iterable[str]) -> list[Path]:
    return sorted({f for scope in scopes for f in repo.under(scope) if is_test_file(f)})


def has_selenium_tests(repo: Repo, scopes: Iterable[str]) -> bool:
    return any(SELENIUM_IMPORT_RE.search(read_text(path)) for path in test_files_in(repo, scopes))


def is_selenium_test(path: str) -> bool:
    source = path.split(" :: ", 1)[0]
    return bool(SELENIUM_IMPORT_RE.search(read_text(ROOT / source)))


def discover_js(repo: Repo) -> list[Suite]:
    suites = []
    node = shutil.which("node")
    for config_file in repo.files:
        match = CONFIG_FILE_RE.match(config_file.name)
        if not match:
            continue
        tool, qualifier = match.group("tool"), match.group("qual") or ""
        text = read_text(config_file)
        base = config_file.parent
        label = rel(base)
        if tool in ("vitest", "vite"):
            if tool == "vite" and not re.search(r"\btest\s*:", text):
                continue
            cli = find_node_module(base, "vitest", "vitest.mjs")
            include = parse_js_string_array(text, "include")
            scope = sorted({rel(base / static_prefix(p)) for p in include}) or [label]
            selenium = has_selenium_tests(repo, scope)

            def vitest_command(junit: Path, cli=cli, name=config_file.name) -> list[str] | None:
                if not node or not cli:
                    return None
                return [node, str(cli), "run", "--config", name, "--reporter=default", "--reporter=junit",
                        f"--outputFile.junit={junit}"]

            suites.append(Suite(
                slug("selenium" if selenium else "", "vitest", label if label != "." else "root", qualifier),
                "vitest", "browser" if selenium else ("live" if "live" in qualifier else "fast"),
                f"Vitest ({rel(config_file)})", rel(config_file),
                base, "junit", "Browser (Selenium)" if selenium else "Unit", vitest_command,
                lambda case, base=base: rel(base / case.classname) if case.classname else "",
                scope, missing_hint=f"Install Node.js and run `npm install` in {label}."))
        elif tool == "jest":
            cli = find_node_module(base, "jest", "bin", "jest.js")
            scope = [label]
            selenium = has_selenium_tests(repo, scope)

            def jest_command(result: Path, cli=cli, name=config_file.name) -> list[str] | None:
                if not node or not cli:
                    return None
                return [node, str(cli), "--runInBand", "--json", f"--outputFile={result}",
                        "--config", name]

            def resolve_jest(case: Case, base=base) -> str:
                path = Path(case.classname)
                return rel(path if path.is_absolute() else base / path) if case.classname else ""

            suites.append(Suite(
                slug("selenium" if selenium else "", "jest", label if label != "." else "root", qualifier),
                "jest", "browser" if selenium else "fast", f"Jest ({rel(config_file)})", rel(config_file),
                base, "jest-json", "Browser (Selenium)" if selenium else "Unit", jest_command, resolve_jest,
                scope, missing_hint=f"Install Node.js and run `npm install` in {label}."))
        elif tool == "selenium":
            runner = (parse_js_string(text, "runner") or "vitest").strip().lower()
            test_dir = parse_js_string(text, "testDir") or "."
            include = parse_js_string_array(text, "testMatch")
            scope = sorted({rel(base / static_prefix(p)) for p in include}) or [rel(base / test_dir)]
            selenium = True

            if runner == "jest":
                cli = find_node_module(base, "jest", "bin", "jest.js")

                def selenium_jest_command(result: Path, cli=cli, name=config_file.name) -> list[str] | None:
                    if not node or not cli:
                        return None
                    return [node, str(cli), "--runInBand", "--json", f"--outputFile={result}",
                            "--config", name]

                suites.append(Suite(
                    slug("selenium", "jest", label if label != "." else "root", qualifier), "jest", "browser",
                    f"Selenium Jest ({rel(config_file)})", rel(config_file), base, "jest-json", "Browser (Selenium)",
                    selenium_jest_command,
                    lambda case, base=base: rel(Path(case.classname)) if Path(case.classname).is_absolute()
                    else (rel(base / case.classname) if case.classname else ""), scope,
                    missing_hint=f"Install Node.js and run `npm install` in {label}."))
            else:
                cli = find_node_module(base, "vitest", "vitest.mjs")

                def selenium_vitest_command(junit: Path, cli=cli, name=config_file.name) -> list[str] | None:
                    if not node or not cli:
                        return None
                    return [node, str(cli), "run", "--config", name, "--reporter=default", "--reporter=junit",
                            f"--outputFile.junit={junit}"]

                suites.append(Suite(
                    slug("selenium", "vitest", label if label != "." else "root", qualifier), "vitest", "browser",
                    f"Selenium Vitest ({rel(config_file)})", rel(config_file), base, "junit", "Browser (Selenium)",
                    selenium_vitest_command,
                    lambda case, base=base: rel(base / case.classname) if case.classname else "",
                    scope, missing_hint=f"Install Node.js and run `npm install` in {label}."))
        else:
            cli = find_node_module(base, "@playwright", "test", "cli.js")
            test_dir = base / (parse_js_string(text, "testDir") or ".")

            def playwright_command(_junit: Path, cli=cli, name=config_file.name) -> list[str] | None:
                if not node or not cli:
                    return None
                return [node, str(cli), "test", "--config", name, "--reporter=list,junit"]

            suites.append(Suite(
                slug("playwright", label if label != "." else "root", qualifier), "playwright",
                "live" if "live" in qualifier else "browser", f"Playwright ({rel(config_file)})",
                rel(config_file), base, "junit", "Browser (E2E)", playwright_command,
                lambda case, test_dir=test_dir: rel(test_dir / case.classname) if case.classname else "",
                [rel(test_dir)],
                missing_hint=f"Run `npm install` in {label} and `npx playwright install chromium`."))
    return suites


def find_maven() -> str | None:
    configured = os.environ.get("MAVEN_CMD")
    if configured and Path(configured).exists():
        return configured
    return shutil.which("mvn") or shutil.which("mvn.cmd")


def discover_maven(repo: Repo) -> list[Suite]:
    suites = []
    for pom in (f for f in repo.files if f.name == "pom.xml"):
        text = read_text(pom)
        if (pom.parent.parent / "pom.xml").exists():
            continue
        modules = [pom.parent / m.strip() for m in re.findall(r"<module>\s*([^<]+?)\s*</module>", text)]
        if not modules:
            if not any((pom.parent / "src" / "test" / "java").glob("**/*.java")):
                continue
            modules = [pom.parent]
        modules_by_name = {m.name: m for m in modules}
        label = rel(pom.parent)
        scopes = [rel(m) for m in modules]
        selenium = has_selenium_tests(repo, scopes)

        def resolve(case: Case, modules_by_name=modules_by_name) -> str:
            module_name, _, cls = case.classname.partition("|")
            module = modules_by_name.get(module_name, ROOT / module_name)
            candidate = module / "src" / "test" / "java" / (cls.replace(".", "/") + ".java")
            return rel(candidate) if candidate.exists() else f"{rel(module)}/{cls}".rstrip("/")

        for goal, group in (("test", "fast"), ("verify", "live")):
            def maven_command(_junit: Path, goal=goal, pom=pom) -> list[str] | None:
                mvn = find_maven()
                return [mvn, "--batch-mode", "--no-transfer-progress", "-fae", "-f", str(pom), goal] if mvn else None

            suites.append(Suite(
                slug("selenium" if selenium else "", "maven", label, goal), "maven",
                "browser" if selenium and goal == "test" else group,
                f"Maven {goal} ({rel(pom)})", rel(pom), ROOT,
                "surefire", "Browser (Selenium)" if selenium else "Unit", maven_command, resolve, scopes,
                report_dirs=[m / "target" / d for m in modules for d in ("surefire-reports", "failsafe-reports")],
                missing_hint="Install Maven 3.9+ and a JDK, or set MAVEN_CMD to mvn/mvn.cmd."
                             + (" Integration tests also need Docker." if goal == "verify" else "")))
    return suites


def discover_dotnet(repo: Repo) -> list[Suite]:
    suites = []
    dotnet = shutil.which("dotnet")
    for project in (path for path in repo.files if path.suffix.lower() == ".csproj"):
        scope = rel(project.parent)
        sources = [path for path in repo.under(scope) if path.suffix.lower() == ".cs"]
        test_sources = [path for path in sources if is_test_file(path)]
        if not test_sources:
            continue

        project_and_props = [project]
        parent = project.parent
        while parent.is_relative_to(ROOT):
            props = parent / "Directory.Build.props"
            if props.is_file():
                project_and_props.append(props)
            if parent == ROOT:
                break
            parent = parent.parent
        project_text = "\n".join(read_text(path) for path in project_and_props)
        if not DOTNET_TEST_PROJECT_RE.search(project_text):
            continue

        class_sources: dict[str, list[Path]] = defaultdict(list)
        for source in test_sources:
            for match in re.finditer(r"\bclass\s+(\w+)", read_text(source)):
                class_sources[match.group(1)].append(source)

        def resolve_dotnet(case: Case, class_sources=class_sources, project=project) -> str:
            class_name = (case.classname.rsplit(".", 1)[-1] if case.classname else "")
            candidates = class_sources.get(class_name, [])
            if not candidates:
                candidates = [path for name, paths in class_sources.items()
                              if name.casefold() == class_name.casefold() for path in paths]
            if candidates:
                selenium_sources = [path for path in candidates if SELENIUM_IMPORT_RE.search(read_text(path))]
                return rel(sorted(selenium_sources or candidates)[0])
            return rel(project)

        selenium = has_selenium_tests(repo, [scope])

        def dotnet_command(result: Path, project=project, dotnet=dotnet) -> list[str] | None:
            if not dotnet:
                return None
            return [dotnet, "test", str(project), "--logger", "trx",
                    "--results-directory", str(result.parent), "--verbosity", "quiet"]

        suites.append(Suite(
            slug("selenium" if selenium else "", "dotnet", scope), "dotnet", "browser" if selenium else "fast",
            f".NET tests ({rel(project)})", rel(project), ROOT, "trx",
            "Browser (Selenium)" if selenium else "Unit", dotnet_command, resolve_dotnet, [scope],
            missing_hint="Install a .NET SDK, restore the test project, and install Chrome/WebDriver "
                         "prerequisites for Selenium tests."))
    return suites


def resolve_dotted(case: Case, bases: list[Path]) -> str:
    parts = case.classname.split(".")
    for index in range(len(parts), 0, -1):
        candidate = "/".join(parts[:index]) + ".py"
        for base in bases:
            if (base / candidate).exists():
                rest = ".".join(parts[index:])
                return f"{rel(base / candidate)} :: {rest}" if rest else rel(base / candidate)
    return f"{rel(bases[0])} :: {case.classname}"


def discover_python(repo: Repo) -> list[Suite]:
    test_dirs = sorted({f.parent for f in repo.files if PY_TEST_FILE_RE.search(f.name)}, key=lambda p: len(p.parts))
    roots: list[Path] = []
    for directory in test_dirs:
        if not any(directory.is_relative_to(r) for r in roots):
            roots.append(directory)
    suites = []
    for directory in sorted(roots):
        files = [f for f in repo.under(rel(directory)) if f.suffix == ".py"]
        uses_pytest = (directory / "conftest.py").exists() or any(
            re.search(r"^\s*(?:import pytest|from pytest\b)", read_text(f), re.MULTILINE) for f in files)
        label = rel(directory)
        selenium = has_selenium_tests(repo, [label])
        if uses_pytest:
            def command(junit: Path, directory=directory) -> list[str] | None:
                if importlib.util.find_spec("pytest") is None:
                    return None
                return [sys.executable, "-m", "pytest", str(directory), f"--junitxml={junit}", "-p", "no:cacheprovider",
                        "-o", "junit_family=xunit1"]
        else:
            def command(junit: Path, directory=directory) -> list[str] | None:
                return [sys.executable, str(Path(__file__).resolve()), "--unittest-junit", str(directory), str(junit)]
        framework = "pytest" if uses_pytest else "unittest"
        suites.append(Suite(
            slug("selenium" if selenium else "", "python", label), "python",
            "browser" if selenium else "fast", f"Python {framework} ({label})", label, ROOT, "junit",
            "Browser (Selenium)" if selenium else "Unit", command,
            lambda case, directory=directory: resolve_dotted(case, [directory, ROOT]), [label],
            missing_hint=f"{sys.executable} -m pip install pytest" if uses_pytest else ""))
    return suites


def discover_runners(repo: Repo) -> list[Suite]:
    suites = []
    for runner in repo.files:
        if runner.name not in RUNNER_NAMES:
            continue
        label = rel(runner.parent)
        if not any(re.search("test", part, re.IGNORECASE) for part in label.split("/")):
            continue
        is_ps1 = runner.suffix == ".ps1"
        test_type = "Performance" if re.search(r"perf|k6|load|jmeter|stress", label, re.IGNORECASE) \
            else "Integration (Live)"

        def command(_junit: Path, runner=runner, is_ps1=is_ps1) -> list[str] | None:
            shell = (shutil.which("pwsh") or shutil.which("powershell")) if is_ps1 else shutil.which("bash")
            return [shell, *(["-NoProfile", "-ExecutionPolicy", "Bypass", "-File"] if is_ps1 else []), str(runner)] \
                if shell else None

        suites.append(Suite(
            slug("runner", label), "runner", "live", f"Runner ({rel(runner)})", rel(runner), ROOT, "runner",
            test_type, command, lambda _case, runner=runner: rel(runner), [label],
            missing_hint="Requires PowerShell or bash plus the runner's own prerequisites (often Docker)."))
    return suites


def runner_args(suite: Suite, config: dict) -> list[str]:
    args: list[str] = []
    for rule in config["runner_args"]:
        if matches(rule["match"], suite.key, suite.source):
            args.extend(rule.get("args", []))
    if suite.source.endswith(".ps1") and args:
        # Only pass switches the runner actually declares, so one rule can cover many runners.
        text = read_text(ROOT / suite.source)
        args = [a for a in args if not a.startswith("-") or re.search(rf"\${re.escape(a[1:])}\b", text, re.I)]
    return args


def discover_suites(repo: Repo, mapper: SpecMapper) -> list[Suite]:
    suites = (discover_js(repo) + discover_maven(repo) + discover_dotnet(repo)
              + discover_python(repo) + discover_runners(repo))
    config = repo.config
    for suite in suites:
        for rule in config["group_overrides"]:
            if matches(rule["match"], suite.key, suite.source):
                suite.group = rule["group"]
        for rule in config["suite_env"]:
            if matches(rule["match"], suite.key, suite.source):
                suite.env.update(rule.get("env", {}))
        extra = runner_args(suite, config)
        if extra:
            base_command = suite.command
            suite.command = lambda junit, base_command=base_command, extra=extra: (
                None if (cmd := base_command(junit)) is None else cmd + extra)
        files = {rel(f) for scope in suite.scope for f in repo.under(scope) if TEST_FILE_RE.search(f.name)}
        if suite.kind == "runner":
            files.add(suite.source)
        suite.specs = {mapper.map(path)[0] for path in files} or {mapper.map(suite.source)[0]}
    keys = Counter(s.key for s in suites)
    for suite in suites:
        if keys[suite.key] > 1:
            suite.key = slug(suite.key, suite.source)
    return sorted(suites, key=lambda s: (["fast", "browser", "live"].index(s.group)
                                         if s.group in ("fast", "browser", "live") else 9, s.key))


# --------------------------------------------------------------------------- results

def _float(value: str | None) -> float:
    try:
        return float(value or 0)
    except ValueError:
        return 0.0


ATTACHMENT_RE = re.compile(r"\[\[ATTACHMENT\|(.+?)\]\]")


def parse_junit(path: Path, module: str = "") -> list[Case]:
    cases = []
    for tc in ET.parse(path).getroot().iter("testcase"):
        classname = tc.get("classname") or tc.get("file") or ""
        if module:
            classname = f"{module}|{classname}"
        status, message = "Passed", ""
        for tag, label in (("failure", "Failed"), ("error", "Error"), ("skipped", "Skipped")):
            node = tc.find(tag)
            if node is not None:
                status = label
                message = (node.get("message") or "").strip() or (node.text or "").strip()
                if label != "Skipped" and node.text and node.text.strip() not in message:
                    message = f"{message}\n{node.text.strip()}".strip()
                break
        # Playwright lists screenshots, traces, and error context as paths relative to the report file.
        attachments = [(path.parent / match.strip()).resolve()
                       for out in tc.iter("system-out") for match in ATTACHMENT_RE.findall(out.text or "")]
        cases.append(Case(classname, tc.get("name") or "(unnamed)", status, _float(tc.get("time")), message,
                          attachments))
    return cases


def parse_jest(path: Path) -> list[Case]:
    result = json.loads(path.read_text(encoding="utf-8"))
    status_map = {"passed": "Passed", "failed": "Failed", "pending": "Skipped",
                  "todo": "Skipped", "disabled": "Skipped"}
    cases = []
    for test_file in result.get("testResults", []):
        classname = test_file.get("name") or ""
        for assertion in test_file.get("assertionResults", []):
            status = status_map.get(assertion.get("status", ""), "Error")
            message = "\n".join(assertion.get("failureMessages", []))
            cases.append(Case(classname, assertion.get("fullName") or assertion.get("title") or "(unnamed)",
                              status, _float(str(assertion.get("duration") or 0)) / 1000, message))
    return cases


def parse_trx(path: Path) -> list[Case]:
    root = ET.parse(path).getroot()
    definitions: dict[str, tuple[str, str]] = {}
    for unit_test in root.iter():
        if unit_test.tag.rsplit("}", 1)[-1] != "UnitTest":
            continue
        method = next((node for node in unit_test.iter()
                       if node.tag.rsplit("}", 1)[-1] == "TestMethod"), None)
        if method is not None:
            definitions[unit_test.get("id", "")] = (
                method.get("className", ""), method.get("name", ""))

    outcome_map = {
        "passed": "Passed",
        "failed": "Failed",
        "timeout": "Failed",
        "notexecuted": "Skipped",
        "inconclusive": "Skipped",
        "aborted": "Error",
        "error": "Error",
    }
    cases = []
    for result in root.iter():
        if result.tag.rsplit("}", 1)[-1] != "UnitTestResult":
            continue
        class_name, method_name = definitions.get(result.get("testId", ""), ("", ""))
        raw_outcome = result.get("outcome", "").lower()
        status = outcome_map.get(raw_outcome, "Error")
        error_info = next((node for node in result.iter()
                           if node.tag.rsplit("}", 1)[-1] == "ErrorInfo"), None)
        message = ""
        if error_info is not None:
            parts = [node.text.strip() for node in error_info
                     if node.tag.rsplit("}", 1)[-1] in {"Message", "StackTrace"} and node.text]
            message = "\n".join(parts)
        duration = result.get("duration", "")
        duration_match = re.fullmatch(r"(?:(\d+)\.)?(\d{2}):(\d{2}):(\d{2})(?:\.(\d+))?", duration)
        seconds = 0.0
        if duration_match:
            days, hours, minutes, whole_seconds, fraction = duration_match.groups()
            seconds = (int(days or 0) * 86400 + int(hours) * 3600 + int(minutes) * 60 + int(whole_seconds)
                       + float(f"0.{fraction}" if fraction else 0))
        cases.append(Case(class_name, result.get("testName") or method_name or "(unnamed)",
                          status, seconds, message))
    return cases


def collect_trx(result_dir: Path) -> list[Case]:
    return [case for path in sorted(result_dir.rglob("*.trx")) for case in parse_trx(path)]


def collect_surefire(suite: Suite) -> list[Case]:
    cases = []
    for report_dir in suite.report_dirs:
        for xml in sorted(report_dir.glob("TEST-*.xml")):
            cases.extend(parse_junit(xml, report_dir.parent.parent.name))
    return cases


@dataclass
class Draft:
    spec_id: str
    spec_name: str
    test_type: str
    path: str
    name: str
    status: str
    actual: str
    expected: str
    executed: str
    comments: str
    suite: str
    suite_level: bool = False
    case_id: str = ""
    stories: tuple[str, ...] = ()

    @property
    def description(self) -> str:
        if not self.path:
            return clip(self.name)
        if self.name in (self.path, Path(self.path).name):
            return clip(self.path)
        return clip(f"{self.path} :: {self.name}")

    def values(self) -> list[str]:
        return [self.spec_name, self.test_type, self.case_id, self.description, clip(self.expected),
                clip(self.actual), self.status, self.executed, clip(self.comments)]


class Logger:
    def __init__(self, repo: Repo, mapper: SpecMapper, log_root: Path, raw: Path):
        self.repo = repo
        self.mapper = mapper
        self.log_root = log_root
        self.raw = raw

    def infer_type(self, suite: Suite, path: str, name: str) -> str:
        for rule in self.repo.config["type_rules"]:
            if matches(rule["match"], path, suite.key, suite.source):
                return rule["type"]
        if suite.kind == "runner":
            return suite.default_type
        if is_selenium_test(path):
            return "Browser (Selenium)"
        text = f"{path} {name}".lower()
        if suite.default_type == "Browser (E2E)":
            if "accessib" in text:
                return "Accessibility"
            if "responsive" in text:
                return "Responsive UI"
        segments = set(path.lower().replace(".", "/").split("/"))
        cls = path.rsplit("/", 1)[-1]
        if cls.endswith("IT.java") or "integration" in segments:
            return "Integration"
        if cls.endswith("ContractTest.java") or "contract" in segments:
            return "Contract"
        if segments & {"performance", "perf", "k6", "load"}:
            return "Performance"
        if segments & {"browser", "e2e"}:
            return "Browser (E2E)"
        if segments & {"ui", "component", "components"}:
            return "UI Component"
        if "unit" in segments:
            return "Unit"
        return suite.default_type

    def story_ids(self, spec_id: str, path: str, name: str) -> tuple[str, ...]:
        """Return story IDs from test metadata, configured mappings, and task-file links."""
        info = self.mapper.specs.get(spec_id)
        if not info:
            return ()
        story_keys = extract_story_ids(f"{name} {Path(path).name}", self.repo.config)
        story_keys.extend(sorted(info.story_files.get(path, ())))
        for override in self.repo.config["story_overrides"]:
            if matches(override["match"], path, name):
                story_keys.extend(story_key(value) for value in override.get("story_ids", []))
        return tuple(info.stories[key][0] for key in dict.fromkeys(story_keys) if key in info.stories)

    def expected(self, spec_id: str, path: str, name: str) -> str:
        behavior = re.split(r"\s+[>\u203a]\s+", name)[-1].strip() or name
        if " " not in behavior:
            # Method-style names (test_returns_problem, returnsProblemForX) read better as words.
            words = re.sub(r"(?<=[a-z0-9])(?=[A-Z])", " ", re.sub(r"^test_?", "", behavior)).replace("_", " ")
            behavior = words.strip().lower() or behavior
        stories = self.mapper.specs[spec_id].stories if spec_id in self.mapper.specs else {}
        story_refs = [f"{sid} {stories[story_key(sid)][1]}" for sid in self.story_ids(spec_id, path, name)]
        text = f"{behavior}; all assertions pass"
        return f"{text} (traces to {'; '.join(story_refs)})" if story_refs else text

    def suite_level(self, suite: Suite, executed: str, status: str, actual: str, comments: str) -> list[Draft]:
        expected = EXPECTED_RUNNER if suite.kind == "runner" else EXPECTED_SUITE
        drafts = []
        for spec_id in sorted(suite.specs):
            drafts.append(Draft(spec_id, self.mapper.name_for(spec_id), suite.default_type,
                                suite.source, suite.title, status, actual, expected, executed, comments, suite.key,
                                suite_level=True))
        return drafts

    def run(self, suite: Suite) -> tuple[list[Draft], dict[str, str]]:
        if suite.report == "trx":
            result_file = self.raw / suite.key / f"{suite.key}.trx"
            result_file.parent.mkdir(parents=True, exist_ok=True)
        else:
            result_file = self.raw / f"{suite.key}.{'json' if suite.report == 'jest-json' else 'junit.xml'}"
        log_file = self.raw / f"{suite.key}.log"
        log_rel = log_file.relative_to(self.log_root).as_posix()
        executed = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cmd = suite.command(result_file)
        meta = {"Suite": suite.key, "Kind": suite.kind, "Group": suite.group, "Source": suite.source,
                "Specs": ", ".join(sorted(suite.specs)), "Command": "", "Exit Code": "", "Duration (s)": "",
                "Status": "", "Console Log": log_rel, "Started": executed}
        if cmd is None:
            reason = f"Required tool or file not available. {suite.missing_hint}".strip()
            meta.update(Status="Not Run", Command="(unavailable)", **{"Console Log": ""})
            print(f"[not run] {suite.key}: {reason}")
            return self.suite_level(suite, executed, "Not Run", "Suite not executed", reason), meta

        env = {**os.environ, **suite.env, "FORCE_COLOR": "0", "NO_COLOR": "1"}
        if suite.kind == "playwright":
            env["PLAYWRIGHT_JUNIT_OUTPUT_NAME"] = str(result_file)
        for report_dir in suite.report_dirs:
            shutil.rmtree(report_dir, ignore_errors=True)

        print(f"\n=== [{suite.group}] {suite.key}: {suite.title} ===")
        try:
            code, seconds = run_process(cmd, suite.cwd, env, log_file)
        except OSError as exc:
            meta.update(Status="Error", Command=subprocess.list2cmdline(cmd))
            return self.suite_level(suite, executed, "Error", f"Could not start: {exc}", f"Console log: {log_rel}"), meta
        meta.update({"Command": subprocess.list2cmdline(cmd), "Exit Code": str(code),
                     "Duration (s)": f"{seconds:.1f}"})

        cases: list[Case] = []
        if suite.report == "junit" and result_file.exists():
            cases = parse_junit(result_file)
        elif suite.report == "jest-json" and result_file.exists():
            cases = parse_jest(result_file)
        elif suite.report == "trx":
            cases = collect_trx(result_file.parent)
        elif suite.report == "surefire":
            cases = collect_surefire(suite)

        if cases:
            drafts = [self.case_draft(suite, case, executed, log_rel) for case in cases]
            if code != 0 and not any(c.status in {"Failed", "Error"} for c in cases):
                drafts += self.suite_level(suite, executed, "Error", f"Suite exited with code {code}",
                                           f"Test cases passed but the command failed (setup, teardown, or build). "
                                           f"Console log: {log_rel}")
            meta["Status"] = "Passed" if code == 0 else "Failed"
            return drafts, meta

        if suite.kind == "runner":
            status = "Passed" if code == 0 else "Failed"
            actual = "Runner completed successfully" if code == 0 else f"Runner exited with code {code}"
            comments = f"Runner-level result; per-test detail is in the console log: {log_rel}"
            if code != 0:
                comments += "\n" + tail(log_file)
        else:
            status, actual = "Error", f"No test results produced (exit code {code})"
            comments = f"{tail(log_file)}\nConsole log: {log_rel}"
        meta["Status"] = status
        return self.suite_level(suite, executed, status, actual, comments), meta

    def case_draft(self, suite: Suite, case: Case, executed: str, log_rel: str) -> Draft:
        case.classname = re.sub(r"^(\.\./)+", "", case.classname.replace("\\", "/"))
        path = suite.resolve(case)
        name = case.name
        spec_id, spec_name = self.mapper.map(path.split(" :: ")[0], name)
        if case.status == "Passed":
            actual, comments = f"Passed in {case.seconds:.3f} s", ""
        elif case.status == "Skipped":
            actual = "Skipped"
            comments = case.message or "Skipped by a test condition (for example, a required environment variable)."
        else:
            actual = first_line(case.message) or case.status
            comments = f"{case.message}\nConsole log: {log_rel}".strip()
            evidence = self.keep_attachments(suite, case)
            if evidence:
                comments = f"Failure evidence: {'; '.join(evidence)}\n{comments}"
        return Draft(spec_id, spec_name, self.infer_type(suite, path, name), path, name, case.status, actual,
                     self.expected(spec_id, path, name), executed, comments, suite.key,
                     stories=self.story_ids(spec_id, path, name))

    def keep_attachments(self, suite: Suite, case: Case) -> list[str]:
        """Copy a failed test's attachments (screenshot, trace, error context) into the run's raw folder.

        Playwright clears its own output folder on every run, so the copies are the durable evidence.
        """
        existing = [p for p in case.attachments if p.is_file()]
        if not existing:
            return []
        target = self.raw / "attachments" / suite.key / slug(Path(case.classname).stem, case.name)[:80]
        target.mkdir(parents=True, exist_ok=True)
        kept = []
        for source in existing:
            destination = target / source.name
            shutil.copy2(source, destination)
            kept.append(destination.relative_to(self.log_root).as_posix())
        # Screenshots first: they are the quickest evidence to review.
        return sorted(kept, key=lambda p: (not p.lower().endswith(".png"), p))


def run_process(cmd: list[str], cwd: Path, env: dict[str, str], log_file: Path) -> tuple[int, float]:
    started = time.monotonic()
    with log_file.open("w", encoding="utf-8") as log:
        log.write(f"$ {subprocess.list2cmdline(cmd)}\n(cwd: {cwd})\n\n")
        log.flush()
        proc = subprocess.Popen(cmd, cwd=cwd, env=env, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                text=True, encoding="utf-8", errors="replace")
        assert proc.stdout is not None
        for line in proc.stdout:
            sys.stdout.write(line)
            log.write(line)
        code = proc.wait()
    return code, time.monotonic() - started


def tail(log_file: Path, lines: int = 15) -> str:
    return "\n".join(read_text(log_file).splitlines()[-lines:])


def assign_ids(drafts: list[Draft]) -> None:
    by_spec: dict[str, list[Draft]] = defaultdict(list)
    for draft in drafts:
        by_spec[draft.spec_id].append(draft)
    for spec_id, items in by_spec.items():
        cases = sorted((d for d in items if not d.suite_level), key=lambda d: (d.suite, d.path, d.name))
        for index, draft in enumerate(cases, start=1):
            draft.case_id = f"TC-{spec_id}-{index:04d}"
        suites = sorted((d for d in items if d.suite_level), key=lambda d: (d.suite, d.status))
        for index, draft in enumerate(suites, start=1):
            draft.case_id = f"TC-{spec_id}-S{index:02d}"


# --------------------------------------------------------------------------- environment

def tool_version(cmd: list[str]) -> str:
    executable = shutil.which(cmd[0]) or (find_maven() if cmd[0] == "mvn" else None)
    if not executable:
        return "not found"
    try:
        result = subprocess.run([executable, *cmd[1:]], capture_output=True, text=True, timeout=30,
                                encoding="utf-8", errors="replace")
    except (OSError, subprocess.SubprocessError) as exc:
        return f"unavailable ({exc.__class__.__name__})"
    output = (result.stdout or result.stderr).strip()
    return output.splitlines()[0] if output else f"exit code {result.returncode}"


def git_value(*args: str) -> str:
    try:
        result = subprocess.run(["git", *args], cwd=ROOT, capture_output=True, text=True, timeout=15)
    except (OSError, subprocess.SubprocessError):
        return "unavailable"
    return result.stdout.strip() or "none"


def environment_info(argv: list[str]) -> list[tuple[str, str]]:
    return [
        ("Command", " ".join(["python", rel(Path(__file__)), *argv])),
        ("Repository", str(ROOT)),
        ("Git branch", git_value("symbolic-ref", "--short", "HEAD")),
        ("Git commit", git_value("rev-parse", "--short", "HEAD")),
        ("Host OS", f"{platform.system()} {platform.release()} ({platform.machine()})"),
        ("Python", sys.version.split()[0]),
        ("Node.js", tool_version(["node", "--version"])),
        ("Java", tool_version(["java", "-version"])),
        ("Maven", tool_version(["mvn", "--version"])),
        ("Docker", tool_version(["docker", "--version"])),
    ]


# --------------------------------------------------------------------------- Excel reports

def style_sheet(ws, widths: list[int]) -> None:
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(index)].width = width
    ws.freeze_panes = "A2"
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)


COVERAGE_FILLS = {"Passing": "Passed", "Failing": "Failed", "Partial": "Skipped", "Not covered": "Not Run"}


@dataclass
class ReportTable:
    title: str
    headers: list[str]
    rows: list[list]
    widths: list[int]
    status_column: str = ""
    status_map: dict[str, str] = field(default_factory=dict)

    def status_key(self, value: object) -> str:
        """Map a cell value to a key in STATUS_FILLS (coverage values reuse run-status colors)."""
        text = str(value)
        return self.status_map.get(text, text)


def story_coverage_rows(info: SpecInfo, drafts: list[Draft]) -> list[list]:
    coverage_rows: list[list] = []
    for _number, (story_id, title) in sorted(info.stories.items()):
        linked = [d for d in drafts if not d.suite_level and story_id in d.stories]
        c = Counter(d.status for d in linked)
        failing = c["Failed"] + c["Error"]
        status = ("Not covered" if not linked else "Failing" if failing
                  else "Passing" if c["Passed"] == len(linked) else "Partial")
        coverage_rows.append([story_id, title, len(linked), c["Passed"], failing, c["Skipped"] + c["Not Run"],
                              status, clip(", ".join(sorted(d.case_id for d in linked)))])
    unlinked = [d for d in drafts if not d.suite_level and not d.stories]
    if unlinked:
        c = Counter(d.status for d in unlinked)
        failing = c["Failed"] + c["Error"]
        status = "Failing" if failing else "Passing" if c["Passed"] == len(unlinked) else "Partial"
        coverage_rows.append(["(none)", "Not linked to a story (foundation or cross-cutting tasks)",
                              len(unlinked), c["Passed"], failing, c["Skipped"] + c["Not Run"], status,
                              clip(", ".join(sorted(d.case_id for d in unlinked)))])
    return coverage_rows


def report_tables(spec_ids: list[str], drafts: list[Draft], runs: list[dict[str, str]], mapper: SpecMapper,
                  env: list[tuple[str, str]], stamp: str, scope: str) -> list[ReportTable]:
    """Build the report content once so the Excel and HTML outputs always match.

    One spec id gives the per-spec layout; several give a combined report with a row per spec.
    """
    combined = len(spec_ids) > 1
    tables = [ReportTable("Test Execution Log", list(COLUMNS),
                          [d.values() for d in sorted(drafts, key=lambda d: d.case_id)],
                          [34, 18, 18, 80, 50, 45, 11, 20, 60], "Status")]

    counts: dict[tuple[str, str], Counter] = defaultdict(Counter)
    for draft in drafts:
        counts[(draft.spec_name, draft.test_type)][draft.status] += 1
    summary_rows: list[list] = []
    totals: Counter = Counter()
    for (spec_name, test_type), counter in sorted(counts.items()):
        total = sum(counter.values())
        summary_rows.append([spec_name, test_type, *[counter[s] for s in STATUSES], total,
                             f"{counter['Passed'] / total:.0%}" if total else ""])
        totals.update(counter)
    grand = sum(totals.values())
    summary_rows.append(["TOTAL", "", *[totals[s] for s in STATUSES], grand,
                         f"{totals['Passed'] / grand:.0%}" if grand else ""])
    tables.append(ReportTable("Summary", ["Spec Name", "Type of Test", *STATUSES, "Total", "Pass Rate"],
                              summary_rows, [44, 20, 9, 9, 9, 9, 9, 9, 10]))

    coverage_headers = ["Story Id", "Story Title", "Linked Tests", "Passed", "Failed/Error",
                        "Skipped/Not Run", "Coverage Status", "Linked Test Case Ids"]
    coverage_widths = [14, 40, 13, 10, 13, 16, 16, 60]
    coverage_rows: list[list] = []
    for spec_id in spec_ids:
        info = mapper.specs.get(spec_id)
        if info and info.stories:
            rows = story_coverage_rows(info, [d for d in drafts if d.spec_id == spec_id])
            coverage_rows += [[spec_id, *row] for row in rows] if combined else rows
    if coverage_rows:
        if combined:
            coverage_headers, coverage_widths = ["Spec Id", *coverage_headers], [12, *coverage_widths]
        tables.append(ReportTable("Story Coverage", coverage_headers, coverage_rows, coverage_widths,
                                  "Coverage Status", COVERAGE_FILLS))

    if combined:
        spec_rows = []
        for spec_id in spec_ids:
            info = mapper.specs.get(spec_id)
            meta = info.meta if info else {}
            c = Counter(d.status for d in drafts if d.spec_id == spec_id)
            total = sum(c.values())
            spec_rows.append([spec_id, mapper.name_for(spec_id), meta.get("title", ""), meta.get("status", ""),
                              meta.get("owner", ""), meta.get("priority", ""), meta.get("phase", ""),
                              info.acceptance_owner if info else "", len(info.stories) if info else 0, total,
                              f"{c['Passed'] / total:.0%}" if total else "",
                              info.path if info else "No spec directory matches this id"])
        tables.append(ReportTable("Spec Info",
                                  ["Spec Id", "Spec Name", "Title", "Status", "Owner", "Priority", "Phase",
                                   "Acceptance Owner", "User Stories", "Test Cases", "Pass Rate", "Spec Path"],
                                  spec_rows, [12, 40, 40, 12, 18, 10, 10, 20, 12, 11, 10, 45]))
        tables.append(ReportTable("Execution", ["Field", "Value"],
                                  [["Specs", ", ".join(spec_ids)], ["Execution Stamp", stamp],
                                   ["Execution Scope", scope]], [22, 80]))
    else:
        spec_id = spec_ids[0]
        info = mapper.specs.get(spec_id)
        if info:
            meta = info.meta
            spec_rows = [["Spec Id", spec_id], ["Spec Name", info.dir_name], ["Title", meta.get("title", "")],
                         ["Status", meta.get("status", "")], ["Owner", meta.get("owner", "")],
                         ["Priority", meta.get("priority", "")], ["Phase", meta.get("phase", "")],
                         ["Dependencies", meta.get("dependencies", "")],
                         ["Acceptance Owner", info.acceptance_owner], ["Spec Path", info.path],
                         ["User Stories", str(len(info.stories))]]
        else:
            spec_rows = [["Spec Id", spec_id], ["Spec Name", mapper.name_for(spec_id)],
                         ["Note", "No spec directory matches this id; see spec_overrides in the config."]]
        spec_rows += [["Execution Stamp", stamp], ["Execution Scope", scope]]
        tables.append(ReportTable("Spec Info", ["Field", "Value"], spec_rows, [22, 80]))

    headers = ["Suite", "Kind", "Group", "Source", "Specs", "Command", "Exit Code", "Duration (s)", "Status",
               "Console Log", "Started"]
    contributing = {d.suite for d in drafts}
    tables.append(ReportTable("Suites Run", headers,
                              [[meta.get(h, "") for h in headers] for meta in runs if meta["Suite"] in contributing],
                              [30, 10, 9, 45, 20, 70, 9, 11, 9, 40, 20], "Status"))
    tables.append(ReportTable("Environment", ["Item", "Value"], [list(item) for item in env], [18, 90]))
    return tables


def write_workbook(path: Path, tables: list[ReportTable]) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill

    wb = Workbook()
    active = wb.active
    if active is not None:
        wb.remove(active)
    for table in tables:
        ws = wb.create_sheet(table.title)
        ws.append(table.headers)
        for row in table.rows:
            ws.append(row)
        style_sheet(ws, table.widths)
        if table.status_column:
            column = table.headers.index(table.status_column)
            for row in ws.iter_rows(min_row=2):
                color = STATUS_FILLS.get(table.status_key(row[column].value))
                if color:
                    row[column].fill = PatternFill("solid", fgColor=color)
    wb.save(path)


# --------------------------------------------------------------------------- HTML reports

HTML_CSS = """
body{font-family:Segoe UI,Arial,sans-serif;margin:0;color:#1f2933;background:#f5f7fa}
header{background:#1F4E78;color:#fff;padding:16px 24px}
header h1{margin:0 0 4px;font-size:22px}header p{margin:0;opacity:.85}
nav{position:sticky;top:0;z-index:2;background:#fff;border-bottom:1px solid #d9e2ec;padding:8px 24px}
nav a{margin-right:16px;color:#1F4E78;text-decoration:none;font-weight:600}
main{padding:16px 24px}
.cards{display:flex;flex-wrap:wrap;gap:12px;margin-bottom:16px}
.card{background:#fff;border-radius:6px;padding:10px 16px;min-width:110px;box-shadow:0 1px 2px rgba(0,0,0,.1)}
.card b{display:block;font-size:24px}
section{background:#fff;border-radius:6px;padding:12px 16px;margin-bottom:20px;box-shadow:0 1px 2px rgba(0,0,0,.1)}
h2{font-size:18px;margin:4px 0 10px}
.wrap{overflow:auto;max-height:75vh}
table{border-collapse:collapse;font-size:13px;min-width:100%}
th{background:#1F4E78;color:#fff;text-align:left;padding:6px 8px;position:sticky;top:0;z-index:1}
td{border-bottom:1px solid #e4e7eb;padding:6px 8px;vertical-align:top;white-space:pre-wrap;overflow-wrap:anywhere}
tr:hover td{background:#f0f4f8}
input[type=search]{padding:6px 8px;width:320px;margin-bottom:8px;border:1px solid #bcccdc;border-radius:4px}
"""

HTML_JS = """
document.querySelectorAll('input[data-filter]').forEach(function(box){
  box.addEventListener('input',function(){
    var q=box.value.toLowerCase();
    document.querySelectorAll('#'+box.dataset.filter+' tbody tr').forEach(function(tr){
      tr.style.display=tr.textContent.toLowerCase().indexOf(q)>-1?'':'none';
    });
  });
});
"""

EVIDENCE_RE = re.compile(r"(raw/[^\n,;<>\"]+?\.(?:png|jpe?g|webm|zip|txt|log|xml|html))(?![\w.])",
                         re.IGNORECASE)


def html_cell(value: object) -> str:
    import html as html_lib

    from urllib.parse import quote

    text = "" if value is None else str(value)
    # Evidence and console-log paths are relative to the report folder, so make them clickable.
    parts, last = [], 0
    for match in EVIDENCE_RE.finditer(text):
        target = match.group(1)
        parts += [html_lib.escape(text[last:match.start()]),
                  f'<a href="{html_lib.escape(quote(target))}">{html_lib.escape(target)}</a>']
        last = match.end()
    parts.append(html_lib.escape(text[last:]))
    return "".join(parts)


def write_html(path: Path, spec_id: str, spec_name: str, drafts: list[Draft], tables: list[ReportTable],
               stamp: str, scope: str) -> None:
    import html as html_lib

    counts = Counter(d.status for d in drafts)
    total = sum(counts.values())
    cards = [f'<div class="card">Total<b>{total}</b></div>']
    for status in STATUSES:
        cards.append(f'<div class="card" style="border-left:6px solid #{STATUS_FILLS[status]}">'
                     f'{status}<b>{counts[status]}</b></div>')
    if total:
        cards.append(f'<div class="card">Pass Rate<b>{counts["Passed"] / total:.0%}</b></div>')

    nav, sections = [], []
    for index, table in enumerate(tables):
        anchor = f"t{index}"
        nav.append(f'<a href="#{anchor}">{html_lib.escape(table.title)}</a>')
        status_index = table.headers.index(table.status_column) if table.status_column else -1
        body = []
        for row in table.rows:
            cells = []
            for column, value in enumerate(row):
                style = ""
                if column == status_index:
                    color = STATUS_FILLS.get(table.status_key(value))
                    style = f' style="background:#{color};font-weight:600"' if color else ""
                cells.append(f"<td{style}>{html_cell(value)}</td>")
            body.append("<tr>" + "".join(cells) + "</tr>")
        search = (f'<input type="search" placeholder="Filter rows..." data-filter="{anchor}">'
                  if len(table.rows) > 10 else "")
        # Excel column widths are roughly character counts; reuse them as minimum widths.
        head = "".join(f'<th style="min-width:{min(w, 18) * 0.5:.1f}em">{html_lib.escape(h)}</th>'
                       for h, w in zip(table.headers, table.widths))
        sections.append(f'<section><h2>{html_lib.escape(table.title)}</h2>{search}<div class="wrap">'
                        f'<table id="{anchor}"><thead><tr>{head}</tr></thead>'
                        f'<tbody>{"".join(body)}</tbody></table></div></section>')

    title = f"Test Execution Report: {spec_id}"
    document = (f'<!DOCTYPE html><html lang="en"><head><meta charset="utf-8">'
                f'<meta name="viewport" content="width=device-width, initial-scale=1">'
                f"<title>{html_lib.escape(title)}</title><style>{HTML_CSS}</style></head><body>"
                f"<header><h1>{html_lib.escape(title)}</h1>"
                f"<p>{html_lib.escape(spec_name)} &middot; run {html_lib.escape(stamp)} &middot; scope "
                f"{html_lib.escape(scope)}</p></header>"
                f'<nav>{"".join(nav)}</nav><main><div class="cards">{"".join(cards)}</div>'
                f'{"".join(sections)}</main><script>{HTML_JS}</script></body></html>')
    path.write_text(document, encoding="utf-8")


# --------------------------------------------------------------------------- unittest JUnit bridge

class _JUnitResult(unittest.TextTestResult):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.records: list[Case] = []
        self._started: dict[str, float] = {}

    def startTest(self, test):
        self._started[test.id()] = time.monotonic()
        super().startTest(test)

    def _record(self, test, status: str, message: str = "") -> None:
        test_id = test.id()
        classname, _, name = test_id.rpartition(".")
        if classname.endswith("_FailedTest"):
            # Import/load failures: unittest reports the module name as the test name.
            classname, name = name, "module import"
        seconds = time.monotonic() - self._started.get(test_id, time.monotonic())
        self.records.append(Case(classname or test_id, name or test_id, status, seconds, message))

    @staticmethod
    def _format_exc(err: tuple[type[BaseException] | None, BaseException | None, Any] | Any) -> str:
        if not isinstance(err, tuple) or len(err) != 3:
            return ""
        err_type, value, tb = err
        if err_type is None or value is None:
            return ""
        return "".join(traceback.format_exception(err_type, value, tb)).strip()

    def addSuccess(self, test):
        super().addSuccess(test)
        self._record(test, "Passed")

    def addFailure(self, test, err):
        super().addFailure(test, err)
        self._record(test, "Failed", self._format_exc(err))

    def addError(self, test, err):
        super().addError(test, err)
        self._record(test, "Error", self._format_exc(err))

    def addSkip(self, test, reason):
        super().addSkip(test, reason)
        self._record(test, "Skipped", reason)

    def addExpectedFailure(self, test, err):
        super().addExpectedFailure(test, err)
        self._record(test, "Passed", "Expected failure")

    def addUnexpectedSuccess(self, test):
        super().addUnexpectedSuccess(test)
        self._record(test, "Failed", "Unexpected success")

    def addSubTest(self, test, subtest, err):
        super().addSubTest(test, subtest, err)
        if err is not None:
            err_type = err[0] if isinstance(err, tuple) and len(err) == 3 else None
            status = "Failed" if isinstance(err_type, type) and issubclass(err_type, test.failureException) else "Error"
            classname, _, name = test.id().rpartition(".")
            seconds = time.monotonic() - self._started.get(test.id(), time.monotonic())
            self.records.append(Case(classname, f"{name} {subtest}", status, seconds, self._format_exc(err)))


def run_unittest_to_junit(start_dir: str, output: str) -> int:
    """Discover and run Python unittest tests, writing a JUnit XML report."""
    suite = unittest.defaultTestLoader.discover(start_dir, pattern="test_*.py")
    result = unittest.TextTestRunner(verbosity=2, resultclass=_JUnitResult).run(suite)
    if not isinstance(result, _JUnitResult):
        return 1
    root = ET.Element("testsuites")
    xml_suite = ET.SubElement(root, "testsuite", name=start_dir, tests=str(result.testsRun))
    tags = {"Failed": "failure", "Error": "error", "Skipped": "skipped"}
    for case in result.records:
        tc = ET.SubElement(xml_suite, "testcase", classname=case.classname, name=case.name, time=f"{case.seconds:.3f}")
        if case.status in tags:
            child = ET.SubElement(tc, tags[case.status], message=first_line(case.message))
            child.text = case.message
    Path(output).parent.mkdir(parents=True, exist_ok=True)
    ET.ElementTree(root).write(output, encoding="utf-8", xml_declaration=True)
    return 0 if result.wasSuccessful() else 1


# --------------------------------------------------------------------------- CLI

def select_suites(suites: list[Suite], args: argparse.Namespace, config: dict) -> list[Suite]:
    if args.suites:
        selected = [s for s in suites if any(matches(p, s.key, s.source) for p in args.suites)]
    elif args.all:
        selected = list(suites)
    else:
        groups = args.groups or config["default_groups"]
        selected = [s for s in suites if s.group in groups]
    if args.spec:
        selected = [s for s in selected if s.specs & set(args.spec)]
    return selected


MAX_SCOPE_LENGTH = 40


def execution_scope(args: argparse.Namespace, config: dict, selected: list[Suite]) -> str:
    """File-name suffix that tells same-day executions apart (label, all, suite keys, or groups)."""
    label = re.sub(r"[^a-z0-9]+", "-", (args.label or "").lower()).strip("-")
    if label:
        scope = label
    elif args.all:
        scope = "all"
    elif args.suites:
        scope = slug(*sorted(s.key for s in selected))
        if len(scope) > MAX_SCOPE_LENGTH:
            scope = f"suites-{len(selected)}"
    else:
        scope = slug(*(args.groups or config["default_groups"]))
    return scope[:MAX_SCOPE_LENGTH].strip("-") or "run"


def main(argv: list[str] | None = None) -> int:
    global ROOT
    argv = sys.argv[1:] if argv is None else argv
    # Test runners emit symbols (e.g., check marks) that legacy Windows consoles cannot encode.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            cast_stream: Any = stream
            cast_stream.reconfigure(errors="replace")
    if argv[:1] == ["--unittest-junit"]:
        if len(argv) != 3:
            print("usage: --unittest-junit <start_dir> <output.xml>", file=sys.stderr)
            return 2
        return run_unittest_to_junit(argv[1], argv[2])

    parser = argparse.ArgumentParser(description="Discover, run, and log repository test suites to Excel or HTML.")
    parser.add_argument("--root", type=Path,
                        help="Project root to scan (default: parent of this test-support folder).")
    parser.add_argument("--config", type=Path,
                        help="Path to the JSON config (default: test-support/test-execution.config.json).")
    parser.add_argument("--groups", nargs="+", help="Suite groups to run (default: config default_groups).")
    parser.add_argument("--suites", nargs="+", metavar="KEY_OR_GLOB",
                        help="Run suites whose key or source path matches (overrides --groups).")
    parser.add_argument("--all", action="store_true", help="Run every discovered suite.")
    parser.add_argument("--spec", nargs="+", metavar="SPEC_ID",
                        help="Only suites/rows associated with the listed spec ids.")
    parser.add_argument("--combined", action="store_true",
                        help="Write one report covering every selected spec instead of one report per spec.")
    parser.add_argument("--label", metavar="TEXT",
                        help="Scope suffix for workbook and raw-log names (e.g., unit, integration, regression). "
                             "Default: all, the selected suite keys, or the selected groups.")
    parser.add_argument("--format", choices=["excel", "html", "both"], default="excel",
                        help="Report format (default: excel). 'html' writes a self-contained .html report.")
    parser.add_argument("--html", action="store_const", const="html", dest="format",
                        help="Shortcut for --format html.")
    parser.add_argument("--list", action="store_true", help="List discovered specs and suites, then exit.")
    parser.add_argument("--dry-run", action="store_true", help="Show the suites and commands that would run.")
    args = parser.parse_args(argv)

    if args.root:
        ROOT = args.root.resolve()
    config_path = args.config or (ROOT / "test-support" / "test-execution.config.json")
    if not config_path.is_absolute():
        config_path = ROOT / config_path
    if args.config is None and not config_path.is_file():
        config_path = DEFAULT_CONFIG_PATH
    config = load_config(config_path)
    repo = Repo(config)
    specs = load_specs(repo)
    mapper = SpecMapper(specs, config)
    suites = discover_suites(repo, mapper)

    if args.list:
        print("Specs:")
        for spec in specs.values():
            print(f"  {spec.spec_id:10} {spec.meta.get(config['spec_status_field'], ''):10} "
                  f"stories={len(spec.stories):<3} "
                  f"refs={len(spec.refs):<4} {spec.dir_name}")
        print("\nSuites:")
        for s in suites:
            print(f"  {s.key:48} {s.group:9} {s.kind:10} {','.join(sorted(s.specs)):20} {s.source}")
        return 0

    selected = select_suites(suites, args, config)
    if not selected:
        print("No suites selected. Use --list to see discovered suites, groups, and specs.", file=sys.stderr)
        return 2
    if args.dry_run:
        for s in selected:
            cmd = s.command(Path("<junit.xml>"))
            print(f"{s.key} [{s.group}] specs={','.join(sorted(s.specs))}\n  "
                  f"{subprocess.list2cmdline(cmd) if cmd else '(not runnable: ' + s.missing_hint + ')'}")
        return 0

    want_excel = args.format in ("excel", "both")
    want_html = args.format in ("html", "both")
    if want_excel and importlib.util.find_spec("openpyxl") is None:
        print(f"openpyxl is required: {sys.executable} -m pip install openpyxl", file=sys.stderr)
        return 2

    log_root = ROOT / config["output_dir"]
    now = datetime.now()
    stamp = now.strftime("%Y%m%d-%H%M%S")
    scope = execution_scope(args, config, selected)
    raw = log_root / "raw" / f"{stamp}-{scope}"
    raw.mkdir(parents=True, exist_ok=True)
    logger = Logger(repo, mapper, log_root, raw)

    drafts: list[Draft] = []
    runs: list[dict[str, str]] = []
    for suite in selected:
        suite_drafts, meta = logger.run(suite)
        drafts.extend(suite_drafts)
        runs.append(meta)
    if args.spec:
        drafts = [d for d in drafts if d.spec_id in args.spec]
    assign_ids(drafts)

    env = environment_info(argv)
    by_spec: dict[str, list[Draft]] = defaultdict(list)
    for draft in drafts:
        by_spec[draft.spec_id].append(draft)
    groups: list[tuple[list[str], list[Draft]]] = (
        [(sorted(by_spec), drafts)] if args.combined and by_spec
        else [([spec_id], spec_drafts) for spec_id, spec_drafts in sorted(by_spec.items())])
    reports: list[tuple[str, Path]] = []
    for spec_ids, report_drafts in groups:
        tables = report_tables(spec_ids, report_drafts, runs, mapper, env, stamp, scope)
        if len(spec_ids) > 1:
            name_part, title, subtitle = "combined", "Combined", ", ".join(spec_ids)
        else:
            name_part = title = spec_ids[0]
            subtitle = mapper.name_for(spec_ids[0])
        base = log_root / f"{stamp}-{name_part}-{scope}"
        if want_excel:
            write_workbook(base.with_suffix(".xlsx"), tables)
            reports.append(("Workbook", base.with_suffix(".xlsx")))
        if want_html:
            write_html(base.with_suffix(".html"), title, subtitle, report_drafts, tables, stamp, scope)
            reports.append(("HTML report", base.with_suffix(".html")))

    counts = Counter(d.status for d in drafts)
    print("\n=== Test execution summary ===")
    for status in STATUSES:
        print(f"{status:8} {counts[status]}")
    for label, report in reports:
        print(f"{label}: {report}")
    print(f"Raw logs: {raw}")
    return 1 if counts["Failed"] or counts["Error"] else 0


if __name__ == "__main__":
    sys.exit(main())
