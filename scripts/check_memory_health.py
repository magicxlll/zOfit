#!/usr/bin/env python3
"""
zApp Standard Project Memory Health & Integrity Gate.

Enforces the 3-Tier Memory Architecture budgets, sliding-window rotation caps,
version synchronization across supported stacks, archive integrity, and anti-leak rules.
"""

from __future__ import annotations

import json
import pathlib
import re
import sys
from typing import List

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

ROOT = pathlib.Path(__file__).resolve().parent.parent

PM_PATH = ROOT / "PROJECT_MEMORY.md"
AGENTS_PATH = ROOT / "AGENTS.md"
LESSONS_PATH = ROOT / "docs" / "LESSONS_LEARNED.md"
FULL_ARCHIVE_PATH = ROOT / "docs" / "project_memory_full.md"
HANDOVER_PATH = ROOT / "docs" / "PROJECT_HANDOVER_AND_DEBUG_GUIDE.md"
ROOT_DUP_ARCHIVE = ROOT / "project_memory_full.md"

PM_MAX_BYTES = 32768
PM_WARN_BYTES = 26624
PM_MAX_LINES = 320
PM_WARN_LINES = 260

AGENTS_MAX_BYTES = 18432
AGENTS_MAX_LINES = 200

REQUIRED_SECTIONS = ["## I.", "## II.", "## III.", "## IV.", "## V.", "## VI."]

# Construct sensitive token patterns dynamically so static scanners do not trip on this script
FORBIDDEN_PATTERNS = [
    (re.compile(r"ghp" + r"_[A-Za-z0-9]{6,}"), "Potential hardcoded GitHub classic token"),
    (re.compile(r"github_pat" + r"_[A-Za-z0-9_]{6,}"), "Potential hardcoded GitHub fine-grained token"),
    (re.compile(r"gho" + r"_[A-Za-z0-9]{6,}"), "Potential hardcoded GitHub OAuth token"),
    (re.compile(r"/Volumes" + r"/"), "Hardcoded local macOS volume path inside tier 0/1 memory"),
    (re.compile(r"C:\\\\?Users" + r"\\\\?"), "Hardcoded local Windows user path inside tier 0/1 memory"),
]


def _check_links(md_path: pathlib.Path, errors: List[str]) -> int:
    text = md_path.read_text(encoding="utf-8")
    checked = 0
    for match in re.finditer(r"\[[^\]]+\]\(([^)]+)\)", text):
        target = match.group(1).strip()
        if target.startswith(("http://", "https://", "mailto:", "#")):
            continue
        if target.startswith("file://"):
            raw_path = target[len("file://") :].split("#", 1)[0]
            if not pathlib.Path(raw_path).exists():
                errors.append(f"{md_path.name}: broken file:// link -> {target}")
            checked += 1
            continue
        rel = target.split("#", 1)[0]
        if not rel:
            continue
        resolved = (md_path.parent / rel).resolve()
        if not resolved.exists():
            errors.append(f"{md_path.name}: broken relative link -> {target}")
        checked += 1
    return checked


def _check_version_ssot(header_text: str, warnings: List[str]) -> None:
    version_file = ROOT / "VERSION"
    if version_file.exists():
        ver = version_file.read_text(encoding="utf-8").strip()
        if ver and ver not in header_text:
            warnings.append(f"PROJECT_MEMORY.md header should reflect VERSION ({ver}).")
        return

    pubspecs = [ROOT / "pubspec.yaml", ROOT / "app_flutter" / "pubspec.yaml"]
    for p in pubspecs:
        if p.exists():
            txt = p.read_text(encoding="utf-8")
            m = re.search(r"^version:\s*([0-9]+\.[0-9]+\.[0-9]+)[^\n+]*\+([0-9]+)", txt, re.M)
            if m:
                semver, build_num = m.group(1), m.group(2)
                if semver not in header_text or build_num not in header_text:
                    warnings.append(
                        f"PROJECT_MEMORY.md header ({semver}+{build_num}) should stay synced with {p.relative_to(ROOT)}."
                    )
            return

    gradle_candidates = [ROOT / "app" / "build.gradle.kts"]
    for g in gradle_candidates:
        if g.exists():
            txt = g.read_text(encoding="utf-8")
            vn = re.search(r'versionName\s*=\s*"([^"]+)"', txt)
            vc = re.search(r"versionCode\s*=\s*(\d+)", txt)
            if vn and vc and (vn.group(1) not in header_text or vc.group(1) not in header_text):
                warnings.append(
                    f"PROJECT_MEMORY.md header ({vn.group(1)}+{vc.group(1)}) should stay synced with {g.relative_to(ROOT)}."
                )
            return

    debug_manifest = ROOT / "dist" / "version-debug.json"
    if debug_manifest.exists():
        data = json.loads(debug_manifest.read_text(encoding="utf-8"))
        vcode = str(data.get("versionCode", ""))
        if vcode and vcode not in header_text:
            warnings.append(f"PROJECT_MEMORY.md header missing versionCode {vcode} from dist/version-debug.json.")


def main() -> int:
    errors: List[str] = []
    warnings: List[str] = []

    for required_file in (PM_PATH, AGENTS_PATH, LESSONS_PATH, FULL_ARCHIVE_PATH, HANDOVER_PATH):
        if not required_file.exists():
            errors.append(f"Missing required memory tier file: {required_file.relative_to(ROOT)}")

    if ROOT_DUP_ARCHIVE.exists():
        errors.append("Duplicate archive exists at repo root (project_memory_full.md); keep only docs/project_memory_full.md.")

    if errors:
        for e in errors:
            print(f"[FAIL] {e}")
        return 1

    pm_bytes = PM_PATH.read_bytes()
    pm_text = pm_bytes.decode("utf-8")
    pm_lines = pm_text.splitlines()

    ag_bytes = AGENTS_PATH.read_bytes()
    ag_text = ag_bytes.decode("utf-8")
    ag_lines = ag_text.splitlines()

    if len(pm_bytes) > PM_MAX_BYTES:
        errors.append(f"PROJECT_MEMORY.md exceeds {PM_MAX_BYTES} B limit ({len(pm_bytes)} B).")
    elif len(pm_bytes) > PM_WARN_BYTES:
        warnings.append(f"PROJECT_MEMORY.md approaching byte budget ({len(pm_bytes)}/{PM_MAX_BYTES} B).")

    if len(pm_lines) > PM_MAX_LINES:
        errors.append(f"PROJECT_MEMORY.md exceeds {PM_MAX_LINES} lines limit ({len(pm_lines)} lines).")
    elif len(pm_lines) > PM_WARN_LINES:
        warnings.append(f"PROJECT_MEMORY.md approaching line budget ({len(pm_lines)}/{PM_MAX_LINES} lines).")

    if len(ag_bytes) > AGENTS_MAX_BYTES:
        errors.append(f"AGENTS.md exceeds {AGENTS_MAX_BYTES} B limit ({len(ag_bytes)} B).")
    if len(ag_lines) > AGENTS_MAX_LINES:
        errors.append(f"AGENTS.md exceeds {AGENTS_MAX_LINES} lines limit ({len(ag_lines)} lines).")

    for heading in REQUIRED_SECTIONS:
        if heading not in pm_text:
            errors.append(f"PROJECT_MEMORY.md missing required section heading: {heading}")

    buoc_headings = re.findall(r"^### .*BƯỚC \d+", pm_text, re.M)
    if len(buoc_headings) > 5:
        errors.append(f"PROJECT_MEMORY.md Section III has {len(buoc_headings)} sprints (max 5). Rotate oldest to docs/project_memory_full.md.")

    try:
        iv_idx = pm_text.index("## IV.")
        v_idx = pm_text.index("## V.")
        sec4_text = pm_text[iv_idx:v_idx]
    except ValueError:
        sec4_text = ""
        errors.append("Unable to isolate Section IV in PROJECT_MEMORY.md.")

    hot_lesson_nums = [int(m.group(1)) for m in re.finditer(r"^(\d+)\.\s+\*\*", sec4_text, re.M)]
    if len(hot_lesson_nums) > 15:
        errors.append(f"PROJECT_MEMORY.md Section IV has {len(hot_lesson_nums)} hot lessons (max 15).")
    if not hot_lesson_nums:
        errors.append("PROJECT_MEMORY.md Section IV contains 0 lesson entries.")

    _check_version_ssot("\n".join(pm_lines[:15]), warnings)

    lessons_archive_text = LESSONS_PATH.read_text(encoding="utf-8")
    archive_nums = {int(m.group(1)) for m in re.finditer(r"^(\d+)\.\s+\*\*", lessons_archive_text, re.M)}
    for n in hot_lesson_nums:
        if n not in archive_nums:
            errors.append(f"Hot lesson #{n} in PROJECT_MEMORY.md is missing from docs/LESSONS_LEARNED.md.")

    checked_pm_links = _check_links(PM_PATH, errors)
    checked_ag_links = _check_links(AGENTS_PATH, errors)

    for label, text in (("PROJECT_MEMORY.md", pm_text), ("AGENTS.md", ag_text), ("docs/LESSONS_LEARNED.md", lessons_archive_text)):
        for rx, msg in FORBIDDEN_PATTERNS:
            m = rx.search(text)
            if m:
                errors.append(f"{label}: {msg} (matched `{m.group(0)[:20]}...`)")

    for w in warnings:
        print(f"[WARN] {w}")
    for e in errors:
        print(f"[FAIL] {e}")

    if errors:
        return 1

    print(
        f"[OK] Memory health passed: PROJECT_MEMORY.md={len(pm_bytes)}B/{len(pm_lines)}L "
        f"({len(buoc_headings)} BƯỚC, {len(hot_lesson_nums)} hot lessons), "
        f"AGENTS.md={len(ag_bytes)}B/{len(ag_lines)}L, links={checked_pm_links + checked_ag_links} OK."
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
