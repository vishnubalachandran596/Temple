"""Guard for the CI cost rule (AGENTS.md "Packaging and releases").

This repo is private, so every Actions minute is billed (Windows 2x, macOS
10x). A workflow that triggers on main, on every branch, or on a schedule
quietly burns money (this happened once with tests.yml). These tests read
the workflow files as text and fail if any of them could run outside
`release/**` branches or `release/*` tags, or if any job lacks the guard.
No YAML library needed.
"""
import re
from pathlib import Path

WORKFLOWS = sorted((Path(__file__).resolve().parent.parent / ".github" / "workflows").glob("*.y*ml"))


def _lines(path):
    return [ln.rstrip("\n") for ln in path.read_text(encoding="utf-8").splitlines()]


def _on_block(lines):
    """Lines of the top-level `on:` mapping."""
    out, inside = [], False
    for ln in lines:
        if re.match(r"^on:\s*$", ln):
            inside = True
            continue
        if inside:
            if ln and not ln.startswith((" ", "#")):
                break
            out.append(ln)
    return out


def _jobs(lines):
    """Map job name -> its lines, for the top-level `jobs:` mapping."""
    jobs, inside, cur = {}, False, None
    for ln in lines:
        if re.match(r"^jobs:\s*$", ln):
            inside = True
            continue
        if not inside:
            continue
        m = re.match(r"^  ([A-Za-z0-9_-]+):\s*$", ln)
        if m:
            cur = m.group(1)
            jobs[cur] = []
        elif cur:
            jobs[cur].append(ln)
    return jobs


def test_workflows_exist():
    assert WORKFLOWS, "no workflows found; the guard would silently pass"


def test_triggers_are_release_only():
    for wf in WORKFLOWS:
        block = _on_block(_lines(wf))
        text = "\n".join(block)
        assert block, f"{wf.name}: could not read the `on:` block"
        assert "schedule:" not in text, f"{wf.name}: scheduled runs are not allowed"
        for event in ("push", "pull_request"):
            if re.search(rf"^\s+{event}:\s*$", text, re.M):
                m = re.search(rf"^\s+{event}:\s*\n((?:\s{{4,}}.*\n?)*)", text, re.M)
                body = m.group(1) if m else ""
                has_filter = re.search(r"(branches|tags):", body)
                assert has_filter, f"{wf.name}: `{event}` has no branches/tags filter (runs on every branch)"
                for pat in re.findall(r"""["']([^"']+)["']""", body):
                    assert pat.startswith("release/"), f"{wf.name}: `{event}` filter {pat!r} is not release/**"
            elif re.search(rf"^\s+{event}:", text, re.M):
                raise AssertionError(f"{wf.name}: `{event}` must be written as a mapping with a release filter")


def test_every_job_has_release_guard():
    for wf in WORKFLOWS:
        jobs = _jobs(_lines(wf))
        assert jobs, f"{wf.name}: no jobs found"
        for name, body in jobs.items():
            guard = next((ln for ln in body if re.match(r"^    if:", ln)), "")
            assert "release/" in guard, f"{wf.name}: job {name!r} lacks an `if:` guard on release/ refs"
