"""Guard for the CI rule (AGENTS.md "Packaging and releases").

The app build runs on pushes to `main`; versioned releases run on `release/*`
tags. Nothing runs on a schedule, on pull requests or on every branch. These
tests read the workflow files as text. No YAML library needed.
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


def _manual_tests_only(path, lines) -> bool:
    """A hand-started test workflow: workflow_dispatch only, and it must not build apps.

    This is the one workflow allowed to run from main. It exists so the suite can
    be checked before a release branch is pushed. Push, pull_request and schedule
    stay forbidden, and the file must not compile or package an app.
    """
    block = "\n".join(_on_block(lines))
    events = re.findall(r"(?m)^  ([A-Za-z0-9_]+):", block)
    if events != ["workflow_dispatch"]:
        return False
    body = "\n".join(lines)
    for banned in ("pyinstaller", "build-mac", "build-deb", "make_msix", "TempleAccounts.iss", "ditto "):
        assert banned not in body, f"{path.name}: a manual test workflow must not build ({banned})"
    assert "pytest" in body, f"{path.name}: a manual test workflow must run pytest"
    return True


# The only refs each build workflow may run from.
ALLOWED = {"build-windows.yml": ("main", "github.ref == 'refs/heads/main'"), "release.yml": ("release/", "release/")}


def test_triggers_are_limited():
    for wf in WORKFLOWS:
        lines = _lines(wf)
        if _manual_tests_only(wf, lines):
            continue
        block = _on_block(lines)
        text = "\n".join(block)
        assert block, f"{wf.name}: could not read the `on:` block"
        assert "schedule:" not in text, f"{wf.name}: scheduled runs are not allowed"
        assert "pull_request" not in text, f"{wf.name}: pull_request runs are not allowed"
        for event in ("push",):
            if re.search(rf"^\s+{event}:\s*$", text, re.M):
                m = re.search(rf"^\s+{event}:\s*\n((?:\s{{4,}}.*\n?)*)", text, re.M)
                body = m.group(1) if m else ""
                has_filter = re.search(r"(branches|tags):", body)
                assert has_filter, f"{wf.name}: `{event}` has no branches/tags filter (runs on every branch)"
                for pat in re.findall(r"""["']([^"']+)["']""", body):
                    assert pat.startswith(ALLOWED[wf.name][0]), f"{wf.name}: `{event}` filter {pat!r} is not allowed"
            elif re.search(rf"^\s+{event}:", text, re.M):
                raise AssertionError(f"{wf.name}: `{event}` must be written as a mapping with a release filter")


def test_every_job_has_ref_guard():
    for wf in WORKFLOWS:
        lines = _lines(wf)
        if _manual_tests_only(wf, lines):
            continue
        jobs = _jobs(lines)
        assert jobs, f"{wf.name}: no jobs found"
        for name, body in jobs.items():
            guard = next((ln for ln in body if re.match(r"^    if:", ln)), "")
            assert ALLOWED[wf.name][1] in guard, f"{wf.name}: job {name!r} lacks its ref `if:` guard"


def test_release_builds_do_not_run_tests():
    """Platform builds do not run the suite. Tests are the hand-started workflow only."""
    for name in ("build-windows.yml", "release.yml"):
        wf = next(p for p in WORKFLOWS if p.name == name)
        text = wf.read_text(encoding="utf-8")
        assert "pytest" not in text, f"{name} runs tests; the suite is manual only"
        jobs = _jobs(_lines(wf))
        assert "tests" not in jobs, f"{name} has a tests job"
        assert "macos" not in jobs, f"{name}: Mac apps are built locally (build-mac.sh), not in Actions"
        for platform in ("windows", "linux"):
            body = "\n".join(jobs[platform])
            assert not re.search(r"needs:.*\btests\b", body), f"{name}: {platform} waits on tests"


def test_every_job_runs_only_for_the_owner():
    for wf in WORKFLOWS:
        for name, body in _jobs(_lines(wf)).items():
            guard = next((ln for ln in body if re.match(r"^    if:", ln)), "")
            for actor in ("github.actor", "github.triggering_actor"):
                assert f"{actor} == github.repository_owner" in guard, f"{wf.name}: job {name!r} is not owner-only"
