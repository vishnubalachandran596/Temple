"""The app version comes from the release branch/tag name (scripts/version.py), never from a file in git."""
import importlib
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
import version  # noqa: E402


@pytest.mark.parametrize("ref,want", [
    ("release/1.2.0", "1.2.0"),
    ("refs/heads/release/10.0.3", "10.0.3"),
    ("refs/tags/release/1.2.0", "1.2.0"),
    ("release/1.2.0-latest", "1.2.0"),
    ("release/1.2.0_rc1", "1.2.0"),
])
def test_version_read_from_ref(ref, want):
    assert version.from_ref(ref) == want


@pytest.mark.parametrize("ref", ["", "release/next", "release/1.2", "feature/1.2.0", "release/1.2.0/x", "release/1.2.0-"])
def test_bad_ref_fails_loudly(ref):
    with pytest.raises(ValueError):
        version.from_ref(ref)


def test_stamp_and_read_back(tmp_path):
    f = tmp_path / "app_version.py"
    assert version.stamp("release/3.4.5", path=f) == "3.4.5"
    assert version.current(path=f) == "3.4.5"
    ns = {}
    exec(f.read_text(), ns)  # what app.py imports
    assert ns["VERSION"] == "3.4.5"


def test_no_version_file_or_literal_in_repo():
    assert not (ROOT / "VERSION").exists(), "the version must not be stored in the repo"
    src = (ROOT / "app.py").read_text(encoding="utf-8")
    assert 'APP_VERSION = "' not in src.replace('APP_VERSION = "dev"', "")


def test_source_run_reports_dev():
    out = subprocess.run([sys.executable, "-c", "import app; print(app.APP_VERSION)"], cwd=ROOT, capture_output=True, text=True)
    stamped = (ROOT / "app_version.py").exists()
    if not stamped:
        assert out.stdout.strip().endswith("dev"), out.stderr


def test_main_builds_have_no_version():
    assert version.from_ref("main") == version.NO_VERSION
    assert f'APP_VERSION == "{version.NO_VERSION}"' in (ROOT / "app.py").read_text(encoding="utf-8")


def test_app_ref_wins_over_the_branch_name(monkeypatch):
    monkeypatch.setenv("GITHUB_REF_NAME", "main")
    monkeypatch.setenv("APP_REF", "release/1.7.1")
    assert version.from_ref(version.default_ref()) == "1.7.1"
