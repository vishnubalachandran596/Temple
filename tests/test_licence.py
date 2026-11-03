from __future__ import annotations

import json
from datetime import datetime, timedelta, timezone

import pytest

from licence_helpers import Signer, b64u, load_app


@pytest.fixture()
def env():
    signer = Signer()
    app, tmp = load_app(signer)
    return signer, app, tmp


def fail(app, text, code):
    with pytest.raises(app.LicenceError) as err:
        app.verify_licence(text)
    assert err.value.code == code, err.value.message
    return err.value.message


def test_valid_key(env):
    signer, app, _ = env
    payload = app.verify_licence(signer.key(app.device_hash()))
    assert payload["lic"] == "TAB-TEST-0001"


def test_valid_key_with_line_breaks_as_in_a_lic_file(env):
    signer, app, _ = env
    key = signer.key(app.device_hash())
    assert app.verify_licence("  " + key[:30] + "\r\n" + key[30:] + "\n")["prod"] == "temple-accounts"


def test_device_hash_shape(env):
    _, app, _ = env
    h = app.device_hash()
    assert len(h) == 64 and h == h.lower() and int(h, 16) >= 0


def test_tampered_payload(env):
    signer, app, _ = env
    good = signer.key(app.device_hash())
    body, sig = good[5:].split(".")
    raw = json.loads(__import__("base64").urlsafe_b64decode(body + "=" * (-len(body) % 4)))
    raw["lic"] = "TAB-EVIL"
    forged = "VBL1-" + b64u(json.dumps(raw, separators=(",", ":"), sort_keys=True).encode()) + "." + sig
    fail(app, forged, "signature")


def test_tampered_signature(env):
    signer, app, _ = env
    good = signer.key(app.device_hash())
    body, sig = good[5:].split(".")
    flipped = ("A" if sig[0] != "A" else "B") + sig[1:]
    fail(app, "VBL1-" + body + "." + flipped, "signature")


def test_wrong_device(env):
    signer, app, _ = env
    assert "different computer" in fail(app, signer.key("0" * 64), "device")


def test_any_app_version_is_accepted(env):
    signer, app, _ = env
    # one key covers every release: a missing or different "ver" field must not matter
    assert app.verify_licence(signer.key(app.device_hash()))["prod"] == "temple-accounts"
    assert app.verify_licence(signer.key(app.device_hash(), ver="2"))["dev"] == app.device_hash()
    assert app.verify_licence(signer.key(app.device_hash(), ver="1"))["dev"] == app.device_hash()


def test_wrong_product(env):
    signer, app, _ = env
    assert "different product" in fail(app, signer.key(app.device_hash(), prod="other-app"), "product")


def test_future_iat(env):
    signer, app, _ = env
    soon = (datetime.now(timezone.utc) + timedelta(days=2)).strftime("%Y-%m-%dT%H:%M:%SZ")
    assert "future" in fail(app, signer.key(app.device_hash(), iat=soon), "future")


def test_unknown_kid(env):
    signer, app, _ = env
    assert "unknown key id" in fail(app, signer.key(app.device_hash(), kid="nope"), "kid")


def test_damaged_formats(env):
    _, app, _ = env
    for bad in ("", "hello", "VBL1-abc", "VBL1-a.b.c", "VBL1-!!!.???", "dGVzdA=="):
        fail(app, bad, "format")


def test_placeholder_config_does_not_crash():
    signer = Signer()
    app, _ = load_app(None)
    msg = fail(app, signer.key(app.device_hash()), "not_configured")
    assert "not configured" in msg
    assert app.licence_info()["configured"] is False


def test_old_base64_keys_are_rejected(env):
    import base64
    _, app, _ = env
    old = base64.b64encode(("aa:bb:cc:dd:ee:ff" + "anything").encode()).decode()
    fail(app, old, "format")


def test_activate_and_revalidate(env):
    signer, app, _ = env
    key = signer.key(app.device_hash())
    assert app.license_is_valid() is False
    app.save_license(key)
    assert app.license_is_valid() is True
    info = app.licence_info()
    assert info["activated"] and info["licenceId"] == "TAB-TEST-0001" and "key" not in info
    app._raw_id_cache = "SOME-OTHER-COMPUTER"
    app._licence_ok_cache.clear()
    assert app.license_is_valid() is False  # copied licence.json does not work elsewhere


def test_no_secret_or_private_key_in_repo():
    import subprocess
    from licence_helpers import ROOT
    files = subprocess.run(["git", "ls-files"], cwd=ROOT, capture_output=True, text=True).stdout.split()
    for name in files:
        if name.endswith((".png", ".ico", ".icns", ".zip")) or name == "tests/test_licence.py":
            continue
        path = ROOT / name
        if not path.is_file():
            continue
        text = path.read_text(encoding="utf-8", errors="ignore")
        assert "BEGIN PRIVATE KEY" not in text and "_unlock_pw" not in text and "make_unlock" not in text, name
