"""Shared helpers: a throwaway Ed25519 keypair and a signer that mimics the website.
The keypair is generated fresh on every run and never written to the repo."""
from __future__ import annotations

import base64
import json
import os
import sys
import tempfile
from datetime import datetime, timedelta, timezone
from pathlib import Path

from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))


def b64u(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode("ascii")


class Signer:
    def __init__(self, kid: str = "test-1"):
        self.kid = kid
        self.private = Ed25519PrivateKey.generate()
        self.public_b64 = base64.b64encode(self.private.public_key().public_bytes(
            serialization.Encoding.Raw, serialization.PublicFormat.Raw)).decode("ascii")

    def config_text(self, extra: dict | None = None) -> str:
        keys = {self.kid: self.public_b64}
        keys.update(extra or {})
        return json.dumps({"keys": keys})

    def key(self, dev: str, **over) -> str:
        payload = {"dev": dev, "iat": (datetime.now(timezone.utc) - timedelta(minutes=1)).strftime("%Y-%m-%dT%H:%M:%SZ"),
                   "kid": self.kid, "lic": "TAB-TEST-0001", "prod": "temple-accounts", "v": 1, "ver": "1"}
        payload.update(over)
        raw = json.dumps(payload, separators=(",", ":"), sort_keys=True).encode("utf-8")
        sig = self.private.sign(b"vb-licence/v1\n" + raw)
        return "VBL1-" + b64u(raw) + "." + b64u(sig)


def load_app(signer: Signer | None, raw_id: str = "TEST-MACHINE-ID"):
    """Import app.py with a temporary licence config and a fixed machine id."""
    tmp = Path(tempfile.mkdtemp(prefix="temple-lic-"))
    cfg = tmp / "licence_keys.json"
    cfg.write_text(signer.config_text() if signer else json.dumps({"keys": {"REPLACE_WITH_KID": "REPLACE_WITH_BASE64_RAW_32_BYTE_ED25519_PUBLIC_KEY"}}))
    os.environ["TEMPLE_LICENCE_KEYS"] = str(cfg)
    os.environ["TEMPLE_DATA_DIR"] = str(tmp / "data")
    import app
    app._data_root = None
    app.reset_licence_caches()
    app._raw_id_cache = raw_id
    return app, tmp
