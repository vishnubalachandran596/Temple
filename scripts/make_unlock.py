#!/usr/bin/env python3
"""Create a Temple Accounts unlock code: Base64(normalized device ID + secret)."""
from __future__ import annotations

import argparse
import base64
import re
import sys


def normalize_device_id(raw: str) -> str:
    hex_only = re.sub(r"[^0-9a-fA-F]", "", raw or "").lower()
    if len(hex_only) == 12:
        return ":".join(hex_only[i : i + 2] for i in range(0, 12, 2))
    return (raw or "").strip().lower()


def mint(device_id: str, secret: str) -> tuple[str, str, str]:
    phrase = (secret or "").strip()
    if not phrase:
        raise ValueError("secret key is required")
    device = normalize_device_id(device_id)
    if not device:
        raise ValueError("device id is required")
    plaintext = device + phrase
    return device, plaintext, base64.b64encode(plaintext.encode("utf-8")).decode("ascii")


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Create a Temple Accounts unlock code from a device ID and secret key."
    )
    parser.add_argument("device_id", help="MAC / device id shown on the Activate screen")
    parser.add_argument("secret", help="Unlock phrase (the private key)")
    args = parser.parse_args()
    try:
        device, plaintext, code = mint(args.device_id, args.secret)
    except ValueError as err:
        print(err, file=sys.stderr)
        return 1
    print("Device ID:", device)
    print("Plaintext:", plaintext)
    print("Unlock code:", code)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
