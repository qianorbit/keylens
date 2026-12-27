"""Install the checksum-pinned official Blood compiler for the current CI host."""

from __future__ import annotations

import hashlib
import os
from pathlib import Path
import platform
import re
import shutil
import subprocess
import sys
import tarfile
import tempfile
import urllib.request
import zipfile

VERSION = "0.0.25"
BASE = f"https://github.com/anomalyco/blood/releases/download/v{VERSION}"
# https://github.com/anomalyco/blood/releases/tag/v0.0.25
ASSETS = {
    ("linux", "x86_64"): ("linux-x86_64.tar.gz", "0c5e90877eda2a174500dbe02f37b35b0c5e771a7e60919b3eb42cb517fd7e84"),
    ("linux", "arm64"): ("linux-arm64.tar.gz", "68a0dd09f4386ee8a39c4120857e015fc94afa1830ca98341bb7a0fb294b2249"),
    ("darwin", "arm64"): ("macos-arm64.tar.gz", "d480f13c805a11a829297fd5dcc9cb0cef71fbcbbacae87725dd3edaabdbe566"),
    ("win32", "x86_64"): ("windows-x86_64.zip", "5a1b0c39c73243f5371d05e60f9f9880255f1d8e3b5069a86c4c77f4bf81b914"),
}


def main() -> None:
    machine = platform.machine().lower()
    arch = {"aarch64": "arm64", "amd64": "x86_64"}.get(machine, machine)
    selection = ASSETS.get((sys.platform, arch))
    if selection is None:
        raise SystemExit(f"No Blood {VERSION} host binary for {sys.platform}/{machine}")
    suffix, expected = selection
    asset = f"blood-{VERSION}-{suffix}"
    root = Path(tempfile.mkdtemp(prefix="keylens-blood-", dir=os.environ.get("RUNNER_TEMP")))
    archive = root / asset
    with urllib.request.urlopen(f"{BASE}/{asset}", timeout=90) as src, archive.open("wb") as dst:
        shutil.copyfileobj(src, dst)
    digest = hashlib.sha256()
    with archive.open("rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            digest.update(block)
    if digest.hexdigest() != expected:
        raise SystemExit(f"SHA-256 mismatch for {asset}: {digest.hexdigest()}")
    unpack = root / "unpacked"
    unpack.mkdir()
    if suffix.endswith(".zip"):
        with zipfile.ZipFile(archive) as zf:
            for item in zf.infolist():
                if not (unpack / item.filename).resolve().is_relative_to(unpack.resolve()):
                    raise SystemExit("Unsafe archive path")
            zf.extractall(unpack)
    else:
        with tarfile.open(archive, "r:gz") as tf:
            tf.extractall(unpack, filter="data")
    name = "blood.exe" if sys.platform == "win32" else "blood"
    candidates = [p for p in unpack.rglob(name) if p.is_file()]
    if len(candidates) != 1:
        raise SystemExit(f"Expected exactly one {name}, found {len(candidates)}")
    binary = candidates[0]
    if sys.platform != "win32":
        binary.chmod(binary.stat().st_mode | 0o111)
    version = subprocess.check_output(
        [str(binary), "--version"], text=True, env=dict(os.environ, BLOOD_TOOLCHAIN="local")
    ).strip()
    if not re.match(rf"^blood {re.escape(VERSION)}(?:\s|$)", version):
        raise SystemExit(f"Expected Blood {VERSION}, got {version}")
    if github_path := os.environ.get("GITHUB_PATH"):
        with open(github_path, "a", encoding="utf-8") as stream:
            stream.write(str(binary.parent) + "\n")
    print(f"Verified {version} from {asset} (SHA-256 {expected}); binary: {binary}")


if __name__ == "__main__":
    main()
