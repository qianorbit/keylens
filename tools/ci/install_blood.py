from __future__ import annotations

import hashlib
import os
import platform
import shutil
import sys
import tarfile
import urllib.request
import zipfile
from pathlib import Path

VERSION = "0.0.22"
BASE = f"https://github.com/anomalyco/blood/releases/download/v{VERSION}"
ASSETS = {
    "blood-0.0.22-linux-x86_64.tar.gz": "f2189452575967f00d754e8a9c67dc6a915f9d8e8110b65514dcf52547e20b7b",
    "blood-0.0.22-linux-arm64.tar.gz": "2a40114ff137097ea3910351f8859762712af567d5d4387ccf92ed15071da468",
    "blood-0.0.22-macos-arm64.tar.gz": "c25990eff1787df0a1be04a66173f5f46c32d0c9c90766ec3b28a70d6f17d5c4",
    "blood-0.0.22-windows-x86_64.zip": "52292dd17861f8f33edab7b8f395e52487d184c5da01c6e2392d2cb2132cfbff",
}

def main() -> None:
    machine = platform.machine().lower()
    if sys.platform == "win32":
        asset = "blood-0.0.22-windows-x86_64.zip"
    elif sys.platform == "darwin":
        if machine not in {"arm64", "aarch64"}:
            raise SystemExit("Blood compiler release has no Intel macOS host binary; cross-build on Apple Silicon")
        asset = "blood-0.0.22-macos-arm64.tar.gz"
    elif sys.platform.startswith("linux"):
        asset = "blood-0.0.22-linux-arm64.tar.gz" if machine in {"arm64", "aarch64"} else "blood-0.0.22-linux-x86_64.tar.gz"
    else:
        raise SystemExit(f"unsupported Blood bootstrap host: {sys.platform}/{machine}")

    root = Path(os.environ.get("RUNNER_TEMP", Path.cwd())) / "keylens-blood"
    root.mkdir(parents=True, exist_ok=True)
    archive = root / asset
    urllib.request.urlretrieve(f"{BASE}/{asset}", archive)
    actual = hashlib.sha256(archive.read_bytes()).hexdigest()
    if actual != ASSETS[asset]:
        raise SystemExit(f"SHA-256 mismatch for {asset}: {actual}")
    unpack = root / "unpacked"
    unpack.mkdir(exist_ok=True)
    if asset.endswith(".zip"):
        with zipfile.ZipFile(archive) as zf:
            for item in zf.infolist():
                dest = (unpack / item.filename).resolve()
                if unpack.resolve() not in dest.parents and dest != unpack.resolve():
                    raise SystemExit("unsafe archive path")
            zf.extractall(unpack)
    else:
        with tarfile.open(archive, "r:gz") as tf:
            for item in tf.getmembers():
                dest = (unpack / item.name).resolve()
                if unpack.resolve() not in dest.parents and dest != unpack.resolve():
                    raise SystemExit("unsafe archive path")
            tf.extractall(unpack, filter="data")
    candidates = [p for p in unpack.rglob("blood" + (".exe" if sys.platform == "win32" else "")) if p.is_file()]
    if not candidates:
        raise SystemExit("official archive had no blood executable")
    binary = candidates[0]
    if sys.platform != "win32":
        binary.chmod(binary.stat().st_mode | 0o111)
    subprocess_path = str(binary)
    import subprocess
    version = subprocess.check_output([subprocess_path, "--version"], text=True).strip()
    if VERSION not in version:
        raise SystemExit(f"expected Blood {VERSION}, got {version}")
    github_path = os.environ.get("GITHUB_PATH")
    if github_path:
        with open(github_path, "a", encoding="utf-8") as stream:
            stream.write(str(binary.parent) + os.linesep)
    print(f"Verified Blood {version} SHA-256={actual}")

if __name__ == "__main__":
    main()