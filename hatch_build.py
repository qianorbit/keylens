"""Hatch wheel hook: build a native Blood cdylib, never package a stale binary."""

from __future__ import annotations

import os
from pathlib import Path
import platform
import re
import shutil
import struct
import subprocess
import sys
import tempfile

from hatchling.builders.hooks.plugin.interface import BuildHookInterface

_BLOOD_ENTRY = "keylens_native.keylens_abi_version"
_TARGETS = {
    "x86_64-unknown-linux-gnu": ("linux", "linux_x86_64", ".so"),
    "aarch64-unknown-linux-gnu": ("linux", "linux_aarch64", ".so"),
    "x86_64-pc-windows-msvc": ("win32", "win_amd64", ".dll"),
    "aarch64-apple-darwin": ("darwin", "macosx_15_0_arm64", ".dylib"),
}
_NATIVE_TARGETS = {
    ("linux", "x86_64"): "x86_64-unknown-linux-gnu",
    ("linux", "arm64"): "aarch64-unknown-linux-gnu",
    ("win32", "x86_64"): "x86_64-pc-windows-msvc",
    ("darwin", "arm64"): "aarch64-apple-darwin",
}


def _compiler_version(root: Path) -> str:
    manifest = (root / "native" / "package.blood").read_text(encoding="utf-8")
    versions = re.findall(r'^\s*toolchain:\s*"(\d+\.\d+\.\d+)"\s*$', manifest, re.MULTILINE)
    if len(versions) != 1:
        raise RuntimeError("native/package.blood must pin one exact Blood toolchain")
    return versions[0]


def _find_compiler(env: dict[str, str], version: str) -> str:
    requested = env.get("BLOOD")
    path = shutil.which(requested or "blood")
    if not path and not requested:
        name = "blood.exe" if sys.platform == "win32" else "blood"
        path = shutil.which(str(Path.home() / ".blood" / "bin" / name))
    if not path:
        raise RuntimeError(
            f"Blood {version} is required to build from source. "
            "Set BLOOD to the compiler executable, or use a compatible prebuilt wheel."
        )
    path = str(Path(path).resolve())
    proc = subprocess.run([path, "--version"], env=env, text=True, capture_output=True)
    reported = (proc.stdout or proc.stderr).strip()
    if proc.returncode or not re.match(rf"^blood {re.escape(version)}(?:\s|$)", reported):
        raise RuntimeError(f"Expected Blood {version}, got {reported!r} from {path}")
    return path


class KeylensBuildHook(BuildHookInterface):
    def initialize(self, version: str, build_data: dict) -> None:
        # In particular, do not dispatch to another compiler or use host-specific
        # instruction sets when building redistributable wheels.
        env = dict(os.environ, BLOOD_TOOLCHAIN="local", BLOOD_CPU="generic")
        blood = _find_compiler(env, _compiler_version(Path(self.root)))
        arch = platform.machine().lower()
        arch = {"amd64": "x86_64", "aarch64": "arm64"}.get(arch, arch)
        target = env.get("KEYLENS_BLOOD_TARGET") or _NATIVE_TARGETS.get((sys.platform, arch))
        if target not in _TARGETS or _TARGETS[target][0] != sys.platform or struct.calcsize("P") != 8:
            raise RuntimeError(f"No KeyLens wheel target for host {sys.platform}/{arch}, target {target!r}")
        _, tag, suffix = _TARGETS[target]
        if sys.platform == "darwin":
            env["MACOSX_DEPLOYMENT_TARGET"] = "15.0"
        # auditwheel, not an environment variable, may assign a manylinux tag.
        if env.get("KEYLENS_WHEEL_PLATFORM_TAG", tag) != tag:
            raise RuntimeError(f"Wheel target {target} requires {tag!r}; use a policy audit for relabeling")
        self._stage = tempfile.TemporaryDirectory(prefix="keylens-build-")
        library_name = f"_libkeylens{suffix}"
        library = Path(self._stage.name) / library_name
        try:
            subprocess.run(
                [blood, "build", _BLOOD_ENTRY, "--release", "--target", target,
                 "--emit", "cdylib", "-o", str(library)],
                cwd=Path(self.root) / "native", env=env, check=True,
            )
            if not library.is_file():
                raise RuntimeError(f"Blood did not produce the requested library: {library}")
            build_data["pure_python"] = False
            build_data["tag"] = f"py3-none-{tag}"
            build_data.setdefault("force_include", {})[str(library)] = f"keylens/{library_name}"
        except BaseException:
            self._stage.cleanup()
            raise

    def finalize(self, version: str, build_data: dict, artifact_path: str) -> None:
        self._stage.cleanup()
