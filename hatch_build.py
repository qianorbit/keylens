"""KeyLens 的 Hatchling 自定义构建钩子（仅作用于 wheel 目标）。"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import sysconfig
import tempfile

from hatchling.builders.hooks.plugin.interface import BuildHookInterface

# Blood 包的限定入口名（由 native/ 提供），编译为 cdylib。
_BLOOD_ENTRY = "keylens_native.keylens_abi_version"


class KeylensBuildHook(BuildHookInterface):
    """用 Blood 编译原生库并装配平台相关 wheel。

    - 编译工作目录为 native/；
    - 产物输出到临时目录，再 force_include 到平台库名；
    - wheel 标记为非纯 Python；发行平台标签可由 CI 精确指定。
    """

    def initialize(self, version: str, build_data: dict) -> None:
        blood = self._find_blood()

        native_dir = os.path.join(self.root, "native")
        if not os.path.isdir(native_dir):
            raise RuntimeError(f"未找到 native/ 目录：{native_dir}")

        tmp_dir = tempfile.mkdtemp(prefix="keylens-build-")
        self._tmp_dir = tmp_dir
        suffix = {"linux": ".so", "darwin": ".dylib", "win32": ".dll"}.get(sys.platform)
        if suffix is None:
            raise RuntimeError(f"不支持的原生库平台：{sys.platform}")
        library_name = f"_libkeylens{suffix}"
        library_path = os.path.join(tmp_dir, library_name)
        header_path = os.path.join(tmp_dir, "_libkeylens.h")

        cmd = [
            blood,
            "build",
            _BLOOD_ENTRY,
            "--release",
            "--emit",
            "cdylib",
        ]
        target = os.environ.get("KEYLENS_BLOOD_TARGET")
        if target:
            cmd.extend(["--target", target])
        cmd.extend([
            "--emit-header",
            header_path,
            "-o",
            library_path,
        ])
        result = subprocess.run(cmd, cwd=native_dir, capture_output=True, text=True)
        if result.returncode != 0:
            shutil.rmtree(tmp_dir, ignore_errors=True)
            self._tmp_dir = None
            raise RuntimeError(
                f"blood 编译失败（退出码 {result.returncode}）：\n"
                f"{(result.stderr or result.stdout).strip()}"
            )

        # -o 必须在指定路径落地共享库；未生成则明确报错，
        # 不回退打包任何旧库或无关文件。
        if not os.path.isfile(library_path):
            shutil.rmtree(tmp_dir, ignore_errors=True)
            self._tmp_dir = None
            raise RuntimeError(
                f"blood 编译后未在 -o 指定路径生成共享库：{library_path}"
            )

        platform_tag = os.environ.get("KEYLENS_WHEEL_PLATFORM_TAG")
        if not platform_tag:
            platform_tag = sysconfig.get_platform().replace("-", "_").replace(".", "_")
        if not platform_tag or any(char not in "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_" for char in platform_tag):
            raise RuntimeError(f"无效的 wheel platform tag：{platform_tag!r}")
        build_data["pure_python"] = False
        build_data["tag"] = f"py3-none-{platform_tag}"
        build_data.setdefault("force_include", {})[library_path] = f"keylens/{library_name}"

    def finalize(self, version: str, build_data: dict, artifact_path: str) -> None:
        tmp_dir = getattr(self, "_tmp_dir", None)
        if tmp_dir:
            shutil.rmtree(tmp_dir, ignore_errors=True)
            self._tmp_dir = None

    @staticmethod
    def _find_blood() -> str:
        env_blood = os.environ.get("BLOOD")
        if env_blood:
            if os.path.isfile(env_blood) and os.access(env_blood, os.X_OK):
                return env_blood
            resolved = shutil.which(env_blood)
            if resolved:
                return resolved
        resolved = shutil.which("blood")
        if resolved:
            return resolved
        home_blood = os.path.expanduser("~/.blood/bin/blood")
        if os.path.isfile(home_blood) and os.access(home_blood, os.X_OK):
            return home_blood
        raise RuntimeError(
            "未找到 blood 可执行文件（已尝试：BLOOD 环境变量、PATH 中的 blood、~/.blood/bin/blood）"
        )
