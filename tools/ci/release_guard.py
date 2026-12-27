"""Check the current release tag or the complete distribution set. Python 3.11+."""

from __future__ import annotations

import argparse
import hashlib
from pathlib import Path
import re
import tomllib


def project_version() -> str:
    with Path("pyproject.toml").open("rb") as f:
        version = tomllib.load(f)["project"]["version"]
    if not re.fullmatch(r"(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2}", version):
        raise ValueError(f"Expected a stable X.Y.Z release, not {version!r}")
    return version


def check_files(directory: Path, version: str, verify: bool) -> None:
    # Upload only the sdist, two policy-repaired Linux wheels and a Windows
    # wheel that passed the release matrix. No other file may hitch a ride.
    expected = {"manylinux_2_28_x86_64", "manylinux_2_28_aarch64", "win_amd64"}
    products = set()
    files = sorted(directory.iterdir())
    manifest = directory / "SHA256SUMS.txt"
    lines = []
    for path in files:
        if path == manifest and verify:
            continue
        if path.is_symlink() or not path.is_file():
            raise ValueError(f"Unexpected non-file: {path.name}")
        if path.name == f"keylens-{version}.tar.gz":
            product = "sdist"
        else:
            m = re.fullmatch(rf"keylens-{re.escape(version)}-py3-none-([a-z0-9_.]+)\.whl", path.name)
            if not m:
                raise ValueError(f"Unexpected release file: {path.name}")
            tags = m[1].split(".")
            matches = expected.intersection(tags)
            if len(matches) != 1:
                raise ValueError(f"Missing or ambiguous supported platform tag: {tags}")
            product = matches.pop()
            # auditwheel can add compatible manylinux aliases, but never a
            # different architecture or unrelated platform to the same wheel.
            if product == "win_amd64":
                if tags != ["win_amd64"]:
                    raise ValueError(f"Unexpected Windows tags: {tags}")
            else:
                arch = product.removeprefix("manylinux_2_28_")
                if not all(re.fullmatch(rf"manylinux(?:_[0-9]+_[0-9]+|[0-9]+)_{arch}", tag) for tag in tags):
                    raise ValueError(f"Unexpected Linux tags: {tags}")
        if product in products:
            raise ValueError(f"Duplicate release product: {product}")
        products.add(product)
        lines.append(f"{hashlib.sha256(path.read_bytes()).hexdigest()}  {path.name}\n")
    if products != expected | {"sdist"}:
        raise ValueError(f"Incomplete release set: {sorted(products)}")
    text = "".join(lines)
    if verify:
        if manifest.is_symlink() or manifest.read_text(encoding="ascii") != text:
            raise ValueError("Package checksums do not match SHA256SUMS.txt")
    else:
        with manifest.open("x", encoding="ascii", newline="\n") as f:
            f.write(text)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--ref", help="Require the exact refs/tags/vX.Y.Z checkout")
    parser.add_argument("--dist", type=Path)
    parser.add_argument("--verify", action="store_true", help="Check an existing manifest instead of creating it")
    args = parser.parse_args()
    version = project_version()
    if args.ref is not None and args.ref != f"refs/tags/v{version}":
        parser.error(f"Expected refs/tags/v{version}, got {args.ref}")
    if args.dist:
        check_files(args.dist, version, args.verify)
    print(version)
