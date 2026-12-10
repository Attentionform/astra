#!/usr/bin/env python3
"""Builds the wheel of one platform: the Python package with the ASTra program and its validator inside (row 44).

    python scripts/build_wheel.py --target linux-x64 --astra <astra> --validator <ooxml-validator> [--out dist]
    python scripts/build_wheel.py --target none [--out dist]        # a pure wheel; the user supplies the program (ASTRA_BIN)

Targets: linux-x64, linux-arm64, darwin-x64, darwin-arm64, win32-x64, win32-arm64. The program and the validator are the ones of the standalone
release archive of that system (see scripts/package-standalone.mjs); nothing is downloaded here.
"""
import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent

PLATFORM_TAGS = {
    "linux-x64": "manylinux_2_28_x86_64",
    "linux-arm64": "manylinux_2_28_aarch64",
    "darwin-x64": "macosx_13_0_x86_64",
    "darwin-arm64": "macosx_13_0_arm64",
    "win32-x64": "win_amd64",
    "win32-arm64": "win_arm64",
}


SETUP = """\
from setuptools import setup
from setuptools.dist import Distribution


class BinaryDistribution(Distribution):
    def has_ext_modules(self):
        return True


setup(distclass=BinaryDistribution)
"""


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--target", required=True, choices=[*PLATFORM_TAGS, "none"])
    ap.add_argument("--astra")
    ap.add_argument("--validator")
    ap.add_argument("--extra", action="append", default=[], help="a licence or notice file of the release archive to put next to the program (repeatable)")
    ap.add_argument("--out", default=str(ROOT / "dist"))
    args = ap.parse_args()
    windows = args.target.startswith("win32")

    with tempfile.TemporaryDirectory(prefix="astra-wheel-") as tmp:
        work = Path(tmp) / "pkg"
        shutil.copytree(ROOT, work, ignore=shutil.ignore_patterns("dist", "build", "*.egg-info", "__pycache__", ".pytest_cache", "tests", "scripts"))
        bin_dir = work / "src" / "attentionform_astra" / "_bin"
        if args.target != "none":
            if not args.astra or not args.validator:
                print("build_wheel: --astra and --validator are required for a platform wheel", file=sys.stderr)
                return 2
            bin_dir.mkdir(parents=True, exist_ok=True)
            for source, name in ((args.astra, "astra"), (args.validator, "ooxml-validator")):
                if not Path(source).is_file():
                    print(f"build_wheel: {source} is not a file", file=sys.stderr)
                    return 2
                dest = bin_dir / (name + (".exe" if windows else ""))
                shutil.copyfile(source, dest)
                dest.chmod(0o755)
            for extra in args.extra:
                if not Path(extra).is_file():
                    print(f"build_wheel: {extra} is not a file", file=sys.stderr)
                    return 2
                shutil.copyfile(extra, bin_dir / Path(extra).name)
        out = Path(args.out).resolve()
        out.mkdir(parents=True, exist_ok=True)
        if args.target == "none":
            (work / "setup.py").write_text("from setuptools import setup\n\nsetup()\n", encoding="utf-8")
            subprocess.run([sys.executable, "setup.py", "-q", "bdist_wheel", "-d", str(out)], cwd=work, check=True)
        else:
            (work / "setup.py").write_text(SETUP, encoding="utf-8")
            built = Path(tmp) / "built"
            subprocess.run([sys.executable, "setup.py", "-q", "bdist_wheel", "-d", str(built), "--plat-name", PLATFORM_TAGS[args.target]], cwd=work, check=True)
            # The shim makes the wheel platform specific (it keeps Root-Is-Purelib false); the program is not tied to a Python version: py3-none.
            raw = next(built.glob("attentionform_astra-*.whl"))
            subprocess.run([sys.executable, "-m", "wheel", "tags", "--python-tag", "py3", "--abi-tag", "none", "--remove", str(raw)], check=True, capture_output=True)
            for tagged in built.glob("attentionform_astra-*.whl"):
                shutil.move(str(tagged), out / tagged.name)
    wheels = sorted(out.glob("attentionform_astra-*.whl"), key=lambda p: p.stat().st_mtime)
    print(wheels[-1])
    return 0


if __name__ == "__main__":
    sys.exit(main())
