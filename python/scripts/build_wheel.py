#!/usr/bin/env python3
"""Builds the two wheels of one platform (row 44): the Python package with the ASTra program inside, and the validator it needs.

    python scripts/build_wheel.py --target linux-x64 --astra <astra> --validator <ooxml-validator> [--extra <notice>]... [--out dist]
    python scripts/build_wheel.py --target none [--out dist]        # one pure wheel; the user supplies the program (ASTRA_BIN)

Targets: linux-x64, linux-arm64, darwin-x64, darwin-arm64, win32-x64, win32-arm64. The program and the validator are the ones of the standalone
release archive of that system (see scripts/package-standalone.mjs); nothing is downloaded here. They are two packages because PyPI takes no file
above 100 MB: `attentionform-astra` requires `attentionform-astra-validator` of the validator's own version, so that an unchanged validator is
published once. The last line printed is the wheel of `attentionform-astra`.
"""
import argparse
import json
import re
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


# PyPI refuses a file above 100 MB; the margin leaves room to notice before a release does.
MAX_WHEEL_BYTES = 95 * 1000 * 1000
# Files of a release archive that are about the validator, or about both programs.
VALIDATOR_NOTICES = {"VALIDATOR-NOTICE", "DOTNET-LICENSE.TXT", "THIRD-PARTY-NOTICES.TXT"}
BOTH_NOTICES = {"LICENSE", "NOTICE", "THIRD_PARTY_NOTICES.md"}

SETUP = """\
from setuptools import setup
from setuptools.dist import Distribution


class BinaryDistribution(Distribution):
    def has_ext_modules(self):
        return True


setup(distclass=BinaryDistribution)
"""


def validator_version() -> str:
    package = json.loads((ROOT.parent / "packages" / "ooxml-validator" / "package.json").read_text(encoding="utf-8"))
    return package["validatorBinary"]["version"]


def edit(path: Path, old: str, new: str) -> None:
    text = path.read_text(encoding="utf-8")
    if old not in text:
        raise SystemExit(f"build_wheel: {path.name} has no line {old!r}")
    path.write_text(text.replace(old, new, 1), encoding="utf-8")


def build(work: Path, module: str, target: str, out: Path, scratch: Path) -> Path:
    """Builds the wheel of the project in ``work`` and moves it to ``out``."""
    pattern = f"{module}-*.whl"
    built = scratch / f"built-{module}"
    if target == "none":
        (work / "setup.py").write_text("from setuptools import setup\n\nsetup()\n", encoding="utf-8")
        subprocess.run([sys.executable, "setup.py", "-q", "bdist_wheel", "-d", str(built)], cwd=work, check=True)
    else:
        (work / "setup.py").write_text(SETUP, encoding="utf-8")
        subprocess.run([sys.executable, "setup.py", "-q", "bdist_wheel", "-d", str(built), "--plat-name", PLATFORM_TAGS[target]], cwd=work, check=True)
        # The shim makes the wheel platform specific (it keeps Root-Is-Purelib false); the program is not tied to a Python version: py3-none.
        raw = next(built.glob(pattern))
        subprocess.run([sys.executable, "-m", "wheel", "tags", "--python-tag", "py3", "--abi-tag", "none", "--remove", str(raw)], check=True, capture_output=True)
    wheel = next(built.glob(pattern))
    if wheel.stat().st_size > MAX_WHEEL_BYTES:
        raise SystemExit(f"build_wheel: {wheel.name} is {wheel.stat().st_size} bytes, above the limit of {MAX_WHEEL_BYTES}: PyPI takes no file above 100 MB")
    out.mkdir(parents=True, exist_ok=True)
    final = out / wheel.name
    shutil.move(str(wheel), final)
    return final


def copy_project(source: Path, work: Path) -> None:
    shutil.copytree(source, work, ignore=shutil.ignore_patterns("dist", "build", "*.egg-info", "__pycache__", ".pytest_cache", "tests", "scripts", "validator"))


def put(files: "list[tuple[str, str]]", bin_dir: Path) -> None:
    bin_dir.mkdir(parents=True, exist_ok=True)
    for source, name in files:
        shutil.copyfile(source, bin_dir / name)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--target", required=True, choices=[*PLATFORM_TAGS, "none"])
    ap.add_argument("--astra")
    ap.add_argument("--validator")
    ap.add_argument("--extra", action="append", default=[], help="a licence or notice file of the release archive (repeatable); it goes into the wheel of the program it is about")
    ap.add_argument("--out", default=str(ROOT / "dist"))
    args = ap.parse_args()
    suffix = ".exe" if args.target.startswith("win32") else ""
    out = Path(args.out).resolve()

    if args.target != "none":
        if not args.astra or not args.validator:
            print("build_wheel: --astra and --validator are required for a platform wheel", file=sys.stderr)
            return 2
        missing = next((f for f in [args.astra, args.validator, *args.extra] if not Path(f).is_file()), None)
        if missing is not None:
            print(f"build_wheel: {missing} is not a file", file=sys.stderr)
            return 2

    with tempfile.TemporaryDirectory(prefix="astra-wheel-") as tmp:
        scratch = Path(tmp)
        work = scratch / "pkg"
        copy_project(ROOT, work)
        if args.target != "none":
            version = validator_version()
            program = work / "src" / "attentionform_astra" / "_bin"
            put([(args.astra, "astra" + suffix), *[(f, Path(f).name) for f in args.extra if Path(f).name not in VALIDATOR_NOTICES]], program)
            (program / ("astra" + suffix)).chmod(0o755)
            edit(work / "pyproject.toml", "dependencies = []", f'dependencies = ["attentionform-astra-validator=={version}"]')

            other = scratch / "validator"
            copy_project(ROOT / "validator", other)
            held = other / "src" / "attentionform_astra_validator" / "_bin"
            put([(args.validator, "ooxml-validator" + suffix), *[(f, Path(f).name) for f in args.extra if Path(f).name in VALIDATOR_NOTICES | BOTH_NOTICES]], held)
            (held / ("ooxml-validator" + suffix)).chmod(0o755)
            text = (other / "pyproject.toml").read_text(encoding="utf-8")
            (other / "pyproject.toml").write_text(re.sub(r'(?m)^version = ".*"$', f'version = "{version}"', text), encoding="utf-8")
            print(build(other, "attentionform_astra_validator", args.target, out, scratch))
        print(build(work, "attentionform_astra", args.target, out, scratch))
    return 0


if __name__ == "__main__":
    sys.exit(main())
