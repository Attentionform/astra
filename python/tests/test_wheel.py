"""The wheel (row 44): built from a program and a validator, installed in an empty environment, it finds the program inside itself."""
import os
import platform
import stat
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "build_wheel.py"
HOST = {("Linux", "x86_64"): "linux-x64", ("Linux", "aarch64"): "linux-arm64", ("Darwin", "x86_64"): "darwin-x64", ("Darwin", "arm64"): "darwin-arm64",
        ("Windows", "AMD64"): "win32-x64", ("Windows", "ARM64"): "win32-arm64"}.get((platform.system(), platform.machine()))


def build(tmp_path, target, astra, validator, *extra):
    done = subprocess.run([sys.executable, str(SCRIPT), "--target", target, "--astra", str(astra), "--validator", str(validator), "--out", str(tmp_path / "dist"), *[a for e in extra for a in ("--extra", str(e))]], capture_output=True, text=True)
    assert done.returncode == 0, done.stderr
    return Path(done.stdout.strip().splitlines()[-1])


def stubs(tmp_path, command):
    """A stand-in for the standalone program: it answers the worker protocol by running the real one."""
    if os.name == "nt":
        pytest.skip("the stub is a shell script")
    astra = tmp_path / "astra"
    astra.write_text("#!/bin/sh\nexec " + " ".join(f"'{c}'" for c in command) + ' "$@"\n')
    astra.chmod(0o755)
    validator = tmp_path / "ooxml-validator"
    validator.write_text("not a real validator\n")
    return astra, validator


@pytest.mark.parametrize("target", ["linux-x64", "linux-arm64", "darwin-x64", "darwin-arm64", "win32-x64", "win32-arm64"])
def test_each_target_gets_its_platform_tag_and_carries_both_programs(tmp_path, target):
    program = tmp_path / "p"
    program.write_bytes(b"x")
    wheel = build(tmp_path, target, program, program)
    expected = {"linux-x64": "manylinux_2_28_x86_64", "linux-arm64": "manylinux_2_28_aarch64", "darwin-x64": "macosx_13_0_x86_64", "darwin-arm64": "macosx_13_0_arm64",
                "win32-x64": "win_amd64", "win32-arm64": "win_arm64"}[target]
    assert wheel.name.endswith(f"-py3-none-{expected}.whl"), wheel.name
    suffix = ".exe" if target.startswith("win32") else ""
    names = zipfile.ZipFile(wheel).namelist()
    assert f"attentionform_astra/_bin/astra{suffix}" in names and not any("ooxml-validator" in n for n in names)
    (other,) = wheel.parent.glob("attentionform_astra_validator-*.whl")
    assert other.name.endswith(f"-py3-none-{expected}.whl"), other.name
    assert f"attentionform_astra_validator/_bin/ooxml-validator{suffix}" in zipfile.ZipFile(other).namelist()
    metadata = next(n for n in names if n.endswith(".dist-info/METADATA"))
    version = other.name.split("-")[1]
    assert f"Requires-Dist: attentionform-astra-validator=={version}" in zipfile.ZipFile(wheel).read(metadata).decode()
    assert "attentionform_astra/_tools.json" in names and "attentionform_astra/py.typed" in names
    assert not any(n.startswith("tests/") or n.startswith("scripts/") for n in names)


def test_a_pure_wheel_has_no_program(tmp_path):
    done = subprocess.run([sys.executable, str(SCRIPT), "--target", "none", "--out", str(tmp_path)], capture_output=True, text=True)
    assert done.returncode == 0, done.stderr
    wheel = Path(done.stdout.strip().splitlines()[-1])
    assert wheel.name.endswith("-py3-none-any.whl")
    assert not any("_bin/" in n for n in zipfile.ZipFile(wheel).namelist())


@pytest.mark.skipif(HOST is None or os.name == "nt", reason="needs a supported unix host")
def test_installed_in_an_empty_environment_it_uses_the_program_inside_the_wheel(tmp_path, command, monkeypatch):
    astra, validator = stubs(tmp_path, command)
    # The validator here is a stand-in, so the program records what it was told and then gets back what it had: the worker must name the
    # installed validator package to the program in the wheel.
    real = os.environ.get("OOXML_VALIDATOR_CLI")
    if not real:
        try:
            from attentionform_astra_validator import binary_path
            real = str(binary_path() or "")
        except ImportError:
            real = ""
    told = tmp_path / "told"
    restore = f"export OOXML_VALIDATOR_CLI='{real}'" if real else "unset OOXML_VALIDATOR_CLI"
    astra.write_text(astra.read_text().replace("#!/bin/sh\n", f"#!/bin/sh\nprintf '%s' \"$OOXML_VALIDATOR_CLI\" > '{told}'\n{restore}\n"))
    wheel = build(tmp_path, HOST, astra, validator)
    env_dir = tmp_path / "venv"
    subprocess.run([sys.executable, "-m", "venv", str(env_dir)], check=True)
    python = env_dir / "bin" / "python"
    subprocess.run([str(python), "-m", "pip", "install", "--no-index", "--find-links", str(wheel.parent), "-q", str(wheel)], check=True)
    # The venv must import the installed wheel, not the source tree that the caller may have on PYTHONPATH.
    clean_env = {k: v for k, v in os.environ.items() if k not in ("ASTRA_BIN", "PYTHONPATH", "OOXML_VALIDATOR_CLI")}
    installed = subprocess.run([str(python), "-c", "from attentionform_astra import _binary; p=_binary.bundled_binary(); print(p, p.stat().st_mode & 0o111)"], capture_output=True, text=True, cwd=tmp_path, env=clean_env)
    assert installed.returncode == 0, installed.stderr
    path, mode = installed.stdout.split()
    assert "site-packages/attentionform_astra/_bin/astra" in path and int(mode) != 0
    script = (
        "import os, sys\n"
        "from attentionform_astra import Astra\n"
        f"with Astra(roots=[{str(tmp_path)!r}]) as a, a.create(markdown='From the wheel\\n') as d:\n"
        "    print('OK' if 'From the wheel' in d.inspect() else 'NO')\n"
    )
    env = clean_env
    ran = subprocess.run([str(python), "-c", script], capture_output=True, text=True, env=env, cwd=tmp_path)
    assert ran.stdout.strip() == "OK", ran.stderr
    assert "site-packages/attentionform_astra_validator/_bin/ooxml-validator" in told.read_text()
    # Only the program inside the wheel is told where the installed validator is, and a variable that is set stays.
    probe = (
        "from attentionform_astra import _binary as b\n"
        "bundled = str(b.bundled_binary())\n"
        "print(b.bundled_validator_env(bundled, {}).get('OOXML_VALIDATOR_CLI', ''))\n"
        "print(b.bundled_validator_env(bundled, {'OOXML_VALIDATOR_CLI': 'mine'})['OOXML_VALIDATOR_CLI'])\n"
        f"print(b.bundled_validator_env({str(astra)!r}, {{}}))\n"
        # By a name found on PATH, as ASTRA_BIN=astra gives it.
        "import os\n"
        "os.environ['PATH'] = os.path.dirname(bundled) + os.pathsep + os.environ['PATH']\n"
        "print(b.bundled_validator_env('astra', {}).get('OOXML_VALIDATOR_CLI', ''))\n"
    )
    told = subprocess.run([str(python), "-c", probe], capture_output=True, text=True, env=clean_env, cwd=tmp_path)
    assert told.returncode == 0, told.stderr
    found, kept, other_program, by_name = told.stdout.splitlines()
    assert by_name == found
    assert "site-packages/attentionform_astra_validator/_bin/ooxml-validator" in found and kept == "mine" and other_program == "{}"


def test_the_validator_package_starts_at_the_version_of_the_validator():
    import json
    import re

    root = SCRIPT.parents[1]
    wanted = json.loads((root.parent / "packages" / "ooxml-validator" / "package.json").read_text(encoding="utf-8"))["validatorBinary"]["version"]
    text = (root / "validator" / "pyproject.toml").read_text(encoding="utf-8")
    assert re.search(r'(?m)^version = "(.*)"$', text).group(1) == wanted


def test_each_licence_file_goes_into_the_wheel_of_the_program_it_is_about(tmp_path):
    program = tmp_path / "p"
    program.write_bytes(b"x")
    notices = []
    for name in ("LICENSE", "THIRD_PARTY_NOTICES.md", "BUN-NOTICES.md", "BUNDLED-NOTICES.txt", "DOTNET-LICENSE.TXT"):
        (tmp_path / name).write_text(name)
        notices.append(tmp_path / name)
    wheel = build(tmp_path, "linux-x64", program, program, *notices)
    (other,) = wheel.parent.glob("attentionform_astra_validator-*.whl")

    def held(path, module):
        return {n.rsplit("/", 1)[1] for n in zipfile.ZipFile(path).namelist() if n.startswith(f"{module}/_bin/")}

    assert held(wheel, "attentionform_astra") == {"astra", "LICENSE", "THIRD_PARTY_NOTICES.md", "BUN-NOTICES.md", "BUNDLED-NOTICES.txt"}
    assert held(other, "attentionform_astra_validator") == {"ooxml-validator", "LICENSE", "THIRD_PARTY_NOTICES.md", "DOTNET-LICENSE.TXT"}
