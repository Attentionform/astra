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


def build(tmp_path, target, astra, validator):
    done = subprocess.run([sys.executable, str(SCRIPT), "--target", target, "--astra", str(astra), "--validator", str(validator), "--out", str(tmp_path / "dist")], capture_output=True, text=True)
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
    assert f"attentionform_astra/_bin/astra{suffix}" in names and f"attentionform_astra/_bin/ooxml-validator{suffix}" in names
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
    wheel = build(tmp_path, HOST, astra, validator)
    env_dir = tmp_path / "venv"
    subprocess.run([sys.executable, "-m", "venv", str(env_dir)], check=True)
    python = env_dir / "bin" / "python"
    subprocess.run([str(python), "-m", "pip", "install", "--no-index", "--no-deps", "-q", str(wheel)], check=True)
    # The venv must import the installed wheel, not the source tree that the caller may have on PYTHONPATH.
    clean_env = {k: v for k, v in os.environ.items() if k not in ("ASTRA_BIN", "PYTHONPATH")}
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
