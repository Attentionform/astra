import os
import shutil
import sys
from pathlib import Path

import pytest

try:  # an installed package (the wheel under test in CI) wins; a source checkout uses src/
    import attentionform_astra  # noqa: F401
except ImportError:
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

REPO = Path(__file__).resolve().parents[2]


def astra_command():
    """The program under test: ASTRA_BIN, the built CLI of this repository run with node, or the program inside the installed wheel."""
    env = os.environ.get("ASTRA_BIN")
    if env:
        return [env]
    cli = REPO / "packages" / "cli" / "dist" / "cli.js"
    node = shutil.which("node")
    if cli.exists() and node:
        return [node, str(cli)]
    from attentionform_astra import _binary

    bundled = _binary.bundled_binary()
    if bundled is not None:
        return [str(bundled)]
    pytest.skip("no astra program: build the packages (npm run build:packages), install a platform wheel or set ASTRA_BIN")


@pytest.fixture(scope="session")
def command():
    return astra_command()


@pytest.fixture()
def astra(tmp_path, command):
    from attentionform_astra import Astra

    with Astra(roots=[str(tmp_path)], command=command) as instance:
        instance.work = tmp_path  # type: ignore[attr-defined]
        yield instance
