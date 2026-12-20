import shutil
import sys
from pathlib import Path

import pytest

APP_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(APP_DIR))

from sla import config, store  # noqa: E402


@pytest.fixture(scope="session")
def _template_master(tmp_path_factory) -> Path:
    dest = tmp_path_factory.mktemp("template") / "master.xlsx"
    store.init_master(config.SOURCE_XLSM, dest)
    return dest


@pytest.fixture
def master(tmp_path, _template_master) -> Path:
    dest = tmp_path / "master.xlsx"
    shutil.copy(_template_master, dest)
    return dest


@pytest.fixture
def wb(master):
    return store.load(master)
