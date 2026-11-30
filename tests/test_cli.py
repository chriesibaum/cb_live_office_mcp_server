import pytest

from cb_live_office_mcp_server import __version__
from cb_live_office_mcp_server.cli import main


def test_version(capsys):
    with pytest.raises(SystemExit) as exited:
        main(["--version"])
    assert exited.value.code == 0
    assert __version__ in capsys.readouterr().out


def test_command_required():
    with pytest.raises(SystemExit) as exited:
        main([])
    assert exited.value.code == 2
