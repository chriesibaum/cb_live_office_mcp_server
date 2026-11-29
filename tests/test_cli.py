import pytest

from cb_live_office_mcp_server import __version__
from cb_live_office_mcp_server.cli import main


@pytest.mark.parametrize(
    "argv, item",
    [(["status"], "B11"), (["setup"], "C2/C3")],
)
def test_pending_commands_say_so(argv, item, capsys):
    assert main(argv) == 2
    assert f"backlog {item}" in capsys.readouterr().err


def test_version(capsys):
    with pytest.raises(SystemExit) as exited:
        main(["--version"])
    assert exited.value.code == 0
    assert __version__ in capsys.readouterr().out


def test_command_required():
    with pytest.raises(SystemExit) as exited:
        main([])
    assert exited.value.code == 2
