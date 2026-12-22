import config


def test_debug_ic_is_silent_when_off(capsys, monkeypatch) -> None:
    monkeypatch.setattr(config, "DEBUGGING", False)
    assert config.debug_ic(1) is None
    assert capsys.readouterr().err == ""


def test_debug_ic_names_each_argument(capsys, monkeypatch) -> None:
    monkeypatch.setattr(config, "DEBUGGING", True)
    clip = {"times": [(1, 2)]}
    width = 4
    config.debug_ic(clip["times"], width)
    assert capsys.readouterr().err == '! DEBUG ic| clip["times"]: [(1, 2)], width: 4\n'


def test_debug_ic_returns_its_argument(capsys, monkeypatch) -> None:
    monkeypatch.setattr(config, "DEBUGGING", True)
    assert config.debug_ic(5) == 5
    assert "5" in capsys.readouterr().err
