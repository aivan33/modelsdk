"""Smoke tests until real tests exist."""

from modelsdk import cli


def test_cli_group_exists() -> None:
    assert cli.main.name == "main"


def test_models_import() -> None:
    from modelsdk import models  # noqa: F401

    assert hasattr(models, "ModelStructure")
