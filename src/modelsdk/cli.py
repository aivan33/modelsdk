"""CLI entry points for ModelSDK."""

from __future__ import annotations

import click


@click.group()
def main() -> None:
    """ModelSDK — parse, check, and explain financial models."""


@main.command("parse")
def parse_cmd() -> None:
    """Output structural JSON for a workbook."""
    click.echo("not implemented yet")


@main.command("check")
def check_cmd() -> None:
    """Parse and run anomaly rules."""
    click.echo("not implemented yet")


@main.command("explain")
def explain_cmd() -> None:
    """Ask the LLM with pre-computed context."""
    click.echo("not implemented yet")
