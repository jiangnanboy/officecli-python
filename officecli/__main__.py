"""
Entry point for ``python -m officecli``.

Imports and executes the Click CLI group defined in ``commands/cli.py``,
which registers all commands including document operations, resident mode,
watch server, skills, plugins, MCP management, update checking, and more.
"""

from .commands.cli import cli

if __name__ == "__main__":
    cli()
