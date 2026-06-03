"""
Installation system for OfficeCLI.

Provides :class:`Installer` for installing the ``officecli`` binary,
skill files for AI agents, MCP server configurations, and detecting
installed AI coding agents.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import stat
import subprocess
import sys
import textwrap
from pathlib import Path
from typing import Any, Dict, List, Optional

from ..core.exceptions import CliException

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

_OFFICECLI_HOME = Path.home() / ".officecli"
_CONFIG_DIR = _OFFICECLI_HOME / "config"
_SKILLS_DIR = _OFFICECLI_HOME / "skills"

# Known AI agent config paths.
_AGENT_CONFIGS: Dict[str, Dict[str, Any]] = {
    "claude": {
        "name": "Claude Code",
        "config_dir": Path.home() / ".claude",
        "commands_file": "commands.json",
        "settings_file": "settings.json",
        "skills_dir": Path.home() / ".claude" / "commands" / "officecli",
        "mcp_file": Path.home() / ".claude" / "claude_desktop_config.json",
        "detect_paths": [
            Path.home() / ".claude",
        ],
    },
    "cursor": {
        "name": "Cursor",
        "config_dir": Path.home() / ".cursor",
        "skills_dir": Path.home() / ".cursor" / "rules",
        "mcp_file": Path.home() / ".cursor" / "mcp.json",
        "detect_paths": [
            Path.home() / ".cursor",
        ],
    },
    "vscode": {
        "name": "Visual Studio Code",
        "config_dir": Path.home() / ".vscode",
        "skills_dir": Path.home() / ".vscode" / "officecli",
        "mcp_file": None,
        "detect_paths": [
            Path.home() / ".vscode",
            Path.home() / ".vscode-insiders",
        ],
    },
    "windsurf": {
        "name": "Windsurf",
        "config_dir": Path.home() / ".windsurf",
        "skills_dir": Path.home() / ".windsurf" / "rules",
        "mcp_file": Path.home() / ".windsurf" / "mcp.json",
        "detect_paths": [
            Path.home() / ".windsurf",
        ],
    },
    "cline": {
        "name": "Cline",
        "config_dir": Path.home() / ".cline",
        "skills_dir": Path.home() / ".cline" / "rules",
        "mcp_file": None,
        "detect_paths": [
            Path.home() / ".cline",
        ],
    },
    "lmstudio": {
        "name": "LM Studio",
        "config_dir": Path.home() / ".lmstudio",
        "skills_dir": None,
        "mcp_file": Path.home() / ".lmstudio" / "config" / "mcp.json",
        "detect_paths": [
            Path.home() / ".lmstudio",
        ],
    },
    "aider": {
        "name": "Aider",
        "config_dir": Path.home(),
        "skills_dir": None,
        "mcp_file": None,
        "detect_paths": [
            Path.home() / ".aider.conf.yml",
            Path.home() / ".aider",
        ],
    },
}

# Skill content for AI agents.
_OFFICECLI_SKILL_MD = """\
# OfficeCLI — Office Document Manipulation Skill

## Overview
OfficeCLI is a command-line tool for creating, viewing, querying, modifying,
validating, and merging DOCX, XLSX, and PPTX files.

## Installation
```bash
pip install officecli-python
```

## Core Commands

### Create
```bash
officecli create report.docx --title "My Report"
officecli create data.xlsx
officecli create slides.pptx --layout "Title and Content"
```

### View
```bash
officecli view document.docx text              # Plain text
officecli view document.docx annotated           # With path annotations
officecli view document.docx outline             # Structural outline
officecli view document.docx stats               # Document statistics
officecli view document.docx issues              # Find problems
officecli view document.docx html                # HTML preview
officecli view document.xlsx text --cols "A,C,E" # Filter columns
```

### Query & Get
```bash
officecli get document.docx /body/p[1]           # Get element by path
officecli get document.pptx /slide[1] --depth 2  # Get with children
officecli query document.docx "paragraph[style=Heading1]"  # CSS-like query
officecli query document.xlsx "cell[type=formula]"
officecli query document.pptx "shape"
```

### Modify
```bash
officecli set document.docx /body/p[1]/r[1] --prop bold=true --prop font=Arial
officecli add document.docx /body --type paragraph --prop text="Hello World"
officecli remove document.docx /body/p[3]
officecli move document.pptx /slide[1]/shape[2] --to /slide[2] --index 1
officecli swap document.docx /body/p[1] /body/p[2]
```

### Batch & Template
```bash
officecli batch document.docx --input operations.json
officecli merge template.docx output.docx '{"name": "John"}'
officecli dump document.docx > document_dump.json
```

### Validate
```bash
officecli validate document.docx
```

### Advanced
```bash
officecli raw document.docx "//w:p[1]"           # View raw XML
officecli raw-set document.docx --xpath "//w:p[1]" --action append --xml '<w:r><w:t>New</w:t></w:r>'
officecli config autoUpdate true                 # Settings
```

## Path Reference

### DOCX
```
/                         Document root
/body                    Body element
/body/p[N]               Nth paragraph (1-based)
/body/p[N]/r[M]          Mth run in paragraph N
/body/tbl[N]             Nth table
/body/tbl[N]/tr[M]/tc[K] Table cell at row M, column K
/headers/header[N]       Nth header
/footers/footer[N]       Nth footer
/styles                  Style definitions
/sections/section[N]     Nth section
/document                Document properties
```

### XLSX
```
/                         Workbook root
/sheet[N]                 Nth sheet (1-based)
/sheet[N]/cell[A1]        Cell by A1 reference
/sheet[N]/row[M]          Mth row
/sheet[N]/col[A]          Column by letter
```

### PPTX
```
/                         Presentation root
/slide[N]                 Nth slide (1-based)
/slide[N]/shape[M]        Mth shape on slide N
/slide[N]/table[T]        Tth table
/slide[N]/chart[C]        Cth chart
/slide[N]/picture[P]      Pth picture
/slide[N]/group[G]        Gth group shape
```

## Common Properties

### Text Formatting (DOCX, PPTX, XLSX)
- `bold` (bool), `italic` (bool), `underline` (bool), `strike` (bool)
- `font` (str), `size` (str e.g. "14pt"), `color` (str e.g. "FF0000")
- `highlight` (str: "yellow", "green", etc.)

### Shape Properties (PPTX)
- `left` (int), `top` (int), `width` (int), `height` (int)
- `fill` (str color), `rotation` (int degrees)
- `text` (str)

### Cell Properties (XLSX)
- `value` (any), `formula` (str), `number_format` (str)
- `bold`, `italic`, `font`, `size`, `color`

## JSON Output
Add `--json` flag to any command for machine-readable JSON output:
```bash
officecli view document.docx stats --json
officecli get document.docx /body/p[1] --json
```

## Tips
- Use `officecli validate` before committing changes to catch issues early
- Use `officecli dump` to export a full document tree for backup
- Use `officecli batch` to apply many changes in a single operation
- Use `officecli merge` for template-based document generation
"""


# ---------------------------------------------------------------------------
# Installer
# ---------------------------------------------------------------------------

class Installer:
    """Handles installation of OfficeCLI components.

    Manages binary installation, skill files, MCP server configs, and
    agent detection.
    """

    def install_binary(self) -> Dict[str, Any]:
        """Install the ``officecli`` executable to the user's PATH.

        Creates a wrapper script that invokes ``python -m officecli`` and
        places it in a standard bin directory.

        Returns:
            Dict with installation details.
        """
        # Determine target bin directory.
        bin_dir = self._get_bin_dir()

        if bin_dir is None:
            raise CliException(
                "Cannot determine a suitable bin directory for installation.",
                code="install_error",
                suggestion="Manually create a symlink: ln -s $(which python) /usr/local/bin/officecli",
            )

        # Create bin directory if needed.
        bin_path = Path(bin_dir)
        bin_path.mkdir(parents=True, exist_ok=True)

        # Determine Python executable path.
        python_path = sys.executable

        # Create wrapper script.
        target = bin_path / "officecli"
        if sys.platform == "win32":
            target = bin_path / "officecli.exe"

        wrapper = textwrap.dedent(f"""\
            #!/usr/bin/env python3
            \"\"\"OfficeCLI wrapper — installed by officecli install binary.\"\"\"
            import sys
            import os
            os.environ.setdefault("OFFICECLI_INSTALLED", "1")
            sys.argv[0] = os.path.join(os.path.dirname(__file__), "officecli")
            from officecli.commands.cli import cli
            if __name__ == "__main__":
                cli()
        """)

        try:
            target.write_text(wrapper, encoding="utf-8")
            # Make executable (Unix).
            if sys.platform != "win32":
                target.chmod(target.stat().st_mode | stat.S_IEXEC | stat.S_IXGRP | stat.S_IXOTH)

            # Verify installation.
            in_path = self._is_in_path(bin_dir)

            return {
                "success": True,
                "installed_to": str(target),
                "bin_dir": str(bin_dir),
                "python": python_path,
                "in_path": in_path,
                "note": (
                    f"Installed to {target}. "
                    f"PATH {'includes' if in_path else 'does not include'} {bin_dir}."
                    + (f" Add {bin_dir} to your PATH." if not in_path else "")
                ),
            }
        except OSError as exc:
            raise CliException(
                f"Failed to install binary: {exc}",
                code="permission_denied",
                suggestion=f"Try running with appropriate permissions or choose a different directory.",
            )

    def install_skills(self, target: str = "all") -> Dict[str, Any]:
        """Install skill files for AI coding agents.

        Args:
            target: Agent name or ``"all"`` for all agents.
                    Valid: claude, cursor, vscode, windsurf, cline, all.

        Returns:
            Dict with installation results per agent.
        """
        results: Dict[str, Any] = {"success": True, "installed": [], "skipped": [], "errors": []}

        targets = list(_AGENT_CONFIGS.keys()) if target == "all" else [target.strip().lower()]

        for agent_name in targets:
            agent = _AGENT_CONFIGS.get(agent_name)
            if agent is None:
                results["errors"].append({
                    "agent": agent_name,
                    "message": f"Unknown agent: {agent_name}",
                })
                continue

            try:
                self._install_skill_for_agent(agent_name, agent)
                results["installed"].append(agent_name)
            except Exception as exc:
                results["errors"].append({
                    "agent": agent_name,
                    "message": str(exc),
                })

        results["success"] = len(results["errors"]) == 0
        return results

    def install_mcp(self, target: str) -> Dict[str, Any]:
        """Install MCP server configuration for an AI agent.

        Args:
            target: Agent name (claude, cursor, vscode, lmstudio).

        Returns:
            Dict with installation result.
        """
        agent = _AGENT_CONFIGS.get(target.lower())
        if agent is None:
            raise CliException(
                f"Unknown agent: {target}",
                code="not_found",
                suggestion=f"Supported agents: {', '.join(_AGENT_CONFIGS.keys())}",
            )

        mcp_file = agent.get("mcp_file")
        if mcp_file is None:
            raise CliException(
                f"MCP configuration not supported for {agent['name']}.",
                code="unsupported_type",
            )

        mcp_path = Path(mcp_file)
        mcp_path.parent.mkdir(parents=True, exist_ok=True)

        # MCP server configuration.
        python_path = sys.executable
        mcp_config = {
            "mcpServers": {
                "officecli": {
                    "command": python_path,
                    "args": ["-m", "officecli.core.mcp_server"],
                    "env": {
                        "OFFICECLI_MCP": "1",
                    },
                }
            }
        }

        # Load existing config and merge.
        existing_config: Dict[str, Any] = {}
        if mcp_path.is_file():
            try:
                with open(mcp_path, "r", encoding="utf-8") as f:
                    existing_config = json.load(f)
            except (json.JSONDecodeError, OSError):
                pass

        # Merge: add or update the officecli server entry.
        if "mcpServers" not in existing_config:
            existing_config["mcpServers"] = {}
        existing_config["mcpServers"]["officecli"] = mcp_config["mcpServers"]["officecli"]

        with open(mcp_path, "w", encoding="utf-8") as f:
            json.dump(existing_config, f, indent=2, ensure_ascii=False)

        return {
            "success": True,
            "agent": target,
            "config_file": str(mcp_path),
            "message": f"MCP server config installed for {agent['name']} at {mcp_path}",
        }

    def check_installation(self) -> Dict[str, Any]:
        """Check OfficeCLI installation status.

        Returns:
            Dict with installation health information.
        """
        checks: Dict[str, Any] = {
            "version": self._get_version(),
            "python": sys.executable,
            "python_version": f"{sys.version_info.major}.{sys.version_info.minor}.{sys.version_info.micro}",
            "platform": sys.platform,
            "binary_in_path": self._check_binary_in_path(),
            "home_dir": str(_OFFICECLI_HOME),
            "config_exists": _CONFIG_DIR.exists(),
            "agents": self.detect_agents(),
        }

        # Check dependencies.
        checks["dependencies"] = self._check_dependencies()

        return checks

    def detect_agents(self) -> List[Dict[str, Any]]:
        """Detect installed AI coding agents on the system.

        Checks for known configuration directories and executable files.

        Returns:
            List of detected agent info dicts.
        """
        detected: List[Dict[str, Any]] = []

        for agent_name, agent_info in _AGENT_CONFIGS.items():
            found = False
            evidence: List[str] = []

            for detect_path in agent_info.get("detect_paths", []):
                p = Path(detect_path)
                if p.exists():
                    found = True
                    evidence.append(str(p))

            # Also check for the agent's CLI executable.
            exe_names = {
                "claude": ["claude"],
                "cursor": ["cursor"],
                "vscode": ["code", "code-insiders"],
                "windsurf": ["windsurf"],
                "cline": None,
                "lmstudio": ["lm-studio"],
                "aider": ["aider"],
            }
            exe_list = exe_names.get(agent_name)
            if exe_list:
                for exe in exe_list:
                    if self._command_exists(exe):
                        found = True
                        evidence.append(f"executable: {exe}")

            if found:
                detected.append({
                    "name": agent_name,
                    "display_name": agent_info["name"],
                    "evidence": evidence,
                })

        return detected

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _install_skill_for_agent(self, agent_name: str, agent_info: Dict[str, Any]) -> None:
        """Install skill file for a specific agent."""
        skills_dir = agent_info.get("skills_dir")

        if skills_dir is None:
            raise CliException(
                f"Skills not supported for {agent_info['name']}.",
                code="unsupported_type",
            )

        skills_path = Path(skills_dir)
        skills_path.mkdir(parents=True, exist_ok=True)

        # Determine file name based on agent.
        if agent_name == "claude":
            # Claude uses commands directory with .md files.
            skill_file = skills_path / "officecli.md"
            content = textwrap.dedent(f"""\
                ---
                description: OfficeCLI - Create, view, query, and modify Office documents (DOCX, XLSX, PPTX)
                allowed-tools: Bash, Read, Write, Glob, Grep
                ---
                {_OFFICECLI_SKILL_MD}
            """)
        elif agent_name in ("cursor", "windsurf", "cline"):
            # These use rules/skills as .mdc or .md files.
            skill_file = skills_path / "officecli.mdc"
            content = textwrap.dedent(f"""\
                ---
                description: OfficeCLI - Office document manipulation
                globs: **/*.{docx,xlsx,pptx}
                ---
                {_OFFICECLI_SKILL_MD}
            """)
        else:
            skill_file = skills_path / "officecli.md"
            content = _OFFICECLI_SKILL_MD

        skill_file.write_text(content, encoding="utf-8")

    @staticmethod
    def _get_bin_dir() -> Optional[str]:
        """Determine the best bin directory for wrapper installation."""
        candidates: List[str] = []

        if sys.platform == "win32":
            # Windows: user-local bin or Scripts directory.
            candidates.extend([
                str(Path.home() / "AppData" / "Local" / "Programs" / "OfficeCLI" / "bin"),
                str(Path(sys.prefix) / "Scripts"),
            ])
        else:
            # Unix-like: standard user-local bin directories.
            candidates.extend([
                str(Path.home() / ".local" / "bin"),
                str(Path.home() / "bin"),
                "/usr/local/bin",
            ])

        # Also check if we're in a virtual environment.
        if sys.prefix != sys.base_prefix:
            candidates.insert(0, str(Path(sys.prefix) / "bin"))

        # Return the first writable candidate.
        for candidate in candidates:
            p = Path(candidate)
            try:
                if p.exists() or p.parent.exists():
                    p.mkdir(parents=True, exist_ok=True)
                    # Test writability.
                    test_file = p / ".officecli_test"
                    test_file.write_text("test", encoding="utf-8")
                    test_file.unlink(missing_ok=True)
                    return candidate
            except (OSError, PermissionError):
                continue

        return None

    @staticmethod
    def _is_in_path(bin_dir: str) -> bool:
        """Check if a directory is in the system PATH."""
        path_env = os.environ.get("PATH", "")
        return bin_dir in path_env.split(os.pathsep)

    @staticmethod
    def _check_binary_in_path() -> bool:
        """Check if ``officecli`` is available on PATH."""
        return Installer._command_exists("officecli")

    @staticmethod
    def _command_exists(cmd: str) -> bool:
        """Check if a command exists on the system."""
        if sys.platform == "win32":
            # On Windows, check PATHEXT extensions.
            pathext = os.environ.get("PATHEXT", ".COM;.EXE;.BAT;.CMD")
            for ext in pathext.split(";"):
                full = shutil.which(cmd + ext)
                if full:
                    return True
        return shutil.which(cmd) is not None

    @staticmethod
    def _get_version() -> str:
        """Get the installed OfficeCLI version."""
        try:
            from ..__init__ import __version__
            return __version__
        except Exception:
            return "unknown"

    @staticmethod
    def _check_dependencies() -> Dict[str, Any]:
        """Check if required Python packages are installed."""
        deps: Dict[str, Dict[str, str]] = {
            "python-docx": {"import": "docx", "label": "python-docx (Word documents)"},
            "openpyxl": {"import": "openpyxl", "label": "openpyxl (Excel workbooks)"},
            "python-pptx": {"import": "pptx", "label": "python-pptx (PowerPoint presentations)"},
            "click": {"import": "click", "label": "Click (CLI framework)"},
            "lxml": {"import": "lxml", "label": "lxml (XML processing)"},
        }

        results: Dict[str, str] = {}
        all_ok = True

        for pkg_name, info in deps.items():
            try:
                __import__(info["import"])
                results[pkg_name] = "installed"
            except ImportError:
                results[pkg_name] = "missing"
                all_ok = False

        return {"all_installed": all_ok, "packages": results}
