"""
Update checker and skill installer for OfficeCLI.

Provides :class:`UpdateChecker` which queries the GitHub API for the
latest release and compares it against the installed version, and
:class:`SkillInstaller` which manages OfficeCLI skill files for AI agents.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import threading
import textwrap
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional

from ..core.exceptions import CliException

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

_GITHUB_API = "https://api.github.com/repos/jiangnanboy/officecli-python/releases/latest"
_CHECK_INTERVAL_HOURS = 24
_OFFICECLI_HOME = Path.home() / ".officecli"
_CACHE_FILE = _OFFICECLI_HOME / "update_check.json"

# Agent-specific skill installation paths.
_KNOWN_AGENTS: Dict[str, Dict[str, Any]] = {
    "claude": {
        "name": "Claude Code",
        "skill_dir": Path.home() / ".claude" / "commands" / "officecli",
        "config_check": [Path.home() / ".claude"],
        "exe": "claude",
    },
    "cursor": {
        "name": "Cursor",
        "skill_dir": Path.home() / ".cursor" / "rules",
        "config_check": [Path.home() / ".cursor"],
        "exe": "cursor",
    },
    "vscode": {
        "name": "VS Code",
        "skill_dir": Path.home() / ".vscode" / "officecli",
        "config_check": [Path.home() / ".vscode", Path.home() / ".vscode-insiders"],
        "exe": "code",
    },
    "windsurf": {
        "name": "Windsurf",
        "skill_dir": Path.home() / ".windsurf" / "rules",
        "config_check": [Path.home() / ".windsurf"],
        "exe": "windsurf",
    },
    "cline": {
        "name": "Cline",
        "skill_dir": Path.home() / ".cline" / "rules",
        "config_check": [Path.home() / ".cline"],
        "exe": None,
    },
    "aider": {
        "name": "Aider",
        "skill_dir": Path.home() / ".aider",
        "config_check": [Path.home() / ".aider.conf.yml", Path.home() / ".aider"],
        "exe": "aider",
    },
}


# ---------------------------------------------------------------------------
# Version comparison
# ---------------------------------------------------------------------------

def _parse_version(version_str: str) -> tuple:
    """Parse a semantic version string into a comparable tuple.

    Handles ``v1.2.3``, ``1.2.3``, ``1.2.3-rc1``, ``1.2.3-beta.2`` etc.

    Returns:
        Tuple of (major, minor, patch, pre_release_parts).
    """
    cleaned = version_str.lstrip("vV")
    match = re.match(r"^(\d+)\.(\d+)\.(\d+)(?:-(.+))?$", cleaned)
    if not match:
        return (0, 0, 0, tuple())
    major, minor, patch = int(match.group(1)), int(match.group(2)), int(match.group(3))
    pre = match.group(4) or ""
    pre_parts = tuple(pre.split(".")) if pre else tuple()
    return (major, minor, patch, pre_parts)


def _version_cmp(a: str, b: str) -> int:
    """Compare two version strings.  Returns -1, 0, or 1."""
    va = _parse_version(a)
    vb = _parse_version(b)
    if va < vb:
        return -1
    elif va > vb:
        return 1
    return 0


def _get_installed_version() -> str:
    """Get the installed OfficeCLI version."""
    try:
        from ..__init__ import __version__
        return __version__
    except Exception:
        return "0.0.0"


# ---------------------------------------------------------------------------
# UpdateChecker
# ---------------------------------------------------------------------------

class UpdateChecker:
    """Checks for OfficeCLI updates via the GitHub Releases API.

    Caches the last check timestamp to avoid hitting the API on every
    invocation.  Supports both foreground and background checks.
    """

    GITHUB_API: str = _GITHUB_API

    @staticmethod
    def check(force: bool = False) -> Dict[str, Any]:
        """Check for updates.

        Args:
            force: Ignore the check interval and query unconditionally.

        Returns:
            Dict with version information and update status.
        """
        installed = _get_installed_version()

        # Check cache unless forced.
        if not force:
            config_path = str(_CACHE_FILE)
            if not UpdateChecker.should_check(config_path):
                cached = UpdateChecker._load_cache()
                if cached:
                    return {
                        "current": installed,
                        "latest": cached.get("latest", installed),
                        "update_available": _version_cmp(installed, cached.get("latest", installed)) < 0,
                        "cached": True,
                        "checked_at": cached.get("checked_at", ""),
                        "release_url": cached.get("release_url", ""),
                        "release_notes": cached.get("release_notes", ""),
                    }

        # Query GitHub API.
        try:
            req = UpdateChecker._build_request()
            with urllib.request.urlopen(req, timeout=15) as resp:
                data = json.loads(resp.read().decode("utf-8"))

            latest = data.get("tag_name", "").lstrip("vV")
            release_url = data.get("html_url", "")
            release_notes = data.get("body", "")
            published_at = data.get("published_at", "")

            # Save cache.
            cache = {
                "latest": latest,
                "checked_at": datetime.utcnow().isoformat() + "Z",
                "release_url": release_url,
                "release_notes": release_notes,
                "published_at": published_at,
            }
            UpdateChecker._save_cache(cache)
            UpdateChecker.save_last_check(str(_CACHE_FILE))

            update_available = _version_cmp(installed, latest) < 0

            return {
                "current": installed,
                "latest": latest,
                "update_available": update_available,
                "cached": False,
                "checked_at": cache["checked_at"],
                "release_url": release_url,
                "release_notes": release_notes,
                "published_at": published_at,
            }

        except Exception as exc:
            return {
                "current": installed,
                "latest": "unknown",
                "update_available": False,
                "error": str(exc),
                "message": "Could not check for updates. "
                           "Ensure you have internet access and try again later.",
            }

    @staticmethod
    def should_check(config_path: str) -> bool:
        """Determine if an update check is needed based on last check time.

        Returns:
            ``True`` if enough time has elapsed since the last check.
        """
        path = Path(config_path)
        if not path.is_file():
            return True

        try:
            with open(path, "r", encoding="utf-8") as f:
                cache = json.load(f)
            last_check_str = cache.get("last_check", "")
            if not last_check_str:
                return True
            last_check = datetime.fromisoformat(last_check_str.replace("Z", "+00:00"))
            return datetime.utcnow() - last_check.replace(tzinfo=None) > timedelta(hours=_CHECK_INTERVAL_HOURS)
        except (json.JSONDecodeError, OSError, ValueError):
            return True

    @staticmethod
    def save_last_check(config_path: str) -> None:
        """Record when the last check was performed."""
        path = Path(config_path)
        path.parent.mkdir(parents=True, exist_ok=True)

        cache: Dict[str, Any] = {}
        if path.is_file():
            try:
                with open(path, "r", encoding="utf-8") as f:
                    cache = json.load(f)
            except (json.JSONDecodeError, OSError):
                pass

        cache["last_check"] = datetime.utcnow().isoformat() + "Z"

        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(cache, f, indent=2)
        except OSError:
            pass

    @staticmethod
    def _load_cache() -> Optional[Dict[str, Any]]:
        """Load cached release information."""
        if not _CACHE_FILE.is_file():
            return None
        try:
            with open(_CACHE_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except (json.JSONDecodeError, OSError):
            return None

    @staticmethod
    def _save_cache(cache: Dict[str, Any]) -> None:
        """Persist cache to disk."""
        _CACHE_FILE.parent.mkdir(parents=True, exist_ok=True)
        try:
            with open(_CACHE_FILE, "w", encoding="utf-8") as f:
                json.dump(cache, f, indent=2, ensure_ascii=False)
        except OSError:
            pass

    @staticmethod
    def _build_request():
        """Build the GitHub API request with appropriate headers."""
        import urllib.request
        req = urllib.request.Request(
            UpdateChecker.GITHUB_API,
            headers={
                "Accept": "application/vnd.github.v3+json",
                "User-Agent": "OfficeCLI/Python",
            },
        )
        return req

    @staticmethod
    def run_refresh() -> None:
        """Background update check.

        Intended to be called asynchronously.  Performs a silent update
        check and caches the result.  Errors are silently ignored.
        """
        def _check():
            try:
                UpdateChecker.check(force=False)
            except Exception:
                pass

        thread = threading.Thread(target=_check, daemon=True)
        thread.start()


# ---------------------------------------------------------------------------
# SkillInstaller
# ---------------------------------------------------------------------------

class SkillInstaller:
    """Install and manage OfficeCLI skill files for AI agents.

    Skill files teach AI agents how to use the OfficeCLI toolset, including
    command syntax, common patterns, and best practices.
    """

    # Full skill content — comprehensive reference for Claude Code,
    # Cursor, and similar AI coding assistants.
    SKILL_CONTENT: str = textwrap.dedent("""\
        # OfficeCLI — Office Document Manipulation Skill

        ## When to Use
        Use this skill whenever the user wants to create, view, query, modify,
        validate, merge, or inspect DOCX, XLSX, or PPTX files.

        ## Quick Reference

        ### Creating Documents
        ```bash
        # Word document
        officecli create report.docx --title "Quarterly Report"

        # Excel workbook
        officecli create data.xlsx

        # PowerPoint presentation
        officecli create slides.pptx --layout "Title and Content"
        ```

        ### Viewing Documents
        ```bash
        # Plain text view
        officecli view document.docx text

        # Annotated view (shows element paths for targeting)
        officecli view document.docx annotated --start-line 1 --end-line 100

        # Structural outline
        officecli view document.docx outline

        # Statistics (word count, paragraph count, etc.)
        officecli view document.docx stats

        # Find issues (broken refs, missing alt text, etc.)
        officecli view document.docx issues

        # HTML preview (saved to file)
        officecli view document.pptx html --page 1
        ```

        ### Querying Elements
        ```bash
        # Get specific element by path
        officecli get document.docx /body/p[1]
        officecli get document.pptx /slide[1] --depth 3

        # CSS-like selectors
        officecli query document.docx "paragraph[style=Heading1]"
        officecli query document.xlsx "cell[type=formula]"
        officecli query document.pptx "shape[type=text]"
        ```

        ### Modifying Documents
        ```bash
        # Set properties
        officecli set document.docx /body/p[1] --prop text="New content"
        officecli set document.docx /body/p[1]/r[1] --prop bold=true --prop color=FF0000
        officecli set document.xlsx /sheet[1]/cell[A1] --prop value=42
        officecli set document.pptx /slide[1]/shape[1] --prop text="Updated"
        officecli set document.pptx /slide[1]/shape[1] --prop left=100 --prop top=200

        # Add elements
        officecli add document.docx /body --type paragraph --prop text="Hello World"
        officecli add document.docx /body --type table --prop rows=3 --prop cols=4
        officecli add document.pptx /slide[1] --type shape --prop text="New Box"

        # Remove elements
        officecli remove document.docx /body/p[3]

        # Move elements
        officecli move document.docx /body/p[2] --to /body --index 5
        officecli move document.pptx /slide[1]/shape[3] --to /slide[2]

        # Swap elements
        officecli swap document.docx /body/p[1] /body/p[2]
        ```

        ### Batch Operations
        ```bash
        # From file
        officecli batch document.docx --input operations.json

        # Inline
        officecli batch document.docx --commands '[{"action":"set","path":"/body/p[1]","props":{"bold":true}}]'
        ```

        ### Templates
        ```bash
        # Merge template with data
        officecli merge template.docx output.docx '{"name": "John", "date": "2024-01-01"}'
        officecli merge template.docx output.docx data.json
        ```

        ### Validation
        ```bash
        officecli validate document.docx
        ```

        ## Path Reference

        ### DOCX (Word)
        ```
        /                           Root
        /body                       Document body
        /body/p[N]                  Nth paragraph (1-based)
        /body/p[N]/r[M]             Mth run in paragraph N
        /body/tbl[N]                Nth table
        /body/tbl[N]/tr[M]/tc[K]    Cell at row M, col K
        /headers/header[N]           Nth header section
        /footers/footer[N]           Nth footer section
        /styles                     Style definitions
        /sections/section[N]        Nth page section
        /document                   Core properties (title, author, etc.)
        ```

        ### XLSX (Excel)
        ```
        /                           Root
        /sheet[N]                   Nth sheet (1-based)
        /sheet[N]/cell[A1]          Cell by A1 reference
        /sheet[N]/row[M]            Mth row
        /sheet[N]/col[A]            Column by letter
        /sheet[N]/table[T]          Nth table
        /sheet[N]/chart[C]          Nth chart
        ```

        ### PPTX (PowerPoint)
        ```
        /                           Root
        /slide[N]                   Nth slide (1-based)
        /slide[N]/shape[M]          Mth shape
        /slide[N]/table[T]          Tth table
        /slide[N]/chart[C]          Cth chart
        /slide[N]/picture[P]        Pth picture
        /slide[N]/group[G]          Gth group
        /slide-layouts/layout[N]    Slide layouts
        /notes/slide[N]             Notes for slide N
        ```

        ## Common Properties

        ### Text Formatting (all formats)
        | Property | Type | Example |
        |----------|------|---------|
        | bold | bool | `--prop bold=true` |
        | italic | bool | `--prop italic=true` |
        | underline | bool | `--prop underline=true` |
        | strike | bool | `--prop strike=true` |
        | font | str | `--prop font=Arial` |
        | size | str | `--prop size=14pt` |
        | color | str | `--prop color=FF0000` |
        | highlight | str | `--prop highlight=yellow` |

        ### Shape Properties (PPTX)
        | Property | Type | Example |
        |----------|------|---------|
        | text | str | `--prop text=Hello` |
        | left | int | `--prop left=100` |
        | top | int | `--prop top=200` |
        | width | int | `--prop width=300` |
        | height | int | `--prop height=150` |
        | fill | str | `--prop fill=4472C4` |
        | rotation | int | `--prop rotation=45` |

        ### Cell Properties (XLSX)
        | Property | Type | Example |
        |----------|------|---------|
        | value | any | `--prop value=42` |
        | formula | str | `--prop formula=SUM(A1:A10)` |
        | number_format | str | `--prop number_format=$#,##0.00` |

        ## Common Patterns

        ### Find and Replace All Headings
        ```bash
        # 1. Find all heading paragraphs
        officecli query document.docx "paragraph[style=Heading1]"

        # 2. Set each heading's properties
        officecli set document.docx /body/p[1] --prop font=Calibri --prop size=18pt --prop color=2E74B5
        ```

        ### Batch Update from JSON
        ```json
        [
          {"action": "set", "path": "/body/p[1]", "props": {"bold": true}},
          {"action": "set", "path": "/body/p[2]", "props": {"italic": true}},
          {"action": "add", "parent_path": "/body", "type": "paragraph", "props": {"text": "New section"}}
        ]
        ```

        ### Generate Report from Data
        ```bash
        # Create template with {{placeholders}}, then merge:
        officecli merge report_template.docx output.docx '{
          "title": "Monthly Report",
          "author": "Jane Doe",
          "items": [
            {"name": "Q1 Revenue", "value": "$1.2M"},
            {"name": "Q2 Revenue", "value": "$1.5M"}
          ]
        }'
        ```

        ## Tips
        - Always use `officecli view document.docx annotated` first to see element paths
        - Use `--json` flag for programmatic access
        - Use `officecli validate` after modifications to catch issues
        - Use `officecli dump` to create a full backup of document structure
        - Use `officecli batch` for multiple changes (faster than individual commands)
    """)

    # Individual skill definitions for targeted installation.
    SKILL_DEFS: Dict[str, Dict[str, Any]] = {
        "officecli": {
            "display_name": "OfficeCLI Core",
            "description": "Complete OfficeCLI reference for document manipulation",
            "content": SKILL_CONTENT,
        },
    }

    @staticmethod
    def install(target: str = "all") -> Dict[str, Any]:
        """Install skill files for one or all AI agents.

        Args:
            target: Agent name (claude, cursor, vscode, windsurf, cline)
                    or ``"all"`` for every known agent.

        Returns:
            Dict with installation results.
        """
        results: Dict[str, Any] = {"success": True, "installed": [], "skipped": [], "errors": []}

        targets = list(_KNOWN_AGENTS.keys()) if target == "all" else [target.strip().lower()]

        for agent_name in targets:
            agent = _KNOWN_AGENTS.get(agent_name)
            if agent is None:
                results["errors"].append({
                    "agent": agent_name,
                    "error": f"Unknown agent: {agent_name}",
                    "suggestion": f"Known agents: {', '.join(sorted(_KNOWN_AGENTS.keys()))}",
                })
                continue

            try:
                result = SkillInstaller.install_skill(agent_name)
                results["installed"].append({
                    "agent": agent_name,
                    "path": result.get("path", ""),
                })
            except Exception as exc:
                results["errors"].append({
                    "agent": agent_name,
                    "error": str(exc),
                })

        results["success"] = len(results["errors"]) == 0
        return results

    @staticmethod
    def install_skill(skill_name: str) -> Dict[str, Any]:
        """Install a specific skill file for all compatible agents.

        Args:
            skill_name: Name of the skill to install.

        Returns:
            Dict with installation details.

        Raises:
            CliException: If the skill is unknown.
        """
        skill_def = SkillInstaller.SKILL_DEFS.get(skill_name)
        if skill_def is None:
            raise CliException(
                f"Unknown skill: {skill_name}",
                code="not_found",
                suggestion=f"Available skills: {', '.join(SkillInstaller.SKILL_DEFS.keys())}",
            )

        installed_to: List[str] = []

        for agent_name, agent_info in _KNOWN_AGENTS.items():
            skill_dir = agent_info.get("skill_dir")
            if skill_dir is None:
                continue

            skill_path = Path(skill_dir)
            skill_path.mkdir(parents=True, exist_ok=True)

            # Determine file extension/format per agent.
            if agent_name == "claude":
                filename = "officecli.md"
                header = (
                    "---\n"
                    "description: OfficeCLI - Create, view, query, and modify Office documents\n"
                    "allowed-tools: Bash, Read, Write, Glob, Grep\n"
                    "---\n\n"
                )
                content = header + skill_def["content"]
            elif agent_name in ("cursor", "windsurf", "cline"):
                filename = "officecli.mdc"
                header = (
                    "---\n"
                    "description: OfficeCLI - Office document manipulation CLI\n"
                    "globs: **/*.{docx,xlsx,pptx}\n"
                    "---\n\n"
                )
                content = header + skill_def["content"]
            else:
                filename = "officecli.md"
                content = skill_def["content"]

            file_path = skill_path / filename
            file_path.write_text(content, encoding="utf-8")
            installed_to.append(str(file_path))

        return {
            "success": True,
            "skill": skill_name,
            "description": skill_def["description"],
            "installed_to": installed_to,
            "agents_count": len(installed_to),
            "message": f"Installed '{skill_name}' skill to {len(installed_to)} agent(s).",
        }

    @staticmethod
    def list_skills() -> None:
        """Print a formatted list of available skills to stdout."""
        print("Available OfficeCLI skills:\n")
        for name, info in SkillInstaller.SKILL_DEFS.items():
            print(f"  {name:20s}  {info['description']}")
        print()
        print("Install with:")
        print("  officecli install skills --target <agent>")
        print("  officecli install skills --target all")
        print()
        print(f"Known agents: {', '.join(sorted(_KNOWN_AGENTS.keys()))}")

    @staticmethod
    def detect_agents() -> List[Dict[str, Any]]:
        """Detect which AI coding agents are installed on the system.

        Checks for known configuration directories and executables.

        Returns:
            List of detected agent info dicts.
        """
        detected: List[Dict[str, Any]] = []

        for agent_name, agent_info in _KNOWN_AGENTS.items():
            found = False
            evidence: List[str] = []

            # Check config paths.
            for check_path in agent_info.get("config_check", []):
                p = Path(check_path)
                if p.exists():
                    found = True
                    evidence.append(str(p))

            # Check for executable.
            exe_name = agent_info.get("exe")
            if exe_name and shutil.which(exe_name):
                found = True
                evidence.append(f"executable: {exe_name}")

            if found:
                detected.append({
                    "name": agent_name,
                    "display_name": agent_info["name"],
                    "evidence": evidence,
                })

        return detected


# Fix import — need urllib at module level for the check method.
import urllib.request  # noqa: E402 (needed by UpdateChecker.check)
