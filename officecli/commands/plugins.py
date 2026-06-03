"""
Plugin system for OfficeCLI.

Provides :class:`PluginManager` for discovering, inspecting, installing,
uninstalling, and linting OfficeCLI plugins.  Each plugin is a directory
containing a ``plugin.json`` manifest and an entry-point script.

Plugin manifest format (``plugin.json``)::

    {
        "name": "pdf-exporter",
        "version": "1.0.0",
        "description": "Export to PDF format",
        "kind": ["exporter"],
        "formats": ["docx", "pptx"],
        "commands": ["export"],
        "entry": "export.py",
        "author": "OfficeCLI"
    }
"""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
import urllib.request
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional

from ..core.exceptions import CliException

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

_DEFAULT_PLUGIN_DIR = Path.home() / ".officecli" / "plugins"
_MANIFEST_FILE = "plugin.json"

# Required keys in plugin.json.
_REQUIRED_MANIFEST_KEYS = {"name", "version", "description", "entry"}

# Allowed values for manifest fields.
_ALLOWED_KINDS = {
    "exporter", "importer", "transformer", "validator",
    "formatter", "converter", "hook", "extension", "renderer",
}
_ALLOWED_FORMATS = {"docx", "xlsx", "pptx"}


# ---------------------------------------------------------------------------
# Plugin manifest validation
# ---------------------------------------------------------------------------

class ManifestSchema:
    """Schema definition for plugin manifests."""

    FIELDS: Dict[str, Dict[str, Any]] = {
        "name": {
            "type": str,
            "required": True,
            "pattern": r"^[a-zA-Z][a-zA-Z0-9_-]{0,63}$",
            "description": "Unique plugin identifier (lowercase, hyphens allowed).",
        },
        "version": {
            "type": str,
            "required": True,
            "pattern": r"^\d+\.\d+\.\d+",
            "description": "Semantic version (e.g. '1.0.0').",
        },
        "description": {
            "type": str,
            "required": True,
            "description": "Human-readable plugin description.",
        },
        "kind": {
            "type": list,
            "required": False,
            "items_type": str,
            "allowed": _ALLOWED_KINDS,
            "description": "Plugin category tags.",
        },
        "formats": {
            "type": list,
            "required": False,
            "items_type": str,
            "allowed": _ALLOWED_FORMATS,
            "description": "Supported document formats.",
        },
        "commands": {
            "type": list,
            "required": False,
            "items_type": str,
            "description": "CLI subcommands this plugin registers.",
        },
        "entry": {
            "type": str,
            "required": True,
            "description": "Entry-point Python script (relative to plugin dir).",
        },
        "author": {
            "type": str,
            "required": False,
            "description": "Plugin author name or handle.",
        },
        "homepage": {
            "type": str,
            "required": False,
            "description": "URL to plugin homepage or repository.",
        },
        "license": {
            "type": str,
            "required": False,
            "description": "SPDX license identifier.",
        },
        "dependencies": {
            "type": list,
            "required": False,
            "items_type": str,
            "description": "Required Python packages.",
        },
        "python_version": {
            "type": str,
            "required": False,
            "pattern": r"^\d+\.\d+",
            "description": "Minimum Python version (e.g. '3.9').",
        },
        "officecli_version": {
            "type": str,
            "required": False,
            "pattern": r"^\d+\.\d+\.\d+",
            "description": "Minimum OfficeCLI version required.",
        },
    }


# ---------------------------------------------------------------------------
# PluginManager
# ---------------------------------------------------------------------------

class PluginManager:
    """OfficeCLI plugin manager.

    Manages the lifecycle of plugins: discovery, inspection, validation,
    installation, and removal.
    """

    def __init__(self, plugin_dir: Optional[str] = None) -> None:
        """
        Args:
            plugin_dir: Directory where plugins are installed.
                        Defaults to ``~/.officecli/plugins``.
        """
        self.plugin_dir: Path = Path(plugin_dir) if plugin_dir else _DEFAULT_PLUGIN_DIR

    # ------------------------------------------------------------------
    # List
    # ------------------------------------------------------------------

    def list_plugins(self, plugin_dir: Optional[str] = None) -> List[Dict[str, Any]]:
        """List all installed plugins.

        Scans the plugin directory for subdirectories containing valid
        ``plugin.json`` manifests.

        Args:
            plugin_dir: Override plugin directory.

        Returns:
            List of plugin info dicts.
        """
        search_dir = Path(plugin_dir) if plugin_dir else self.plugin_dir
        plugins: List[Dict[str, Any]] = []

        if not search_dir.is_dir():
            return plugins

        for entry in sorted(search_dir.iterdir()):
            if not entry.is_dir():
                continue
            manifest_path = entry / _MANIFEST_FILE
            if not manifest_path.is_file():
                continue
            try:
                manifest = self._load_manifest(manifest_path)
                plugins.append({
                    "name": manifest.get("name", entry.name),
                    "version": manifest.get("version", "unknown"),
                    "description": manifest.get("description", ""),
                    "kind": manifest.get("kind", []),
                    "formats": manifest.get("formats", []),
                    "path": str(entry),
                })
            except (json.JSONDecodeError, OSError):
                continue

        return plugins

    # ------------------------------------------------------------------
    # Inspect
    # ------------------------------------------------------------------

    def inspect_plugin(self, name: str, plugin_dir: Optional[str] = None) -> Dict[str, Any]:
        """Get detailed information about an installed plugin.

        Args:
            name:       Plugin name.
            plugin_dir: Override plugin directory.

        Returns:
            Dict with full manifest data and computed metadata.

        Raises:
            CliException: If the plugin is not found.
        """
        search_dir = Path(plugin_dir) if plugin_dir else self.plugin_dir
        plugin_path = self._find_plugin_dir(search_dir, name)

        if plugin_path is None:
            raise CliException(
                f"Plugin not found: {name}",
                code="not_found",
                suggestion="Use 'officecli plugin list' to see installed plugins.",
            )

        manifest_path = plugin_path / _MANIFEST_FILE
        manifest = self._load_manifest(manifest_path)

        entry_file = plugin_path / manifest.get("entry", "")
        entry_exists = entry_file.is_file()

        # Compute additional metadata.
        file_count = sum(1 for f in plugin_path.rglob("*") if f.is_file())
        total_size = sum(f.stat().st_size for f in plugin_path.rglob("*") if f.is_file())

        return {
            "name": manifest.get("name"),
            "version": manifest.get("version"),
            "description": manifest.get("description"),
            "kind": manifest.get("kind", []),
            "formats": manifest.get("formats", []),
            "commands": manifest.get("commands", []),
            "entry": manifest.get("entry"),
            "entry_exists": entry_exists,
            "author": manifest.get("author", ""),
            "homepage": manifest.get("homepage", ""),
            "license": manifest.get("license", ""),
            "dependencies": manifest.get("dependencies", []),
            "path": str(plugin_path),
            "file_count": file_count,
            "total_size_bytes": total_size,
            "manifest": manifest,
        }

    # ------------------------------------------------------------------
    # Lint / validate
    # ------------------------------------------------------------------

    def lint_plugin(self, manifest_path: str) -> List[Dict[str, Any]]:
        """Validate a plugin manifest file.

        Checks for:
        * Required fields present and correctly typed
        * Field value constraints (patterns, allowed values)
        * Entry file existence (if within a known plugin directory)
        * Naming conventions

        Args:
            manifest_path: Path to ``plugin.json``.

        Returns:
            List of issue dicts.  Empty list means valid.
        """
        issues: List[Dict[str, Any]] = []
        path = Path(manifest_path)

        if not path.is_file():
            issues.append({
                "severity": "error",
                "code": "manifest_not_found",
                "message": f"Manifest file not found: {manifest_path}",
            })
            return issues

        # Load manifest.
        try:
            with open(path, "r", encoding="utf-8") as f:
                manifest = json.load(f)
        except json.JSONDecodeError as exc:
            issues.append({
                "severity": "error",
                "code": "invalid_json",
                "message": f"Invalid JSON in manifest: {exc}",
            })
            return issues

        if not isinstance(manifest, dict):
            issues.append({
                "severity": "error",
                "code": "invalid_manifest_type",
                "message": "Manifest must be a JSON object.",
            })
            return issues

        # Check required fields.
        for key in _REQUIRED_MANIFEST_KEYS:
            if key not in manifest:
                issues.append({
                    "severity": "error",
                    "code": "missing_field",
                    "message": f"Required field missing: {key}",
                    "suggestion": f'Add "{key}" to your plugin.json.',
                })

        # Validate each field against schema.
        for field_name, field_schema in ManifestSchema.FIELDS.items():
            if field_name not in manifest:
                continue  # Missing required fields already reported.

            value = manifest[field_name]
            expected_type = field_schema["type"]

            # Type check.
            if expected_type is list:
                if not isinstance(value, list):
                    issues.append({
                        "severity": "error",
                        "code": "type_mismatch",
                        "message": f"Field '{field_name}' must be a list, got {type(value).__name__}.",
                    })
                    continue
                # Check list item types.
                if "items_type" in field_schema:
                    for i, item in enumerate(value):
                        if not isinstance(item, field_schema["items_type"]):
                            issues.append({
                                "severity": "error",
                                "code": "item_type_mismatch",
                                "message": f"Field '{field_name}[{i}]' must be {field_schema['items_type'].__name__}, "
                                          f"got {type(item).__name__}.",
                            })
                # Check allowed values.
                if "allowed" in field_schema:
                    for item in value:
                        if item not in field_schema["allowed"]:
                            issues.append({
                                "severity": "warning",
                                "code": "unknown_value",
                                "message": f"Field '{field_name}' contains unknown value: {item!r}",
                                "suggestion": f"Allowed values: {sorted(field_schema['allowed'])}",
                            })

            elif expected_type is str:
                if not isinstance(value, str):
                    issues.append({
                        "severity": "error",
                        "code": "type_mismatch",
                        "message": f"Field '{field_name}' must be a string.",
                    })
                    continue
                # Pattern check.
                import re
                if "pattern" in field_schema:
                    if not re.match(field_schema["pattern"], value):
                        issues.append({
                            "severity": "error",
                            "code": "pattern_mismatch",
                            "message": f"Field '{field_name}' value {value!r} does not match pattern "
                                      f"{field_schema['pattern']!r}.",
                        })

        # Check entry file exists (if we can determine the plugin dir).
        plugin_dir = path.parent
        entry = manifest.get("entry")
        if entry:
            entry_path = plugin_dir / entry
            if not entry_path.is_file():
                issues.append({
                    "severity": "warning",
                    "code": "entry_missing",
                    "message": f"Entry file not found: {entry_path}",
                    "suggestion": "Ensure the entry script exists at the path specified in 'entry'.",
                })
            elif entry_path.suffix != ".py":
                issues.append({
                    "severity": "info",
                    "code": "entry_not_python",
                    "message": f"Entry file is not a .py file: {entry_path}",
                })

        # Warn about unknown fields.
        known_fields = set(ManifestSchema.FIELDS.keys())
        extra_fields = set(manifest.keys()) - known_fields
        if extra_fields:
            for field in sorted(extra_fields):
                issues.append({
                    "severity": "info",
                    "code": "unknown_field",
                    "message": f"Unknown field in manifest: {field!r}",
                })

        return issues

    # ------------------------------------------------------------------
    # Install
    # ------------------------------------------------------------------

    def install_plugin(self, source: str, plugin_dir: Optional[str] = None) -> Dict[str, Any]:
        """Install a plugin from a directory path, local archive, or URL.

        Args:
            source:     Path to plugin directory / archive, or a URL.
            plugin_dir: Override installation directory.

        Returns:
            Dict with installation result.

        Raises:
            CliException: On validation or installation failure.
        """
        target_dir = Path(plugin_dir) if plugin_dir else self.plugin_dir

        # Determine source type and resolve to a local directory.
        if source.startswith("http://") or source.startswith("https://"):
            temp_dir = self._download_plugin(source)
            plugin_src = temp_dir
            cleanup = True
        elif os.path.isfile(source):
            temp_dir = self._extract_archive(source)
            plugin_src = temp_dir
            cleanup = True
        elif os.path.isdir(source):
            plugin_src = Path(source)
            cleanup = False
        else:
            raise CliException(
                f"Invalid plugin source: {source}",
                code="invalid_value",
                suggestion="Provide a directory path, archive file, or URL.",
            )

        try:
            # Find the manifest (may be at root or in a subdirectory of an archive).
            manifest_path, plugin_root = self._find_manifest(plugin_src)

            # Validate manifest.
            issues = self.lint_plugin(str(manifest_path))
            errors = [i for i in issues if i["severity"] == "error"]
            if errors:
                error_messages = "; ".join(i["message"] for i in errors)
                raise CliException(
                    f"Plugin manifest validation failed: {error_messages}",
                    code="validation_error",
                    suggestion="Fix the issues listed above and try again.",
                )

            manifest = self._load_manifest(manifest_path)
            plugin_name = manifest["name"]
            plugin_version = manifest["version"]

            # Check for existing installation.
            install_path = target_dir / plugin_name
            if install_path.exists():
                # Compare versions.
                existing_manifest_path = install_path / _MANIFEST_FILE
                if existing_manifest_path.is_file():
                    existing = self._load_manifest(existing_manifest_path)
                    existing_version = existing.get("version", "0.0.0")
                    if existing_version == plugin_version:
                        return {
                            "success": True,
                            "installed": False,
                            "message": f"Plugin '{plugin_name}' v{plugin_version} is already installed.",
                            "path": str(install_path),
                        }

                # Remove existing installation.
                shutil.rmtree(install_path, ignore_errors=True)

            # Copy plugin files.
            target_dir.mkdir(parents=True, exist_ok=True)
            shutil.copytree(plugin_root, install_path)

            return {
                "success": True,
                "installed": True,
                "name": plugin_name,
                "version": plugin_version,
                "path": str(install_path),
                "message": f"Installed plugin '{plugin_name}' v{plugin_version} to {install_path}",
            }

        finally:
            if cleanup:
                try:
                    shutil.rmtree(plugin_src, ignore_errors=True)
                except Exception:
                    pass

    # ------------------------------------------------------------------
    # Uninstall
    # ------------------------------------------------------------------

    def uninstall_plugin(self, name: str, plugin_dir: Optional[str] = None) -> bool:
        """Uninstall a plugin.

        Args:
            name:       Plugin name.
            plugin_dir: Override plugin directory.

        Returns:
            ``True`` if the plugin was found and removed.

        Raises:
            CliException: If the plugin is not found.
        """
        search_dir = Path(plugin_dir) if plugin_dir else self.plugin_dir
        plugin_path = self._find_plugin_dir(search_dir, name)

        if plugin_path is None:
            raise CliException(
                f"Plugin not found: {name}",
                code="not_found",
                suggestion="Use 'officecli plugin list' to see installed plugins.",
            )

        shutil.rmtree(plugin_path, ignore_errors=True)
        return True

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _load_manifest(manifest_path: Path) -> Dict[str, Any]:
        """Load and parse a plugin manifest JSON file."""
        with open(manifest_path, "r", encoding="utf-8") as f:
            return json.load(f)

    @staticmethod
    def _find_plugin_dir(plugin_dir: Path, name: str) -> Optional[Path]:
        """Find a plugin directory by name in the given plugin directory."""
        # Direct match first.
        candidate = plugin_dir / name
        if candidate.is_dir() and (candidate / _MANIFEST_FILE).is_file():
            return candidate

        # Search by manifest name field.
        if not plugin_dir.is_dir():
            return None

        for entry in plugin_dir.iterdir():
            if not entry.is_dir():
                continue
            manifest_path = entry / _MANIFEST_FILE
            if manifest_path.is_file():
                try:
                    with open(manifest_path, "r", encoding="utf-8") as f:
                        manifest = json.load(f)
                    if manifest.get("name") == name:
                        return entry
                except (json.JSONDecodeError, OSError):
                    continue

        return None

    @staticmethod
    def _find_manifest(plugin_src: Path) -> tuple:
        """Find plugin.json in a directory (root or first subdirectory).

        Returns:
            Tuple of (manifest_path, plugin_root_dir).
        """
        # Check root.
        root_manifest = plugin_src / _MANIFEST_FILE
        if root_manifest.is_file():
            return root_manifest, plugin_src

        # Check one level of subdirectories (common in archives).
        for entry in plugin_src.iterdir():
            if entry.is_dir():
                manifest = entry / _MANIFEST_FILE
                if manifest.is_file():
                    return manifest, entry

        raise CliException(
            f"No {_MANIFEST_FILE} found in: {plugin_src}",
            code="manifest_not_found",
            suggestion="Ensure the plugin directory contains a valid plugin.json.",
        )

    @staticmethod
    def _download_plugin(url: str) -> Path:
        """Download a plugin archive from a URL and extract it.

        Returns:
            Path to the extracted temporary directory.
        """
        temp_dir = Path(tempfile.mkdtemp(prefix="officecli_plugin_dl_"))

        try:
            # Download to a temporary file.
            download_path = temp_dir / "download"
            req = urllib.request.Request(
                url,
                headers={"User-Agent": "OfficeCLI/Python"},
            )
            with urllib.request.urlopen(req, timeout=60) as resp:
                with open(download_path, "wb") as f:
                    f.write(resp.read())

            # Determine archive type and extract.
            return PluginManager._extract_archive(str(download_path), temp_dir)

        except Exception:
            shutil.rmtree(temp_dir, ignore_errors=True)
            raise

    @staticmethod
    def _extract_archive(archive_path: str, extract_to: Optional[str] = None) -> Path:
        """Extract a plugin archive (.zip, .tar.gz, .tgz).

        Returns:
            Path to the extracted directory.
        """
        if extract_to is None:
            extract_dir = Path(tempfile.mkdtemp(prefix="officecli_plugin_"))
        else:
            extract_dir = Path(extract_to)

        archive = Path(archive_path)
        if not archive.exists():
            raise CliException(
                f"Archive not found: {archive_path}",
                code="file_not_found",
            )

        suffix = archive.suffix.lower()
        if suffix == ".zip":
            with zipfile.ZipFile(archive, "r") as zf:
                zf.extractall(extract_dir)
        elif suffix in (".gz", ".tgz"):
            import tarfile
            with tarfile.open(archive, "r:*") as tf:
                tf.extractall(extract_dir)
        elif suffix == ".tar":
            import tarfile
            with tarfile.open(archive, "r") as tf:
                tf.extractall(extract_dir)
        else:
            raise CliException(
                f"Unsupported archive format: {suffix}",
                code="unsupported_type",
                suggestion="Supported formats: .zip, .tar.gz, .tgz, .tar",
            )

        # If extraction created a single subdirectory, use that.
        entries = [e for e in extract_dir.iterdir() if not e.name.startswith(".")]
        if len(entries) == 1 and entries[0].is_dir():
            return entries[0]

        return extract_dir
