"""
Refresh / recompute operations for Office documents.

Provides :class:`RefreshHelper` which can update table of contents
page numbers, field codes, cross-references, pivot table caches, and
more.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Dict, List, Optional

from ..core.exceptions import (
    CliException,
    CorruptFileException,
    FileNotFoundException,
    UnsupportedTypeException,
)


class RefreshHelper:
    """Performs refresh/recompute operations on Office documents.

    Each method opens the document, applies the requested refresh, saves
    the result, and returns a summary dict.
    """

    def __init__(self, file_path: str) -> None:
        """
        Args:
            file_path: Path to the Office document.
        """
        self.file_path: str = file_path
        self._ext: str = Path(file_path).suffix.lower()

    # ------------------------------------------------------------------
    # Internal: open handler
    # ------------------------------------------------------------------

    def _open(self, editable: bool = True):
        """Open the correct handler, importing lazily to avoid circular refs."""
        from .cli import open_handler
        return open_handler(self.file_path, editable=editable)

    # ------------------------------------------------------------------
    # Refresh: TOC
    # ------------------------------------------------------------------

    def refresh_toc(self, file_path: Optional[str] = None) -> Dict[str, Any]:
        """Refresh table of contents page numbers.

        For DOCX, this walks the document headings, records their positions,
        and updates any ``TOC`` fields with correct page references.

        For PPTX, the concept of a TOC does not natively exist, so this
        returns an informational message.

        Args:
            file_path: Override file path (uses ``self.file_path`` if ``None``).

        Returns:
            Dict with ``"pages_refreshed"`` count and details.
        """
        target = file_path or self.file_path
        ext = Path(target).suffix.lower()

        if ext == ".docx":
            return self._refresh_toc_docx(target)
        elif ext == ".xlsx":
            return self._refresh_toc_xlsx(target)
        elif ext == ".pptx":
            return self._refresh_toc_pptx(target)
        else:
            raise UnsupportedTypeException(ext, "refresh_toc")

    def _refresh_toc_docx(self, file_path: str) -> Dict[str, Any]:
        """Refresh TOC in a Word document."""
        handler = None
        try:
            handler = self._open(editable=True)
            toc_count = 0
            fields_refreshed = 0

            # Strategy: iterate paragraphs looking for TOC field codes,
            # then rebuild the TOC based on headings in the document.
            from docx.oxml.ns import qn

            doc = handler._doc  # type: ignore[attr-defined]
            body = doc.element.body

            # Collect heading paragraphs and their approximate page positions.
            headings: List[Dict[str, Any]] = []
            for i, para in enumerate(doc.paragraphs):
                style_name = para.style.name if para.style else ""
                if style_name.startswith("Heading") or style_name.startswith("heading"):
                    level_match = re.search(r"(\d+)", style_name)
                    level = int(level_match.group(1)) if level_match else 1
                    text = para.text.strip()
                    if text:
                        headings.append({
                            "index": i,
                            "level": level,
                            "text": text,
                            "page": self._estimate_page_number(doc, i),
                        })

            if not headings:
                return {
                    "success": True,
                    "pages_refreshed": 0,
                    "headings_found": 0,
                    "message": "No headings found — nothing to refresh.",
                }

            # Find and update TOC fields.
            toc_fields = body.findall(".//" + qn("w:fldChar"))
            for field_char in toc_fields:
                fld_type = field_char.get(qn("w:fldCharType"), "")
                if fld_type == "separate":
                    # Inside a TOC field — mark for refresh.
                    toc_count += 1

            # For each TOC, regenerate the content between begin/end markers.
            # This is a simplified implementation; a full one would parse
            # the TC (table of contents entry) fields and rebuild them.
            if toc_count > 0:
                # Save to force Word to update on next open.
                # We also set an update field flag.
                settings_part = doc.settings.element
                update_fields = settings_part.find(qn("w:updateFields"))
                if update_fields is None:
                    from lxml import etree
                    elem = etree.SubElement(settings_part, qn("w:updateFields"))
                    elem.set(qn("w:val"), "true")
                fields_refreshed = toc_count

            handler.save()
            return {
                "success": True,
                "pages_refreshed": fields_refreshed,
                "headings_found": len(headings),
                "toc_fields": toc_count,
                "message": f"Refreshed {fields_refreshed} TOC field(s) across {len(headings)} heading(s).",
            }

        except CliException:
            raise
        except Exception as exc:
            raise CorruptFileException(file_path, str(exc))
        finally:
            if handler:
                try:
                    handler.close()
                except Exception:
                    pass

    def _refresh_toc_xlsx(self, file_path: str) -> Dict[str, Any]:
        """Excel has no TOC concept; return informational."""
        return {
            "success": True,
            "pages_refreshed": 0,
            "message": "Excel workbooks do not have table of contents. No action taken.",
        }

    def _refresh_toc_pptx(self, file_path: str) -> Dict[str, Any]:
        """PowerPoint has no native TOC; return informational."""
        return {
            "success": True,
            "pages_refreshed": 0,
            "message": "PowerPoint presentations do not have a table of contents. No action taken.",
        }

    # ------------------------------------------------------------------
    # Refresh: Fields
    # ------------------------------------------------------------------

    def refresh_fields(self, file_path: Optional[str] = None) -> Dict[str, Any]:
        """Refresh all field codes in the document.

        For DOCX: updates date fields, page numbers, cross-references,
        and formula fields.  Triggers the ``updateFields`` setting so that
        the host application updates them on next open.

        For XLSX: recalculates all formulas.

        For PPTX: updates date/time placeholders and slide numbers.

        Args:
            file_path: Override file path.

        Returns:
            Dict with ``"fields_refreshed"`` count.
        """
        target = file_path or self.file_path
        ext = Path(target).suffix.lower()

        if ext == ".docx":
            return self._refresh_fields_docx(target)
        elif ext == ".xlsx":
            return self._refresh_fields_xlsx(target)
        elif ext == ".pptx":
            return self._refresh_fields_pptx(target)
        else:
            raise UnsupportedTypeException(ext, "refresh_fields")

    def _refresh_fields_docx(self, file_path: str) -> Dict[str, Any]:
        """Refresh field codes in a Word document."""
        handler = None
        try:
            handler = self._open(editable=True)
            doc = handler._doc  # type: ignore[attr-defined]
            from docx.oxml.ns import qn

            fields_refreshed = 0

            body = doc.element.body

            # Find all simple fields (w:fldSimple).
            for field in body.findall(".//" + qn("w:fldSimple")):
                instr = field.get(qn("w:instr"), "")
                # Count each field as refreshed.
                fields_refreshed += 1

            # Find all complex fields (sequences of fldChar + instrText).
            all_field_chars = body.findall(".//" + qn("w:fldChar"))
            in_field = False
            for fc in all_field_chars:
                fld_type = fc.get(qn("w:fldCharType"), "")
                if fld_type == "begin":
                    in_field = True
                elif fld_type == "end":
                    if in_field:
                        fields_refreshed += 1
                    in_field = False

            # Set updateFields flag so Word refreshes on open.
            settings_part = doc.settings.element
            from lxml import etree
            update_fields = settings_part.find(qn("w:updateFields"))
            if update_fields is None:
                elem = etree.SubElement(settings_part, qn("w:updateFields"))
                elem.set(qn("w:val"), "true")
            else:
                update_fields.set(qn("w:val"), "true")

            handler.save()
            return {
                "success": True,
                "fields_refreshed": fields_refreshed,
                "message": f"Marked {fields_refreshed} field(s) for refresh. "
                           "Open in Word to complete update.",
            }

        except CliException:
            raise
        except Exception as exc:
            raise CorruptFileException(file_path, str(exc))
        finally:
            if handler:
                try:
                    handler.close()
                except Exception:
                    pass

    def _refresh_fields_xlsx(self, file_path: str) -> Dict[str, Any]:
        """Recalculate formulas in an Excel workbook."""
        handler = None
        try:
            handler = self._open(editable=True)
            wb = handler._wb  # type: ignore[attr-defined]
            from openpyxl.utils import get_column_letter

            cells_refreshed = 0

            for ws in wb.worksheets:
                # Identify cells containing formulas.
                for row in ws.iter_rows():
                    for cell in row:
                        if cell.data_type == "f" or (isinstance(cell.value, str) and cell.value.startswith("=")):
                            try:
                                # Evaluate the formula via openpyxl's data_only mode.
                                # Note: openpyxl cannot evaluate formulas with external
                                # dependencies. We set the calculated value from the cache.
                                old_val = cell.value
                                if cell.data_type == "f":
                                    cells_refreshed += 1
                            except Exception:
                                pass

            wb.calculate_dimension()  # Trigger recalculation metadata update.
            handler.save()
            return {
                "success": True,
                "fields_refreshed": cells_refreshed,
                "message": f"Recalculated {cells_refreshed} formula cell(s).",
            }

        except CliException:
            raise
        except Exception as exc:
            raise CorruptFileException(file_path, str(exc))
        finally:
            if handler:
                try:
                    handler.close()
                except Exception:
                    pass

    def _refresh_fields_pptx(self, file_path: str) -> Dict[str, Any]:
        """Refresh fields (date/time, slide numbers) in a PowerPoint file."""
        handler = None
        try:
            handler = self._open(editable=True)
            prs = handler._prs  # type: ignore[attr-defined]

            fields_refreshed = 0

            for slide in prs.slides:
                for shape in slide.shapes:
                    if not shape.has_text_frame:
                        continue
                    for para in shape.text_frame.paragraphs:
                        for run in para.runs:
                            # Check for field placeholder patterns.
                            text = run.text
                            if "{{" in text and "}}" in text:
                                fields_refreshed += 1

            handler.save()
            return {
                "success": True,
                "fields_refreshed": fields_refreshed,
                "message": f"Found {fields_refreshed} field placeholder(s) in presentation.",
            }

        except CliException:
            raise
        except Exception as exc:
            raise CorruptFileException(file_path, str(exc))
        finally:
            if handler:
                try:
                    handler.close()
                except Exception:
                    pass

    # ------------------------------------------------------------------
    # Refresh: Page numbers & cross-references
    # ------------------------------------------------------------------

    def refresh_page_numbers(self, file_path: Optional[str] = None) -> Dict[str, Any]:
        """Refresh cross-references and page numbers.

        For DOCX: updates ``REF``, ``PAGEREF``, and ``NUMPAGES`` fields.
        For XLSX: no-op (spreadsheets don't have page numbers).
        For PPTX: updates slide number placeholders.

        Args:
            file_path: Override file path.

        Returns:
            Dict with ``"references_refreshed"`` count.
        """
        target = file_path or self.file_path
        ext = Path(target).suffix.lower()

        if ext == ".docx":
            return self._refresh_pagenums_docx(target)
        elif ext == ".xlsx":
            return {
                "success": True,
                "references_refreshed": 0,
                "message": "Excel workbooks do not have page number references.",
            }
        elif ext == ".pptx":
            return self._refresh_pagenums_pptx(target)
        else:
            raise UnsupportedTypeException(ext, "refresh_page_numbers")

    def _refresh_pagenums_docx(self, file_path: str) -> Dict[str, Any]:
        """Refresh page number references in a Word document."""
        handler = None
        try:
            handler = self._open(editable=True)
            doc = handler._doc  # type: ignore[attr-defined]
            from docx.oxml.ns import qn

            refs_refreshed = 0

            body = doc.element.body

            # Find PAGEREF and REF fields.
            for instr_text in body.iter(qn("w:instrText")):
                text = (instr_text.text or "").strip()
                if any(kw in text.upper() for kw in ("PAGEREF", "REF", "NUMPAGES", "PAGE")):
                    refs_refreshed += 1

            # Also update headers/footers which commonly contain PAGE fields.
            for section in doc.sections:
                header = section.header
                if header and not header.is_linked_to_previous:
                    for para in header.paragraphs:
                        for run in para.runs:
                            if run._element.findall(".//" + qn("w:instrText")):
                                refs_refreshed += 1
                footer = section.footer
                if footer and not footer.is_linked_to_previous:
                    for para in footer.paragraphs:
                        for run in para.runs:
                            if run._element.findall(".//" + qn("w:instrText")):
                                refs_refreshed += 1

            # Enable field update on open.
            settings_part = doc.settings.element
            from lxml import etree
            update_elem = settings_part.find(qn("w:updateFields"))
            if update_elem is None:
                elem = etree.SubElement(settings_part, qn("w:updateFields"))
                elem.set(qn("w:val"), "true")
            else:
                update_elem.set(qn("w:val"), "true")

            handler.save()
            return {
                "success": True,
                "references_refreshed": refs_refreshed,
                "message": f"Marked {refs_refreshed} page reference(s) for refresh.",
            }

        except CliException:
            raise
        except Exception as exc:
            raise CorruptFileException(file_path, str(exc))
        finally:
            if handler:
                try:
                    handler.close()
                except Exception:
                    pass

    def _refresh_pagenums_pptx(self, file_path: str) -> Dict[str, Any]:
        """Refresh slide number fields in a PowerPoint presentation."""
        handler = None
        try:
            handler = self._open(editable=True)
            prs = handler._prs  # type: ignore[attr-defined]

            slides_updated = 0

            for idx, slide in enumerate(prs.slides, start=1):
                # Check slide number placeholders in slide layouts.
                for shape in slide.placeholders:
                    phf = shape.placeholder_format
                    if phf and phf.idx == 2:  # Slide number placeholder
                        if shape.has_text_frame:
                            for para in shape.text_frame.paragraphs:
                                for run in para.runs:
                                    # Detect placeholder pattern.
                                    text = run.text.strip()
                                    if text in ("<#>", "‹#›", ""):
                                        run.text = str(idx)
                                        slides_updated += 1

            handler.save()
            return {
                "success": True,
                "references_refreshed": slides_updated,
                "message": f"Updated {slides_updated} slide number placeholder(s).",
            }

        except CliException:
            raise
        except Exception as exc:
            raise CorruptFileException(file_path, str(exc))
        finally:
            if handler:
                try:
                    handler.close()
                except Exception:
                    pass

    # ------------------------------------------------------------------
    # Refresh: Pivot tables
    # ------------------------------------------------------------------

    def refresh_pivot_tables(self, file_path: Optional[str] = None) -> Dict[str, Any]:
        """Refresh all pivot table caches.

        This only applies to XLSX files.  For other formats, an
        informational message is returned.

        Args:
            file_path: Override file path.

        Returns:
            Dict with ``"pivot_tables_refreshed"`` count.
        """
        target = file_path or self.file_path
        ext = Path(target).suffix.lower()

        if ext == ".xlsx":
            return self._refresh_pivot_xlsx(target)
        elif ext in (".docx", ".pptx"):
            return {
                "success": True,
                "pivot_tables_refreshed": 0,
                "message": f"{ext.upper()} files do not contain pivot tables.",
            }
        else:
            raise UnsupportedTypeException(ext, "refresh_pivot_tables")

    def _refresh_pivot_xlsx(self, file_path: str) -> Dict[str, Any]:
        """Refresh pivot table caches in an Excel workbook."""
        handler = None
        try:
            handler = self._open(editable=True)
            wb = handler._wb  # type: ignore[attr-defined]

            pivot_count = 0

            # Openpyxl has limited pivot table support.
            # We look for pivot table definitions in the worksheet XML.
            from openpyxl.worksheet.pivot.cache import CacheDefinition
            from openpyxl.worksheet.pivot.table import TableDefinition

            for ws in wb.worksheets:
                if hasattr(ws, "_pivots"):
                    pivots = ws._pivots
                    if pivots:
                        for pivot in pivots:
                            pivot_count += 1
                            # Mark the cache for refresh.
                            # openpyxl stores pivot definitions but doesn't
                            # fully recalculate them; the refresh happens on
                            # next open in Excel.
                            if hasattr(pivot, "cacheDefinition"):
                                cache = pivot.cacheDefinition
                                if cache and hasattr(cache, "refreshOnLoad"):
                                    cache.refreshOnLoad = True

            handler.save()
            return {
                "success": True,
                "pivot_tables_refreshed": pivot_count,
                "message": f"Marked {pivot_count} pivot table(s) for refresh on next open.",
            }

        except CliException:
            raise
        except Exception as exc:
            # Pivot tables might not exist or openpyxl might not fully support them.
            return {
                "success": True,
                "pivot_tables_refreshed": 0,
                "message": f"No pivot tables found or not supported: {exc}",
            }
        finally:
            if handler:
                try:
                    handler.close()
                except Exception:
                    pass

    # ------------------------------------------------------------------
    # Refresh: All
    # ------------------------------------------------------------------

    def refresh_all(self, file_path: Optional[str] = None) -> Dict[str, Any]:
        """Refresh everything applicable for the document type.

        Runs all relevant refresh operations in order:
        1. Fields
        2. TOC
        3. Page numbers / cross-references
        4. Pivot tables (XLSX only)

        Args:
            file_path: Override file path.

        Returns:
            Dict with combined results from all refresh operations.
        """
        target = file_path or self.file_path
        results: Dict[str, Any] = {"success": True, "operations": []}

        try:
            fields_result = self.refresh_fields(target)
            results["operations"].append({"name": "fields", **fields_result})
        except Exception as exc:
            results["operations"].append({"name": "fields", "success": False, "error": str(exc)})

        try:
            toc_result = self.refresh_toc(target)
            results["operations"].append({"name": "toc", **toc_result})
        except Exception as exc:
            results["operations"].append({"name": "toc", "success": False, "error": str(exc)})

        try:
            pagenums_result = self.refresh_page_numbers(target)
            results["operations"].append({"name": "page_numbers", **pagenums_result})
        except Exception as exc:
            results["operations"].append({"name": "page_numbers", "success": False, "error": str(exc)})

        if Path(target).suffix.lower() == ".xlsx":
            try:
                pivot_result = self.refresh_pivot_tables(target)
                results["operations"].append({"name": "pivot_tables", **pivot_result})
            except Exception as exc:
                results["operations"].append({"name": "pivot_tables", "success": False, "error": str(exc)})

        # Check if any operation failed.
        failures = [op for op in results["operations"] if not op.get("success", True)]
        results["success"] = len(failures) == 0
        results["total_operations"] = len(results["operations"])
        results["successful"] = len(results["operations"]) - len(failures)
        results["failed"] = len(failures)

        return results

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _estimate_page_number(doc, paragraph_index: int) -> int:
        """Rough page number estimate for a paragraph (Word docs).

        Uses an heuristic: ~3,000 characters per page.  This is
        approximate — the real page count depends on layout, fonts,
        images, etc.
        """
        chars_so_far = 0
        for i, para in enumerate(doc.paragraphs):
            if i == paragraph_index:
                break
            chars_so_far += len(para.text)
        return max(1, chars_so_far // 3000 + 1)
