import base64
import logging
import os
import re
import tempfile
from io import BytesIO
from pathlib import Path
from typing import Dict, Any

import win32com.client

from app.services.delta_parser import DeltaParser

logger = logging.getLogger(__name__)

ITEMS_TABLE_START_ROW = 15
ITEMS_TABLE_END_ROW = 16

DELTA_FIELDS = frozenset({
    "justification",
    "description",
    "justification_items",
    "general_obligations",
    "specific_obligations",
})


SIGNATURE_IMAGE = "signature.png"


class WordEngine:
    def __init__(self, template_path: str):
        self._template_path = Path(template_path)
        self._validate_template()
        self._delta_parser = DeltaParser()
        sig_path = self._template_path.parent.resolve() / SIGNATURE_IMAGE
        self._signature_path = str(sig_path) if sig_path.is_file() else None

    def _validate_template(self) -> None:
        if not self._template_path.is_file():
            raise FileNotFoundError(
                f"Template not found at: {self._template_path}"
            )

    def fill_and_encode(
        self, data: Dict[str, Any], asset_id: int | None = None
    ) -> str:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False

        try:
            doc = word.Documents.Open(str(self._template_path.absolute()))
            table = doc.Tables(1)
            table.AllowAutoFit = False
            values = self._build_field_values(data)

            self._fill_placeholders(table, values)
            self._fill_append_fields(table, values)
            self._fill_signature_fields(table, values)
            self._fill_obligations(table, values)
            self._fill_items_table(table, values)
            self._fill_boolean_fields(table, values)

            buf = BytesIO()
            with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
                temp_pdf = tmp.name

            doc.SaveAs(temp_pdf, FileFormat=17)
            doc.Close(SaveChanges=False)

            with open(temp_pdf, "rb") as f:
                buf.write(f.read())

            if asset_id is not None:
                output_dir = Path("output")
                output_dir.mkdir(exist_ok=True)
                output_path = output_dir / f"solicitud_{asset_id}.pdf"
                if output_path.exists():
                    output_path.unlink()
                with open(output_path, "wb") as f:
                    f.write(buf.getvalue())
                logger.info("PDF saved to %s", output_path)

            os.unlink(temp_pdf)

            buf.seek(0)
            return base64.b64encode(buf.read()).decode("utf-8")
        except Exception:
            logger.exception("Failed to fill Word template")
            raise
        finally:
            word.Quit()

    def _fill_placeholders(
        self, table: "COMObject", values: Dict[str, str]
    ) -> None:
        date_val = values.get("date_request", "")
        if date_val:
            self._set_cell(table, 1, 2, date_val, preserve_width=False)

    def _fill_append_fields(
        self, table: "COMObject", values: Dict[str, str]
    ) -> None:
        name = values.get("name_applicant", "").strip()
        if name:
            self._set_cell(table, 5, 2, name)

        process = values.get("name_process", "").strip()
        if process:
            self._set_cell(table, 6, 2, process)

        justification = values.get("justification", "").strip()
        if justification:
            self._set_cell(table, 9, 1, justification)

        description = values.get("description", "").strip()
        if description:
            self._append_to_cell(table, 12, 1, description)

        observations = values.get("observations", "").strip()
        if observations:
            self._append_to_cell(table, 27, 1, observations)

    def _fill_signature_fields(
        self, table: "COMObject", values: Dict[str, str]
    ) -> None:
        from datetime import datetime
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        name = values.get("name_applicant", "").strip()
        cedula = values.get("applicant_signature_code", "").strip()
        if name or cedula:
            self._insert_signature(table, 22, 3, name, cedula, now)

        name = values.get("name_director", "").strip()
        cedula = values.get("director_signature_code", "").strip()
        if name or cedula:
            self._insert_signature(table, 23, 3, name, cedula, now)

        cedula = values.get("assistant_manager_signature_code", "").strip()
        if cedula:
            self._insert_signature(table, 24, 3, "", cedula, now)

        cedula = values.get("manager_signature_code", "").strip()
        if cedula:
            self._insert_signature(table, 25, 3, "", cedula, now)

    def _insert_signature(
        self, table: "COMObject", row: int, col: int,
        name: str, cedula: str, date: str,
    ) -> None:
        try:
            cell = table.Cell(row, col)
            cell.Range.Text = ""

            lines = [p for p in [name, f"C.C. {cedula}" if cedula else "", date] if p]
            if not lines:
                return

            if self._signature_path:
                inline_shape = cell.Range.InlineShapes.AddPicture(
                    self._signature_path
                )
                inline_shape.Width = 35
                inline_shape.Height = 35

            cell.Range.InsertAfter(chr(11).join(lines))
            pf = cell.Range.ParagraphFormat
            pf.Alignment = 0
            pf.LeftIndent = 42
            pf.FirstLineIndent = -35 if self._signature_path else 0
        except Exception as e:
            logger.warning("Could not insert signature at [%d,%d]: %s", row, col, e)

    def _fill_obligations(
        self, table: "COMObject", values: Dict[str, str]
    ) -> None:
        gen = values.get("general_obligations", "").strip()
        spec = values.get("specific_obligations", "").strip()

        lines = []
        if gen:
            lines.append("Generales:")
            for line in gen.replace("\r", "").split("\n"):
                line = line.strip()
                if line:
                    lines.append("  \u2022 " + line)

        if spec:
            if lines:
                lines.append("")
            lines.append("Especificas:")
            for line in spec.replace("\r", "").split("\n"):
                line = line.strip()
                if line:
                    lines.append("  \u2022 " + line)

        if lines:
            self._set_cell(table, 21, 1, "\n".join(lines) + "\n")

    def _parse_items(self, text: str) -> list[tuple[str, str, str, str]]:
        lines = [l.strip() for l in text.split("\n") if l.strip()]
        if len(lines) <= 5:
            return []
        body = lines[5:]

        items = []
        i = 0
        while i < len(body):
            line = body[i]
            if not re.match(r"^\d+(\.\d+)?$", line):
                i += 1
                continue
            item_num = line
            i += 1
            if i >= len(body):
                break
            desc = body[i]
            i += 1
            if i >= len(body):
                items.append((item_num, desc, "", ""))
                break
            nxt = body[i]
            if re.match(r"^\d+(\.\d+)?$", nxt):
                items.append((item_num, desc, "", ""))
                continue
            unit = nxt
            i += 1
            if i >= len(body):
                items.append((item_num, desc, unit, ""))
                break
            qty = body[i]
            i += 1
            items.append((item_num, desc, unit, qty))

        return items

    def _fill_items_table(
        self, table: "COMObject", values: Dict[str, str]
    ) -> None:
        raw = values.get("justification_items", "").strip()
        if not raw:
            return
        items = self._parse_items(raw)
        data_rows = [(num, desc, unit, qty) for num, desc, unit, qty in items if unit and qty]
        for idx, (num, desc, unit, qty) in enumerate(data_rows):
            row = ITEMS_TABLE_START_ROW + idx
            if row > ITEMS_TABLE_END_ROW:
                break
            self._set_cell(table, row, 2, desc)
            self._set_cell(table, row, 3, qty)
            self._set_cell(table, row, 4, unit)

    def _fill_boolean_field(
        self, table: "COMObject", row: int, col: int, value: str
    ) -> None:
        try:
            cell = table.Cell(row, col)
            text = cell.Range.Text
            text = re.sub(r"_{3,}", " [ ]", text)
            if value == "S":
                text = re.sub(r"SI\s*\[ \]", "SI [X]", text)
            elif value == "N":
                text = re.sub(r"NO\s*\[ \]", "NO [X]", text)
            cell.Range.Text = text
        except Exception as e:
            logger.warning("Could not fill boolean cell [%d,%d]: %s", row, col, e)

    def _fill_boolean_fields(
        self, table: "COMObject", values: Dict[str, str]
    ) -> None:
        self._fill_boolean_field(table, 17, 1, values.get("exclusivity", "N"))
        self._fill_boolean_field(table, 26, 1, values.get("including_annual_plan", "N"))

    def _set_cell(
        self, table: "COMObject", row: int, col: int, text: str,
        preserve_width: bool = True,
    ) -> None:
        try:
            cell = table.Cell(row, col)
            orig_width = cell.Width if preserve_width else None
            cell.Range.Text = text
            if orig_width and orig_width > 0:
                cell.Width = orig_width
        except Exception as e:
            logger.warning("Could not set cell [%d,%d]: %s", row, col, e)

    def _append_to_cell(
        self, table: "COMObject", row: int, col: int, text: str
    ) -> None:
        try:
            cell = table.Cell(row, col)
            cell.Range.InsertAfter("\n" + text)
        except Exception as e:
            logger.warning("Could not append to cell [%d,%d]: %s", row, col, e)

    def _build_field_values(self, data: Dict[str, Any]) -> Dict[str, str]:
        values = {}
        for sql_key, raw in data.items():
            if sql_key in DELTA_FIELDS:
                values[sql_key] = self._delta_parser.to_plain_text(raw)
            else:
                values[sql_key] = "" if raw is None else str(raw)
        return values