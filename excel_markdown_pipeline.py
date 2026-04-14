"""
Excel → Markdown Field Encoder Pipeline
========================================
Translates Excel forms into SpreadsheetLLM-style markdown representations
with cell classification for downstream field detection (heuristic or LLM).

Usage:
    encoder = ExcelToMarkdownEncoder("my_form.xlsx")
    print(encoder.to_markdown("Sheet1"))       # Markdown encoding
    print(encoder.get_field_map("Sheet1"))      # Label → field address pairs
    print(encoder.get_fillable_fields("Sheet1")) # All detected fillable cells
"""

import json
import re
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


class ExcelToMarkdownEncoder:
    """
    Encodes an Excel workbook into a SpreadsheetLLM-style markdown
    representation with cell metadata (styles, merges, borders, validation)
    for downstream field detection by heuristics or LLMs.
    """

    # Known input-field fill colors (hex RGB without alpha).
    # Add your own template colors here as you discover them.
    INPUT_FILL_COLORS = {"00FFF2CC", "FFF2CC"}

    def __init__(self, filepath):
        self.filepath = filepath
        self.wb = load_workbook(filepath)
        self.wb_data = load_workbook(filepath, data_only=True)

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _cell_style_fingerprint(self, cell):
        fp = {}
        if cell.font and cell.font.bold:
            fp["bold"] = True
        if cell.font and cell.font.color and cell.font.color.rgb and cell.font.color.rgb != "00000000":
            fp["font_color"] = str(cell.font.color.rgb)
        if cell.fill and cell.fill.fgColor and cell.fill.fgColor.rgb:
            rgb = str(cell.fill.fgColor.rgb)
            if rgb not in ("00000000", "0"):
                fp["fill_color"] = rgb
        if cell.border:
            borders = {}
            for side_name in ("left", "right", "top", "bottom"):
                side = getattr(cell.border, side_name)
                if side and side.style:
                    borders[side_name] = side.style
            if borders:
                fp["borders"] = borders
        if cell.alignment and cell.alignment.horizontal:
            fp["h_align"] = cell.alignment.horizontal
        if cell.data_type == "f":
            fp["has_formula"] = True
        return fp if fp else None

    def _get_merged_ranges(self, ws):
        merged = {}
        for mr in ws.merged_cells.ranges:
            for row in range(mr.min_row, mr.max_row + 1):
                for col in range(mr.min_col, mr.max_col + 1):
                    merged[f"{get_column_letter(col)}{row}"] = str(mr)
        return merged

    def _get_validations(self, ws):
        vals = {}
        for dv in ws.data_validations.dataValidation:
            for cell_range in dv.sqref.ranges:
                for row in range(cell_range.min_row, cell_range.max_row + 1):
                    for col in range(cell_range.min_col, cell_range.max_col + 1):
                        vals[f"{get_column_letter(col)}{row}"] = {
                            "type": dv.type,
                            "formula1": str(dv.formula1) if dv.formula1 else None,
                        }
        return vals

    def _is_input_fill(self, cell):
        if not (cell.fill and cell.fill.fgColor and cell.fill.fgColor.rgb):
            return False
        rgb = str(cell.fill.fgColor.rgb).lstrip("0") or "0"
        return any(rgb == (c.lstrip("0") or "0") for c in self.INPUT_FILL_COLORS)

    def _has_any_fill(self, cell):
        if not (cell.fill and cell.fill.fgColor and cell.fill.fgColor.rgb):
            return False
        return str(cell.fill.fgColor.rgb) not in ("00000000", "0")

    def _has_border(self, cell):
        if not cell.border:
            return False
        for s in ("left", "right", "top", "bottom"):
            side = getattr(cell.border, s)
            if side and side.style:
                return True
        return False

    # ------------------------------------------------------------------
    # Cell classification
    # ------------------------------------------------------------------

    def _classify_cell(self, cell, addr, merged, validations):
        # Secondary cells in a merged range are not independent fields
        if addr in merged:
            range_str = merged[addr]
            # The top-left cell of the range owns the value
            top_left = range_str.split(":")[0]
            if addr != top_left:
                return "merged_secondary"

        has_value = cell.value is not None and str(cell.value).strip() != ""
        is_bold = cell.font and cell.font.bold
        is_input = self._is_input_fill(cell)
        has_fill = self._has_any_fill(cell)
        has_border = self._has_border(cell)
        has_validation = addr in validations

        if has_value and is_bold and not is_input:
            return "label"
        if has_value and has_fill and not is_input:
            return "section_header"
        if not has_value and (is_input or has_validation):
            return "fillable_field"
        if not has_value and has_border:
            return "likely_fillable"
        if has_value:
            return "prefilled_data"
        return "empty"

    # ------------------------------------------------------------------
    # Core encoding
    # ------------------------------------------------------------------

    def encode_sheet(self, sheet_name):
        ws = self.wb[sheet_name]
        ws_data = self.wb_data[sheet_name]
        merged = self._get_merged_ranges(ws)
        validations = self._get_validations(ws)

        cells = []
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
            for cell in row:
                addr = f"{get_column_letter(cell.column)}{cell.row}"
                data_cell = ws_data[addr]
                value = cell.value
                display_value = data_cell.value if data_cell.value != value else None

                entry = {"address": addr, "value": value}
                if display_value is not None:
                    entry["display_value"] = display_value

                style = self._cell_style_fingerprint(cell)
                if style:
                    entry["style"] = style
                if addr in merged:
                    entry["merged_range"] = merged[addr]
                if addr in validations:
                    entry["validation"] = validations[addr]

                entry["classification"] = self._classify_cell(cell, addr, merged, validations)
                cells.append(entry)
        return cells

    # ------------------------------------------------------------------
    # Output formats
    # ------------------------------------------------------------------

    def to_markdown(self, sheet_name):
        """SpreadsheetLLM-style markdown encoding with cell classifications."""
        cells = self.encode_sheet(sheet_name)
        lines = [f"# Sheet: {sheet_name}\n"]

        rows = {}
        for c in cells:
            r = int("".join(filter(str.isdigit, c["address"])))
            rows.setdefault(r, []).append(c)

        for row_num in sorted(rows.keys()):
            meaningful = [
                c for c in rows[row_num]
                if c["value"] is not None
                or c["classification"] in ("fillable_field", "likely_fillable")
            ]
            if not meaningful:
                continue
            parts = []
            for c in meaningful:
                val = repr(c["value"]) if c["value"] is not None else '""'
                parts.append(f'{c["address"]}: {val} [{c["classification"]}]')
            lines.append(" | ".join(parts))

        return "\n".join(lines)

    def to_json(self, sheet_name):
        """Full cell-level JSON with styles and classifications."""
        return json.dumps(self.encode_sheet(sheet_name), indent=2, default=str)

    def get_fillable_fields(self, sheet_name):
        """Returns only cells classified as fillable."""
        cells = self.encode_sheet(sheet_name)
        return [
            {
                "address": c["address"],
                "classification": c["classification"],
                "style": c.get("style"),
                "validation": c.get("validation"),
            }
            for c in cells
            if c["classification"] in ("fillable_field", "likely_fillable")
        ]

    def get_field_map(self, sheet_name):
        """
        Maps each fillable cell to its nearest label by checking
        left neighbors (walking through merged secondaries), then top neighbor.
        """
        cells = self.encode_sheet(sheet_name)
        cell_map = {c["address"]: c for c in cells}
        field_map = []

        for c in cells:
            if c["classification"] not in ("fillable_field", "likely_fillable"):
                continue
            col_letter = "".join(filter(str.isalpha, c["address"]))
            row_num = int("".join(filter(str.isdigit, c["address"])))
            col_idx = ord(col_letter) - ord("A") + 1

            label = None

            # Walk left through neighbors (skip merged_secondary cells)
            check_col = col_idx - 1
            while check_col >= 1:
                left_addr = f"{chr(ord('A') + check_col - 1)}{row_num}"
                left = cell_map.get(left_addr)
                if not left:
                    break
                if left["classification"] == "label" and left["value"]:
                    label = str(left["value"])
                    break
                if left["classification"] == "merged_secondary":
                    check_col -= 1
                    continue
                break

            # Fall back to top neighbor
            if label is None and row_num > 1:
                top_addr = f"{col_letter}{row_num - 1}"
                top = cell_map.get(top_addr)
                if top and top["classification"] in ("label", "section_header") and top["value"]:
                    label = str(top["value"])

            field_map.append({
                "label": label,
                "field_address": c["address"],
                "classification": c["classification"],
            })

        return field_map

    # ------------------------------------------------------------------
    # FillFlow payload generation
    # ------------------------------------------------------------------

    # Type inference patterns: (compiled regex, field_type)
    TYPE_PATTERNS = [
        (re.compile(r"date|dob|birth.?day|start.?date|end.?date|expir|obtain", re.I), "date"),
        (re.compile(r"email|e-mail", re.I), "email"),
        (re.compile(r"phone|tel|fax|mobile|cell", re.I), "tel"),
        (re.compile(r"salary|wage|amount|price|cost|income|pay|bonus|rate|budget", re.I), "number"),
        (re.compile(r"age|year|zip|postal|ssn|id\b|number$", re.I), "text"),
        (re.compile(r"address|street|description|notes|comments|remarks", re.I), "textarea"),
    ]

    # Labels that strongly imply required fields
    REQUIRED_PATTERNS = re.compile(
        r"first.?name|last.?name|email|start.?date|job.?title|position|employee.?id",
        re.I,
    )

    @staticmethod
    def _slugify(label):
        if not label:
            return None
        s = re.sub(r"\(.*?\)", "", label).strip()
        s = re.sub(r"[^\w\s]", "", s)
        s = re.sub(r"\s+", "_", s.strip()).lower()
        s = re.sub(r"_+", "_", s).strip("_")
        return s or None

    def _infer_type(self, label, validation=None):
        if validation and validation.get("type") == "list":
            return "select"
        if not label:
            return "text"
        for pattern, field_type in self.TYPE_PATTERNS:
            if pattern.search(label):
                return field_type
        return "text"

    def _infer_required(self, label, cell=None):
        if not label:
            return False
        if "*" in label:
            return True
        if self.REQUIRED_PATTERNS.search(label):
            return True
        return False

    def _extract_select_options(self, validation):
        if not validation or validation.get("type") != "list":
            return None
        formula = validation.get("formula1")
        if formula and "," in formula:
            return [o.strip().strip('"') for o in formula.split(",")]
        return None

    def _detect_section_groups(self, sheet_name):
        cells = self.encode_sheet(sheet_name)
        ws = self.wb[sheet_name]
        max_col = ws.max_column or 4
        sections = []

        for c in cells:
            if not c["value"]:
                continue
            row = int("".join(filter(str.isdigit, c["address"])))

            is_section = False
            if c["classification"] == "section_header":
                is_section = True
            elif c["classification"] == "label":
                merged = c.get("merged_range")
                if merged:
                    # Only count as section if merge spans >= 75% of sheet width
                    parts = merged.split(":")
                    if len(parts) == 2:
                        start_col = ord(parts[0].rstrip("0123456789")) - ord("A") + 1
                        end_col = ord(parts[1].rstrip("0123456789")) - ord("A") + 1
                        span = end_col - start_col + 1
                        if span >= max_col * 0.75:
                            is_section = True
                # An all-caps label with a fill color is a section header
                if not is_section and c.get("style", {}).get("fill_color") and str(c["value"]).isupper():
                    is_section = True

            if is_section:
                sections.append({
                    "name": str(c["value"]).strip(),
                    "start_row": row,
                })

        return sections
        return sections

    def _find_section_for_row(self, row, sections):
        current = None
        for s in sections:
            if s["start_row"] <= row:
                current = s["name"]
            else:
                break
        return current

    def _detect_tracker_columns(self, sheet_name):
        """
        Detect header rows for tracker-style sections (education, certs)
        where a row of labels is followed by multiple empty fillable rows.
        Returns {row_num: [header_labels_by_col_index]}
        """
        cells = self.encode_sheet(sheet_name)
        rows = {}
        for c in cells:
            r = int("".join(filter(str.isdigit, c["address"])))
            rows.setdefault(r, []).append(c)

        tracker_headers = {}
        sorted_rows = sorted(rows.keys())

        for i, row_num in enumerate(sorted_rows):
            row_cells = rows[row_num]
            labels = [c for c in row_cells if c["classification"] == "label"]
            if len(labels) < 2:
                continue
            # Check if next row is all fillable
            if i + 1 < len(sorted_rows):
                next_row = rows.get(sorted_rows[i + 1], [])
                fillable_in_next = [c for c in next_row if c["classification"] in ("fillable_field", "likely_fillable")]
                if len(fillable_in_next) >= len(labels):
                    header_map = {}
                    for lc in labels:
                        col = "".join(filter(str.isalpha, lc["address"]))
                        header_map[col] = str(lc["value"])
                    tracker_headers[row_num] = header_map

        return tracker_headers

    def to_fillflow_payload(self, sheet_name, max_retries=2, relevant_files=None):
        """
        Generates a FillFlow-compatible JSON payload from the Excel form,
        matching the web form field schema:
        {
            "filepath", "title", "context", "fields": [...], "max_retries", "relevant_files"
        }
        """
        cells = self.encode_sheet(sheet_name)
        cell_map = {c["address"]: c for c in cells}
        field_map = self.get_field_map(sheet_name)
        sections = self._detect_section_groups(sheet_name)
        tracker_headers = self._detect_tracker_columns(sheet_name)

        # Detect title from first row
        title = sheet_name
        for c in cells:
            if c["value"] and int("".join(filter(str.isdigit, c["address"]))) == 1:
                title = str(c["value"])
                break

        # Build context from section headers
        section_names = [s["name"] for s in sections]
        context = f"{title} with sections: {', '.join(section_names)}" if section_names else title

        # Track which tracker rows we've seen to compute row_index
        tracker_row_counters = {}  # keyed by header_row_num

        fields = []
        for entry in field_map:
            addr = entry["field_address"]
            label = entry["label"]
            classification = entry["classification"]
            col_letter = "".join(filter(str.isalpha, addr))
            row_num = int("".join(filter(str.isdigit, addr)))

            cell_data = cell_map.get(addr, {})
            validation = cell_data.get("validation")

            # Check if this field belongs to a tracker section
            group = None
            row_index = None
            effective_label = label

            for header_row, header_map in tracker_headers.items():
                if row_num > header_row and col_letter in header_map:
                    # Don't match past the next section boundary
                    next_section_row = None
                    for s in sections:
                        if s["start_row"] > header_row:
                            next_section_row = s["start_row"]
                            break
                    if next_section_row and row_num >= next_section_row:
                        continue

                    # Match if label matches header OR if label is None (deeper tracker row)
                    if label == header_map.get(col_letter) or label is None:
                        effective_label = header_map[col_letter]
                        group_key = header_row
                        if group_key not in tracker_row_counters:
                            tracker_row_counters[group_key] = {}
                        if row_num not in tracker_row_counters[group_key]:
                            tracker_row_counters[group_key][row_num] = len(tracker_row_counters[group_key])
                        row_index = tracker_row_counters[group_key][row_num]
                        group = self._find_section_for_row(header_row, sections)
                        break

            field_type = self._infer_type(effective_label, validation)
            name = self._slugify(effective_label)

            # Deduplicate names for tracker rows
            if row_index is not None and name:
                name = f"{name}_{row_index}"

            field = {
                "selector": addr,
                "label": effective_label,
                "type": field_type,
                "name": name,
                "required": self._infer_required(effective_label),
            }

            if field_type == "select":
                options = self._extract_select_options(validation)
                if options:
                    field["options"] = options

            if group:
                field["group"] = group
                field["row_index"] = row_index

            # Add section context
            section = self._find_section_for_row(row_num, sections)
            if section and not group:
                field["section"] = section

            fields.append(field)

        payload = {
            "filepath": self.filepath,
            "title": title,
            "context": context,
            "fields": fields,
            "max_retries": max_retries,
            "relevant_files": relevant_files,
        }

        return payload


# ------------------------------------------------------------------
# CLI entry point
# ------------------------------------------------------------------
if __name__ == "__main__":
    import sys

    if len(sys.argv) < 2:
        print("Usage: python excel_markdown_pipeline.py <file.xlsx> [sheet_name]")
        sys.exit(1)

    filepath = sys.argv[1]
    encoder = ExcelToMarkdownEncoder(filepath)
    sheet = sys.argv[2] if len(sys.argv) > 2 else encoder.wb.sheetnames[0]

    mode = sys.argv[3] if len(sys.argv) > 3 else "all"

    if mode in ("all", "markdown"):
        print(encoder.to_markdown(sheet))

    if mode in ("all", "fields"):
        print(f"\n--- Fillable fields: {len(encoder.get_fillable_fields(sheet))} ---")
        fmap = encoder.get_field_map(sheet)
        for entry in fmap:
            lbl = entry["label"] or "(unlabeled)"
            print(f"  {lbl:>35s}  ->  {entry['field_address']}")

    if mode in ("all", "payload"):
        payload = encoder.to_fillflow_payload(sheet)
        print("\n--- FillFlow Payload ---")
        print(json.dumps(payload, indent=2, default=str))
