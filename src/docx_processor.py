
from pathlib import Path
from html import escape
from html.parser import HTMLParser
import re

from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from docling.datamodel.base_models import InputFormat
from docling.document_converter import DocumentConverter


# =============================================================
# HTML TABLE PARSER
# =============================================================

class TableHTMLParser(HTMLParser):
    """
    Parse HTML table and preserve colspan / rowspan.

    Each cell:
        {
            "text": "...",
            "colspan": 1,
            "rowspan": 1
        }
    """

    def __init__(self):
        super().__init__(convert_charrefs=True)

        self.rows = []
        self.current_row = None
        self.current_cell = None
        self.in_table = False

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)

        if tag == "table":
            self.in_table = True

        elif tag == "tr" and self.in_table:
            self.current_row = []

        elif tag in ("td", "th") and self.current_row is not None:
            self.current_cell = {
                "text": "",
                "colspan": int(attrs.get("colspan", 1)),
                "rowspan": int(attrs.get("rowspan", 1)),
            }

        elif tag == "br" and self.current_cell is not None:
            self.current_cell["text"] += "\n"

    def handle_startendtag(self, tag, attrs):
        if tag == "br" and self.current_cell is not None:
            self.current_cell["text"] += "\n"

    def handle_data(self, data):
        if self.current_cell is not None:
            self.current_cell["text"] += data

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self.current_cell is not None:
            self.current_cell["text"] = self.current_cell["text"].strip()

            self.current_row.append(self.current_cell)
            self.current_cell = None

        elif tag == "tr" and self.current_row is not None:
            if self.current_row:
                self.rows.append(self.current_row)

            self.current_row = None

        elif tag == "table":
            self.in_table = False


# =============================================================
# DOCX PROCESSOR
# =============================================================

class DocxProcessor:
    """
    Process one DOCX file.

    Flow:
        DOCX
        -> extract tables using python-docx
        -> convert each extracted table to HTML
        -> Docling: HTML -> Markdown
        -> Detect table type
            -> DATA: HTML -> one text block per row, with column names
            -> FORM: HTML -> label/value lines
            -> TEXT: HTML -> plain lines
            -> UNKNOWN: keep the Docling Markdown table
        -> replace original tables with Semantic Text
        -> save DOCX
    """

    JOB_SECTIONS = [
        "MÔ TẢ CHỨC DANH",
        "VAI TRÒ & MỤC TIÊU",
        "THẨM QUYỀN",
        "NHIỆM VỤ TRỌNG TÂM",
    ]

    def __init__(self, settings_path=Path("local.settings.json")):
        # Keep settings_path for backward compatibility.
        # No Azure OpenAI is used.
        self.converter = DocumentConverter()

    # ---------------------------------------------------------
    # COMMON HELPERS
    # ---------------------------------------------------------

    @staticmethod
    def normalize_text(text):
        return re.sub(r"\s+", " ", text or "").strip()

    @staticmethod
    def normalize_header(text):
        return re.sub(
            r"\s+",
            " ",
            (text or "").strip().lower()
        )

    # ---------------------------------------------------------
    # 1. LOAD DOCUMENT
    # ---------------------------------------------------------

    def load_document(self, input_path):
        input_path = Path(input_path)

        if not input_path.exists():
            raise FileNotFoundError(
                f"File not found: {input_path}"
            )

        if input_path.suffix.lower() != ".docx":
            raise ValueError(
                "Input file must be a DOCX file."
            )

        return Document(input_path)

    # ---------------------------------------------------------
    # 2. DETECT TABLES
    # ---------------------------------------------------------

    def detect_tables(self, doc):
        tables_need_docling = []
        tables_skipped = []

        for table_index, table in enumerate(doc.tables):
            rows = [
                [
                    cell.text.strip()
                    for cell in row.cells
                ]
                for row in table.rows
            ]

            has_content = any(
                value
                for row in rows
                for value in row
            )

            if len(rows) >= 2 and has_content:
                tables_need_docling.append(table_index)
            else:
                tables_skipped.append(table_index)

        return tables_need_docling, tables_skipped

    # ---------------------------------------------------------
    # 3. EXTRACT TABLE -> HTML
    # ---------------------------------------------------------

    def table_to_html(self, table):
        """
        Extract one DOCX table and convert it to HTML.

        Preserve:
            - Horizontal merge: colspan
            - Vertical merge: rowspan
        """

        grid = table._tbl.tblGrid
        total_columns = len(grid.gridCol_lst)

        if total_columns == 0:
            total_columns = max(
                (len(row.cells) for row in table.rows),
                default=0
            )

        active_vertical_merges = {}
        html_rows = []

        for row in table.rows:
            row_cells = []
            column_index = 0

            for tc in row._tr.tc_lst:
                tc_pr = tc.tcPr

                # ---------------------------------------------
                # Horizontal merge: gridSpan
                # ---------------------------------------------

                colspan = 1

                if (
                    tc_pr is not None
                    and tc_pr.gridSpan is not None
                ):
                    colspan = int(tc_pr.gridSpan.val)

                # Word may indent a row by skipping grid columns
                if tc is row._tr.tc_lst[0]:
                    colspan += row.grid_cols_before

                if tc is row._tr.tc_lst[-1]:
                    colspan += row.grid_cols_after

                # ---------------------------------------------
                # Vertical merge: vMerge
                # ---------------------------------------------

                vmerge_value = None

                if (
                    tc_pr is not None
                    and tc_pr.vMerge is not None
                ):
                    # In Word XML:
                    # <w:vMerge w:val="restart"/> = start
                    # <w:vMerge/> = continue

                    vmerge_value = (
                        tc_pr.vMerge.val or "continue"
                    )

                # ---------------------------------------------
                # Extract cell text
                # ---------------------------------------------

                paragraphs = tc.xpath("./w:p")

                cell_text = "\n".join(
                    paragraph.text.strip()
                    for paragraph in paragraphs
                    if paragraph.text.strip()
                )

                cell_text = escape(cell_text).replace(
                    "\n",
                    "<br>"
                )

                # ---------------------------------------------
                # Continuation of vertical merge
                # ---------------------------------------------

                if vmerge_value == "continue":
                    origin = active_vertical_merges.get(
                        column_index
                    )

                    if origin is not None:
                        origin["rowspan"] += 1

                    column_index += colspan
                    continue

                # ---------------------------------------------
                # New cell
                # ---------------------------------------------

                cell = {
                    "text": cell_text,
                    "colspan": colspan,
                    "rowspan": 1,
                }

                if vmerge_value == "restart":
                    for col in range(
                        column_index,
                        column_index + colspan
                    ):
                        active_vertical_merges[col] = cell

                else:
                    for col in range(
                        column_index,
                        column_index + colspan
                    ):
                        active_vertical_merges.pop(col, None)

                row_cells.append(cell)
                column_index += colspan

            html_rows.append(row_cells)

        # ---------------------------------------------
        # Generate HTML
        # ---------------------------------------------

        html = [
            "<html>",
            "<body>",
            "<table border='1'>",
        ]

        for row_cells in html_rows:
            html.append("<tr>")

            for cell in row_cells:
                attrs = []

                if cell["colspan"] > 1:
                    attrs.append(
                        f'colspan="{cell["colspan"]}"'
                    )

                if cell["rowspan"] > 1:
                    attrs.append(
                        f'rowspan="{cell["rowspan"]}"'
                    )

                attr_text = (
                    " " + " ".join(attrs)
                    if attrs
                    else ""
                )

                html.append(
                    f"<td{attr_text}>{cell['text']}</td>"
                )

            html.append("</tr>")

        html.extend([
            "</table>",
            "</body>",
            "</html>",
        ])

        return "\n".join(html)

    def prepare_tables_for_docling(
        self,
        doc,
        tables_need_docling
    ):
        tables_for_docling = []

        for table_index in tables_need_docling:
            table = doc.tables[table_index]

            table_html = self.table_to_html(table)

            tables_for_docling.append({
                "table_index": table_index,
                "html": table_html,
            })

        return tables_for_docling

    # ---------------------------------------------------------
    # 4. DOCLING: HTML -> MARKDOWN
    # ---------------------------------------------------------

    def convert_table_to_markdown(self, table_html):
        result = self.converter.convert_string(
            content=table_html,
            format=InputFormat.HTML,
            name="extracted_table.html",
        )

        if result.document is None:
            raise ValueError(
                "Docling could not convert the extracted table."
            )

        markdown = result.document.export_to_markdown()

        if not markdown or not markdown.strip():
            raise ValueError(
                "Docling returned empty Markdown."
            )

        return markdown.strip()

    # ---------------------------------------------------------
    # 6. DETECT TABLE TYPE
    # ---------------------------------------------------------

    def detect_table_type(
        self,
        html: str,
        markdown: str,
        document_format: str = "VBLQ",
    ) -> str:
        if document_format == "SILA":
            table_type = self.detect_sila_table_type(html)

            if table_type != "UNKNOWN":
                return table_type

        return self.detect_layout_type(html)

    def detect_layout_type(self, html: str) -> str:
        """Detect the table type from its HTML layout, not its wording."""

        parser = TableHTMLParser()
        parser.feed(html)

        parts = self.split_table_grid(parser.rows)
        is_data = False

        if parts is not None:
            titles, header, body = parts
            is_data = (
                self.get_column_labels(header, has_title=bool(titles))
                is not None
                and any(cell["text"] for row in body for cell in row)
            )

            if is_data and not titles:
                return "DATA"

        rows = [
            [
                self.normalize_text(cell["text"])
                for cell in row
                if cell["text"]
            ]
            for row in parser.rows
        ]
        rows = [row for row in rows if row]

        def count_pairs(is_label):
            return sum(
                len(row) % 2 == 0 and all(map(is_label, row[::2]))
                for row in rows
            )

        label_rows = count_pairs(
            lambda text: text.startswith("-") or text.endswith((":", "："))
        )

        if label_rows >= 2 and label_rows >= len(rows) * 0.3:
            return "FORM"

        if is_data:
            return "DATA"

        def is_number(text):
            return re.match(r"^\d+\.?$", text)

        is_numbered_list = (
            rows
            and is_number(rows[0][0])
            and count_pairs(is_number) >= len(rows) / 2
        )

        # No rows below the header: form heading, formula, signature
        if is_numbered_list or (parts is not None and not body):
            return "TEXT"

        return "UNKNOWN"

    def detect_sila_table_type(self, html: str) -> str:
        parser = TableHTMLParser()
        parser.feed(html)

        rows = parser.rows
        if not rows:
            return "UNKNOWN"

        row_lengths = [len(row) for row in rows]
        non_empty_cells = [
            cell
            for row in rows
            for cell in row
            if self.normalize_text(cell["text"])
        ]
        single_column_rows = sum(
            1 for length in row_lengths
            if length == 1
        )
        paired_rows = sum(
            1 for length in row_lengths
            if length == 2
        )
        has_full_width_row = any(
            cell["colspan"] > 1
            for row in rows
            for cell in row
        )
        long_content_cells = sum(
            1 for cell in non_empty_cells
            if len(self.normalize_text(cell["text"])) >= 120
        )

        if (
            len(rows) >= 3
            and paired_rows >= 2
            and has_full_width_row
            and long_content_cells >= 1
        ):
            return "SILA_CASE"

        print(
            "SILA layout not recognized: "
            f"rows={len(rows)}, "
            f"row_lengths={row_lengths}, "
            f"single_column_rows={single_column_rows}, "
            f"paired_rows={paired_rows}, "
            f"full_width={has_full_width_row}, "
            f"long_content_cells={long_content_cells}"
        )
        return "UNKNOWN"

    # ---------------------------------------------------------
    # 8. HTML -> SEMANTIC TEXT
    # ---------------------------------------------------------

    def html_to_list_text(self, html: str) -> str:
        parser = TableHTMLParser()
        parser.feed(html)

        output = []

        for row in parser.rows:
            cells = [
                self.normalize_text(cell["text"])
                for cell in row
                if cell["text"].strip()
            ]

            if not cells:
                continue

            # Tiêu đề section
            if len(cells) == 1:
                text = cells[0]

                if text.isupper():
                    output.append(f"\n## {text}")
                else:
                    output.append(text)

                continue

            # Danh sách dạng số thứ tự + nội dung
            if len(cells) % 2 == 0:
                pairs = []

                for i in range(0, len(cells), 2):
                    number = cells[i].strip()
                    content = cells[i + 1].strip()

                    if re.match(r"^\d+\.?$", number):
                        pairs.append(f"{number} {content}")
                    else:
                        pairs = []
                        break

                if pairs:
                    output.extend(pairs)
                    continue

            # Các dòng không nhận diện được cấu trúc:
            # Giữ nguyên thứ tự nội dung, không tự suy luận.
            output.append(" | ".join(cells))

        return "\n".join(output).strip()

    def html_to_job_description_text(self, html):
        """
        Convert Job Description HTML into Semantic Text.

        Preserve original cell boundaries and merge information.

        Does not use Docling Markdown as the structural source,
        because Markdown may duplicate merged-cell content.
        """

        parser = TableHTMLParser()
        parser.feed(html)

        if not parser.rows:
            raise ValueError(
                "Cannot parse Job Description HTML table."
            )

        output = []
        current_section = None

        section_names = {
            self.normalize_text(section).upper()
            for section in self.JOB_SECTIONS
        }

        for row in parser.rows:

            cells = [
                cell
                for cell in row
                if self.normalize_text(cell["text"])
            ]

            if not cells:
                continue

            # ---------------------------------------------
            # Single cell: title, section or content
            # ---------------------------------------------

            if len(cells) == 1:
                cell = cells[0]

                text = self.normalize_text(
                    cell["text"]
                )

                normalized = text.upper()

                is_full_width = (
                    cell["colspan"] > 1
                    or cell["rowspan"] > 1
                )

                if normalized in section_names:
                    current_section = normalized

                    output.append(
                        f"\n## {normalized}"
                    )

                elif (
                    normalized == "MÔ TẢ CHỨC DANH"
                    or (
                        is_full_width
                        and normalized in section_names
                    )
                ):
                    output.append(
                        f"\n## {normalized}"
                    )

                else:
                    output.append(text)

                continue

            # ---------------------------------------------
            # Multiple cells
            # ---------------------------------------------

            parts = [
                self.normalize_text(cell["text"])
                for cell in cells
            ]

            # ---------------------------------------------
            # Detect label-value pairs
            # ---------------------------------------------

            is_label_value_row = (
                len(cells) >= 2
                and len(cells) % 2 == 0
            )

            if is_label_value_row:
                for index in range(0, len(cells), 2):
                    label = parts[index]
                    value = parts[index + 1]

                    is_label = (
                        label.startswith("-")
                        or label.endswith(":")
                        or label.endswith("：")
                    )

                    if not is_label:
                        is_label_value_row = False
                        break

            if is_label_value_row:
                for index in range(0, len(cells), 2):
                    label = parts[index]
                    value = parts[index + 1]

                    label = label.lstrip("-").strip()
                    label = label.rstrip(":：").strip()

                    if value:
                        output.append(
                            f"- **{label}:** {value}"
                        )
                    else:
                        output.append(
                            f"- **{label}:**"
                        )

            else:
                # Preserve original content without guessing
                # relationships between merged cells.
                output.append(
                    " | ".join(parts)
                )

        semantic_text = "\n".join(output).strip()

        if not semantic_text:
            raise ValueError(
                "Job Description Semantic Text is empty."
            )

        return semantic_text

    def html_to_sila_case_text(self, html: str) -> str:
        parser = TableHTMLParser()
        parser.feed(html)

        lines = []
        for row in parser.rows:
            cells = [
                self.normalize_text(cell["text"])
                for cell in row
                if self.normalize_text(cell["text"])
            ]
            if not cells:
                continue

            if len(cells) == 1:
                lines.append(cells[0])
            elif len(cells) == 2:
                label, value = cells
                lines.append(
                    f"- **{label}:** {value}"
                    if value
                    else f"- **{label}:**"
                )
            else:
                lines.append(" | ".join(cells))

        semantic_text = "\n".join(lines).strip()
        if not semantic_text:
            raise ValueError("SILA_CASE semantic text is empty.")

        return semantic_text

    def html_to_data_text(self, html: str) -> str:
        """Convert a table with column names, one block per row."""

        parser = TableHTMLParser()
        parser.feed(html)

        titles, header, body = self.split_table_grid(parser.rows)
        labels = self.get_column_labels(header, has_title=bool(titles))
        blocks = []

        for row in titles:
            title = " | ".join(self.get_row_texts(row))

            if title:
                blocks.append(f"**{title}**")

        # Blank form columns would otherwise lose their names
        if not all(
            any(
                row[index]["text"]
                for row in body
                if any(cell is not row[0] for cell in row)
            )
            for index in range(len(labels))
        ):
            blocks.append(f"**Các cột:** {'; '.join(dict.fromkeys(labels))}")

        previous = [""] * len(labels)

        for row in body:
            # Full-width row: title of the rows below it
            if all(cell is row[0] for cell in row):
                title = self.normalize_text(row[0]["text"])

                if title:
                    blocks.append(f"**{title}**")
                    previous = [""] * len(labels)

                continue

            values = [cell["text"] for cell in row]

            if not any(values):
                continue

            # Blank leading cells belong to the group above
            for index, value in enumerate(values[:-1]):
                if value:
                    break

                values[index] = previous[index]

            previous = values
            lines = []

            for index, value in enumerate(values):
                # A cell merged across columns is written once, with all names
                if index and row[index] is row[index - 1]:
                    continue

                label = "; ".join(dict.fromkeys(
                    name
                    for name, cell in zip(labels, row)
                    if cell is row[index]
                ))
                items = [
                    self.normalize_text(item)
                    for item in value.split("\n")
                    if item.strip()
                ]

                if not items:
                    continue

                if index == 0:
                    lines.append(f"**{label}: {' '.join(items)}**")
                elif len(items) == 1:
                    lines.append(f"- **{label}:** {items[0]}")
                else:
                    lines.append(f"- **{label}:**")
                    lines.extend(f"  - {item}" for item in items)

            blocks.append("\n".join(lines))

        return "\n\n".join(blocks)

    @staticmethod
    def compact_markdown_table(markdown: str) -> str:
        """Remove the padding Docling adds to align columns."""

        return "\n".join(
            re.sub(r"-{3,}", "---", line)
            if re.fullmatch(r"[|\s:-]+", line)
            else re.sub(r" {2,}", " ", line)
            for line in markdown.splitlines()
        )

    def get_row_texts(self, row):
        """Non-empty texts of a grid row, merged cells counted once."""

        return [
            self.normalize_text(cell["text"])
            for index, cell in enumerate(row)
            if cell["text"] and not (index and cell is row[index - 1])
        ]

    def split_table_grid(self, rows):
        """
        Split a table into title rows, header rows and body rows.

        Return None when the cells do not form a regular grid.
        """

        grid = self.expand_table_grid(rows)

        if grid is None:
            return None

        def is_title(row):
            texts = self.get_row_texts(row)

            return (
                not texts
                or all(cell is row[0] for cell in row)
                or (len(texts) <= 2 and any(":" in text for text in texts))
            )

        start = 0

        while start < len(grid) and is_title(grid[start]):
            start += 1

        if start == len(grid):
            return grid, [], []

        end = start + 1

        if end < len(grid) and self.is_second_header_row(
            grid[start], grid[end]
        ):
            end += 1

        # A cell merged downwards keeps the next row in the header
        while end < len(grid) and any(
            cell is above
            for cell, above in zip(grid[end], grid[end - 1])
        ):
            end += 1

        # Column numbers below the header: (1) | (2) | (3)
        if end < len(grid):
            texts = self.get_row_texts(grid[end])

            if len(texts) >= 2 and all(
                re.match(r"\(\d+\)", text) for text in texts
            ):
                end += 1

        return grid[:start], grid[start:end], grid[end:]

    def is_second_header_row(self, top, below) -> bool:
        """Detect sub-columns when other columns are blank, not merged."""

        spanned = [
            any(
                0 <= other < len(top) and top[other] is cell
                for other in (index - 1, index + 1)
            )
            for index, cell in enumerate(top)
        ]
        is_split = any(
            top[index] is top[index - 1]
            and below[index] is not below[index - 1]
            for index in range(1, len(top))
        )

        return is_split and all(
            self.is_label(self.normalize_text(cell["text"]))
            if is_spanned
            else not cell["text"]
            for cell, is_spanned in zip(below, spanned)
        )

    @staticmethod
    def is_label(text: str) -> bool:
        return (
            0 < len(text) <= 60
            and ":" not in text
            and not text.startswith("-")
            and not re.fullmatch(r"[\d.,/%\s-]+", text)
        )

    def get_column_labels(self, header, has_title: bool = False):
        """
        Build one label per column, joining header levels with " / ".

        Return None when the header is unclear, because guessed labels
        would give values a wrong meaning.
        """

        if not header:
            return None

        # Merged cells or column numbers prove that this is a header.
        # A single plain row has to look like one.
        is_single_row = len(header) == 1
        width = len(header[0])

        if width < 2 or (is_single_row and has_title and width < 3):
            return None

        labels = []
        sources = {}

        for index in range(width):
            cells = [row[index] for row in header]
            texts = []

            for cell in cells:
                text = self.normalize_text(cell["text"])

                if text and text not in texts:
                    texts.append(text)

            label = " / ".join(texts)

            if not label:
                # One blank cell continues the column name on its left
                if not is_single_row or not index or not header[0][index - 1]["text"]:
                    return None

                labels.append(labels[-1])
                continue

            if is_single_row and not self.is_label(label):
                return None

            source = [id(cell) for cell in cells]

            # Same name in different columns cannot tell them apart
            if sources.setdefault(label.lower(), source) != source:
                return None

            labels.append(label)

        return labels if len(sources) >= 2 else None

    @staticmethod
    def expand_table_grid(rows):
        """
        Repeat merged cells in every position they cover.

        Return None when a row does not fit the width of the first row.
        """

        if not rows:
            return None

        width = sum(cell["colspan"] for cell in rows[0])
        grid = []
        merged = {}

        for row in rows:
            cells = iter(row)
            grid_row = []

            while len(grid_row) < width:
                column = len(grid_row)

                if column in merged:
                    cell, remaining = merged.pop(column)
                    colspan = 1
                else:
                    cell = next(cells, None)

                    if cell is None:
                        return None

                    remaining = cell["rowspan"]
                    colspan = cell["colspan"]

                for index in range(column, column + colspan):
                    if remaining > 1:
                        merged[index] = (cell, remaining - 1)

                    grid_row.append(cell)

            if len(grid_row) != width or next(cells, None) is not None:
                return None

            grid.append(grid_row)

            # The parser drops rows that only continue merged cells
            if len(merged) == width:
                dropped = min(remaining for _, remaining in merged.values())
                merged = {
                    index: (cell, remaining - dropped)
                    for index, (cell, remaining) in merged.items()
                    if remaining > dropped
                }

        return grid

    # ---------------------------------------------------------
    # 9. CONVERT TABLE BY TYPE
    # ---------------------------------------------------------

    def convert_table_to_semantic_text(
        self,
        table_type: str,
        html: str,
        markdown: str
    ) -> str:

        if table_type == "DATA":
            return self.html_to_data_text(html)

        elif table_type == "FORM":
            return self.html_to_job_description_text(html)

        elif table_type == "TEXT":
            return self.html_to_list_text(html)

        elif table_type == "SILA_CASE":
            return self.html_to_sila_case_text(html)

        elif table_type == "UNKNOWN":
            print("WARNING: unclear table layout, kept as Markdown table")
            return self.compact_markdown_table(markdown)

        raise ValueError(f"Unsupported table type: {table_type}")

    # ---------------------------------------------------------
    # 10. RECONSTRUCT TABLES
    # ---------------------------------------------------------

    def reconstruct_tables(
        self,
        tables_for_docling,
        document_format: str = "VBLQ",
    ):
        reconstructed_tables = []

        for table_item in tables_for_docling:

            table_index = table_item["table_index"]
            html = table_item["html"]
            markdown = ""

            try:
                # -----------------------------------------
                # Step 1. HTML -> Markdown
                # -----------------------------------------

                markdown = self.convert_table_to_markdown(
                    html
                )

                # -----------------------------------------
                # Step 2. Detect type -> Semantic Text
                # -----------------------------------------
                table_type = self.detect_table_type(
                    html=html,
                    markdown=markdown,
                    document_format=document_format,
                )

                print(f"[TABLE {table_index}] Detected type: {table_type}")

                semantic_text = (
                    self.convert_table_to_semantic_text(
                        table_type=table_type,
                        html=html,
                        markdown=markdown
                    )
                )

                if (
                    not semantic_text
                    or not semantic_text.strip()
                ):
                    raise ValueError(
                        "Semantic Text is empty."
                    )

                reconstructed_tables.append({
                    "table_index": table_index,
                    "markdown": markdown,
                    "semantic_text": semantic_text,
                })

                print(
                    f"Table {table_index}: "
                    f"processed successfully."
                )

            except Exception as e:

                print("\n" + "=" * 80)
                print("TABLE PROCESSING ERROR")
                print(f"Table index: {table_index}")
                print(f"Error: {e}")

                print("\n--- INPUT HTML ---")
                print(html)

                print("\n--- DOCLING MARKDOWN ---")
                print(markdown or "(Markdown unavailable)")

                print("=" * 80)

                raise

        return reconstructed_tables

    # ---------------------------------------------------------
    # 11. VALIDATE RESULTS
    # ---------------------------------------------------------

    def validate_results(
        self,
        tables_need_docling,
        reconstructed_tables
    ):
        if len(tables_need_docling) != len(
            reconstructed_tables
        ):
            raise ValueError(
                "The number of reconstructed tables does not "
                "match the number of input tables."
            )

        expected_indexes = set(tables_need_docling)

        actual_indexes = {
            item["table_index"]
            for item in reconstructed_tables
        }

        if expected_indexes != actual_indexes:
            raise ValueError(
                "Table indexes do not match."
            )

        for item in reconstructed_tables:
            if not item["semantic_text"].strip():
                raise ValueError(
                    f"Empty Semantic Text at table index "
                    f"{item['table_index']}."
                )

    # ---------------------------------------------------------
    # 12. REPLACE TABLE WITH SEMANTIC TEXT
    # ---------------------------------------------------------

    def build_markdown(self, doc, reconstructed_tables):
        """
        Build Markdown from DOCX content in original XML order.

        - Paragraph -> Markdown text
        - Processed table -> Semantic Text
        - Skipped table -> Original table text
        - Ignore Word layout elements
        """

        # Map table index -> Semantic Text
        semantic_tables = {
            item["table_index"]: item["semantic_text"]
            for item in reconstructed_tables
        }

        markdown_blocks = []
        table_index = 0

        body = doc.element.body

        for child in body.iterchildren():

            # ---------------------------------------------
            # Paragraph
            # ---------------------------------------------

            if child.tag.endswith("}p"):

                paragraph = Paragraph(child, doc)

                # Extract actual text only.
                # This avoids carrying page/column break elements.
                text = "".join(
                    node.text or ""
                    for node in child.xpath(".//w:t")
                ).strip()

                if not text:
                    continue

                # Preserve Word heading hierarchy
                style_name = (
                    paragraph.style.name
                    if paragraph.style
                    else ""
                )

                heading_match = re.fullmatch(
                    r"Heading ([1-6])",
                    style_name
                )

                if heading_match:
                    level = int(heading_match.group(1))
                    text = f"{'#' * level} {text}"

                markdown_blocks.append(text)

            # ---------------------------------------------
            # Table
            # ---------------------------------------------

            elif child.tag.endswith("}tbl"):

                table = Table(child, doc)

                if table_index in semantic_tables:

                    # Use reconstructed Semantic Text
                    table_text = semantic_tables[table_index]

                else:

                    # Keep original content of skipped tables
                    rows = []

                    for row in table.rows:
                        cells = [
                            cell.text.strip()
                            for cell in row.cells
                            if cell.text.strip()
                        ]

                        if cells:
                            rows.append(" | ".join(cells))

                    table_text = "\n".join(rows)

                if table_text.strip():
                    markdown_blocks.append(table_text.strip())

                table_index += 1

        return "\n\n".join(markdown_blocks)

    # ---------------------------------------------------------
    # 13. PROCESS
    # ---------------------------------------------------------

    def process(
        self,
        input_path,
        output_path,
        document_format: str = "VBLQ",
    ):
        input_path = Path(input_path)
        output_path = Path(output_path)

        # ---------------------------------------------
        # Step 1. Load DOCX
        # ---------------------------------------------

        doc = self.load_document(input_path)

        # ---------------------------------------------
        # Step 2. Detect tables
        # ---------------------------------------------

        (
            tables_need_docling,
            tables_skipped
        ) = self.detect_tables(doc)

        print(f"Tables selected: {len(tables_need_docling)}")
        print(f"Tables skipped: {len(tables_skipped)}")

        # ---------------------------------------------
        # Step 3. Extract selected tables -> HTML
        # ---------------------------------------------

        reconstructed_tables = []

        if tables_need_docling:

            tables_for_docling = (
                self.prepare_tables_for_docling(
                    doc,
                    tables_need_docling
                )
            )

            # -----------------------------------------
            # Step 4. Docling + Semantic Text
            # -----------------------------------------

            reconstructed_tables = self.reconstruct_tables(
                tables_for_docling,
                document_format=document_format,
            )

            # -----------------------------------------
            # Step 5. Validate
            # -----------------------------------------

            self.validate_results(
                tables_need_docling,
                reconstructed_tables
            )

        # ---------------------------------------------
        # Step 6. Build Markdown
        # ---------------------------------------------

        markdown = self.build_markdown(
            doc,
            reconstructed_tables
        )

        # ---------------------------------------------
        # Step 7. Save Markdown
        # ---------------------------------------------

        output_path.parent.mkdir(
            parents=True,
            exist_ok=True
        )

        output_path.write_text(
            markdown,
            encoding="utf-8"
        )

        print(f"Markdown saved: {output_path}")

        return {
            "input_path": str(input_path),
            "output_path": str(output_path),
            "tables_processed": len(reconstructed_tables),
            "tables_skipped": len(tables_skipped),
        }


# =============================================================
# MANUAL TEST
# =============================================================

if __name__ == "__main__":

    processor = DocxProcessor()

    input_file = Path("input/test.docx")
    output_file = Path("output/test.md")

    result = processor.process(
        input_path=input_file,
        output_path=output_file
    )

    print("\nProcessing completed:")
    print(result)
