
from pathlib import Path
from html import escape
from html.parser import HTMLParser
import re

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.table import Table
from docling.datamodel.base_models import InputFormat
from docling.document_converter import DocumentConverter

from src.word_layout import (
    add_list_numbers,
    find_column_title,
    find_right_column,
    get_cell_width,
    get_stacked_fields,
    get_two_column_lines,
    join_cut_cells,
    join_wrapped_label,
    lower_shifted_cells,
    mark_check_boxes,
    split_tabbed_columns,
)

MC_NAMESPACE = "http://schemas.openxmlformats.org/markup-compatibility/2006"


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

    # Name of the right column of the two-column cells in the document
    column_title = ""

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

        doc = Document(input_path)

        # Word repeats each text box in a copy for its old versions
        for copy in list(doc.element.body.iter(f"{{{MC_NAMESPACE}}}Fallback")):
            copy.getparent().remove(copy)

        self.replace_equations(doc)
        mark_check_boxes(doc)
        add_list_numbers(doc)
        self.column_title = find_column_title(doc)

        return doc

    def replace_equations(self, doc):
        """
        Turn Word equations into plain runs.

        python-docx skips equations, so their text would be lost.
        """

        for equation in list(doc.element.body.iter(qn("m:oMath"))):
            parent = equation.getparent()
            run = OxmlElement("w:r")
            run.text = self.equation_to_text(equation)

            if parent.tag == qn("m:oMathPara"):
                # A displayed equation stands apart from the text around it
                run.text = f" {run.text} "
                parent.addprevious(run)
            else:
                following = equation.getnext()

                # The space can be inside the equation: "R^2 là"
                if following is not None and re.match(
                    r"\w", "".join(following.itertext())
                ):
                    run.text += " "

                equation.addprevious(run)

            parent.remove(equation)

    def equation_to_text(self, element) -> str:
        """
        Write an equation on one line, e.g. (a + b) / x_i^2.

        shortcut: matrices and other rare structures keep only their text,
        add a case below when a document uses them.
        """

        def read(name):
            child = element.find(qn(f"m:{name}"))
            return "" if child is None else self.equation_to_text(child)

        def get_property(name, default):
            found = element.find(
                f"{element.tag}Pr/{qn(f'm:{name}')}"
            )
            return default if found is None else found.get(qn("m:val"), "")

        def group(text):
            depth = 0
            outer = ""

            # Operators inside brackets or scripts do not need new brackets
            for char in text:
                if char in ")]}":
                    depth -= 1
                elif char in "([{":
                    outer += "" if depth or char == "{" else "("
                    depth += 1
                elif not depth:
                    outer += char

            # The other bracket can be in the next part of the equation
            if depth or outer == "(":
                return text

            outer = outer.replace("^*", "")

            return f"({text})" if re.search(r"[\s(+*/=×<>-]", outer) else text

        def script(mark, text):
            if not text:
                return ""

            return mark + (text if re.fullmatch(r"[^\W_]+|\*", text) else f"{{{text}}}")

        kind = element.tag.split("}")[1]

        if kind == "r":
            return "".join(
                node.text or "" for node in element.iter(qn("m:t"))
            )

        if kind.endswith("Pr"):
            return ""

        if kind == "f":
            text = f"{group(read('num'))} / {group(read('den'))}"
        elif kind in ("sSub", "sSup", "sSubSup"):
            text = (
                group(read("e"))
                + script("_", read("sub"))
                + script("^", read("sup"))
            )
        elif kind == "nary":
            text = (
                get_property("chr", "∫")
                + script("_", read("sub"))
                + script("^", read("sup"))
                + f" {group(read('e'))}"
            )
        elif kind in ("limLow", "limUpp"):
            text = read("e") + script(
                "_" if kind == "limLow" else "^", read("lim")
            )
        elif kind == "func":
            text = f"{read('fName')} {read('e')}"
        elif kind == "rad":
            degree = read("deg")
            text = f"{degree and f'[{degree}]'}√({read('e')})"
        elif kind == "acc":
            text = read("e") + get_property("chr", "\u0302")
        elif kind == "d":
            text = (
                get_property("begChr", "(")
                + get_property("sepChr", "|").join(
                    map(self.equation_to_text, element.findall(qn("m:e")))
                )
                + get_property("endChr", ")")
            )
        else:
            text = ""
            previous = None

            for child in element:
                part = self.equation_to_text(child)
                name = child.tag.split("}")[1]

                if not part:
                    continue

                # Keep neighbours apart: (1 / p)(x), a_i x_i
                if name == "f" and re.search(r"[\w)\]}]$", text):
                    part = f"({part})"
                elif previous == "f" and re.match(r"[\w(\[{]", part):
                    text = f"{text[:start]}({text[start:]})"
                elif kind == "eqArr" or (
                    previous in ("sSub", "sSup", "sSubSup")
                    and re.match(r"\w", part)
                ):
                    text += " "

                start = len(text)
                text += part
                previous = name

        return self.normalize_text(text)


    # ---------------------------------------------------------
    # 2. DETECT TABLES
    # ---------------------------------------------------------

    def detect_tables(self, doc):
        tables_need_docling = []
        tables_skipped = []

        for table_index, table in enumerate(doc.tables):
            rows = [
                [
                    cell.text.strip() or cell.tables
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

    def get_cell_lines(self, tc, table):
        """Read paragraphs and nested tables of a cell in their order."""

        right_column = 0 if tc.tbl_lst else find_right_column(tc)

        if right_column:
            return get_two_column_lines(tc, right_column, self.column_title)

        lines = []

        for block in tc.iterchildren(qn("w:p"), qn("w:tbl")):
            if block.tag == qn("w:tbl"):
                lines.extend(self.nested_table_to_lines(Table(block, table)))
            elif block.text.strip():
                lines.append(
                    join_wrapped_label(block, get_cell_width(tc))
                    or block.text.strip()
                )

        return lines

    def nested_table_to_lines(self, table):
        """Write a nested table as one line per row, with column names."""

        html = self.table_to_html(table)

        if self.detect_layout_type(html) != "DATA":
            return [
                line.lstrip("# ")
                for line in self.html_to_list_text(html).splitlines()
                if line.strip()
            ]

        rows = []

        for block in self.html_to_data_text(html).split("\n\n"):
            parts = []

            for line in block.splitlines():
                line = re.sub(r"^ *- ", "", line)

                if line.startswith("**"):
                    line = line[2:].removesuffix("**").replace(":**", ":", 1)

                parts.append(line)

            rows.append("; ".join(parts).replace(":; ", ": "))

        return rows

    @staticmethod
    def continues_text(previous: str, text: str) -> bool:
        """Tell whether text is the rest of a line wrapped by hand."""

        # List markers such as "a)", "o" or "n:" start a new item
        starts_item = re.match(r"\w[\s).:]|\w+:", text)

        return previous.endswith("/") or (
            # The bracket is still open: "(phụ trách" + "ALM và FTP)"
            previous.count("(") > previous.count(")") and ")" in text
        ) or (
            text[:1].islower()
            and not starts_item
            and not previous.endswith((":", ";", "."))
        )

    @staticmethod
    def has_line(tc, side: str, default: bool) -> bool:
        """Tell whether a cell draws a border, or inherits it."""

        borders = tc.xpath(f"./w:tcPr/w:tcBorders/w:{side}")

        if not borders:
            return default

        return borders[0].get(qn("w:val")) not in (None, "nil", "none")

    @staticmethod
    def has_default_line(table, side: str) -> bool:
        """Read a border of the table, or else of its closest style."""

        borders = table._tbl.tblPr.xpath(f"./w:tblBorders/w:{side}")
        style = table.style

        while not borders and style is not None:
            borders = style.element.xpath(f"./w:tblPr/w:tblBorders/w:{side}")
            style = style.base_style

        return bool(borders) and (
            borders[0].get(qn("w:val")) not in (None, "nil", "none")
        )

    def get_fraction_text(self, table):
        """
        Write a formula drawn with a table as a division.

        A line separates two cells, the others span both rows. A frame
        around them is only accepted after an equals sign.
        Return None for any other table.
        """

        rows = [row._tr.tc_lst for row in table.rows]

        if len(rows) != 2 or len(rows[0]) != len(rows[1]):
            return None

        stacked = [
            index
            for index, tc in enumerate(rows[1])
            if tc.vMerge != "continue"
        ]

        if len(stacked) != 1:
            return None

        def get_text(tc):
            return self.normalize_text(" ".join(self.get_cell_lines(tc, table)))

        top, bottom = (row[stacked[0]] for row in rows)
        inside = self.has_default_line(table, "insideH")
        is_divided = (
            self.has_line(top, "bottom", inside)
            or self.has_line(bottom, "top", inside)
        )
        is_framed = (
            self.has_line(top, "top", self.has_default_line(table, "top"))
            or self.has_line(
                bottom, "bottom", self.has_default_line(table, "bottom")
            )
        )
        follows_equals = any(
            get_text(tc).endswith("=") for tc in rows[0][:stacked[0]]
        )

        if not is_divided or (is_framed and not follows_equals):
            return None

        terms = get_text(top), get_text(bottom)

        if not all(terms):
            return None

        parts = [get_text(tc) for tc in rows[0]]
        parts[stacked[0]] = " / ".join(
            term
            if re.fullmatch(r"\([^()]*\)|\[[^\[\]]*\]", term)
            else f"({term})"
            for term in terms
        )

        return " ".join(filter(None, parts))

    def find_wrapped_rows(self, table):
        """
        Find rows that only hold the rest of the text of the row above.

        Such rows have no line above them, although the table draws lines
        between its real rows.
        """

        default = self.has_default_line(table, "insideH")
        rows = list(table.rows)
        has_line_above = [True] + [
            any(self.has_line(tc, "bottom", default) for tc in above._tr.tc_lst)
            or any(self.has_line(tc, "top", default) for tc in row._tr.tc_lst)
            for above, row in zip(rows, rows[1:])
        ]

        # Without any line there is nothing to compare with
        if not any(has_line_above[1:]):
            return set()

        def get_layout(row):
            return [row.grid_cols_before] + [
                tc.grid_span for tc in row._tr.tc_lst
            ]

        def get_texts(row):
            return [
                self.normalize_text(
                    " ".join(p.text for p in tc.xpath("./w:p"))
                )
                for tc in row._tr.tc_lst
            ]

        wrapped = set()

        # Row 1 follows the header, so it always starts a record
        for index in range(2, len(rows)):
            above, row = rows[index - 1], rows[index]

            if has_line_above[index] or get_layout(above) != get_layout(row):
                continue

            texts = get_texts(row)
            first_filled = next(filter(texts.__getitem__, range(len(texts))), 0)

            # A value merged with the row above is shared, not blank
            if any(
                tc.vMerge is not None
                for tc in row._tr.tc_lst[first_filled:]
            ):
                continue

            filled = [
                (previous, text)
                for previous, text in zip(get_texts(above), texts)
                if text
            ]

            if not texts[0] and filled and (
                len(filled) == 1
                or all(self.continues_text(*pair) for pair in filled)
            ):
                wrapped.add(index)

        return wrapped

    def find_stacked_areas(self, table):
        """
        Find merged rows with more labels, or fewer, than rows.

        Return {first row: (number of rows, texts of each new row)}.
        """

        rows = [row._tr for row in table.rows]
        areas = {}

        for index, row in enumerate(rows):
            cell = row.tc_lst[0]

            if cell.vMerge != "restart":
                continue

            end = index + 1

            while end < len(rows) and rows[end].tc_lst[0].vMerge == "continue":
                end += 1

            labels = [
                line for line in self.get_cell_lines(cell, table)
                if line.endswith(":")
            ]

            if len(labels) < 2 or len(labels) == end - index:
                continue

            fields = get_stacked_fields(rows[index:end])

            if fields:
                areas[index] = (end - index, fields)

        return areas

    def table_to_html(self, table):
        """
        Extract one DOCX table and convert it to HTML.

        Preserve:
            - Horizontal merge: colspan
            - Vertical merge: rowspan

        Rows that only continue the text above are joined to it, and a
        fraction becomes a single cell.
        """

        fraction = self.get_fraction_text(table)

        if fraction:
            return (
                "<html>\n<body>\n<table border='1'>\n"
                f"<tr>\n<td>{escape(fraction)}</td>\n</tr>\n"
                "</table>\n</body>\n</html>"
            )

        inside = self.has_default_line(table, "insideH")
        table = Table(
            join_cut_cells(
                split_tabbed_columns(table._tbl, self.is_label),
                lambda tc, side: self.has_line(tc, side, inside),
                self.is_label,
                self.continues_text,
            ),
            table._parent,
        )
        lower_shifted_cells(table._tbl)
        grid = table._tbl.tblGrid
        total_columns = len(grid.gridCol_lst)

        if total_columns == 0:
            total_columns = max(
                (len(row.cells) for row in table.rows),
                default=0
            )

        active_vertical_merges = {}
        latest_cells = {}
        wrapped_rows = self.find_wrapped_rows(table)
        stacked_areas = self.find_stacked_areas(table)
        stacked_end = 0
        html_rows = []

        for row_index, row in enumerate(table.rows):
            if row_index in stacked_areas:
                count, fields = stacked_areas[row_index]
                stacked_end = row_index + count
                html_rows.extend(
                    [
                        {
                            "text": escape(text),
                            "colspan": 1
                            if index < len(texts) - 1
                            else max(1, total_columns - index),
                            "rowspan": 1,
                        }
                        for index, text in enumerate(texts)
                    ]
                    for texts in fields
                )

            if row_index < stacked_end:
                continue

            is_wrapped = row_index in wrapped_rows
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

                cell_text = "\n".join(self.get_cell_lines(tc, table))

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

                    if origin is not None and not is_wrapped:
                        origin["rowspan"] += 1

                    column_index += colspan
                    continue

                if is_wrapped:
                    if cell_text:
                        above = latest_cells[column_index]
                        above["text"] = "<br>".join(
                            filter(None, [above["text"], cell_text])
                        )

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
                latest_cells[column_index] = cell
                column_index += colspan

            if not is_wrapped:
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
        is_data = has_labels = False

        if parts is not None:
            titles, header, body = parts
            has_labels = (
                self.get_column_labels(header, has_title=bool(titles))
                is not None
            )
            is_data = (
                has_labels
                and any(cell["text"] for row in body for cell in row)
            )

            if is_data and not titles:
                return "DATA"

        form_rows = [
            row for row in self.get_form_rows(parser.rows) if any(row)
        ]
        kinds = [self.read_form_row(row)[0] for row in form_rows]

        if kinds.count("pair") >= max(2, len(kinds) * 0.3):
            return "FORM"

        if is_data:
            return "DATA"

        # Numbered list, with headings or fields between its rows
        if len(kinds) - kinds.count("text") >= max(2, len(kinds) * 0.3):
            return "FORM"

        # No rows below the header: form heading, formula, signature
        if parts is not None and not body:
            return "TEXT"

        # Markdown has no merged cells, it would repeat their text
        if any(
            cell["colspan"] > 1 or cell["rowspan"] > 1
            for row in parser.rows
            for cell in row
        ):
            return "DATA" if has_labels else "FORM"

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

                # A list typed in one cell keeps its lines
                if re.search(r"\n(- |\*\*)", "\n".join(
                    cell["text"] for cell in row
                )):
                    output.extend(self.read_form_row([
                        cell["text"] for cell in row if cell["text"].strip()
                    ])[1])
                    continue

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

    def html_to_form_text(self, html):
        """Convert a form row by row, each merged cell written once."""

        parser = TableHTMLParser()
        parser.feed(html)

        return "\n".join(
            line
            for row in self.get_form_rows(parser.rows)
            for line in self.read_form_row(row)[1]
        ).strip()

    def get_form_rows(self, rows):
        """
        Return the cell texts of each row, merged cells only once.

        A cell merged over n rows that stacks n labels is split, so that
        each label returns to its own row.
        """

        grid = self.expand_table_grid(rows)

        if grid is None:
            return [[cell["text"] for cell in row] for row in rows]

        def get_stacked_lines(cell):
            items = []

            for line in map(self.normalize_text, cell["text"].split("\n")):
                if items and line[:1].islower():
                    items[-1] += f" {line}"
                elif line:
                    items.append(line)

            return [self.unwrap_label(item) for item in items]

        output = []
        stacks = {}
        above = []

        for row in grid:
            cells = [
                cell
                for index, cell in enumerate(row)
                if not (index and cell is row[index - 1])
            ]
            new = [
                cell for cell in cells if not any(cell is x for x in above)
            ]
            stacked = {
                id(cell): get_stacked_lines(cell)
                for cell in new
                if cell["rowspan"] > 1
                and len(get_stacked_lines(cell)) == cell["rowspan"]
            }

            if any(
                all(line.endswith(":") for line in lines)
                for lines in stacked.values()
            ):
                stacks.update(stacked)

            texts = []

            for cell in cells:
                if stacks.get(id(cell)):
                    texts.append(stacks[id(cell)].pop(0))
                elif id(cell) not in stacks and any(cell is x for x in new):
                    texts.append(cell["text"])

            output.append(texts)
            above = row

        return output

    @staticmethod
    def unwrap_label(text: str) -> str:
        """Move the colon of a label wrapped by hand to its end."""

        match = re.fullmatch(r"([^:]+?)\s*:\s*([^:]+)", text)

        if match and match[2][0].islower():
            return f"{match[1]} {match[2]}:"

        return text

    def read_form_row(self, texts):
        """
        Return the kind of a form row and its lines.

        Kinds: "pair" (label and value), "list" (1. text) or "text".
        """

        filled = [text for text in texts if text.strip()]

        if not filled:
            return "text", []

        # A single field: "- Label : value"
        is_field = len(texts) == 1 and re.fullmatch(
            r"- [^:\n]{2,60} : [^\n]+", texts[0]
        )

        if len(texts) == 1 and not is_field:
            lines = []

            for line in map(self.normalize_text, filled[0].split("\n")):
                if lines and line and self.continues_text(lines[-1], line):
                    lines[-1] += f" {line}"
                elif line.strip("- "):
                    lines.append(line)

            if len(lines) == 1 and lines[0].isupper():
                lines = [f"\n## {lines[0]}"]

            return "text", lines

        # Put "-", "1." and ":" back with the text they were cut from
        cells = []
        marked = []

        for text in texts:
            # Two fields typed in one cell: "4 năm <tab> - Quản lý : ..."
            for part in re.split(r"\t\s*(?=- )", text.strip()):
                if (
                    cells
                    and re.fullmatch(r"\d{1,2}\.?|-", cells[-1])
                    and part
                    and not part.startswith("-")
                ):
                    cells[-1] += f" {part}"
                    marked[-1] = True
                    continue

                if (
                    part.startswith(":")
                    and len(cells) > 1
                    and not cells[-1]
                    and cells[-2]
                    and not cells[-2].endswith(":")
                ):
                    cells.pop()
                    marked.pop()

                if cells and cells[-1] and part.startswith(":"):
                    cells[-1] = cells[-1].rstrip(" :") + ":"
                    part = part[1:].strip()

                    if not part:
                        continue

                cells.append(part)
                marked.append(False)

        fields = []

        for cell, is_marked in zip(cells, marked):
            heading, _, last = cell.rpartition("\n")

            if last.startswith("-") and last.endswith(":"):
                cell = last
            else:
                heading = ""

                if "\n" in cell and ":" in cell.split("\n")[0]:
                    cell = self.unwrap_label(cell)

            text = self.normalize_text(cell)
            label, colon, value = text.partition(" : ")

            # Several labels in one cell: their values cannot be told apart
            if text.endswith(":") and label != text:
                fields = []
                break

            if len(re.findall(r":\s*(?:\n|$)", cell)) > 1:
                fields = []
                break

            if text.endswith(":"):
                label, value = text, ""
            elif not colon or "\n" in cell:
                needs_value = fields and not fields[-1][2]

                if (
                    not text.startswith("-")
                    or len(text) > 80
                    or is_marked
                    or needs_value
                ):
                    if not fields:
                        break

                    fields[-1][2].append(cell)
                    continue

            fields.append((
                self.normalize_text(heading),
                label.strip("- :"),
                [value] if value else [],
            ))

        if not fields:
            cells = [self.normalize_text(cell) for cell in cells if cell]

            if marked[0]:
                is_list = all(
                    is_marked for is_marked, cell in zip(marked, cells)
                )
                return "list", cells if is_list else [" | ".join(cells)]

            return "text", [" | ".join(cells)]

        lines = []

        for heading, label, values in fields:
            if heading:
                lines.append(heading)

            items = [
                self.normalize_text(item).replace(" ,", ",").rstrip(" ,")
                for item in " ".join(filter(None, values)).split("\n")
            ]

            if len(items) == 1:
                lines.append(f"- **{label}:** {items[0]}".rstrip())
            else:
                lines.append(f"- **{label}:**")
                lines.extend(f"  - {item}" for item in items if item)

        return "pair", lines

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
                items = []

                for item in map(self.normalize_text, value.split("\n")):
                    if items and item and self.continues_text(items[-1], item):
                        items[-1] += f" {item}"
                    elif item:
                        items.append(item)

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

        # A colon at the end of a line belongs to a form field
        if any(
            re.search(r":\s*(\n|$)", cell["text"])
            for row in header
            for cell in row
        ):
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
            return self.html_to_form_text(html)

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
                            "\n".join(self.get_cell_lines(cell._tc, table))
                            for cell in row.cells
                            if cell.text.strip() or cell.tables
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
