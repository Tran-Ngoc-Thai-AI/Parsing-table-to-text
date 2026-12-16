import unittest

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from src.docx_processor import DocxProcessor


def table(*rows):
    return "<table>" + "".join(f"<tr>{row}</tr>" for row in rows) + "</table>"


HEADER = "<td>Khối</td><td>Đơn vị</td><td>Chức năng</td>"
DOCLING_MARKDOWN = "| A    | B   |\n|------|-----|\n| x    | y   |"
COMPACT_MARKDOWN = "| A | B |\n|---|---|\n| x | y |"


class TableLayoutTest(unittest.TestCase):
    def setUp(self):
        # __init__ only builds the Docling converter, which is not used here.
        self.processor = DocxProcessor.__new__(DocxProcessor)

    def check(self, table_type, html, expected):
        self.assertEqual(
            self.processor.detect_table_type(html, ""), table_type
        )
        self.assertEqual(
            self.processor.convert_table_to_semantic_text(
                table_type, html, DOCLING_MARKDOWN
            ),
            expected,
        )

    def test_each_row_carries_its_column_names(self):
        self.check(
            "DATA",
            table(
                HEADER,
                # Wording such as "thẩm quyền" must not change the type
                "<td>Bán lẻ</td><td>P1</td><td>Trình cấp thẩm quyền</td>",
                "<td>Vận hành</td><td></td><td>Việc 1<br>Việc 2</td>",
            ),
            "**Khối: Bán lẻ**\n"
            "- **Đơn vị:** P1\n"
            "- **Chức năng:** Trình cấp thẩm quyền\n\n"
            "**Khối: Vận hành**\n"
            "- **Chức năng:**\n"
            "  - Việc 1\n"
            "  - Việc 2",
        )

    def test_group_is_repeated_for_merged_and_blank_cells(self):
        expected = (
            "**Khối: Bán lẻ**\n- **Đơn vị:** P1\n- **Chức năng:** a\n\n"
            "**Khối: Bán lẻ**\n- **Đơn vị:** P2\n- **Chức năng:** b"
        )
        self.check("DATA", table(
            HEADER,
            '<td rowspan="2">Bán lẻ</td><td>P1</td><td>a</td>',
            "<td>P2</td><td>b</td>",
        ), expected)
        self.check("DATA", table(
            HEADER,
            "<td>Bán lẻ</td><td>P1</td><td>a</td>",
            "<td></td><td>P2</td><td>b</td>",
        ), expected)

    def test_full_width_row_starts_a_new_group(self):
        self.check(
            "DATA",
            table(
                HEADER,
                "<td>Bán lẻ</td><td>P1</td><td>a</td>",
                '<td colspan="3">Phần II</td>',
                "<td></td><td>P2</td><td>b</td>",
            ),
            "**Khối: Bán lẻ**\n- **Đơn vị:** P1\n- **Chức năng:** a\n\n"
            "**Phần II**\n\n"
            "- **Đơn vị:** P2\n- **Chức năng:** b",
        )

    def test_header_levels_and_column_numbers_are_joined(self):
        self.check(
            "DATA",
            table(
                '<td colspan="3">Đơn vị báo cáo: X</td>',
                '<td rowspan="2">Tên</td><td colspan="2">Số dư</td>',
                "<td>Nợ</td><td>Có</td>",
                "<td>(1)</td><td>(2)</td><td>(3)</td>",
                "<td>TK1</td><td>5</td><td>7</td>",
            ),
            "**Đơn vị báo cáo: X**\n\n"
            "**Tên / (1): TK1**\n"
            "- **Số dư / Nợ / (2):** 5\n"
            "- **Số dư / Có / (3):** 7",
        )

    def test_header_with_every_cell_merged_down(self):
        # The parser drops the second row because it has no new cells
        self.check(
            "DATA",
            table(
                '<td rowspan="2">Tên</td><td rowspan="2">Mã</td>',
                "",
                "<td>A</td><td>1</td>",
            ),
            "**Tên: A**\n- **Mã:** 1",
        )

    def test_empty_columns_and_merged_values_keep_column_names(self):
        self.check(
            "DATA",
            table(
                "<td>Tên</td><td>Năm nay</td><td>Năm sau</td><td>Ghi chú</td>",
                '<td>A</td><td colspan="2">10</td><td></td>',
            ),
            "**Các cột:** Tên; Năm nay; Năm sau; Ghi chú\n\n"
            "**Tên: A**\n- **Năm nay; Năm sau:** 10",
        )

    def test_label_value_form(self):
        self.check(
            "FORM",
            table(
                '<td colspan="4">MÔ TẢ CHỨC DANH</td>',
                '<td>- Chức danh :</td><td colspan="3">Trưởng phòng</td>',
                "<td>- Khối :</td><td>A</td><td>- Mã :</td><td>1</td>",
            ),
            "## MÔ TẢ CHỨC DANH\n"
            "- **Chức danh:** Trưởng phòng\n"
            "- **Khối:** A\n"
            "- **Mã:** 1",
        )

    def test_text_without_columns(self):
        self.check(
            "TEXT",
            table("<td>1</td><td>Tận tâm</td>", "<td>2</td><td>Chính trực</td>"),
            "1 Tận tâm\n2 Chính trực",
        )
        self.check(
            "TEXT",
            table(
                "<td>Đơn vị báo cáo: X</td><td>Biểu số 1</td>",
                '<td colspan="2">Báo cáo quý</td>',
            ),
            "Đơn vị báo cáo: X | Biểu số 1\nBáo cáo quý",
        )

    def test_unclear_layout_keeps_compact_markdown(self):
        body = "<td>a</td><td>b</td><td>c</td>"
        cases = {
            "blank first header": table("<td></td><td>B</td><td>C</td>", body),
            "duplicate header": table("<td>B</td><td>b</td><td>C</td>", body),
            "long header": table(f"<td>{'x' * 61}</td><td>B</td><td>C</td>", body),
            "data in header": table("<td>10</td><td>B</td><td>C</td>", body),
            "blank form": table(HEADER, "<td></td><td></td><td></td>"),
            "row does not fit": table(HEADER, "<td>a</td><td>b</td>"),
            "title above two columns": table(
                '<td colspan="2">Hồ sơ</td>',
                "<td>Khách hàng</td><td>A</td>",
                "<td>Kết quả</td><td>Duyệt</td>",
            ),
        }
        for name, html in cases.items():
            with self.subTest(name):
                self.check("UNKNOWN", html, COMPACT_MARKDOWN)

    def test_row_indented_by_word_keeps_its_columns(self):
        word_table = Document().add_table(rows=2, cols=3)
        word_table.cell(0, 0).merge(word_table.cell(0, 1)).text = "Tên"
        word_table.cell(0, 2).text = "Mã"
        row = word_table.rows[1]
        row.cells[1].text, row.cells[2].text = "A", "1"
        row._tr.remove(row._tr.tc_lst[0])
        skipped = OxmlElement("w:gridBefore")
        skipped.set(qn("w:val"), "1")
        row._tr.get_or_add_trPr().append(skipped)

        self.check(
            "DATA",
            self.processor.table_to_html(word_table),
            "**Tên: A**\n- **Mã:** 1",
        )


if __name__ == "__main__":
    unittest.main()
