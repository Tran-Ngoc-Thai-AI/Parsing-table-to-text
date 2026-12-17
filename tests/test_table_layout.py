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

    def test_form_cut_into_small_cells(self):
        self.check(
            "FORM",
            table(
                '<td colspan="5">MÔ TẢ CHỨC DANH</td>',
                "<td>- Quản lý trực\t:<br>tiếp chức danh này</td><td>A</td>"
                "<td>- Cấp hàm</td><td>:</td><td></td>",
                "<td>2. Kinh nghiệm<br>- Chuyên môn</td><td>:</td>"
                "<td>tối thiểu</td><td>4</td><td>năm\t- Quản lý\t: 0 năm</td>",
                "<td>- Khác</td><td>: x</td><td>,  y</td><td></td><td>,</td>",
            ),
            "## MÔ TẢ CHỨC DANH\n"
            "- **Quản lý trực tiếp chức danh này:** A\n"
            "- **Cấp hàm:**\n"
            "2. Kinh nghiệm\n"
            "- **Chuyên môn:** tối thiểu 4 năm\n"
            "- **Quản lý:** 0 năm\n"
            "- **Khác:** x, y",
        )

    def test_labels_stacked_in_a_merged_cell(self):
        stacked = (
            "<td>- Khối :</td><td>K</td>"
            '<td rowspan="3">Mã<br>Cấp hàm<br>Phân luồng chức<br>danh</td>'
            '<td rowspan="3">:<br>:<br>:</td><td>21</td>'
        )
        self.check(
            "FORM",
            table(
                stacked,
                "<td>- Phòng :</td><td>P</td><td></td>",
                "<td>- Tổ :</td><td></td><td>Hỗ trợ</td>",
            ),
            "- **Khối:** K\n- **Mã:** 21\n"
            "- **Phòng:** P\n- **Cấp hàm:**\n"
            "- **Tổ:**\n- **Phân luồng chức danh:** Hỗ trợ",
        )
        # Three labels over two rows: values must not be guessed
        self.assertEqual(
            self.processor.html_to_form_text(
                table(
                    '<td rowspan="2">Tên :<br>Khối :<br>Tổ :</td><td>A</td>',
                    "<td>Phòng B</td>",
                )
            ),
            "Tên : Khối : Tổ : | A\nPhòng B",
        )

    def test_merged_cells_are_not_repeated(self):
        numbered = (
            "<td>1.</td><td>Khách hàng</td><td>2.</td><td>Kỷ cương</td>",
            "<td>3.</td><td>Sáng tạo</td><td>4.</td><td>Hiệu quả</td>",
        )
        self.check(
            "FORM",
            table(
                '<td colspan="4">6. Yêu cầu khác<br>- Cẩn thận</td>',
                '<td colspan="4">GIÁ TRỊ CỐT LÕI</td>',
                *numbered,
            ),
            "6. Yêu cầu khác\n- Cẩn thận\n\n## GIÁ TRỊ CỐT LÕI\n"
            "1. Khách hàng\n2. Kỷ cương\n3. Sáng tạo\n4. Hiệu quả",
        )
        self.check(
            "FORM",
            table(
                '<td colspan="2">Hồ sơ</td>',
                "<td>Khách hàng</td><td>A</td>",
                "<td>Kết quả</td><td>Duyệt</td>",
            ),
            "Hồ sơ\nKhách hàng | A\nKết quả | Duyệt",
        )
        # Blank form: only its column names are worth keeping
        self.check(
            "DATA",
            table(
                '<td colspan="2">USD</td><td colspan="2">EUR</td>',
                "<td>Mua</td><td>Bán</td><td>Mua</td><td>Bán</td>",
                "<td></td><td></td><td></td><td></td>",
            ),
            "**Các cột:** USD / Mua; USD / Bán; EUR / Mua; EUR / Bán",
        )

    def test_text_without_columns(self):
        self.check(
            "FORM",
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

    @staticmethod
    def add_line_above(row):
        for cell in row.cells:
            borders = OxmlElement("w:tcBorders")
            top = OxmlElement("w:top")
            top.set(qn("w:val"), "single")
            borders.append(top)
            cell._tc.get_or_add_tcPr().append(borders)

    def convert_word_rows(self, rows, lines_above):
        word_table = Document().add_table(rows=len(rows), cols=len(rows[0]))

        for index, texts in enumerate(rows):
            for cell, text in zip(word_table.rows[index].cells, texts):
                cell.text = text

            if index in lines_above:
                self.add_line_above(word_table.rows[index])

        return self.processor.html_to_data_text(
            self.processor.table_to_html(word_table)
        )

    def test_text_wrapped_over_borderless_rows_is_joined(self):
        self.assertEqual(
            self.convert_word_rows(
                [
                    ["Tên chức danh", "Phân luồng", "Phân loại"],
                    ["Tổng Giám đốc", "Kinh doanh\ntrực tiếp", "Nhân sự\nquản lý"],
                    ["Phó Tổng Giám đốc", "Kinh doanh", "Nhân sự"],
                    ["", "trực tiếp/", "quản lý"],
                    ["", "Hỗ trợ kinh", ""],
                    ["", "doanh", ""],
                ],
                lines_above={2},
            ),
            "**Tên chức danh: Tổng Giám đốc**\n"
            "- **Phân luồng:** Kinh doanh trực tiếp\n"
            "- **Phân loại:** Nhân sự quản lý\n\n"
            "**Tên chức danh: Phó Tổng Giám đốc**\n"
            "- **Phân luồng:** Kinh doanh trực tiếp/ Hỗ trợ kinh doanh\n"
            "- **Phân loại:** Nhân sự quản lý",
        )

    def make_fraction(self, default_line=None):
        word_table = Document().add_table(rows=2, cols=3)
        for column, text in ((0, "KOR ="), (2, "x 15%")):
            word_table.cell(0, column).merge(word_table.cell(1, column))
            word_table.cell(0, column).text = text
        word_table.cell(0, 1).text = "BI năm n + BI năm n-1"
        word_table.cell(1, 1).text = "2"

        if default_line:
            borders = OxmlElement("w:tblBorders")
            inside = OxmlElement("w:insideH")
            inside.set(qn("w:val"), default_line)
            borders.append(inside)
            word_table._tbl.tblPr.append(borders)

        return word_table

    def test_fraction_is_written_as_a_division(self):
        self.check(
            "TEXT",
            self.processor.table_to_html(self.make_fraction("single")),
            "KOR = (BI năm n + BI năm n-1) / (2) x 15%",
        )
        framed = self.make_fraction()
        framed.style = framed.part.document.styles["Table Grid"]
        self.assertEqual(
            self.processor.get_fraction_text(framed),
            "KOR = (BI năm n + BI năm n-1) / (2) x 15%",
        )

    def test_stacked_cells_are_not_always_a_fraction(self):
        # The table turns off the lines that its style draws
        no_line = self.make_fraction("none")
        no_line.style = no_line.part.document.styles["Table Grid"]

        # A box around both cells: a title and its content
        box = Document().add_table(rows=2, cols=1, style="Table Grid")
        box.cell(0, 0).text, box.cell(1, 0).text = "Lưu ý", "Nội dung"

        for name, word_table in (("no line", no_line), ("box", box)):
            with self.subTest(name):
                self.assertNotIn(
                    " / ", self.processor.table_to_html(word_table)
                )

    def test_nested_table_keeps_its_place_in_the_cell(self):
        document = Document()
        word_table = document.add_table(rows=2, cols=2)
        for cell, text in zip(
            word_table._cells, ["Mục", "Nội dung", "Xác suất", "Thang điểm:"]
        ):
            cell.text = text
        nested = word_table.cell(1, 1).add_table(rows=3, cols=2)
        for cell, text in zip(
            nested._cells, ["Mức", "Điểm (**)", "Cao", "3", "Thấp", "1\n2"]
        ):
            cell.text = text
        word_table.cell(1, 1).add_paragraph("Hết")

        self.assertEqual(
            self.processor.html_to_data_text(
                self.processor.table_to_html(word_table)
            ),
            "**Mục: Xác suất**\n"
            "- **Nội dung:**\n"
            "  - Thang điểm:\n"
            "  - Mức: Cao; Điểm (**): 3\n"
            "  - Mức: Thấp; Điểm (**): 1; 2\n"
            "  - Hết",
        )

    def test_skipped_table_keeps_its_nested_table(self):
        document = Document()
        nested = document.add_table(rows=1, cols=1).cell(0, 0).add_table(1, 2)
        nested.cell(0, 0).text, nested.cell(0, 1).text = "Đơn vị chủ trì:", "P.A"

        self.assertEqual(
            self.processor.build_markdown(document, []),
            "Đơn vị chủ trì: | P.A",
        )

    def test_list_items_are_not_joined(self):
        for text in ("a) Hồ sơ", "o Đã ban hành", "n: lần ký", "Hồ sơ"):
            with self.subTest(text):
                self.assertFalse(self.processor.continues_text("Mục", text))

    def test_row_sharing_a_merged_value_is_not_joined(self):
        word_table = Document().add_table(rows=4, cols=3)
        for index, texts in enumerate([
            ["Cơ quan", "Chức danh", "Phong tỏa"],
            ["Tòa án", "Chánh án", "✓"],
            ["", "Thẩm phán", ""],
            ["Thuế", "Cục trưởng", "✓"],
        ]):
            for cell, text in zip(word_table.rows[index].cells, texts):
                cell.text = text
        word_table.cell(1, 2).merge(word_table.cell(2, 2))
        self.add_line_above(word_table.rows[3])

        self.assertIn(
            "**Cơ quan: Tòa án**\n- **Chức danh:** Thẩm phán\n- **Phong tỏa:** ✓",
            self.processor.html_to_data_text(
                self.processor.table_to_html(word_table)
            ),
        )

    def test_separate_records_are_not_joined(self):
        rows = [
            ["Khối", "Đơn vị", "Cấp duyệt"],
            ["Bán lẻ", "Phòng A", "Giám đốc"],
            ["", "Phòng B", "Giám đốc"],
            ["Vận hành", "Phòng C", "Giám đốc"],
        ]
        expected = "\n\n".join(
            f"**Khối: {group}**\n- **Đơn vị:** {unit}\n- **Cấp duyệt:** Giám đốc"
            for group, unit in [
                ("Bán lẻ", "Phòng A"),
                ("Bán lẻ", "Phòng B"),
                ("Vận hành", "Phòng C"),
            ]
        )
        # No line above "Phòng B", then no line in the whole table
        self.assertEqual(self.convert_word_rows(rows, {3}), expected)
        self.assertEqual(self.convert_word_rows(rows, set()), expected)


if __name__ == "__main__":
    unittest.main()
