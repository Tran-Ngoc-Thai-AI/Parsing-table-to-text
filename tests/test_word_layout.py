import unittest
from copy import deepcopy
from io import BytesIO

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Twips
from PIL import Image, ImageDraw

from src.docx_processor import DocxProcessor
from src.word_layout import add_list_numbers, mark_check_boxes


def add_text(cell, text, left=0, hanging=0, right=0, stops=(), bold=False, before=0):
    """Add a 10 pt paragraph, lengths in twips."""

    paragraph = cell.add_paragraph()
    run = paragraph.add_run(text)
    run.font.size, run.bold = Pt(10), bold or None
    layout = paragraph.paragraph_format
    layout.left_indent, layout.first_line_indent = Twips(left), Twips(-hanging)
    layout.right_indent, layout.space_before = Twips(right), Twips(before)
    layout.line_spacing = 1.0

    for stop in stops:
        layout.tab_stops.add_tab_stop(Twips(stop))


def make_table(widths, rows):
    word_table = Document().add_table(rows=rows, cols=len(widths))

    for row in word_table.rows:
        for cell, width in zip(row.cells, widths):
            cell.width = Twips(width)
            cell._tc.remove(cell._tc.p_lst[0])

    for column, width in zip(word_table.columns, widths):
        column.width = Twips(width)

    return word_table


class WordLayoutTest(unittest.TestCase):
    def setUp(self):
        self.processor = DocxProcessor.__new__(DocxProcessor)

    def convert(self, word_table):
        for tc in word_table._tbl.iter(qn("w:tc")):
            if not tc.p_lst:
                tc.append(OxmlElement("w:p"))

        html = self.processor.table_to_html(word_table)

        return self.processor.convert_table_to_semantic_text(
            self.processor.detect_layout_type(html), html, ""
        )

    def test_two_columns_typed_in_one_cell(self):
        word_table = make_table([10226], 2)
        cell = word_table.cell(0, 0)
        task = dict(left=374, hanging=236, stops=(6891, 7114))
        add_text(cell, "NHIỆM VỤ CHÍNH\tSẢN PHẨM", stops=(6797,), bold=True)
        add_text(cell, "Cung ứng dịch vụ", left=373, hanging=340, bold=True)
        # Both columns wrap inside one paragraph, without a mark in the text
        add_text(
            cell,
            "Chủ trì phối hợp cung cấp thông tin và đề xuất các đơn vị nghiệp vụ"
            "\t- Đề án/Kế hoạch phát triển hệ ngân hàng xây dựng chính sách"
            "\t\tthống công cụ",
            right=700, **task,
        )
        add_text(cell, "khách hàng.", left=374)
        add_text(cell, "Quản lý đối tác\t- Danh mục đối tác", **task)
        add_text(word_table.cell(1, 0), "YÊU CẦU")

        self.assertEqual(
            self.convert(word_table),
            "NHIỆM VỤ CHÍNH | SẢN PHẨM\n"
            "**Cung ứng dịch vụ**\n"
            "- Chủ trì phối hợp cung cấp thông tin và đề xuất các đơn vị "
            "nghiệp vụ ngân hàng xây dựng chính sách khách hàng."
            " | SẢN PHẨM: Đề án/Kế hoạch phát triển hệ thống công cụ\n"
            "- Quản lý đối tác | SẢN PHẨM: Danh mục đối tác\n\n"
            "## YÊU CẦU",
        )

    def test_table_continued_on_a_page_takes_the_column_name(self):
        word_table = make_table([10226], 2)
        cell = word_table.cell(0, 0)
        task = dict(left=374, hanging=236, stops=(6891, 7114))
        # The second product line is next to the second task: one merged cell
        add_text(cell, "Lập kế hoạch\t- Chiến lược/Kế hoạch", **task)
        add_text(cell, "Kiểm soát rủi ro\thành động", **task)
        add_text(cell, "Đối ngoại", **task)
        add_text(cell, "NHIỆM VỤ KHÁC", bold=True)
        add_text(cell, "Báo cáo", **task)
        add_text(word_table.cell(1, 0), "YÊU CẦU")
        self.processor.column_title = "SẢN PHẨM"
        product = " | SẢN PHẨM: Chiến lược/Kế hoạch hành động\n"

        self.assertEqual(
            self.convert(word_table),
            f"- Lập kế hoạch{product}- Kiểm soát rủi ro{product}"
            f"- Đối ngoại{product}**NHIỆM VỤ KHÁC**\n- Báo cáo\n\n## YÊU CẦU",
        )

    def test_two_names_in_one_header_cell_split_the_column(self):
        word_table = make_table([2400, 3000, 2000], 4)
        rows = [
            ["Đơn vị\tBộ máy", "Chức danh", "Phân loại"],
            ["Phòng A\t-", "Trưởng phòng", "Quản lý"],
            [None, "Phó phòng", "Quản lý"],
            ["Phòng B", "Chuyên viên", "Chuyên môn"],
        ]

        for row, texts in zip(word_table.rows, rows):
            for cell, text in zip(row.cells, texts):
                if text:
                    add_text(cell, text, left=105, stops=(1027,))

        add_text(word_table.cell(0, 0), "trực thuộc", left=1027)
        add_text(word_table.cell(2, 0), "Bộ phận Thẻ", left=1027)

        self.assertEqual(
            self.convert(word_table),
            "**Đơn vị: Phòng A**\n- **Bộ máy trực thuộc:** -\n"
            "- **Chức danh:** Trưởng phòng\n- **Phân loại:** Quản lý\n\n"
            "**Đơn vị: Phòng A**\n- **Bộ máy trực thuộc:** Bộ phận Thẻ\n"
            "- **Chức danh:** Phó phòng\n- **Phân loại:** Quản lý\n\n"
            "**Đơn vị: Phòng B**\n"
            "- **Chức danh:** Chuyên viên\n- **Phân loại:** Chuyên môn",
        )

    def test_automatic_list_numbers_are_typed_in_tables(self):
        doc = Document()
        word_table = doc.add_table(rows=5, cols=1)

        for row, (text, style) in zip(word_table.rows, [
            ("Kiến thức", "List Number"), ("Java", "List Bullet"),
            ("bị che", "List Number"),
            ("Kỹ năng", "List Number"), ("", "List Number"),
        ]):
            paragraph = row.cells[0].paragraphs[0]
            paragraph.add_run(text)
            # Word writes the list of the style on the paragraph
            paragraph._p.get_or_add_pPr().append(
                deepcopy(doc.styles[style].element.pPr.numPr)
            )

        # Hidden by the merged cell above, Word does not count it
        word_table.rows[2]._tr.tc_lst[0].vMerge = "continue"
        add_list_numbers(doc)

        self.assertEqual(
            [row._tr.tc_lst[0].p_lst[0].text for row in word_table.rows],
            ["1. Kiến thức", "- Java", "bị che", "2. Kỹ năng", ""],
        )

    def test_stacked_labels_are_matched_by_height(self):
        word_table = make_table([2500, 3300, 2500, 2000], 3)
        labels = word_table.cell(0, 0)
        labels._tc.vMerge = "restart"
        word_table.cell(1, 0)._tc.vMerge = "continue"

        for text, before in [
            ("Chức danh :", 0), ("Khối :", 90), ("Phòng :", 90),
            ("Bộ phận :", 90),
        ]:
            add_text(labels, text, before=before)

        add_text(word_table.cell(0, 1), "Chuyên viên")
        # Nothing is printed next to "Phòng"
        add_text(word_table.cell(1, 1), "Khối Bán lẻ")
        add_text(word_table.cell(1, 1), "Bộ phận Thẻ", before=410)
        add_text(word_table.cell(1, 2), "Mã :")
        add_text(word_table.cell(1, 2), "Cấp :", before=90)
        add_text(word_table.cell(1, 3), "2100")
        word_table.rows[0].height = word_table.rows[1].height = Twips(320)

        text = self.convert(word_table)

        for line in (
            "- **Chức danh:** Chuyên viên", "- **Khối:** Khối Bán lẻ",
            "- **Phòng:**\n", "- **Bộ phận:** Bộ phận Thẻ",
            "- **Mã:** 2100", "- **Cấp:**\n",
        ):
            self.assertIn(line, text + "\n")

    def test_cut_cells_are_joined_only_without_lines(self):
        def convert(has_lines):
            word_table = make_table([2000, 3000, 3000], 4)
            rows = [
                ["Đơn vị", "Chức danh", "Phân loại"],
                ["Phòng Quản", "Chuyên viên", "Nhân sự"],
                ["trị tài chính", "", "chuyên môn"],
                ["Phòng Thẻ", "Chuyên gia", "Nhân sự"],
            ]

            for index, texts in enumerate(rows):
                for cell, text in zip(word_table.rows[index].cells, texts):
                    add_text(cell, text)

                    if has_lines or index != 2:
                        borders = OxmlElement("w:tcBorders")
                        line = OxmlElement("w:top")
                        line.set(qn("w:val"), "single")
                        borders.append(line)
                        cell._tc.get_or_add_tcPr().append(borders)

            return self.convert(word_table)

        self.assertIn(
            "**Đơn vị: Phòng Quản trị tài chính**\n"
            "- **Chức danh:** Chuyên viên\n"
            "- **Phân loại:** Nhân sự chuyên môn",
            convert(has_lines=False),
        )
        self.assertIn("**Đơn vị: trị tài chính**", convert(has_lines=True))

    def test_check_box_pictures_keep_their_state(self):
        doc = Document()

        for is_checked in (True, False):
            image = Image.new("RGB", (26, 26), "white")
            draw = ImageDraw.Draw(image)
            draw.rectangle((1, 1, 24, 24), outline="black", width=2)

            if is_checked:
                draw.line((7, 13, 12, 18, 19, 7), fill="black", width=3)

            stream = BytesIO()
            image.save(stream, "PNG")
            paragraph = doc.add_paragraph()
            paragraph.add_run().add_picture(stream, width=Pt(10))
            paragraph.add_run(" Nhân sự")

        mark_check_boxes(doc)

        self.assertEqual(
            [paragraph.text for paragraph in doc.paragraphs],
            ["☑ Nhân sự", "☐ Nhân sự"],
        )


if __name__ == "__main__":
    unittest.main()
