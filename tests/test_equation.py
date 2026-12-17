import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.oxml import parse_xml

from src.docx_processor import DocxProcessor

MATH = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'


def r(text):
    return f"<m:r><m:t>{text}</m:t></m:r>"


def e(content):
    return f"<m:e>{content}</m:e>"


def sub(base, index):
    return f"<m:sSub>{e(r(base))}<m:sub>{r(index)}</m:sub></m:sSub>"


def sup(base, power):
    return f"<m:sSup>{e(base)}<m:sup>{r(power)}</m:sup></m:sSup>"


def frac(top, bottom):
    return f"<m:f><m:num>{top}</m:num><m:den>{bottom}</m:den></m:f>"


def equation(content):
    return parse_xml(f"<m:oMath {MATH}>{content}</m:oMath>")


class EquationTest(unittest.TestCase):
    def setUp(self):
        self.processor = DocxProcessor.__new__(DocxProcessor)

    def test_structures_keep_their_meaning(self):
        total = (
            '<m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr>'
            f"<m:sub>{r('i=1')}</m:sub><m:sup>{r('n')}</m:sup>"
            f"{e(sup(r('W'), '2'))}</m:nary>"
        )
        braces = (
            '<m:d><m:dPr><m:begChr m:val="{"/><m:endChr m:val="}"/></m:dPr>'
            f"{e(r('1, 2'))}</m:d>"
        )
        cases = {
            "x_i": sub("x", "i"),
            "EVE_{i,c}": sub("EVE", "i,c"),
            "1 / p": frac(r("1"), r("p")),
            "(A + B) / (1-R^2)": frac(r("A + B"), r("1-") + sup(r("R"), "2")),
            "(a-b)^2": sup(r("a-b"), "2"),
            "((a) x (b))^2": sup(r("(a) x (b)"), "2"),
            "a_i x_i": sub("a", "i") + sub("x", "i"),
            "(1 / p)(x)": frac(r("1"), r("p")) + r("(x)"),
            "1 / (a_i b_i)": frac(r("1"), sub("a", "i") + sub("b", "i")),
            "r^{m_i}": (
                f"<m:sSup>{e(r('r'))}<m:sup>{sub('m', 'i')}</m:sup></m:sSup>"
            ),
            "(x-y)": (
                f"<m:nary><m:naryPr><m:chr m:val=\"\"/></m:naryPr>"
                f"{e(r('(x-'))}</m:nary>" + r("y)")
            ),
            "HHI= ∑_{i=1}^n W^2": r("HHI= ") + total,
            "i ∈ {1, 2}": r("i ∈ ") + braces,
            "f(x)": r("f") + f"<m:d>{e(r('x'))}</m:d>",
            "√(a+b)": f"<m:rad><m:deg/>{e(r('a+b'))}</m:rad>",
            "max_{i > 0} x": (
                f"<m:func><m:fName><m:limLow>{e(r('max'))}"
                f"<m:lim>{r('i &gt; 0')}</m:lim></m:limLow></m:fName>"
                f"{e(r('x'))}</m:func>"
            ),
        }
        for expected, content in cases.items():
            with self.subTest(expected):
                self.assertEqual(
                    self.processor.equation_to_text(equation(content)),
                    expected,
                )

    def test_text_box_is_read_once(self):
        # Word stores a text box twice, the second copy is for old versions
        document = Document()
        box = f"<w:r><w:t>Địa bàn</w:t></w:r><m:oMath>{r('x')}</m:oMath>"
        document.add_paragraph().add_run()._r.append(
            parse_xml(
                '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats'
                '.org/markup-compatibility/2006" xmlns:w="http://schemas.'
                f'openxmlformats.org/wordprocessingml/2006/main" {MATH}>'
                f"<mc:Choice><w:p>{box}</w:p></mc:Choice>"
                f"<mc:Fallback><w:p>{box}</w:p></mc:Fallback>"
                "</mc:AlternateContent>"
            )
        )

        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "a.docx"
            document.save(path)
            loaded = self.processor.load_document(path)

        self.assertEqual(
            self.processor.build_markdown(loaded, []), "Địa bànx"
        )

    def test_equations_are_read_in_paragraphs_and_cells(self):
        document = Document()
        paragraph = document.add_paragraph("Hệ số ")
        paragraph._p.append(equation(sup(r("R"), "2")))
        paragraph.add_run("đo mức phù hợp")

        table = document.add_table(rows=2, cols=2)
        for cell, text in zip(table._cells, ["Mục", "Công thức", "RAROC", ""]):
            cell.text = text
        block = parse_xml(f"<m:oMathPara {MATH}/>")
        block.append(equation(frac(r("LNTT"), r("VKT"))))
        table.cell(1, 1).paragraphs[0]._p.append(block)

        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "a.docx"
            document.save(path)
            loaded = self.processor.load_document(path)

        self.assertEqual(
            self.processor.build_markdown(loaded, []),
            "Hệ số R^2 đo mức phù hợp\n\nMục | Công thức\nRAROC | LNTT / VKT",
        )


if __name__ == "__main__":
    unittest.main()
