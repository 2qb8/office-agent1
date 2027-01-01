"""Tests for the drawing verify step: read the saved .docx XML and prove it."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.oxml import parse_xml

from agent import drawing_verify

NS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
)


def wordart_xml(text: str) -> str:
    return (
        f"<w:p {NS}><w:r><w:drawing><wp:anchor><wp:wrapSquare/>"
        "<a:graphic><a:graphicData "
        'uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        '<wps:wsp><wps:cNvPr id="4" name="WordArt 1"/><wps:txbx><w:txbxContent>'
        f"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>"
        "</w:txbxContent></wps:txbx><wps:spPr>"
        '<a:prstTxWarp prst="textArchUp"/></wps:spPr></wps:wsp>'
        "</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>"
    )


def text_box_xml(text: str) -> str:
    return (
        f"<w:p {NS}><w:r><w:drawing><wp:anchor><wp:wrapSquare/>"
        "<a:graphic><a:graphicData "
        'uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        '<wps:wsp><wps:cNvPr id="5" name="Text Box 1"/><wps:txbx><w:txbxContent>'
        f"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>"
        "</w:txbxContent></wps:txbx><wps:spPr/></wps:wsp>"
        "</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>"
    )


def shape_xml(name: str) -> str:
    return (
        f"<w:p {NS}><w:r><w:drawing><wp:anchor><wp:wrapSquare/>"
        "<a:graphic><a:graphicData "
        'uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        f'<wps:wsp><wps:cNvPr id="6" name="{name}"/><wps:spPr/>'
        "</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>"
        "</w:r></w:p>"
    )


def formula_xml(text: str) -> str:
    return (
        f"<w:p {NS}><m:oMathPara><m:oMath><m:r><m:t>{text}</m:t></m:r>"
        "</m:oMath></m:oMathPara></w:p>"
    )


def make_docx(path: Path, extra: str | None = None, text: str = "Обычный текст") -> Path:
    document = Document()
    document.add_paragraph(text)

    if extra:
        body = document.element.body
        body.insert(len(body) - 1, parse_xml(extra))

    document.save(str(path))
    return path


class DrawingVerifyTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def test_wordart_is_found_with_text_and_proof(self) -> None:
        path = make_docx(self.root / "wordart.docx", wordart_xml("Заголовок"))

        result = drawing_verify.verify_drawing(
            path, "wordart", text="Заголовок"
        )

        self.assertTrue(result["ok"], result["proof"])
        self.assertEqual(result["found"], 1)
        self.assertIn("WordArt FOUND", result["proof"])
        self.assertIn("«Заголовок»", result["proof"])
        self.assertIn("prstTxWarp", result["proof"])
        self.assertIn("textArchUp", result["proof"])

    def test_wordart_with_other_text_is_not_found(self) -> None:
        path = make_docx(self.root / "other.docx", wordart_xml("Заголовок"))

        result = drawing_verify.verify_drawing(path, "wordart", text="Другой")

        self.assertFalse(result["ok"])
        self.assertEqual(result["found"], 0)
        self.assertIn("NOT found", result["proof"])
        self.assertIn("1 WordArt", result["proof"])

    def test_text_box_with_wrap_is_found(self) -> None:
        path = make_docx(self.root / "box.docx", text_box_xml("Надпись"))

        result = drawing_verify.verify_drawing(path, "text_box", text="Надпись")

        self.assertTrue(result["ok"], result["proof"])
        self.assertIn("text box FOUND", result["proof"])
        self.assertIn("wrapSquare", result["proof"])

    def test_shape_is_found_by_name(self) -> None:
        path = make_docx(self.root / "shape.docx", shape_xml("Oval 1"))

        result = drawing_verify.verify_drawing(path, "shape", shape_name="Oval 1")

        self.assertTrue(result["ok"], result["proof"])
        self.assertIn("shape FOUND", result["proof"])
        self.assertIn("«Oval 1»", result["proof"])

        missing = drawing_verify.verify_drawing(
            path, "shape", shape_name="Rectangle 1"
        )
        self.assertFalse(missing["ok"])

    def test_formula_is_found(self) -> None:
        path = make_docx(self.root / "formula.docx", formula_xml("x+y"))

        result = drawing_verify.verify_drawing(path, "formula", text="x+y")

        self.assertTrue(result["ok"], result["proof"])
        self.assertIn("equation FOUND", result["proof"])

    def test_plain_docx_without_drawing_fails_every_kind(self) -> None:
        path = make_docx(self.root / "plain.docx")

        for kind in drawing_verify.KINDS:
            with self.subTest(kind=kind):
                result = drawing_verify.verify_drawing(path, kind)
                self.assertFalse(result["ok"])
                self.assertEqual(result["found"], 0)
                self.assertIn("NOT found", result["proof"])
                self.assertIn("0 WordArt, 0 text box, 0 shape and 0 equation", result["proof"])

    def test_text_block_found_with_style_alignment_and_line_break(self) -> None:
        from docx.enum.text import WD_ALIGN_PARAGRAPH

        path = self.root / "block.docx"
        document = Document()
        title = document.add_paragraph("Графические объекты в MS Word")
        title.style = document.styles["Heading 1"]
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        body = document.add_paragraph()
        body.style = document.styles["Heading 1"]
        body.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = body.add_run("Строка 1")
        run.add_break()
        run.add_text("Строка 2")
        document.save(str(path))
        text = "Графические объекты в MS Word\n\nСтрока 1\nСтрока 2"

        result = drawing_verify.verify_text_block(
            path, text, style="Heading 1", alignment="center"
        )

        self.assertTrue(result["ok"], result["proof"])
        self.assertEqual(result["found"], 3)
        self.assertIn("Text block FOUND", result["proof"])
        self.assertIn("2 paragraph(s)", result["proof"])
        self.assertIn("1 line break(s)", result["proof"])
        self.assertIn("style Heading 1 on 2 of 2", result["proof"])
        self.assertIn("alignment center on 2 of 2", result["proof"])

    def test_text_block_without_formatting_or_line_fails(self) -> None:
        path = make_docx(self.root / "plain_block.docx", text="Строка 1")

        formatted = drawing_verify.verify_text_block(
            path, "Строка 1", style="Heading 1", alignment="center"
        )
        self.assertFalse(formatted["ok"])
        self.assertIn("NOT FOUND", formatted["proof"])
        self.assertIn("style Heading 1", formatted["proof"])
        self.assertIn("alignment center", formatted["proof"])

        missing = drawing_verify.verify_text_block(path, "Строка 1\nДругая строка")
        self.assertFalse(missing["ok"])
        self.assertIn("missing lines", missing["proof"])

    def test_shape_text_checks_preset_and_label_in_shape(self) -> None:
        shape = (
            f"<w:p {NS}><w:r><w:drawing><wp:anchor><wp:wrapSquare/>"
            "<a:graphic><a:graphicData "
            'uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            '<wps:wsp><wps:cNvPr id="7" name="Oval 1"/>'
            '<wps:spPr><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></wps:spPr>'
            '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Управленческий учет</w:t>'
            "</w:r></w:p></w:txbxContent></wps:txbx></wps:wsp>"
            "</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>"
        )
        path = make_docx(self.root / "shape_text.docx", shape)

        result = drawing_verify.verify_shape_text(
            path, [{"type": "oval", "text": "Управленческий учет"}]
        )

        self.assertTrue(result["ok"], result["proof"])
        self.assertIn("1 of 1 expected shape", result["proof"])
        self.assertIn("ellipse", result["proof"])

        wrong = drawing_verify.verify_shape_text(
            path, [{"type": "rect", "text": "Управленческий учет"}]
        )
        self.assertFalse(wrong["ok"])
        self.assertIn("NOT FOUND", wrong["proof"])

    def test_text_box_text_and_wrap_are_proved(self) -> None:
        path = make_docx(self.root / "text_box.docx", text_box_xml("Юбилей художника"))

        result = drawing_verify.verify_text_box(path, "Юбилей художника")

        self.assertTrue(result["ok"], result["proof"])
        self.assertIn("Юбилей художника", result["proof"])
        self.assertIn("wrapSquare", result["proof"])

        wrong = drawing_verify.verify_text_box(path, "Другая надпись")
        self.assertFalse(wrong["ok"])

    def test_formula_with_extra_builtin_text_is_found(self) -> None:
        path = make_docx(
            self.root / "formula2.docx",
            formula_xml("S=πr^2 A=πr2"),
        )

        result = drawing_verify.verify_formula(path, "S=πr^2")

        self.assertTrue(result["ok"], result["proof"])
        self.assertIn("S=πr^2", result["proof"])

    def test_columns_reads_section_column_count(self) -> None:
        import zipfile

        path = make_docx(self.root / "columns.docx")
        temp = self.root / "columns_tmp.docx"

        with zipfile.ZipFile(path) as src, zipfile.ZipFile(temp, "w", zipfile.ZIP_DEFLATED) as dst:
            for item in src.infolist():
                data = src.read(item.filename)

                if item.filename == "word/document.xml":
                    xml = data.decode("utf-8").replace(
                        "<w:cols ", '<w:cols w:num="2" '
                    )

                    if 'w:num="2"' not in xml:
                        xml = xml.replace("</w:sectPr>", '<w:cols w:num="2"/></w:sectPr>')

                    data = xml.encode("utf-8")

                dst.writestr(item, data)

        temp.replace(path)
        result = drawing_verify.verify_columns(path, 2)

        self.assertTrue(result["ok"], result["proof"])
        self.assertIn('w:num="2"', result["proof"])
        self.assertIn("[2]", result["proof"])

        wrong = drawing_verify.verify_columns(path, 3)
        self.assertFalse(wrong["ok"])

    def test_text_block_checks_font_size_and_line_spacing(self) -> None:
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt

        path = self.root / "block_font.docx"
        document = Document()
        paragraph = document.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        paragraph.paragraph_format.line_spacing = 1.5
        run = paragraph.add_run("Дарья Шульга")
        run.font.name = "Times New Roman"
        run.font.size = Pt(14)
        document.save(str(path))

        result = drawing_verify.verify_text_block(
            path,
            "Дарья Шульга",
            style="Normal",
            alignment="justify",
            font="Times New Roman",
            size=14,
            line_spacing=1.5,
        )

        self.assertTrue(result["ok"], result["proof"])
        self.assertIn("Times New Roman 14 on 1 of 1", result["proof"])
        self.assertIn("line spacing 1.5 on 1 of 1", result["proof"])

        wrong = drawing_verify.verify_text_block(
            path, "Дарья Шульга", font="Arial"
        )
        self.assertFalse(wrong["ok"])

    def test_missing_file_and_unknown_kind_are_clear_errors(self) -> None:
        missing = drawing_verify.verify_drawing(self.root / "nope.docx", "wordart")
        self.assertFalse(missing["ok"])
        self.assertIn("missing", missing["proof"])

        path = make_docx(self.root / "plain2.docx")
        unknown = drawing_verify.verify_drawing(path, "photo")
        self.assertFalse(unknown["ok"])
        self.assertIn("unknown drawing kind", unknown["proof"])


if __name__ == "__main__":
    unittest.main()
