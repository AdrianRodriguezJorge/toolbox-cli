"""One or more real conversions for each tool."""
import datetime
import hashlib
import html
import io
import os
import re
import shutil
import subprocess
import sys
import unittest
import zipfile
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from helpers import ToolTestCase

import fitz
import openpyxl
from docx import Document
from PIL import Image
from pptx import Presentation

from toolbox_cli import plantuml, tools, uninstall_deps
from toolbox_cli.diagnostics import check_system_dependencies

DATA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
FFMPEG, OFFICE, _ = check_system_dependencies()
WINDOWS = sys.platform == "win32"


def has_powerpoint():
    if not WINDOWS:
        return False
    import winreg
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "PowerPoint.Application"))
        return True
    except OSError:
        return False


def make_docx(path="report.docx"):
    doc = Document()
    doc.add_heading("Main title", 1)
    doc.add_heading("Section", 2)
    doc.add_paragraph("Plain text")
    doc.add_paragraph("Bullet", style="List Bullet")
    doc.add_paragraph("Step", style="List Number")
    table = doc.add_table(2, 2)
    for cell, text in zip((c for row in table.rows for c in row.cells), ("Name", "Qty", "a|b", "2")):
        cell.text = text
    doc.save(path)


def make_pptx(path="slides.pptx"):
    pres = Presentation()
    for title, body in (("First slide", "Hello"), ("Second slide", "Bye")):
        slide = pres.slides.add_slide(pres.slide_layouts[1])
        slide.shapes.title.text = title
        slide.placeholders[1].text = body
    pres.save(path)


def make_pdf(path="doc.pdf", pages=(("Hello world",),)):
    with fitz.open() as doc:
        for lines in pages:
            page = doc.new_page(width=300, height=300)
            for i, line in enumerate(lines):
                page.insert_text((30, 40 + 30 * i), line)
        doc.save(path)


def docx_text(path):
    """All the text of a DOCX, including text boxes."""
    with zipfile.ZipFile(path) as z:
        return "".join(re.findall(r"<w:t(?: [^>]*)?>([^<]*)</w:t>", z.read("word/document.xml").decode("utf-8")))


class DocumentTests(ToolTestCase):
    @unittest.skipUnless(OFFICE, "needs Microsoft Word or LibreOffice")
    def test_01_word_to_pdf(self):
        make_docx()
        with open("report.pdf", "w") as f:
            f.write("original")
        self.assertEqual(self.convert(1, "report.docx"), (1, 0))
        self.assertEqual(self.read("report.pdf"), "original")
        with fitz.open("report_1.pdf") as pdf:
            self.assertIn("Plain text", pdf[0].get_text())

    @unittest.skipUnless(OFFICE, "needs Microsoft Word or LibreOffice")
    def test_02_pdf_to_word(self):
        make_pdf()
        self.assertEqual(self.convert(2, "doc.pdf"), (1, 0))
        self.assertIn("Helloworld", docx_text("doc.docx").replace(" ", ""))

    def test_03_word_to_markdown(self):
        make_docx()
        self.assertEqual(self.convert(3, "report.docx"), (1, 0))
        lines = self.read("report.md").splitlines()
        for expected in ("# Main title", "## Section", "Plain text", "* Bullet", "1. Step",
                         "| Name | Qty |", "| --- | --- |", "| a\\|b | 2 |"):
            self.assertIn(expected, lines)

    @unittest.skipUnless(WINDOWS and OFFICE, "needs Microsoft Word")
    def test_03_old_word_to_markdown(self):
        import win32com.client
        make_docx()
        word = win32com.client.DispatchEx("Word.Application")
        try:
            doc = word.Documents.Open(os.path.abspath("report.docx"))
            doc.SaveAs2(os.path.abspath("old.doc"), FileFormat=0)
            doc.Close(False)
        finally:
            word.Quit()
        os.remove("report.docx")
        self.assertEqual(self.convert(3, "old.doc"), (1, 0))
        self.assertIn("Plain text", self.read("old.md"))
        self.assertEqual(sorted(os.listdir(".")), ["old.doc", "old.md"])

    def test_04_powerpoint_to_markdown(self):
        make_pptx()
        self.assertEqual(self.convert(4, "slides.pptx"), (1, 0))
        text = self.read("slides.md")
        parts = ["## Slide 1", "### First slide", "Hello", "## Slide 2", "### Second slide", "Bye"]
        positions = [text.index(p) for p in parts]
        self.assertEqual(positions, sorted(positions))

    @unittest.skipUnless(has_powerpoint(), "needs Microsoft PowerPoint")
    def test_04_old_powerpoint_to_markdown(self):
        import win32com.client
        make_pptx()
        powerpoint = win32com.client.DispatchEx("PowerPoint.Application")
        in_use = bool(powerpoint.Visible)
        try:
            pres = powerpoint.Presentations.Open(os.path.abspath("slides.pptx"), WithWindow=False)
            pres.SaveAs(os.path.abspath("old.ppt"), 1)
            pres.Close()
        finally:
            if not in_use:
                powerpoint.Quit()
        os.remove("slides.pptx")
        self.assertEqual(self.convert(4, "old.ppt"), (1, 0))
        self.assertIn("### First slide", self.read("old.md"))
        self.assertEqual(sorted(os.listdir(".")), ["old.md", "old.ppt"])

    def test_05_pdf_to_markdown(self):
        make_pdf(pages=[("MAIN TITLE", "Plain text", "- Bullet", "1. First", "2024", "3.5 kg total"), ("Last page",)])
        self.assertEqual(self.convert(5, "doc.pdf"), (1, 0))
        lines = self.read("doc.md").splitlines()
        for expected in ("## Page 1", "### MAIN TITLE", "Plain text", "* Bullet", "* First",
                         "2024", "3.5 kg total", "## Page 2", "Last page"):
            self.assertIn(expected, lines)

    def test_06_markdown_to_html(self):
        with open("a.md", "w", encoding="utf-8") as f:
            f.write("# Título\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n```\ncode\n```\n")
        self.assertEqual(self.convert(6, "a.md"), (1, 0))
        page = self.read("a.html")
        for expected in ("<title>a</title>", "Título</h1>", "<td>1</td>", "<pre>", "code"):
            self.assertIn(expected, page)


class DataTests(ToolTestCase):
    def test_07_excel_to_csv(self):
        book = openpyxl.Workbook()
        sheet = book.active
        sheet.title = "Clients"
        for row in (["zip", "name", "qty", "price", "date"],
                    ["00123", "Año", 2, 1.5, datetime.datetime(2024, 1, 31)],
                    ["28001", "b", None, 2, None]):
            sheet.append(row)
        book.create_sheet("Other").append(["x"])
        book.save("book.xlsx")
        self.assertEqual(self.convert(7, "book.xlsx"), (1, 0))
        self.assertEqual(self.read("book_Clients.csv").splitlines(),
                         ["zip,name,qty,price,date", "00123,Año,2,1.5,2024-01-31", "28001,b,,2,"])
        self.assertTrue(os.path.exists("book_Other.csv"))

    def test_07_old_excel_to_csv(self):
        shutil.copy(os.path.join(DATA, "sample.xls"), "old.xls")
        self.assertEqual(self.convert(7, "old.xls"), (1, 0))
        self.assertEqual(self.read("old_Data.csv").splitlines(), ["zip,qty", "00123,2"])

    def test_08_csv_to_excel(self):
        with open("data.csv", "w", encoding="utf-8") as f:
            f.write("name,qty\nAño,2\n")
        self.assertEqual(self.convert(8, "data.csv"), (1, 0))
        sheet = openpyxl.load_workbook("data.xlsx")["Data"]
        self.assertEqual(list(sheet.values), [("name", "qty"), ("Año", 2)])


class ImageTests(ToolTestCase):
    def test_09_every_format_combination(self):
        formats = {"png": "PNG", "jpg": "JPEG", "webp": "WEBP", "bmp": "BMP"}
        for source in formats:
            Image.new("RGB", (20, 10), (200, 0, 0)).save(f"{source}_in.{source}")
            for target in formats:
                with self.subTest(source=source, target=target):
                    before = set(os.listdir("."))
                    self.assertEqual(self.convert(9, f"{source}_in.{source}", answers=target + "\n"), (1, 0))
                    new, = set(os.listdir(".")) - before
                    with Image.open(new) as img:
                        self.assertEqual((img.format, img.size), (formats[target], (20, 10)))
                        self.assertGreater(img.convert("RGB").getpixel((10, 5))[0], 180)

    def test_09_transparency_becomes_white_in_jpg(self):
        Image.new("RGBA", (10, 10), (0, 0, 0, 0)).save("clear.png")
        self.assertEqual(self.convert(9, "clear.png", answers="jpg\n"), (1, 0))
        with Image.open("clear.jpg") as img:
            self.assertEqual(img.getpixel((5, 5)), (255, 255, 255))

    def test_10_image_to_ico(self):
        for name in ("a.png", "b.jpg", "c.jpeg"):
            with self.subTest(name):
                Image.new("RGB", (300, 150), (0, 0, 255)).save(name)
                self.assertEqual(self.convert(10, name), (1, 0))
                with Image.open(os.path.splitext(name)[0] + ".ico") as ico:
                    self.assertEqual(ico.info["sizes"], {(n, n) for n in (16, 32, 48, 64, 128, 256)})

    def test_11_pdf_to_images(self):
        make_pdf(pages=[("One",), ("Two",)])
        for answer, folder, size in (("1", "doc", 1250), ("2", "doc_1", 1667)):
            with self.subTest(folder):
                self.assertEqual(self.convert(11, "doc.pdf", answers=answer + "\n"), (1, 0))
                self.assertEqual(sorted(os.listdir(folder)), ["page_01.png", "page_02.png"])
                with Image.open(os.path.join(folder, "page_01.png")) as img:
                    self.assertAlmostEqual(img.width, size, delta=1)

    def test_12_compress_images(self):
        photo = Image.effect_noise((128, 128), 60).convert("RGB")
        photo.save("a.png", compress_level=0)
        photo.save("b.jpg", quality=95)
        photo.save("c.webp", quality=95)
        self.assertEqual(self.convert(12, "a.png", "b.jpg", "c.webp", answers="2\n"), (3, 0))
        for name in ("a.png", "b.jpg", "c.webp"):
            stem, ext = os.path.splitext(name)
            self.assertLess(os.path.getsize(f"{stem}_compressed{ext}"), os.path.getsize(name))

    def test_12_lossless_keeps_every_pixel(self):
        photo = Image.effect_noise((64, 64), 60).convert("RGB")
        photo.save("a.png", compress_level=0)
        photo.save("b.jpg")
        # The JPG is skipped: it cannot be compressed without loss
        self.assertEqual(self.convert(12, "a.png", "b.jpg", answers="1\n"), (1, 0))
        with Image.open("a_compressed.png") as img:
            self.assertEqual(img.convert("RGB").tobytes(), photo.tobytes())
        self.assertFalse(os.path.exists("b_compressed.jpg"))


class VideoTests(ToolTestCase):
    @unittest.skipUnless(FFMPEG, "needs FFmpeg")
    def test_13_compress_video(self):
        subprocess.run(["ffmpeg", "-loglevel", "error", "-f", "lavfi", "-i", "testsrc=duration=1:size=64x64:rate=5",
                        "-c:v", "mpeg4", "clip.avi"], check=True, stdin=subprocess.DEVNULL)
        for answer, codec in (("1", "hevc"), ("2", "h264")):
            with self.subTest(codec):
                before = set(os.listdir("."))
                self.assertEqual(self.convert(13, "clip.avi", answers=answer + "\n2\n"), (1, 0))
                new, = set(os.listdir(".")) - before
                info = subprocess.run(["ffmpeg", "-i", new], stderr=subprocess.PIPE, stdin=subprocess.DEVNULL)
                self.assertIn(f"Video: {codec}".encode(), info.stderr)

    def test_13_without_ffmpeg(self):
        with mock.patch("shutil.which", return_value=None):
            self.assertEqual(self.convert(13, "clip.avi"), (0, 1))


PUML = "@startuml\nclass Alpha\nclass Beta\nAlpha <|-- Beta\n@enduml\n"


@unittest.skipUnless(shutil.which("java") and plantuml.find_jar(), "needs Java and PlantUML")
class PlantumlTests(ToolTestCase):
    def write(self, name, text=PUML):
        with open(name, "w", encoding="utf-8") as f:
            f.write(text)

    def test_14_png_quality(self):
        self.write("d.puml")
        for answer in ("1", "2"):
            self.assertEqual(self.convert(14, "d.puml", answers=f"1\n{answer}\n"), (1, 0))
        with Image.open("d.png") as low, Image.open("d_1.png") as high:
            self.assertGreater(high.width, low.width * 2.5)

    def test_14_svg_and_text(self):
        self.write("d.puml")
        for answer, output in (("2", "d.svg"), ("3", "d.txt")):
            with self.subTest(output):
                self.assertEqual(self.convert(14, "d.puml", answers=answer + "\n"), (1, 0))
                text = self.read(output)
                self.assertIn("Alpha", text)
                self.assertIn("Beta", text)
                self.assertNotIn("Graphviz", text)

    def test_14_file_name_is_never_a_command(self):
        self.write("a&echo hacked>oops.puml" if not WINDOWS else "a&b (1).puml")
        name, = os.listdir(".")
        self.assertEqual(self.convert(14, name, answers="2\n"), (1, 0))
        self.assertEqual(sorted(os.listdir(".")), sorted([name, name[:-5] + ".svg"]))

    def test_14_several_diagrams_in_one_file(self):
        self.write("two.puml", "@startuml\nA -> B\n@enduml\n\n@startuml other\nB -> A\n@enduml\n")
        self.assertEqual(self.convert(14, "two.puml", answers="2\n"), (1, 0))
        self.assertEqual(sorted(os.listdir(".")), ["two.puml", "two.svg", "two_other.svg"])

    def test_14_wrong_diagram_leaves_no_image(self):
        self.write("bad.puml", "@startuml\nthis is wrong ->\n@enduml\n")
        self.write("good.puml")
        self.assertEqual(self.convert(14, "bad.puml", "good.puml", answers="1\n1\n"), (1, 1))
        self.assertEqual(sorted(os.listdir(".")), ["bad.puml", "good.png", "good.puml"])

    def test_14_pasted_code(self):
        # No tags, indented, with a Markdown fence and finished with a dot
        code = "```plantuml\n    class Año\n    class Beta\n```\n.\nMi Clase\n2\n"
        self.assertEqual(self.convert(14, answers=code), (1, 0))
        self.assertEqual(self.read("Mi Clase.puml"), "@startuml\nclass Año\nclass Beta\n@enduml\n")
        self.assertIn("Año", html.unescape(self.read("Mi Clase.svg")))


class PlantumlSetupTests(ToolTestCase):
    def test_clean_code(self):
        self.assertEqual(plantuml.clean_code(" \n"), "")
        self.assertEqual(plantuml.clean_code("%% note\nA -> B"), "@startuml\n' note\nA -> B\n@enduml\n")
        self.assertEqual(plantuml.clean_code("@startmindmap\n* A"), "@startmindmap\n* A\n@endmindmap\n")
        self.assertEqual(plantuml.clean_code(PUML), PUML)

    def test_safe_name(self):
        self.assertEqual(plantuml.safe_name('../a:b*"c" '), "abc")

    def test_download_is_verified(self):
        jar = os.path.join(os.getcwd(), "sub", "plantuml.jar")
        good = hashlib.sha256(b"jar").hexdigest()
        with mock.patch.object(plantuml, "JAR_FILE", jar), mock.patch.object(plantuml, "JAR_SIZE", 3), \
                mock.patch("urllib.request.urlopen", side_effect=lambda *a, **k: io.BytesIO(b"jar")):
            with self.assertRaises(ValueError):
                plantuml.download_jar()
            self.assertEqual(os.listdir("sub"), [])
            with mock.patch.object(plantuml, "JAR_SHA256", good):
                self.assertEqual(plantuml.download_jar(), jar)
            self.assertEqual(os.listdir("sub"), ["plantuml.jar"])
            with mock.patch.object(uninstall_deps, "PLANTUML_JAR", jar), \
                    mock.patch.object(uninstall_deps, "CONFIG_FILE", "none.json"), \
                    mock.patch.dict(os.environ, {"APPDATA": os.getcwd()}):
                uninstall_deps.remove_configs("en")
            self.assertFalse(os.path.exists("sub"))

    def test_download_continues_after_a_cut(self):
        content = bytes(range(100))
        starts = []

        def server(ranges):
            def urlopen(request, timeout):
                start = int(request.get_header("Range", "bytes=0-")[6:-1])
                starts.append(start)
                start = start if ranges else 0
                # The first answer is cut after 40 bytes, without any error
                response = io.BytesIO(content[start:] if len(starts) > 1 else content[:40])
                response.status = 206 if start else 200
                return response
            return urlopen

        for ranges in (True, False):
            starts.clear()
            with self.subTest(ranges=ranges), mock.patch("time.sleep"), \
                    mock.patch("urllib.request.urlopen", side_effect=server(ranges)):
                plantuml._download("https://example.com/f", "file", 100)
                self.assertEqual(starts, [0, 40])
                with open("file", "rb") as f:
                    self.assertEqual(f.read(), content)

        with mock.patch("time.sleep"), \
                mock.patch("urllib.request.urlopen", side_effect=OSError("no network")) as urlopen:
            with self.assertRaisesRegex(OSError, "no network"):
                plantuml._download("https://example.com/f", "file", 100)
            self.assertEqual(urlopen.call_count, 3)

    def test_only_a_single_result_is_opened(self):
        for created, opened in ((["a.png"], 1), (["a.png", "a_1.png"], 0)):
            stdin = io.StringIO("@startuml\nA -> B\n@enduml\nname\n1\n1\n")
            stdin.isatty = lambda: True
            with self.subTest(created), mock.patch("sys.stdin", stdin), \
                    mock.patch("shutil.which", return_value="java"), \
                    mock.patch.object(plantuml, "_discard_pending_input"), \
                    mock.patch.object(plantuml, "ensure_jar", return_value="x.jar"), \
                    mock.patch.object(plantuml, "render", return_value=created), \
                    mock.patch.object(plantuml, "open_file") as open_file:
                self.assertEqual(plantuml.PlantumlConverter().convert([]), (1, 0))
                self.assertEqual(open_file.call_count, opened)

    def test_without_java(self):
        with mock.patch("shutil.which", return_value=None):
            self.assertEqual(self.convert(14, "a.puml"), (0, 1))


class ErrorTests(ToolTestCase):
    def test_broken_files_do_not_stop_the_rest(self):
        Image.new("RGB", (8, 8)).save("good.png")
        with open("bad.png", "w") as f:
            f.write("not an image")
        self.assertEqual(self.convert(9, "bad.png", "good.png", answers="bmp\n"), (1, 1))

    def test_libreoffice_without_result_is_an_error(self):
        with mock.patch("subprocess.run"), self.assertRaises(RuntimeError):
            tools._convert_with_libreoffice("a.docx", "pdf", "a.pdf")
        self.assertFalse(os.path.exists("a.pdf"))


if __name__ == "__main__":
    unittest.main()
