"""Run with: python -m unittest discover tests"""
import contextlib
import io
import os
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import fitz
import pandas as pd
from PIL import Image

from toolbox_cli import get_converter_by_id, uninstall_deps


class ConverterTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.addCleanup(os.chdir, os.getcwd())
        os.chdir(tmp.name)

    def convert(self, tool_id, filename, answers=""):
        # A StringIO is not a TTY, so the file selection menu is skipped
        with mock.patch("sys.stdin", io.StringIO(answers)):
            return get_converter_by_id(tool_id).convert([filename])

    def csv_to_excel(self, data):
        with open("data.csv", "wb") as f:
            f.write(data)
        self.assertEqual(self.convert(8, "data.csv"), (1, 0))
        return pd.read_excel("data.xlsx", dtype=object)  # keep the stored cell types

    def test_image_converter_prompts(self):
        Image.new("RGB", (8, 8)).save("a.png")
        self.assertEqual(self.convert(9, "a.png", "jpg\n"), (1, 0))
        self.assertTrue(os.path.exists("a.jpg"))

    def test_compression_keeps_dotted_name(self):
        Image.new("RGB", (8, 8)).save("report.v2.png")
        self.assertEqual(self.convert(12, "report.v2.png", "1\n"), (1, 0))
        self.assertTrue(os.path.exists("report.v2_compressed.png"))

    def test_video_compression_keeps_dotted_name(self):
        with open("clip.v2.mp4", "wb") as f:
            f.write(b"video")

        def fake_ffmpeg(cmd, **kwargs):
            with open(cmd[-1], "wb") as f:
                f.write(b"x")

        with mock.patch("shutil.which", return_value="ffmpeg"), \
                mock.patch("subprocess.run", side_effect=fake_ffmpeg):
            self.assertEqual(self.convert(13, "clip.v2.mp4", "2\n2\n"), (1, 0))
        self.assertTrue(os.path.exists("clip.v2_compressed.mp4"))

    def test_svg_to_ico(self):
        with open("logo.svg", "w") as f:
            f.write('<svg xmlns="http://www.w3.org/2000/svg" width="20" height="10">'
                    '<rect width="20" height="10" fill="#ff0000"/></svg>')
        self.assertEqual(self.convert(10, "logo.svg"), (1, 0))
        with Image.open("logo.ico") as ico:
            self.assertEqual(ico.size, (256, 256))
            img = ico.convert("RGBA")
        self.assertEqual(img.getpixel((128, 128)), (255, 0, 0, 255))
        self.assertEqual(img.getpixel((128, 5))[3], 0)

    def test_pdf_folder_never_overwrites(self):
        with fitz.open() as doc:
            doc.new_page(width=72, height=72)
            doc.save("doc.pdf")
        os.makedirs("doc")
        with open("doc/page_01.png", "w") as f:
            f.write("original")
        self.assertEqual(self.convert(14, "doc.pdf"), (1, 0))
        with open("doc/page_01.png") as f:
            self.assertEqual(f.read(), "original")
        self.assertTrue(os.path.exists("doc_1/page_01.png"))

    def test_csv_from_spanish_excel(self):
        df = self.csv_to_excel("año;precio\nniño;1,5\n".encode("cp1252"))
        self.assertEqual(list(df.columns), ["año", "precio"])
        self.assertEqual(df.iloc[0].tolist(), ["niño", "1,5"])

    def test_csv_keeps_codes_and_numbers(self):
        df = self.csv_to_excel(b"zip,card,qty,price,ok\n00123,1234567890123456,2,1.5,True\n28001,1,,0.1,False\n")
        self.assertEqual(df["zip"].tolist()[0], "00123")
        self.assertEqual(df["card"].tolist()[0], "1234567890123456")
        self.assertEqual(df["qty"].tolist()[0], 2)
        self.assertEqual(df["price"].tolist(), [1.5, 0.1])
        self.assertEqual(df["ok"].tolist(), [True, False])

    def test_html_is_offline(self):
        with open("a.md", "w") as f:
            f.write("# Hi")
        self.assertEqual(self.convert(6, "a.md"), (1, 0))
        with open("a.html", encoding="utf-8") as f:
            self.assertNotIn("https://", f.read())


@unittest.skipUnless(sys.platform == "win32", "Windows only")
class UninstallPathTests(unittest.TestCase):
    TEST_KEY = r"Software\ToolboxCliTests"  # never the real environment

    def test_removes_only_exact_entry(self):
        import winreg
        original = r"%USERPROFILE%\bin;C:\tools\toolbox-cli;C:\tools\toolbox-cli-old"
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, self.TEST_KEY) as key:
            self.addCleanup(winreg.DeleteKey, winreg.HKEY_CURRENT_USER, self.TEST_KEY)
            winreg.SetValueEx(key, "Path", 0, winreg.REG_EXPAND_SZ, original)
            with mock.patch.object(uninstall_deps, "ENV_KEY", self.TEST_KEY), \
                    mock.patch.object(uninstall_deps, "notify_environment_change"), \
                    contextlib.redirect_stdout(io.StringIO()):
                self.assertTrue(uninstall_deps.remove_path(r"C:\tools\toolbox-cli", "en"))
                self.assertFalse(uninstall_deps.remove_path(r"C:\tools\toolbox-cli", "en"))
            self.assertEqual(winreg.QueryValueEx(key, "Path"),
                             (r"%USERPROFILE%\bin;C:\tools\toolbox-cli-old", winreg.REG_EXPAND_SZ))


if __name__ == "__main__":
    unittest.main()
