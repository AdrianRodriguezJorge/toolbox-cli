"""Run with: python -m unittest discover tests"""
import contextlib
import io
import os
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from helpers import ToolTestCase

import fitz
import pandas as pd
from PIL import Image

from toolbox_cli import BackToMenu, __version__, base, config, install_deps, toolbox, uninstall_deps


class ConverterTests(ToolTestCase):
    def csv_to_excel(self, data):
        with open("data.csv", "wb") as f:
            f.write(data)
        self.assertEqual(self.convert(8, "data.csv"), (1, 0))
        return pd.read_excel("data.xlsx", dtype=object)  # keep the stored cell types

    def test_image_converter_prompts(self):
        Image.new("RGB", (8, 8)).save("a.png")
        self.assertEqual(self.convert(9, "a.png", answers="jpg\n"), (1, 0))
        self.assertTrue(os.path.exists("a.jpg"))

    def test_compression_keeps_dotted_name(self):
        Image.effect_noise((64, 64), 50).convert("RGB").save("report.v2.png", compress_level=0)
        self.assertEqual(self.convert(12, "report.v2.png", answers="1\n"), (1, 0))
        self.assertTrue(os.path.exists("report.v2_compressed.png"))

    def test_video_compression_keeps_dotted_name(self):
        with open("clip.v2.mp4", "wb") as f:
            f.write(b"video")

        def fake_ffmpeg(cmd, **kwargs):
            with open(cmd[-1], "wb") as f:
                f.write(b"x")

        with mock.patch("shutil.which", return_value="ffmpeg"), \
                mock.patch("subprocess.run", side_effect=fake_ffmpeg):
            self.assertEqual(self.convert(13, "clip.v2.mp4", answers="2\n2\n"), (1, 0))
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
        self.assertEqual(self.convert(11, "doc.pdf", answers="1\n"), (1, 0))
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

    def test_jpg_is_never_offered_lossless(self):
        Image.effect_noise((64, 64), 50).convert("RGB").save("a.jpg", quality=95)
        # "1" (lossless) is rejected and asked again
        self.assertEqual(self.convert(12, "a.jpg", answers="1\n2\n"), (1, 0))
        self.assertLess(os.path.getsize("a_compressed.jpg"), os.path.getsize("a.jpg"))

    def test_larger_results_are_discarded(self):
        Image.effect_noise((64, 64), 50).convert("RGB").save("a.jpg", quality=20)
        self.assertEqual(self.convert(12, "a.jpg", answers="3\n100\n"), (0, 0))
        self.assertEqual(os.listdir("."), ["a.jpg"])

    def test_cancelled_video_leaves_no_partial_file(self):
        with open("clip.mp4", "wb") as f:
            f.write(b"video")

        def cancelled(cmd, **kwargs):
            with open(cmd[-1], "wb") as f:
                f.write(b"x")
            raise KeyboardInterrupt

        with mock.patch("shutil.which", return_value="ffmpeg"), \
                mock.patch("subprocess.run", side_effect=cancelled), \
                self.assertRaises(KeyboardInterrupt):
            self.convert(13, "clip.mp4", answers="2\n2\n")
        self.assertEqual(os.listdir("."), ["clip.mp4"])

    def test_word_tables_keep_their_place(self):
        from docx import Document
        doc = Document()
        doc.add_paragraph("BEFORE")
        doc.add_table(1, 1).cell(0, 0).text = "TABLE"
        doc.add_paragraph("AFTER")
        doc.save("t.docx")
        self.assertEqual(self.convert(3, "t.docx"), (1, 0))
        with open("t.md", encoding="utf-8") as f:
            text = f.read()
        self.assertLess(text.index("BEFORE"), text.index("TABLE"))
        self.assertLess(text.index("TABLE"), text.index("AFTER"))

    def test_html_is_offline(self):
        with open("a.md", "w") as f:
            f.write("# Hi")
        self.assertEqual(self.convert(6, "a.md"), (1, 0))
        with open("a.html", encoding="utf-8") as f:
            self.assertNotIn("https://", f.read())


class MenuTests(unittest.TestCase):
    def test_parse_selection(self):
        for text, expected in {"2": [1], "1,3": [0, 2], "2-4": [1, 2, 3], "3, 1-2": [0, 1, 2],
                               "a": [0, 1, 2, 3], "T": [0, 1, 2, 3], "": None, "0": None,
                               "5": None, "3-1": None, "x": None, "1,": None, "-2": None}.items():
            self.assertEqual(base.parse_selection(text, 4), expected, text)

    def test_zero_goes_back(self):
        stdin = io.StringIO("9\n0\n")
        stdin.isatty = lambda: True
        with mock.patch("sys.stdin", stdin), mock.patch.object(base, "clear_screen"), \
                self.assertRaises(BackToMenu):
            base.select_files_to_convert(["a.pdf", "b.pdf"])

    def test_extra_option_of_a_tool(self):
        stdin = io.StringIO("P\n")
        stdin.isatty = lambda: True
        with mock.patch("sys.stdin", stdin), mock.patch.object(base, "clear_screen"):
            self.assertIsNone(base.select_files_to_convert(["a.puml"], extra=("p", "Paste")))

    def test_ctrl_c_in_a_tool_returns_to_the_menu(self):
        converter = mock.Mock(input_extensions=[".pdf"])
        converter.convert.side_effect = KeyboardInterrupt
        with mock.patch("sys.argv", ["tb"]), mock.patch.object(toolbox, "clear_screen"), \
                mock.patch.object(toolbox, "show_menu") as menu, \
                mock.patch.object(toolbox, "get_matching_files", return_value=["a.pdf"]), \
                mock.patch.object(toolbox, "get_converter_by_id", return_value=converter), \
                mock.patch.object(toolbox, "ask", side_effect=["1", "", "0"]):
            toolbox.main()
        self.assertEqual(menu.call_count, 2)

    def test_menu_lists_every_tool_once(self):
        ids = [i for _, group in toolbox.GROUPS for i in group]
        self.assertEqual(sorted(ids), sorted(c.id for c in toolbox.CONVERTERS))

    @unittest.skipUnless(base.HAS_RICH, "needs rich")
    def test_menu_fits_a_small_terminal(self):
        from rich.console import Console
        for lang in ("en", "es"):
            out = io.StringIO()
            with mock.patch.object(toolbox, "console", Console(file=out, width=80)), \
                    mock.patch("toolbox_cli.i18n.load_config", return_value={"language": lang}):
                toolbox.show_menu()
                names = [(str(c.id), c.name) for c in toolbox.CONVERTERS]
            lines = out.getvalue().splitlines()
            self.assertLess(len(lines), 29)
            for number, name in names:
                self.assertTrue(any(l.split()[:1] == [number] and name in l for l in lines), (lang, name))

    def test_languages_have_the_same_texts(self):
        from toolbox_cli.i18n import _TRANSLATIONS
        self.assertEqual(set(_TRANSLATIONS["en"]), set(_TRANSLATIONS["es"]))


class CommandLineTests(unittest.TestCase):
    def run_tb(self, *args):
        out = io.StringIO()
        with mock.patch("sys.argv", ["tb", *args]), contextlib.redirect_stdout(out):
            toolbox.main()
        return out.getvalue()

    def test_version(self):
        out = io.StringIO()
        with self.assertRaises(SystemExit) as stop, contextlib.redirect_stdout(out):
            with mock.patch("sys.argv", ["tb", "--version"]):
                toolbox.main()
        self.assertEqual(stop.exception.code, 0)
        self.assertIn(__version__, out.getvalue())

    def test_language_is_saved(self):
        with tempfile.TemporaryDirectory() as tmp:
            with mock.patch.object(config, "CONFIG_FILE", os.path.join(tmp, "config.json")):
                self.run_tb("--lang", "es")
                self.assertEqual(config.load_config()["language"], "es")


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

    @unittest.skipUnless(sys.platform.startswith("win"), "Windows registry")
    def test_register_path_keeps_the_other_entries(self):
        import winreg
        target = r"C:\Mis cosas\Año d'Or\toolbox-cli"
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, self.TEST_KEY) as key:
            self.addCleanup(winreg.DeleteKey, winreg.HKEY_CURRENT_USER, self.TEST_KEY)
            with mock.patch.object(uninstall_deps, "ENV_KEY", self.TEST_KEY), \
                    mock.patch.object(uninstall_deps, "notify_environment_change"):
                self.assertEqual(install_deps.register_path(target), "ADDED")
                self.assertEqual(winreg.QueryValueEx(key, "Path")[0], target)

                winreg.SetValueEx(key, "Path", 0, winreg.REG_EXPAND_SZ, r"%USERPROFILE%\bin;")
                self.assertEqual(install_deps.register_path(target), "ADDED")
                self.assertEqual(install_deps.register_path(target), "EXISTS")
            self.assertEqual(winreg.QueryValueEx(key, "Path"),
                             (r"%USERPROFILE%\bin;" + target, winreg.REG_EXPAND_SZ))


if __name__ == "__main__":
    unittest.main()
