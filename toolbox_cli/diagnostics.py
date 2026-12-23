import importlib.util
import shutil
import sys

# Display name -> module to look for
PYTHON_PACKAGES = {
    "Pillow": "PIL",
    "PyMuPDF": "fitz",
    "python-docx": "docx",
    "python-pptx": "pptx",
    "pandas": "pandas",
    "openpyxl": "openpyxl",
    "xlrd": "xlrd",
    "markdown": "markdown",
}

def _is_installed(module):
    return importlib.util.find_spec(module) is not None

def _is_word_available():
    if not _is_installed("win32com"):
        return False
    import winreg
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"))
        return True
    except OSError:
        return False

def check_system_dependencies():
    """
    Check which external tools and Python libraries are available.
    It only looks for them: importing pandas just for this takes seconds.
    """
    ffmpeg_ok = shutil.which("ffmpeg") is not None
    if sys.platform.startswith("win"):
        office_ok = _is_word_available()
    else:
        office_ok = shutil.which("libreoffice") is not None
    python_deps = {name: _is_installed(module) for name, module in PYTHON_PACKAGES.items()}
    return ffmpeg_ok, office_ok, python_deps
