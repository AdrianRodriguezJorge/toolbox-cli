# 🛠️ Toolbox CLI (`tb`)

[![PyPI](https://img.shields.io/pypi/v/local-toolbox-cli.svg)](https://pypi.org/project/local-toolbox-cli/)
[![Python Version](https://img.shields.io/badge/python-3.8+-blue.svg)](https://www.python.org/)
[![Tests](https://github.com/AdrianRodriguezJorge/toolbox-cli/actions/workflows/tests.yml/badge.svg)](https://github.com/AdrianRodriguezJorge/toolbox-cli/actions/workflows/tests.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://github.com/AdrianRodriguezJorge/toolbox-cli/blob/main/LICENSE)

Convert and compress documents, spreadsheets, images, videos and diagrams from your terminal, with a simple menu in English or Spanish.

- **Private:** your files are processed on your computer and are never uploaded.
- **Safe:** your original files are never modified, and existing files are never overwritten. If `report.pdf` exists, the result is `report_1.pdf`.
- **Clear:** the menu shows how many files each tool can use in the current folder, and whether FFmpeg, Office and Java are available.

---

## 🚀 Installation

You need [Python 3.8+](https://www.python.org/downloads/). Choose **one** of these two options.

### Option A: pipx (recommended, any system)

[pipx](https://pipx.pypa.io/) installs Toolbox CLI in its own environment, so it never conflicts with your other Python packages:

```bash
pipx install local-toolbox-cli
```

Don't have pipx? Run `python -m pip install --user pipx`, then `python -m pipx ensurepath`, and open a new terminal.

### Option B: installer script (Windows)

1. [Download the latest release](https://github.com/AdrianRodriguezJorge/toolbox-cli/releases/latest) and unzip it in a permanent folder, or clone the repository.
2. Double-click `install.bat`. It asks for your language, installs the dependencies in your global Python and adds the folder to your user `PATH`.

Do not move the folder afterwards: the `tb` command runs from it.

---

## 📖 Usage

Open a **new** terminal in the folder that contains your files and run:

```bash
tb
```

1. Type the number of a tool.
2. Choose the files: `2` for one, `1,3` or `2-4` for several, `A` for all, or `0` to go back.
3. Answer the questions of the tool, if it has any. Press Enter to accept the value in brackets.

The results are saved in the same folder. Press `Ctrl+C` during a conversion to cancel it and return to the menu.

| Command | What it does |
|---|---|
| `tb` | Opens the interactive menu |
| `tb --lang es` | Changes the language (`en` or `es`) |
| `tb --version` | Shows the installed version |
| `tb --help` | Shows the available options |

---

## 🧰 Tools

| # | Tool | Input | Output | Details |
|---|------|-------|--------|---------|
| **1** | **Word to PDF** | `.docx`, `.doc` | `.pdf` | Uses Microsoft Word, so the layout is kept. |
| **2** | **PDF to Word** | `.pdf` | `.docx` | Editable document. |
| **3** | **Word to Markdown** | `.docx`, `.doc` | `.md` | Keeps headings, lists and tables. |
| **4** | **PowerPoint to Markdown** | `.pptx`, `.ppt` | `.md` | Text of every slide. |
| **5** | **PDF to Markdown** | `.pdf` | `.md` | Detects headings and lists. |
| **6** | **Markdown to HTML** | `.md` | `.html` | Styled page with dark mode and a copy button for code. |
| **7** | **Excel to CSV** | `.xlsx`, `.xls` | `.csv` | One UTF-8 file per worksheet. |
| **8** | **CSV to Excel** | `.csv` | `.xlsx` | Keeps leading zeros, such as `007`. |
| **9** | **Image Converter** | `.png`, `.jpg`, `.webp`, `.bmp` | Another image format | |
| **10** | **Image to ICO** | `.png`, `.jpg`, `.svg` | `.ico` | Sizes from 16 to 256 px, without distortion. |
| **11** | **PDF to Images** | `.pdf` | Folder of `.png` | 300 or 400 DPI. |
| **12** | **Image Compression** | `.png`, `.jpg`, `.webp` | Same format | With or without quality loss. JPG always loses some. |
| **13** | **Video Compression** | `.mp4`, `.mkv`, `.avi`, `.mov`, `.wmv`, `.flv`, `.3gp`, `.webm` | `.mp4` | H.264 or H.265. |
| **14** | **PlantUML Diagram** | `.puml`, `.plantuml`, `.wsd` or pasted code | `.png`, `.svg`, `.txt` | Images at 96 or 300 DPI. A single result opens automatically. |

### What some tools need

Most tools work right after the installation. These need another program:

| Program | Needed for |
|---|---|
| **Microsoft Office** (Windows) | Tools 1 and 2, and the old `.doc` and `.ppt` formats |
| **[LibreOffice](https://www.libreoffice.org/)** (Linux and macOS) | Tools 1 and 2 |
| **[FFmpeg](https://ffmpeg.org/)**, available in your `PATH` | Tool 13 |
| **[Java 11 or later](https://adoptium.net/)** | Tool 14 |

**PlantUML:** the first time you use tool 14, `tb` offers to download PlantUML from GitHub (MIT edition, 18 MB) or to use a `.jar` file you already have. That download is the only time `tb` uses the Internet. Graphviz is not needed.

---

## 🔄 Update

- **pipx:** run `pipx upgrade local-toolbox-cli`.
- **ZIP:** replace the contents of the folder with the [latest release](https://github.com/AdrianRodriguezJorge/toolbox-cli/releases/latest) and run `install.bat` again.
- **Cloned repository:** run `git pull` and then `install.bat`.

---

## 🗑️ Uninstall

**Installed with pipx:** run `pipx uninstall local-toolbox-cli`. Then, if you want, delete these two items from your user folder:
- `.toolbox_cli.json`: your settings.
- `.toolbox_cli`: the downloaded PlantUML.

**Installed with `install.bat`:** run `uninstall.bat` from the installation folder. It removes the folder from your `PATH` and deletes your settings and the downloaded PlantUML. Then delete the folder and open a new terminal. The Python packages stay installed, because other programs may use them.

If `uninstall.bat` does not work, search for "environment variables" in the Start menu, edit `Path` under your user variables and remove the folder of Toolbox CLI. Then delete the folder and the two items above.

---

## 🔧 Troubleshooting

**`tb` is not recognized**
- Open a **new** terminal after the installation.
- With pipx, run `pipx ensurepath` and open a new terminal.
- With `install.bat`, run it again and check that it finishes without errors.

**A Word or PowerPoint conversion fails**
- Check that the menu shows Office as available.
- Close the file if it is open in another program.

**Video compression does not work**
- Check that `ffmpeg -version` works in a new terminal. If it does not, add FFmpeg to your `PATH`.

**PlantUML diagrams do not work**
- Check that `java -version` shows version 11 or later.
- If the download is cut, `tb` continues where it was. If it still fails, try again later.
- Without an Internet connection, download the `.jar` file from [PlantUML](https://plantuml.com/download) on another computer and choose "I already have the .jar file".

**Permission error**
- Check that you can create files in the current folder and that the file is not open in another program.

Something else? [Open an issue](https://github.com/AdrianRodriguezJorge/toolbox-cli/issues).

---

## 🤝 Contributing

Issues and pull requests are welcome. For major changes, please open an issue first.

```text
toolbox-cli/
├── toolbox_cli/            # The package
│   ├── toolbox.py          # Menu and command line options
│   ├── tools.py            # Tools 1 to 13
│   ├── plantuml.py         # Tool 14
│   ├── base.py             # Questions, messages, file names and the base class of the tools
│   ├── i18n.py             # Texts in English and Spanish
│   ├── config.py           # Saved settings
│   ├── diagnostics.py      # Detection of FFmpeg, Office and Python packages
│   ├── install_deps.py     # Used by install.bat
│   ├── uninstall_deps.py   # Used by uninstall.bat
│   └── requirements.txt    # Dependencies
├── tests/                  # Automated tests
├── .github/workflows/      # Tests on Windows and Linux, and publication on PyPI
├── pyproject.toml          # Package metadata
├── setup.cfg               # License of the package
├── install.bat             # Windows installer
├── uninstall.bat           # Windows uninstaller
└── tb.cmd                  # The tb command when installed with install.bat
```

Install the dependencies and run the tests before opening a pull request:

```bash
python -m pip install -r toolbox_cli/requirements.txt
python -m unittest discover tests
```

Tests that need a program you don't have, such as Office or FFmpeg, are skipped.

---

## 📝 License

[MIT](https://github.com/AdrianRodriguezJorge/toolbox-cli/blob/main/LICENSE). Made by Adrián Rodríguez Jorge.
