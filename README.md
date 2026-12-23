# 🛠️ Toolbox CLI (`tb`)

[![Python Version](https://img.shields.io/badge/python-3.8+-blue.svg)](https://www.python.org/)
[![PyPI](https://img.shields.io/pypi/v/local-toolbox-cli.svg)](https://pypi.org/project/local-toolbox-cli/)
[![Tests](https://github.com/AdrianRodriguezJorge/toolbox-cli/actions/workflows/tests.yml/badge.svg)](https://github.com/AdrianRodriguezJorge/toolbox-cli/actions/workflows/tests.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![Offline Ready](https://img.shields.io/badge/Offline-100%25-green.svg)](#)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20Linux%20%7C%20macOS-lightgrey.svg)](#)

**Toolbox CLI** is a powerful file conversion and compression toolbox written in Python. It is designed to automate the conversion and optimization of documents, spreadsheets, images, and videos locally on your machine.

Unlike traditional online web converters, **Toolbox CLI** processes all files locally on your machine. No data is ever uploaded to external servers, guaranteeing absolute confidentiality for your files and sensitive information.

---

## 🚀 Installation

You need [Python 3.8+](https://www.python.org/downloads/). Choose **one** of these two options.

### Option A: pipx (recommended, any system)

[pipx](https://pipx.pypa.io/) installs Toolbox CLI in its own environment, so it never conflicts with your other Python packages:

```bash
pipx install local-toolbox-cli
```

To update it later, run `pipx upgrade local-toolbox-cli`.

Don't have pipx? Run `python -m pip install --user pipx`, then `python -m pipx ensurepath`, and open a new terminal.

### Option B: installer script (Windows)

1. [Download the latest release](https://github.com/AdrianRodriguezJorge/toolbox-cli/releases/latest) and unzip it in a permanent folder, or clone the repository.
2. Double-click `install.bat`. It asks for your language, installs the dependencies in your global Python and adds the folder to your user `PATH`.

Do not move the folder afterwards: the `tb` command runs from it.

### Start using it

Open a **new** terminal in the folder that contains your files and run:

```bash
tb
```

| Command | What it does |
|---|---|
| `tb` | Opens the interactive menu |
| `tb --lang es` | Changes the language (`en` or `es`) |
| `tb --version` | Shows the installed version |
| `tb --help` | Shows the available options |

---

## 📂 Repository Directory Structure

Here is a quick overview of the files in the repository:

```text
toolbox-cli/
├── toolbox_cli/            # Main package containing all source code and helper scripts
│   ├── base.py             # Console rendering tools, file utility helpers, and BaseConverter
│   ├── config.py           # Language config file manager (JSON local storage)
│   ├── diagnostics.py      # Real-time checks for FFmpeg, MS Office COM, and Python packages
│   ├── i18n.py             # Dual-language translations (English & Spanish)
│   ├── install_deps.py     # Silent Python packages installer
│   ├── requirements.txt    # Python requirements manifest
│   ├── tools.py            # Implementation of the converter strategies
│   ├── plantuml.py         # PlantUML diagrams (tool 14)
│   └── toolbox.py          # Main CLI console runner interface
├── tests/                  # Automated tests
├── pyproject.toml          # Package metadata (pipx / pip installation)
├── install.bat             # Double-click script to install dependencies and register PATH
├── uninstall.bat           # Double-click script to remove from PATH and clean up
├── tb.cmd                  # Global CMD/PowerShell launcher alias (command 'tb')
├── LICENSE                 # Open-source MIT License terms
└── README.md               # User guide and documentation (this file)
```

---

## ✨ Key Features

* **🖥️ Interactive Console Interface**: A premium, responsive visual CLI menu built using the `rich` library.
* **📊 Live System Diagnostics**: Upon startup, a dynamic dashboard scans and reports the availability of external dependencies (such as FFmpeg and Microsoft Office COM) to let you know which tools are ready to use.
* **🔒 Microsoft Office COM Isolation**: Word (`.docx`) and PowerPoint (`.pptx`) conversions run in an isolated background COM layer. You can convert files without interfering with or closing other Office applications.
* **🛡️ Lockfile & Temp File Protection**: Automatically ignores OS and Office temporary/lock files (e.g., files starting with `~$`, `._`, `.tmp`, or `.~lock.`), preventing read errors.
* **📂 Smart Collision Resolution**: Output files will never overwrite existing files. If a filename collision is detected, the script automatically appends an incremental numeric suffix (e.g., `file_1.pdf`, `file_2.pdf`).
* **🌐 Offline by Design**: Requires no internet connection to run (PlantUML is downloaded once, only if you ask for it), making it ideal for highly secure corporate environments and air-gapped systems.

---

## 🛠️ Supported Tools & Formats

| # | Tool Name | Input Formats | Output Format | Key Features |
|---|-----------|---------------|---------------|--------------|
| **1** | **Word to PDF** | `.docx`, `.doc` | `.pdf` | Native Microsoft Office layout conversion. |
| **2** | **PDF to Word** | `.pdf` | `.docx` | Re-flowable layout construction using native MS Word COM. |
| **3** | **Word to Markdown** | `.docx`, `.doc` | `.md` | Paragraph styles and tables extraction to clean Markdown syntax. |
| **4** | **PowerPoint to Markdown** | `.pptx`, `.ppt` | `.md` | Slide text structure mapping (supports modern and legacy formats). |
| **5** | **PDF to Markdown** | `.pdf` | `.md` | Document structure heuristics preservation (headings, lists). |
| **6** | **Markdown to HTML** | `.md` | `.html` | Generates a premium responsive page with auto dark-mode, copy button, and SEO tags. |
| **7** | **Excel to CSV** | `.xlsx`, `.xls` | `.csv` (UTF-8) | Exports every worksheet in a workbook as an independent CSV file. |
| **8** | **CSV to Excel** | `.csv` | `.xlsx` | Compiles raw structured CSVs into a styled workbook. |
| **9** | **Image Converter** | `.png`, `.jpg`, `.webp`, `.bmp` | Multiple choices | Batch or single image format transposition. |
| **10**| **Image to ICO** | `.png`, `.jpg`, `.jpeg`, `.svg` | `.ico` (16px to 256px) | Smart square padding resizing to prevent image distortion. |
| **11**| **PDF to Images** | `.pdf` | Folder of `.png` | Every page at **300 or 400 DPI** in its own new folder. |
| **12**| **Image Compression** | `.png`, `.jpg`, `.webp` | Match Input | Space-saving adaptive compression (lossy and lossless modes). |
| **13**| **Video Compression** | `.mp4`, `.mkv`, `.avi`, `.mov`... | `.mp4` (H.264 / H.265) | Quality-targeted local compression using FFmpeg. |
| **14**| **PlantUML Diagram** | `.puml`, `.plantuml`, `.wsd` or pasted code | `.png`, `.svg`, `.txt` | 96 or 300 DPI images. A single result opens automatically. Graphviz is not needed. |

---

## ⚙️ System Requirements

To leverage the full capability of all tools:
1. **Microsoft Office** on Windows is required for Word ↔ PDF (tools 1 and 2) and for the old `.doc` and `.ppt` formats. On Linux and macOS, tools 1 and 2 use **LibreOffice** instead.
2. **FFmpeg** (Installed and added to your system's PATH) is required for video compression (tool 13). Get it from [ffmpeg.org](https://ffmpeg.org/).
3. **Java 11 or later** is required for PlantUML diagrams (tool 14). Get it from [adoptium.net](https://adoptium.net/). The first time, `tb` offers to download PlantUML itself (MIT edition, 18 MB) or to use a `.jar` file you already have.

---

## 📖 Usage Examples

After installation, you can use **Toolbox CLI** in the following ways:

### Basic Usage
Open your terminal in a folder with files and type:
```cmd
tb
```

This will launch the interactive menu where you can:
1. Select which conversion tool to use
2. Choose your input file(s)
3. Configure output options
4. Execute the conversion

### Batch Conversions
In the file list, type `2` for one file, `1,3` or `2-4` for several, `A` for all, or `0` to go back. Press `Ctrl+C` during a conversion to cancel it and return to the menu.

### Language Selection
The interface is available in English and Spanish. `install.bat` asks for it, and you can change it at any time with `tb --lang en` or `tb --lang es`.

---

## 🗑️ Uninstallation

**Installed with pipx:** run `pipx uninstall local-toolbox-cli`.

**Installed with `install.bat`:** run `uninstall.bat` from the installation folder. It removes the folder from your `PATH` and deletes your saved settings and the downloaded PlantUML. Then delete the folder and open a new terminal. The Python packages stay installed, because other programs may use them.

### Manual Uninstallation
If `uninstall.bat` does not work:

1. **Remove from PATH**:
   - Press `Win + X` and select "System"
   - Click "Advanced system settings" → "Environment Variables"
   - Under "User variables", select `PATH` and click "Edit"
   - Find and remove the Toolbox CLI installation folder path
   - Click "OK" to save changes

2. **Delete Installation Files**:
   - Simply delete the `toolbox-cli` folder from your system

3. **Clean up Configuration** (Optional):
   - Settings are stored in the `.toolbox_cli.json` file in your user folder
   - Delete it if you want to remove your saved language

4. **Restart Terminal**:
   - Close all terminal windows
   - Open a new terminal to verify the uninstallation

---

## 🔧 Troubleshooting

### Issue: `tb` command not recognized
**Solution**: 
- Ensure you opened a **NEW** terminal window after installation
- If you used pipx, run `pipx ensurepath` and open a new terminal
- If you used `install.bat`, verify that it completed successfully and that the installation folder is in your PATH

### Issue: Microsoft Office features not working
**Solution**:
- Ensure Microsoft Word or PowerPoint is installed locally on Windows
- Check the diagnostics dashboard when launching `tb` (it shows MS Office availability)
- Ensure no Office applications are currently using the file

### Issue: Video compression not working
**Solution**:
- Download and install FFmpeg from [ffmpeg.org](https://ffmpeg.org/)
- Add FFmpeg to your system PATH
- Restart the terminal after installation
- Verify with: `ffmpeg -version`

### Issue: PlantUML diagrams not working
**Solution**:
- Install Java 11 or later from [adoptium.net](https://adoptium.net/) and verify it with `java -version`
- Without an Internet connection, download the `.jar` file from [PlantUML](https://plantuml.com/download) on another computer and choose "I already have the .jar file"

### Issue: File conversion fails with permission error
**Solution**:
- Check that you have write permissions in the current directory
- Ensure files are not locked by another application
- The tool automatically skips temporary/lock files (those starting with `~$`, `._`, `.tmp`, or `.~lock.`)

### Issue: Uninstall script fails to remove PATH
**Solution**:
- Run the uninstall script as Administrator
- Check if the PATH variable contains the installation directory (manually review in Environment Variables)
- If issues persist, use the Manual Uninstallation method

---

## 📝 License

This project is licensed under the MIT License. See the `LICENSE` file for details.

---

## 🤝 Contributing

Contributions are welcome! If you'd like to:
- Report bugs or issues
- Suggest new features
- Improve documentation
- Add new conversion tools

Run the tests before opening a pull request: `python -m unittest discover tests`

Please feel free to open an issue or submit a pull request. For major changes, please discuss them in an issue first.

---

## 💡 Tips & Best Practices

- **Batch Processing**: The tool supports converting multiple files at once, which is more efficient than processing them individually.
- **Disk Space**: For video compression, ensure you have enough disk space for temporary processing files.
- **Original Files**: The tool never modifies your original files. All conversions are saved as new files.
- **Performance**: For large files (especially videos), the conversion may take some time. This varies depending on your hardware.
- **Offline Security**: No internet connection needed means your sensitive documents, spreadsheets, and media never leave your computer.

---

**Made with ❤️ by Adrian Rodriguez Jorge**
