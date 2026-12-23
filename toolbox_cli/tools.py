import datetime
import io
import os
import sys
import subprocess
import shutil
import re
import tempfile
from .base import (
    BaseConverter,
    get_matching_files,
    get_unique_output_path,
    get_unique_dir_path,
    select_files_to_convert,
    print_info,
    print_success,
    print_error,
    ask
)
from .i18n import get_text
from .plantuml import PlantumlConverter


def _size_change(orig_size, new_size):
    """Describe how much smaller or larger the new file is."""
    pct = (1 - new_size / orig_size) * 100
    return get_text("size_smaller" if pct >= 0 else "size_larger", pct=f"{abs(pct):.1f}")


def _upgrade_legacy_file(filename, temp_dir):
    """Save a .doc or .ppt file as .docx or .pptx in temp_dir using Office. Returns the new path."""
    import win32com.client
    source = os.path.abspath(filename)
    name, ext = os.path.splitext(os.path.basename(filename))
    target = os.path.join(temp_dir, name + ext.lower() + "x")

    if ext.lower() == ".doc":
        word = win32com.client.DispatchEx("Word.Application")
        try:
            doc = word.Documents.Open(source, ReadOnly=True)
            doc.SaveAs2(target, FileFormat=16)  # 16 = wdFormatXMLDocument
            doc.Close(False)
        finally:
            word.Quit()
    else:
        # PowerPoint only runs once: this may be the window the user is working in
        powerpoint = win32com.client.DispatchEx("PowerPoint.Application")
        in_use = bool(powerpoint.Visible)
        try:
            pres = powerpoint.Presentations.Open(source, ReadOnly=True, WithWindow=False)
            pres.SaveAs(target, 24)  # 24 = ppSaveAsOpenXMLPresentation
            pres.Close()
        finally:
            if not in_use:
                powerpoint.Quit()
    return target


def _convert_with_libreoffice(filename, output_filter, output_path, options=()):
    """Convert with LibreOffice in a temporary folder, so no existing file is overwritten."""
    with tempfile.TemporaryDirectory() as temp_dir:
        cmd = ["libreoffice", "--headless", *options, "--convert-to", output_filter, "--outdir", temp_dir, filename]
        subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        # LibreOffice exits with 0 even when it could not convert the file
        results = os.listdir(temp_dir)
        if not results:
            raise RuntimeError(get_text("err_libre_output"))
        shutil.move(os.path.join(temp_dir, results[0]), output_path)


def _open_image(filename):
    """Open an image with Pillow, rasterizing SVG files first (Pillow cannot read them)."""
    from PIL import Image
    if os.path.splitext(filename)[1].lower() != ".svg":
        return Image.open(filename)

    import fitz  # PyMuPDF
    with fitz.open(filename) as doc:
        page = doc[0]
        zoom = 256 / max(page.rect.width, page.rect.height)
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=True)
        return Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGBA")


def _read_csv(filename):
    """
    Read a CSV detecting its encoding and delimiter. Columns become numeric only when
    no information is lost, so values like '00123' or long IDs are kept as text.
    """
    import pandas as pd

    with open(filename, "rb") as f:
        raw = f.read()
    for encoding in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue

    # The header decides the delimiter; quoted names may contain any character
    header = next((line for line in text.splitlines() if line.strip()), "")
    header = re.sub(r'"[^"]*"', "", header)
    delimiter = max(",;\t|", key=header.count)

    df = pd.read_csv(io.StringIO(text), sep=delimiter, dtype=str)
    for col in df.columns:
        values = df[col].dropna().str.strip()
        if values.empty:
            continue
        is_number = values.str.fullmatch(r"-?(0|[1-9]\d*)(\.\d+)?([eE][+-]\d+)?").all()
        # Excel only keeps 15 significant digits
        has_long_int = values.str.fullmatch(r"-?\d{16,}").any()
        if is_number and not has_long_int:
            df[col] = pd.to_numeric(df[col])
        elif values.str.lower().isin(["true", "false"]).all():
            df[col] = df[col].str.strip().str.lower().map({"true": True, "false": False})
    return df

# ==========================================
# 1. Image to ICO Converter
# ==========================================
class ImageToIcoConverter(BaseConverter):
    @property
    def id(self) -> int:
        return 10

    @property
    def name(self) -> str:
        return get_text("t_img_to_ico")

    @property
    def input_extensions(self) -> list:
        return [".png", ".jpg", ".jpeg", ".svg"]

    @property
    def output_extension_desc(self) -> str:
        return "ICO"

    def convert(self, files: list) -> tuple:
        selected_files = select_files_to_convert(files, self.name)
        if not selected_files:
            return 0, 0

        try:
            from PIL import Image
        except ImportError:
            print_error(get_text("err_missing_lib", lib="Pillow"))
            return 0, len(selected_files)

        success_count = 0
        fail_count = 0

        for filename in selected_files:
            try:
                output_path = get_unique_output_path(filename, ".ico")
                print_info(get_text("status_converting", input=filename, output=os.path.basename(output_path)))
                
                img = _open_image(filename)
                
                # Create a square canvas to avoid distortion
                width, height = img.size
                max_dim = max(width, height)
                square_img = Image.new("RGBA", (max_dim, max_dim), (0, 0, 0, 0))
                
                # Center the original image
                offset_x = (max_dim - width) // 2
                offset_y = (max_dim - height) // 2
                square_img.paste(img, (offset_x, offset_y))
                
                # Save as ICO with standard sizes
                icon_sizes = [(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
                square_img.save(output_path, format="ICO", sizes=icon_sizes)
                
                print_success(get_text("status_converted", output=os.path.basename(output_path)))
                success_count += 1
            except Exception as e:
                print_error(get_text("err_general", file=filename, e=e))
                fail_count += 1

        return success_count, fail_count


# ==========================================
# 3. PDF to Markdown Converter
# ==========================================
class PdfToMarkdownConverter(BaseConverter):
    @property
    def id(self) -> int:
        return 5

    @property
    def name(self) -> str:
        return get_text("t_pdf_to_md")

    @property
    def input_extensions(self) -> list:
        return [".pdf"]

    @property
    def output_extension_desc(self) -> str:
        return "MD"

    def convert(self, files: list) -> tuple:
        selected_files = select_files_to_convert(files, self.name)
        if not selected_files:
            return 0, 0

        try:
            import fitz
        except ImportError:
            print_error(get_text("err_missing_lib", lib="PyMuPDF (fitz)"))
            return 0, len(selected_files)

        success_count = 0
        fail_count = 0

        for filename in selected_files:
            try:
                output_path = get_unique_output_path(filename, ".md")
                print_info(get_text("status_converting", input=filename, output=os.path.basename(output_path)))
                
                doc = fitz.open(filename)
                markdown_lines = []
                
                list_item = re.compile(r"^(?:[-*+•]|\d+[.)])\s+(?=\S)")
                
                # Add titles and metadata structure
                markdown_lines.append(f"# {os.path.splitext(filename)[0]}")
                markdown_lines.append("\n---\n")
                
                for page_num in range(len(doc)):
                    page = doc.load_page(page_num)
                    text = page.get_text("text")
                    
                    markdown_lines.append(f"\n## Page {page_num + 1}\n")
                    
                    # Heuristics for clean structure formatting
                    lines = text.split("\n")
                    for line in lines:
                        cleaned = line.strip()
                        if not cleaned:
                            continue
                        
                        # Detect potential headings (capitalized, short)
                        if len(cleaned) < 60 and cleaned.isupper() and not cleaned.endswith((".", ",", ";")):
                            markdown_lines.append(f"\n### {cleaned}\n")
                        # Detect list items ("- text", "1. text"), but not plain numbers such as "3.5 kg"
                        elif list_item.match(cleaned):
                            markdown_lines.append(f"\n* {list_item.sub('', cleaned)}")
                        else:
                            markdown_lines.append(cleaned)
                    
                    markdown_lines.append("\n")
                
                doc.close()
                
                with open(output_path, "w", encoding="utf-8") as f:
                    f.write("\n".join(markdown_lines))
                    
                print_success(get_text("status_converted", output=os.path.basename(output_path)))
                success_count += 1
            except Exception as e:
                print_error(get_text("err_general", file=filename, e=e))
                fail_count += 1

        return success_count, fail_count


# ==========================================
# 4. PowerPoint to Markdown Converter
# ==========================================
class PptToMarkdownConverter(BaseConverter):
    @property
    def id(self) -> int:
        return 4

    @property
    def name(self) -> str:
        return get_text("t_ppt_to_md")

    @property
    def input_extensions(self) -> list:
        return [".pptx", ".ppt"]

    @property
    def output_extension_desc(self) -> str:
        return "MD"

    def convert(self, files: list) -> tuple:
        selected_files = select_files_to_convert(files, self.name)
        if not selected_files:
            return 0, 0

        try:
            from pptx import Presentation
        except ImportError:
            print_error(get_text("err_missing_lib", lib="python-pptx"))
            return 0, len(selected_files)

        success_count = 0
        fail_count = 0

        for filename in selected_files:
            # Check legacy vs modern ppt format
            _, ext = os.path.splitext(filename)
            pptx_filename = filename
            temp_dir = None
            
            # Convert the legacy format first, using Office
            if ext.lower() == ".ppt":
                if sys.platform.startswith('win'):
                    temp_dir = tempfile.mkdtemp()
                    try:
                        print_info(get_text("status_legacy", file=filename))
                        pptx_filename = _upgrade_legacy_file(filename, temp_dir)
                    except Exception as e:
                        shutil.rmtree(temp_dir, ignore_errors=True)
                        print_error(get_text("err_general", file=filename, e=e))
                        fail_count += 1
                        continue
                else:
                    print_error(get_text("err_legacy_os", ext=".ppt"))
                    fail_count += 1
                    continue

            try:
                output_path = get_unique_output_path(filename, ".md")
                print_info(get_text("status_converting", input=filename, output=os.path.basename(output_path)))
                
                prs = Presentation(pptx_filename)
                markdown_lines = []
                markdown_lines.append(f"# Presentation: {os.path.splitext(filename)[0]}")
                markdown_lines.append("\n---\n")
                
                for slide_num, slide in enumerate(prs.slides, 1):
                    markdown_lines.append(f"\n## Slide {slide_num}\n")
                    
                    # Extract text from slide shapes
                    for shape in slide.shapes:
                        if hasattr(shape, "text") and shape.text.strip():
                            text = shape.text.strip()
                            # If shape is slide title
                            if shape == slide.shapes[0] or "Title" in shape.name:
                                markdown_lines.append(f"### {text}\n")
                            else:
                                markdown_lines.append(text)
                    
                    markdown_lines.append("\n---\n")
                
                with open(output_path, "w", encoding="utf-8") as f:
                    f.write("\n".join(markdown_lines))
                    
                print_success(get_text("status_converted", output=os.path.basename(output_path)))
                success_count += 1
            except Exception as e:
                print_error(get_text("err_general", file=filename, e=e))
                fail_count += 1
            finally:
                if temp_dir:
                    shutil.rmtree(temp_dir, ignore_errors=True)

        return success_count, fail_count


# ==========================================
# 5. Word to Markdown Converter
# ==========================================
class DocxToMarkdownConverter(BaseConverter):
    @property
    def id(self) -> int:
        return 3

    @property
    def name(self) -> str:
        return get_text("t_docx_to_md")

    @property
    def input_extensions(self) -> list:
        return [".docx", ".doc"]

    @property
    def output_extension_desc(self) -> str:
        return "MD"

    @staticmethod
    def _table_to_markdown(table):
        rows = [[cell.text.strip().replace("|", "\\|").replace("\n", "<br>") for cell in row.cells] for row in table.rows]
        if not rows:
            return []
        lines = ["| " + " | ".join(cells) + " |" for cells in rows]
        lines.insert(1, "| " + " | ".join(["---"] * len(rows[0])) + " |")
        return [""] + lines + [""]

    def convert(self, files: list) -> tuple:
        selected_files = select_files_to_convert(files, self.name)
        if not selected_files:
            return 0, 0

        try:
            from docx import Document
            from docx.table import Table
            from docx.text.paragraph import Paragraph
        except ImportError:
            print_error(get_text("err_missing_lib", lib="python-docx"))
            return 0, len(selected_files)

        success_count = 0
        fail_count = 0

        for filename in selected_files:
            _, ext = os.path.splitext(filename)
            docx_filename = filename
            temp_dir = None
            
            # Convert the legacy format first, using Office
            if ext.lower() == ".doc":
                if sys.platform.startswith('win'):
                    temp_dir = tempfile.mkdtemp()
                    try:
                        print_info(get_text("status_legacy", file=filename))
                        docx_filename = _upgrade_legacy_file(filename, temp_dir)
                    except Exception as e:
                        shutil.rmtree(temp_dir, ignore_errors=True)
                        print_error(get_text("err_general", file=filename, e=e))
                        fail_count += 1
                        continue
                else:
                    print_error(get_text("err_legacy_os", ext=".doc"))
                    fail_count += 1
                    continue

            try:
                output_path = get_unique_output_path(filename, ".md")
                print_info(get_text("status_converting", input=filename, output=os.path.basename(output_path)))
                
                doc = Document(docx_filename)
                markdown_lines = []
                
                # Title metadata
                markdown_lines.append(f"# Document: {os.path.splitext(filename)[0]}")
                markdown_lines.append("\n---\n")
                
                # Walk the body so tables stay where they are in the document
                for element in doc.element.body.iterchildren():
                    if element.tag.endswith("}tbl"):
                        markdown_lines.extend(self._table_to_markdown(Table(element, doc)))
                        continue
                    if not element.tag.endswith("}p"):
                        continue
                    p = Paragraph(element, doc)
                    style = p.style.name.lower()
                    text = p.text.strip()
                    if not text:
                        continue
                    
                    if "heading 1" in style:
                        markdown_lines.append(f"\n# {text}\n")
                    elif "heading 2" in style:
                        markdown_lines.append(f"\n## {text}\n")
                    elif "heading 3" in style:
                        markdown_lines.append(f"\n### {text}\n")
                    elif "list bullet" in style:
                        markdown_lines.append(f"* {text}")
                    elif "list number" in style:
                        markdown_lines.append(f"1. {text}")
                    else:
                        markdown_lines.append(text)
                
                with open(output_path, "w", encoding="utf-8") as f:
                    f.write("\n".join(markdown_lines))
                    
                print_success(get_text("status_converted", output=os.path.basename(output_path)))
                success_count += 1
            except Exception as e:
                print_error(get_text("err_general", file=filename, e=e))
                fail_count += 1
            finally:
                if temp_dir:
                    shutil.rmtree(temp_dir, ignore_errors=True)

        return success_count, fail_count


# ==========================================
# 6. Excel to CSV Converter
# ==========================================
class ExcelToCsvConverter(BaseConverter):
    @property
    def id(self) -> int:
        return 7

    @property
    def name(self) -> str:
        return get_text("t_xls_to_csv")

    @property
    def input_extensions(self) -> list:
        return [".xlsx", ".xls"]

    @property
    def output_extension_desc(self) -> str:
        return "CSV"

    def convert(self, files: list) -> tuple:
        selected_files = select_files_to_convert(files, self.name)
        if not selected_files:
            return 0, 0

        try:
            import pandas as pd
        except ImportError:
            print_error(get_text("err_missing_lib", lib="pandas"))
            return 0, len(selected_files)

        success_count = 0
        fail_count = 0

        for filename in selected_files:
            try:
                print_info(get_text("status_reading", file=filename))
                name, _ = os.path.splitext(filename)
                with pd.ExcelFile(filename) as excel_file:
                    for sheet_name in excel_file.sheet_names:
                        # Keep the stored values: pandas would turn the text "00123" into 123
                        df = excel_file.parse(sheet_name, dtype=object)
                        for col in df.columns:
                            values = df[col].dropna()
                            if len(values) and all(isinstance(v, datetime.datetime) for v in values):
                                df[col] = pd.to_datetime(df[col])  # written without 00:00:00
                        # Clean sheet name for filename compatibility
                        clean_sheet = re.sub(r'[\\/*?:\[\]]', "_", sheet_name)
                        csv_filename = f"{name}_{clean_sheet}.csv"
                        output_path = get_unique_output_path(csv_filename, ".csv")
                    
                        df.to_csv(output_path, index=False, encoding="utf-8")
                        print_success(get_text("status_converted", output=os.path.basename(output_path)))

                success_count += 1
            except Exception as e:
                print_error(get_text("err_general", file=filename, e=e))
                fail_count += 1

        return success_count, fail_count


# ==========================================
# 7. CSV to Excel Converter
# ==========================================
class CsvToExcelConverter(BaseConverter):
    @property
    def id(self) -> int:
        return 8

    @property
    def name(self) -> str:
        return get_text("t_csv_to_xls")

    @property
    def input_extensions(self) -> list:
        return [".csv"]

    @property
    def output_extension_desc(self) -> str:
        return "XLSX"

    def convert(self, files: list) -> tuple:
        selected_files = select_files_to_convert(files, self.name)
        if not selected_files:
            return 0, 0

        try:
            import pandas as pd
        except ImportError:
            print_error(get_text("err_missing_lib", lib="pandas"))
            return 0, len(selected_files)

        success_count = 0
        fail_count = 0

        for filename in selected_files:
            try:
                output_path = get_unique_output_path(filename, ".xlsx")
                print_info(get_text("status_converting", input=filename, output=os.path.basename(output_path)))
                
                df = _read_csv(filename)
                
                # Write to Excel format using openpyxl engine
                with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
                    df.to_excel(writer, sheet_name="Data", index=False)
                    
                print_success(get_text("status_converted", output=os.path.basename(output_path)))
                success_count += 1
            except Exception as e:
                print_error(get_text("err_general", file=filename, e=e))
                fail_count += 1

        return success_count, fail_count


# ==========================================
# 8. Markdown to HTML Converter
# ==========================================
class MarkdownToHtmlConverter(BaseConverter):
    @property
    def id(self) -> int:
        return 6

    @property
    def name(self) -> str:
        return get_text("t_md_to_html")

    @property
    def input_extensions(self) -> list:
        return [".md"]

    @property
    def output_extension_desc(self) -> str:
        return "HTML"

    def convert(self, files: list) -> tuple:
        selected_files = select_files_to_convert(files, self.name)
        if not selected_files:
            return 0, 0

        try:
            import markdown
        except ImportError:
            print_error(get_text("err_missing_lib", lib="markdown"))
            return 0, len(selected_files)

        success_count = 0
        fail_count = 0

        # Premium CSS stylesheet with responsive layout, code copy button, and auto dark-mode
        premium_css = """
        :root {
            --bg-color: #f8fafc;
            --text-color: #1e293b;
            --card-bg: #ffffff;
            --primary-color: #2563eb;
            --code-bg: #0f172a;
            --border-color: #e2e8f0;
            --header-bg: #ffffff;
        }
        @media (prefers-color-scheme: dark) {
            :root {
                --bg-color: #0f172a;
                --text-color: #f1f5f9;
                --card-bg: #1e293b;
                --primary-color: #3b82f6;
                --code-bg: #020617;
                --border-color: #334155;
                --header-bg: #1e293b;
            }
        }
        body {
            font-family: 'Inter', -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
            background-color: var(--bg-color);
            color: var(--text-color);
            line-height: 1.7;
            margin: 0;
            padding: 0;
        }
        .container {
            max-width: 800px;
            margin: 40px auto;
            padding: 40px;
            background-color: var(--card-bg);
            border-radius: 12px;
            box-shadow: 0 10px 15px -3px rgba(0, 0, 0, 0.1), 0 4px 6px -4px rgba(0, 0, 0, 0.1);
            border: 1px solid var(--border-color);
        }
        h1, h2, h3 {
            color: var(--primary-color);
            margin-top: 1.5em;
        }
        h1 {
            font-size: 2.25rem;
            border-bottom: 2px solid var(--border-color);
            padding-bottom: 0.3em;
        }
        a {
            color: var(--primary-color);
            text-decoration: none;
        }
        a:hover {
            text-decoration: underline;
        }
        pre {
            background-color: var(--code-bg);
            color: #f8f8f2;
            padding: 1.25em;
            border-radius: 8px;
            overflow-x: auto;
            position: relative;
        }
        code {
            font-family: 'Fira Code', 'Courier New', Courier, monospace;
            font-size: 0.9em;
        }
        .copy-btn {
            position: absolute;
            top: 10px;
            right: 10px;
            background-color: var(--primary-color);
            color: white;
            border: none;
            border-radius: 4px;
            padding: 5px 10px;
            font-size: 0.75rem;
            cursor: pointer;
            opacity: 0.6;
            transition: opacity 0.2s;
        }
        .copy-btn:hover {
            opacity: 1;
        }
        table {
            width: 100%;
            border-collapse: collapse;
            margin: 1.5em 0;
        }
        th, td {
            border: 1px solid var(--border-color);
            padding: 12px;
            text-align: left;
        }
        th {
            background-color: var(--primary-color);
            color: white;
        }
        tr:nth-child(even) {
            background-color: var(--bg-color);
        }
        """

        premium_js = """
        document.querySelectorAll('pre').forEach((preBlock) => {
            const button = document.createElement('button');
            button.className = 'copy-btn';
            button.textContent = 'Copy';
            preBlock.appendChild(button);
            
            button.addEventListener('click', () => {
                const code = preBlock.querySelector('code');
                const text = code ? code.innerText : preBlock.innerText.replace('Copy', '').trim();
                
                navigator.clipboard.writeText(text).then(() => {
                    button.textContent = 'Copied!';
                    setTimeout(() => {
                        button.textContent = 'Copy';
                    }, 2000);
                });
            });
        });
        """

        for filename in selected_files:
            try:
                output_path = get_unique_output_path(filename, ".html")
                print_info(get_text("status_converting", input=filename, output=os.path.basename(output_path)))
                
                with open(filename, "r", encoding="utf-8") as f:
                    md_text = f.read()
                    
                # Convert Markdown text to HTML body
                html_body = markdown.markdown(md_text, extensions=["extra", "tables", "codehilite"])
                
                page_title = os.path.splitext(filename)[0]
                
                # Formulate structural premium html markup
                full_html = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{page_title}</title>
    <meta name="description" content="Generated from {filename} by Toolbox CLI.">
    <style>
        {premium_css}
    </style>
</head>
<body>
    <div class="container">
        {html_body}
    </div>
    <script>
        {premium_js}
    </script>
</body>
</html>
"""
                with open(output_path, "w", encoding="utf-8") as f:
                    f.write(full_html)
                    
                print_success(get_text("status_converted", output=os.path.basename(output_path)))
                success_count += 1
            except Exception as e:
                print_error(get_text("err_general", file=filename, e=e))
                fail_count += 1

        return success_count, fail_count


# ==========================================
# 9. General Image Format Converter
# ==========================================
class ImageConverter(BaseConverter):
    @property
    def id(self) -> int:
        return 9

    @property
    def name(self) -> str:
        return get_text("t_img_conv")

    @property
    def input_extensions(self) -> list:
        return [".png", ".jpg", ".jpeg", ".webp", ".bmp"]

    @property
    def output_extension_desc(self) -> str:
        return get_text("out_other")

    def convert(self, files: list) -> tuple:
        selected_files = select_files_to_convert(files, self.name)
        if not selected_files:
            return 0, 0

        # Ask target format
        print()
        target_ext = "." + ask(get_text("img_conv_prompt"), ["png", "jpg", "webp", "bmp"])
        
        try:
            from PIL import Image
        except ImportError:
            print_error(get_text("err_missing_lib", lib="Pillow"))
            return 0, len(selected_files)

        success_count = 0
        fail_count = 0

        for filename in selected_files:
            try:
                output_path = get_unique_output_path(filename, target_ext)
                print_info(get_text("status_converting", input=filename, output=os.path.basename(output_path)))
                
                img = Image.open(filename)
                
                # Handle color profiles and alpha channel for JPG conversion
                if target_ext == ".jpg" and img.mode in ("RGBA", "LA", "P"):
                    background = Image.new("RGB", img.size, (255, 255, 255))
                    # Mask alpha paste
                    if img.mode == "RGBA":
                        background.paste(img, mask=img.split()[3])
                    else:
                        background.paste(img.convert("RGBA"), mask=img.convert("RGBA").split()[3])
                    img = background
                elif img.mode != "RGBA" and target_ext in (".png", ".webp"):
                    img = img.convert("RGBA")
                    
                img.save(output_path)
                print_success(get_text("status_converted", output=os.path.basename(output_path)))
                success_count += 1
            except Exception as e:
                print_error(get_text("err_general", file=filename, e=e))
                fail_count += 1

        return success_count, fail_count


# ==========================================
# 10. Intelligent Image Compression
# ==========================================
class ImageCompressionConverter(BaseConverter):
    @property
    def id(self) -> int:
        return 12

    @property
    def name(self) -> str:
        return get_text("t_img_comp")

    @property
    def input_extensions(self) -> list:
        return [".png", ".jpg", ".jpeg", ".webp"]

    @property
    def output_extension_desc(self) -> str:
        return get_text("out_same")

    def convert(self, files: list) -> tuple:
        selected_files = select_files_to_convert(files, self.name)
        if not selected_files:
            return 0, 0

        # JPG is always lossy, so lossless compression is only offered for other formats
        def is_jpg(name):
            return name.lower().endswith((".jpg", ".jpeg"))

        print()
        if all(is_jpg(f) for f in selected_files):
            mode = ask(get_text("img_comp_prompt_jpg"), ["2", "3"], default="2")
        else:
            mode = ask(get_text("img_comp_prompt"), ["1", "2", "3"], default="2")

        if mode == "1":
            quality = 100  # Lossless
        elif mode == "2":
            quality = 65   # High compression
        else:
            quality = int(ask(get_text("img_quality_prompt"), [str(i) for i in range(1, 101)], default="85"))

        try:
            from PIL import Image
        except ImportError:
            print_error(get_text("err_missing_lib", lib="Pillow"))
            return 0, len(selected_files)

        success_count = 0
        fail_count = 0

        for filename in selected_files:
            try:
                if mode == "1" and is_jpg(filename):
                    print_info(get_text("img_skip_jpg", file=filename))
                    continue

                name, ext = os.path.splitext(filename)
                output_path = get_unique_output_path(f"{name}_compressed{ext}", ext.lower())
                print_info(get_text("status_converting", input=filename, output=os.path.basename(output_path)))
                
                img = Image.open(filename)
                
                # Check extension and save using specific compression engines
                if ext.lower() in (".jpg", ".jpeg"):
                    img.save(output_path, "JPEG", quality=quality, optimize=True)
                elif ext.lower() == ".png":
                    if quality == 100:
                        img.save(output_path, "PNG", optimize=True)
                    else:
                        # Convert to adaptive quantized palette format (lossy but very light)
                        quantized = img.quantize(colors=256)
                        quantized.save(output_path, "PNG", optimize=True)
                elif ext.lower() == ".webp":
                    img.save(output_path, "WEBP", quality=quality, lossless=(quality == 100))
                
                orig_size = os.path.getsize(filename)
                new_size = os.path.getsize(output_path)
                if new_size >= orig_size:
                    os.remove(output_path)
                    print_info(get_text("img_not_smaller", file=filename))
                    continue
                
                print_success(f"{get_text('status_converted', output=os.path.basename(output_path))} ({_size_change(orig_size, new_size)})")
                success_count += 1
            except Exception as e:
                print_error(get_text("err_general", file=filename, e=e))
                fail_count += 1

        return success_count, fail_count


# ==========================================
# 11. Intelligent Video Compression (FFmpeg)
# ==========================================
class VideoCompressionConverter(BaseConverter):
    @property
    def id(self) -> int:
        return 13

    @property
    def name(self) -> str:
        return get_text("t_vid_comp")

    @property
    def input_extensions(self) -> list:
        return [".mp4", ".mkv", ".avi", ".mov", ".wmv", ".flv", ".3gp", ".webm"]

    @property
    def output_extension_desc(self) -> str:
        return "MP4"

    def convert(self, files: list) -> tuple:
        # Check if FFmpeg is in system PATH
        if not shutil.which("ffmpeg"):
            print_error(get_text("vid_err_ffmpeg"))
            return 0, len(files)

        selected_files = select_files_to_convert(files, self.name)
        if not selected_files:
            return 0, 0

        print()
        codec_choice = ask(get_text("vid_codec_prompt"), ["1", "2"], default="1")
        codec = "libx265" if codec_choice == "1" else "libx264"
        crf_choice = ask(get_text("vid_crf_prompt"), ["1", "2", "3"], default="2")

        # Set Constant Rate Factor (CRF) for H.264 / H.265 quality targeting
        if crf_choice == "1":
            crf = "20"
        elif crf_choice == "2":
            crf = "24"
        else:
            crf = "28"

        success_count = 0
        fail_count = 0

        for filename in selected_files:
            try:
                name, _ = os.path.splitext(filename)
                output_path = get_unique_output_path(f"{name}_compressed.mp4", ".mp4")
                print_info(get_text("status_converting", input=filename, output=os.path.basename(output_path)))
                
                # Run local FFmpeg subprocess cleanly
                cmd = [
                    "ffmpeg", "-y",
                    "-i", filename,
                    "-vcodec", codec,
                    "-crf", crf,
                    "-acodec", "aac",
                    "-b:a", "128k",
                    output_path
                ]
                
                # Prevent popup console windows in Windows environments
                creationflags = subprocess.CREATE_NO_WINDOW if sys.platform.startswith('win') else 0
                
                try:
                    subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, creationflags=creationflags)
                except BaseException:
                    # Failed or cancelled with Ctrl+C: do not leave a broken video behind
                    if os.path.exists(output_path):
                        os.remove(output_path)
                    raise
                
                orig_size = os.path.getsize(filename)
                new_size = os.path.getsize(output_path)
                
                print_success(f"{get_text('status_converted', output=os.path.basename(output_path))} ({_size_change(orig_size, new_size)})")
                success_count += 1
            except Exception as e:
                print_error(get_text("err_general", file=filename, e=e))
                fail_count += 1

        return success_count, fail_count


# ==========================================
# 12. Word to PDF (Native COM / LibreOffice)
# ==========================================
class WordToPdfConverter(BaseConverter):
    @property
    def id(self) -> int:
        return 1

    @property
    def name(self) -> str:
        return get_text("t_docx_to_pdf")

    @property
    def input_extensions(self) -> list:
        return [".docx", ".doc"]

    @property
    def output_extension_desc(self) -> str:
        return "PDF"

    def convert(self, files: list) -> tuple:
        selected_files = select_files_to_convert(files, self.name)
        if not selected_files:
            return 0, 0

        success_count = 0
        fail_count = 0

        if sys.platform.startswith('win'):
            try:
                import win32com.client
            except ImportError:
                print_error(get_text("err_no_pywin32"))
                return 0, len(selected_files)

            print_info(get_text("status_com_start"))
            try:
                # DispatchEx ensures COM isolation in Windows
                word = win32com.client.DispatchEx("Word.Application")
            except Exception as e:
                print_error(get_text("err_com_init", e=e))
                return 0, len(selected_files)

            try:
                for filename in selected_files:
                    filepath = os.path.abspath(filename)
                    pdf_path = get_unique_output_path(filename, ".pdf")
                
                    # Resolve short directory paths to bypass emojis bugs inside win32com client
                    dir_path = os.path.dirname(filepath)
                    import ctypes
                    buf = ctypes.create_unicode_buffer(500)
                    ctypes.windll.kernel32.GetShortPathNameW(dir_path, buf, 500)
                    short_dir = buf.value
                
                    if short_dir:
                        filepath_short = os.path.join(short_dir, os.path.basename(filepath))
                        pdf_path_short = os.path.join(short_dir, os.path.basename(pdf_path))
                    else:
                        filepath_short = filepath
                        pdf_path_short = pdf_path
                    
                    try:
                        print_info(get_text("status_converting", input=filename, output=os.path.basename(pdf_path)))
                        doc = word.Documents.Open(filepath_short)
                        doc.SaveAs2(pdf_path_short, FileFormat=17) # 17 = wdFormatPDF
                        doc.Close()
                        print_success(get_text("status_converted", output=os.path.basename(pdf_path)))
                        success_count += 1
                    except Exception as e:
                        print_error(get_text("err_general", file=filename, e=e))
                        fail_count += 1
            finally:
                try:
                    word.Quit()
                except Exception:
                    pass
        else:
            # Linux / macOS fallback using LibreOffice headless command
            if not shutil.which("libreoffice"):
                print_error(get_text("err_no_libre"))
                return 0, len(selected_files)
                
            for filename in selected_files:
                try:
                    pdf_path = get_unique_output_path(filename, ".pdf")
                    print_info(get_text("status_converting", input=filename, output=os.path.basename(pdf_path)))
                    
                    _convert_with_libreoffice(filename, "pdf", pdf_path)
                        
                    print_success(get_text("status_converted", output=os.path.basename(pdf_path)))
                    success_count += 1
                except Exception as e:
                    print_error(get_text("err_general", file=filename, e=e))
                    fail_count += 1

        return success_count, fail_count


# ==========================================
# 13. PDF to Word (Native COM / LibreOffice)
# ==========================================
class PdfToWordConverter(BaseConverter):
    @property
    def id(self) -> int:
        return 2

    @property
    def name(self) -> str:
        return get_text("t_pdf_to_docx")

    @property
    def input_extensions(self) -> list:
        return [".pdf"]

    @property
    def output_extension_desc(self) -> str:
        return "DOCX"

    def convert(self, files: list) -> tuple:
        selected_files = select_files_to_convert(files, self.name)
        if not selected_files:
            return 0, 0

        success_count = 0
        fail_count = 0

        if sys.platform.startswith('win'):
            # Bypass pdf import warning dialogs in Microsoft Word Options registry
            import winreg
            for v in ["15.0", "16.0", "17.0"]:
                try:
                    key_path = rf"Software\Microsoft\Office\{v}\Word\Options"
                    key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path, 0, winreg.KEY_SET_VALUE)
                    winreg.SetValueEx(key, "DisableConvertPdfWarning", 0, winreg.REG_DWORD, 1)
                    winreg.CloseKey(key)
                except Exception:
                    try:
                        # Create if key does not exist
                        key_path = rf"Software\Microsoft\Office\{v}\Word\Options"
                        key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, key_path)
                        winreg.SetValueEx(key, "DisableConvertPdfWarning", 0, winreg.REG_DWORD, 1)
                        winreg.CloseKey(key)
                    except Exception:
                        pass
                        
            try:
                import win32com.client
            except ImportError:
                print_error(get_text("err_no_pywin32"))
                return 0, len(selected_files)

            print_info(get_text("status_com_start"))
            try:
                word = win32com.client.DispatchEx("Word.Application")
            except Exception as e:
                print_error(get_text("err_com_init", e=e))
                return 0, len(selected_files)

            try:
                for filename in selected_files:
                    filepath = os.path.abspath(filename)
                    docx_path = get_unique_output_path(filename, ".docx")
                
                    # Resolve short directory paths to bypass emojis bugs inside win32com client
                    dir_path = os.path.dirname(filepath)
                    import ctypes
                    buf = ctypes.create_unicode_buffer(500)
                    ctypes.windll.kernel32.GetShortPathNameW(dir_path, buf, 500)
                    short_dir = buf.value
                
                    if short_dir:
                        filepath_short = os.path.join(short_dir, os.path.basename(filepath))
                        docx_path_short = os.path.join(short_dir, os.path.basename(docx_path))
                    else:
                        filepath_short = filepath
                        docx_path_short = docx_path
                    
                    try:
                        print_info(get_text("status_converting", input=filename, output=os.path.basename(docx_path)))
                        doc = word.Documents.Open(filepath_short, ConfirmConversions=False)
                        doc.SaveAs2(docx_path_short, FileFormat=16) # 16 = wdFormatXMLDocument
                        doc.Close()
                        print_success(get_text("status_converted", output=os.path.basename(docx_path)))
                        success_count += 1
                    except Exception as e:
                        print_error(get_text("err_general", file=filename, e=e))
                        fail_count += 1
            finally:
                try:
                    word.Quit()
                except Exception:
                    pass
        else:
            # Fallback for Linux / macOS - LibreOffice conversion from PDF to Word is poor, 
            # so we inform the user or do a pdf-docx import if LibreOffice handles it
            if not shutil.which("libreoffice"):
                print_error(get_text("err_no_libre"))
                return 0, len(selected_files)
                
            for filename in selected_files:
                try:
                    docx_path = get_unique_output_path(filename, ".docx")
                    print_info(get_text("status_converting", input=filename, output=os.path.basename(docx_path)))
                    
                    # Without this filter LibreOffice opens PDFs as drawings, which cannot be saved as DOCX
                    _convert_with_libreoffice(filename, "docx:MS Word 2007 XML", docx_path,
                                              options=["--infilter=writer_pdf_import"])
                        
                    print_success(get_text("status_converted", output=os.path.basename(docx_path)))
                    success_count += 1
                except Exception as e:
                    print_error(get_text("err_general", file=filename, e=e))
                    fail_count += 1

        return success_count, fail_count


# ==========================================
# 14. PDF to Image Folder
# ==========================================
class PdfToImageConverter(BaseConverter):
    @property
    def id(self) -> int:
        return 11

    @property
    def name(self) -> str:
        return get_text("t_pdf_to_img")

    @property
    def input_extensions(self) -> list:
        return [".pdf"]

    @property
    def output_extension_desc(self) -> str:
        return get_text("out_png_folder")

    def convert(self, files: list) -> tuple:
        selected_files = select_files_to_convert(files, self.name)
        if not selected_files:
            return 0, 0

        print()
        dpi = {"1": 300, "2": 400}[ask(get_text("pdf_dpi_prompt"), ["1", "2"], default="1")]

        try:
            import fitz  # PyMuPDF
        except ImportError:
            print_error(get_text("err_missing_lib", lib="PyMuPDF (fitz)"))
            return 0, len(selected_files)

        success_count = 0
        fail_count = 0

        for filename in selected_files:
            try:
                pdf_basename = os.path.basename(filename)
                pdf_name, _ = os.path.splitext(pdf_basename)
                
                doc = fitz.open(filename)
                
                # Create a new directory named after the PDF, never reusing an existing one
                output_dir = get_unique_dir_path(os.path.join(os.getcwd(), pdf_name))
                os.makedirs(output_dir)
                
                print_info(get_text("status_extracting_pages", input=pdf_basename, output=os.path.basename(output_dir)))
                
                total_pages = len(doc)
                
                # Determine padding size based on page count (e.g. 01 for <100 pages, 001 for >=100 pages)
                padding = 2 if total_pages < 100 else len(str(total_pages))
                
                for page_num in range(total_pages):
                    page = doc.load_page(page_num)
                    zoom = dpi / 72
                    matrix = fitz.Matrix(zoom, zoom)
                    pix = page.get_pixmap(matrix=matrix)
                    
                    page_filename = f"page_{page_num + 1:0{padding}d}.png"
                    output_path = os.path.join(output_dir, page_filename)
                    
                    pix.save(output_path)
                
                doc.close()
                print_success(get_text("status_extracted_pages", count=total_pages, output=os.path.relpath(output_dir)))
                success_count += 1
            except Exception as e:
                print_error(get_text("err_general", file=filename, e=e))
                fail_count += 1

        return success_count, fail_count


# ==========================================
# Strategy Registry
# ==========================================
CONVERTERS = [
    WordToPdfConverter(),
    PdfToWordConverter(),
    DocxToMarkdownConverter(),
    PptToMarkdownConverter(),
    PdfToMarkdownConverter(),
    MarkdownToHtmlConverter(),
    ExcelToCsvConverter(),
    CsvToExcelConverter(),
    ImageConverter(),
    ImageToIcoConverter(),
    PdfToImageConverter(),
    ImageCompressionConverter(),
    VideoCompressionConverter(),
    PlantumlConverter()
]

def get_converter_by_id(cid: int):
    """Find and return converter matching choice ID."""
    for c in CONVERTERS:
        if c.id == cid:
            return c
    return None
