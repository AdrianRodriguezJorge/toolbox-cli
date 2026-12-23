"""PlantUML diagrams: conversion with the official Java program and pasted code."""
import hashlib
import http.client
import os
import re
import shutil
import subprocess
import sys
import tempfile
import textwrap
import time
import urllib.request

from .base import (
    BackToMenu,
    BaseConverter,
    ask,
    get_unique_output_path,
    print_error,
    print_info,
    print_success,
    select_files_to_convert,
)
from .config import load_config, save_config
from .i18n import get_text

# MIT edition of PlantUML. Update the version, the hash and the size together.
JAR_VERSION = "1.2026.10"
JAR_SHA256 = "30a66b81a16127fd3ec560992f31964fe9ae3f1233c614ef4558a4558a21489e"
JAR_SIZE = 18292750
JAR_URL = f"https://github.com/plantuml/plantuml/releases/download/v{JAR_VERSION}/plantuml-mit-{JAR_VERSION}.jar"
JAR_FILE = os.path.join(os.path.expanduser("~"), ".toolbox_cli", "plantuml.jar")

# Answer -> (PlantUML option, extension it writes, extension we save)
FORMATS = {
    "1": ("-tpng", ".png", ".png"),
    "2": ("-tsvg", ".svg", ".svg"),
    "3": ("-tutxt", ".utxt", ".txt"),
}


def find_jar():
    """Path of the PlantUML program, or None. PLANTUML_JAR has priority."""
    for path in (os.environ.get("PLANTUML_JAR"), load_config().get("plantuml_jar"), JAR_FILE):
        if path and os.path.isfile(path):
            return path
    return None


def _download(url, path, size):
    """Download a file of a known size, continuing where it was if the connection is cut."""
    done = 0
    without_progress = 0
    show_progress = sys.stdout.isatty()
    with open(path, "wb") as f:
        while done < size:
            start = done
            error = None
            request = urllib.request.Request(url, headers={"Range": f"bytes={done}-"} if done else {})
            try:
                with urllib.request.urlopen(request, timeout=30) as response:
                    if done and response.status != 206:
                        # The server sends the whole file again
                        f.seek(0)
                        f.truncate()
                        done = 0
                    # Python does not raise an error when a download ends too soon
                    for block in iter(lambda: response.read(1 << 16), b""):
                        f.write(block)
                        done += len(block)
                        if show_progress:
                            print(f"\r  {min(100, done * 100 // size)} %", end="", flush=True)
            except (OSError, http.client.HTTPException) as e:
                error = e
            if done < size:
                without_progress = without_progress + 1 if done <= start else 0
                if without_progress == 3:
                    raise OSError(get_text("puml_cut_download", e=error or "")) from error
                time.sleep(1)
    if show_progress:
        print()


def download_jar():
    """Download PlantUML, check that it is the expected file and return its path."""
    print_info(get_text("puml_downloading", url=JAR_URL))
    os.makedirs(os.path.dirname(JAR_FILE), exist_ok=True)
    partial = JAR_FILE + ".part"
    try:
        _download(JAR_URL, partial, JAR_SIZE)
        with open(partial, "rb") as f:
            digest = hashlib.sha256(f.read()).hexdigest()
        if digest != JAR_SHA256:
            raise ValueError(get_text("puml_bad_download"))
        os.replace(partial, JAR_FILE)
    finally:
        if os.path.exists(partial):
            os.remove(partial)
    print_success(get_text("puml_downloaded", path=JAR_FILE))
    return JAR_FILE


def ensure_jar():
    """Find PlantUML, or let the user download it or say where it is."""
    jar = find_jar()
    if jar:
        return jar
    print_info(get_text("puml_missing"))
    answer = ask(get_text("puml_get_prompt", size=round(JAR_SIZE / 1e6)), ["0", "1", "2"], default="1")
    if answer == "0":
        raise BackToMenu
    if answer == "1":
        return download_jar()
    while True:
        path = ask(get_text("puml_path_prompt"), keep_case=True).strip("\"'")
        if path == "0":
            raise BackToMenu
        if os.path.isfile(path):
            config = load_config()
            config["plantuml_jar"] = os.path.abspath(path)
            save_config(config)
            return config["plantuml_jar"]
        print_error(get_text("invalid_opt"))


def clean_code(code):
    """Fix the usual problems of pasted code: indentation, Markdown fences and missing tags."""
    lines = [line.rstrip() for line in code.splitlines() if not line.strip().startswith("```")]
    lines = textwrap.dedent("\n".join(lines)).splitlines()
    # '%%' comments come from Mermaid; PlantUML uses a single quote
    lines = [re.sub(r"^(\s*)%%", r"\1'", line) for line in lines]
    text = "\n".join(lines).strip()
    if not text:
        return ""
    if not re.search(r"^\s*@start\w+", text, re.M | re.I):
        text = "@startuml\n" + text
    if not re.search(r"^\s*@end\w+", text, re.M | re.I):
        kind = re.search(r"^\s*@start(\w+)", text, re.M | re.I).group(1)
        text += f"\n@end{kind}"
    return text + "\n"


def safe_name(name):
    """Remove the characters that Windows does not allow in file names."""
    return re.sub(r'[<>:"/\\|?*\'`\x00-\x1f]', "", name).strip(" .")


def _discard_pending_input():
    """Drop what is left of the pasted text, so it does not answer the next question."""
    if sys.platform.startswith("win") and sys.stdin.isatty():
        import msvcrt
        time.sleep(0.1)
        while msvcrt.kbhit():
            msvcrt.getwch()


def read_pasted_code():
    """Read lines until '@end...' or a line with a single dot."""
    print_info(get_text("puml_paste_help"))
    lines = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line.strip() == ".":
            break
        lines.append(line)
        if re.match(r"\s*@end\w+", line, re.I):
            break
    _discard_pending_input()
    return "\n".join(lines)


def paste_diagram():
    """Save pasted code as a new .puml file. Returns its name, or None if there is no code."""
    code = clean_code(read_pasted_code())
    if not code:
        print_error(get_text("puml_no_code"))
        return None
    title = re.search(r"^\s*@start\w+[ \t]+(.+)$", code, re.M | re.I)
    default = safe_name(title.group(1)) if title else ""
    default = default or get_text("puml_default_name")
    name = safe_name(ask(get_text("puml_name_prompt"), default=default, keep_case=True)) or default
    filename = get_unique_output_path(name + ".puml", ".puml")
    with open(filename, "w", encoding="utf-8") as f:
        f.write(code)
    print_success(get_text("puml_saved", file=filename))
    return filename


def render(jar, filename, answer, dpi):
    """Convert one file and return the names of the images created next to it."""
    option, generated_ext, final_ext = FORMATS[answer]
    with tempfile.TemporaryDirectory() as temp_dir:
        # A list of arguments, never a shell: file names may contain '&' and similar
        cmd = ["java", "-Djava.awt.headless=true", "-DPLANTUML_LIMIT_SIZE=16384", "-jar", jar,
               "-charset", "UTF-8", option, "-o", temp_dir]
        if option == "-tpng":
            cmd.append(f"-Sdpi={dpi}")
        if not shutil.which("dot") and not os.environ.get("GRAPHVIZ_DOT"):
            # Layout engine included in PlantUML, so Graphviz is not needed
            cmd.append("-Playout=smetana")
        cmd.append(os.path.abspath(filename))
        creationflags = subprocess.CREATE_NO_WINDOW if sys.platform.startswith("win") else 0
        process = subprocess.run(cmd, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                                 stderr=subprocess.PIPE, creationflags=creationflags)
        results = sorted(f for f in os.listdir(temp_dir) if f.endswith(generated_ext))
        if process.returncode != 0 or not results:
            # The image generated for a wrong diagram only shows the error: it is not kept
            detail = process.stderr.decode("utf-8", "replace").strip()
            if "UnsupportedClassVersionError" in detail:
                detail = get_text("puml_old_java")
            raise RuntimeError(detail or get_text("puml_no_result"))

        base = os.path.splitext(filename)[0]
        outputs = []
        for result in results:
            stem = os.path.splitext(result)[0]
            if len(results) == 1:
                name = base
            else:
                # Several diagrams in one file: keep the name PlantUML gives to each one
                name = stem if stem.startswith(base) else f"{base}_{stem}"
            output_path = get_unique_output_path(name + final_ext, final_ext)
            shutil.move(os.path.join(temp_dir, result), output_path)
            outputs.append(output_path)
        return outputs


def open_file(path):
    """Show a file with the default program of the system. Not being able to is not an error."""
    path = os.path.abspath(path)
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)
        else:
            opener = "open" if sys.platform == "darwin" else "xdg-open"
            subprocess.Popen([opener, path], stdin=subprocess.DEVNULL,
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except OSError:
        pass


class PlantumlConverter(BaseConverter):
    works_without_files = True  # code can be pasted

    @property
    def id(self) -> int:
        return 14

    @property
    def name(self) -> str:
        return get_text("t_puml")

    @property
    def input_extensions(self) -> list:
        return [".puml", ".plantuml", ".wsd"]

    @property
    def output_extension_desc(self) -> str:
        return "PNG, SVG, TXT"

    def convert(self, files: list) -> tuple:
        if not shutil.which("java"):
            print_error(get_text("puml_no_java"))
            return 0, max(1, len(files))

        selected_files = None
        if files:
            selected_files = select_files_to_convert(files, self.name, extra=("p", get_text("puml_paste_option")))
        if selected_files is None:
            pasted = paste_diagram()
            if not pasted:
                return 0, 0
            selected_files = [pasted]

        try:
            jar = ensure_jar()
        except (OSError, ValueError) as e:
            print_error(get_text("puml_download_error", e=e))
            return 0, len(selected_files)

        print()
        answer = ask(get_text("puml_format_prompt"), list(FORMATS), default="1")
        dpi = None
        if answer == "1":
            dpi = {"1": 96, "2": 300}[ask(get_text("puml_dpi_prompt"), ["1", "2"], default="2")]

        success_count = 0
        fail_count = 0
        outputs = []
        for filename in selected_files:
            try:
                print_info(get_text("puml_converting", file=filename))
                created = render(jar, filename, answer, dpi)
                for output in created:
                    print_success(get_text("status_converted", output=output))
                outputs.extend(created)
                success_count += 1
            except Exception as e:
                print_error(get_text("err_general", file=filename, e=e))
                fail_count += 1

        # Show the result, but never open many windows nor when run by a script
        if len(outputs) == 1 and sys.stdin.isatty():
            open_file(outputs[0])
        return success_count, fail_count
