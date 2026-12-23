import os
import sys
from abc import ABC, abstractmethod
from .i18n import get_text
from .config import load_config

# Configure console encoding for Windows
if sys.platform.startswith('win'):
    try:
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stderr.reconfigure(encoding='utf-8')
    except Exception:
        pass

# Try to import Rich library
try:
    from rich.console import Console
    from rich.panel import Panel
    from rich.table import Table
    from rich.markup import escape
    from rich.text import Text
    HAS_RICH = True
    console = Console()
except ImportError:
    HAS_RICH = False
    console = None

class BackToMenu(Exception):
    """The user chose to go back to the main menu."""

def clear_screen():
    """Clear console screen compatibly."""
    os.system('cls' if os.name == 'nt' else 'clear')

def print_success(message):
    if HAS_RICH:
        console.print(f"[bold green]✔[/bold green] {escape(message)}")
    else:
        print(f"✔ {message}")

def print_error(message):
    if HAS_RICH:
        console.print(f"[bold red]✘[/bold red] {escape(message)}")
    else:
        print(f"✘ {message}")

def print_info(message):
    if HAS_RICH:
        console.print(f"[bold cyan]ℹ[/bold cyan] {escape(message)}")
    else:
        print(f"ℹ {message}")

def ask(prompt, choices=None, default="", keep_case=False):
    """Ask until the answer is valid. Pressing Enter returns the default."""
    text = f"{prompt} [{default}]: " if default else f"{prompt}: "
    while True:
        answer = console.input(escape(text)) if HAS_RICH else input(text)
        answer = answer.strip() or default
        if not keep_case:
            answer = answer.lower()
        if choices is None or answer in choices:
            return answer
        print_error(get_text("invalid_opt"))

def print_summary(success_count, fail_count):
    msg = get_text("summary_msg", success=success_count, fail=fail_count)
    if success_count > 0 and fail_count == 0:
        if HAS_RICH:
            console.print(Panel(Text(msg, style="bold green"), title=f"[bold green]{get_text('success_title')}[/bold green]", border_style="green"))
        else:
            print(f"\n=== {get_text('success_title').upper()} ===")
            print(msg)
            print("================\n")
    else:
        if HAS_RICH:
            console.print(Panel(Text(msg, style="bold yellow"), title=f"[bold yellow]{get_text('sys_diag')}[/bold yellow]", border_style="yellow"))
        else:
            print(f"\n=== {get_text('sys_diag').upper()} ===")
            print(msg)
            print("================\n")

def get_matching_files(extensions):
    """Scan and list all matching files in the current folder, ignoring temporary lockfiles."""
    cwd = "."
    files = []
    try:
        for f in os.listdir(cwd):
            if os.path.isfile(os.path.join(cwd, f)):
                # Ignore temporary/lock files from Office/OS
                if f.startswith("~$") or f.startswith("._") or f.startswith(".~lock."):
                    continue
                _, ext = os.path.splitext(f)
                if ext.lower() in extensions:
                    files.append(f)
    except Exception as e:
        print_error(get_text("err_scan", e=e))
    return sorted(files)

def get_unique_output_path(original_filename, target_extension):
    """Generate a unique file path adding incremental suffixes if a collision exists."""
    name, _ = os.path.splitext(original_filename)
    counter = 1
    new_filename = f"{name}{target_extension}"
    while os.path.exists(new_filename):
        new_filename = f"{name}_{counter}{target_extension}"
        counter += 1
    return new_filename

def get_unique_dir_path(dir_path):
    """Generate a unique directory path adding incremental suffixes if a collision exists."""
    counter = 1
    new_path = dir_path
    while os.path.exists(new_path):
        new_path = f"{dir_path}_{counter}"
        counter += 1
    return new_path

def parse_selection(text, count):
    """
    Turn '1,3' or '2-4' into a sorted list of 0-based positions.
    'a' and 't' (all / todos) select everything. Returns None if it is not valid.
    """
    text = text.strip().lower()
    if text in ("a", "t"):
        return list(range(count))
    selected = set()
    for part in text.split(","):
        first, dash, last = part.strip().partition("-")
        last = last if dash else first
        if not (first.strip().isdecimal() and last.strip().isdecimal()):
            return None
        first, last = int(first), int(last)
        if not 1 <= first <= last <= count:
            return None
        selected.update(range(first - 1, last))
    return sorted(selected)

def select_files_to_convert(files, tool_name="", extra=None):
    """
    Let the user choose one, several or all files. Raises BackToMenu if they choose to go back.
    In a non-interactive environment it returns every file.
    'extra' is an additional (key, text) option of the tool: choosing it returns None.
    """
    if not files:
        return []
    if not sys.stdin.isatty():
        return files

    clear_screen()
    exts = ", ".join(sorted({os.path.splitext(f)[1].lower() for f in files}))
    print_info(get_text("found_files", count=len(files), exts=exts, tool=tool_name))
    print()

    if HAS_RICH:
        table = Table(show_header=True, header_style="bold magenta")
        table.add_column(get_text("option"), style="bold cyan", justify="center")
        table.add_column(get_text("filename"), style="bold white")
        for idx, f in enumerate(files, 1):
            table.add_row(str(idx), escape(f))
        if extra:
            table.add_row(extra[0].upper(), f"[bold yellow]{extra[1]}[/]")
        console.print(table)
    else:
        for idx, f in enumerate(files, 1):
            print(f" {idx} | {f}")
        if extra:
            print(f" {extra[0].upper()} | {extra[1]}")

    while True:
        answer = ask(get_text("select_file_prompt"))
        if answer == "0":
            raise BackToMenu
        if extra and answer == extra[0]:
            return None
        selection = parse_selection(answer, len(files))
        if selection:
            return [files[i] for i in selection]
        print_error(get_text("invalid_opt"))


class BaseConverter(ABC):
    """Abstract Strategy interface for all modular converters."""

    # True if the tool is also useful in a folder without matching files
    works_without_files = False

    @property
    @abstractmethod
    def id(self) -> int:
        pass

    @property
    @abstractmethod
    def name(self) -> str:
        """The English name of the tool (for diagnostics and menus)."""
        pass

    @property
    @abstractmethod
    def input_extensions(self) -> list:
        """Supported input formats, e.g. ['.docx', '.doc']."""
        pass

    @property
    @abstractmethod
    def output_extension_desc(self) -> str:
        """Output extension label, e.g. 'PDF'."""
        pass

    @abstractmethod
    def convert(self, files: list) -> tuple:
        """
        Runs the converter on the selected file list.
        Returns a tuple: (success_count, fail_count).
        """
        pass
