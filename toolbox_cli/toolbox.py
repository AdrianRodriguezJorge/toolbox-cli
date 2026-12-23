import argparse
import os
import shutil
import sys

# Ensure parent directory is in path to import package
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from toolbox_cli import (
    __version__,
    load_config,
    save_config,
    BackToMenu,
    ask,
    clear_screen,
    print_error,
    print_info,
    print_summary,
    check_system_dependencies,
    get_converter_by_id,
    CONVERTERS,
    get_text,
    get_matching_files,
    HAS_RICH
)

if HAS_RICH:
    from rich import box
    from rich.console import Console
    from rich.markup import escape
    from rich.table import Table
    console = Console()

# Menu sections: title key and tool IDs
GROUPS = [
    ("grp_docs", (1, 2, 3, 4, 5, 6)),
    ("grp_data", (7, 8)),
    ("grp_images", (9, 10, 11, 12)),
    ("grp_video", (13,)),
    ("grp_diagrams", (14,)),
]

def describe_formats(converter):
    """Short 'input → output' label, e.g. 'DOCX, DOC → PDF'."""
    exts = [ext[1:].upper() for ext in converter.input_extensions if ext != ".jpeg"]
    inputs = ", ".join(exts[:4]) + ("…" if len(exts) > 4 else "")
    return f"{inputs} → {converter.output_extension_desc}"

def get_diagnostics():
    """List of (label, is_ok, detail) for the status line."""
    ffmpeg_ok, office_ok, python_deps = check_system_dependencies()
    missing = [name for name, ok in python_deps.items() if not ok]
    office_label = "diag_office" if sys.platform.startswith("win") else "diag_libre"
    java_ok = shutil.which("java") is not None
    status = lambda ok: get_text("diag_ok" if ok else "diag_missing")
    return [
        (get_text("diag_ffmpeg"), ffmpeg_ok, status(ffmpeg_ok)),
        (get_text(office_label), office_ok, status(office_ok)),
        ("Java", java_ok, status(java_ok)),
        (get_text("diag_python"), not missing,
         f"{get_text('diag_missing_libs')}: {', '.join(missing)}" if missing else status(True)),
    ]

def show_menu():
    title = get_text("menu_title")
    folder = f"{get_text('menu_subtitle')}: {os.getcwd()}"
    diagnostics = get_diagnostics()
    rows = [(get_text(key), [get_converter_by_id(i) for i in ids]) for key, ids in GROUPS]

    if not HAS_RICH:
        print(f"{title}\n{folder}")
        print(" | ".join(f"{label}: {detail}" for label, _, detail in diagnostics))
        for group, converters in rows:
            print(f"\n{group}")
            for c in converters:
                count = len(get_matching_files(c.input_extensions))
                print(f" {c.id:>2}  {c.name:<26} {describe_formats(c):<34} {count}")
        print(f"\n  0  {get_text('exit_opt')}")
        return

    console.print(f"[bold white on blue] {title} [/]")
    console.print(f"[dim]{escape(folder)}[/dim]", overflow="ellipsis", no_wrap=True)
    console.print(" | ".join(f"[{'green' if ok else 'red'}]{label}: {detail}[/]" for label, ok, detail in diagnostics))

    table = Table(box=box.SIMPLE_HEAD, header_style="bold magenta", pad_edge=False)
    table.add_column("#", style="bold cyan", justify="right", no_wrap=True, min_width=2)
    table.add_column(get_text("tool_name"), no_wrap=True)
    table.add_column(get_text("formats"), style="yellow", no_wrap=True)
    table.add_column(get_text("files_detected"), justify="right", no_wrap=True)
    for group, converters in rows:
        table.add_row("", f"[bold blue]{group}[/]")
        for c in converters:
            count = len(get_matching_files(c.input_extensions))
            # Tools without files in this folder are dimmed
            table.add_row(str(c.id), c.name, describe_formats(c), str(count), style=None if count or c.works_without_files else "dim")
    table.add_row("0", get_text("exit_opt"))
    console.print(table)

def parse_args(argv=None):
    parser = argparse.ArgumentParser(
        prog="tb",
        description="Convert and compress files locally. Run 'tb' without options to open "
                    "the interactive menu for the files in the current folder.",
    )
    parser.add_argument("--version", action="version", version=f"Toolbox CLI {__version__}")
    parser.add_argument("--lang", choices=["en", "es"], help="save the interface language and exit")
    return parser.parse_args(argv)

def main():
    args = parse_args()
    if args.lang:
        config = load_config()
        config["language"] = args.lang
        save_config(config)
        print({"en": "Language set to English.", "es": "Idioma cambiado a español."}[args.lang])
        return

    valid_choices = [str(c.id) for c in CONVERTERS] + ["0"]
    while True:
        clear_screen()
        show_menu()
        try:
            choice = int(ask(get_text("select_menu_prompt"), valid_choices))
        except (KeyboardInterrupt, EOFError):
            choice = 0

        if choice == 0:
            print(f"\n{get_text('goodbye')}\n")
            break

        converter = get_converter_by_id(choice)
        files = get_matching_files(converter.input_extensions)
        if not files and not converter.works_without_files:
            print_error(get_text("err_no_files"))
        else:
            try:
                success, fail = converter.convert(files)
                if success > 0 or fail > 0:
                    print_summary(success, fail)
            except BackToMenu:
                continue
            except KeyboardInterrupt:
                print()
                print_info(get_text("cancelled"))

        # Keep the result on screen until the user is ready
        try:
            ask(f"\n{get_text('press_enter')}")
        except (KeyboardInterrupt, EOFError):
            break

if __name__ == "__main__":
    main()
