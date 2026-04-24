from __future__ import annotations

import argparse
from pathlib import Path
from typing import Sequence

from word2md.converter import convert_docx_to_markdown
from word2md.gui import launch_gui


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Convert a Word (.docx) file to Markdown.")
    parser.add_argument("input", nargs="?", help="Input .docx file path")
    parser.add_argument("-o", "--output", help="Output .md file path (default: same name as input)")
    parser.add_argument("--media-dir", help="Optional folder to export images referenced in the doc")
    parser.add_argument("--overwrite", action="store_true", help="Overwrite output file if it exists")
    parser.add_argument("--gui", action="store_true", help="Launch the graphical interface")
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(list(argv) if argv is not None else None)

    if args.gui or not args.input:
        return launch_gui()

    input_path = Path(args.input)
    output_path = Path(args.output) if args.output else input_path.with_suffix(".md")

    if output_path.exists() and not args.overwrite:
        parser.error(f"Output already exists: {output_path}. Use --overwrite to replace it.")

    dst = convert_docx_to_markdown(input_path, output_path, args.media_dir)
    print(f"Converted: {input_path} -> {dst}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

