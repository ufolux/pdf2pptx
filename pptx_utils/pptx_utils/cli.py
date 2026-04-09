from __future__ import annotations

import argparse
from pathlib import Path

from .core import merge_pptx_files, split_pptx


def _cmd_split(args: argparse.Namespace) -> int:
    generated = split_pptx(args.input, args.output_dir)
    print(f"Split done: {len(generated)} files")
    for p in generated:
        print(p)
    return 0


def _collect_inputs_from_dir(input_dir: Path) -> list[Path]:
    return sorted(
        [p for p in input_dir.iterdir() if p.is_file() and p.suffix.lower() == ".pptx"],
        key=lambda p: p.name,
    )


def _cmd_merge(args: argparse.Namespace) -> int:
    files: list[Path] = []

    if args.inputs:
        files.extend(Path(x) for x in args.inputs)

    if args.input_dir:
        files.extend(_collect_inputs_from_dir(Path(args.input_dir)))

    if not files:
        raise SystemExit("No input files provided. Use --inputs or --input-dir.")

    merge_pptx_files(files, args.output, sort_by_name=not args.keep_order)
    print(f"Merge done: {args.output}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pptx-utils",
        description="Split PPTX into single-slide files and merge PPTX files",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    split_parser = subparsers.add_parser("split", help="Split one PPTX into many one-slide PPTX files")
    split_parser.add_argument("input", help="Input PPTX file")
    split_parser.add_argument(
        "-o",
        "--output-dir",
        default="./split-output",
        help="Output directory for one-slide PPTX files",
    )
    split_parser.set_defaults(func=_cmd_split)

    merge_parser = subparsers.add_parser("merge", help="Merge multiple PPTX files into one PPTX")
    merge_parser.add_argument(
        "--inputs",
        nargs="*",
        default=[],
        help="Input PPTX files (can pass multiple)",
    )
    merge_parser.add_argument(
        "--input-dir",
        help="Input directory, all .pptx files will be included",
    )
    merge_parser.add_argument(
        "-o",
        "--output",
        required=True,
        help="Output merged PPTX file",
    )
    merge_parser.add_argument(
        "--keep-order",
        action="store_true",
        help="Keep input argument order (disable filename sorting)",
    )
    merge_parser.set_defaults(func=_cmd_merge)

    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
