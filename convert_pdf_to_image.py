from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path


WINDOWS_POPPLER_CANDIDATES = (
    Path(r"C:\poppler-26.02.0\Library\bin\pdftoppm.exe"),
    Path(r"C:\Program Files\poppler\bin\pdftoppm.exe"),
)


def resolve_pdftoppm(explicit_path: str | None) -> str:
    if explicit_path:
        candidate = Path(explicit_path)
        if candidate.is_file():
            return str(candidate)
        raise FileNotFoundError(f"pdftoppm not found at: {candidate}")

    discovered = shutil.which("pdftoppm")
    if discovered:
        return discovered

    for candidate in WINDOWS_POPPLER_CANDIDATES:
        if candidate.is_file():
            return str(candidate)

    raise FileNotFoundError(
        "Could not find pdftoppm. Install Poppler or pass --pdftoppm-path."
    )


def build_prefix(output_dir: Path, pdf_path: Path) -> Path:
    safe_name = pdf_path.stem.replace(" ", "-")
    return output_dir / safe_name


def convert_pdf(
    pdf_path: Path,
    output_dir: Path,
    image_format: str,
    dpi: int,
    start_page: int | None,
    end_page: int | None,
    pdftoppm_path: str,
) -> list[Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    output_prefix = build_prefix(output_dir, pdf_path)

    command = [
        pdftoppm_path,
        "-r",
        str(dpi),
        f"-{image_format}",
    ]

    if start_page is not None:
        command.extend(["-f", str(start_page)])
    if end_page is not None:
        command.extend(["-l", str(end_page)])
    if start_page is not None and end_page is not None and start_page == end_page:
        command.append("-singlefile")

    command.extend([str(pdf_path), str(output_prefix)])

    subprocess.run(command, check=True)

    extension = "jpg" if image_format == "jpeg" else image_format
    created_files = sorted(output_dir.glob(f"{output_prefix.name}*.{extension}"))
    if not created_files:
        raise RuntimeError("Conversion finished but no image files were created.")
    return created_files


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Convert a PDF into image files using pdftoppm."
    )
    parser.add_argument("pdf", help="Path to the source PDF file.")
    parser.add_argument(
        "-o",
        "--output-dir",
        default="output",
        help="Folder where the converted images will be written.",
    )
    parser.add_argument(
        "-f",
        "--format",
        choices=("png", "jpeg"),
        default="png",
        help="Image format for the exported pages.",
    )
    parser.add_argument(
        "--dpi",
        type=int,
        default=300,
        help="Resolution of the exported images.",
    )
    parser.add_argument(
        "--start-page",
        type=int,
        help="First page to export. Defaults to the first page in the PDF.",
    )
    parser.add_argument(
        "--end-page",
        type=int,
        help="Last page to export. Defaults to the last page in the PDF.",
    )
    parser.add_argument(
        "--pdftoppm-path",
        help="Optional full path to pdftoppm.exe if it is not on PATH.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    pdf_path = Path(args.pdf).expanduser().resolve()
    output_dir = Path(args.output_dir).expanduser().resolve()

    if not pdf_path.is_file():
        print(f"PDF not found: {pdf_path}", file=sys.stderr)
        return 1

    if args.start_page is not None and args.start_page < 1:
        print("--start-page must be 1 or greater.", file=sys.stderr)
        return 1

    if args.end_page is not None and args.end_page < 1:
        print("--end-page must be 1 or greater.", file=sys.stderr)
        return 1

    if (
        args.start_page is not None
        and args.end_page is not None
        and args.start_page > args.end_page
    ):
        print("--start-page cannot be greater than --end-page.", file=sys.stderr)
        return 1

    try:
        pdftoppm_path = resolve_pdftoppm(args.pdftoppm_path)
        created_files = convert_pdf(
            pdf_path=pdf_path,
            output_dir=output_dir,
            image_format=args.format,
            dpi=args.dpi,
            start_page=args.start_page,
            end_page=args.end_page,
            pdftoppm_path=pdftoppm_path,
        )
    except Exception as exc:
        print(f"Conversion failed: {exc}", file=sys.stderr)
        return 1

    for created_file in created_files:
        print(created_file)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
