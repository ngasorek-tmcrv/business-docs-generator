"""
merge_pdfs.py
Merge all PDFs in a folder into a single PDF, in alphabetical order.

Usage:
    python merge_pdfs.py --folder output/pdfs --output output/combined.pdf
    python merge_pdfs.py --files file1.pdf file2.pdf file3.pdf --output combined.pdf
"""

import argparse
from pathlib import Path


def merge_pdfs(input_paths: list, output_path: str):
    try:
        from pypdf import PdfWriter
    except ImportError:
        from PyPDF2 import PdfWriter, PdfReader  # fallback

    writer = PdfWriter()

    for pdf_path in input_paths:
        print(f"  Adding: {pdf_path}")
        writer.append(str(pdf_path))

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    with open(output_path, "wb") as out:
        writer.write(out)

    print(f"\nMerged {len(input_paths)} PDF(s) into: {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Merge PDFs")
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--folder", help="Folder containing PDFs to merge (alphabetical order)")
    group.add_argument("--files", nargs="+", help="Specific PDF files to merge (in order)")
    parser.add_argument("--output", required=True, help="Output PDF path")
    args = parser.parse_args()

    if args.folder:
        pdfs = sorted(Path(args.folder).glob("*.pdf"))
    else:
        pdfs = [Path(f) for f in args.files]

    if not pdfs:
        print("No PDF files found.")
    else:
        merge_pdfs(pdfs, args.output)
