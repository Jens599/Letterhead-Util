#!/usr/bin/env python3
"""
merge_letterhead_docx_cli.py

Modified version that uses WeasyPrint CLI instead of Python library
to avoid Windows dependency issues.

Create a print-ready PDF by combining:
1) an HTML letterhead template (converted with WeasyPrint CLI)
2) a DOCX body document

Dependencies
------------
Python packages:
    pip install pypdf python-docx beautifulsoup4 Pillow

System dependency:
    WeasyPrint standalone executable
    LibreOffice (for DOCX -> PDF conversion)
"""

from __future__ import annotations

import argparse
import copy
import os
import re
import shutil
import subprocess
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Optional, Tuple

from bs4 import BeautifulSoup, Comment
from docx import Document
from PIL import Image
from pypdf import PdfReader, PdfWriter, Transformation
from pypdf.generic import RectangleObject

from .image_roi_selector import roi_to_content_box, select_content_area

# ============================================================================
# Configuration
# ============================================================================

# A4 in points
A4_WIDTH_PT = 595.2756
A4_HEIGHT_PT = 841.8898
MM_TO_PT = 72.0 / 25.4

# Content area in the supplied HTML template:
# <div class="absolute top-[62mm] left-[20mm] right-[20mm] bottom-[30mm] ...">
LETTERHEAD_CONTENT_BOX_MM = {
    "left": 20.0,
    "right": 20.0,
    "top": 62.0,
    "bottom": 30.0,
}


# ============================================================================
# Exceptions
# ============================================================================


class MergeError(Exception):
    """Base exception for merge failures."""


class FileValidationError(MergeError):
    """Raised when an input file is missing or invalid."""


class ConversionError(MergeError):
    """Raised when a conversion step fails."""


class RenderingError(MergeError):
    """Raised when PDF rendering or layout composition fails."""


# ============================================================================
# Data models
# ============================================================================


@dataclass
class PageMetrics:
    page_width_pt: float
    page_height_pt: float
    margin_left_pt: float
    margin_right_pt: float
    margin_top_pt: float
    margin_bottom_pt: float


@dataclass
class ContentBox:
    left_pt: float
    bottom_pt: float
    width_pt: float
    height_pt: float


# ============================================================================
# Validation and utility helpers
# ============================================================================


def mm_to_pt(mm: float) -> float:
    return mm * MM_TO_PT


def validate_input_file(path: Path, expected_suffix: str) -> None:
    if not path.exists():
        raise FileValidationError(f"Missing file: {path}")
    if not path.is_file():
        raise FileValidationError(f"Not a file: {path}")
    if path.suffix.lower() != expected_suffix.lower():
        raise FileValidationError(
            f"Invalid file type for {path.name}. Expected: {expected_suffix}"
        )


def validate_image_file(path: Path) -> None:
    """Validate that a file is a supported image format."""
    if not path.exists():
        raise FileValidationError(f"Missing file: {path}")
    if not path.is_file():
        raise FileValidationError(f"Not a file: {path}")

    supported_extensions = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tiff", ".tif"}
    if path.suffix.lower() not in supported_extensions:
        raise FileValidationError(
            f"Invalid image format for {path.name}. Supported formats: {', '.join(sorted(supported_extensions))}"
        )


def ensure_portrait(
    page_width_pt: float, page_height_pt: float, source_name: str
) -> None:
    if page_width_pt > page_height_pt:
        raise FileValidationError(
            f"{source_name} appears to be landscape. Portrait pages are required."
        )


def parse_bracket_mm(class_text: str, prop: str) -> Optional[float]:
    """
    Extract values like left-[20mm], top-[62mm], bottom-[30mm] from Tailwind-style classes.
    """
    pattern = rf"{re.escape(prop)}-\[(\d+(?:\.\d+)?)mm\]"
    match = re.search(pattern, class_text)
    return float(match.group(1)) if match else None


# ============================================================================
# DOCX inspection
# ============================================================================


def extract_docx_metrics(docx_path: Path) -> PageMetrics:
    """
    Read the first section of the DOCX and return page size + margins.

    This is used to compute the Word document's printable content area.
    """
    try:
        doc = Document(str(docx_path))
    except Exception as exc:
        raise FileValidationError(f"Failed to open DOCX: {docx_path}") from exc

    if not doc.sections:
        raise FileValidationError("DOCX has no sections.")

    section = doc.sections[0]

    page_width_pt = float(section.page_width.pt)
    page_height_pt = float(section.page_height.pt)
    margin_left_pt = float(section.left_margin.pt)
    margin_right_pt = float(section.right_margin.pt)
    margin_top_pt = float(section.top_margin.pt)
    margin_bottom_pt = float(section.bottom_margin.pt)

    ensure_portrait(page_width_pt, page_height_pt, "input.docx")

    return PageMetrics(
        page_width_pt=page_width_pt,
        page_height_pt=page_height_pt,
        margin_left_pt=margin_left_pt,
        margin_right_pt=margin_right_pt,
        margin_top_pt=margin_top_pt,
        margin_bottom_pt=margin_bottom_pt,
    )


# ============================================================================
# HTML processing
# ============================================================================


def find_content_box_from_html(html_text: str) -> ContentBox:
    """
    Try to detect the content box from the supplied HTML template.

    If detection fails, fall back to LETTERHEAD_CONTENT_BOX_MM.
    """
    soup = BeautifulSoup(html_text, "html.parser")

    for div in soup.find_all("div"):
        class_attr = div.get("class", [])
        class_text = (
            " ".join(class_attr) if isinstance(class_attr, list) else str(class_attr)
        )

        top_mm = parse_bracket_mm(class_text, "top")
        left_mm = parse_bracket_mm(class_text, "left")
        right_mm = parse_bracket_mm(class_text, "right")
        bottom_mm = parse_bracket_mm(class_text, "bottom")

        if (
            top_mm is not None
            and left_mm is not None
            and right_mm is not None
            and bottom_mm is not None
            and abs(top_mm - 62.0) < 0.5
            and abs(left_mm - 20.0) < 0.5
            and abs(right_mm - 20.0) < 0.5
            and abs(bottom_mm - 30.0) < 0.5
        ):
            left_pt = mm_to_pt(left_mm)
            right_pt = mm_to_pt(right_mm)
            top_pt = mm_to_pt(top_mm)
            bottom_pt = mm_to_pt(bottom_mm)

            return ContentBox(
                left_pt=left_pt,
                bottom_pt=bottom_pt,
                width_pt=A4_WIDTH_PT - left_pt - right_pt,
                height_pt=A4_HEIGHT_PT - top_pt - bottom_pt,
            )

    # Fallback
    left_pt = mm_to_pt(LETTERHEAD_CONTENT_BOX_MM["left"])
    right_pt = mm_to_pt(LETTERHEAD_CONTENT_BOX_MM["right"])
    top_pt = mm_to_pt(LETTERHEAD_CONTENT_BOX_MM["top"])
    bottom_pt = mm_to_pt(LETTERHEAD_CONTENT_BOX_MM["bottom"])

    return ContentBox(
        left_pt=left_pt,
        bottom_pt=bottom_pt,
        width_pt=A4_WIDTH_PT - left_pt - right_pt,
        height_pt=A4_HEIGHT_PT - top_pt - bottom_pt,
    )


def strip_placeholder_content(html_text: str) -> str:
    """
    Remove sample content from the template so only the letterhead remains.

    This function targets the section between the two <!-- content --> markers.
    If it finds the content container div, it clears its children but keeps the box.
    """
    soup = BeautifulSoup(html_text, "html.parser")

    comments = soup.find_all(string=lambda text: isinstance(text, Comment))
    content_comments = [c for c in comments if c.strip().lower() == "content"]

    # Best-case: two comments wrapping the placeholder area
    if len(content_comments) >= 2:
        start_comment = content_comments[0]
        start_parent = start_comment.parent

        next_div = start_comment.find_next("div")
        if next_div:
            next_div.clear()
            return str(soup)

    # Fallback: clear the known content-area div using positional classes
    for div in soup.find_all("div"):
        class_attr = div.get("class", [])
        class_text = (
            " ".join(class_attr) if isinstance(class_attr, list) else str(class_attr)
        )
        if all(
            token in class_text
            for token in ["top-[62mm]", "left-[20mm]", "right-[20mm]", "bottom-[30mm]"]
        ):
            div.clear()
            return str(soup)

    return str(soup)


def extract_docx_content_as_html(docx_path: Path) -> str:
    """
    Extract content from DOCX and convert to HTML format.
    """
    try:
        doc = Document(str(docx_path))
    except Exception as exc:
        raise FileValidationError(f"Failed to open DOCX: {docx_path}") from exc

    html_content = []

    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text:
            # Handle different paragraph styles
            style_name = paragraph.style.name.lower() if paragraph.style else ""

            if "heading" in style_name or "title" in style_name:
                if "heading 1" in style_name or "title" in style_name:
                    html_content.append(f'<h2 class="title">{text}</h2>')
                elif "heading 2" in style_name:
                    html_content.append(f'<h3 class="heading1">{text}</h3>')
                elif "heading 3" in style_name:
                    html_content.append(f'<h4 class="heading2">{text}</h4>')
                else:
                    html_content.append(f'<h5 class="heading3">{text}</h5>')
            else:
                html_content.append(f"<p>{text}</p>")

    # Handle tables
    for table in doc.tables:
        html_table = ["<table>"]
        for row_idx, row in enumerate(table.rows):
            html_row = ["<tr>"]
            for cell in row.cells:
                cell_text = cell.text.strip().replace("\n", "<br>")
                html_row.append(f"<td>{cell_text}</td>")
            html_row.append("</tr>")
            html_table.append("".join(html_row))
        html_table.append("</table>")
        html_content.append("".join(html_table))

    return "\n".join(html_content)


def create_merged_html(cleaned_html: str, docx_content_html: str) -> str:
    """
    Insert DOCX content into the letterhead HTML template.
    """
    soup = BeautifulSoup(cleaned_html, "html.parser")

    # Find the content area div and insert the DOCX content
    content_div = soup.find("div", class_="content-area")
    if content_div:
        # Clear any existing content and insert new content
        content_div.clear()
        content_div.append(BeautifulSoup(docx_content_html, "html.parser"))
    else:
        raise RenderingError("Could not find content-area div in HTML template")

    return str(soup)


def load_letterhead_html(html_path: Path) -> Tuple[str, ContentBox]:
    """
    Load, sanitize, and inspect the HTML letterhead.
    """
    try:
        html_text = html_path.read_text(encoding="utf-8")
    except Exception as exc:
        raise FileValidationError(f"Failed to read HTML: {html_path}") from exc

    content_box = find_content_box_from_html(html_text)
    cleaned_html = strip_placeholder_content(html_text)

    return cleaned_html, content_box


# ============================================================================
# Conversion
# ============================================================================


def get_soffice_executable() -> str:
    """
    Locate LibreOffice/soffice.
    """
    candidates = ["soffice", "libreoffice"]

    for candidate in candidates:
        found = shutil.which(candidate)
        if found:
            return found

    raise ConversionError(
        "LibreOffice was not found. Install LibreOffice and ensure 'soffice' is on PATH."
    )


def convert_docx_to_pdf(docx_path: Path, output_dir: Path) -> Path:
    """
    Convert DOCX to PDF using LibreOffice headless mode.
    """
    soffice = get_soffice_executable()

    cmd = [
        soffice,
        "--headless",
        "--convert-to",
        "pdf",
        "--outdir",
        str(output_dir),
        str(docx_path),
    ]

    try:
        result = subprocess.run(
            cmd,
            check=False,
            capture_output=True,
            text=True,
        )
    except Exception as exc:
        raise ConversionError("Failed to launch LibreOffice.") from exc

    output_pdf = output_dir / f"{docx_path.stem}.pdf"

    if result.returncode != 0 or not output_pdf.exists():
        raise ConversionError(
            f"DOCX to PDF conversion failed.\n"
            f"STDOUT:\n{result.stdout}\n\nSTDERR:\n{result.stderr}"
        )

    return output_pdf


def get_weasyprint_executable() -> str:
    """
    Locate WeasyPrint executable.
    """
    candidates = ["weasyprint", "weasyprint.exe"]

    # Try to find it in current directory or PATH
    for candidate in candidates:
        found = shutil.which(candidate)
        if found:
            return found

    # Try to find it in common installation locations
    common_paths = [
        "C:\\Program Files\\WeasyPrint\\weasyprint.exe",
        "C:\\Program Files (x86)\\WeasyPrint\\weasyprint.exe",
        "C:\\msys64\\mingw64\\bin\\weasyprint.exe",
    ]

    for path in common_paths:
        if Path(path).exists():
            return path

    raise ConversionError(
        "WeasyPrint executable not found. Please install WeasyPrint standalone or ensure it's on PATH."
    )


def render_html_to_pdf_cli(html_text: str, base_url: str, output_pdf: Path) -> Path:
    """
    Render HTML letterhead into a single-page PDF using WeasyPrint CLI.
    """
    weasyprint = get_weasyprint_executable()

    # Create a temporary HTML file
    temp_html = output_pdf.parent / f"{output_pdf.stem}_temp.html"
    temp_html.write_text(html_text, encoding="utf-8")

    try:
        cmd = [weasyprint, str(temp_html), str(output_pdf), "--base-url", base_url]

        result = subprocess.run(
            cmd,
            check=False,
            capture_output=True,
            text=True,
        )

        if result.returncode != 0 or not output_pdf.exists():
            raise RenderingError(
                f"HTML to PDF conversion failed.\n"
                f"STDOUT:\n{result.stdout}\n\nSTDERR:\n{result.stderr}"
            )

    except Exception as exc:
        raise RenderingError("Failed to run WeasyPrint CLI.") from exc
    finally:
        # Clean up temporary HTML file
        if temp_html.exists():
            temp_html.unlink()

    if output_pdf.stat().st_size == 0:
        raise RenderingError("Rendered letterhead PDF is empty.")

    return output_pdf


def convert_image_to_pdf(image_path: Path, output_pdf: Path) -> Path:
    """
    Convert an image file to a single-page PDF using Pillow.
    Resizes the image to A4 dimensions before conversion.
    """
    try:
        img = Image.open(image_path)

        # Convert image to RGB if necessary (for JPEG, PNG, etc.)
        if img.mode != "RGB":
            img = img.convert("RGB")

        # Resize image to A4 dimensions (at 300 DPI for quality)
        # A4 at 300 DPI: 2480 x 3508 pixels
        a4_width_px = int(A4_WIDTH_PT * 300 / 72)
        a4_height_px = int(A4_HEIGHT_PT * 300 / 72)

        img_resized = img.resize((a4_width_px, a4_height_px), Image.Resampling.LANCZOS)

        # Save as PDF
        img_resized.save(output_pdf, "PDF", resolution=300.0)

        if not output_pdf.exists() or output_pdf.stat().st_size == 0:
            raise RenderingError("Converted image PDF is empty.")

        return output_pdf

    except Exception as exc:
        raise ConversionError(f"Failed to convert image to PDF: {image_path}") from exc


# ============================================================================
# PDF composition
# ============================================================================


def build_source_content_crop_box(metrics: PageMetrics) -> RectangleObject:
    """
    Build the crop box representing the printable body area of the Word page.

    PDF coordinates start at bottom-left.
    """
    left = metrics.margin_left_pt
    right = metrics.page_width_pt - metrics.margin_right_pt
    bottom = metrics.margin_bottom_pt
    top = metrics.page_height_pt - metrics.margin_top_pt

    return RectangleObject([left, bottom, right, top])


def clone_page(page):
    """
    Create a detached copy of a PDF page object.
    """
    return copy.deepcopy(page)


def merge_letterhead_with_docx_pdf(
    letterhead_pdf_path: Path,
    docx_pdf_path: Path,
    output_pdf_path: Path,
    word_metrics: PageMetrics,
    target_box: ContentBox,
) -> Path:
    """
    Merge each page of the DOCX PDF onto a letterhead background page.

    Steps per page:
    - clone the one-page letterhead PDF
    - crop the DOCX page to the Word body content area
    - scale it to fit the letterhead content box
    - position it correctly
    """
    try:
        letterhead_reader = PdfReader(str(letterhead_pdf_path))
        content_reader = PdfReader(str(docx_pdf_path))
    except Exception as exc:
        raise RenderingError("Failed to open one of the generated PDFs.") from exc

    if len(letterhead_reader.pages) < 1:
        raise RenderingError("Letterhead PDF has no pages.")
    if len(content_reader.pages) < 1:
        raise RenderingError("Content PDF has no pages.")

    letterhead_page_template = letterhead_reader.pages[0]

    lh_width = float(letterhead_page_template.mediabox.width)
    lh_height = float(letterhead_page_template.mediabox.height)
    ensure_portrait(lh_width, lh_height, "letterhead PDF")

    writer = PdfWriter()
    source_crop = build_source_content_crop_box(word_metrics)
    source_width = float(source_crop.right) - float(source_crop.left)
    source_height = float(source_crop.top) - float(source_crop.bottom)

    if source_width <= 0 or source_height <= 0:
        raise RenderingError("Invalid Word content area derived from DOCX margins.")

    scale = min(
        target_box.width_pt / source_width, target_box.height_pt / source_height
    )

    if scale <= 0:
        raise RenderingError("Computed non-positive scale for page composition.")

    for idx, src_page in enumerate(content_reader.pages, start=1):
        # Create a fresh page by copying the letterhead template
        dst_page = writer.add_blank_page(
            width=letterhead_page_template.mediabox.width,
            height=letterhead_page_template.mediabox.height,
        )

        # Merge the letterhead template onto the blank page
        dst_page.merge_page(letterhead_page_template)

        # Work on a cropped copy of the source page
        src_copy = clone_page(src_page)
        src_copy.cropbox = RectangleObject(source_crop)
        src_copy.mediabox = RectangleObject(source_crop)

        # Calculate centered position within target box
        scaled_width = source_width * scale
        scaled_height = source_height * scale

        # Center the scaled content within the target box
        center_x = target_box.left_pt + (target_box.width_pt - scaled_width) / 2
        center_y = target_box.bottom_pt + (target_box.height_pt - scaled_height) / 2

        translated_x = center_x - float(source_crop.left) * scale
        translated_y = center_y - float(source_crop.bottom) * scale

        transform = (
            Transformation().scale(scale, scale).translate(translated_x, translated_y)
        )

        try:
            dst_page.merge_transformed_page(src_copy, transform)
        except Exception as exc:
            raise RenderingError(f"Failed to compose page {idx}.") from exc

    # Ensure output directory exists
    output_pdf_path.parent.mkdir(parents=True, exist_ok=True)

    # Check if writer has pages
    if len(writer.pages) == 0:
        raise RenderingError("PDF writer has no pages to write.")

    try:
        with output_pdf_path.open("wb") as f:
            writer.write(f)
    except Exception as exc:
        raise RenderingError(
            f"Failed to write final PDF: {output_pdf_path}. Error: {exc}"
        ) from exc

    return output_pdf_path


# ============================================================================
# Orchestration
# ============================================================================


def export_final_result(
    html_path: Optional[Path],
    image_path: Optional[Path],
    docx_path: Path,
    output_pdf_path: Path,
) -> Path:
    """
    Main orchestration function:
    - validate files
    - load letterhead (HTML or image)
    - extract DOCX page metrics
    - convert DOCX to PDF
    - render letterhead to PDF (using CLI for HTML, Pillow for image)
    - merge both into final PDF
    """
    if html_path is None and image_path is None:
        raise FileValidationError("Either --html or --image must be provided")
    if html_path is not None and image_path is not None:
        raise FileValidationError("Only one of --html or --image can be provided")

    validate_input_file(docx_path, ".docx")
    word_metrics = extract_docx_metrics(docx_path)

    with tempfile.TemporaryDirectory(prefix="letterhead_merge_") as temp_dir_str:
        temp_dir = Path(temp_dir_str)

        content_pdf = convert_docx_to_pdf(docx_path, temp_dir)

        if html_path is not None:
            validate_input_file(html_path, ".html")
            cleaned_html, content_box = load_letterhead_html(html_path)
            letterhead_pdf = render_html_to_pdf_cli(
                html_text=cleaned_html,
                base_url=str(html_path.parent.resolve()),
                output_pdf=temp_dir / "letterhead.pdf",
            )
        else:
            validate_image_file(image_path)

            # Get original image dimensions
            img = Image.open(image_path)
            original_width_px, original_height_px = img.size

            # Open GUI to let user select content area
            print("Opening image selector...")
            roi = select_content_area(image_path)

            if roi is None:
                raise FileValidationError("Content area selection was cancelled.")

            # Convert ROI directly from original image pixels to points
            # Assuming the original image is meant to be A4 size
            left_pt, bottom_pt, width_pt, height_pt = roi_to_content_box(
                roi, original_width_px, original_height_px
            )

            content_box = ContentBox(
                left_pt=left_pt,
                bottom_pt=bottom_pt,
                width_pt=width_pt,
                height_pt=height_pt,
            )

            print(
                f"Selected content area: left={left_pt:.2f}pt, bottom={bottom_pt:.2f}pt, "
                f"width={width_pt:.2f}pt, height={height_pt:.2f}pt"
            )

            letterhead_pdf = convert_image_to_pdf(
                image_path, temp_dir / "letterhead.pdf"
            )

        final_pdf = merge_letterhead_with_docx_pdf(
            letterhead_pdf_path=letterhead_pdf,
            docx_pdf_path=content_pdf,
            output_pdf_path=output_pdf_path,
            word_metrics=word_metrics,
            target_box=content_box,
        )

    return final_pdf


# ============================================================================
# CLI
# ============================================================================


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Merge a letterhead (HTML or image) and a DOCX document into a final PDF."
    )
    letterhead_group = parser.add_mutually_exclusive_group(required=True)
    letterhead_group.add_argument(
        "--html",
        help="Path to the HTML letterhead template",
    )
    letterhead_group.add_argument(
        "--image",
        help="Path to the image letterhead (PNG, JPG, etc.)",
    )
    parser.add_argument(
        "--docx",
        required=True,
        help="Path to the input DOCX file",
    )
    parser.add_argument(
        "--output",
        required=True,
        help="Path to the final output PDF",
    )
    return parser


def main() -> int:
    parser = build_arg_parser()
    args = parser.parse_args()

    html_path = Path(args.html).resolve() if args.html else None
    image_path = Path(args.image).resolve() if args.image else None
    docx_path = Path(args.docx).resolve()
    output_pdf_path = Path(args.output).resolve()

    try:
        final_path = export_final_result(
            html_path=html_path,
            image_path=image_path,
            docx_path=docx_path,
            output_pdf_path=output_pdf_path,
        )
        print(f"Success: created {final_path}")
        return 0

    except MergeError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    except Exception as exc:
        print(f"UNEXPECTED ERROR: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
