from __future__ import annotations

import re
import sys
from collections import defaultdict
from pathlib import Path
from statistics import median

import fitz  # PyMuPDF
import pytesseract
from docx import Document
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from PIL import Image


DPI = 300
DEFAULT_FONT_NAME = "Times New Roman"
DEFAULT_FONT_SIZE = Pt(11)
DEFAULT_LINE_HEIGHT_PT = 15

COMMON_TESSERACT_PATHS = (
    Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe"),
    Path(r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"),
)

NOISE_WORD_RE = re.compile(r"^[.\-_,:;|~`'\"/\\]+$")
LEADING_NOISE_RE = re.compile(r"^[\s|~`'\"/\\]+")
LONG_NOISE_RE = re.compile(r"([.\-_])\1{2,}")

NUMBERED_LINE_RE = re.compile(r"^\s*\d+[\.\)]\s+")
LETTER_QUESTION_RE = re.compile(r"^\s*\(?[a-zA-Z]\)\s+")
ROMAN_OPTION_RE = re.compile(r"^\s*\(?[ivxlcdmIVXLCDM]+\)\s+")
ROMAN_SECTION_RE = re.compile(r"^\s*[IVXLCDM]+\.\s+")


def configure_tesseract() -> None:
    """Use a local Windows Tesseract install when it is not added to PATH."""
    for tesseract_path in COMMON_TESSERACT_PATHS:
        if tesseract_path.exists():
            pytesseract.pytesseract.tesseract_cmd = str(tesseract_path)
            return


def px_to_pt(value: float) -> float:
    return value * 72.0 / DPI


def set_page_layout(section) -> None:
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.45)
    section.bottom_margin = Inches(0.45)
    section.left_margin = Inches(0.55)
    section.right_margin = Inches(0.55)
    section.header_distance = Pt(0)
    section.footer_distance = Pt(0)


def set_paragraph_spacing(paragraph) -> None:
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)

    p_pr = paragraph._p.get_or_add_pPr()
    spacing = p_pr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        p_pr.append(spacing)
    spacing.set(qn("w:lineRule"), "exact")
    spacing.set(qn("w:line"), str(DEFAULT_LINE_HEIGHT_PT * 20))


def set_paragraph_indent(paragraph, left_pt: float = 0, first_line_pt: float = 0) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    ind = p_pr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        p_pr.append(ind)

    ind.set(qn("w:left"), str(int(max(0, left_pt) * 20)))
    if first_line_pt < 0:
        ind.set(qn("w:hanging"), str(int(abs(first_line_pt) * 20)))
    elif first_line_pt > 0:
        ind.set(qn("w:firstLine"), str(int(first_line_pt * 20)))


def clean_word(text: str) -> str:
    text = text.strip()
    if NOISE_WORD_RE.fullmatch(text):
        return ""
    return text


def clean_line(text: str) -> str:
    text = re.sub(r"\s+", " ", text).strip()
    text = LEADING_NOISE_RE.sub("", text)
    text = LONG_NOISE_RE.sub("", text)
    return text.strip()


def line_kind(text: str) -> str:
    if ROMAN_SECTION_RE.match(text):
        return "section"
    if LETTER_QUESTION_RE.match(text):
        return "question"
    if ROMAN_OPTION_RE.match(text):
        return "option"
    if NUMBERED_LINE_RE.match(text):
        return "numbered"
    return "body"


def apply_paragraph_style(paragraph, kind: str) -> None:
    if kind == "numbered":
        set_paragraph_indent(paragraph, Inches(0.28).pt, -Inches(0.28).pt)
    elif kind == "question":
        set_paragraph_indent(paragraph, Inches(0.22).pt, -Inches(0.22).pt)
    elif kind == "option":
        set_paragraph_indent(paragraph, Inches(0.55).pt, -Inches(0.25).pt)
    elif kind == "section":
        set_paragraph_indent(paragraph, 0)
    else:
        set_paragraph_indent(paragraph, Inches(0.28).pt, 0)

    set_paragraph_spacing(paragraph)


def words_to_line(words: list[dict], page_width_px: int) -> str:
    words = sorted(words, key=lambda item: item["left"])
    if not words:
        return ""

    pieces = [words[0]["text"]]
    prev_right = words[0]["left"] + words[0]["width"]

    for word in words[1:]:
        gap = word["left"] - prev_right
        spaces = 3 if gap > page_width_px * 0.18 else 1
        pieces.append(" " * spaces)
        pieces.append(word["text"])
        prev_right = word["left"] + word["width"]

    return clean_line("".join(pieces))


def add_text_run(paragraph, text: str):
    run = paragraph.add_run(text)
    run.font.name = DEFAULT_FONT_NAME
    run.font.size = DEFAULT_FONT_SIZE
    return run


def add_editable_ocr_text(document: Document, image: Image.Image, page_number: int) -> list[str]:
    data = pytesseract.image_to_data(
        image,
        output_type=pytesseract.Output.DICT,
        config="--oem 3 --psm 6 -c preserve_interword_spaces=1",
    )

    lines = defaultdict(list)
    low_confidence_notes = []

    for i, raw_text in enumerate(data["text"]):
        text = clean_word(raw_text)
        try:
            confidence = float(data["conf"][i])
        except ValueError:
            confidence = -1

        if not text:
            continue

        if 0 <= confidence < 45:
            low_confidence_notes.append(
                f"Page {page_number}: low confidence {confidence:.0f}% -> {text}"
            )

        key = (
            data["block_num"][i],
            data["par_num"][i],
            data["line_num"][i],
        )
        lines[key].append(
            {
                "text": text,
                "left": int(data["left"][i]),
                "top": int(data["top"][i]),
                "width": int(data["width"][i]),
                "height": int(data["height"][i]),
            }
        )

    ordered_lines = sorted(
        lines.values(),
        key=lambda words: (
            min(word["top"] for word in words),
            min(word["left"] for word in words),
        ),
    )

    if not ordered_lines:
        return low_confidence_notes

    line_tops = [min(word["top"] for word in words) for words in ordered_lines]
    gaps = [
        line_tops[index] - line_tops[index - 1]
        for index in range(1, len(line_tops))
        if line_tops[index] > line_tops[index - 1]
    ]
    normal_gap = median(gaps) if gaps else 24
    paragraph_gap = normal_gap * 1.65

    current_paragraph = None
    prev_top = None
    prev_kind = None

    for words in ordered_lines:
        text = words_to_line(words, image.width)
        if not text:
            continue

        top = min(word["top"] for word in words)
        kind = line_kind(text)
        structured_line = kind in {"numbered", "question", "option", "section"}
        new_paragraph = (
            current_paragraph is None
            or abs(top - prev_top) > paragraph_gap
            or structured_line
            or prev_kind in {"question", "option", "section"}
        )

        if new_paragraph:
            current_paragraph = document.add_paragraph()
            apply_paragraph_style(current_paragraph, kind)
            add_text_run(current_paragraph, text)
        else:
            if current_paragraph.text.endswith("-"):
                current_paragraph.runs[-1].text = current_paragraph.runs[-1].text.rstrip("-")
                add_text_run(current_paragraph, text)
            else:
                add_text_run(current_paragraph, " " + text)

        prev_top = top
        prev_kind = kind

    return low_confidence_notes


def convert_scanned_pdf_to_word(pdf_path: Path, output_path: Path) -> None:
    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF not found: {pdf_path}")

    document = Document()
    source = fitz.open(pdf_path)
    low_confidence_notes = []

    try:
        for page_index, page in enumerate(source):
            if page_index > 0:
                document.add_section(WD_SECTION.NEW_PAGE)

            section = document.sections[-1]
            set_page_layout(section)

            matrix = fitz.Matrix(DPI / 72, DPI / 72)
            pixmap = page.get_pixmap(matrix=matrix, alpha=False)
            image = Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)
            low_confidence_notes.extend(add_editable_ocr_text(document, image, page_index + 1))

            print(f"OCR completed page {page_index + 1}/{len(source)}")

        document.save(output_path)

        review_path = output_path.with_suffix(".ocr_review.txt")
        review_text = "\n".join(low_confidence_notes)
        if not review_text:
            review_text = "No low-confidence OCR words reported."
        review_path.write_text(review_text, encoding="utf-8")
        print(f"OCR review saved: {review_path}")
    finally:
        source.close()


def main() -> int:
    configure_tesseract()

    print("Scanned PDF to editable Word converter")
    print("--------------------------------------")
    pdf_input = input("Enter full path of scanned PDF file: ").strip().strip('"')
    pdf_path = Path(pdf_input).expanduser().resolve()

    output_default = pdf_path.with_suffix(".docx")
    output_input = input(



        
        f"Enter output Word path or press Enter for {output_default}: "
    ).strip().strip('"')

    output_path = Path(output_input).expanduser().resolve() if output_input else output_default
    output_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        convert_scanned_pdf_to_word(pdf_path, output_path)
    except PermissionError:
        print("Permission denied. Close the Word file if it is open.", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"Conversion failed: {exc}", file=sys.stderr)
        return 1

    print(f"Saved Word file: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
