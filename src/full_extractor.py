from __future__ import annotations

import argparse
import logging
import math
import re
import shutil
from copy import copy
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

import pymupdf
from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


QUESTIONS_COLUMNS = [
    "Exam Name",
    "Page Number",
    "Question Number",
    "Question Direction",
    "Question Text",
    "Option 1",
    "Option 2",
    "Option 3",
    "Option 4",
    "Correct Answer",
    "Reasoning Type",
    "Topic",
    "Solution Text",
    "Solution Image",
]

REPORT_COLUMNS = [
    "PDF Name",
    "Pages Count",
    "Parsed Questions",
    "Detected Answer Keys",
    "Applied Answers",
    "Missing Answers",
    "Answer Coverage %",
    "Reasoning Questions Kept",
    "Error",
]

QUESTION_START_RE = re.compile(r"^\s*(\d{1,4})[\.\)]\s*(.*)$")
SOLUTION_START_RE = re.compile(
    r"^\s*(\d{1,4})[\.\)]\s*\(?\s*([a-eA-E])\s*\)?\.?\s*(.*)$"
)
OPTION_RE = re.compile(r"\(([a-eA-E])\)")
DIRECTION_RE = re.compile(r"^\s*Directions?\s*(?:\([^)]+\))?\s*:?\s*(.*)$", re.I)
TYPE_RE = re.compile(r"^\s*Type\s+\d+\.?\s*(.*)$", re.I)
SECTION_QUESTIONS_RE = re.compile(r"^\s*QUESTIONS\s*$", re.I)
SECTION_SOLUTIONS_RE = re.compile(r"^\s*SOLUTIONS\s*$", re.I)
SOURCE_RE = re.compile(
    r"\[\s*(?=[^\]]*(?:\d|SSC|UP|RRB|Police|CSAT|APPSC|CHSL|CGL|CPO|"
    r"DSSSB|UGC|KVS|DP|ALP|CBT|Tier|Constable|PCS|PSC|NET|MAT|CAT|CLAT))"
    r"([^\]]{2,90})\s*\]",
    re.I,
)
ILLEGAL_XML_CHAR_RE = re.compile(r"[\x00-\x08\x0B-\x0C\x0E-\x1F]")


CHAPTERS = [
    (1, "Coding-Decoding", 5, "Verbal Reasoning"),
    (2, "Alphabet Test", 39, "Verbal Reasoning"),
    (3, "Arrangement of Words in Logical Order", 59, "Verbal Reasoning"),
    (4, "Missing Number", 66, "Verbal Reasoning"),
    (5, "Symbols and Notations", 81, "Verbal Reasoning"),
    (6, "Series", 97, "Verbal Reasoning"),
    (7, "Analogy", 117, "Verbal Reasoning"),
    (8, "Classification", 146, "Verbal Reasoning"),
    (9, "Matrix", 163, "Verbal Reasoning"),
    (10, "Direction and Distance", 171, "Problem Solving Reasoning"),
    (11, "Blood Relation", 195, "Problem Solving Reasoning"),
    (12, "Ranking", 216, "Problem Solving Reasoning"),
    (13, "Seating Arrangement", 229, "Problem Solving Reasoning"),
    (14, "Puzzles", 240, "Problem Solving Reasoning"),
    (15, "Data Sufficiency", 267, "Problem Solving Reasoning"),
    (16, "Logical Venn Diagram", 284, "Logical Reasoning"),
    (17, "Syllogism", 320, "Logical Reasoning"),
    (18, "Statement and Conclusion", 350, "Logical Reasoning"),
    (19, "Statement and Assumption", 361, "Logical Reasoning"),
    (20, "Statement and Argument", 377, "Logical Reasoning"),
    (21, "Statement and Course of Action", 386, "Logical Reasoning"),
    (22, "Cause and Effect", 395, "Logical Reasoning"),
    (23, "Input-Output", 400, "Maths Related Reasoning"),
    (24, "Calendar", 407, "Maths Related Reasoning"),
    (25, "Clock", 416, "Maths Related Reasoning"),
    (26, "Arithmetical Reasoning", 426, "Maths Related Reasoning"),
    (27, "Inequalities", 438, "Maths Related Reasoning"),
    (28, "Cubes and Dice", 444, "Non-Verbal Reasoning"),
    (29, "Figure Counting", 468, "Non-Verbal Reasoning"),
    (30, "Mirror Image and Water Image", 507, "Non-Verbal Reasoning"),
    (31, "Paper Folding", 513, "Non-Verbal Reasoning"),
    (32, "Paper Cutting", 517, "Non-Verbal Reasoning"),
    (33, "Embedded Figures", 523, "Non-Verbal Reasoning"),
    (34, "Completion of Figures", 528, "Non-Verbal Reasoning"),
    (35, "Number Pyramid", 534, "Non-Verbal Reasoning"),
    (36, "Formation of Figures", 542, "Non-Verbal Reasoning"),
    (37, "Figure Analogy", 546, "Non-Verbal Reasoning"),
    (38, "Figure Classification", 553, "Non-Verbal Reasoning"),
    (39, "Figure Series Completion", 559, "Non-Verbal Reasoning"),
    (40, "Dot Situation", 567, "Non-Verbal Reasoning"),
    (41, "Figure Matrix", 572, "Non-Verbal Reasoning"),
]

NON_VERBAL_TOPICS = {name for _, name, _, category in CHAPTERS if category == "Non-Verbal Reasoning"}


@dataclass(frozen=True)
class TextStyle:
    bold: bool = False
    italic: bool = False
    underline: bool = False
    superscript: bool = False


@dataclass(frozen=True)
class RichRun:
    text: str
    style: TextStyle = TextStyle()


@dataclass
class RichText:
    runs: list[RichRun] = field(default_factory=list)

    @classmethod
    def plain(cls, text: str) -> "RichText":
        return cls([RichRun(text)]) if text else cls()

    def append(self, other: "RichText | str") -> None:
        if isinstance(other, str):
            other = RichText.plain(other)
        for run in other.runs:
            if not run.text:
                continue
            if self.runs and self.runs[-1].style == run.style:
                last = self.runs[-1]
                self.runs[-1] = RichRun(last.text + run.text, last.style)
            else:
                self.runs.append(run)

    def with_suffix(self, suffix: str) -> "RichText":
        new = self.copy()
        new.append(suffix)
        return new

    def copy(self) -> "RichText":
        return RichText(list(self.runs))

    @property
    def text(self) -> str:
        return "".join(run.text for run in self.runs)

    def slice(self, start: int, end: int | None = None) -> "RichText":
        if end is None:
            end = len(self.text)
        if start < 0:
            start = 0
        if end < start:
            end = start
        result = RichText()
        cursor = 0
        for run in self.runs:
            run_start = cursor
            run_end = cursor + len(run.text)
            cursor = run_end
            if run_end <= start:
                continue
            if run_start >= end:
                break
            local_start = max(start - run_start, 0)
            local_end = min(end - run_start, len(run.text))
            result.append(RichText([RichRun(run.text[local_start:local_end], run.style)]))
        return result

    def strip(self) -> "RichText":
        text = self.text
        start = len(text) - len(text.lstrip())
        end = len(text.rstrip())
        return self.slice(start, end)

    def normalize(self) -> "RichText":
        result = RichText()
        for run in self.runs:
            text = normalize_text(run.text)
            if text:
                result.append(RichText([RichRun(text, run.style)]))
        return result

    def remove_regex(self, pattern: re.Pattern[str]) -> tuple["RichText", list[str]]:
        text = self.text
        matches = list(pattern.finditer(text))
        if not matches:
            return self.copy(), []
        removed = [m.group(1).strip() if m.groups() else m.group(0).strip() for m in matches]
        result = RichText()
        last = 0
        for match in matches:
            result.append(self.slice(last, match.start()))
            last = match.end()
        result.append(self.slice(last, len(text)))
        return collapse_spaces_rich(result), removed

    def to_excel_value(self) -> str | CellRichText | None:
        text = self.text
        if not text:
            return None
        if not any(run.style != TextStyle() for run in self.runs):
            return text
        cell_text = CellRichText()
        for run in self.runs:
            if not run.text:
                continue
            style = run.style
            font = InlineFont(
                rFont="Calibri",
                sz=11,
                b=style.bold,
                i=style.italic,
                u="single" if style.underline else None,
                vertAlign="superscript" if style.superscript else None,
            )
            if style == TextStyle():
                cell_text.append(run.text)
            else:
                cell_text.append(TextBlock(font, run.text))
        return cell_text if cell_text else None


@dataclass(frozen=True)
class ChapterInfo:
    number: int
    topic: str
    start_page: int
    end_page: int
    category: str


@dataclass
class LineItem:
    page_number: int
    column: int
    bbox: tuple[float, float, float, float]
    rich: RichText

    @property
    def text(self) -> str:
        return self.rich.text


@dataclass
class ImageItem:
    page_number: int
    column: int
    bbox: tuple[float, float, float, float]
    path: Path


@dataclass
class PageLayout:
    page_number: int
    width: float
    height: float
    lines: list[LineItem]
    images: list[ImageItem]
    drawing_bboxes: list[tuple[float, float, float, float]]
    used_ocr: bool


@dataclass
class Region:
    page_number: int
    column: int
    x0: float
    y0: float
    x1: float
    y1: float

    def include(self, bbox: tuple[float, float, float, float]) -> None:
        self.x0 = min(self.x0, bbox[0])
        self.y0 = min(self.y0, bbox[1])
        self.x1 = max(self.x1, bbox[2])
        self.y1 = max(self.y1, bbox[3])

    def expanded(self, margin: float, page_width: float, page_height: float) -> pymupdf.Rect:
        column_x0, column_x1 = column_bounds(self.column, page_width)
        return pymupdf.Rect(
            max(column_x0 - 4, self.x0 - margin),
            max(45, self.y0 - margin),
            min(column_x1 + 4, self.x1 + margin),
            min(page_height - 25, self.y1 + margin),
        )


@dataclass
class QuestionRecord:
    chapter: ChapterInfo
    page_number: int
    question_number: int
    direction: RichText
    question_text: RichText
    options: dict[str, RichText]
    exam_name: str
    reasoning_type: str
    regions: list[Region]
    correct_answer: str = ""
    solution_text: RichText = field(default_factory=RichText)
    image_paths: list[str] = field(default_factory=list)


@dataclass
class QuestionBuilder:
    chapter: ChapterInfo
    page_number: int
    question_number: int
    direction: RichText
    reasoning_type: str
    content: RichText = field(default_factory=RichText)
    regions: list[Region] = field(default_factory=list)

    def append_line(self, item: LineItem, rich: RichText | None = None) -> None:
        if rich is None:
            rich = item.rich
        rich = rich.normalize()
        if not rich.text.strip():
            return
        if self.content.text:
            self.content.append("\n")
        self.content.append(rich.strip())
        self._include_region(item)

    def _include_region(self, item: LineItem) -> None:
        for region in self.regions:
            if region.page_number == item.page_number and region.column == item.column:
                region.include(item.bbox)
                return
        self.regions.append(
            Region(
                page_number=item.page_number,
                column=item.column,
                x0=item.bbox[0],
                y0=item.bbox[1],
                x1=item.bbox[2],
                y1=item.bbox[3],
            )
        )


@dataclass
class SolutionRecord:
    chapter: ChapterInfo
    page_number: int
    question_number: int
    answer: str
    content: RichText = field(default_factory=RichText)
    regions: list[Region] = field(default_factory=list)

    def append_line(self, item: LineItem, rich: RichText | None = None) -> None:
        if rich is None:
            rich = item.rich
        rich = rich.normalize()
        if not rich.text.strip():
            return
        if self.content.text:
            self.content.append("\n")
        self.content.append(rich.strip())
        self._include_region(item)

    def _include_region(self, item: LineItem) -> None:
        for region in self.regions:
            if region.page_number == item.page_number and region.column == item.column:
                region.include(item.bbox)
                return
        self.regions.append(
            Region(
                page_number=item.page_number,
                column=item.column,
                x0=item.bbox[0],
                y0=item.bbox[1],
                x1=item.bbox[2],
                y1=item.bbox[3],
            )
        )


@dataclass
class ExtractionStats:
    pdf_name: str
    pages_count: int
    parsed_questions: int = 0
    detected_answer_keys: int = 0
    applied_answers: int = 0
    missing_answers: int = 0
    answer_coverage_pct: float = 0.0
    reasoning_questions_kept: int = 0
    error: str = ""


def normalize_text(text: str) -> str:
    replacements = {
        "\xa0": " ",
        "\u2002": " ",
        "\u2003": " ",
        "\u2009": " ",
        "\uf0c4": "",
        "\uf0c3": "",
        "\x08": "",
        "\uf099": "•",
    }
    for old, new in replacements.items():
        text = text.replace(old, new)
    text = ILLEGAL_XML_CHAR_RE.sub("", text)
    text = re.sub(r"[ \t]+\n", "\n", text)
    text = re.sub(r"\n[ \t]+", "\n", text)
    text = re.sub(r"[ \t]{2,}", " ", text)
    return text


def collapse_spaces_rich(rich: RichText) -> RichText:
    result = RichText()
    for run in rich.runs:
        text = re.sub(r"[ \t]{2,}", " ", run.text)
        result.append(RichText([RichRun(text, run.style)]))
    return result


def column_bounds(column: int, page_width: float) -> tuple[float, float]:
    gutter = page_width / 2
    if column == 0:
        return 30.0, gutter - 4.0
    return gutter + 4.0, page_width - 30.0


def bbox_overlaps(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> bool:
    return not (a[2] < b[0] or b[2] < a[0] or a[3] < b[1] or b[3] < a[1])


def bbox_from_rect(rect: pymupdf.Rect) -> tuple[float, float, float, float]:
    return (float(rect.x0), float(rect.y0), float(rect.x1), float(rect.y1))


def span_style(span: dict, underline: bool = False) -> TextStyle:
    flags = int(span.get("flags", 0))
    font_name = str(span.get("font", ""))
    lower_font = font_name.lower()
    bold = bool(flags & getattr(pymupdf, "TEXT_FONT_BOLD", 16)) or "bold" in lower_font
    italic = bool(flags & getattr(pymupdf, "TEXT_FONT_ITALIC", 2)) or any(
        word in lower_font for word in ("italic", "oblique")
    )
    superscript = bool(flags & getattr(pymupdf, "TEXT_FONT_SUPERSCRIPT", 1))
    return TextStyle(bold=bold, italic=italic, underline=underline, superscript=superscript)


def drawing_line_bboxes(page: pymupdf.Page) -> list[tuple[float, float, float, float]]:
    boxes: list[tuple[float, float, float, float]] = []
    try:
        drawings = page.get_drawings()
    except Exception:
        return boxes
    for drawing in drawings:
        rect = drawing.get("rect")
        if rect is not None:
            bbox = bbox_from_rect(rect)
            if (bbox[3] - bbox[1] <= 4 and bbox[2] - bbox[0] >= 8) or (
                bbox[2] - bbox[0] <= 4 and bbox[3] - bbox[1] >= 8
            ):
                boxes.append(bbox)
        for item in drawing.get("items", []):
            if not item:
                continue
            if item[0] == "l" and len(item) >= 3:
                p1, p2 = item[1], item[2]
                x0, x1 = sorted((float(p1.x), float(p2.x)))
                y0, y1 = sorted((float(p1.y), float(p2.y)))
                if y1 - y0 <= 2 and x1 - x0 >= 8:
                    boxes.append((x0, y0, x1, y1))
            elif item[0] == "re" and len(item) >= 2:
                rect = item[1]
                bbox = bbox_from_rect(rect)
                if bbox[3] - bbox[1] <= 4 or bbox[2] - bbox[0] <= 4:
                    boxes.append(bbox)
    return boxes


def is_underlined(span_bbox: tuple[float, float, float, float], line_boxes: list[tuple[float, float, float, float]]) -> bool:
    sx0, _sy0, sx1, sy1 = span_bbox
    width = sx1 - sx0
    if width < 5:
        return False
    for lx0, ly0, lx1, ly1 in line_boxes:
        if ly0 < sy1 - 2 or ly1 > sy1 + 5:
            continue
        overlap = min(sx1, lx1) - max(sx0, lx0)
        if overlap >= min(width * 0.6, width - 1):
            return True
    return False


class BookExtractor:
    def __init__(
        self,
        pdf_path: Path,
        sample_workbook: Path,
        output_workbook: Path,
        assets_dir: Path,
        log_path: Path,
    ) -> None:
        self.pdf_path = pdf_path
        self.sample_workbook = sample_workbook
        self.output_workbook = output_workbook
        self.assets_dir = assets_dir
        self.log_path = log_path
        self.image_dir = assets_dir / "images"
        self.crop_dir = assets_dir / "crops"
        self.page_layouts: dict[int, PageLayout] = {}
        self.logger = logging.getLogger("book_extractor")

    def run(self) -> ExtractionStats:
        self._prepare_output_dirs()
        self._setup_logging()
        error = ""
        try:
            with pymupdf.open(self.pdf_path) as doc:
                chapters = self._build_chapters(doc.page_count)
                self.logger.info("PDF: %s", self.pdf_path)
                self.logger.info("Pages: %s", doc.page_count)
                self.logger.info("Chapters: %s", len(chapters))
                for page_number in range(1, doc.page_count + 1):
                    self.page_layouts[page_number] = self._extract_page_layout(doc, page_number)
                questions, solutions = self._parse_book(chapters)
                self._apply_plain_text_answer_keys(doc, chapters, solutions)
                self._attach_solutions_and_images(doc, questions, solutions)
                stats = self._build_stats(doc.page_count, len(questions), len(solutions), error)
                self._write_workbook(questions, stats)
                self._write_log_summary(questions, solutions, stats)
                return stats
        except Exception as exc:
            error = f"{type(exc).__name__}: {exc}"
            self.logger.exception("Extraction failed")
            stats = ExtractionStats(
                pdf_name=self.pdf_path.name,
                pages_count=0,
                error=error,
            )
            self._write_failure_workbook(stats)
            return stats

    def _prepare_output_dirs(self) -> None:
        self.assets_dir.mkdir(parents=True, exist_ok=True)
        for directory in (self.image_dir, self.crop_dir):
            if directory.exists():
                shutil.rmtree(directory)
            directory.mkdir(parents=True, exist_ok=True)
        self.output_workbook.parent.mkdir(parents=True, exist_ok=True)
        self.log_path.parent.mkdir(parents=True, exist_ok=True)

    def _setup_logging(self) -> None:
        self.logger.setLevel(logging.INFO)
        self.logger.handlers.clear()
        handler = logging.FileHandler(self.log_path, encoding="utf-8")
        handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
        self.logger.addHandler(handler)

    def _build_chapters(self, page_count: int) -> list[ChapterInfo]:
        chapters: list[ChapterInfo] = []
        for index, (number, topic, start_page, category) in enumerate(CHAPTERS):
            next_start = CHAPTERS[index + 1][2] if index + 1 < len(CHAPTERS) else page_count + 1
            chapters.append(
                ChapterInfo(
                    number=number,
                    topic=topic,
                    start_page=start_page,
                    end_page=min(next_start - 1, page_count),
                    category=category,
                )
            )
        return chapters

    def _apply_plain_text_answer_keys(
        self,
        doc: pymupdf.Document,
        chapters: list[ChapterInfo],
        solutions: dict[tuple[int, int], SolutionRecord],
    ) -> None:
        full_answer = re.compile(r"^\s*(\d{1,4})[\.\)]\s*\(?\s*([a-eA-E])\s*\)?")
        number_only = re.compile(r"^\s*(\d{1,4})[\.\)]\s*$")
        answer_only = re.compile(r"^\s*\(?\s*([a-eA-E])\s*\)")
        for chapter in chapters:
            in_solutions = False
            pending_number: int | None = None
            for page_number in range(chapter.start_page, chapter.end_page + 1):
                text = doc[page_number - 1].get_text("text", sort=False)
                for raw_line in text.splitlines():
                    line = normalize_text(raw_line).strip()
                    if not line:
                        continue
                    if SECTION_SOLUTIONS_RE.match(line):
                        in_solutions = True
                        pending_number = None
                        continue
                    if not in_solutions:
                        continue
                    direct = full_answer.match(line)
                    if direct:
                        number = int(direct.group(1))
                        self._set_plain_answer(solutions, chapter, page_number, number, direct.group(2))
                        pending_number = None
                        continue
                    number_match = number_only.match(line)
                    if number_match:
                        pending_number = int(number_match.group(1))
                        continue
                    if pending_number is not None:
                        answer_match = answer_only.match(line)
                        if answer_match:
                            self._set_plain_answer(
                                solutions,
                                chapter,
                                page_number,
                                pending_number,
                                answer_match.group(1),
                            )
                        pending_number = None

    def _set_plain_answer(
        self,
        solutions: dict[tuple[int, int], SolutionRecord],
        chapter: ChapterInfo,
        page_number: int,
        question_number: int,
        answer: str,
    ) -> None:
        key = (chapter.number, question_number)
        if key not in solutions:
            solutions[key] = SolutionRecord(
                chapter=chapter,
                page_number=page_number,
                question_number=question_number,
                answer=answer.lower(),
            )
        else:
            solutions[key].answer = answer.lower()

    def _extract_page_layout(self, doc: pymupdf.Document, page_number: int) -> PageLayout:
        page = doc[page_number - 1]
        used_ocr = False
        data = page.get_text("dict", flags=pymupdf.TEXTFLAGS_DICT, sort=False)
        plain_text = page.get_text("text", sort=False).strip()
        if self._needs_ocr(page, plain_text):
            try:
                textpage = page.get_textpage_ocr(
                    flags=pymupdf.TEXTFLAGS_DICT,
                    language="eng",
                    dpi=200,
                    full=True,
                )
                data = page.get_text("dict", textpage=textpage, sort=False)
                used_ocr = True
                self.logger.info("page=%s OCR fallback applied", page_number)
            except Exception as exc:
                self.logger.info("page=%s OCR fallback unavailable: %s", page_number, exc)

        underline_boxes = drawing_line_bboxes(page)
        lines: list[LineItem] = []
        images: list[ImageItem] = []
        image_index = 1
        for block in data.get("blocks", []):
            bbox = tuple(float(x) for x in block.get("bbox", (0, 0, 0, 0)))
            if block.get("type") == 1:
                image_path = self._save_image_block(page_number, image_index, block)
                image_index += 1
                if image_path is not None:
                    column = self._column_for_bbox(bbox, page.rect.width)
                    images.append(ImageItem(page_number, column, bbox, image_path))
                continue
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                line_bbox = tuple(float(x) for x in line.get("bbox", bbox))
                if self._is_running_header_or_footer(line_bbox, page.rect.height):
                    continue
                rich = RichText()
                spans = sorted(line.get("spans", []), key=lambda s: s.get("bbox", [0, 0, 0, 0])[0])
                last_x1: float | None = None
                for span in spans:
                    span_text = normalize_text(str(span.get("text", "")))
                    if not span_text:
                        continue
                    span_bbox = tuple(float(x) for x in span.get("bbox", line_bbox))
                    if last_x1 is not None:
                        gap = span_bbox[0] - last_x1
                        size = float(span.get("size", 10)) or 10
                        if gap > max(size * 0.45, 4) and not rich.text.endswith((" ", "\n")):
                            rich.append(" ")
                    rich.append(
                        RichText(
                            [
                                RichRun(
                                    span_text,
                                    span_style(span, underline=is_underlined(span_bbox, underline_boxes)),
                                )
                            ]
                        )
                    )
                    last_x1 = span_bbox[2]
                rich = rich.normalize().strip()
                if rich.text.strip():
                    column = self._column_for_bbox(line_bbox, page.rect.width)
                    lines.append(LineItem(page_number, column, line_bbox, rich))

        lines.sort(key=lambda item: (item.column, round(item.bbox[1], 1), item.bbox[0]))
        self.logger.info(
            "page=%s lines=%s images=%s drawings=%s ocr=%s",
            page_number,
            len(lines),
            len(images),
            len(underline_boxes),
            used_ocr,
        )
        return PageLayout(
            page_number=page_number,
            width=page.rect.width,
            height=page.rect.height,
            lines=lines,
            images=images,
            drawing_bboxes=underline_boxes,
            used_ocr=used_ocr,
        )

    def _needs_ocr(self, page: pymupdf.Page, plain_text: str) -> bool:
        if len(plain_text) >= 25:
            return False
        try:
            images = page.get_images(full=True)
        except Exception:
            images = []
        return bool(images)

    def _save_image_block(self, page_number: int, image_index: int, block: dict) -> Path | None:
        image_bytes = block.get("image")
        if not image_bytes:
            return None
        ext = str(block.get("ext") or "png").lower()
        ext = re.sub(r"[^a-z0-9]+", "", ext) or "png"
        path = self.image_dir / f"page_{page_number:04d}_img_{image_index:02d}.{ext}"
        path.write_bytes(image_bytes)
        return path

    def _column_for_bbox(self, bbox: tuple[float, float, float, float], page_width: float) -> int:
        center = (bbox[0] + bbox[2]) / 2
        return 0 if center < page_width / 2 else 1

    def _is_running_header_or_footer(self, bbox: tuple[float, float, float, float], page_height: float) -> bool:
        if bbox[3] < 48:
            return True
        if bbox[1] > page_height - 24:
            return True
        return False

    def _parse_book(
        self,
        chapters: list[ChapterInfo],
    ) -> tuple[list[QuestionRecord], dict[tuple[int, int], SolutionRecord]]:
        questions: list[QuestionRecord] = []
        solutions: dict[tuple[int, int], SolutionRecord] = {}
        loose_solutions: dict[tuple[int, int], SolutionRecord] = {}
        chapter_by_page: dict[int, ChapterInfo] = {}
        for chapter in chapters:
            for page_number in range(chapter.start_page, chapter.end_page + 1):
                chapter_by_page[page_number] = chapter

        state = "theory"
        current_chapter: ChapterInfo | None = None
        current_question: QuestionBuilder | None = None
        current_solution: SolutionRecord | None = None
        current_direction = RichText()
        collecting_direction = False
        current_reasoning_type = ""
        pending_type = False
        expected_question_number = 1
        expected_solution_number = 1
        loose_pending_number: int | None = None
        loose_pending_item: LineItem | None = None

        def finish_question() -> None:
            nonlocal current_question
            if current_question is None:
                return
            record = self._build_question_record(current_question)
            if record is not None:
                questions.append(record)
            current_question = None

        def finish_solution() -> None:
            nonlocal current_solution
            if current_solution is None:
                return
            if not current_solution.answer:
                current_solution = None
                return
            key = (current_solution.chapter.number, current_solution.question_number)
            if key not in solutions:
                current_solution.content = current_solution.content.strip()
                solutions[key] = current_solution
            else:
                existing = solutions[key]
                if current_solution.content.text and current_solution.content.text not in existing.content.text:
                    existing.content.append("\n")
                    existing.content.append(current_solution.content.strip())
                    existing.regions.extend(current_solution.regions)
            current_solution = None

        def add_loose_solution(
            chapter: ChapterInfo,
            number: int,
            answer: str,
            item: LineItem,
            rest: RichText,
        ) -> None:
            key = (chapter.number, number)
            if key in loose_solutions:
                return
            record = SolutionRecord(
                chapter=chapter,
                page_number=item.page_number,
                question_number=number,
                answer=answer.lower(),
            )
            if rest.text:
                record.append_line(item, rest)
            else:
                record._include_region(item)
            loose_solutions[key] = record

        for page_number in range(1, max(self.page_layouts) + 1):
            chapter = chapter_by_page.get(page_number)
            if chapter is not None and chapter != current_chapter:
                finish_question()
                finish_solution()
                current_chapter = chapter
                state = "theory"
                current_direction = RichText()
                collecting_direction = False
                current_reasoning_type = chapter.topic
                pending_type = False
                expected_question_number = 1
                expected_solution_number = 1
                loose_pending_number = None
                loose_pending_item = None
                self.logger.info(
                    "chapter=%s topic=%s pages=%s-%s",
                    chapter.number,
                    chapter.topic,
                    chapter.start_page,
                    chapter.end_page,
                )
            if current_chapter is None:
                continue
            page = self.page_layouts[page_number]
            for item in page.lines:
                text = item.text.strip()
                if not text:
                    continue
                section_text = normalize_text(text).strip()
                if SECTION_QUESTIONS_RE.match(section_text):
                    finish_solution()
                    state = "questions"
                    collecting_direction = False
                    pending_type = False
                    self.logger.info("page=%s section=QUESTIONS chapter=%s", page_number, current_chapter.number)
                    continue
                if SECTION_SOLUTIONS_RE.match(section_text):
                    finish_question()
                    state = "solutions"
                    collecting_direction = False
                    pending_type = False
                    self.logger.info("page=%s section=SOLUTIONS chapter=%s", page_number, current_chapter.number)
                    continue

                type_match = TYPE_RE.match(section_text)
                if type_match and state != "solutions":
                    type_text = type_match.group(1).strip(" :-\t")
                    if type_text:
                        current_reasoning_type = clean_heading(type_text)
                        pending_type = False
                    else:
                        pending_type = True
                    continue
                if pending_type and state != "solutions":
                    if not QUESTION_START_RE.match(section_text) and len(section_text) <= 80:
                        current_reasoning_type = clean_heading(section_text)
                        pending_type = False
                        continue
                    pending_type = False

                if state == "questions":
                    direction_match = DIRECTION_RE.match(section_text)
                    question_match = QUESTION_START_RE.match(section_text)
                    if direction_match and not question_match:
                        finish_question()
                        current_direction = strip_direction_prefix(item.rich).strip()
                        collecting_direction = True
                        continue
                    if collecting_direction and not question_match:
                        if not SECTION_SOLUTIONS_RE.match(section_text):
                            current_direction.append("\n")
                            current_direction.append(item.rich.strip())
                            continue
                    if question_match:
                        number = int(question_match.group(1))
                        if number != expected_question_number:
                            if collecting_direction:
                                current_direction.append("\n")
                                current_direction.append(item.rich.strip())
                            elif current_question is not None:
                                current_question.append_line(item)
                            continue
                        collecting_direction = False
                        finish_question()
                        current_question = QuestionBuilder(
                            chapter=current_chapter,
                            page_number=item.page_number,
                            question_number=number,
                            direction=strip_direction_prefix(current_direction).strip(),
                            reasoning_type=current_reasoning_type or current_chapter.topic,
                        )
                        marker_end = question_match.start(2)
                        rest = item.rich.slice(marker_end).strip()
                        if rest.text:
                            current_question.append_line(item, rest)
                        else:
                            current_question._include_region(item)
                        expected_question_number = number + 1
                        continue
                    if current_question is not None:
                        current_question.append_line(item)
                    continue

                if state == "solutions":
                    solution_match = SOLUTION_START_RE.match(section_text)
                    number_only_match = QUESTION_START_RE.match(section_text)
                    loose_answer_match = re.match(r"^\s*\(?\s*([a-eA-E])\s*\)\s*(.*)$", section_text)
                    if solution_match:
                        loose_number = int(solution_match.group(1))
                        loose_rest = item.rich.slice(solution_match.start(3)).strip()
                        add_loose_solution(
                            current_chapter,
                            loose_number,
                            solution_match.group(2),
                            item,
                            loose_rest,
                        )
                        loose_pending_number = None
                        loose_pending_item = None
                    elif (
                        number_only_match
                        and not number_only_match.group(2).strip()
                        and int(number_only_match.group(1)) >= 1
                    ):
                        loose_pending_number = int(number_only_match.group(1))
                        loose_pending_item = item
                    elif loose_pending_number is not None and loose_answer_match and loose_pending_item is not None:
                        loose_rest = item.rich.slice(loose_answer_match.start(2)).strip()
                        add_loose_solution(
                            current_chapter,
                            loose_pending_number,
                            loose_answer_match.group(1),
                            item,
                            loose_rest,
                        )
                        loose_pending_number = None
                        loose_pending_item = None
                    elif loose_answer_match is None:
                        loose_pending_number = None
                        loose_pending_item = None

                    if solution_match and int(solution_match.group(1)) == expected_solution_number:
                        finish_solution()
                        number = int(solution_match.group(1))
                        answer = solution_match.group(2).lower()
                        current_solution = SolutionRecord(
                            chapter=current_chapter,
                            page_number=item.page_number,
                            question_number=number,
                            answer=answer,
                        )
                        marker_end = solution_match.start(3)
                        rest = item.rich.slice(marker_end).strip()
                        if rest.text:
                            current_solution.append_line(item, rest)
                        else:
                            current_solution._include_region(item)
                        expected_solution_number = number + 1
                        continue
                    if (
                        number_only_match
                        and int(number_only_match.group(1)) == expected_solution_number
                        and not number_only_match.group(2).strip()
                    ):
                        finish_solution()
                        number = int(number_only_match.group(1))
                        current_solution = SolutionRecord(
                            chapter=current_chapter,
                            page_number=item.page_number,
                            question_number=number,
                            answer="",
                        )
                        current_solution._include_region(item)
                        expected_solution_number = number + 1
                        continue
                    if (
                        loose_answer_match
                        and current_solution is not None
                        and current_solution.answer
                        and current_chapter.topic == "Blood Relation"
                    ):
                        finish_solution()
                        number = expected_solution_number
                        current_solution = SolutionRecord(
                            chapter=current_chapter,
                            page_number=item.page_number,
                            question_number=number,
                            answer=loose_answer_match.group(1).lower(),
                        )
                        marker_end = loose_answer_match.start(2)
                        rest = item.rich.slice(marker_end).strip()
                        if rest.text:
                            current_solution.append_line(item, rest)
                        else:
                            current_solution._include_region(item)
                        expected_solution_number = number + 1
                        continue
                    if current_solution is not None and not current_solution.answer:
                        pending_answer = loose_answer_match
                        if pending_answer:
                            current_solution.answer = pending_answer.group(1).lower()
                            marker_end = pending_answer.start(2)
                            rest = item.rich.slice(marker_end).strip()
                            if rest.text:
                                current_solution.append_line(item, rest)
                            else:
                                current_solution._include_region(item)
                            continue
                    if current_solution is not None:
                        current_solution.append_line(item)

        finish_question()
        finish_solution()
        for key, loose_solution in loose_solutions.items():
            if key in solutions:
                solutions[key].answer = loose_solution.answer
                if not solutions[key].content.text.strip() and loose_solution.content.text.strip():
                    solutions[key].content = loose_solution.content
                    solutions[key].regions.extend(loose_solution.regions)
            else:
                solutions[key] = loose_solution
        self.logger.info("parsed_questions=%s detected_solutions=%s", len(questions), len(solutions))
        return questions, solutions

    def _build_question_record(self, builder: QuestionBuilder) -> QuestionRecord | None:
        content = builder.content.normalize().strip()
        if not content.text.strip():
            return None
        question_text, options, exam_name = split_question_content(content)
        if not question_text.text.strip() and not any(value.text.strip() for value in options.values()):
            return None
        return QuestionRecord(
            chapter=builder.chapter,
            page_number=builder.page_number,
            question_number=builder.question_number,
            direction=builder.direction.normalize().strip(),
            question_text=question_text.normalize().strip(),
            options={key: value.normalize().strip() for key, value in options.items()},
            exam_name=exam_name,
            reasoning_type=builder.reasoning_type or builder.chapter.topic,
            regions=builder.regions,
        )

    def _attach_solutions_and_images(
        self,
        doc: pymupdf.Document,
        questions: list[QuestionRecord],
        solutions: dict[tuple[int, int], SolutionRecord],
    ) -> None:
        for question in questions:
            key = (question.chapter.number, question.question_number)
            solution = solutions.get(key)
            regions = list(question.regions)
            if solution is not None:
                question.correct_answer = solution.answer
                question.solution_text = solution.content.normalize().strip()
                regions.extend(solution.regions)
            image_paths = self._asset_refs_for_regions(doc, question, regions)
            question.image_paths = image_paths

    def _asset_refs_for_regions(
        self,
        doc: pymupdf.Document,
        question: QuestionRecord,
        regions: list[Region],
    ) -> list[str]:
        refs: list[str] = []
        seen: set[str] = set()
        for region in regions:
            page = self.page_layouts[region.page_number]
            expanded_rect = region.expanded(8, page.width, page.height)
            expanded_bbox = bbox_from_rect(expanded_rect)
            overlapped_images = [
                image for image in page.images if image.column == region.column and bbox_overlaps(expanded_bbox, image.bbox)
            ]
            for image in overlapped_images:
                rel = image.path.relative_to(self.output_workbook.parent).as_posix()
                if rel not in seen:
                    refs.append(rel)
                    seen.add(rel)
            has_drawing = any(bbox_overlaps(expanded_bbox, drawing) for drawing in page.drawing_bboxes)
            visual_topic = question.chapter.topic in NON_VERBAL_TOPICS
            figure_words = re.search(
                r"\b(figure|diagram|table|dice|cube|venn|matrix|pyramid|mirror|water image|paper folding)\b",
                question.question_text.text + "\n" + question.solution_text.text,
                re.I,
            )
            option_text_total = sum(len(value.text.strip()) for value in question.options.values())
            sparse_visual_options = visual_topic and option_text_total <= 24
            if visual_topic or has_drawing or figure_words or sparse_visual_options:
                crop_path = self._render_region_crop(doc, question, region, expanded_rect)
                if crop_path is not None:
                    rel = crop_path.relative_to(self.output_workbook.parent).as_posix()
                    if rel not in seen:
                        refs.append(rel)
                        seen.add(rel)
        return refs

    def _render_region_crop(
        self,
        doc: pymupdf.Document,
        question: QuestionRecord,
        region: Region,
        rect: pymupdf.Rect,
    ) -> Path | None:
        if rect.is_empty or rect.width < 10 or rect.height < 10:
            return None
        page = doc[region.page_number - 1]
        matrix = pymupdf.Matrix(2, 2)
        safe_topic = re.sub(r"[^A-Za-z0-9]+", "_", question.chapter.topic).strip("_").lower()
        path = (
            self.crop_dir
            / f"ch_{question.chapter.number:02d}_{safe_topic}_q_{question.question_number:04d}_"
            f"p_{region.page_number:04d}_c_{region.column + 1}.png"
        )
        try:
            pix = page.get_pixmap(matrix=matrix, clip=rect, alpha=False)
            pix.save(path)
            return path
        except Exception as exc:
            self.logger.info(
                "crop failed chapter=%s question=%s page=%s: %s",
                question.chapter.number,
                question.question_number,
                region.page_number,
                exc,
            )
            return None

    def _build_stats(
        self,
        pages_count: int,
        parsed_questions: int,
        detected_answer_keys: int,
        error: str,
    ) -> ExtractionStats:
        applied_answers = 0
        for page in self.page_layouts.values():
            if page.used_ocr:
                self.logger.info("ocr_page=%s", page.page_number)
        # Applied answers are counted after solutions are attached by inspecting records in workbook writer.
        return ExtractionStats(
            pdf_name=self.pdf_path.name,
            pages_count=pages_count,
            parsed_questions=parsed_questions,
            detected_answer_keys=detected_answer_keys,
            applied_answers=applied_answers,
            missing_answers=parsed_questions,
            answer_coverage_pct=0.0,
            reasoning_questions_kept=parsed_questions,
            error=error,
        )

    def _write_workbook(self, questions: list[QuestionRecord], stats: ExtractionStats) -> None:
        stats.applied_answers = sum(1 for question in questions if question.correct_answer)
        stats.missing_answers = max(stats.parsed_questions - stats.applied_answers, 0)
        stats.answer_coverage_pct = (
            round((stats.applied_answers / stats.parsed_questions) * 100, 2) if stats.parsed_questions else 0.0
        )
        if self.sample_workbook.exists():
            workbook = load_workbook(self.sample_workbook, rich_text=True)
        else:
            workbook = Workbook()
            workbook.active.title = "Questions"
            workbook.create_sheet("Extraction Report")
        questions_ws = self._prepare_sheet(workbook, "Questions", QUESTIONS_COLUMNS)
        report_ws = self._prepare_sheet(workbook, "Extraction Report", REPORT_COLUMNS)
        self._write_questions_sheet(questions_ws, questions)
        self._write_report_sheet(report_ws, stats)
        workbook.save(self.output_workbook)

    def _write_failure_workbook(self, stats: ExtractionStats) -> None:
        if self.sample_workbook.exists():
            workbook = load_workbook(self.sample_workbook, rich_text=True)
        else:
            workbook = Workbook()
            workbook.active.title = "Questions"
            workbook.create_sheet("Extraction Report")
        questions_ws = self._prepare_sheet(workbook, "Questions", QUESTIONS_COLUMNS)
        report_ws = self._prepare_sheet(workbook, "Extraction Report", REPORT_COLUMNS)
        self._write_report_sheet(report_ws, stats)
        workbook.save(self.output_workbook)

    def _prepare_sheet(self, workbook: Workbook, title: str, headers: list[str]):
        if title in workbook.sheetnames:
            ws = workbook[title]
        else:
            ws = workbook.create_sheet(title)
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
        if ws.max_column > len(headers):
            ws.delete_cols(len(headers) + 1, ws.max_column - len(headers))
        for col_index, header in enumerate(headers, start=1):
            cell = ws.cell(1, col_index)
            cell.value = header
            if not cell.fill or cell.fill.fill_type is None:
                cell.fill = PatternFill("solid", fgColor="FFD9EAF7")
            cell.font = Font(name="Calibri", size=11, bold=True)
            cell.alignment = copy(cell.alignment) if cell.alignment else Alignment()
        return ws

    def _write_questions_sheet(self, ws, questions: list[QuestionRecord]) -> None:
        ws.freeze_panes = ws.freeze_panes or "A4"
        if ws.freeze_panes != "A4":
            ws.freeze_panes = "A4"
        self._apply_default_widths(ws)
        data_alignment = Alignment(wrap_text=True, vertical="top")
        row_template = self._row_style_template(ws, 2, len(QUESTIONS_COLUMNS))
        for row_index, question in enumerate(questions, start=2):
            values = [
                question.exam_name or None,
                question.page_number,
                question.question_number,
                question.direction,
                question.question_text,
                question.options["a"],
                question.options["b"],
                question.options["c"],
                workbook_option(question.options, "d"),
                question.correct_answer or None,
                question.reasoning_type,
                question.chapter.topic,
                question.solution_text,
                "\n".join(question.image_paths) if question.image_paths else None,
            ]
            for col_index, value in enumerate(values, start=1):
                cell = ws.cell(row_index, col_index)
                self._apply_cell_template(cell, row_template[col_index - 1])
                if isinstance(value, RichText):
                    cell.value = value.to_excel_value()
                else:
                    cell.value = safe_excel_scalar(value)
                if col_index in {4, 5, 6, 7, 8, 9, 13, 14}:
                    cell.alignment = data_alignment
            ws.row_dimensions[row_index].height = self._estimate_row_height(values)

    def _write_report_sheet(self, ws, stats: ExtractionStats) -> None:
        self._apply_default_widths(ws)
        row_template = self._row_style_template(ws, 2, len(REPORT_COLUMNS))
        values = [
            stats.pdf_name,
            stats.pages_count,
            stats.parsed_questions,
            stats.detected_answer_keys,
            stats.applied_answers,
            stats.missing_answers,
            stats.answer_coverage_pct,
            stats.reasoning_questions_kept,
            stats.error or None,
        ]
        for col_index, value in enumerate(values, start=1):
            cell = ws.cell(2, col_index)
            self._apply_cell_template(cell, row_template[col_index - 1])
            cell.value = safe_excel_scalar(value)
            if col_index in {1, 9}:
                cell.alignment = Alignment(wrap_text=True, vertical="top")

    def _apply_default_widths(self, ws) -> None:
        sample_widths = {
            "A": 45.0,
            "B": 14.0,
            "C": 17.0,
            "D": 45.0,
            "E": 45.0,
            "F": 28.0,
            "G": 44.0,
            "H": 45.0,
            "I": 42.0,
            "J": 12.0,
            "K": 22.0,
            "L": 37.0,
            "M": 55.0,
            "N": 45.0,
        }
        for col_index in range(1, ws.max_column + 1):
            letter = get_column_letter(col_index)
            if ws.column_dimensions[letter].width is None:
                ws.column_dimensions[letter].width = sample_widths.get(letter, 18.0)
            elif letter in sample_widths and ws.column_dimensions[letter].width < 8:
                ws.column_dimensions[letter].width = sample_widths[letter]

    def _row_style_template(self, ws, row_index: int, col_count: int):
        template = []
        for col_index in range(1, col_count + 1):
            cell = ws.cell(row_index, col_index)
            template.append(
                {
                    "font": copy(cell.font),
                    "fill": copy(cell.fill),
                    "border": copy(cell.border),
                    "alignment": copy(cell.alignment),
                    "number_format": cell.number_format,
                    "protection": copy(cell.protection),
                }
            )
        return template

    def _apply_cell_template(self, cell, template: dict) -> None:
        cell.font = copy(template["font"])
        cell.fill = copy(template["fill"])
        cell.border = copy(template["border"])
        cell.alignment = copy(template["alignment"])
        cell.number_format = template["number_format"]
        cell.protection = copy(template["protection"])

    def _estimate_row_height(self, values: list[object]) -> float:
        max_lines = 1
        for value in values:
            if isinstance(value, RichText):
                text = value.text
            elif value is None:
                continue
            else:
                text = str(value)
            hard_lines = text.count("\n") + 1
            soft_lines = max(1, math.ceil(len(max(text.split("\n"), key=len, default="")) / 55))
            max_lines = max(max_lines, hard_lines, soft_lines)
        return min(max(18.0, max_lines * 15.0), 240.0)

    def _write_log_summary(
        self,
        questions: list[QuestionRecord],
        solutions: dict[tuple[int, int], SolutionRecord],
        stats: ExtractionStats,
    ) -> None:
        self.logger.info("summary parsed_questions=%s", len(questions))
        self.logger.info("summary detected_answer_keys=%s", len(solutions))
        self.logger.info("summary applied_answers=%s", stats.applied_answers)
        self.logger.info("summary missing_answers=%s", stats.missing_answers)
        self.logger.info("summary answer_coverage_pct=%s", stats.answer_coverage_pct)
        by_chapter: dict[int, int] = {}
        for question in questions:
            by_chapter[question.chapter.number] = by_chapter.get(question.chapter.number, 0) + 1
        for chapter_number in sorted(by_chapter):
            self.logger.info("chapter=%s parsed_questions=%s", chapter_number, by_chapter[chapter_number])


def clean_heading(text: str) -> str:
    text = normalize_text(text)
    text = re.sub(r"\s+", " ", text).strip(" :-")
    return text


def safe_excel_scalar(value: object) -> object:
    if isinstance(value, str):
        return normalize_text(value)
    return value


def strip_direction_prefix(rich: RichText) -> RichText:
    text = rich.text
    match = DIRECTION_RE.match(text.strip())
    if not match:
        return rich.copy()
    stripped_left = len(text) - len(text.lstrip())
    prefix_len = stripped_left + match.start(1)
    if not match.group(1).strip():
        return RichText()
    return rich.slice(prefix_len).strip()


def split_question_content(content: RichText) -> tuple[RichText, dict[str, RichText], str]:
    content = content.normalize().strip()
    plain = content.text
    option_matches = list(OPTION_RE.finditer(plain))
    options = {"a": RichText(), "b": RichText(), "c": RichText(), "d": RichText(), "e": RichText()}
    if not option_matches:
        cleaned, sources = content.remove_regex(SOURCE_RE)
        return cleaned.strip(), options, "; ".join(dedupe(sources))

    question_part = content.slice(0, option_matches[0].start()).strip()
    all_sources: list[str] = []
    question_part, sources = question_part.remove_regex(SOURCE_RE)
    all_sources.extend(sources)
    for index, match in enumerate(option_matches):
        letter = match.group(1).lower()
        start = match.end()
        end = option_matches[index + 1].start() if index + 1 < len(option_matches) else len(plain)
        option_rich = content.slice(start, end).strip()
        option_rich, option_sources = option_rich.remove_regex(SOURCE_RE)
        all_sources.extend(option_sources)
        options[letter] = option_rich.strip()
    return question_part.strip(), options, "; ".join(dedupe(all_sources))


def workbook_option(options: dict[str, RichText], letter: str) -> RichText:
    value = options.get(letter, RichText()).copy()
    if letter == "d" and options.get("e") and options["e"].text.strip():
        if value.text.strip():
            value.append("\n")
        value.append("(e) ")
        value.append(options["e"].strip())
    return value


def dedupe(values: Iterable[str]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []
    for value in values:
        cleaned = re.sub(r"\s+", " ", value).strip()
        if not cleaned:
            continue
        lowered = cleaned.lower()
        if lowered in seen:
            continue
        seen.add(lowered)
        result.append(cleaned)
    return result


def discover_default_path(preferred: str, fallback: str) -> Path:
    preferred_path = Path(preferred)
    if preferred_path.exists():
        return preferred_path
    fallback_path = Path(fallback)
    if fallback_path.exists():
        return fallback_path
    return preferred_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Extract the reasoning book PDF into an Excel workbook matching the sample layout."
    )
    parser.add_argument(
        "--pdf",
        type=Path,
        default=discover_default_path("ReasoforCompetitionsFinalBook19-02-22.pdf", "data/input.pdf"),
        help="Input PDF path.",
    )
    parser.add_argument(
        "--sample",
        type=Path,
        default=discover_default_path("extracted_clean(1).xlsx", "extracted_clean.xlsx"),
        help="Sample workbook/template path.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("output/reasoning_book_extracted.xlsx"),
        help="Output workbook path.",
    )
    parser.add_argument(
        "--assets",
        type=Path,
        default=Path("output/assets"),
        help="Directory for extracted images and rendered figure crops.",
    )
    parser.add_argument(
        "--log",
        type=Path,
        default=Path("output/extraction.log"),
        help="Extraction log path.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    extractor = BookExtractor(
        pdf_path=args.pdf,
        sample_workbook=args.sample,
        output_workbook=args.output,
        assets_dir=args.assets,
        log_path=args.log,
    )
    stats = extractor.run()
    print(f"Output workbook: {args.output}")
    print(f"Extraction log: {args.log}")
    print(f"Parsed questions: {stats.parsed_questions}")
    print(f"Applied answers: {stats.applied_answers}")
    print(f"Answer coverage: {stats.answer_coverage_pct}%")
    if stats.error:
        print(f"Error: {stats.error}")


if __name__ == "__main__":
    main()
