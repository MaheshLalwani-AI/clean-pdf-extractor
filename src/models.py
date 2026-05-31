from __future__ import annotations

from dataclasses import dataclass, field


@dataclass(slots=True)
class TextRun:
    text: str

    font: str

    size: float

    flags: int

    bbox: tuple[float, float, float, float]

    page_number: int

    block_index: int

    line_index: int

    span_index: int

    @property
    def is_bold(self) -> bool:
        return "bold" in self.font.lower()

    @property
    def is_italic(self) -> bool:
        font = self.font.lower()

        return (
            "italic" in font
            or "oblique" in font
        )


@dataclass(slots=True)
class Question:
    question_number: int

    page_number: int

    question_runs: list[TextRun] = field(
        default_factory=list
    )

    option_a_runs: list[TextRun] = field(
        default_factory=list
    )

    option_b_runs: list[TextRun] = field(
        default_factory=list
    )

    option_c_runs: list[TextRun] = field(
        default_factory=list
    )

    option_d_runs: list[TextRun] = field(
        default_factory=list
    )

    answer: str | None = None

    solution_runs: list[TextRun] = field(
        default_factory=list
    )