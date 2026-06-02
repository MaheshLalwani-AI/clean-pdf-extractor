from __future__ import annotations

from dataclasses import dataclass


@dataclass(slots=True)
class PageData:
    page_number: int
    lines: list[str]


@dataclass(slots=True)
class Question:
    question_number: int
    page_number: int

    question_text: str

    option_a: str
    option_b: str
    option_c: str
    option_d: str