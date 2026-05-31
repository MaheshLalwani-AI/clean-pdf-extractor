from __future__ import annotations

import pymupdf


class QuestionExtractor:
    def __init__(self, pdf_path: str):
        self.pdf_path = pdf_path

    def extract_pages(self) -> list[tuple[int, str]]:
        pdf = pymupdf.open(self.pdf_path)

        pages: list[tuple[int, str]] = []

        for page_no in range(len(pdf)):
            text = pdf[page_no].get_text()

            pages.append(
                (
                    page_no + 1,
                    text,
                )
            )

        return pages