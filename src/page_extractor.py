from __future__ import annotations

import pymupdf

from models import PageData


class PageExtractor:
    def __init__(
        self,
        pdf_path: str,
    ) -> None:
        self.pdf_path = pdf_path

    def extract_page(
        self,
        page_number: int,
    ) -> PageData:
        pdf = pymupdf.open(
            self.pdf_path
        )

        page = pdf[page_number - 1]

        data = page.get_text("dict")

        lines: list[str] = []

        for block in data["blocks"]:
            if block.get("type") != 0:
                continue

            for line in block.get(
                "lines",
                [],
            ):
                parts: list[str] = []

                for span in line.get(
                    "spans",
                    [],
                ):
                    text = span.get(
                        "text",
                        "",
                    )

                    if text:
                        parts.append(text)

                line_text = (
                    "".join(parts)
                    .replace("\xa0", " ")
                    .strip()
                )

                if line_text:
                    lines.append(
                        line_text
                    )

        return PageData(
            page_number=page_number,
            lines=lines,
        )

    def extract_pages(
        self,
    ) -> list[PageData]:
        pdf = pymupdf.open(
            self.pdf_path
        )

        results: list[
            PageData
        ] = []

        for page_number in range(
            1,
            len(pdf) + 1,
        ):
            results.append(
                self.extract_page(
                    page_number
                )
            )

        return results