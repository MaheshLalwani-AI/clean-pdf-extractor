from __future__ import annotations

import pymupdf

from models import TextRun


class LayoutExtractor:
    def __init__(
        self,
        pdf_path: str,
    ) -> None:
        self.pdf_path = pdf_path

    def extract_page(
        self,
        page_number: int,
    ) -> list[TextRun]:
        pdf = pymupdf.open(
            self.pdf_path
        )

        page = pdf[page_number - 1]

        raw = page.get_text(
            "rawdict"
        )

        runs: list[TextRun] = []

        for block_index, block in enumerate(
            raw["blocks"]
        ):
            if "lines" not in block:
                continue

            for line_index, line in enumerate(
                block["lines"]
            ):
                for span_index, span in enumerate(
                    line["spans"]
                ):
                    text = "".join(
                        char["c"]
                        for char in span.get(
                            "chars",
                            [],
                        )
                    )

                    if not text.strip():
                        continue

                    runs.append(
                        TextRun(
                            text=text,
                            font=span.get(
                                "font",
                                "",
                            ),
                            size=float(
                                span.get(
                                    "size",
                                    0,
                                )
                            ),
                            flags=int(
                                span.get(
                                    "flags",
                                    0,
                                )
                            ),
                            bbox=tuple(
                                span.get(
                                    "bbox"
                                )
                            ),
                            page_number=page_number,
                            block_index=block_index,
                            line_index=line_index,
                            span_index=span_index,
                        )
                    )

        return runs