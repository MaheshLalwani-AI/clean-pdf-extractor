from __future__ import annotations

import re

from models import PageData, Question

QUESTION_START = re.compile(
    r"^(\d+)\.\s*(.*)$"
)


class QuestionParser:
    def parse_page(
        self,
        page: PageData,
    ) -> list[Question]:

        current_number: int | None = None
        current_lines: list[str] = []

        for line in page.lines:
            line = line.strip()

            match = QUESTION_START.match(line)

            if match:

                if current_number == 21:
                    print()
                    print("=" * 80)
                    print("QUESTION 21 BLOCK")
                    print("=" * 80)

                    print(
                        "\n".join(current_lines)
                    )

                    print()

                current_number = int(
                    match.group(1)
                )

                current_lines = [
                    match.group(2).strip()
                ]

            elif current_number is not None:
                current_lines.append(line)

        return []