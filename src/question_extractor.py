from __future__ import annotations

import re

from models import PageData, Question

QUESTION_START = re.compile(r"^(\d+)\.\s*(.*)$")

OPTION_PATTERN = re.compile(
    r"\((a|b|c|d)\)\s*(.*?)(?=\s*\((?:a|b|c|d)\)|$)",
    re.IGNORECASE,
)


class QuestionParser:
    def parse_page(
        self,
        page: PageData,
    ) -> list[Question]:
        questions: list[Question] = []

        current_number: int | None = None
        current_lines: list[str] = []

        for line in page.lines:
            line = line.strip()

            match = QUESTION_START.match(line)

            if match:
                if current_number is not None:
                    question = self._build_question(
                        current_number,
                        page.page_number,
                        current_lines,
                    )

                    if question:
                        questions.append(question)

                current_number = int(match.group(1))
                current_lines = [match.group(2).strip()]

            elif current_number is not None:
                current_lines.append(line)

        if current_number is not None:
            question = self._build_question(
                current_number,
                page.page_number,
                current_lines,
            )

            if question:
                questions.append(question)

        return questions

    def _build_question(
        self,
        question_number: int,
        page_number: int,
        lines: list[str],
    ) -> Question | None:

        text_lines: list[str] = []

        options: dict[str, str] = {
            "a": "",
            "b": "",
            "c": "",
            "d": "",
        }

        current_option: str | None = None

        for line in lines:
            line = line.strip()

            matches = list(OPTION_PATTERN.finditer(line))

            if matches:
                for match in matches:
                    letter = match.group(1).lower()
                    value = match.group(2).strip()

                    if options[letter]:
                        options[letter] += " " + value
                    else:
                        options[letter] = value

                    current_option = letter

            else:
                if current_option:
                    options[current_option] += " " + line
                else:
                    text_lines.append(line)

        if (
            not options["a"]
            or not options["b"]
            or not options["c"]
            or not options["d"]
        ):
            return None

        question_text = " ".join(
            x.strip()
            for x in text_lines
            if x.strip()
        )

        return Question(
            question_number=question_number,
            page_number=page_number,
            question_text=question_text,
            option_a=options["a"].strip(),
            option_b=options["b"].strip(),
            option_c=options["c"].strip(),
            option_d=options["d"].strip(),
        )