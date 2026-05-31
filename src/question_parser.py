from __future__ import annotations

import re

from models import Question


QUESTION_PATTERN = re.compile(
    r"(?m)^\s*(\d+)\.\s*"
)

OPTION_PATTERN = re.compile(
    r"\(\s*([abcd])\s*\)\s*(.*?)(?=(\(\s*[abcd]\s*\)|$))",
    re.IGNORECASE | re.DOTALL,
)


class QuestionParser:
    def parse_page(
        self,
        page_number: int,
        text: str,
    ) -> list[Question]:
        questions: list[Question] = []

        matches = list(
            QUESTION_PATTERN.finditer(text)
        )

        for index, match in enumerate(matches):
            question_number = int(
                match.group(1)
            )

            start = match.end()

            if index + 1 < len(matches):
                end = matches[index + 1].start()
            else:
                end = len(text)

            block = text[start:end].strip()

            question = self._parse_question_block(
                page_number=page_number,
                question_number=question_number,
                block=block,
            )

            if question:
                questions.append(question)

        return questions

    def _parse_question_block(
        self,
        page_number: int,
        question_number: int,
        block: str,
    ) -> Question | None:
        option_matches = list(
            OPTION_PATTERN.finditer(block)
        )

        if len(option_matches) < 4:
            return None

        question_text = block[
            : option_matches[0].start()
        ].strip()

        options = {
            "a": "",
            "b": "",
            "c": "",
            "d": "",
        }

        for match in option_matches:
            option_letter = (
                match.group(1)
                .lower()
            )

            option_text = (
                match.group(2)
                .replace("\n", " ")
                .strip()
            )

            options[option_letter] = option_text

        return Question(
            question_number=question_number,
            page_number=page_number,
            question_text=question_text,
            option_a=options["a"],
            option_b=options["b"],
            option_c=options["c"],
            option_d=options["d"],
        )