from __future__ import annotations

from collections import defaultdict

from models import TextRun


class LayoutReconstructor:
    def reconstruct_lines(
        self,
        runs: list[TextRun],
    ) -> list[str]:
        groups: dict[float, list[TextRun]] = defaultdict(list)

        for run in runs:
            y = round(run.bbox[1], 1)
            groups[y].append(run)

        lines: list[str] = []

        for y in sorted(groups):
            row = sorted(
                groups[y],
                key=lambda r: r.bbox[0],
            )

            text = "".join(
                run.text
                for run in row
            )

            text = text.strip()

            if text:
                lines.append(text)

        return lines