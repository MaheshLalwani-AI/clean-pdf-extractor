from __future__ import annotations

import pymupdf


def main() -> None:
    pdf = pymupdf.open("data/input.pdf")

    page = pdf[6]

    data = page.get_text("dict")

    count = 0

    for block in data["blocks"]:
        if block.get("type") != 0:
            continue

        for line in block.get("lines", []):
            text = ""

            for span in line.get("spans", []):
                text += span.get("text", "")

            text = text.strip()

            if text:
                print(repr(text))

                count += 1

                if count >= 100:
                    return


if __name__ == "__main__":
    main()