from __future__ import annotations

import pymupdf


def main() -> None:
    pdf = pymupdf.open("data/input.pdf")

    page = pdf[6]

    data = page.get_text("rawdict")

    count = 0

    for block in data["blocks"]:
        if "lines" not in block:
            continue

        for line in block["lines"]:
            for span in line["spans"]:
                text = "".join(
                    ch["c"]
                    for ch in span.get("chars", [])
                )

                text = text.strip()

                if not text:
                    continue

                print("=" * 80)
                print("TEXT :", repr(text[:100]))
                print("FONT :", span.get("font"))
                print("FLAGS:", span.get("flags"))
                print("SIZE :", span.get("size"))

                count += 1

                if count >= 30:
                    return


if __name__ == "__main__":
    main()