from __future__ import annotations

import pymupdf


def main() -> None:
    pdf = pymupdf.open("data/input.pdf")

    for page_no in [7, 100, 200, 300, 400]:
        if page_no > len(pdf):
            continue

        page = pdf[page_no - 1]

        images = page.get_images(full=True)

        print(
            f"Page {page_no}: {len(images)} images"
        )


if __name__ == "__main__":
    main()