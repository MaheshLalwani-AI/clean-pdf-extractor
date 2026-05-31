from __future__ import annotations

from pprint import pprint

import pymupdf


def main() -> None:
    pdf = pymupdf.open("data/input.pdf")

    page = pdf[6]  # Page 7

    data = page.get_text("rawdict")

    print()
    print("=" * 80)
    print("TOP LEVEL KEYS")
    print("=" * 80)

    print(data.keys())

    print()
    print("=" * 80)
    print("FIRST BLOCK")
    print("=" * 80)

    pprint(data["blocks"][0])

    print()
    print("=" * 80)
    print("BLOCK COUNT")
    print("=" * 80)

    print(len(data["blocks"]))


if __name__ == "__main__":
    main()