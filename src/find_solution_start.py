import pymupdf

pdf = pymupdf.open("data/input.pdf")

for page_no in range(15, 25):
    text = pdf[page_no - 1].get_text()

    print()
    print("=" * 80)
    print(f"PAGE {page_no}")
    print("=" * 80)

    print(text[:500])