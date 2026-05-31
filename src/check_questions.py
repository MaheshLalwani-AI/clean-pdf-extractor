import pymupdf

pdf = pymupdf.open("data/input.pdf")

for page_no in range(6, 12):
    page = pdf[page_no]

    print("=" * 100)
    print(f"PAGE {page_no + 1}")
    print("=" * 100)

    text = page.get_text()

    print(text[:10000])