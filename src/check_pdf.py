import pymupdf

pdf = pymupdf.open("data/input.pdf")

print(f"Pages: {len(pdf)}")

page = pdf[4]

print(page.get_text()[:5000])