import pymupdf

pdf = pymupdf.open("data/input.pdf")

for page_no in range(len(pdf)):
    text = pdf[page_no].get_text()

    if "ANSWER" in text.upper():
        print(page_no + 1)

    if "SOLUTION" in text.upper():
        print(page_no + 1)