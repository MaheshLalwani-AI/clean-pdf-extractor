import pymupdf

pdf = pymupdf.open("data/input.pdf")

for page_no in range(1, 25):
    text = pdf[page_no - 1].get_text()

    if "QUESTIONS" in text.upper():
        print(f"QUESTIONS found on page {page_no}")

    if "ANSWERS" in text.upper():
        print(f"ANSWERS found on page {page_no}")

    if "ANSWER KEY" in text.upper():
        print(f"ANSWER KEY found on page {page_no}")