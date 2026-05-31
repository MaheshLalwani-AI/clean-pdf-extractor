from question_extractor import QuestionExtractor


def main() -> None:
    extractor = QuestionExtractor("data/input.pdf")

    pages = extractor.extract_pages()

    for page_number, text in pages:
        if page_number < 8:
            continue

        if page_number > 20:
            continue

        print()
        print("=" * 120)
        print(f"PAGE {page_number}")
        print("=" * 120)
        print()

        print(text[:1500])


if __name__ == "__main__":
    main()