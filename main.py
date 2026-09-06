"""Точка входа для форматирования DOCX."""

import argparse

from gostify.formatter import format_document


def main():
    parser = argparse.ArgumentParser(description="Форматирование DOCX по ГОСТ")
    parser.add_argument("input", help="путь к исходному DOCX-файлу")
    parser.add_argument(
        "-c", "--toc", dest="include_toc", action="store_true",
        help="добавить содержание в начало документа",
    )
    parser.add_argument(
        "-t", "--title", dest="title_path",
        help="добавить титульный лист из указанного DOCX-файла",
    )
    args = parser.parse_args()
    format_document(args.input, include_toc=args.include_toc,
                    title_path=args.title_path)


if __name__ == "__main__":
    main()
