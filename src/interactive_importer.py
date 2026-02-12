"""
Интерактивный импортер для DOCX файлов.
"""

import argparse
import json
import sys
from typing import List, Dict

from loguru import logger

# Предполагаем, что модели и парсер находятся в src.main
# Может потребоваться корректировка импорта в зависимости от структуры проекта
from main import DocxParser, Section, Table, setup_logger


def get_user_wishes(sections: List[Section]) -> List[Section]:
    """
    Интерактивно запрашивает у пользователя, какие разделы обрабатывать.
    """
    if not sections:
        return []

    print("Найдены следующие разделы:")
    for i, section in enumerate(sections):
        print(f"  [{i + 1}] {section.title} ({len(section.tables)} таблиц)")

    while True:
        try:
            choice = input(
                "\nВведите номера разделов для обработки (через запятую) или оставьте пустым для обработки всех: "
            )
            if not choice:
                return sections

            selected_indices = [int(i.strip()) - 1 for i in choice.split(",")]

            if any(i < 0 or i >= len(sections) for i in selected_indices):
                print("Ошибка: Введен неверный номер раздела. Попробуйте еще раз.")
                continue

            return [sections[i] for i in selected_indices]
        except ValueError:
            print("Ошибка: Введите номера в виде чисел, разделенных запятыми.")


def map_table_headers(table: Table) -> Table:
    """
    Интерактивно собирает сопоставления для заголовков таблицы от пользователя.
    """
    print(f'\n--- Обработка таблицы: "{table.title}" ---')
    print(f"Найдены заголовки: {table.headers}")

    header_map = {}
    for header in table.headers:
        new_header = input(f'  - Сопоставьте "{header}" с полем JSON (оставьте пустым, чтобы пропустить): ')
        if new_header:
            header_map[header] = new_header

    if not header_map:
        # Если пользователь ничего не ввел, возвращаем исходную таблицу без изменений
        return table

    # Используем новый метод из DocxParser для переименования
    return DocxParser.remap_table_headers(table, header_map)


def main():
    """
    Основная функция для запуска интерактивного импортера.
    """
    parser = argparse.ArgumentParser(description="Интерактивный импортер DOCX документов.")
    parser.add_argument("file_path", type=str, help="Путь к DOCX файлу для обработки.")
    parser.add_argument("--debug", action="store_true", help="Включить отладочный режим логирования.")
    parser.add_argument(
        "--output-dir", type=str, default="output_images", help="Директория для сохранения изображений."
    )
    args = parser.parse_args()

    setup_logger(args.debug)

    try:
        parser_instance = DocxParser(args.file_path, output_dir=args.output_dir)
        parsed_data = parser_instance.parse()

        # Шаг 1: Получить пожелания пользователя по разделам
        selected_sections = get_user_wishes(parsed_data)

        processed_sections = []
        for section in selected_sections:
            processed_tables = []
            for table in section.tables:
                # Шаг 2: Сопоставить заголовки для каждой таблицы
                mapped_table = map_table_headers(table)
                processed_tables.append(mapped_table)

            processed_section = section.model_copy(update={"tables": processed_tables})
            processed_sections.append(processed_section)

        # Шаг 3: Генерация JSON
        json_output = json.dumps(
            [section.model_dump() for section in processed_sections],
            ensure_ascii=False,
            indent=2,
        )
        print(json_output)

    except FileNotFoundError:
        logger.error(f"Файл не найден: {args.file_path}")
        sys.exit(1)
    except Exception as e:
        logger.exception(f"Произошла непредсказуемая ошибка: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
