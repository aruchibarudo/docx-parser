"""
Тесты для парсера DOCX.
"""

import os
import sys
import pytest

# Добавляем src в PYTHONPATH, чтобы можно было импортировать main
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "../src")))

from main import DocxParser, Section, Table


@pytest.fixture(scope="module")
def sample_file_path():
    """
    Фикстура, предоставляющая путь к тестовому файлу.
    Предполагается, что файл sample.docx находится в корне проекта.
    """
    path = "sample.docx"
    if not os.path.exists(path):
        pytest.fail(f"Тестовый файл не найден: {path}. Запустите create_sample_docx.py")
    return path


def test_parse_document_sections(sample_file_path):
    """
    Тестирует правильность определения количества разделов.
    """
    parser = DocxParser(sample_file_path)
    sections = parser.parse()
    assert len(sections) == 3
    assert sections[0].title == "Раздел 1: Введение"
    assert sections[1].title == "Раздел 2: Анализ"
    assert sections[2].title == "Раздел 3: Результаты"


def test_parse_document_tables(sample_file_path):
    """
    Тестирует правильность нахождения таблиц, их заголовков и содержимого,
    включая обработку объединенных ячеек.
    """
    parser = DocxParser(sample_file_path)
    sections = parser.parse()

    # --- Проверяем раздел 1 (сложная таблица) ---
    assert len(sections[0].tables) == 1
    table1 = sections[0].tables[0]
    assert table1.title == "Таблица 1.1: Основные показатели"
    assert table1.headers == ["Категория", "Параметр", "Значение"]

    # Проверяем содержимое таблицы
    expected_items1 = [
        {"Категория": "Физические", "Параметр": "Скорость", "Значение": "100 км/ч"},
        {"Категория": "Физические", "Параметр": "Масса new line", "Значение": "500 кг"},
        {"Категория": "Физические", "Параметр": "Ускорение", "Значение": "5 м/с²"},
        {"Категория": "Экономические", "Параметр": "Стоимость", "Значение": "1000 USD"},
    ]
    assert table1.items == expected_items1

    # --- Проверяем раздел 2 (нет таблиц) ---
    assert len(sections[1].tables) == 0

    # --- Проверяем раздел 3 (простая таблица) ---
    assert len(sections[2].tables) == 1
    table2 = sections[2].tables[0]
    assert table2.title == "Таблица 3.1: Итоговые данные"
    assert table2.headers == ["Параметр", "Результат"]
    expected_items2 = [{"Параметр": "Точность", "Результат": "95%"}]
    assert table2.items == expected_items2
