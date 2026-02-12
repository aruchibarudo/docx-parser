"""
Скрипт для генерации тестового DOCX-файла со сложной таблицей.
"""

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.shared import Inches


def create_sample_document(filename="sample.docx"):
    """
    Создает документ с разделами и таблицами (включая объединенные ячейки)
    для тестирования.
    """
    document = Document()

    # Раздел 1
    document.add_heading("Раздел 0", level=1)
    document.add_paragraph("Документ")
    document.add_heading("Раздел 1: Введение", level=2)
    document.add_paragraph("Это первый раздел документа.")

    document.add_paragraph("Таблица 1.1: Основные показатели")
    table1 = document.add_table(rows=5, cols=3)
    table1.style = "Table Grid"

    # Заголовки
    hdr_cells = table1.rows[0].cells
    hdr_cells[0].text = "Категория"
    hdr_cells[1].text = "Параметр"
    hdr_cells[2].text = "Значение"

    # Данные для таблицы
    # Текст для объединенных ячеек указывается только в первой
    items = [
        ("Физические", "Скорость ", "100 км/ч"),
        ("", "Масса\nnew line", "500 кг"),
        ("", "Ускорение", "5 м/с²"),
        ("Экономические", "Стоимость", "1000 USD"),
    ]

    # Заполнение таблицы данными
    for i, (cat, param, val) in enumerate(items):
        row_cells = table1.rows[i + 1].cells
        row_cells[0].text = cat
        row_cells[1].text = param
        row_cells[2].text = val

    # Выполняем объединение ячеек
    a = table1.cell(1, 0)
    b = table1.cell(2, 0)
    c = table1.cell(3, 0)
    A = a.merge(b)
    A.merge(c)
    # Вертикальное выравнивание для красоты
    table1.cell(1, 0).vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    document.add_paragraph("Некоторый текст между таблицами.")

    # Раздел 2
    document.add_heading("Раздел 2: Анализ", level=2)
    document.add_paragraph("Во втором разделе нет таблиц.")

    # Раздел 3
    document.add_heading("Раздел 3: Результаты", level=2)
    document.add_paragraph("Третий раздел с простой таблицей.")

    document.add_paragraph("Таблица 3.1: Итоговые данные")
    table2 = document.add_table(rows=2, cols=2)
    table2.style = "Table Grid"
    hdr_cells2 = table2.rows[0].cells
    hdr_cells2[0].text = "Параметр"
    hdr_cells2[1].text = "Результат"
    row_cells2_1 = table2.rows[1].cells
    row_cells2_1[0].text = "Точность"
    row_cells2_1[1].text = "95%"

    document.save(filename)
    print(f"Файл '{filename}' с корректно объединенными ячейками успешно создан.")


if __name__ == "__main__":
    create_sample_document()
