"""
Скрипт для распаковки и исследования внутреннего XML-содержимого .docx файла.

.docx файлы на самом деле являются zip-архивами, содержащими XML-файлы,
которые определяют структуру и форматирование документа. Этот скрипт
позволяет заглянуть "под капот" и увидеть ключевые файлы:
- word/styles.xml: Определения всех стилей.
- word/document.xml: Основное содержимое документа.
"""

import sys
import zipfile
import xml.dom.minidom
from loguru import logger

# Настройка логгера
logger.remove()
logger.add(sys.stderr, level="INFO")


def unpack_docx(file_path: str):
    """
    Распаковывает .docx файл в памяти и выводит содержимое
    styles.xml и document.xml.
    """
    logger.info(f"Открываю файл: {file_path}")
    try:
        with zipfile.ZipFile(file_path, "r") as docx_zip:
            # --- Показываем styles.xml ---
            try:
                styles_xml_content = docx_zip.read("word/styles.xml")
                dom_styles = xml.dom.minidom.parseString(styles_xml_content)
                pretty_styles = dom_styles.toprettyxml(indent="  ")

                print("\n" + "=" * 20 + " word/styles.xml " + "=" * 20)
                print(pretty_styles)
                logger.info("Успешно извлек и отформатировал styles.xml")

            except KeyError:
                logger.error("Файл 'word/styles.xml' не найден в архиве.")

            # --- Показываем document.xml ---
            try:
                document_xml_content = docx_zip.read("word/document.xml")
                dom_document = xml.dom.minidom.parseString(document_xml_content)
                pretty_document = dom_document.toprettyxml(indent="  ")

                print("\n" + "=" * 20 + " word/document.xml " + "=" * 20)
                print(pretty_document)
                logger.info("Успешно извлек и отформатировал document.xml")

            except KeyError:
                logger.error("Файл 'word/document.xml' не найден в архиве.")

    except FileNotFoundError:
        logger.error(f"Файл не найден: {file_path}")
    except zipfile.BadZipFile:
        logger.error(f"Файл не является корректным zip-архивом (или поврежден): {file_path}")
    except Exception as e:
        logger.exception(f"Произошла непредвиденная ошибка: {e}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("\nИспользование: pipenv run python docx_unpacker.py <путь_к_вашему_файлу.docx>\n")
    else:
        unpack_docx(sys.argv[1])
