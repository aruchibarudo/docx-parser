"""
Скрипт для глубокой инспекции стилей и форматов параграфов в DOCX.

Этот скрипт итерирует по каждому параграфу в документе, определяет его стиль
и пытается извлечь 'outline_level' из определения этого стиля,
используя прямой доступ к XML. Это помогает диагностировать, почему
стандартные методы могут не работать.
"""

import sys
import docx
from loguru import logger

# Настройка логгера
logger.remove()
logger.add(sys.stderr, level="INFO")


def inspect_paragraph_styles(file_path: str):
    """
    Анализирует каждый параграф, его стиль и outline_level.
    """
    logger.info(f"Начинаю глубокий анализ параграфов в файле: {file_path}")
    try:
        document = docx.Document(file_path)
        logger.info(f"Всего параграфов в документе: {len(document.paragraphs)}")
        print("-" * 40)

        found_headings = False
        for i, p in enumerate(document.paragraphs):
            if not p.text.strip():
                continue  # Пропускаем пустые параграфы

            style_name = p.style.name if p.style else "No Style"

            # Получаем outline_level из стиля параграфа
            outline_level = None
            if p.style and p.style.paragraph_format:
                style_p_fmt = p.style.paragraph_format
                # Прямой доступ к XML элемента стиля
                outline_lvl_element = style_p_fmt._element.xpath("./w:outlineLvl")
                if outline_lvl_element:
                    # Значение 'val' хранится в пространстве имен w
                    val = outline_lvl_element[0].get(
                        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val"
                    )
                    if val:
                        outline_level = int(val)

            if outline_level is not None:
                found_headings = True
                print(f"Параграф #{i + 1}: '{p.text[:50]}...'")
                print(f"  Стиль: '{style_name}'")
                print(f"  Уровень структуры (outline_level): {outline_level}")
                print("-" * 20)

        if not found_headings:
            logger.warning("В параграфах документа не найдено стилей с outline_level.")

    except FileNotFoundError:
        logger.error(f"Файл не найден: {file_path}")
    except Exception as e:
        logger.exception(f"Произошла ошибка: {e}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("\nИспользование: pipenv run python style_inspector.py <путь_к_файлу.docx>\n")
    else:
        inspect_paragraph_styles(sys.argv[1])
