"""
Основной модуль для парсинга DOCX документов.
"""

import argparse
import json
import os
import sys
from typing import List, Optional

import docx
from loguru import logger
from pydantic import BaseModel, Field


class Table(BaseModel):
    """
    Модель для представления таблицы.
    """

    title: str = Field(..., description="Заголовок таблицы")
    headers: List[str] = Field(..., description="Список заголовков столбцов")
    items: List[dict] = Field([], description="Содержимое таблицы в виде списка словарей")


class Section(BaseModel):
    """
    Модель для представления раздела документа.
    """

    title: str = Field(..., description="Название раздела")
    tables: List[Table] = Field([], description="Список таблиц в разделе")
    images: List[str] = Field([], description="Список путей к извлеченным изображениям")


class DocxParser:
    """
    Класс для парсинга DOCX документов.
    """

    def __init__(self, file_path: str, output_dir: str = "output_images"):
        """
        Инициализирует парсер.

        Args:
            file_path: Путь к DOCX файлу.
            output_dir: Директория для сохранения извлеченных изображений.
        """
        self.file_path = file_path
        self.output_dir = output_dir
        if not os.path.exists(self.output_dir):
            os.makedirs(self.output_dir)
            logger.info(f"Создана директория для изображений: {self.output_dir}")

        try:
            self.document = docx.Document(file_path)
        except Exception as e:
            logger.error(f"Не удалось открыть или прочитать файл: {e}")
            raise

    @staticmethod
    def _normalize_text(txt: str) -> str:
        """
        Нормализует текст (удаляет пробелы по краям и заменяет переносы строк).
        """
        return txt.strip().replace("\n", " ")

    def _parse_table_content(self, table: docx.table.Table, headers: List[str]) -> List[dict]:
        """
        Извлекает содержимое таблицы с учетом объединенных ячеек.
        """
        items = []
        merged_cells_map = [[False for _ in row.cells] for row in table.rows]

        for i, row in enumerate(table.rows[1:]):
            for j, cell in enumerate(row.cells):
                if merged_cells_map[i + 1][j]:
                    continue

                is_merged = False
                try:
                    vmerge = cell._tc.tcPr.vMerge
                    if vmerge is not None and vmerge.val == "restart":
                        is_merged = True
                except (AttributeError, KeyError):
                    pass

                span = 1
                if is_merged:
                    for k in range(i + 2, len(table.rows)):
                        next_cell = table.rows[k].cells[j]
                        try:
                            if next_cell._tc.tcPr.vMerge is None:
                                break
                            span += 1
                        except (AttributeError, KeyError):
                            break
                    for k in range(1, span):
                        merged_cells_map[i + 1 + k][j] = True

                value_to_fill = self._normalize_text(cell.text)
                for k in range(span):
                    if len(items) <= i + k:
                        items.append({})
                    items[i + k][headers[j]] = value_to_fill

            for j, cell in enumerate(row.cells):
                if headers[j] not in items[i]:
                    items[i][headers[j]] = self._normalize_text(cell.text)

        return [item for item in items if item]

    @staticmethod
    def remap_table_headers(table: Table, header_map: dict[str, str]) -> Table:
        """
        Переименовывает заголовки таблицы и ключи в элементах на основе предоставленной карты.

        Args:
            table: Исходный объект таблицы.
            header_map: Словарь для сопоставления {'старый_заголовок': 'новый_заголовок'}.

        Returns:
            Новый объект таблицы с обновленными заголовками и элементами.
        """
        new_items = []
        for item in table.items:
            new_item = {}
            for original_header, new_header in header_map.items():
                if original_header in item:
                    new_item[new_header] = item.get(original_header)
            if new_item:
                new_items.append(new_item)

        return Table(
            title=table.title,
            headers=[header_map[h] for h in table.headers if h in header_map],
            items=new_items,
        )

    def parse(self) -> List[Section]:
        """
        Парсит DOCX файл, извлекая разделы, таблицы и изображения.

        Returns:
            Список разделов с таблицами и изображениями.
        """
        logger.info(f"Начало обработки файла: {self.file_path}")

        image_parts_by_rid = {r.rId: r.target_part for r in self.document.part.rels.values() if "image" in r.reltype}

        sections: List[Section] = []
        current_section: Optional[Section] = None
        prev_paragraph_text = ""

        iterator = iter(self.document.element.body)
        for block in iterator:
            if isinstance(block, docx.oxml.text.paragraph.CT_P):
                p = docx.text.paragraph.Paragraph(block, self.document)
                if p.style and p.style.name in ["Heading 1", "Heading 2"]:
                    if current_section is not None:
                        sections.append(current_section)
                    current_section = Section(title=self._normalize_text(p.text))
                    logger.debug(f"Найден раздел: {p.text}")

                # Извлечение изображений
                if current_section:
                    for blip in p._p.xpath(".//a:blip"):
                        rid = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                        if rid in image_parts_by_rid:
                            image_part = image_parts_by_rid[rid]
                            image_filename = os.path.basename(image_part.partname)
                            save_path = os.path.join(self.output_dir, image_filename)

                            if not os.path.exists(save_path):
                                with open(save_path, "wb") as img_file:
                                    img_file.write(image_part.blob)
                                logger.info(f"Сохранено изображение: {save_path}")

                            if save_path not in current_section.images:
                                current_section.images.append(save_path)
                                logger.debug(
                                    f"Добавлена ссылка на изображение '{save_path}' в раздел '{current_section.title}'"
                                )

                prev_paragraph_text = self._normalize_text(p.text)

            elif isinstance(block, docx.oxml.table.CT_Tbl):
                if current_section is None:
                    logger.warning("Найдена таблица вне раздела. Она будет проигнорирована.")
                    continue

                table = docx.table.Table(block, self.document)
                if not table.rows:
                    logger.warning("Найдена пустая таблица.")
                    continue

                headers = [self._normalize_text(cell.text) for cell in table.rows[0].cells]
                table_title = prev_paragraph_text if prev_paragraph_text else "Без названия"
                table_items = self._parse_table_content(table, headers)

                current_section.tables.append(Table(title=table_title, headers=headers, items=table_items))
                logger.debug(f"Добавлена таблица '{table_title}' с {len(table_items)} элементами.")
                prev_paragraph_text = ""

        if current_section is not None:
            sections.append(current_section)

        logger.info(f"Документ обработан. Найдено {len(sections)} разделов.")
        return sections


def setup_logger(debug: bool):
    """
    Настраивает логгер.
    """
    logger.remove()
    level = "DEBUG" if debug else "INFO"
    logger.add(sys.stderr, level=level)
    if debug:
        logger.add("file_{time}.log", level="DEBUG", rotation="10 MB")
        logger.info("Включен режим отладки.")


def main():
    """
    Основная функция для запуска парсера из командной строки.
    """
    parser = argparse.ArgumentParser(description="Парсер DOCX документов для извлечения разделов и таблиц.")
    parser.add_argument("file_path", type=str, help="Путь к DOCX файлу для обработки.")
    parser.add_argument("--debug", action="store_true", help="Включить отладочный режим логирования.")
    args = parser.parse_args()

    setup_logger(args.debug)

    try:
        parser_instance = DocxParser(args.file_path)
        parsed_data = parser_instance.parse()
        json_output = json.dumps(
            [section.model_dump() for section in parsed_data],
            ensure_ascii=False,
            indent=2,
        )
        print(json_output)
    except FileNotFoundError:
        logger.error(f"Файл не найден: {args.file_path}")
        sys.exit(1)
    except Exception as e:
        logger.exception(f"Произошла непредсказуемая ошибка при обработке файла: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
