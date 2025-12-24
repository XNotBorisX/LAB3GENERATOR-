"""
Генератор Word-документов с использованием паттернов проектирования
"""

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from abc import ABC, abstractmethod
from typing import List, Optional, Dict, Any
import os
from datetime import datetime
from patterns import DocumentElement, DocumentBuilder, WordDocumentElementFactory


# ==================== ABSTRACT DOCUMENT GENERATOR ====================

class IDocumentGenerator(ABC):
    """Абстрактный генератор документов"""

    @abstractmethod
    def generate(self, builder: DocumentBuilder, output_path: str) -> str:
        pass


# ==================== WORD DOCUMENT GENERATOR ====================

class WordDocumentGenerator(IDocumentGenerator):
    """Генератор Word документов"""

    def __init__(self, title: str = "Документ"):
        self.title = title
        self.document = Document()
        self._setup_styles()

    def _setup_styles(self):
        """Настройка стилей документа"""
        styles = self.document.styles

        # Основной стиль текста
        if 'Normal' not in styles:
            style = self.document.styles.add_style('Normal', WD_STYLE_TYPE.PARAGRAPH)
            font = style.font
            font.name = 'Times New Roman'
            font.size = Pt(12)

        # Стиль заголовка 1
        if 'Heading 1' not in styles:
            style = self.document.styles.add_style('Heading 1', WD_STYLE_TYPE.PARAGRAPH)
            font = style.font
            font.name = 'Arial'
            font.size = Pt(16)
            font.bold = True
            font.color.rgb = RGBColor(0, 0, 0)

        # Стиль заголовка 2
        if 'Heading 2' not in styles:
            style = self.document.styles.add_style('Heading 2', WD_STYLE_TYPE.PARAGRAPH)
            font = style.font
            font.name = 'Arial'
            font.size = Pt(14)
            font.bold = True
            font.color.rgb = RGBColor(50, 50, 50)

    def add_title_page(self, title: Optional[str] = None,
                       subtitle: Optional[str] = None,
                       author: Optional[str] = None):
        """Добавить титульную страницу"""
        if title is None:
            title = self.title

        # Пустые строки перед заголовком
        for _ in range(5):
            self.document.add_paragraph()

        # Основной заголовок
        title_para = self.document.add_paragraph()
        title_run = title_para.add_run(title)
        title_run.font.size = Pt(24)
        title_run.font.bold = True
        title_run.font.name = 'Arial'
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Подзаголовок
        if subtitle:
            subtitle_para = self.document.add_paragraph()
            subtitle_run = subtitle_para.add_run(subtitle)
            subtitle_run.font.size = Pt(14)
            subtitle_run.italic = True
            subtitle_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Пустые строки
        for _ in range(10):
            self.document.add_paragraph()

        # Автор и дата
        if author:
            author_para = self.document.add_paragraph()
            author_run = author_para.add_run(f"Автор: {author}")
            author_run.font.size = Pt(12)
            author_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        date_para = self.document.add_paragraph()
        date_run = date_para.add_run(f"Дата создания: {datetime.now().strftime('%d.%m.%Y')}")
        date_run.font.size = Pt(12)
        date_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        # Разрыв страницы
        self.document.add_page_break()

    def _add_heading(self, text: str, level: int = 1):
        """Добавить заголовок"""
        if level == 1:
            self.document.add_heading(text, level=0).style = 'Heading 1'
        elif level == 2:
            self.document.add_heading(text, level=1).style = 'Heading 2'
        else:
            self.document.add_heading(text, level=2)

    def _add_paragraph(self, text: str, **formatting):
        """Добавить параграф"""
        paragraph = self.document.add_paragraph()

        # Настройка выравнивания
        align_dict = {
            'left': WD_ALIGN_PARAGRAPH.LEFT,
            'center': WD_ALIGN_PARAGRAPH.CENTER,
            'right': WD_ALIGN_PARAGRAPH.RIGHT,
            'justify': WD_ALIGN_PARAGRAPH.JUSTIFY
        }
        alignment = formatting.get('alignment', 'left')
        paragraph.alignment = align_dict.get(alignment, WD_ALIGN_PARAGRAPH.LEFT)

        # Добавление текста с форматированием
        run = paragraph.add_run(text)
        run.bold = formatting.get('bold', False)
        run.italic = formatting.get('italic', False)
        run.underline = formatting.get('underline', False)

        font_size = formatting.get('font_size', 12)
        font_name = formatting.get('font_name', 'Times New Roman')
        run.font.size = Pt(font_size)
        run.font.name = font_name

    def _add_list(self, items: List[str], numbered: bool = False):
        """Добавить список"""
        for item in items:
            if numbered:
                self.document.add_paragraph(item, style='List Number')
            else:
                self.document.add_paragraph(item, style='List Bullet')

    def _add_table(self, data: List[List[str]], headers: Optional[List[str]] = None):
        """Добавить таблицу"""
        if headers:
            data = [headers] + data

        rows = len(data)
        cols = len(data[0]) if data else 0

        if rows > 0 and cols > 0:
            table = self.document.add_table(rows=rows, cols=cols)
            table.style = 'Table Grid'

            for i, row_data in enumerate(data):
                row = table.rows[i]
                for j, cell_data in enumerate(row_data):
                    cell = row.cells[j]
                    cell.text = ''
                    cell.add_paragraph(str(cell_data))

    def _add_image(self, image_path: str, width: float = 6):
        """Добавить изображение"""
        if os.path.exists(image_path):
            self.document.add_picture(image_path, width=Inches(width))
            self.document.add_paragraph()
        else:
            self._add_paragraph(f"[Изображение не найдено: {image_path}]", italic=True)

    def _add_page_break(self):
        """Добавить разрыв страницы"""
        self.document.add_page_break()

    def generate(self, builder: DocumentBuilder, output_path: Optional[str] = None) -> str:
        """Сгенерировать документ из строителя"""

        # Создание титульной страницы (если нужно)
        # Можно добавить параметры в строитель для этого

        # Добавление всех элементов
        for element in builder.get_elements():
            element_type = element.get_type()
            element_data = element.to_dict()

            if element_type == 'heading':
                self._add_heading(
                    text=element_data['text'],
                    level=element_data.get('level', 1)
                )

            elif element_type == 'paragraph':
                formatting = {k: v for k, v in element_data.items()
                              if k not in ['type', 'text']}
                self._add_paragraph(text=element_data['text'], **formatting)

            elif element_type == 'list':
                self._add_list(
                    items=element_data['items'],
                    numbered=element_data.get('numbered', False)
                )

            elif element_type == 'table':
                self._add_table(
                    data=element_data['data'],
                    headers=element_data.get('headers')
                )

            elif element_type == 'image':
                self._add_image(element_data['path'])

            elif element_type == 'page_break':
                self._add_page_break()

        # Сохранение документа
        if output_path is None:
            output_path = f"{self.title}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"

        if not output_path.endswith('.docx'):
            output_path += '.docx'

        self.document.save(output_path)
        return os.path.abspath(output_path)


# ==================== GENERATOR FACTORY ====================

class DocumentGeneratorFactory:
    """Фабрика генераторов документов"""

    @staticmethod
    def create_word_generator(title: str = "Документ") -> WordDocumentGenerator:
        """Создать генератор Word документов"""
        return WordDocumentGenerator(title)

    @staticmethod
    def create_generator(generator_type: str, **kwargs) -> IDocumentGenerator:
        """Фабричный метод для создания генератора"""
        generators = {
            'word': WordDocumentGenerator
        }

        if generator_type not in generators:
            raise ValueError(f"Unknown generator type: {generator_type}")

        generator_class = generators[generator_type]
        return generator_class(**kwargs)


# ==================== SERVICE LAYER ====================

class DocumentService:
    """Сервис для работы с документами с внедрением зависимостей"""

    def __init__(self,
                 generator_factory: DocumentGeneratorFactory,
                 element_factory: WordDocumentElementFactory):
        self.generator_factory = generator_factory
        self.element_factory = element_factory

    def create_example_document(self, output_path: str = "example_report.docx") -> str:
        """Создать пример документа"""
        # Создаем строитель
        builder = DocumentBuilder(self.element_factory)

        # Добавляем элементы
        builder.add_heading("Технический отчет", level=1)
        builder.add_paragraph(
            "Данный документ был сгенерирован с помощью Python-скрипта. "
            "Это демонстрация возможностей генератора Word-файлов."
        )

        builder.add_heading("Основные функции", level=2)

        features = [
            "Создание заголовков разных уровней",
            "Форматирование текста (жирный, курсив, подчеркивание)",
            "Добавление списков (маркированных и нумерованных)",
            "Вставка таблиц с данными",
            "Добавление изображений",
            "Контроль разрывов страниц"
        ]
        builder.add_list(features)

        builder.add_heading("Пример таблицы", level=2)

        table_data = [
            ["Python", "3.9", "Высокоуровневый"],
            ["Java", "17", "Объектно-ориентированный"],
            ["C++", "20", "Компилируемый"]
        ]
        builder.add_table(table_data, headers=["Язык", "Версия", "Тип"])

        builder.add_paragraph(
            "Генератор Word-файлов на Python предоставляет удобный способ "
            "автоматического создания структурированных документов.",
            italic=True
        )

        # Создаем генератор и генерируем документ
        generator = self.generator_factory.create_word_generator("Пример отчета")
        return generator.generate(builder, output_path)

    def save_document(self,
                      builder: DocumentBuilder,
                      title: str,
                      output_path: str) -> str:
        """Сохранить документ"""
        generator = self.generator_factory.create_word_generator(title)
        return generator.generate(builder, output_path)