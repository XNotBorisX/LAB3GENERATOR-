"""
Графический интерфейс с внедрением зависимостей
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import os
from patterns import (
    DocumentBuilder,
    WordDocumentElementFactory,
    ElementFactoryRegistry
)
from word_generator import DocumentGeneratorFactory, DocumentService


class WordGeneratorGUI:
    """Графический интерфейс для генератора Word-файлов"""

    def __init__(self, document_service: DocumentService):
        self.document_service = document_service
        self.root = tk.Tk()
        self.root.title("Генератор Word-документов")
        self.root.geometry("900x700")

        # Инициализация строителя
        self.element_factory = WordDocumentElementFactory()
        self.builder = DocumentBuilder(self.element_factory)

        # Настройка стилей
        self.setup_styles()

        # Создание интерфейса
        self.create_widgets()

    def setup_styles(self):
        """Настройка стилей для интерфейса"""
        style = ttk.Style()
        style.theme_use('clam')
        self.root.configure(bg='#f0f0f0')

    def create_widgets(self):
        """Создание виджетов интерфейса"""

        # Заголовок
        title_frame = tk.Frame(self.root, bg='#2c3e50', height=60)
        title_frame.pack(fill=tk.X)
        title_frame.pack_propagate(False)

        title_label = tk.Label(
            title_frame,
            text="ГЕНЕРАТОР WORD-ДОКУМЕНТОВ",
            font=('Arial', 18, 'bold'),
            fg='white',
            bg='#2c3e50'
        )
        title_label.pack(expand=True)

        # Основной контейнер
        main_container = tk.Frame(self.root, bg='#f0f0f0')
        main_container.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)

        # Левая панель - параметры документа
        left_panel = tk.Frame(main_container, bg='white', relief=tk.RAISED, bd=2)
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))

        # Правая панель - предпросмотр и управление
        right_panel = tk.Frame(main_container, bg='white', relief=tk.RAISED, bd=2)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        # ========== ЛЕВАЯ ПАНЕЛЬ ==========

        # Заголовок левой панели
        left_title = tk.Label(
            left_panel,
            text="Параметры документа",
            font=('Arial', 12, 'bold'),
            bg='#3498db',
            fg='white',
            width=25
        )
        left_title.pack(pady=10)

        # Поля для ввода
        input_frame = tk.Frame(left_panel, bg='white')
        input_frame.pack(padx=15, pady=10, fill=tk.X)

        # Название документа
        tk.Label(input_frame, text="Название документа:",
                 bg='white', font=('Arial', 10)).grid(row=0, column=0, sticky=tk.W, pady=5)
        self.title_entry = tk.Entry(input_frame, width=30, font=('Arial', 10))
        self.title_entry.grid(row=0, column=1, pady=5, padx=(5, 0))
        self.title_entry.insert(0, "Мой документ")

        # Автор
        tk.Label(input_frame, text="Автор:",
                 bg='white', font=('Arial', 10)).grid(row=1, column=0, sticky=tk.W, pady=5)
        self.author_entry = tk.Entry(input_frame, width=30, font=('Arial', 10))
        self.author_entry.grid(row=1, column=1, pady=5, padx=(5, 0))
        self.author_entry.insert(0, "Аноним")

        # Подзаголовок
        tk.Label(input_frame, text="Подзаголовок:",
                 bg='white', font=('Arial', 10)).grid(row=2, column=0, sticky=tk.W, pady=5)
        self.subtitle_entry = tk.Entry(input_frame, width=30, font=('Arial', 10))
        self.subtitle_entry.grid(row=2, column=1, pady=5, padx=(5, 0))

        # Кнопки добавления элементов
        buttons_frame = tk.Frame(left_panel, bg='white')
        buttons_frame.pack(pady=20)

        # Кнопки в две колонки
        button_configs = [
            ("Заголовок", self.add_heading_dialog),
            ("Текст", self.add_text_dialog),
            ("Список", self.add_list_dialog),
            ("Таблица", self.add_table_dialog),
            ("Изображение", self.add_image_dialog),
            ("Разрыв страницы", self.add_page_break)
        ]

        for i, (text, command) in enumerate(button_configs):
            row = i // 2
            col = i % 2

            btn = tk.Button(
                buttons_frame,
                text=text,
                command=command,
                bg='#3498db',
                fg='white',
                font=('Arial', 10, 'bold'),
                width=12,
                height=2,
                relief=tk.RAISED,
                bd=2
            )
            btn.grid(row=row, column=col, padx=5, pady=5)

        # Кнопка очистки
        clear_btn = tk.Button(
            left_panel,
            text="Очистить всё",
            command=self.clear_all,
            bg='#e74c3c',
            fg='white',
            font=('Arial', 10, 'bold'),
            width=20,
            height=2
        )
        clear_btn.pack(pady=10)

        # Информация о документе
        info_frame = tk.Frame(left_panel, bg='white', relief=tk.GROOVE, bd=1)
        info_frame.pack(pady=20, padx=10, fill=tk.X)

        info_label = tk.Label(
            info_frame,
            text="Информация о документе:",
            font=('Arial', 10, 'bold'),
            bg='white'
        )
        info_label.pack(pady=5)

        self.info_text = tk.Text(info_frame, height=5, width=30, font=('Arial', 9))
        self.info_text.pack(padx=5, pady=5)
        self.info_text.config(state=tk.DISABLED)

        # ========== ПРАВАЯ ПАНЕЛЬ ==========

        # Заголовок правой панели
        right_title = tk.Label(
            right_panel,
            text="Содержание документа",
            font=('Arial', 12, 'bold'),
            bg='#2ecc71',
            fg='white'
        )
        right_title.pack(fill=tk.X, pady=10)

        # Область предпросмотра
        preview_frame = tk.Frame(right_panel, bg='white')
        preview_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # Текстовая область для предпросмотра
        self.preview_text = scrolledtext.ScrolledText(
            preview_frame,
            wrap=tk.WORD,
            font=('Courier New', 10),
            height=20
        )
        self.preview_text.pack(fill=tk.BOTH, expand=True)

        # Панель управления внизу
        control_frame = tk.Frame(right_panel, bg='white')
        control_frame.pack(fill=tk.X, pady=10, padx=10)

        # Кнопка создания документа
        create_btn = tk.Button(
            control_frame,
            text="СОЗДАТЬ И СОХРАНИТЬ",
            command=self.create_and_save_document,
            bg='#27ae60',
            fg='white',
            font=('Arial', 12, 'bold'),
            height=2,
            width=20
        )
        create_btn.pack(side=tk.LEFT, padx=(0, 10))

        # Кнопка примера
        example_btn = tk.Button(
            control_frame,
            text="СОЗДАТЬ ПРИМЕР",
            command=self.create_example,
            bg='#9b59b6',
            fg='white',
            font=('Arial', 12, 'bold'),
            height=2,
            width=15
        )
        example_btn.pack(side=tk.LEFT, padx=(0, 10))

        # Кнопка экспорта конфигурации
        export_btn = tk.Button(
            control_frame,
            text="ЭКСПОРТ КОНФИГ",
            command=self.export_config,
            bg='#3498db',
            fg='white',
            font=('Arial', 12, 'bold'),
            height=2,
            width=15
        )
        export_btn.pack(side=tk.LEFT)

        # Статусная строка
        self.status_label = tk.Label(
            right_panel,
            text="Готов к работе",
            bg='#34495e',
            fg='white',
            font=('Arial', 10),
            anchor=tk.W
        )
        self.status_label.pack(fill=tk.X, side=tk.BOTTOM)

    # ========== ДИАЛОГОВЫЕ ОКНА ==========

    def add_heading_dialog(self):
        """Диалоговое окно для добавления заголовка"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Добавить заголовок")
        dialog.geometry("400x250")
        dialog.resizable(False, False)
        dialog.configure(bg='white')
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="Добавить заголовок",
                 font=('Arial', 14, 'bold'), bg='white').pack(pady=10)

        tk.Label(dialog, text="Текст заголовка:",
                 font=('Arial', 10), bg='white').pack(pady=5)

        heading_text = tk.Text(dialog, height=3, width=40, font=('Arial', 10))
        heading_text.pack(pady=5)

        tk.Label(dialog, text="Уровень заголовка:",
                 font=('Arial', 10), bg='white').pack(pady=5)

        level_var = tk.IntVar(value=1)
        level_frame = tk.Frame(dialog, bg='white')
        level_frame.pack(pady=5)

        for i in range(1, 4):
            rb = tk.Radiobutton(
                level_frame,
                text=f"Уровень {i}",
                variable=level_var,
                value=i,
                bg='white',
                font=('Arial', 10)
            )
            rb.pack(side=tk.LEFT, padx=10)

        button_frame = tk.Frame(dialog, bg='white')
        button_frame.pack(pady=20)

        def add_heading():
            text = heading_text.get("1.0", tk.END).strip()
            if text:
                self.builder.add_heading(text, level_var.get())
                self.update_preview()
                dialog.destroy()
            else:
                messagebox.showwarning("Внимание", "Введите текст заголовка")

        tk.Button(
            button_frame,
            text="Добавить",
            command=add_heading,
            bg='#3498db',
            fg='white',
            font=('Arial', 10, 'bold'),
            width=10
        ).pack(side=tk.LEFT, padx=5)

        tk.Button(
            button_frame,
            text="Отмена",
            command=dialog.destroy,
            bg='#95a5a6',
            fg='white',
            font=('Arial', 10),
            width=10
        ).pack(side=tk.LEFT, padx=5)

    def add_text_dialog(self):
        """Диалоговое окно для добавления текста"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Добавить текст")
        dialog.geometry("500x400")
        dialog.configure(bg='white')
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="Добавить текст",
                 font=('Arial', 14, 'bold'), bg='white').pack(pady=10)

        tk.Label(dialog, text="Текст:", font=('Arial', 10), bg='white').pack(pady=5)

        text_widget = scrolledtext.ScrolledText(dialog, height=10, width=50, font=('Arial', 10))
        text_widget.pack(pady=5, padx=10)

        format_frame = tk.Frame(dialog, bg='white')
        format_frame.pack(pady=10)

        bold_var = tk.BooleanVar()
        italic_var = tk.BooleanVar()

        tk.Checkbutton(format_frame, text="Жирный", variable=bold_var,
                       bg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)
        tk.Checkbutton(format_frame, text="Курсив", variable=italic_var,
                       bg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)

        button_frame = tk.Frame(dialog, bg='white')
        button_frame.pack(pady=20)

        def add_text():
            text = text_widget.get("1.0", tk.END).strip()
            if text:
                self.builder.add_paragraph(
                    text,
                    bold=bold_var.get(),
                    italic=italic_var.get()
                )
                self.update_preview()
                dialog.destroy()
            else:
                messagebox.showwarning("Внимание", "Введите текст")

        tk.Button(
            button_frame,
            text="Добавить",
            command=add_text,
            bg='#3498db',
            fg='white',
            font=('Arial', 10, 'bold'),
            width=10
        ).pack(side=tk.LEFT, padx=5)

        tk.Button(
            button_frame,
            text="Отмена",
            command=dialog.destroy,
            bg='#95a5a6',
            fg='white',
            font=('Arial', 10),
            width=10
        ).pack(side=tk.LEFT, padx=5)

    def add_list_dialog(self):
        """Диалоговое окно для добавления списка"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Добавить список")
        dialog.geometry("500x450")
        dialog.configure(bg='white')
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="Добавить список",
                 font=('Arial', 14, 'bold'), bg='white').pack(pady=10)

        type_frame = tk.Frame(dialog, bg='white')
        type_frame.pack(pady=10)

        list_type = tk.StringVar(value="bullet")

        tk.Radiobutton(type_frame, text="Маркированный", variable=list_type,
                       value="bullet", bg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)
        tk.Radiobutton(type_frame, text="Нумерованный", variable=list_type,
                       value="number", bg='white', font=('Arial', 10)).pack(side=tk.LEFT, padx=10)

        tk.Label(dialog, text="Элементы списка (по одному на строку):",
                 font=('Arial', 10), bg='white').pack(pady=5)

        list_text = scrolledtext.ScrolledText(dialog, height=12, width=50, font=('Arial', 10))
        list_text.pack(pady=5, padx=10)

        button_frame = tk.Frame(dialog, bg='white')
        button_frame.pack(pady=20)

        def add_list():
            items_text = list_text.get("1.0", tk.END).strip()
            if items_text:
                items = [item.strip() for item in items_text.split('\n') if item.strip()]
                if items:
                    self.builder.add_list(
                        items,
                        numbered=list_type.get() == 'number'
                    )
                    self.update_preview()
                    dialog.destroy()
                else:
                    messagebox.showwarning("Внимание", "Введите элементы списка")
            else:
                messagebox.showwarning("Внимание", "Введите элементы списка")

        tk.Button(
            button_frame,
            text="Добавить",
            command=add_list,
            bg='#3498db',
            fg='white',
            font=('Arial', 10, 'bold'),
            width=10
        ).pack(side=tk.LEFT, padx=5)

        tk.Button(
            button_frame,
            text="Отмена",
            command=dialog.destroy,
            bg='#95a5a6',
            fg='white',
            font=('Arial', 10),
            width=10
        ).pack(side=tk.LEFT, padx=5)

    def add_table_dialog(self):
        """Диалоговое окно для добавления таблицы"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Добавить таблицу")
        dialog.geometry("600x500")
        dialog.configure(bg='white')
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="Добавить таблицу",
                 font=('Arial', 14, 'bold'), bg='white').pack(pady=10)

        size_frame = tk.Frame(dialog, bg='white')
        size_frame.pack(pady=10)

        tk.Label(size_frame, text="Строки:", font=('Arial', 10), bg='white').pack(side=tk.LEFT, padx=5)
        rows_spinbox = tk.Spinbox(size_frame, from_=1, to=20, width=5, font=('Arial', 10))
        rows_spinbox.pack(side=tk.LEFT, padx=5)
        rows_spinbox.delete(0, tk.END)
        rows_spinbox.insert(0, "3")

        tk.Label(size_frame, text="Столбцы:", font=('Arial', 10), bg='white').pack(side=tk.LEFT, padx=5)
        cols_spinbox = tk.Spinbox(size_frame, from_=1, to=10, width=5, font=('Arial', 10))
        cols_spinbox.pack(side=tk.LEFT, padx=5)
        cols_spinbox.delete(0, tk.END)
        cols_spinbox.insert(0, "3")

        tk.Label(dialog, text="Заголовки столбцов (через запятую, необязательно):",
                 font=('Arial', 10), bg='white').pack(pady=5)

        headers_entry = tk.Entry(dialog, width=60, font=('Arial', 10))
        headers_entry.pack(pady=5)

        tk.Label(dialog, text="Данные таблицы (вводите построчно, ячейки через запятую):",
                 font=('Arial', 10), bg='white').pack(pady=5)

        table_text = scrolledtext.ScrolledText(dialog, height=10, width=65, font=('Courier New', 10))
        table_text.pack(pady=5, padx=10)

        button_frame = tk.Frame(dialog, bg='white')
        button_frame.pack(pady=20)

        def add_table():
            try:
                rows = int(rows_spinbox.get())
                cols = int(cols_spinbox.get())

                headers_text = headers_entry.get().strip()
                headers = [h.strip() for h in headers_text.split(',')] if headers_text else None

                data_text = table_text.get("1.0", tk.END).strip()
                if data_text:
                    data_lines = [line.strip() for line in data_text.split('\n') if line.strip()]
                    data = []

                    for line in data_lines:
                        cells = [cell.strip() for cell in line.split(',')]
                        if len(cells) > cols:
                            cells = cells[:cols]
                        elif len(cells) < cols:
                            cells += [''] * (cols - len(cells))
                        data.append(cells)

                    self.builder.add_table(data, headers)
                    self.update_preview()
                    dialog.destroy()
                else:
                    empty_data = [['' for _ in range(cols)] for _ in range(rows)]
                    self.builder.add_table(empty_data, headers)
                    self.update_preview()
                    dialog.destroy()

            except ValueError:
                messagebox.showerror("Ошибка", "Введите корректные числа для строк и столбцов")

        tk.Button(
            button_frame,
            text="Добавить",
            command=add_table,
            bg='#3498db',
            fg='white',
            font=('Arial', 10, 'bold'),
            width=10
        ).pack(side=tk.LEFT, padx=5)

        tk.Button(
            button_frame,
            text="Отмена",
            command=dialog.destroy,
            bg='#95a5a6',
            fg='white',
            font=('Arial', 10),
            width=10
        ).pack(side=tk.LEFT, padx=5)

    def add_image_dialog(self):
        """Диалоговое окно для добавления изображения"""
        file_path = filedialog.askopenfilename(
            title="Выберите изображение",
            filetypes=[
                ("Изображения", "*.jpg *.jpeg *.png *.bmp *.gif"),
                ("Все файлы", "*.*")
            ]
        )

        if file_path:
            self.builder.add_image(file_path)
            self.update_preview()

    def add_page_break(self):
        """Добавить разрыв страницы"""
        self.builder.add_page_break()
        self.update_preview()

    # ========== ОСНОВНЫЕ ФУНКЦИИ ==========

    def update_preview(self):
        """Обновить предпросмотр документа"""
        self.preview_text.delete(1.0, tk.END)

        elements = self.builder.get_elements()
        for i, element in enumerate(elements):
            self.preview_text.insert(tk.END, f"[{i + 1}] ")

            element_type = element.get_type()
            element_data = element.to_dict()

            if element_type == 'heading':
                level = element_data.get('level', 1)
                self.preview_text.insert(tk.END, f"Заголовок (Уровень {level}): {element_data['text']}\n")

            elif element_type == 'paragraph':
                text_preview = element_data['text'][:50] + "..." if len(element_data['text']) > 50 else element_data[
                    'text']
                bold = "Ж" if element_data.get('bold') else ""
                italic = "К" if element_data.get('italic') else ""
                format_str = f"[{bold}{italic}]" if bold or italic else ""
                self.preview_text.insert(tk.END, f"Текст{format_str}: {text_preview}\n")

            elif element_type == 'list':
                list_type = "Нумерованный" if element_data.get('numbered') else "Маркированный"
                items_count = len(element_data.get('items', []))
                self.preview_text.insert(tk.END, f"Список ({list_type}, {items_count} элементов)\n")

            elif element_type == 'table':
                rows = len(element_data.get('data', []))
                cols = len(element_data.get('data', [0])) if rows > 0 else 0
                self.preview_text.insert(tk.END, f"Таблица ({rows}x{cols})\n")

            elif element_type == 'image':
                filename = os.path.basename(element_data.get('path', ''))
                self.preview_text.insert(tk.END, f"Изображение: {filename}\n")

            elif element_type == 'page_break':
                self.preview_text.insert(tk.END, "--- РАЗРЫВ СТРАНИЦЫ ---\n")

            self.preview_text.insert(tk.END, "\n")

        # Обновить информацию о документе
        self.update_document_info()

    def update_document_info(self):
        """Обновить информацию о документе"""
        elements = self.builder.get_elements()

        counts = {
            'heading': 0,
            'paragraph': 0,
            'list': 0,
            'table': 0,
            'image': 0,
            'page_break': 0
        }

        for element in elements:
            element_type = element.get_type()
            counts[element_type] = counts.get(element_type, 0) + 1

        info_text = f"Элементов: {len(elements)}\n"
        info_text += f"Заголовков: {counts['heading']}\n"
        info_text += f"Параграфов: {counts['paragraph']}\n"
        info_text += f"Списков: {counts['list']}\n"
        info_text += f"Таблиц: {counts['table']}\n"
        info_text += f"Изображений: {counts['image']}\n"
        info_text += f"Разрывов: {counts['page_break']}"

        self.info_text.config(state=tk.NORMAL)
        self.info_text.delete(1.0, tk.END)
        self.info_text.insert(1.0, info_text)
        self.info_text.config(state=tk.DISABLED)

    def create_and_save_document(self):
        """Создать и сохранить документ"""
        if not self.builder.get_elements():
            messagebox.showwarning("Внимание", "Добавьте элементы в документ")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word документы", "*.docx"), ("Все файлы", "*.*")],
            initialfile=f"{self.title_entry.get()}.docx"
        )

        if file_path:
            try:
                title = self.title_entry.get().strip() or "Мой документ"

                # Используем сервис для сохранения документа
                saved_path = self.document_service.save_document(
                    builder=self.builder,
                    title=title,
                    output_path=file_path
                )

                self.status_label.config(text=f"Документ сохранен: {saved_path}")
                messagebox.showinfo("Успех", f"Документ сохранен:\n{saved_path}")

                # Предложить открыть документ
                if messagebox.askyesno("Открыть", "Хотите открыть сохраненный документ?"):
                    os.startfile(saved_path) if os.name == 'nt' else os.system(f'open "{saved_path}"')

            except Exception as e:
                messagebox.showerror("Ошибка", f"Ошибка при сохранении:\n{str(e)}")

    def create_example(self):
        """Создать пример документа"""
        try:
            # Используем сервис для создания примера
            saved_path = self.document_service.create_example_document()

            # Очищаем текущий строитель и создаем новый для примера
            self.element_factory = WordDocumentElementFactory()
            self.builder = DocumentBuilder(self.element_factory)

            # Добавляем элементы примера
            self.builder.add_heading("Пример документа", level=1)
            self.builder.add_paragraph(
                "Это пример документа, созданного с помощью генератора Word-файлов. "
                "Документ демонстрирует различные возможности форматирования."
            )
            self.builder.add_heading("Основные функции", level=2)
            self.builder.add_list([
                "Создание заголовков разных уровней",
                "Форматирование текста",
                "Добавление таблиц и списков",
                "Вставка изображений",
                "Контроль разрывов страниц"
            ])
            self.builder.add_heading("Пример таблицы", level=2)
            self.builder.add_table([
                ["Python", "3.9", "Высокоуровневый"],
                ["Java", "17", "Объектно-ориентированный"],
                ["C++", "20", "Компилируемый"]
            ], headers=["Язык", "Версия", "Тип"])
            self.builder.add_paragraph(
                "Это пример обычного текста с курсивом.",
                italic=True
            )

            self.update_preview()
            self.status_label.config(text=f"Пример создан и сохранен: {saved_path}")

        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при создании примера:\n{str(e)}")

    def export_config(self):
        """Экспортировать конфигурацию документа"""
        if not self.builder.get_elements():
            messagebox.showwarning("Внимание", "Документ пуст")
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=".json",
            filetypes=[("JSON файлы", "*.json"), ("Все файлы", "*.*")],
            initialfile="document_config.json"
        )

        if file_path:
            try:
                import json
                config_data = {
                    "title": self.title_entry.get().strip() or "Мой документ",
                    "author": self.author_entry.get().strip() or "Аноним",
                    "subtitle": self.subtitle_entry.get().strip() or "",
                    "elements": self.builder.to_dict_list()
                }

                with open(file_path, 'w', encoding='utf-8') as f:
                    json.dump(config_data, f, ensure_ascii=False, indent=2)

                messagebox.showinfo("Успех", f"Конфигурация экспортирована:\n{file_path}")

            except Exception as e:
                messagebox.showerror("Ошибка", f"Ошибка при экспорте:\n{str(e)}")

    def clear_all(self):
        """Очистить весь документ"""
        if self.builder.get_elements():
            if messagebox.askyesno("Подтверждение", "Очистить весь документ?"):
                self.element_factory = WordDocumentElementFactory()
                self.builder = DocumentBuilder(self.element_factory)
                self.update_preview()
                self.status_label.config(text="Документ очищен")
        else:
            messagebox.showinfo("Информация", "Документ уже пуст")

    def run(self):
        """Запустить приложение"""
        self.root.mainloop()