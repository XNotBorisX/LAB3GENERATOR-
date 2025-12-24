"""
Главный файл для запуска генератора Word-документов с DI
"""

import tkinter as tk
from patterns import DIContainer
from word_generator import (
    DocumentGeneratorFactory,
    WordDocumentElementFactory,
    DocumentService
)
from interface import WordGeneratorGUI


def configure_di_container():
    """Настройка контейнера внедрения зависимостей"""

    # Очищаем контейнер (на всякий случай)
    DIContainer.clear()

    # Регистрируем фабрики как синглтоны
    DIContainer.register(DocumentGeneratorFactory, singleton=True)
    DIContainer.register(WordDocumentElementFactory, singleton=True)

    # Регистрируем сервис
    DIContainer.register(DocumentService, singleton=True)


def create_service_with_di() -> DocumentService:
    """Создание сервиса с внедрением зависимостей"""

    # Получаем зависимости из контейнера
    generator_factory = DIContainer.resolve(DocumentGeneratorFactory)
    element_factory = DIContainer.resolve(WordDocumentElementFactory)

    # Создаем сервис с инъекцией зависимостей
    return DocumentService(
        generator_factory=generator_factory,
        element_factory=element_factory
    )


def create_service_manual() -> DocumentService:
    """Создание сервиса вручную (без DI контейнера)"""

    # Создаем фабрики
    generator_factory = DocumentGeneratorFactory()
    element_factory = WordDocumentElementFactory()

    # Создаем сервис с инъекцией зависимостей
    return DocumentService(
        generator_factory=generator_factory,
        element_factory=element_factory
    )


def main():
    """Основная функция запуска программы"""

    try:
        # Проверка наличия необходимых библиотек
        try:
            from docx import Document
            print("=" * 50)
            print("ГЕНЕРАТОР WORD-ДОКУМЕНТОВ")
            print("=" * 50)
            print("Версия: 3.0 (с паттернами проектирования)")
            print("Используемые паттерны:")
            print("  - Factory Method")
            print("  - Abstract Factory")
            print("  - Dependency Injection")
            print("=" * 50)

        except ImportError:
            print("Библиотека python-docx не установлена.")
            print("Установите её командой: pip install python-docx")

            # Создаем окно с ошибкой
            root = tk.Tk()
            root.title("Ошибка установки")
            root.geometry("400x200")
            root.configure(bg='white')

            tk.Label(root, text="ОШИБКА УСТАНОВКИ",
                     font=('Arial', 14, 'bold'), fg='red', bg='white').pack(pady=20)

            tk.Label(root, text="Библиотека python-docx не установлена!",
                     font=('Arial', 12), bg='white').pack(pady=10)

            tk.Label(root, text="Установите её командой:",
                     font=('Arial', 10), bg='white').pack(pady=5)

            tk.Label(root, text="pip install python-docx",
                     font=('Courier New', 10, 'bold'), bg='black',
                     fg='white', padx=10, pady=5).pack(pady=10)

            tk.Button(root, text="Выход", command=root.quit,
                      bg='red', fg='white', font=('Arial', 10, 'bold'),
                      width=10, height=2).pack(pady=20)

            root.mainloop()
            return

        # Настраиваем DI контейнер
        print("Настройка DI контейнера...")
        configure_di_container()

        # Создаем сервис с DI
        print("Создание сервиса с внедрением зависимостей...")
        document_service = create_service_with_di()

        # Альтернативно, можно создать вручную:
        # document_service = create_service_manual()

        # Запускаем GUI с инъекцией сервиса
        print("Запуск графического интерфейса...")
        app = WordGeneratorGUI(document_service)
        app.run()

        print("Программа завершена.")

    except Exception as e:
        print(f"Произошла ошибка: {e}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    main()