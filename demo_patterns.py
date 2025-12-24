"""
Демонстрация использования паттернов проектирования
"""

import json
from patterns import (
    DocumentBuilder,
    WordDocumentElementFactory,
    ElementFactoryRegistry,
    DIContainer
)
from word_generator import (
    DocumentGeneratorFactory,
    DocumentService
)


def demo_factory_method():
    """Демонстрация Factory Method паттерна"""
    print("\n" + "=" * 60)
    print("DEMO: FACTORY METHOD PATTERN")
    print("=" * 60)

    # Создание элементов через фабричный метод
    elements_data = [
        {'type': 'heading', 'text': 'Демо заголовок', 'level': 1},
        {'type': 'paragraph', 'text': 'Это демо параграф', 'bold': True},
        {'type': 'list', 'items': ['Элемент 1', 'Элемент 2'], 'numbered': False}
    ]

    print("Создание элементов через ElementFactoryRegistry:")
    for data in elements_data:
        element = ElementFactoryRegistry.create_from_dict(data)
        print(f"  - Создан {element.get_type()}: {element.to_dict()}")

    return elements_data


def demo_abstract_factory():
    """Демонстрация Abstract Factory паттерна"""
    print("\n" + "=" * 60)
    print("DEMO: ABSTRACT FACTORY PATTERN")
    print("=" * 60)

    # Создание фабрики элементов
    factory = WordDocumentElementFactory()

    # Создание строителя с инъекцией фабрики
    builder = DocumentBuilder(factory)

    # Использование абстрактной фабрики
    builder.add_heading("Документ создан с помощью Abstract Factory", 1)
    builder.add_paragraph("Этот параграф создан через абстрактную фабрику")
    builder.add_list(["Преимущество 1", "Преимущество 2"], numbered=True)

    print("Документ создан с использованием Abstract Factory:")
    for i, element in enumerate(builder.get_elements()):
        print(f"  {i + 1}. {element.get_type()}: {element.to_dict()}")

    return builder


def demo_dependency_injection():
    """Демонстрация Dependency Injection"""
    print("\n" + "=" * 60)
    print("DEMO: DEPENDENCY INJECTION")
    print("=" * 60)

    # Настройка DI контейнера
    DIContainer.clear()
    DIContainer.register(DocumentGeneratorFactory, singleton=True)
    DIContainer.register(WordDocumentElementFactory, singleton=True)
    DIContainer.register(DocumentService, singleton=True)

    # Разрешение зависимостей через контейнер
    generator_factory = DIContainer.resolve(DocumentGeneratorFactory)
    element_factory = DIContainer.resolve(WordDocumentElementFactory)

    # Создание сервиса с DI
    service = DocumentService(
        generator_factory=generator_factory,
        element_factory=element_factory
    )

    print("Зависимости разрешены через DI контейнер:")
    print(f"  - Generator Factory: {type(generator_factory).__name__}")
    print(f"  - Element Factory: {type(element_factory).__name__}")
    print(f"  - Document Service: {type(service).__name__}")

    return service


def demo_complete_workflow():
    """Демонстрация полного рабочего процесса"""
    print("\n" + "=" * 60)
    print("DEMO: COMPLETE WORKFLOW WITH PATTERNS")
    print("=" * 60)

    # 1. Создание фабрики элементов (Abstract Factory)
    element_factory = WordDocumentElementFactory()

    # 2. Создание строителя с инъекцией фабрики
    builder = DocumentBuilder(element_factory)

    # 3. Добавление элементов (через фабричные методы)
    builder.add_heading("Отчет о тестировании паттернов", 1)
    builder.add_paragraph("Этот документ демонстрирует использование:")
    builder.add_list([
        "Factory Method - для создания элементов",
        "Abstract Factory - для семейств элементов",
        "Dependency Injection - для управления зависимостями"
    ])

    builder.add_heading("Результаты", 2)
    builder.add_table([
        ["Factory Method", "✓", "Полностью реализован"],
        ["Abstract Factory", "✓", "Полностью реализован"],
        ["Dependency Injection", "✓", "Контейнер DI реализован"]
    ], headers=["Паттерн", "Статус", "Комментарий"])

    # 4. Сериализация/десериализация (Factory Method)
    print("Сериализация документа в JSON:")
    config = builder.to_dict_list()
    print(json.dumps(config, ensure_ascii=False, indent=2)[:500] + "...")

    # 5. Десериализация через фабричный метод
    print("\nДесериализация из JSON через ElementFactoryRegistry:")
    new_builder = DocumentBuilder.from_dict_list(config, element_factory)
    print(f"Восстановлено элементов: {len(new_builder.get_elements())}")

    return builder


def main():
    """Главная функция демонстрации"""
    print("\n" + "=" * 60)
    print("ДЕМОНСТРАЦИЯ ПАТТЕРНОВ ПРОЕКТИРОВАНИЯ")
    print("=" * 60)
    print("1. Factory Method")
    print("2. Abstract Factory")
    print("3. Dependency Injection")
    print("4. Полный рабочий процесс")
    print("=" * 60)

    try:
        # Демонстрация всех паттернов
        demo_factory_method()
        demo_abstract_factory()
        demo_dependency_injection()
        demo_complete_workflow()

        print("\n" + "=" * 60)
        print("ДЕМОНСТРАЦИЯ ЗАВЕРШЕНА УСПЕШНО!")
        print("=" * 60)
        print("\nВсе паттерны успешно реализованы:")
        print("✅ Factory Method - через ElementFactoryRegistry")
        print("✅ Abstract Factory - через IDocumentElementFactory")
        print("✅ Dependency Injection - через DIContainer")
        print("\nЗапустите main.py для использования графического интерфейса.")

    except Exception as e:
        print(f"\nОшибка при демонстрации: {e}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    main()