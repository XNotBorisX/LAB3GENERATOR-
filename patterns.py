"""
Порождающие паттерны проектирования и Dependency Injection
"""

from abc import ABC, abstractmethod
from typing import Dict, Any, List, Optional


# ==================== DEPENDENCY INJECTION CONTAINER ====================

class DIContainer:
    """Контейнер для внедрения зависимостей"""

    _instance = None
    _services = {}
    _instances = {}

    def __new__(cls):
        if cls._instance is None:
            cls._instance = super().__new__(cls)
        return cls._instance

    @classmethod
    def register(cls, service_class, implementation_class=None, singleton=True):
        """Регистрация сервиса в контейнере"""
        if implementation_class is None:
            implementation_class = service_class

        cls._services[service_class] = {
            'implementation': implementation_class,
            'singleton': singleton
        }

    @classmethod
    def resolve(cls, service_class):
        """Разрешение зависимости"""
        if service_class not in cls._services:
            raise ValueError(f"Service {service_class} not registered")

        service_info = cls._services[service_class]
        implementation_class = service_info['implementation']

        if service_info['singleton']:
            if implementation_class not in cls._instances:
                cls._instances[implementation_class] = implementation_class()
            return cls._instances[implementation_class]
        else:
            return implementation_class()

    @classmethod
    def clear(cls):
        """Очистка контейнера"""
        cls._services.clear()
        cls._instances.clear()


# ==================== ABSTRACT FACTORY PATTERN ====================

class IDocumentElementFactory(ABC):
    """Абстрактная фабрика элементов документа"""

    @abstractmethod
    def create_heading(self, text: str, level: int = 1) -> 'DocumentElement':
        pass

    @abstractmethod
    def create_paragraph(self, text: str, **formatting) -> 'DocumentElement':
        pass

    @abstractmethod
    def create_list(self, items: List[str], numbered: bool = False) -> 'DocumentElement':
        pass

    @abstractmethod
    def create_table(self, data: List[List[str]], headers: Optional[List[str]] = None) -> 'DocumentElement':
        pass


class WordDocumentElementFactory(IDocumentElementFactory):
    """Конкретная фабрика для элементов Word документа"""

    def create_heading(self, text: str, level: int = 1) -> 'DocumentElement':
        return HeadingElement(text, level)

    def create_paragraph(self, text: str, **formatting) -> 'DocumentElement':
        return ParagraphElement(text, **formatting)

    def create_list(self, items: List[str], numbered: bool = False) -> 'DocumentElement':
        return ListElement(items, numbered)

    def create_table(self, data: List[List[str]], headers: Optional[List[str]] = None) -> 'DocumentElement':
        return TableElement(data, headers)


# ==================== FACTORY METHOD PATTERN ====================

class DocumentElement(ABC):
    """Абстрактный класс элемента документа"""

    def __init__(self, **kwargs):
        self._properties = kwargs

    @abstractmethod
    def get_type(self) -> str:
        pass

    @abstractmethod
    def to_dict(self) -> Dict[str, Any]:
        pass

    @classmethod
    @abstractmethod
    def create_from_dict(cls, data: Dict[str, Any]) -> 'DocumentElement':
        """Фабричный метод для создания из словаря"""
        pass


class HeadingElement(DocumentElement):
    """Элемент заголовка"""

    def __init__(self, text: str, level: int = 1):
        super().__init__(text=text, level=level)
        self.text = text
        self.level = level

    def get_type(self) -> str:
        return 'heading'

    def to_dict(self) -> Dict[str, Any]:
        return {
            'type': self.get_type(),
            'text': self.text,
            'level': self.level
        }

    @classmethod
    def create_from_dict(cls, data: Dict[str, Any]) -> 'HeadingElement':
        return cls(text=data['text'], level=data.get('level', 1))


class ParagraphElement(DocumentElement):
    """Элемент параграфа"""

    def __init__(self, text: str, **formatting):
        super().__init__(text=text, **formatting)
        self.text = text
        self.formatting = formatting

    def get_type(self) -> str:
        return 'paragraph'

    def to_dict(self) -> Dict[str, Any]:
        return {
            'type': self.get_type(),
            'text': self.text,
            **self.formatting
        }

    @classmethod
    def create_from_dict(cls, data: Dict[str, Any]) -> 'ParagraphElement':
        # Копируем данные без типа
        formatting = data.copy()
        formatting.pop('type', None)
        text = formatting.pop('text', '')
        return cls(text=text, **formatting)


class ListElement(DocumentElement):
    """Элемент списка"""

    def __init__(self, items: List[str], numbered: bool = False):
        super().__init__(items=items, numbered=numbered)
        self.items = items
        self.numbered = numbered

    def get_type(self) -> str:
        return 'list'

    def to_dict(self) -> Dict[str, Any]:
        return {
            'type': self.get_type(),
            'items': self.items,
            'numbered': self.numbered
        }

    @classmethod
    def create_from_dict(cls, data: Dict[str, Any]) -> 'ListElement':
        return cls(items=data['items'], numbered=data.get('numbered', False))


class TableElement(DocumentElement):
    """Элемент таблицы"""

    def __init__(self, data: List[List[str]], headers: Optional[List[str]] = None):
        super().__init__(data=data, headers=headers)
        self.data = data
        self.headers = headers

    def get_type(self) -> str:
        return 'table'

    def to_dict(self) -> Dict[str, Any]:
        return {
            'type': self.get_type(),
            'data': self.data,
            'headers': self.headers
        }

    @classmethod
    def create_from_dict(cls, data: Dict[str, Any]) -> 'TableElement':
        return cls(data=data['data'], headers=data.get('headers'))


class ImageElement(DocumentElement):
    """Элемент изображения"""

    def __init__(self, path: str):
        super().__init__(path=path)
        self.path = path

    def get_type(self) -> str:
        return 'image'

    def to_dict(self) -> Dict[str, Any]:
        return {
            'type': self.get_type(),
            'path': self.path
        }

    @classmethod
    def create_from_dict(cls, data: Dict[str, Any]) -> 'ImageElement':
        return cls(path=data['path'])


class PageBreakElement(DocumentElement):
    """Элемент разрыва страницы"""

    def __init__(self):
        super().__init__()

    def get_type(self) -> str:
        return 'page_break'

    def to_dict(self) -> Dict[str, Any]:
        return {'type': self.get_type()}

    @classmethod
    def create_from_dict(cls, data: Dict[str, Any]) -> 'PageBreakElement':
        return cls()


# ==================== ELEMENT FACTORY REGISTRY ====================

class ElementFactoryRegistry:
    """Реестр фабричных методов для создания элементов"""

    _element_classes = {
        'heading': HeadingElement,
        'paragraph': ParagraphElement,
        'list': ListElement,
        'table': TableElement,
        'image': ImageElement,
        'page_break': PageBreakElement
    }

    @classmethod
    def register_element(cls, element_type: str, element_class):
        """Регистрация класса элемента"""
        cls._element_classes[element_type] = element_class

    @classmethod
    def create_element(cls, element_type: str, **kwargs) -> DocumentElement:
        """Фабричный метод для создания элемента"""
        if element_type not in cls._element_classes:
            raise ValueError(f"Unknown element type: {element_type}")

        element_class = cls._element_classes[element_type]
        return element_class(**kwargs)

    @classmethod
    def create_from_dict(cls, data: Dict[str, Any]) -> DocumentElement:
        """Создание элемента из словаря"""
        element_type = data['type']
        if element_type not in cls._element_classes:
            raise ValueError(f"Unknown element type: {element_type}")

        element_class = cls._element_classes[element_type]
        return element_class.create_from_dict(data)


# ==================== DOCUMENT BUILDER ====================

class DocumentBuilder:
    """Строитель документа с внедрением зависимостей"""

    def __init__(self, element_factory: IDocumentElementFactory):
        self.element_factory = element_factory
        self.elements = []

    def add_heading(self, text: str, level: int = 1):
        """Добавить заголовок"""
        element = self.element_factory.create_heading(text, level)
        self.elements.append(element)
        return self

    def add_paragraph(self, text: str, **formatting):
        """Добавить параграф"""
        element = self.element_factory.create_paragraph(text, **formatting)
        self.elements.append(element)
        return self

    def add_list(self, items: List[str], numbered: bool = False):
        """Добавить список"""
        element = self.element_factory.create_list(items, numbered)
        self.elements.append(element)
        return self

    def add_table(self, data: List[List[str]], headers: Optional[List[str]] = None):
        """Добавить таблицу"""
        element = self.element_factory.create_table(data, headers)
        self.elements.append(element)
        return self

    def add_image(self, path: str):
        """Добавить изображение"""
        element = ImageElement(path)
        self.elements.append(element)
        return self

    def add_page_break(self):
        """Добавить разрыв страницы"""
        element = PageBreakElement()
        self.elements.append(element)
        return self

    def get_elements(self) -> List[DocumentElement]:
        """Получить все элементы"""
        return self.elements

    def to_dict_list(self) -> List[Dict[str, Any]]:
        """Преобразовать элементы в список словарей"""
        return [element.to_dict() for element in self.elements]

    @classmethod
    def from_dict_list(cls, dict_list: List[Dict[str, Any]],
                       element_factory: IDocumentElementFactory) -> 'DocumentBuilder':
        """Создать строитель из списка словарей"""
        builder = cls(element_factory)
        for data in dict_list:
            element = ElementFactoryRegistry.create_from_dict(data)
            builder.elements.append(element)
        return builder