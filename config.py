"""
Конфигурация и настройки программы DOCX Analyzer Pro
"""

import os
from PyQt5.QtCore import QSettings


class AppConfig:
    """Управление настройками программы"""

    def __init__(self):
        self.settings = QSettings("DOCXAnalyzerPro", "v2.0")

    def get_last_directory(self):
        """Получить последнюю использованную директорию"""
        default_dir = os.path.join(os.path.expanduser("~"), "Documents")
        return self.settings.value("last_directory", default_dir)

    def set_last_directory(self, path):
        """Сохранить последнюю директорию"""
        if os.path.isdir(path):
            self.settings.setValue("last_directory", path)
            return True
        return False

    def get_last_file(self):
        """Получить последний открытый файл"""
        return self.settings.value("last_file", "")

    def set_last_file(self, path):
        """Сохранить последний файл"""
        if os.path.isfile(path):
            self.settings.setValue("last_file", path)
            return True
        return False

    def get_last_output_folder(self):
        """Получить последнюю папку экспорта"""
        default_dir = os.path.join(os.path.expanduser("~"), "Documents", "DOCX_Exports")
        return self.settings.value("last_output_folder", default_dir)

    def set_last_output_folder(self, path):
        """Сохранить последнюю папку экспорта"""
        if os.path.isdir(path):
            self.settings.setValue("last_output_folder", path)
            return True
        return False

    def get_extract_options(self):
        """Получить настройки извлечения"""
        return {
            'text': self.settings.value("extract_text", True, type=bool),
            'images': self.settings.value("extract_images", True, type=bool),
            'tables': self.settings.value("extract_tables", True, type=bool),
            'all': self.settings.value("extract_all", True, type=bool)
        }

    def set_extract_options(self, options):
        """Сохранить настройки извлечения"""
        self.settings.setValue("extract_text", options.get('text', True))
        self.settings.setValue("extract_images", options.get('images', True))
        self.settings.setValue("extract_tables", options.get('tables', True))
        self.settings.setValue("extract_all", options.get('all', True))

    def get_window_geometry(self):
        """Получить геометрию окна"""
        return self.settings.value("window_geometry", "")

    def set_window_geometry(self, geometry):
        """Сохранить геометрию окна"""
        self.settings.setValue("window_geometry", geometry)

    def clear_settings(self):
        """Очистить все настройки"""
        self.settings.clear()