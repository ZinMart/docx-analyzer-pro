"""
DOCX Analyzer Pro - программа для анализа DOCX файлов
Версия 2.0
"""

import sys
import os
from PyQt5.QtWidgets import *
from PyQt5.QtCore import *
from PyQt5.QtGui import *
from analyzer_core import DocxAnalyzer, batch_process_files
from config import AppConfig


class DocxAnalyzerApp(QMainWindow):
    """Главное окно программы анализа DOCX файлов"""

    def __init__(self):
        super().__init__()
        self.current_file = None
        self.output_folder = None
        self.config = AppConfig()
        self.init_ui()

    def init_ui(self):
        """Инициализация интерфейса"""
        self.setWindowTitle("DOCX Analyzer Pro v2.0")
        self.setGeometry(100, 100, 1000, 750)

        # Центральный виджет
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        main_layout.setSpacing(8)
        main_layout.setContentsMargins(12, 12, 12, 12)

        # === ВЕРХНЯЯ ПАНЕЛЬ: Заголовок и управление ===
        header_frame = self.create_header()
        main_layout.addWidget(header_frame)

        # === ПАНЕЛЬ ВЫБОРА ФАЙЛОВ ===
        file_panel = self.create_file_panel()
        main_layout.addWidget(file_panel)

        # === ОСНОВНАЯ РАБОЧАЯ ОБЛАСТЬ ===
        work_frame = QFrame()
        work_layout = QHBoxLayout(work_frame)
        work_layout.setSpacing(15)

        # Левая колонка - управление
        left_panel = self.create_left_panel()
        work_layout.addWidget(left_panel, 1)

        # Правая колонка - информация
        right_panel = self.create_right_panel()
        work_layout.addWidget(right_panel, 1)

        main_layout.addWidget(work_frame, 1)

        # === ЛОГ ВЫПОЛНЕНИЯ ===
        log_panel = self.create_log_panel()
        main_layout.addWidget(log_panel)

        # === СТАТУС БАР ===
        self.status_bar = self.statusBar()
        self.status_bar.showMessage("Готов к работе")

        # Прогресс-бар
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setFixedWidth(200)
        self.status_bar.addPermanentWidget(self.progress_bar)

        # === ПОДКЛЮЧЕНИЕ СИГНАЛОВ ===
        self.connect_signals()

        # === ВОССТАНОВЛЕНИЕ СОСТОЯНИЯ ===
        self.restore_state()

        # Применяем стили
        self.apply_light_theme()

        self.log_message("Программа запущена")

    def create_header(self):
        """Создание верхней панели"""
        frame = QFrame()
        layout = QHBoxLayout(frame)
        layout.setContentsMargins(0, 0, 0, 5)

        # Заголовок слева
        title_label = QLabel("DOCX Analyzer Pro")
        title_label.setStyleSheet("""
            font-size: 12px;
            color: #2c3e50;
            font-weight: bold;
            padding: 3px 10px;
        """)

        # Версия
        version_label = QLabel("v2.0")
        version_label.setStyleSheet("""
            font-size: 10px;
            color: #7f8c8d;
            padding: 3px;
        """)

        # Кнопки управления справа
        button_frame = QFrame()
        button_layout = QHBoxLayout(button_frame)
        button_layout.setSpacing(5)
        button_layout.setContentsMargins(0, 0, 0, 0)

        self.btn_update = QPushButton("Обновление")
        self.btn_update.setFixedSize(85, 28)
        self.btn_update.setToolTip("Проверить обновления программы")

        self.btn_plugins = QPushButton("Плагины")
        self.btn_plugins.setFixedSize(75, 28)
        self.btn_plugins.setToolTip("Управление плагинами")

        self.btn_themes = QPushButton("Темы")
        self.btn_themes.setFixedSize(75, 28)
        self.btn_themes.setToolTip("Смена темы оформления")

        self.btn_help = QPushButton("Справка")
        self.btn_help.setFixedSize(75, 28)
        self.btn_help.setToolTip("Открыть справку")

        button_layout.addWidget(self.btn_update)
        button_layout.addWidget(self.btn_plugins)
        button_layout.addWidget(self.btn_themes)
        button_layout.addWidget(self.btn_help)

        layout.addWidget(title_label)
        layout.addWidget(version_label)
        layout.addStretch()
        layout.addWidget(button_frame)

        return frame

    def create_file_panel(self):
        """Создание панели выбора файлов"""
        panel = QGroupBox("Выбор файлов")
        layout = QHBoxLayout(panel)
        layout.setSpacing(10)

        # Кнопка выбора файла
        self.btn_select_file = QPushButton("📁 Выбрать DOCX файл")
        self.btn_select_file.setMinimumHeight(42)
        self.btn_select_file.setIconSize(QSize(20, 20))
        self.btn_select_file.setToolTip("Выбрать один DOCX файл для анализа")

        # Индикатор выбранного файла
        self.file_label = QLabel("Файл не выбран")
        self.file_label.setStyleSheet("""
            QLabel {
                color: #5d6d7e;
                padding: 8px 12px;
                border: 1px solid #d5dbdb;
                border-radius: 4px;
                background-color: #f8f9f9;
                font-size: 11px;
                min-height: 20px;
            }
        """)
        self.file_label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)

        # Кнопка выбора папки для экспорта
        self.btn_select_folder = QPushButton("📂 Папка для экспорта")
        self.btn_select_folder.setMinimumHeight(42)
        self.btn_select_folder.setIconSize(QSize(20, 20))
        self.btn_select_folder.setToolTip("Выбрать папку для сохранения результатов")

        # Кнопка пакетной обработки
        self.btn_batch = QPushButton("📦 Пакетная обработка")
        self.btn_batch.setMinimumHeight(42)
        self.btn_batch.setIconSize(QSize(20, 20))
        self.btn_batch.setToolTip("Выбрать несколько файлов для обработки")

        layout.addWidget(self.btn_select_file)
        layout.addWidget(self.file_label, 1)
        layout.addWidget(self.btn_select_folder)
        layout.addWidget(self.btn_batch)

        return panel

    def create_left_panel(self):
        """Создание левой панели управления"""
        panel = QFrame()
        layout = QVBoxLayout(panel)
        layout.setSpacing(12)

        # Статистика документа
        stats_group = QGroupBox("📊 Статистика документа")
        stats_layout = QVBoxLayout(stats_group)

        # Таблица статистики
        self.stats_table = QTableWidget()
        self.stats_table.setColumnCount(2)
        self.stats_table.setHorizontalHeaderLabels(["Элемент", "Количество"])
        self.stats_table.horizontalHeader().setStretchLastSection(True)
        self.stats_table.setMaximumHeight(220)
        self.stats_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.stats_table.setAlternatingRowColors(True)
        self.stats_table.setColumnWidth(0, 200)

        stats_layout.addWidget(self.stats_table)

        # Настройки извлечения
        options_group = QGroupBox("⚙️ Настройки извлечения")
        options_layout = QVBoxLayout(options_group)

        # Чекбоксы
        checkbox_frame = QFrame()
        checkbox_layout = QHBoxLayout(checkbox_frame)
        checkbox_layout.setSpacing(15)

        self.cb_text = QCheckBox("Текст")
        self.cb_text.setChecked(True)

        self.cb_images = QCheckBox("Рисунки")
        self.cb_images.setChecked(True)

        self.cb_tables = QCheckBox("Таблицы")
        self.cb_tables.setChecked(True)

        self.cb_all = QCheckBox("Всё")
        self.cb_all.setChecked(True)

        checkbox_layout.addWidget(self.cb_text)
        checkbox_layout.addWidget(self.cb_images)
        checkbox_layout.addWidget(self.cb_tables)
        checkbox_layout.addWidget(self.cb_all)
        checkbox_layout.addStretch()

        options_layout.addWidget(checkbox_frame)

        # Кнопка анализа
        self.btn_analyze = QPushButton("🔍 АНАЛИЗИРОВАТЬ И ЭКСПОРТИРОВАТЬ")
        self.btn_analyze.setMinimumHeight(52)
        self.btn_analyze.setStyleSheet("""
            QPushButton {
                background-color: #2e86c1;
                color: white;
                font-weight: bold;
                font-size: 13px;
                border-radius: 6px;
                padding: 14px;
                border: none;
            }
            QPushButton:hover {
                background-color: #2874a6;
            }
            QPushButton:pressed {
                background-color: #21618c;
            }
            QPushButton:disabled {
                background-color: #aab7b8;
                color: #7b7d7d;
            }
        """)
        self.btn_analyze.setEnabled(False)
        self.btn_analyze.setToolTip("Запустить анализ выбранного документа")

        options_layout.addWidget(self.btn_analyze)

        layout.addWidget(stats_group)
        layout.addWidget(options_group)

        return panel

    def create_right_panel(self):
        """Создание правой панели информации"""
        panel = QFrame()
        layout = QVBoxLayout(panel)
        layout.setSpacing(12)

        # Информация о файле
        info_group = QGroupBox("📋 Информация о файле")
        info_layout = QVBoxLayout(info_group)

        self.info_text = QTextEdit()
        self.info_text.setReadOnly(True)
        self.info_text.setStyleSheet("""
            QTextEdit {
                font-size: 11px;
                line-height: 1.5;
                padding: 8px;
            }
        """)

        info_layout.addWidget(self.info_text)

        # Результаты извлечения
        results_group = QGroupBox("📁 Результаты извлечения")
        results_layout = QVBoxLayout(results_group)

        self.results_text = QTextEdit()
        self.results_text.setReadOnly(True)
        self.results_text.setMaximumHeight(180)
        self.results_text.setStyleSheet("""
            QTextEdit {
                font-size: 10px;
                font-family: 'Consolas', 'Courier New', monospace;
                line-height: 1.4;
                padding: 8px;
            }
        """)

        results_layout.addWidget(self.results_text)

        layout.addWidget(info_group, 2)
        layout.addWidget(results_group, 1)

        return panel

    def create_log_panel(self):
        """Создание панели лога"""
        panel = QGroupBox("📝 Лог выполнения")
        layout = QVBoxLayout(panel)

        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        self.log_text.setMaximumHeight(140)
        self.log_text.setStyleSheet("""
            QTextEdit {
                font-family: 'Consolas', 'Courier New', monospace;
                font-size: 10px;
                background-color: #f4f6f6;
                padding: 8px;
                line-height: 1.3;
            }
        """)

        # Панель управления логом
        log_toolbar = QFrame()
        log_toolbar_layout = QHBoxLayout(log_toolbar)
        log_toolbar_layout.setContentsMargins(0, 0, 0, 0)

        self.btn_clear_log = QPushButton("Очистить лог")
        self.btn_clear_log.setFixedSize(90, 26)
        self.btn_clear_log.clicked.connect(self.log_text.clear)

        self.btn_save_log = QPushButton("Сохранить лог")
        self.btn_save_log.setFixedSize(90, 26)
        self.btn_save_log.clicked.connect(self.save_log)

        log_toolbar_layout.addWidget(self.btn_clear_log)
        log_toolbar_layout.addWidget(self.btn_save_log)
        log_toolbar_layout.addStretch()

        layout.addWidget(self.log_text)
        layout.addWidget(log_toolbar)

        return panel

    def connect_signals(self):
        """Подключение всех сигналов"""
        # Выбор файлов
        self.btn_select_file.clicked.connect(self.select_file)
        self.btn_select_folder.clicked.connect(self.select_output_folder)
        self.btn_batch.clicked.connect(self.batch_process)

        # Анализ
        self.btn_analyze.clicked.connect(self.analyze_and_export)
        self.cb_all.stateChanged.connect(self.toggle_all_checkboxes)

        # Верхние кнопки
        self.btn_update.clicked.connect(self.check_updates)
        self.btn_plugins.clicked.connect(self.manage_plugins)
        self.btn_themes.clicked.connect(self.toggle_theme)
        self.btn_help.clicked.connect(self.show_help)

    def restore_state(self):
        """Восстановление состояния из настроек"""
        # Восстанавливаем последние пути
        last_file = self.config.get_last_file()
        last_folder = self.config.get_last_output_folder()

        if last_file and os.path.exists(last_file):
            self.current_file = last_file
            self.file_label.setText(f"📄 {os.path.basename(last_file)}")
            self.show_file_info(last_file)

        if last_folder:
            self.output_folder = last_folder

        if self.current_file and self.output_folder:
            self.btn_analyze.setEnabled(True)

        # Восстанавливаем настройки извлечения
        options = self.config.get_extract_options()
        self.cb_text.setChecked(options['text'])
        self.cb_images.setChecked(options['images'])
        self.cb_tables.setChecked(options['tables'])
        self.cb_all.setChecked(options['all'])

        # Восстанавливаем геометрию окна
        geometry = self.config.get_window_geometry()
        if geometry:
            self.restoreGeometry(geometry)

    def closeEvent(self, event):
        """Событие закрытия окна"""
        # Сохраняем настройки
        options = {
            'text': self.cb_text.isChecked(),
            'images': self.cb_images.isChecked(),
            'tables': self.cb_tables.isChecked(),
            'all': self.cb_all.isChecked()
        }
        self.config.set_extract_options(options)
        self.config.set_window_geometry(self.saveGeometry())

        self.log_message("Программа завершена")
        event.accept()

    def apply_light_theme(self):
        """Применение светлой читаемой темы"""
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f8f9fa;
            }
            QGroupBox {
                font-weight: bold;
                font-size: 12px;
                color: #2c3e50;
                border: 1px solid #dee2e6;
                border-radius: 6px;
                margin-top: 10px;
                padding-top: 12px;
                background-color: white;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 12px;
                padding: 0 8px 0 8px;
                color: #495057;
            }
            QPushButton {
                background-color: #e9ecef;
                color: #495057;
                border: 1px solid #ced4da;
                border-radius: 4px;
                padding: 8px 16px;
                font-size: 11px;
                font-weight: normal;
            }
            QPushButton:hover {
                background-color: #dee2e6;
                border-color: #adb5bd;
            }
            QPushButton:pressed {
                background-color: #ced4da;
            }
            QTextEdit, QTableWidget {
                border: 1px solid #ced4da;
                border-radius: 4px;
                background-color: white;
                font-size: 11px;
                selection-background-color: #e3f2fd;
            }
            QTableWidget::item {
                padding: 6px;
            }
            QHeaderView::section {
                background-color: #f1f3f4;
                padding: 8px;
                border: 1px solid #dee2e6;
                font-weight: bold;
                font-size: 11px;
            }
            QCheckBox {
                font-size: 11px;
                color: #495057;
                spacing: 6px;
            }
            QCheckBox::indicator {
                width: 16px;
                height: 16px;
            }
            QCheckBox::indicator:checked {
                background-color: #2e86c1;
                border: 1px solid #1b4f72;
            }
            QLabel {
                font-size: 11px;
                color: #495057;
            }
            QProgressBar {
                border: 1px solid #ced4da;
                border-radius: 3px;
                text-align: center;
                background-color: white;
                height: 18px;
            }
            QProgressBar::chunk {
                background-color: #28b463;
                border-radius: 3px;
            }
        """)

    def select_file(self):
        """Выбор одного DOCX файла"""
        # Используем последнюю директорию
        last_dir = self.config.get_last_directory()

        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите DOCX файл",
            last_dir,
            "Документы Word (*.docx);;Все файлы (*.*)"
        )

        if file_path:
            self.current_file = file_path
            filename = os.path.basename(file_path)
            self.file_label.setText(f"📄 {filename}")
            self.log_message(f"Выбран файл: {filename}")

            # Сохраняем директорию
            self.config.set_last_directory(os.path.dirname(file_path))
            self.config.set_last_file(file_path)

            self.show_file_info(file_path)

            if self.output_folder:
                self.btn_analyze.setEnabled(True)

    def select_output_folder(self):
        """Выбор папки для экспорта"""
        last_dir = self.config.get_last_directory()

        folder = QFileDialog.getExistingDirectory(
            self,
            "Выберите папку для экспорта",
            last_dir
        )

        if folder:
            self.output_folder = folder
            folder_name = os.path.basename(folder)
            self.log_message(f"Папка для экспорта: {folder_name}")

            # Сохраняем директорию
            self.config.set_last_directory(folder)
            self.config.set_last_output_folder(folder)

            if self.current_file:
                self.btn_analyze.setEnabled(True)

    def batch_process(self):
        """Пакетная обработка нескольких файлов"""
        if not self.output_folder:
            QMessageBox.warning(self, "Внимание", "Сначала выберите папку для экспорта")
            return

        last_dir = self.config.get_last_directory()

        file_paths, _ = QFileDialog.getOpenFileNames(
            self,
            "Выберите DOCX файлы для пакетной обработки",
            last_dir,
            "Документы Word (*.docx);;Все файлы (*.*)"
        )

        if not file_paths:
            return

        # Получаем настройки экспорта
        extract_options = {
            'text': self.cb_text.isChecked(),
            'images': self.cb_images.isChecked(),
            'tables': self.cb_tables.isChecked(),
            'all': self.cb_all.isChecked()
        }

        try:
            self.btn_batch.setEnabled(False)
            self.progress_bar.setVisible(True)
            self.progress_bar.setRange(0, len(file_paths))

            self.log_message(f"Начата пакетная обработка {len(file_paths)} файлов")

            # Запускаем пакетную обработку
            results = batch_process_files(file_paths, self.output_folder, extract_options)

            # Анализ результатов
            successful = sum(1 for r in results if 'error' not in r)
            failed = len(results) - successful

            self.log_message(f"Пакетная обработка завершена: {successful} успешно, {failed} с ошибками")

            if successful > 0:
                QMessageBox.information(self, "Готово",
                                        f"✅ Обработка завершена\n\n"
                                        f"Файлов обработано: {successful} из {len(file_paths)}\n"
                                        f"Результаты сохранены в:\n{self.output_folder}\n\n"
                                        f"Отчет: BATCH_PROCESSING_REPORT.txt")

            if failed > 0:
                QMessageBox.warning(self, "Предупреждение",
                                    f"⚠️ Некоторые файлы не обработаны\n\n"
                                    f"Ошибок: {failed} из {len(file_paths)}\n"
                                    f"Проверьте лог выполнения для деталей.")

        except Exception as e:
            self.log_message(f"Ошибка пакетной обработки: {str(e)}", "error")
            QMessageBox.critical(self, "Ошибка",
                                 f"❌ Ошибка при пакетной обработке:\n\n{str(e)}")

        finally:
            self.btn_batch.setEnabled(True)
            self.progress_bar.setVisible(False)

    def toggle_all_checkboxes(self, state):
        """Включить/выключить все чекбоксы"""
        check_all = (state == Qt.Checked)
        self.cb_text.setChecked(check_all)
        self.cb_images.setChecked(check_all)
        self.cb_tables.setChecked(check_all)

    def show_file_info(self, file_path):
        """Показать базовую информацию о файле"""
        try:
            file_size = os.path.getsize(file_path)
            size_mb = file_size / (1024 * 1024)

            import datetime
            created = datetime.datetime.fromtimestamp(os.path.getctime(file_path))
            modified = datetime.datetime.fromtimestamp(os.path.getmtime(file_path))

            info_html = f"""
            <div style="padding: 10px;">
                <p style="margin: 5px 0;"><b>📄 Имя файла:</b> {os.path.basename(file_path)}</p>
                <p style="margin: 5px 0;"><b>⚖️ Размер:</b> {size_mb:.2f} МБ ({file_size:,} байт)</p>
                <p style="margin: 5px 0;"><b>📅 Создан:</b> {created.strftime('%Y-%m-%d %H:%M:%S')}</p>
                <p style="margin: 5px 0;"><b>✏️ Изменен:</b> {modified.strftime('%Y-%m-%d %H:%M:%S')}</p>
                <p style="margin: 5px 0;"><b>📍 Путь:</b> <span style="color: #5d6d7e; font-size: 10px;">{file_path}</span></p>
                <hr style="margin: 15px 0; border: none; border-top: 1px solid #eee;">
                <p style="margin: 5px 0; color: #7d6608; font-style: italic;">Для подробного анализа нажмите кнопку "Анализировать"</p>
            </div>
            """

            self.info_text.setHtml(info_html)

        except Exception as e:
            self.info_text.setText(f"Ошибка получения информации о файле: {str(e)}")

    def analyze_and_export(self):
        """Анализ и экспорт документа"""
        if not self.current_file or not self.output_folder:
            self.log_message("Ошибка: выберите файл и папку для экспорта")
            return

        try:
            self.btn_analyze.setEnabled(False)
            self.progress_bar.setVisible(True)
            self.progress_bar.setValue(0)

            self.log_message("Начало анализа документа...")

            # Получаем настройки экспорта
            extract_options = {
                'text': self.cb_text.isChecked(),
                'images': self.cb_images.isChecked(),
                'tables': self.cb_tables.isChecked(),
                'all': self.cb_all.isChecked()
            }

            # Создаем анализатор
            analyzer = DocxAnalyzer()

            # Запускаем debug анализ (вывод в консоль)
            analyzer.debug_analysis(self.current_file)

            self.log_message("Анализ структуры документа...")
            self.progress_bar.setValue(20)
            QApplication.processEvents()

            # Анализируем файл
            stats, metadata = analyzer.analyze_file(self.current_file)

            # Обновляем статистику в таблице
            self.update_stats_table(stats)

            self.log_message("Извлечение содержимого...")
            self.progress_bar.setValue(50)
            QApplication.processEvents()

            # Извлекаем содержимое
            results = analyzer.extract_content(self.current_file, self.output_folder, extract_options)

            self.progress_bar.setValue(80)

            # Показываем результаты
            self.show_extraction_results(results, metadata)

            self.progress_bar.setValue(100)
            self.log_message(f"✅ Анализ завершен! Результаты сохранены в: {results['export_folder']}")
            self.status_bar.showMessage(f"✅ Анализ завершен: {metadata['filename']}")

            QMessageBox.information(self, "✅ Готово",
                                    f"Анализ файла '{metadata['filename']}' завершен успешно.\n\n"
                                    f"📊 Статистика:\n"
                                    f"• Таблиц: {stats['tables']}\n"
                                    f"• Рисунков: {stats['images']}\n"
                                    f"• Параграфов: {stats['paragraphs']}\n\n"
                                    f"📁 Результаты сохранены в:\n{results['export_folder']}\n\n"
                                    f"📝 Инструкции для сборки: INSTRUCTIONS_FOR_DEEPSEEK.txt")

        except Exception as e:
            error_msg = str(e)
            self.log_message(f"❌ Ошибка анализа: {error_msg}", "error")
            QMessageBox.critical(self, "❌ Ошибка",
                                 f"Произошла ошибка при анализе файла:\n\n{error_msg}\n\n"
                                 f"Возможные причины:\n"
                                 f"• Файл открыт в другой программе\n"
                                 f"• Недостаточно прав для записи\n"
                                 f"• Поврежденный DOCX файл")

        finally:
            self.btn_analyze.setEnabled(True)
            self.progress_bar.setVisible(False)

    def update_stats_table(self, stats):
        """Обновление таблицы статистики"""
        # Фильтруем только важные статистики
        important_stats = {
            'paragraphs': 'Параграфы',
            'images': 'Рисунки',
            'tables': 'Таблицы',
            'sections': 'Разделы',
            'pages': 'Страницы (примерно)',
            'equations': 'Формулы',
            'hyperlinks': 'Гиперссылки'
        }

        self.stats_table.setRowCount(len(important_stats))

        for i, (key, russian_name) in enumerate(important_stats.items()):
            self.stats_table.setItem(i, 0, QTableWidgetItem(russian_name))
            self.stats_table.setItem(i, 1, QTableWidgetItem(str(stats.get(key, 0))))

    def show_extraction_results(self, results, metadata):
        """Показать результаты извлечения"""
        # Подсчитываем пустые таблицы
        empty_tables = 0
        tables_with_content = 0

        if results['tables']:
            empty_tables = sum(1 for t in results['tables'] if t.get('is_empty', False))
            tables_with_content = len(results['tables']) - empty_tables

        results_html = f"""
        <div style="padding: 12px;">
            <h4 style="margin-top: 0; color: #2c3e50;">📊 Результаты извлечения</h4>

            <table style="width: 100%; border-collapse: collapse; font-size: 11px;">
                <tr>
                    <td style="padding: 6px 0; border-bottom: 1px solid #eee;"><b>📄 Файл:</b></td>
                    <td style="padding: 6px 0; border-bottom: 1px solid #eee; color: #5d6d7e;">{metadata['filename']}</td>
                </tr>
                <tr>
                    <td style="padding: 6px 0; border-bottom: 1px solid #eee;"><b>📁 Папка результатов:</b></td>
                    <td style="padding: 6px 0; border-bottom: 1px solid #eee; color: #5d6d7e; font-family: monospace; font-size: 10px;">
                        {results['export_folder']}
                    </td>
                </tr>
            </table>

            <h5 style="margin: 15px 0 8px 0; color: #28b463;">✅ Успешно извлечено:</h5>
            <ul style="margin: 0; padding-left: 20px;">
                <li style="margin: 4px 0;"><b>Текст:</b> {'✅ Да' if results['text_file'] else '❌ Нет'}</li>
                <li style="margin: 4px 0;"><b>Рисунки:</b> {len(results['images'])} файлов (префикс R)</li>
                <li style="margin: 4px 0;"><b>Таблицы:</b> {len(results['tables'])} файлов (префикс T)
                    <ul style="margin: 2px 0; padding-left: 15px;">
                        <li>С содержимым: {tables_with_content}</li>
                        <li>Пустых: {empty_tables}</li>
                    </ul>
                </li>
            </ul>

            <h5 style="margin: 15px 0 8px 0; color: #2e86c1;">📋 Файлы инструкций:</h5>
            <ul style="margin: 0; padding-left: 20px;">
                <li style="margin: 4px 0; font-family: monospace; font-size: 10px;">INSTRUCTIONS_FOR_DEEPSEEK.txt</li>
                <li style="margin: 4px 0; font-family: monospace; font-size: 10px;">metadata.json</li>
            </ul>

            <p style="margin: 15px 0 0 0; padding: 8px; background-color: #fef9e7; border-radius: 4px; font-size: 10px; color: #7d6608;">
                ⚠️ Для сборки нового DOCX файла следуйте инструкциям в файле INSTRUCTIONS_FOR_DEEPSEEK.txt
            </p>
        </div>
        """

        self.results_text.setHtml(results_html)

    def log_message(self, message, level="info"):
        """Добавление сообщения в лог"""
        timestamp = QDateTime.currentDateTime().toString("HH:mm:ss")

        # Эмодзи для разных уровней
        if level == "error":
            prefix = "❌"
            color = "#e74c3c"
        elif level == "success":
            prefix = "✅"
            color = "#27ae60"
        elif level == "warning":
            prefix = "⚠️"
            color = "#f39c12"
        else:
            prefix = "ℹ️"
            color = "#3498db"

        log_entry = f'<span style="color: {color}; font-weight: bold;">[{timestamp}] {prefix}</span> {message}'
        self.log_text.append(log_entry)

        # Автопрокрутка вниз
        cursor = self.log_text.textCursor()
        cursor.movePosition(QTextCursor.End)
        self.log_text.setTextCursor(cursor)

        # Обновление статус бара
        if level == "error":
            self.status_bar.showMessage(f"❌ {message}", 5000)
        elif level == "success":
            self.status_bar.showMessage(f"✅ {message}", 3000)
        else:
            self.status_bar.showMessage(message, 2000)

    def save_log(self):
        """Сохранение лога в файл"""
        last_dir = self.config.get_last_directory()

        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить лог выполнения",
            os.path.join(last_dir, "docx_analyzer_log.txt"),
            "Текстовые файлы (*.txt);;Все файлы (*.*)"
        )

        if file_path:
            try:
                with open(file_path, 'w', encoding='utf-8') as f:
                    f.write(self.log_text.toPlainText())
                self.log_message(f"Лог сохранен: {os.path.basename(file_path)}", "success")
            except Exception as e:
                self.log_message(f"Ошибка сохранения лога: {str(e)}", "error")

    def check_updates(self):
        """Проверка обновлений"""
        self.log_message("Проверка обновлений...")
        QMessageBox.information(self, "🔄 Обновления",
                                "DOCX Analyzer Pro v2.0\n\n"
                                "✅ Текущая версия актуальна\n"
                                "Последнее обновление: 2024\n\n"
                                "Для проверки обновлений посетите репозиторий GitHub.")

    def manage_plugins(self):
        """Управление плагинами"""
        self.log_message("Открыто управление плагинами")
        QMessageBox.information(self, "🔌 Плагины",
                                "Доступные плагины:\n\n"
                                "• 📄 Анализатор DOCX (✅ активен)\n"
                                "• 🖼️ Извлечение изображений (✅ активен)\n"
                                "• 📊 Извлечение таблиц (✅ активен)\n"
                                "• 📈 Анализ диаграмм (🔄 в разработке)\n"
                                "• 🔍 Поиск формул (🔄 в разработке)\n"
                                "• 📑 Извлечение стилей (🔄 в разработке)")

    def toggle_theme(self):
        """Переключение темы оформления"""
        reply = QMessageBox.question(self, "🎨 Тема оформления",
                                     "Выберите тему оформления:",
                                     QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel)

        if reply == QMessageBox.Yes:
            # Темная тема
            self.setStyleSheet("""
                QMainWindow { background-color: #2d2d2d; }
                QGroupBox { 
                    color: #e0e0e0; 
                    background-color: #3d3d3d;
                    border: 1px solid #555555;
                }
                QGroupBox::title { color: #cccccc; }
                QTextEdit, QTableWidget { 
                    background-color: #3d3d3d; 
                    color: #e0e0e0;
                    border: 1px solid #555555;
                }
                QPushButton {
                    background-color: #555555;
                    color: #e0e0e0;
                    border: 1px solid #666666;
                }
                QPushButton:hover { background-color: #666666; }
                QHeaderView::section {
                    background-color: #444444;
                    color: #e0e0e0;
                    border: 1px solid #555555;
                }
                QLabel { color: #e0e0e0; }
                QCheckBox { color: #e0e0e0; }
                QCheckBox::indicator:checked {
                    background-color: #5dade2;
                    border: 1px solid #3498db;
                }
                QProgressBar {
                    background-color: #3d3d3d;
                    color: white;
                    border: 1px solid #555555;
                }
                QProgressBar::chunk {
                    background-color: #27ae60;
                }
            """)
            self.log_message("Применена темная тема", "success")
        elif reply == QMessageBox.No:
            self.apply_light_theme()
            self.log_message("Применена светлая тема", "success")

    def show_help(self):
        """Показать справку"""
        help_text = """
        <h3 style="color: #2c3e50;">📚 DOCX Analyzer Pro - Справка</h3>

        <h4 style="color: #3498db;">🎯 Назначение программы:</h4>
        <p>Анализ DOCX файлов и извлечение содержимого для дальнейшей обработки, включая подготовку для DeepSeek.</p>

        <h4 style="color: #3498db;">📋 Основные функции:</h4>
        <ol>
            <li><b>Выбор файлов:</b> одиночный файл или пакетная обработка</li>
            <li><b>Анализ структуры:</b> точный подсчет таблиц, рисунков, формул</li>
            <li><b>Извлечение содержимого:</b> текст, изображения, таблицы в CSV</li>
            <li><b>Экспорт результатов:</b> структурированные папки с файлами</li>
            <li><b>Инструкции для DeepSeek:</b> подробный файл для обратной сборки</li>
        </ol>

        <h4 style="color: #3498db;">📁 Структура результатов:</h4>
        <pre style="background-color: #f4f6f6; padding: 10px; border-radius: 4px;">
        имя_файла/
        ├── text/document_text.txt
        ├── images/R00001.png, R00002.jpg, ...
        ├── tables/T00001.csv, T00002.csv, ...
        ├── INSTRUCTIONS_FOR_DEEPSEEK.txt
        └── metadata.json
        </pre>

        <h4 style="color: #3498db;">🎨 Префиксы файлов:</h4>
        <ul>
            <li><b>RXXXXX</b> - Рисунки (Images)</li>
            <li><b>TXXXXX</b> - Таблицы (Tables)</li>
            <li><b>FXXXXX</b> - Формулы (Formulas) - в разработке</li>
        </ul>

        <h4 style="color: #e74c3c;">🆘 Решение проблем:</h4>
        <ol>
            <li>Закройте файл в Word перед анализом</li>
            <li>Убедитесь, что есть права на запись в папку экспорта</li>
            <li>Для больших файлов (50+ МБ) анализ может занять время</li>
            <li>Если папка не удаляется - закройте все программы, использующие её</li>
        </ol>

        <p style="margin-top: 20px; padding: 10px; background-color: #e8f4fc; border-radius: 4px;">
            <b>Версия:</b> 2.0 (2024) | <b>Поддержка:</b> DOCX файлы Microsoft Word
        </p>
        """

        msg = QMessageBox()
        msg.setWindowTitle("📚 Справка")
        msg.setTextFormat(Qt.RichText)
        msg.setText(help_text)
        msg.setIcon(QMessageBox.Information)
        msg.exec_()


def main():
    app = QApplication(sys.argv)
    app.setStyle('Fusion')

    # Устанавливаем имя приложения
    app.setApplicationName("DOCX Analyzer Pro")
    app.setApplicationVersion("2.0")

    # Создаем главное окно
    window = DocxAnalyzerApp()
    window.show()

    sys.exit(app.exec_())


if __name__ == '__main__':
    main()