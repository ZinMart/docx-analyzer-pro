"""
Модуль для анализа DOCX файлов
Извлекает текст, изображения, таблицы и другую информацию
"""

import os
import shutil
from docx import Document
import zipfile
import json
from PIL import Image
from io import BytesIO


class DocxAnalyzer:
    """Анализатор DOCX файлов"""

    def __init__(self):
        self.document = None
        self.stats = {
            'paragraphs': 0,
            'images': 0,
            'tables': 0,
            'sections': 0,
            'pages': 0,
            'charts': 0,
            'equations': 0,
            'shapes': 0,
            'hyperlinks': 0,
            'other_elements': 0
        }
        self.metadata = {}

    def analyze_file(self, file_path):
        """
        Анализ DOCX файла
        Возвращает статистику и метаданные
        """
        try:
            self.document = Document(file_path)
            # Сначала метаданные (чтобы был filepath для анализа)
            self._extract_metadata(file_path)
            # Затем статистика
            self._collect_stats()
            return self.stats, self.metadata

        except Exception as e:
            raise Exception(f"Ошибка анализа файла {file_path}: {str(e)}")

    def _collect_stats(self):
        """Сбор статистики документа"""
        if not self.document:
            return

        # Сбрасываем статистику
        self.stats = {
            'paragraphs': 0,
            'images': 0,
            'tables': 0,
            'sections': 0,
            'pages': 0,
            'charts': 0,
            'equations': 0,
            'shapes': 0,
            'hyperlinks': 0,
            'other_elements': 0
        }

        # Базовый анализ через python-docx (самый точный для таблиц)
        self.stats['paragraphs'] = len(self.document.paragraphs)
        self.stats['tables'] = len(self.document.tables)  # ТОЧНОЕ количество таблиц
        self.stats['sections'] = len(self.document.sections)

        # Подсчет изображений через ZIP
        if hasattr(self, 'metadata') and 'filepath' in self.metadata:
            try:
                with zipfile.ZipFile(self.metadata['filepath'], 'r') as docx_zip:
                    media_files = [f for f in docx_zip.namelist()
                                   if f.startswith('word/media/') and not f.endswith('/')]
                    self.stats['images'] = len(media_files)
            except:
                pass

        # Подсчет слов для оценки страниц
        total_words = 0
        for paragraph in self.document.paragraphs:
            total_words += len(paragraph.text.split())
        self.stats['pages'] = max(1, total_words // 400)

        # Поиск формул
        equation_count = 0
        math_symbols = ['∑', '∫', '∞', '√', '≈', '≠', '≤', '≥', '∂', '∆', 'π', 'α', 'β', 'γ', 'σ', '≠']
        for paragraph in self.document.paragraphs:
            text = paragraph.text
            if any(symbol in text for symbol in math_symbols):
                equation_count += 1

        self.stats['equations'] = equation_count

        # Гиперссылки
        hyperlink_count = 0
        for paragraph in self.document.paragraphs:
            if hasattr(paragraph, '_element'):
                xml_str = str(paragraph._element.xml)
                if '<w:hyperlink' in xml_str or 'http://' in xml_str or 'https://' in xml_str:
                    hyperlink_count += 1

        self.stats['hyperlinks'] = hyperlink_count

        # Диаграммы
        chart_count = 0
        try:
            if hasattr(self, 'metadata') and 'filepath' in self.metadata:
                with zipfile.ZipFile(self.metadata['filepath'], 'r') as docx_zip:
                    chart_files = [f for f in docx_zip.namelist()
                                   if 'chart' in f.lower() and (f.endswith('.xml') or 'charts' in f.lower())]
                    chart_count = len(chart_files)
        except:
            pass

        self.stats['charts'] = chart_count

        # Другие элементы (непустые параграфы)
        other_elements = 0
        for paragraph in self.document.paragraphs:
            if paragraph.text.strip():
                other_elements += 1

        self.stats['other_elements'] = other_elements

        return self.stats

    def _extract_metadata(self, file_path):
        """Извлечение метаданных файла"""
        self.metadata = {
            'filename': os.path.basename(file_path),
            'filepath': file_path,
            'size_bytes': os.path.getsize(file_path),
            'size_mb': os.path.getsize(file_path) / (1024 * 1024),
            'file_extension': os.path.splitext(file_path)[1],
            'created_date': None,
            'modified_date': None
        }

        # Дополнительные метаданные из свойств документа
        if hasattr(self.document, 'core_properties'):
            cp = self.document.core_properties
            self.metadata.update({
                'title': cp.title or 'Без названия',
                'author': cp.author or 'Неизвестно',
                'created': str(cp.created) if cp.created else 'Неизвестно',
                'modified': str(cp.modified) if cp.modified else 'Неизвестно',
                'last_modified_by': cp.last_modified_by or 'Неизвестно',
                'revision': cp.revision or '0',
                'category': cp.category or 'Не указана',
                'keywords': cp.keywords or 'Нет',
                'comments': cp.comments or 'Нет комментариев'
            })

        # Даты файловой системы
        try:
            import datetime
            created = os.path.getctime(file_path)
            modified = os.path.getmtime(file_path)
            self.metadata['created_date'] = datetime.datetime.fromtimestamp(created).strftime('%Y-%m-%d %H:%M:%S')
            self.metadata['modified_date'] = datetime.datetime.fromtimestamp(modified).strftime('%Y-%m-%d %H:%M:%S')
        except:
            pass

        return self.metadata

    def extract_content(self, file_path, output_folder, extract_options):
        """
        Извлечение содержимого DOCX файла
        """
        # Убедимся, что метаданные есть
        if not hasattr(self, 'metadata') or not self.metadata:
            self._extract_metadata(file_path)

        results = {
            'text_file': None,
            'images': [],
            'tables': [],
            'other_files': [],
            'export_folder': None,
            'success': False
        }

        try:
            # Создаем папку для экспорта
            file_name = os.path.splitext(os.path.basename(file_path))[0]
            # Заменяем недопустимые символы в имени папки
            file_name = "".join(c for c in file_name if c.isalnum() or c in (' ', '-', '_')).rstrip()
            export_folder = os.path.join(output_folder, file_name)

            # УДАЛЯЕМ СТАРУЮ ПАПКУ если она существует
            if os.path.exists(export_folder):
                try:
                    # Закрываем возможные открытые файлы
                    import gc
                    gc.collect()

                    # Удаляем папку
                    shutil.rmtree(export_folder, ignore_errors=False)
                    print(f"Удалена старая папка: {export_folder}")
                except Exception as e:
                    raise Exception(f"Не удалось удалить старую папку {export_folder}. "
                                    f"Закройте все файлы в этой папке и попробуйте снова. "
                                    f"Ошибка: {str(e)}")

            # Создаем новую папку
            os.makedirs(export_folder, exist_ok=True)

            # Папки для разных типов данных
            folders = {
                'text': os.path.join(export_folder, 'text'),
                'images': os.path.join(export_folder, 'images'),
                'tables': os.path.join(export_folder, 'tables'),
                'other': os.path.join(export_folder, 'other')
            }

            for folder in folders.values():
                if not os.path.exists(folder):
                    os.makedirs(folder)

            # Извлечение текста
            if extract_options.get('text', False) or extract_options.get('all', False):
                text_content = self._extract_text()
                text_file = os.path.join(folders['text'], 'document_text.txt')

                with open(text_file, 'w', encoding='utf-8') as f:
                    f.write(text_content)

                results['text_file'] = text_file

            # Извлечение изображений
            if extract_options.get('images', False) or extract_options.get('all', False):
                images = self._extract_images(export_folder, folders['images'])
                results['images'] = images

            # Извлечение таблиц
            if extract_options.get('tables', False) or extract_options.get('all', False):
                tables = self._extract_tables(folders['tables'])
                results['tables'] = tables

            # Создание файла инструкций для DeepSeek
            instruction_file = self._create_instruction_file(export_folder, results)
            results['instruction_file'] = instruction_file

            # Сохранение метаданных
            metadata_file = os.path.join(export_folder, 'metadata.json')
            with open(metadata_file, 'w', encoding='utf-8') as f:
                json.dump({
                    'stats': self.stats,
                    'file_metadata': self.metadata,
                    'extract_results': {
                        'text_extracted': bool(results['text_file']),
                        'images_count': len(results['images']),
                        'tables_count': len(results['tables'])
                    }
                }, f, ensure_ascii=False, indent=2, default=str)

            results['metadata_file'] = metadata_file
            results['export_folder'] = export_folder
            results['success'] = True

        except Exception as e:
            # Если произошла ошибка, пытаемся очистить созданные папки
            try:
                if 'export_folder' in locals() and os.path.exists(export_folder):
                    shutil.rmtree(export_folder, ignore_errors=True)
            except:
                pass
            raise e

        return results

    def _extract_text(self):
        """Извлечение текста из документа"""
        if not self.document:
            return ""

        text_parts = []

        # Текст из параграфов
        for i, paragraph in enumerate(self.document.paragraphs, 1):
            if paragraph.text.strip():
                text_parts.append(f"=== Параграф {i} ===\n{paragraph.text}\n")

        # Текст из таблиц
        for i, table in enumerate(self.document.tables, 1):
            text_parts.append(f"\n=== Таблица {i} ===\n")
            for j, row in enumerate(table.rows):
                row_text = []
                for cell in row.cells:
                    cell_text = cell.text.strip()
                    row_text.append(cell_text if cell_text else "[пусто]")
                text_parts.append(f"Строка {j + 1}: {' | '.join(row_text)}\n")

        return "\n".join(text_parts)

    def _extract_images(self, base_folder, images_folder):
        """Извлечение изображений из DOCX файла"""
        images = []

        try:
            # DOCX - это ZIP архив
            with zipfile.ZipFile(self.metadata['filepath'], 'r') as docx_zip:
                # Ищем файлы в папке word/media/
                for file_info in docx_zip.infolist():
                    if file_info.filename.startswith('word/media/'):
                        image_filename = os.path.basename(file_info.filename)

                        # Извлекаем изображение
                        image_data = docx_zip.read(file_info.filename)

                        # Определяем формат
                        _, ext = os.path.splitext(image_filename)
                        if not ext:
                            try:
                                img = Image.open(BytesIO(image_data))
                                ext = f".{img.format.lower()}" if img.format else ".png"
                            except:
                                ext = ".png"

                        # Генерируем имя файла с префиксом R (рисунок)
                        image_counter = len(images) + 1
                        new_filename = f"R{image_counter:05d}{ext}"
                        image_path = os.path.join(images_folder, new_filename)

                        # Сохраняем изображение
                        with open(image_path, 'wb') as f:
                            f.write(image_data)

                        images.append({
                            'original_name': image_filename,
                            'saved_name': new_filename,
                            'path': image_path,
                            'size_bytes': len(image_data),
                            'format': ext[1:].upper() if ext else 'UNKNOWN'
                        })

        except Exception as e:
            print(f"Ошибка при извлечении изображений: {e}")

        return images

    def _extract_tables(self, tables_folder):
        """Извлечение таблиц в формате CSV (включая пустые)"""
        tables = []

        for i, table in enumerate(self.document.tables, 1):
            table_data = []
            has_content = False

            # Собираем данные таблицы
            for row_idx, row in enumerate(table.rows):
                row_data = []
                for cell_idx, cell in enumerate(row.cells):
                    cell_text = cell.text.strip()
                    row_data.append(cell_text)
                    if cell_text:  # Если в ячейке есть текст
                        has_content = True
                table_data.append(row_data)

            # Определяем максимальное количество колонок
            max_cols = 0
            if table_data:
                max_cols = max(len(row) for row in table_data)

            # Сохраняем таблицу в CSV
            table_filename = f"T{i:05d}.csv"
            table_path = os.path.join(tables_folder, table_filename)

            with open(table_path, 'w', encoding='utf-8') as f:
                if table_data:
                    for row in table_data:
                        # Дополняем строку до максимального количества колонок
                        while len(row) < max_cols:
                            row.append('')
                        f.write(';'.join(row) + '\n')
                else:
                    # Пустая таблица
                    f.write("")

            tables.append({
                'table_number': i,
                'filename': table_filename,
                'path': table_path,
                'rows': len(table_data),
                'columns': max_cols,
                'has_content': has_content,
                'is_empty': not has_content
            })

        return tables

    def _create_instruction_file(self, export_folder, results):
        """Создание файла инструкций для DeepSeek"""
        instructions = f"""# ИНСТРУКЦИЯ ПО СБОРКЕ DOCX ФАЙЛА ИЗ ТЕКСТОВОГО ПРЕДСТАВЛЕНИЯ

## 📁 СТРУКТУРА ПАПКИ РЕЗУЛЬТАТОВ:
{export_folder}/
├── text/document_text.txt      # Основной текст документа
"""

        if results['images']:
            instructions += "├── images/                    # Извлеченные изображения\n"
            for img in results['images']:
                instructions += f"│   ├── {img['saved_name']}    # Оригинал: {img['original_name']}\n"

        if results['tables']:
            instructions += "├── tables/                    # Таблицы в формате CSV\n"
            for table in results['tables']:
                empty_mark = " (пустая)" if table.get('is_empty', False) else ""
                instructions += f"│   ├── {table['filename']}    # Таблица {table['table_number']}{empty_mark}\n"

        instructions += "└── metadata.json              # Метаданные документа\n\n"

        instructions += """## 🛠️ ИНСТРУКЦИЯ ПО СБОРКЕ НОВОГО DOCX:

### 1. СОЗДАЙТЕ НОВЫЙ ДОКУМЕНТ
- Откройте Microsoft Word или совместимый редактор
- Создайте новый документ

### 2. ВОССТАНОВИТЕ ТЕКСТ
- Откройте файл: `text/document_text.txt`
- Скопируйте весь текст
- Вставьте в новый документ, сохраняя структуру:
  - Каждый "=== Параграф X ===" начинайте с новой строки
  - Между параграфами оставляйте пустую строку

### 3. ВОССТАНОВИТЕ ТАБЛИЦЫ (если есть)
Для каждой таблицы в тексте:
1. Найдите соответствующий CSV файл в папке `tables/`
2. Откройте CSV файл (можно в Excel или текстовом редакторе)
3. В Word: Вставка → Таблица → Вставить таблицу
4. Укажите количество строк и столбцов из CSV
5. Заполните таблицу данными из CSV
   - Ячейки разделены точкой с запятой
   - Пустые ячейки оставьте пустыми

### 4. ВСТАВЬТЕ ИЗОБРАЖЕНИЯ (если есть)
Для каждого упоминания изображения в тексте:
1. Найдите соответствующий файл в папке `images/`
2. В Word: Вставка → Рисунки → Этот устройство
3. Выберите файл изображения
4. Отформатируйте изображение при необходимости

### 5. НАСТРОЙТЕ ФОРМАТИРОВАНИЕ
- Используйте `metadata.json` для восстановления:
  - Заголовок документа
  - Автора
  - Ключевые слова
- Настройте шрифты, отступы, выравнивание
- Добавьте нумерацию страниц если нужно

### 6. ПРОВЕРЬТЕ И СОХРАНИТЕ
- Проверьте, что все элементы на месте
- Убедитесь в сохранении структуры
- Сохраните как DOCX файл

## 📝 ПРИМЕЧАНИЯ:
1. **Таблицы**: CSV файлы используют разделитель ';'
2. **Изображения**: Сохраняются в оригинальном качестве
3. **Метаданные**: Файл `metadata.json` содержит всю информацию о документе
4. **Пустые таблицы**: Создайте таблицу с указанными размерами, но не заполняйте
5. **Совместимость**: Для лучших результатов используйте Microsoft Word

## 🔄 ОБРАТНАЯ СБОРКА ДЛЯ DEEPSEEK:
Для обратной сборки документа из текстового представления:
1. DeepSeek должен прочитать эту инструкцию
2. Использовать текст из `document_text.txt` как основу
3. Заменить ссылки на таблицы и изображения соответствующими вставками
4. Сохранить форматирование согласно инструкциям выше
"""

        instruction_file = os.path.join(export_folder, "INSTRUCTIONS_FOR_DEEPSEEK.txt")
        with open(instruction_file, 'w', encoding='utf-8') as f:
            f.write(instructions)

        return instruction_file

    def debug_analysis(self, file_path):
        """Режим отладки: показывает что находит анализатор"""
        print("\n" + "=" * 60)
        print("DEBUG АНАЛИЗ DOCX ФАЙЛА")
        print("=" * 60)

        try:
            # 1. Базовый анализ через python-docx
            doc = Document(file_path)
            print(f"\n1. Python-docx анализ:")
            print(f"   • Таблиц: {len(doc.tables)}")
            print(f"   • Параграфов: {len(doc.paragraphs)}")
            print(f"   • Секций: {len(doc.sections)}")

            # 2. ZIP анализ
            with zipfile.ZipFile(file_path, 'r') as docx_zip:
                print(f"\n2. ZIP анализ:")

                # Медиафайлы
                media_files = [f for f in docx_zip.namelist()
                               if f.startswith('word/media/') and not f.endswith('/')]
                print(f"   • Файлов в word/media/: {len(media_files)}")
                if media_files:
                    for f in media_files[:3]:
                        print(f"     - {os.path.basename(f)}")
                    if len(media_files) > 3:
                        print(f"     ... и ещё {len(media_files) - 3} файлов")

            print("\n" + "=" * 60)
            print("КОНЕЦ DEBUG АНАЛИЗА")
            print("=" * 60 + "\n")

        except Exception as e:
            print(f"Ошибка при debug анализе: {e}")


# Функция для пакетной обработки
def batch_process_files(file_paths, output_folder, extract_options):
    """Пакетная обработка нескольких DOCX файлов"""
    all_results = []

    for i, file_path in enumerate(file_paths):
        try:
            print(f"\nОбработка файла {i + 1}/{len(file_paths)}: {os.path.basename(file_path)}")

            analyzer = DocxAnalyzer()
            stats, metadata = analyzer.analyze_file(file_path)
            results = analyzer.extract_content(file_path, output_folder, extract_options)

            all_results.append({
                'file': file_path,
                'stats': stats,
                'metadata': metadata,
                'results': results
            })

            print(f"  ✓ Успешно: {stats['tables']} таблиц, {stats['images']} изображений")

        except Exception as e:
            print(f"  ✗ Ошибка: {e}")
            all_results.append({
                'file': file_path,
                'error': str(e)
            })

    # Создание общего отчета
    if all_results:
        report_file = os.path.join(output_folder, "BATCH_PROCESSING_REPORT.txt")
        with open(report_file, 'w', encoding='utf-8') as f:
            f.write("=" * 60 + "\n")
            f.write("ОТЧЕТ О ПАКЕТНОЙ ОБРАБОТКЕ DOCX ФАЙЛОВ\n")
            f.write("=" * 60 + "\n\n")

            successful = 0
            failed = 0

            for result in all_results:
                if 'error' in result:
                    failed += 1
                    f.write(f"❌ ФАЙЛ: {os.path.basename(result['file'])}\n")
                    f.write(f"   ОШИБКА: {result['error']}\n")
                else:
                    successful += 1
                    f.write(f"✅ ФАЙЛ: {result['metadata']['filename']}\n")
                    f.write(f"   • Таблиц: {result['stats']['tables']}\n")
                    f.write(f"   • Изображений: {result['stats']['images']}\n")
                    f.write(f"   • Папка: {result['results']['export_folder']}\n")
                f.write("-" * 40 + "\n")

            f.write(f"\n📊 ИТОГО: {successful} успешно, {failed} с ошибками\n")
            f.write(f"📁 Результаты в: {output_folder}\n")
            f.write("=" * 60 + "\n")

    return all_results