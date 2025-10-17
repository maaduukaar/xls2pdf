import pandas as pd
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
import os
import math
import argparse
import re

# Опционально для PDF
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable, PageBreak
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.lib.fonts import addMapping
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False

class TaskProcessor:
    def __init__(self, input_file, chunk_size=10, output_format='docx', clean_description=False):
        self.input_file = input_file
        self.chunk_size = chunk_size
        self.output_format = output_format.lower()
        self.clean_description = clean_description
        self.headers = []

        if self.output_format == 'pdf' and not PDF_AVAILABLE:
            print("❌ Для создания PDF файлов необходимо установить: pip install reportlab")
            self.output_format = 'docx'
            print("✓ Переключено на формат DOCX")

    def clean_description_text(self, text):
        """Очищает текст от HTML и Markdown тегов, оставляет ссылки и переносы строк"""
        if pd.isna(text) or str(text).strip() == '':
            return '—'

        text = str(text)

        # Нормализуем переводы строк (CRLF, CR -> LF)
        text = text.replace('\r\n', '\n').replace('\r', '\n')

        # Используем словарь для хранения плейсхолдеров и их оригинальных значений
        placeholders = {}

        # Найти и временно заменить Markdown ссылки [текст](url)
        markdown_links = re.findall(r'\[([^\]]+)\]\(([^\)]+)\)', text)
        for i, (link_text, url) in enumerate(markdown_links):
            placeholder = f"__LINK_{i}__"
            placeholders[placeholder] = f"{link_text} ({url})"
            text = text.replace(f'[{link_text}]({url})', placeholder)

        # Найти и временно заменить HTML ссылки <a href="url">текст</a>
        html_links = re.findall(r"<a[^>]*href=[\"']([^\"']*)[\"'][^>]*>([^<]*)</a>", text, re.IGNORECASE)
        for i, (url, link_text) in enumerate(html_links):
            placeholder = f"__HTMLLINK_{i}__"
            placeholders[placeholder] = f"{link_text} ({url})"
            text = re.sub(r"<a[^>]*href=[\"']" + re.escape(url) + r"[\"'][^>]*>" + re.escape(link_text) + r"</a>",
                         placeholder, text, flags=re.IGNORECASE)

        # Найти и временно заменить URL в угловых скобках <http://...>
        url_in_brackets = re.findall(r'<(https?://[^>]+)>', text)
        for i, url in enumerate(url_in_brackets):
            placeholder = f"__URLBRACKET_{i}__"
            placeholders[placeholder] = f"<{url}>"
            text = text.replace(f'<{url}>', placeholder)

        # Найти и временно заменить "мнимые" теги с кириллицей <Текст на русском>
        # Регулярное выражение для поиска тегов с кириллицей внутри
        cyrillic_tags = re.findall(r'<([^<>]*[а-яА-ЯёЁ][^<>]*)>', text)
        for i, tag_content in enumerate(cyrillic_tags):
            placeholder = f"__CYRTAG_{i}__"
            placeholders[placeholder] = f"<{tag_content}>"
            text = text.replace(f'<{tag_content}>', placeholder)

        # Найти простые URL и сохранить их
        simple_urls = re.findall(r'https?://[^\s<>\[\]]+', text)
        for i, url in enumerate(simple_urls):
            placeholder = f"__URL_{i}__"
            placeholders[placeholder] = url
            text = text.replace(url, placeholder)

        # Убираем HTML теги (но не наши сохраненные плейсхолдеры)
        text = re.sub(r'<[^>]+>', '', text)

        # Убираем Markdown форматирование
        text = re.sub(r'\*\*([^*]+)\*\*', r'\1', text)  # **жирный**
        text = re.sub(r'\*([^*]+)\*', r'\1', text)        # *курсив*
        text = re.sub(r'`([^`]+)`', r'\1', text)            # `код`
        text = re.sub(r'```[^`]*```', '', text)              # ```блок кода```
        text = re.sub(r'^#{1,6}\s+', '', text, flags=re.MULTILINE)  # # заголовки
        text = re.sub(r'^[\-*+]\s+', '', text, flags=re.MULTILINE)  # - списки
        text = re.sub(r'^>\s*', '', text, flags=re.MULTILINE)  # > цитаты

        # Восстанавливаем ссылки и сохраненные теги с кириллицей
        for placeholder, original in placeholders.items():
            text = text.replace(placeholder, original)

        # Нормализуем пробелы, сохраняя переносы строк
        # Меняем последовательности пробелов/табов (кроме переводов строк) на один пробел
        text = re.sub(r'[^\S\n]+', ' ', text)
        # Сжимаем более чем два подряд перевода строки до двух (чтобы не терять пустые строки)
        text = re.sub(r'\n{3,}', '\n\n', text)
        # Удаляем пробелы в начале/конце текста, но не убираем переводы строк внутри
        text = text.strip(' \t')

        return text if text else '—'

    def read_excel_file(self):
        """Читает Excel файл с поддержкой разных форматов"""
        print(f"📖 Читаем файл: {self.input_file}")

        # Пробуем разные движки
        for engine in ['openpyxl', 'xlrd', None]:
            try:
                if engine:
                    df = pd.read_excel(self.input_file, engine=engine)
                else:
                    df = pd.read_excel(self.input_file)
                print(f"✓ Файл прочитан с движком: {engine or 'default'}")

                # Сохраняем заголовки из первой строки
                self.headers = list(df.columns)
                print(f"📋 Найдено столбцов: {len(self.headers)}")
                print(f"📋 Заголовки: {self.headers}")
                print(f"📋 Первый столбец '{self.headers[0]}' будет использоваться для заголовков задач")

                # Проверяем наличие столбца "Описание"
                if self.clean_description:
                    description_columns = [col for col in self.headers if 'описание' in col.lower()]
                    if description_columns:
                        print(f"🧹 Включена очистка столбца: {description_columns[0]}")
                    else:
                        print(f"⚠️ Столбец 'Описание' не найден, очистка отключена")
                        self.clean_description = False

                return df
            except Exception as e:
                if engine is None:  # Последняя попытка
                    raise e
                continue

    def setup_docx_fonts(self, doc):
        """Настраивает шрифты для поддержки кириллицы в DOCX"""
        # Получаем стили документа
        styles = doc.styles

        # Настраиваем стиль Normal для кириллицы
        normal_style = styles['Normal']
        normal_font = normal_style.font
        normal_font.name = 'Times New Roman'
        normal_font.size = Pt(11)

        # Настраиваем заголовки
        try:
            heading1 = styles['Heading 1']
            heading1.font.name = 'Times New Roman'
            heading1.font.size = Pt(16)
        except:
            pass

        try:
            heading2 = styles['Heading 2'] 
            heading2.font.name = 'Times New Roman'
            heading2.font.size = Pt(14)
        except:
            pass

    def get_task_title(self, row):
        """Формирует заголовок задачи на основе первого столбца"""
        if len(self.headers) == 0:
            return "Задача"

        first_column_value = row.get(self.headers[0], '')

        # Обработка пустых значений
        if pd.isna(first_column_value) or str(first_column_value).strip() == '':
            return "Задача"

        # Убираем двоеточие из значения
        clean_value = str(first_column_value).replace(':', '')

        return f"Задача {clean_value}"

    def process_field_value(self, header, value):
        """Обрабатывает значение поля с учетом специальных правил"""
        # Обработка пустых значений
        if pd.isna(value) or str(value).strip() == '' or str(value).lower() == 'nan':
            return '—'

        # Специальная обработка для столбца "Описание"
        if self.clean_description and 'описание' in header.lower():
            processed_value = self.clean_description_text(value)
        else:
            processed_value = str(value)
            
        # Замена смайлика галочки ✅ на " ✓" (с пробелом и Unicode символом U+2714)
        processed_value = processed_value.replace("✅", " :готово:")
            
        return processed_value

    def add_multiline_paragraph(self, doc, header, display_value):
        """Добавляет параграф с поддержкой многострочного текста"""
        lines = display_value.split('\n')

        for i, line in enumerate(lines):
            if i == 0:
                # Первая строка с заголовком
                paragraph = doc.add_paragraph()
                header_run = paragraph.add_run(f'{header}: ')
                header_run.bold = True
                header_run.font.name = 'Times New Roman'
                header_run.font.size = Pt(11)

                value_run = paragraph.add_run(line.strip())
                value_run.font.name = 'Times New Roman'
                value_run.font.size = Pt(11)

            else:
                # Последующие строки без заголовка
                if line.strip():  # Только если строка не пустая
                    paragraph = doc.add_paragraph()
                    value_run = paragraph.add_run(line.strip())
                    value_run.font.name = 'Times New Roman'
                    value_run.font.size = Pt(11)
                else:
                    # Пустая строка
                    doc.add_paragraph()

    def create_docx_file(self, data_chunk, chunk_number, output_dir):
        """Создает DOCX файл с поддержкой кириллицы и очистки текста"""
        doc = Document()

        # Настраиваем шрифты для кириллицы
        self.setup_docx_fonts(doc)

        # НЕ добавляем общий заголовок документа

        for idx, (index, row) in enumerate(data_chunk.iterrows(), 1):
            # Заголовок задачи на основе первого столбца
            task_title = self.get_task_title(row)
            task_heading = doc.add_heading(task_title, level=1)
            task_run = task_heading.runs[0]
            task_run.font.name = 'Times New Roman'
            task_run.font.size = Pt(16)

            # Используем ВСЕ заголовки КРОМЕ ПЕРВОГО (чтобы избежать дублирования)
            for header in self.headers[1:]:
                value = row.get(header, '')
                display_value = self.process_field_value(header, value)

                # Проверяем, есть ли переносы строк в тексте
                if '\n' in display_value and display_value != '—':
                    self.add_multiline_paragraph(doc, header, display_value)
                else:
                    # Обычный параграф
                    paragraph = doc.add_paragraph()

                    # Добавляем название поля жирным шрифтом
                    header_run = paragraph.add_run(f'{header}: ')
                    header_run.bold = True
                    header_run.font.name = 'Times New Roman'
                    header_run.font.size = Pt(11)

                    # Добавляем значение обычным шрифтом
                    value_run = paragraph.add_run(display_value)
                    value_run.font.name = 'Times New Roman'
                    value_run.font.size = Pt(11)

            # Разрыв страницы между задачами — каждая задача на новой странице
            if idx < len(data_chunk):
                doc.add_page_break()

        filename = f'tasks_part_{chunk_number:04d}.docx'
        filepath = os.path.join(output_dir, filename)
        doc.save(filepath)
        return filename

    def setup_pdf_fonts(self):
        """Настраивает шрифты для PDF с поддержкой кириллицы (регулярный + жирный)"""
        try:
            import platform
            system = platform.system()

            # Возможные пары (regular, bold)
            if system == "Windows":
                candidates = [
                    ('C:/Windows/Fonts/times.ttf', 'C:/Windows/Fonts/timesbd.ttf'),
                    ('C:/Windows/Fonts/arial.ttf', 'C:/Windows/Fonts/arialbd.ttf')
                ]
            elif system == "Darwin":  # macOS
                candidates = [
                    ('/Library/Fonts/Times New Roman.ttf', '/Library/Fonts/Times New Roman Bold.ttf'),
                    ('/System/Library/Fonts/Times.ttc', '/System/Library/Fonts/Times.ttc')  # ttc may contain bold
                ]
            else:  # Linux
                candidates = [
                    ('/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf', '/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf'),
                    ('/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf', '/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf')
                ]

            # Попытка найти пару regular+bold
            for reg_path, bold_path in candidates:
                if os.path.exists(reg_path) and os.path.exists(bold_path):
                    try:
                        pdfmetrics.registerFont(TTFont('CustomFont', reg_path))
                        pdfmetrics.registerFont(TTFont('CustomFont-Bold', bold_path))
                        try:
                            addMapping('CustomFont', 0, 0, 'CustomFont')
                            addMapping('CustomFont', 1, 0, 'CustomFont-Bold')
                        except Exception:
                            # addMapping может быть недоступен в некоторых окружениях — игнорируем
                            pass
                        return 'CustomFont'
                    except Exception:
                        continue

            # Если не нашлось пары, попробуем зарегистрировать любой доступный один файл из кандидатов
            for reg_path, bold_path in candidates:
                if os.path.exists(reg_path):
                    try:
                        pdfmetrics.registerFont(TTFont('CustomFont', reg_path))
                        return 'CustomFont'
                    except Exception:
                        continue
                if os.path.exists(bold_path):
                    try:
                        pdfmetrics.registerFont(TTFont('CustomFont', bold_path))
                        return 'CustomFont'
                    except Exception:
                        continue

        except Exception as e:
            print(f"⚠️ Не удалось настроить кириллические шрифты для PDF: {e}")

        # Фоллбек на стандартные шрифты (у них обычно есть поддержка bold)
        return 'Times-Roman'

    def create_pdf_file(self, data_chunk, chunk_number, output_dir):
        """Создает PDF файл с поддержкой кириллицы и очистки текста"""
        if not PDF_AVAILABLE:
            return None

        filename = f'tasks_part_{chunk_number:04d}.pdf'
        filepath = os.path.join(output_dir, filename)

        # Настраиваем шрифт для кириллицы
        font_name = self.setup_pdf_fonts()

        # импорт констант выравнивания (внутри функции, чтобы не ломать при отсутствии reportlab)
        from reportlab.lib.enums import TA_CENTER

        doc = SimpleDocTemplate(filepath, pagesize=A4)
        styles = getSampleStyleSheet()

        # Создаем стили с кириллическими шрифтами
        task_title_style = ParagraphStyle(
            'TaskTitle', 
            parent=styles['Heading1'], 
            fontSize=16, 
            spaceAfter=12,
            fontName=font_name
        )

        field_style = ParagraphStyle(
            'FieldStyle', 
            parent=styles['Normal'], 
            fontSize=10, 
            spaceAfter=6,
            fontName=font_name
        )

        # стиль для разделителя
        separator_style = ParagraphStyle(
            'Separator',
            parent=styles['Normal'],
            fontSize=10,
            spaceBefore=6,
            spaceAfter=6,
            fontName=font_name,
            alignment=TA_CENTER
        )

        story = []

        # НЕ добавляем общий заголовок документа

        for idx, (index, row) in enumerate(data_chunk.iterrows(), 1):
            # Заголовок задачи на основе первого столбца
            task_title = self.get_task_title(row)

            # Экранируем HTML символы для PDF
            task_title_escaped = task_title.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            story.append(Paragraph(task_title_escaped, task_title_style))

            # Используем ВСЕ заголовки КРОМЕ ПЕРВОГО (чтобы избежать дублирования)
            for header in self.headers[1:]:
                value = row.get(header, '')
                display_value = self.process_field_value(header, value)

                # Экранируем HTML символы для PDF и обрабатываем Unicode
                display_value = str(display_value).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                header_escaped = str(header).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')

                # Обрабатываем переносы строк в PDF
                if '\n' in display_value and display_value != '—':
                    lines = display_value.split('\n')
                    for i, line in enumerate(lines):
                        if i == 0:
                            field_text = f'<b>{header_escaped}:</b> {line.strip()}'
                        else:
                            field_text = line.strip()
                        if field_text.strip():
                            story.append(Paragraph(field_text, field_style))
                else:
                    field_text = f'<b>{header_escaped}:</b> {display_value}'
                    story.append(Paragraph(field_text, field_style))

            # Разделитель между задачами в PDF + переход на следующую страницу
            if idx < len(data_chunk):
                # небольшой отступ перед линией
                story.append(Spacer(1, 6))

                # Горизонтальная линия от края до края как единый элемент (опционально)
                story.append(HRFlowable(width="100%", thickness=1, lineCap='round', color=colors.black, spaceBefore=0, spaceAfter=0))

                # небольшой отступ после линии
                story.append(Spacer(1, 6))

                # Разрыв страницы — каждая задача начинается с новой страницы
                story.append(PageBreak())

        doc.build(story)
        return filename

    def process(self):
        """Основная функция обработки"""

        # Проверяем файл
        if not os.path.exists(self.input_file):
            print(f"❌ Файл {self.input_file} не найден!")
            return None

        # Создаем выходную папку
        output_dir = f'output_{self.output_format}_files'
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
            print(f"✓ Создана папка: {output_dir}")

        try:
            # Читаем файл
            df = self.read_excel_file()
            print(f"✓ Строк данных: {len(df)}")

            # Показываем пример первой строки и заголовка задачи
            if len(df) > 0:
                print(f"\n📝 Пример структуры задачи:")

                # Показываем заголовок задачи
                sample_title = self.get_task_title(df.iloc[0])
                print(f"\n🏷️ Заголовок: '{sample_title}'")

                # Показываем поля (начиная со второго столбца)
                print(f"📋 Поля задачи (исключается первый столбец):")
                for header in self.headers[1:5]:  # Показываем первые 4 поля после первого
                    value = df.iloc[0][header]
                    processed_value = self.process_field_value(header, value)

                    # Обрезаем длинные значения для предпросмотра
                    if len(processed_value) > 50:
                        display_preview = processed_value[:50] + "..."
                    else:
                        display_preview = processed_value

                    print(f"  {header}: {display_preview}")

                    # Показываем статус очистки
                    if self.clean_description and 'описание' in header.lower():
                        print(f"    🧹 [применена очистка HTML/Markdown]")

                if len(self.headers) > 6:
                    print(f"  ... и ещё {len(self.headers) - 6} полей")

            # Вычисляем количество файлов
            total_chunks = math.ceil(len(df) / self.chunk_size)
            print(f"\n📊 Будет создано {total_chunks} файлов формата {self.output_format.upper()}")
            print(f"📊 По {self.chunk_size} записей в каждом файле")
            print(f"🔤 С поддержкой кириллицы")
            print(f"🚫 Без дублирования первого столбца в теле задачи")
            if self.clean_description:
                print(f"🧹 С очисткой столбца 'Описание' от HTML/Markdown")

            # Обрабатываем по чанкам
            created_files = []

            for i in range(0, len(df), self.chunk_size):
                chunk_number = (i // self.chunk_size) + 1
                chunk = df.iloc[i:i + self.chunk_size]

                print(f"⚙️ Обрабатываем чанк {chunk_number}/{total_chunks} (строки {i+1}-{min(i+self.chunk_size, len(df))})")

                if self.output_format == 'docx':
                    filename = self.create_docx_file(chunk, chunk_number, output_dir)
                else:  # pdf
                    filename = self.create_pdf_file(chunk, chunk_number, output_dir)

                if filename:
                    created_files.append(filename)
                    print(f"✓ Создан: {filename}")

            print(f"\n🎉 Обработка завершена!")
            print(f"📁 Создано файлов: {len(created_files)}")
            print(f"📂 Файлы сохранены в папке: {output_dir}")

            return created_files

        except Exception as e:
            print(f"❌ Ошибка: {str(e)}")
            import traceback
            print(f"Подробности: {traceback.format_exc()}")
            return None

def main():
    parser = argparse.ArgumentParser(description='Конвертер XLS в DOCX/PDF с поддержкой кириллицы и очистки текста')
    parser.add_argument('input_file', help='Путь к входному XLS файлу')
    parser.add_argument('--chunk-size', type=int, default=10, help='Количество строк в каждом файле (по умолчанию: 10)')
    parser.add_argument('--format', choices=['docx', 'pdf'], default='docx', help='Формат выходных файлов (по умолчанию: docx)')
    parser.add_argument('--clean-description', action='store_true', help='Включить очистку столбца "Описание" от HTML/Markdown тегов')

    args = parser.parse_args()

    processor = TaskProcessor(args.input_file, args.chunk_size, args.format, args.clean_description)
    result = processor.process()

    if result:
        print(f"\nСписок созданных файлов:")
        for i, filename in enumerate(result, 1):
            print(f"{i:3d}. {filename}")

if __name__ == "__main__":
    # Если запускается без аргументов, используем интерактивный режим
    import sys

    if len(sys.argv) == 1:
        print("=== Конвертер XLS в DOCX/PDF с поддержкой кириллицы и очистки ===\n")
        print("📋 Заголовки будут автоматически взяты из первой строки файла")
        print("🏷️ Заголовки задач будут формироваться из первого столбца")
        print("🚫 Первый столбец НЕ дублируется в теле задачи")
        print("🔤 Полная поддержка кириллицы и Unicode")
        print("🧹 Опциональная очистка столбца 'Описание'\n")

        input_file = input("Введите путь к XLS файлу: ").strip()
        if not input_file:
            print("❌ Не указан файл!")
            exit(1)

        try:
            chunk_size = int(input("Количество строк в файле (по умолчанию 10): ") or 10)
        except ValueError:
            chunk_size = 10

        output_format = input("Формат файлов (docx/pdf, по умолчанию docx): ").strip().lower() or 'docx'
        if output_format not in ['docx', 'pdf']:
            output_format = 'docx'

        clean_description = input("Включить очистку столбца 'Описание' от HTML/Markdown? (y/N): ").strip().lower() == 'y'

        print(f"\n🚀 Запускаем обработку...")
        processor = TaskProcessor(input_file, chunk_size, output_format, clean_description)
        result = processor.process()

        if result:
            print(f"\nСписок созданных файлов:")
            for i, filename in enumerate(result, 1):
                print(f"{i:3d}. {filename}")

            print(f"\n✨ Готово! Все файлы созданы успешно.")
        else:
            print("❌ Произошла ошибка при обработке файла")
    else:
        main()
