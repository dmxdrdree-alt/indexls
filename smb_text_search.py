import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import threading
import concurrent.futures
import os
import sys
import time
from pathlib import Path
import logging
import chardet
from typing import List, Generator

# Импорты для обработки файлов
try:
    import docx
except ImportError:
    docx = None

try:
    import openpyxl
except ImportError:
    openpyxl = None

try:
    from pptx import Presentation
except ImportError:
    pptx = None

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

# Настройка логирования
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class SMBTextSearchApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Поиск текста в сетевой папке SMB")
        self.root.geometry("800x600")
        
        # Переменные для поиска
        self.search_path = tk.StringVar()
        self.search_query = tk.StringVar()
        self.is_searching = False
        self.search_results = []
        self.executor = concurrent.futures.ThreadPoolExecutor(max_workers=1)
        self.search_future = None
        
        self.setup_ui()
    
    def setup_ui(self):
        # Основной контейнер
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Путь к папке
        ttk.Label(main_frame, text="Путь к сетевой папке (UNC):").grid(row=0, column=0, sticky=tk.W, pady=2)
        path_frame = ttk.Frame(main_frame)
        path_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=2)
        self.path_entry = ttk.Entry(path_frame, textvariable=self.search_path, width=70)
        self.path_entry.grid(row=0, column=0, sticky=(tk.W, tk.E))
        ttk.Button(path_frame, text="...", command=self.browse_folder).grid(row=0, column=1, padx=(5, 0))
        path_frame.columnconfigure(0, weight=1)
        
        # Поисковая строка
        ttk.Label(main_frame, text="Искомый текст:").grid(row=2, column=0, sticky=tk.W, pady=(10, 2))
        self.query_entry = ttk.Entry(main_frame, textvariable=self.search_query, width=70)
        self.query_entry.grid(row=3, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=2)
        
        # Кнопка поиска
        self.search_button = ttk.Button(main_frame, text="Начать поиск", command=self.start_search)
        self.search_button.grid(row=4, column=0, columnspan=2, pady=10)
        
        # Статусная строка
        self.status_var = tk.StringVar(value="Готов к поиску")
        self.status_label = ttk.Label(main_frame, textvariable=self.status_var)
        self.status_label.grid(row=5, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=5)
        
        # Список результатов
        ttk.Label(main_frame, text="Результаты поиска:").grid(row=6, column=0, sticky=tk.W, pady=(10, 2))
        
        # Создаем фрейм для списка с прокруткой
        list_frame = ttk.Frame(main_frame)
        list_frame.grid(row=7, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)
        
        # Создаем Treeview для отображения результатов
        columns = ('file_path', 'matches_count')
        self.results_tree = ttk.Treeview(list_frame, columns=columns, show='tree headings', height=15)
        self.results_tree.heading('file_path', text='Файл')
        self.results_tree.heading('matches_count', text='Найдено совпадений')
        self.results_tree.column('file_path', width=600)
        self.results_tree.column('matches_count', width=150)
        
        # Добавляем прокрутку
        scrollbar_y = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.results_tree.yview)
        scrollbar_x = ttk.Scrollbar(list_frame, orient=tk.HORIZONTAL, command=self.results_tree.xview)
        self.results_tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)
        
        self.results_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar_y.grid(row=0, column=1, sticky=(tk.N, tk.S))
        scrollbar_x.grid(row=1, column=0, sticky=(tk.W, tk.E))
        
        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)
        
        # Привязываем двойной клик к открытию файла
        self.results_tree.bind('<Double-1>', self.open_selected_file)
        
        # Добавляем кнопку для перехода к папке файла
        ttk.Button(main_frame, text="Перейти к папке", command=self.open_folder_of_selected_file).grid(row=8, column=0, columnspan=2, pady=5)
        
        # Настройка веса для растяжения
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(7, weight=1)
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
    
    def browse_folder(self):
        """Открыть диалог выбора папки"""
        folder_path = filedialog.askdirectory()
        if folder_path:
            self.search_path.set(folder_path)
    
    def start_search(self):
        """Начать поиск в отдельном потоке"""
        if self.is_searching:
            # Если уже идет поиск, отменяем его
            self.cancel_search()
            return
        
        # Проверяем введенные данные
        path = self.search_path.get().strip()
        query = self.search_query.get().strip()
        
        if not path:
            messagebox.showerror("Ошибка", "Укажите путь к папке")
            return
        
        if not query:
            messagebox.showerror("Ошибка", "Укажите искомый текст")
            return
        
        # Проверяем существование пути
        if not os.path.exists(path):
            messagebox.showerror("Ошибка", f"Путь не существует: {path}")
            return
        
        self.is_searching = True
        self.search_button.config(text="Отменить поиск")
        self.status_var.set("Поиск...")
        self.search_results = []
        
        # Очищаем старые результаты
        for item in self.results_tree.get_children():
            self.results_tree.delete(item)
        
        # Запускаем поиск в фоновом потоке
        self.search_future = self.executor.submit(self.perform_search, path, query)
        self.check_search_progress()
    
    def cancel_search(self):
        """Отменить текущий поиск"""
        if self.search_future:
            self.search_future.cancel()
        self.is_searching = False
        self.search_button.config(text="Начать поиск")
        self.status_var.set("Поиск отменен")
    
    def check_search_progress(self):
        """Проверить прогресс поиска"""
        if self.search_future and self.search_future.done():
            try:
                results = self.search_future.result()
                self.search_results = results
                self.display_results()
                self.status_var.set(f"Поиск завершен. Найдено {len(self.search_results)} файлов.")
            except concurrent.futures.CancelledError:
                self.status_var.set("Поиск отменен")
            except Exception as e:
                logger.error(f"Ошибка при выполнении поиска: {e}")
                self.status_var.set("Ошибка при поиске")
            
            self.is_searching = False
            self.search_button.config(text="Начать поиск")
        else:
            # Продолжаем проверять через 100 мс
            if self.is_searching:
                self.root.after(100, self.check_search_progress)
    
    def perform_search(self, search_path: str, query: str) -> List[dict]:
        """
        Выполнить поиск текста в файлах
        
        Args:
            search_path: Путь к папке для поиска
            query: Искомый текст
            
        Returns:
            Список словарей с результатами: {'path': путь, 'matches': количество совпадений}
        """
        results = []
        query_lower = query.lower()
        
        # Поддерживаемые расширения
        supported_extensions = {
            '.txt', '.log', '.csv',  # текстовые файлы
            '.pdf',                 # PDF
            '.docx', '.xlsx', '.pptx'  # офисные документы
        }
        
        # Рекурсивно обходим все файлы
        for root, dirs, files in os.walk(search_path):
            if not self.is_searching:  # Проверяем, не отменили ли поиск
                break
                
            for file in files:
                if not self.is_searching:  # Проверяем снова на случай отмены
                    break
                    
                file_path = os.path.join(root, file)
                
                # Проверяем расширение файла
                _, ext = os.path.splitext(file.lower())
                if ext not in supported_extensions:
                    continue
                
                try:
                    matches_count = self.search_in_file(file_path, query_lower)
                    if matches_count > 0:
                        results.append({
                            'path': file_path,
                            'matches': matches_count
                        })
                        # Обновляем статус в основном потоке
                        self.root.after(0, lambda: self.status_var.set(f"Найдено {len(results)} файлов..."))
                except Exception as e:
                    logger.error(f"Ошибка при обработке файла {file_path}: {e}")
                    continue
        
        return results
    
    def search_in_file(self, file_path: str, query: str) -> int:
        """
        Поиск текста в отдельном файле
        
        Args:
            file_path: Путь к файлу
            query: Искомый текст (в нижнем регистре)
            
        Returns:
            Количество совпадений
        """
        _, ext = os.path.splitext(file_path.lower())
        
        try:
            if ext in ['.txt', '.log', '.csv']:
                return self.search_in_text_file(file_path, query)
            elif ext == '.pdf':
                return self.search_in_pdf_file(file_path, query)
            elif ext == '.docx':
                return self.search_in_docx_file(file_path, query)
            elif ext == '.xlsx':
                return self.search_in_xlsx_file(file_path, query)
            elif ext == '.pptx':
                return self.search_in_pptx_file(file_path, query)
            else:
                return 0
        except Exception as e:
            logger.error(f"Ошибка при поиске в файле {file_path}: {e}")
            return 0
    
    def search_in_text_file(self, file_path: str, query: str) -> int:
        """Поиск в текстовом файле с поддержкой разных кодировок"""
        encodings_to_try = ['utf-8', 'cp1251', 'latin-1']
        
        for encoding in encodings_to_try:
            try:
                with open(file_path, 'r', encoding=encoding) as f:
                    content = f.read().lower()
                    return content.count(query)
            except UnicodeDecodeError:
                continue
            except Exception:
                continue
        
        # Если не удалось прочитать ни в одной кодировке, пробуем chardet
        try:
            with open(file_path, 'rb') as f:
                raw_data = f.read()
                result = chardet.detect(raw_data)
                encoding = result['encoding']
                if encoding:
                    content = raw_data.decode(encoding).lower()
                    return content.count(query)
        except Exception:
            pass
        
        return 0
    
    def search_in_pdf_file(self, file_path: str, query: str) -> int:
        """Поиск в PDF файле"""
        if not pdfplumber:
            logger.error("pdfplumber не установлен для обработки PDF файлов")
            return 0
        
        try:
            matches_count = 0
            with pdfplumber.open(file_path) as pdf:
                for page in pdf.pages:
                    text = page.extract_text()
                    if text:
                        matches_count += text.lower().count(query)
            return matches_count
        except Exception as e:
            logger.error(f"Ошибка при обработке PDF {file_path}: {e}")
            return 0
    
    def search_in_docx_file(self, file_path: str, query: str) -> int:
        """Поиск в DOCX файле"""
        if not docx:
            logger.error("python-docx не установлен для обработки DOCX файлов")
            return 0
        
        try:
            doc = docx.Document(file_path)
            matches_count = 0
            
            # Ищем в параграфах
            for paragraph in doc.paragraphs:
                matches_count += paragraph.text.lower().count(query)
            
            # Ищем в таблицах
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        matches_count += cell.text.lower().count(query)
            
            return matches_count
        except Exception as e:
            logger.error(f"Ошибка при обработке DOCX {file_path}: {e}")
            return 0
    
    def search_in_xlsx_file(self, file_path: str, query: str) -> int:
        """Поиск в XLSX файле"""
        if not openpyxl:
            logger.error("openpyxl не установлен для обработки XLSX файлов")
            return 0
        
        try:
            wb = openpyxl.load_workbook(file_path, read_only=True)
            matches_count = 0
            
            for sheet in wb.worksheets:
                for row in sheet.iter_rows(values_only=True):
                    for cell_value in row:
                        if cell_value is not None:
                            cell_text = str(cell_value).lower()
                            matches_count += cell_text.count(query)
            
            wb.close()
            return matches_count
        except Exception as e:
            logger.error(f"Ошибка при обработке XLSX {file_path}: {e}")
            return 0
    
    def search_in_pptx_file(self, file_path: str, query: str) -> int:
        """Поиск в PPTX файле"""
        if not pptx:
            logger.error("python-pptx не установлен для обработки PPTX файлов")
            return 0
        
        try:
            prs = Presentation(file_path)
            matches_count = 0
            
            for slide in prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        matches_count += shape.text.lower().count(query)
                    
                    # Проверяем таблицы
                    if shape.has_table:
                        for row in shape.table.rows:
                            for cell in row.cells:
                                matches_count += cell.text.lower().count(query)
            
            return matches_count
        except Exception as e:
            logger.error(f"Ошибка при обработке PPTX {file_path}: {e}")
            return 0
    
    def display_results(self):
        """Отобразить результаты поиска в Treeview"""
        for item in self.results_tree.get_children():
            self.results_tree.delete(item)
        
        for result in self.search_results:
            self.results_tree.insert('', 'end', values=(result['path'], result['matches']))
    
    def open_selected_file(self, event):
        """Открыть выбранный файл в ассоциированной программе"""
        selected_item = self.results_tree.selection()
        if not selected_item:
            return
        
        item = self.results_tree.item(selected_item[0])
        file_path = item['values'][0]
        
        try:
            if sys.platform == "win32":
                os.startfile(file_path)
            else:
                # Для Unix-систем
                import subprocess
                subprocess.call(["xdg-open", file_path])
        except Exception as e:
            logger.error(f"Не удалось открыть файл {file_path}: {e}")
            messagebox.showerror("Ошибка", f"Не удалось открыть файл:\n{e}")
    
    def open_folder_of_selected_file(self):
        """Открыть папку, содержащую выбранный файл, в проводнике"""
        selected_item = self.results_tree.selection()
        if not selected_item:
            messagebox.showinfo("Информация", "Выберите файл из списка результатов")
            return
        
        item = self.results_tree.item(selected_item[0])
        file_path = item['values'][0]
        
        try:
            folder_path = os.path.dirname(file_path)
            
            if sys.platform == "win32":
                os.startfile(folder_path)
            else:
                # Для Unix-систем
                import subprocess
                subprocess.call(["xdg-open", folder_path])
        except Exception as e:
            logger.error(f"Не удалось открыть папку {folder_path}: {e}")
            messagebox.showerror("Ошибка", f"Не удалось открыть папку:\n{e}")


def main():
    root = tk.Tk()
    app = SMBTextSearchApp(root)
    
    # Запуск GUI
    root.mainloop()


if __name__ == "__main__":
    main()

"""
Инструкция по сборке в исполняемый файл с помощью PyInstaller:

1. Установите PyInstaller:
   pip install pyinstaller

2. Установите все зависимости:
   pip install python-docx openpyxl python-pptx pdfplumber chardet

3. Выполните команду для сборки:
   pyinstaller --onefile --windowed --name "SMBTextSearch" smb_text_search.py

4. Готовый .exe файл будет создан в папке dist/

Флаги:
--onefile: Создает один исполняемый файл
--windowed: Не открывает консольное окно (GUI приложение)
--name: Указывает имя исполняемого файла
"""