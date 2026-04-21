import customtkinter as ctk
from tkinter import filedialog
import os
import sys
import json
import pandas as pd
import numpy as np
from transliterate import translit
import psycopg2
from psycopg2 import OperationalError
from psycopg2 import sql
from psycopg2.extras import execute_values
from datetime import datetime

def bind_ctrl_keys(widget):
    widget.bind("<Control-KeyPress>", on_ctrl_key)


def on_ctrl_key(event):
    # На Win у Ctrl+V/C/A/X на русской раскладке  приходит управляющий символ
    # в event.char (например, \x16), поэтому ориентируемся на физическую клавишу.
    # VK-коды: A=65, C=67, V=86, X=88.
    if not (event.state & 0x4):  # Control mask
        return

    key = event.keycode
    w = event.widget

    if key == 86:  # V/М
        w.event_generate("<<Paste>>")
        return "break"
    if key == 67:  # C/С
        w.event_generate("<<Copy>>")
        return "break"
    if key == 88:  # X/Ч
        w.event_generate("<<Cut>>")
        return "break"
    if key == 65:  # A/Ф
        # <<SelectAll>> определён не для всех виджетов одинаково — делаем явно.
        try:
            w.select_range(0, "end")  # Entry-like
            w.icursor("end")
        except Exception:
            try:
                w.tag_add("sel", "1.0", "end-1c")  # Text-like
                w.mark_set("insert", "end-1c")
                w.see("insert")
            except Exception:
                pass
        return "break"

    return

def _install_clipboard_binds(root: ctk.CTk):
    # 1) EN: переопределяем штатные бинды классов, чтобы не было двойных срабатываний.
    # add=False заменяет существующий бинд (важно для предотвращения двойной вставки).
    def _entry_select_all(e):
        try:
            e.widget.select_range(0, "end")
            e.widget.icursor("end")
        except Exception:
            pass
        return "break"

    def _text_select_all(e):
        try:
            e.widget.tag_add("sel", "1.0", "end-1c")
            e.widget.mark_set("insert", "end-1c")
            e.widget.see("insert")
        except Exception:
            pass
        return "break"

    for cls in ("Entry",):
        root.bind_class(cls, "<Control-v>", lambda e: (e.widget.event_generate("<<Paste>>"), "break")[1], add=False)
        root.bind_class(cls, "<Control-c>", lambda e: (e.widget.event_generate("<<Copy>>"), "break")[1], add=False)
        root.bind_class(cls, "<Control-x>", lambda e: (e.widget.event_generate("<<Cut>>"), "break")[1], add=False)
        root.bind_class(cls, "<Control-a>", _entry_select_all, add=False)
        # 2) RU/любая раскладка: fallback по физической клавише
        root.bind_class(cls, "<Control-KeyPress>", on_ctrl_key, add=True)

    for cls in ("Text",):
        root.bind_class(cls, "<Control-v>", lambda e: (e.widget.event_generate("<<Paste>>"), "break")[1], add=False)
        root.bind_class(cls, "<Control-c>", lambda e: (e.widget.event_generate("<<Copy>>"), "break")[1], add=False)
        root.bind_class(cls, "<Control-x>", lambda e: (e.widget.event_generate("<<Cut>>"), "break")[1], add=False)
        root.bind_class(cls, "<Control-a>", _text_select_all, add=False)
        root.bind_class(cls, "<Control-KeyPress>", on_ctrl_key, add=True)


# Настройка темы
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("dark-blue")

class App(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.settings_file = "app_settings.json"

        self.title("Экселятор v.0.1")
        self.geometry("600x900")

        # --- Секция файла ---
        self.file_frame = ctk.CTkFrame(self)
        self.file_frame.pack(pady=10, padx=20, fill="x")

        self.label_file = ctk.CTkLabel(self.file_frame, text="Настройки файла", font=("Arial", 16, "bold"))
        self.label_file.pack(pady=5)

        self.entry_path = ctk.CTkEntry(self.file_frame, placeholder_text="Путь к файлу .xlsx")
        self.entry_path.pack(pady=5, padx=10, fill="x")

        # Создаем контейнер для кнопок в одну линию
        self.buttons_file_frame = ctk.CTkFrame(self.file_frame, fg_color="transparent")
        self.buttons_file_frame.pack(pady=10)

        # Кнопка выбора файла
        self.btn_browse = ctk.CTkButton(
            self.buttons_file_frame,
            text="Выбрать файл",
            width=150,
            command=self.browse_file
        )
        self.btn_browse.pack(side="left", padx=5)

        # Кнопка инструкции рядом
        self.btn_help = ctk.CTkButton(
            self.buttons_file_frame,
            text="Инструкция",
            width=100,
            fg_color="gray",
            hover_color="#555555",
            command=self.open_instructions
        )
        self.btn_help.pack(side="left", padx=5)

        self.entry_column = ctk.CTkEntry(self.file_frame, placeholder_text="Ключевое название первой колонки")
        self.entry_column.pack(pady=(5, 10), padx=10, fill="x")

        # --- Кнопка запуска ---
        self.btn_run = ctk.CTkButton(self, text="Подготовить данные", fg_color="green", hover_color="darkgreen",
                                     command=self.start_process)
        self.btn_run.pack(pady=15)

        # --- Лог событий ---
        self.log_text = ctk.CTkTextbox(self, height=250)
        self.log_text.pack(pady=10, padx=20, fill="both")

        # --- Секция БД ---
        self.db_frame = ctk.CTkFrame(self)
        self.db_frame.pack(pady=10, padx=20, fill="x")

        self.label_db = ctk.CTkLabel(self.db_frame, text="Подключение к БД", font=("Arial", 16, "bold"))
        self.label_db.pack(pady=5)

        self.entry_host = ctk.CTkEntry(self.db_frame, placeholder_text="Хост (localhost или ХХХ.ХХХ.ХХХ.ХХХ)")
        self.entry_host.pack(pady=5, padx=10, fill="x")

        self.entry_port = ctk.CTkEntry(self.db_frame, placeholder_text="Порт (5432 или другой)")
        self.entry_port.pack(pady=5, padx=10, fill="x")

        self.entry_db_name = ctk.CTkEntry(self.db_frame, placeholder_text="Имя базы данных")
        self.entry_db_name.pack(pady=5, padx=10, fill="x")

        self.entry_user = ctk.CTkEntry(self.db_frame, placeholder_text="Пользователь")
        self.entry_user.pack(pady=5, padx=10, fill="x")

        self.entry_password = ctk.CTkEntry(self.db_frame, placeholder_text="Пароль", show="*")
        self.entry_password.pack(pady=5, padx=10, fill="x")

        self.entry_table_name = ctk.CTkEntry(self.db_frame, placeholder_text="Имя таблицы")
        self.entry_table_name.pack(pady=(5, 10), padx=10, fill="x")

        # Ряд сервисных кнопок под полем имени таблицы
        self.btn_frame = ctk.CTkFrame(self.db_frame, fg_color="transparent")
        self.btn_frame.pack(pady=(5, 8), fill="x")

        self.check_conn_btn = ctk.CTkButton(
            self.btn_frame,
            text="Проверить соединение",
            command=self.check_db_connection,
            fg_color="gray"  
        )
        self.check_conn_btn.pack(side="left", padx=10, expand=True)

        self.save_settings_btn = ctk.CTkButton(
            self.btn_frame,
            text="Сохранить настройки",
            command=self.save_settings,
            fg_color="gray"
        )
        self.save_settings_btn.pack(side="left", padx=10, expand=True)

        self.load_settings_btn = ctk.CTkButton(
            self.btn_frame,
            text="Загрузить настройки",
            command=self.load_settings,
            fg_color="gray"
        )
        self.load_settings_btn.pack(side="left", padx=10, expand=True)

        # Отдельная кнопка запуска загрузки по центру
        self.start_btn = ctk.CTkButton(
            self.db_frame,
            text="Запустить загрузку",
            command=self.start_upload,
            fg_color="#c62828",
            hover_color="#8e1d1d",
            width=220
        )
        self.start_btn.pack(pady=(4, 10))


    # добавить сообщение в окне сообщений
    def log(self, message):
        self.log_text.insert("end", f"{message}\n")
        self.log_text.see("end")

    # собрать все данные из полей ввода
    def _collect_settings(self):
        return {
            "file_path": self.entry_path.get().strip(),
            "keyword": self.entry_column.get().strip(),
            "host": self.entry_host.get().strip(),
            "port": self.entry_port.get().strip(),
            "database": self.entry_db_name.get().strip(),
            "user": self.entry_user.get().strip(),
            "password": self.entry_password.get(),
            "table_name": self.entry_table_name.get().strip(),
        }

    # сохранить настройки
    def save_settings(self):
        try:
            data = self._collect_settings()
            with open(self.settings_file, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            self.log(f"✅ Настройки сохранены в '{self.settings_file}'.")
        except Exception as e:
            self.log(f"❌ Ошибка сохранения настроек: {str(e)}")

    # загрузить настройки
    def load_settings(self):
        if not os.path.exists(self.settings_file):
            self.log(f"⚠️ Файл настроек '{self.settings_file}' не найден.")
            return

        try:
            with open(self.settings_file, "r", encoding="utf-8") as f:
                data = json.load(f)

            self.entry_path.delete(0, "end")
            self.entry_path.insert(0, data.get("file_path", ""))

            self.entry_column.delete(0, "end")
            self.entry_column.insert(0, data.get("keyword", ""))

            self.entry_host.delete(0, "end")
            self.entry_host.insert(0, data.get("host", ""))

            self.entry_port.delete(0, "end")
            self.entry_port.insert(0, data.get("port", ""))

            self.entry_db_name.delete(0, "end")
            self.entry_db_name.insert(0, data.get("database", ""))

            self.entry_user.delete(0, "end")
            self.entry_user.insert(0, data.get("user", ""))

            self.entry_password.delete(0, "end")
            self.entry_password.insert(0, data.get("password", ""))

            self.entry_table_name.delete(0, "end")
            self.entry_table_name.insert(0, data.get("table_name", ""))

            self.log(f"✅ Настройки загружены из '{self.settings_file}'.")
        except Exception as e:
            self.log(f"❌ Ошибка загрузки настроек: {str(e)}")

    # выбрать файл данных
    def browse_file(self):
        filename = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if filename:
            self.entry_path.delete(0, 'end')
            self.entry_path.insert(0, filename)

    # основная обработка файла и создание датафрейма
    def process_excel(self, file_path, keyword):
        try:
            # Читаем файл целиком без заголовков
            df = pd.read_excel(file_path, header=None)

            # Ищем координаты ключевого слова (якоря)
            # Сравниваем всё как строки, чтобы избежать ошибок с типами данных
            mask = df.astype(str) == str(keyword)

            if not mask.values.any():
                self.log(f"❌ Ключевое слово '{keyword}' не найдено в файле.")
                return None, 0

            # Находим индекс первой строки, где встретилось слово
            row_indices, col_indices = np.where(mask)
            target_row_idx = row_indices[0]

            # Удаляем всё, что выше ключевой строки 
            df = df.iloc[target_row_idx:].reset_index(drop=True)

            # Текущая строка 0 теперь наш будущий заголовок
            header_row = df.iloc[0]

            # Удаляем колонки, где в строке заголовка пусто (NaN) ---
            df = df.loc[:, header_row.notna()]
            # Обновляем header_row после удаления пустых колонок
            header_row = df.iloc[0]

            # Обработка заголовков 
            new_headers = []
            for val in header_row:
                text = str(val).strip()

                # Удаляем "ь" и "Ь"
                text = text.replace('ь', '').replace('Ь', '')

                # Транслитерация на английский
                text = translit(text, 'ru', reversed=True)

                # Заменяем пробелы и спецсимволы на "_" для БД
                text = "_".join(text.split())  # пробельные символы -> _
                text = "".join(ch for ch in text if ch.isascii() and (ch.isalnum() or ch == "_"))
                new_headers.append(text.lower())  # приводим к нижнему регистру для удобства в SQL

            # Назначаем новые заголовки
            df.columns = new_headers

            # Удаляем саму строку заголовков из данных
            df = df.drop(index=0).reset_index(drop=True)

            # Вывод в интерфейс 
            self.log("—" * 20)
            self.log(f"✅ Заголовки: {', '.join(df.columns.tolist())}")
            self.log("—" * 20)
            self.log("Первые 3 строки данных:")

            # Выводим красиво первые 3 строки
            preview = df.head(3).to_string(index=False)
            self.log(preview)
            self.log("—" * 20)

            self.log("📋 Определение типов данных для БД:")
            db_types = {}

            # Берем первую строку с данными для анализа (если она есть)
            if not df.empty:
                first_data_row = df.iloc[0]

                for col in df.columns:
                    val = first_data_row[col]

                    # Логика определения типа
                    if pd.api.types.is_integer_dtype(df[col]):
                        col_type = "INTEGER"
                    elif pd.api.types.is_float_dtype(df[col]):
                        col_type = "NUMERIC"
                    elif pd.api.types.is_datetime64_any_dtype(df[col]):
                        col_type = "TIMESTAMP"
                    else:
                        # Если это строка, проверяем, не число ли это в строковом виде
                        val_str = str(val).strip().replace(',', '.')
                        if val_str.replace('.', '', 1).isdigit():
                            col_type = "NUMERIC"
                        else:
                            col_type = "TEXT"

                    db_types[col] = col_type
                    self.log(f"   - {col}: {col_type}")
            else:
                self.log("⚠️ Данные отсутствуют, типы не определены.")

            self.log("—" * 20)

            # Сохраняем типы в атрибут класса, чтобы использовать при загрузке в БД
            self.db_types = db_types

            return df, len(df)

        except Exception as e:
            self.log(f"❌ Ошибка при обработке: {str(e)}")
            return None, 0

    # запуск обработки файла данных
    def start_process(self):
        self.log_text.delete("0.0", "end")
        file_path = self.entry_path.get()
        keyword = self.entry_column.get()

        if not file_path or not keyword:
            self.log("⚠️ Заполните путь к файлу и ключевое слово!")
            return

        self.log(f"⏳ Читаю файл: {file_path}...")

        df, count = self.process_excel(file_path, keyword)

        if df is not None:
            self.log(f"✅ Всего обработано строк данных: {count}")
            if count == 0:
                self.log("❌ Загрузка отменена: ключевое слово не найдено.")
            else:
                self.log("🚀 Готов к подключению к БД...")

    # открыть инструкцию
    def open_instructions(self):
        if not hasattr(self, "inst_window") or not self.inst_window.winfo_exists():
            self.inst_window = InstructionWindow(self)
        else:
            self.inst_window.focus()  # Если открыто, просто переводим фокус

    #  проверить соединение с БД
    def check_db_connection(self):
        # Собираем данные из полей ввода
        # Убедитесь, что имена переменных совпадают с вашими (например, self.db_host)
        db_params = {
            "host": self.entry_host.get(),
            "database": self.entry_db_name.get(),
            "user": self.entry_user.get(),
            "password": self.entry_password.get(),
            "port": self.entry_port.get() or "5432",
            "connect_timeout": 5
        }

        timestamp = datetime.now().strftime('%H:%M:%S')
        self.log_text.insert("end", f"[{timestamp}] Проверка соединения с PostgreSQL...\n")

        try:
            conn = psycopg2.connect(**db_params)
            conn.close()
            self.log_text.insert("end", "[УСПЕХ] Соединение установлено!\n")
        except OperationalError as e:
            self.log_text.insert("end", f"[ОШИБКА] {str(e)}\n")
        except Exception as e:
            self.log_text.insert("end", f"[КРИТИЧЕСКАЯ ОШИБКА] {str(e)}\n")

        self.log_text.see("end")

    # получить данные из полей ввода подключения к БД
    def _get_db_params(self):
        return {
            "host": self.entry_host.get().strip(),
            "database": self.entry_db_name.get().strip(),
            "user": self.entry_user.get().strip(),
            "password": self.entry_password.get(),
            "port": (self.entry_port.get().strip() or "5432"),
            "connect_timeout": 5
        }

    # загрузка данных в БД
    def start_upload(self):
        file_path = self.entry_path.get().strip()
        keyword = self.entry_column.get().strip()
        table_name = self.entry_table_name.get().strip()

        if not file_path or not keyword:
            self.log("⚠️ Сначала укажите файл и ключевое слово.")
            return

        if not table_name:
            self.log("⚠️ Укажите имя таблицы для загрузки.")
            return

        db_params = self._get_db_params()
        missing_params = [k for k in ("host", "database", "user") if not db_params[k]]
        if missing_params:
            self.log(f"⚠️ Заполните параметры БД: {', '.join(missing_params)}")
            return

        self.log("⏳ Подготавливаю данные для загрузки...")
        df, count = self.process_excel(file_path, keyword)
        if df is None:
            self.log("❌ Загрузка прервана из-за ошибки обработки файла.")
            return

        db_types = getattr(self, "db_types", {}) or {}
        for col in df.columns:
            if col not in db_types:
                db_types[col] = "TEXT"

        if not db_types:
            self.log("⚠️ Не удалось определить структуру таблицы.")
            return

        column_defs = sql.SQL(", ").join(
            sql.SQL("{} {}").format(sql.Identifier(col), sql.SQL(db_types[col]))
            for col in db_types
        )
        insert_columns = sql.SQL(", ").join(sql.Identifier(col) for col in db_types)

        rows = []
        if not df.empty:
            upload_df = df[list(db_types.keys())].where(pd.notna(df[list(db_types.keys())]), None)
            rows = [tuple(row) for row in upload_df.itertuples(index=False, name=None)]

        try:
            with psycopg2.connect(**db_params) as conn:
                with conn.cursor() as cursor:
                    self.log(f"🧹 Обновляю таблицу '{table_name}' (старые данные будут удалены)...")
                    cursor.execute(
                        sql.SQL("DROP TABLE IF EXISTS {}").format(sql.Identifier(table_name))
                    )
                    cursor.execute(
                        sql.SQL("CREATE TABLE {} ({})").format(
                            sql.Identifier(table_name),
                            column_defs
                        )
                    )

                    if rows:
                        insert_query = sql.SQL("INSERT INTO {} ({}) VALUES %s").format(
                            sql.Identifier(table_name),
                            insert_columns
                        )
                        execute_values(cursor, insert_query.as_string(conn), rows, page_size=1000)

            self.log(f"✅ Загрузка завершена: {count} строк записано в таблицу '{table_name}'.")
        except OperationalError as e:
            self.log(f"❌ Ошибка подключения к БД: {str(e)}")
        except Exception as e:
            self.log(f"❌ Ошибка загрузки в БД: {str(e)}")

# класс окна инструкций
class InstructionWindow(ctk.CTkToplevel):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.title("Инструкция")
        self.geometry("450x300")

        # Делаем окно поверх всех (опционально)
        self.attributes("-topmost", True)

        # Переопределяем стандартную иконку CustomTkinter для этого окна.
        # Если есть question.ico, используем его; иначе берём общую иконку приложения.
        question_icon_path = resource_path("question.ico")
        default_icon_path = resource_path("icon-25.ico")
        icon_path = question_icon_path if os.path.exists(question_icon_path) else default_icon_path
        if os.path.exists(icon_path):
            self.after(250, lambda p=icon_path: self.iconbitmap(p))

        self.label = ctk.CTkLabel(self, text="Инструкция пользователя", font=("Arial", 16, "bold"))
        self.label.pack(pady=10)

        self.text = ctk.CTkTextbox(self, width=400, height=200)
        self.text.pack(pady=10, padx=10)

        # Текст инструкции
        instructions = (
            "Программа обрабатывает только 1 лист файла.\n"
            "1. Выберите файл .xlsx через кнопку 'Выбрать файл'.\n"
            "2. Введите слово для поиска (якорь данных - левая верхняя ячейка в вашей будущей таблице).\n"
            "3. Введите реквизиты Postgres и имя таблицы. Внимание! Данные в таблице будут перезаписаны!\n"
            "4. Нажмите 'Запустить загрузку'.\n"
            "5. Чтобы сохранить введенные данные, нажмите 'Сохранить настройки'. Чтобы загрузить последние сохраненные настройки, нажмите 'Загрузить настройки'."
        )
        self.text.insert("0.0", instructions)
        self.text.configure(state="disabled")  # Только для чтения

# корректный поиск файлов ресурсов для отдельного хранения иконок
def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


if __name__ == "__main__":
    app = App()

    _install_clipboard_binds(app)

    # Безопасная загрузка иконки
    icon_path = resource_path("icon-25.ico")
    if os.path.exists(icon_path):
        app.iconbitmap(icon_path)

    app.mainloop()
