import tkinter as tk
from tkinter import ttk, messagebox
import mysql.connector
import csv
from tkinter import filedialog
import openpyxl
from tabulate import tabulate

# Подключение к базе данных
def connect_db():
    return mysql.connector.connect(
        host="localhost",
        user="root",
        password="root",
        database="учебныекурсы",
        charset="utf8"
    )

def add_record():
    table = table_choice.get()
    if not table:
        messagebox.showerror("Ошибка", "Выберите таблицу для добавления записи!")
        return

    # Открываем новое окно для добавления записи
    add_window = tk.Toplevel(root)
    add_window.title(f"Добавление записи в {table}")
    add_window.geometry("400x400")

    # Получаем информацию о столбцах таблицы
    try:
        conn = connect_db()
        cursor = conn.cursor()
        cursor.execute(f"DESCRIBE {table}")
        columns = cursor.fetchall()
        conn.close()
    except Exception as e:
        messagebox.showerror("Ошибка", f"Ошибка подключения к базе данных: {e}")
        return

    # Создаём поля ввода для каждого столбца, кроме первичных ключей
    entries = {}
    row = 0
    for column in columns:
        col_name = column[0]
        is_primary = column[3] == "PRI"  # Проверяем, является ли столбец первичным ключом
        if is_primary:
            continue  # Пропускаем поля для ввода первичных ключей
        tk.Label(add_window, text=col_name).grid(row=row, column=0, pady=5)
        entry = tk.Entry(add_window, width=30)
        entry.grid(row=row, column=1, pady=5)
        entries[col_name] = entry
        row += 1
        
    # Сохранение записи
    def save_record():
        try:
            conn = connect_db()
            cursor = conn.cursor()
            # Формируем значения для вставки только для непустых полей
            columns_to_insert = ", ".join(entries.keys())
            values = [entries[col].get() for col in entries]
            placeholders = ", ".join(["%s"] * len(values))
            query = f"INSERT INTO {table} ({columns_to_insert}) VALUES ({placeholders})"
            cursor.execute(query, values)
            conn.commit()
            conn.close()
            messagebox.showinfo("Успех", f"Запись успешно добавлена в таблицу {table}.")
            add_window.destroy()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка добавления записи: {e}")

    tk.Button(add_window, text="Сохранить", command=save_record).grid(row=row, column=0, columnspan=2, pady=10)

# Сопоставление таблиц и их идентификаторов
table_id_mapping = {
    "студент": "номер студента",
    "запись": "номер записи",
    "направление": "номер направления",
    "преподаватель": "номер преподавателя",
    "учебныематериалы": "номер материала",
    "задание": "номер задания"
}

def update_record():
    table = table_choice.get()
    if not table:
        messagebox.showerror("Ошибка", "Выберите таблицу для изменения записи!")
        return

    # Получаем идентификатор для выбранной таблицы
    id_column = table_id_mapping.get(table)
    if not id_column:
        messagebox.showerror("Ошибка", "Не удалось найти идентификатор для выбранной таблицы!")
        return

    # Открываем новое окно для изменения записи
    update_window = tk.Toplevel(root)
    update_window.title(f"Изменение записи в {table}")
    update_window.geometry("400x400")

    # Получаем информацию о столбцах таблицы
    try:
        conn = connect_db()
        cursor = conn.cursor()
        cursor.execute(f"DESCRIBE {table}")
        columns = cursor.fetchall()
        conn.close()
    except Exception as e:
        messagebox.showerror("Ошибка", f"Ошибка подключения к базе данных: {e}")
        return

    # Поле для ввода ID записи, которую нужно изменить
    tk.Label(update_window, text=f"Введите {id_column}:").grid(row=0, column=0, pady=5)
    record_id_entry = tk.Entry(update_window, width=30)
    record_id_entry.grid(row=0, column=1, pady=5)

    # Кнопка для загрузки данных записи
    tk.Label(update_window, text="Заполните поля для изменения записи:").grid(row=1, column=0, columnspan=2, pady=5)
    entries = {}
    row = 2
    for column in columns:
        col_name = column[0]
        is_primary = column[3] == "PRI"
        if is_primary:
            continue  # Пропускаем поля для ввода первичных ключей
        tk.Label(update_window, text=col_name).grid(row=row, column=0, pady=5)
        entry = tk.Entry(update_window, width=30)
        entry.grid(row=row, column=1, pady=5)
        entries[col_name] = entry
        row += 1

    def load_record():
        record_id = record_id_entry.get()
        if not record_id:
            messagebox.showerror("Ошибка", f"Введите {id_column} для поиска записи!")
            return
        try:
            conn = connect_db()
            cursor = conn.cursor(dictionary=True)
            query = f"SELECT * FROM {table} WHERE id_преподавателя = %s"
            cursor.execute(query, (record_id,))
            record = cursor.fetchone()
            conn.close()

            if record:
                # Заполняем поля текущими значениями записи
                for col_name, entry in entries.items():
                    entry.delete(0, tk.END)
                    entry.insert(0, str(record[col_name]))
            else:
                messagebox.showerror("Ошибка", f"Запись с {id_column} {record_id} не найдена.")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка загрузки записи: {e}")

    tk.Button(update_window, text="Загрузить запись", command=load_record).grid(row=0, column=2, padx=5)

    # Сохранение изменений
    def save_changes():
        try:
            conn = connect_db()
            cursor = conn.cursor()
            record_id = record_id_entry.get()
            updates = {col: entries[col].get() for col in entries if entries[col].get()}
            if not record_id or not updates:
                messagebox.showerror("Ошибка", f"{id_column} и хотя бы одно поле для обновления должны быть заполнены!")
                return
            set_clause = ", ".join([f"{col} = %s" for col in updates])
            values = list(updates.values())
            query = f"UPDATE {table} SET {set_clause} WHERE {id_column} = %s"
            cursor.execute(query, values + [record_id])
            conn.commit()
            conn.close()
            if cursor.rowcount > 0:
                messagebox.showinfo("Успех", f"Запись с {id_column} {record_id} успешно обновлена.")
            else:
                messagebox.showerror("Ошибка", f"Запись с {id_column} {record_id} не найдена.")
            update_window.destroy()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка обновления записи: {e}")

    tk.Button(update_window, text="Сохранить изменения", command=save_changes).grid(row=row, column=0, columnspan=2, pady=10)

def delete_record():
    table = table_choice.get()
    if not table:
        messagebox.showerror("Ошибка", "Выберите таблицу для удаления записи!")
        return

    # Получаем идентификатор для выбранной таблицы
    id_column = table_id_mapping.get(table)
    if not id_column:
        messagebox.showerror("Ошибка", "Не удалось найти идентификатор для выбранной таблицы!")
        return

    # Открываем новое окно для удаления записи
    delete_window = tk.Toplevel(root)
    delete_window.title(f"Удаление записи из {table}")
    delete_window.geometry("400x150")

    tk.Label(delete_window, text=f"Введите {id_column} для удаления:").pack(pady=10)
    record_id_entry = tk.Entry(delete_window, width=30)
    record_id_entry.pack(pady=10)

    def confirm_delete():
        record_id = record_id_entry.get()
        if not record_id:
            messagebox.showerror("Ошибка", f"Введите {id_column} для удаления записи!")
            return

        try:
            conn = connect_db()
            cursor = conn.cursor()
            query = f"DELETE FROM {table} WHERE {id_column} = %s"
            cursor.execute(query, (record_id,))
            conn.commit()
            conn.close()

            if cursor.rowcount > 0:
                messagebox.showinfo("Успех", f"Запись с {id_column} {record_id} успешно удалена.")
            else:
                messagebox.showerror("Ошибка", f"Запись с {id_column} {record_id} не найдена.")
            delete_window.destroy()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка удаления записи: {e}")

    tk.Button(delete_window, text="Удалить", command=confirm_delete).pack(pady=10)


def search_record():
    table = table_choice.get()
    if not table:
        messagebox.showerror("Ошибка", "Выберите таблицу для поиска записи!")
        return

    # Получаем информацию о столбцах таблицы
    try:
        conn = connect_db()
        cursor = conn.cursor()
        cursor.execute(f"DESCRIBE {table}")
        columns = cursor.fetchall()
        conn.close()
    except Exception as e:
        messagebox.showerror("Ошибка", f"Ошибка подключения к базе данных: {e}")
        return

    # Открываем новое окно для поиска
    search_window = tk.Toplevel(root)
    search_window.title(f"Поиск записей в {table}")
    search_window.geometry("600x400")

    tk.Label(search_window, text="Введите критерии поиска (оставьте поле пустым, чтобы игнорировать критерий):").grid(row=0, column=0, columnspan=2, pady=5)

    entries = {}
    for idx, column in enumerate(columns):
        col_name = column[0]
        tk.Label(search_window, text=col_name).grid(row=idx + 1, column=0, pady=5, padx=10)
        entry = tk.Entry(search_window, width=30)
        entry.grid(row=idx + 1, column=1, pady=5, padx=10)
        entries[col_name] = entry

    def perform_search():
        criteria = {col: entry.get() for col, entry in entries.items() if entry.get().strip()}
        if not criteria:
            messagebox.showerror("Ошибка", "Введите хотя бы один критерий для поиска!")
            return

        where_clause = " AND ".join([f"{col} LIKE %s" for col in criteria])
        values = [f"%{val}%" for val in criteria.values()]
        query = f"SELECT * FROM {table} WHERE {where_clause}"

        try:
            conn = connect_db()
            cursor = conn.cursor(dictionary=True)
            cursor.execute(query, values)
            results = cursor.fetchall()
            conn.close()

            if not results:
                messagebox.showinfo("Результаты поиска", "Записи, соответствующие критериям, не найдены.")
                return

            # Открываем окно для отображения результатов
            results_window = tk.Toplevel(search_window)
            results_window.title(f"Результаты поиска в {table}")
            results_window.geometry("800x600")

            # Отображаем данные в Treeview
            tree = ttk.Treeview(results_window, columns=list(results[0].keys()), show="headings")
            for col in results[0].keys():
                tree.heading(col, text=col)
                tree.column(col, width=100)
            tree.grid(row=0, column=0, sticky="nsew")

            for row in results:
                tree.insert("", tk.END, values=list(row.values()))

        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка выполнения поиска: {e}")

    tk.Button(search_window, text="Найти", command=perform_search).grid(row=len(columns) + 1, column=0, columnspan=2, pady=10)


def analyze_data():
    # Открываем новое окно для анализа данных
    analysis_window = tk.Toplevel(root)
    analysis_window.title("Анализ данных")
    analysis_window.geometry("800x600")

    tk.Label(analysis_window, text="Выберите запрос для выполнения:").pack(pady=5)

    queries = {
        "Курсы с максимальным количеством записанных студентов":"""SELECT 
    курсы.название AS Курс,
    направление.название AS Направление,
    CONCAT(преподаватель.Имя, ' ', преподаватель.Фамилия) AS Преподаватель,
    COUNT(запись.id_записи) AS Количество_студентов
FROM 
    курсы
LEFT JOIN 
    запись ON курсы.id_курса = запись.id_курса
LEFT JOIN 
    направление ON курсы.id_направления = направление.id_направления
LEFT JOIN 
    преподаватель ON курсы.id_преподавателя = преподаватель.id_преподавателя
GROUP BY 
    курсы.id_курса
ORDER BY 
    Количество_студентов DESC;""",
    
"Статус студентов":"""SELECT 
    CONCAT(студент.Имя, ' ', студент.Фамилия) AS Студент,
    студент.email AS Email,
    курсы.название AS Курс,
    направление.название AS Направление,
    запись.статус AS Статус_обучения
FROM 
    студент
INNER JOIN 
    запись ON студент.id_студента = запись.id_студента
INNER JOIN 
    курсы ON запись.id_курса = курсы.id_курса
INNER JOIN 
    направление ON курсы.id_направления = направление.id_направления
WHERE 
    запись.статус IS NOT NULL
ORDER BY 
    Студент, Курс;
""",
"Кто твой преподаватель":"""SELECT 
    CONCAT(студент.Имя, ' ', студент.Фамилия) AS Студент,
    студент.email AS Email,
    курсы.название AS Курс,
    CONCAT(преподаватель.Имя, ' ', преподаватель.Фамилия) AS Преподаватель,
    преподаватель.email AS Email_преподавателя,
    направление.название AS Направление
FROM 
    студент
INNER JOIN 
    запись ON студент.id_студента = запись.id_студента
INNER JOIN 
    курсы ON запись.id_курса = курсы.id_курса
INNER JOIN 
    направление ON курсы.id_направления = направление.id_направления
INNER JOIN 
    преподаватель ON курсы.id_преподавателя = преподаватель.id_преподавателя
ORDER BY 
    Студент, Курс;
"""

    }

    query_choice = ttk.Combobox(analysis_window, values=list(queries.keys()), state="readonly", width=50)
    query_choice.pack(pady=10)

    def execute_query():
        selected_query = query_choice.get()
        if not selected_query:
            messagebox.showerror("Ошибка", "Выберите запрос для выполнения!")
            return

        query = queries[selected_query]

        try:
            conn = connect_db()
            cursor = conn.cursor(dictionary=True)
            cursor.execute(query)
            results = cursor.fetchall()
            conn.close()

            if not results:
                messagebox.showinfo("Результат", "Нет данных для отображения.")
                return

            # Открываем окно для отображения результатов
            results_window = tk.Toplevel(analysis_window)
            results_window.title(f"Результаты: {selected_query}")
            results_window.geometry("800x400")

            # Отображаем данные в Treeview
            tree = ttk.Treeview(results_window, columns=list(results[0].keys()), show="headings")
            for col in results[0].keys():
                tree.heading(col, text=col)
                tree.column(col, width=150)
            tree.pack(fill=tk.BOTH, expand=True)

            for row in results:
                tree.insert("", tk.END, values=list(row.values()))

        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка выполнения запроса: {e}")

    tk.Button(analysis_window, text="Выполнить", command=execute_query).pack(pady=10)

def download_report():
    # Открываем окно выбора отчета
    report_window = tk.Toplevel(root)
    report_window.title("Скачать отчет")
    report_window.geometry("400x300")
    
    tk.Label(report_window, text="Выберите отчет для скачивания:").pack(pady=10)
    
    report_choices = [
        "Отчет о записи на курсы",
        "Отчет о списке студентов на курсе",
        "Отчет о результатах обучения на курсе",
        "Преподаватели и их курсы",
        "Тест с подзапросом"
    ]
    report_choice = ttk.Combobox(report_window, values=report_choices, state="readonly", width=50)
    report_choice.pack(pady=10)
    
    tk.Label(report_window, text="Выберите формат файла:").pack(pady=10)
    format_choice = ttk.Combobox(report_window, values=["Excel", "TXT"], state="readonly", width=20)
    format_choice.pack(pady=10)

    def generate_report():
        selected_report = report_choice.get()
        selected_format = format_choice.get()
        
        if not selected_report or not selected_format:
            messagebox.showerror("Ошибка", "Выберите отчет и формат файла!")
            return
        
        # Определяем SQL-запрос для выбранного отчета
        queries = {
            "Отчет о записи на курсы": """
                SELECT 
                    курсы.название AS Курс,
                    направление.название AS Направление,
                    CONCAT(преподаватель.Имя, ' ', преподаватель.Фамилия) AS Преподаватель,
                    COUNT(запись.id_записи) AS Количество_студентов
                FROM 
                    курсы
                LEFT JOIN 
                    запись ON курсы.id_курса = запись.id_курса
                LEFT JOIN 
                    направление ON курсы.id_направления = направление.id_направления
                LEFT JOIN 
                    преподаватель ON курсы.id_преподавателя = преподаватель.id_преподавателя
                GROUP BY 
                    курсы.id_курса
                ORDER BY 
                    Количество_студентов DESC;
            """,
            "Отчет о списке студентов на курсе": """
                SELECT 
                    курсы.название AS Курс,
                    CONCAT(студент.Имя, ' ', студент.Фамилия) AS Студент,
                    студент.email AS Email
                FROM 
                    запись
                INNER JOIN 
                    курсы ON запись.id_курса = курсы.id_курса
                INNER JOIN 
                    студент ON запись.id_студента = студент.id_студента
                ORDER BY 
                    Курс, Студент;
            """,
            "Отчет о результатах обучения на курсе": """
                SELECT 
                    курсы.название AS Курс,
                    CONCAT(студент.Имя, ' ', студент.Фамилия) AS Студент,
                    студент.email AS Email,
                    запись.статус AS Статус_обучения
                FROM 
                    запись
                INNER JOIN 
                    курсы ON запись.id_курса = курсы.id_курса
                INNER JOIN 
                    студент ON запись.id_студента = студент.id_студента
                WHERE 
                    запись.статус IS NOT NULL
                ORDER BY 
                    Курс, Студент;
            """,
            "Преподаватели и их курсы": """
                SELECT 
                    CONCAT(преподаватель.Имя, ' ', преподаватель.Фамилия) AS Преподаватель,
                    преподаватель.email AS Email,
                    курсы.название AS Курс,
                    направление.название AS Направление
                FROM 
                    курсы
                INNER JOIN 
                    преподаватель ON курсы.id_преподавателя = преподаватель.id_преподавателя
                INNER JOIN 
                    направление ON курсы.id_направления = направление.id_направления
                ORDER BY 
                    Преподаватель, Курс;
            """,
            "Тест с подзапросом": """
                SELECT 
                    студент.id_студента AS ID_Студента,
                    CONCAT(студент.Имя, ' ', студент.Фамилия) AS ФИО_Студента,
                    студент.email AS Email_Студента,
                    курсы.название AS Курс,
                    (SELECT CONCAT(преподаватель.Имя, ' ', преподаватель.Фамилия)
                    FROM преподаватель
                    WHERE преподаватель.id_преподавателя = курсы.id_преподавателя) AS Преподаватель,
                    (SELECT направление.название
                    FROM направление
                    WHERE направление.id_направления = курсы.id_направления) AS Направление
                FROM 
                    студент
                INNER JOIN 
                    запись ON студент.id_студента = запись.id_студента
                INNER JOIN 
                    курсы ON запись.id_курса = курсы.id_курса
                ORDER BY 
                    студент.id_студента, курсы.id_курса;
            """
        }

        query = queries.get(selected_report)
        if not query:
            messagebox.showerror("Ошибка", "Не найден SQL-запрос для выбранного отчета!")
            return
        
        try:
            conn = connect_db()
            cursor = conn.cursor(dictionary=True)
            cursor.execute(query)
            results = cursor.fetchall()
            conn.close()

            if not results:
                messagebox.showinfo("Результат", "Нет данных для выбранного отчета.")
                return

            # Сохраняем в выбранный формат
            file_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx" if selected_format == "Excel" else ".txt",
                filetypes=[("Excel files", "*.xlsx"), ("Text files", "*.txt")],
                title="Сохранить отчет"
            )
            if not file_path:
                return

            if selected_format == "Excel":
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.append(results[0].keys())  # Заголовки
                for row in results:
                    ws.append(row.values())  # Данные
                wb.save(file_path)
                messagebox.showinfo("Успех", f"Отчет успешно сохранен в формате Excel: {file_path}")
            if selected_format == "TXT":
                with open(file_path, mode="w", encoding="utf-8") as file:
                    # Используем tabulate для форматирования
                    headers = results[0].keys()  # Заголовки
                    rows = [row.values() for row in results]  # Данные
                    table = tabulate(rows, headers=headers, tablefmt="grid")  # Формат таблицы
                    file.write(table)
                messagebox.showinfo("Успех", f"Отчет успешно сохранен в формате TXT: {file_path}")
        
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка создания отчета: {e}")

    tk.Button(report_window, text="Скачать", command=generate_report).pack(pady=20)




# Интерфейс основного окна
root = tk.Tk()
root.title("Управление базой данных образовательной платформы")
root.geometry("600x400")

# Выбор таблицы
tk.Label(root, text="Выберите таблицу:").pack(pady=5)
table_choice = ttk.Combobox(root, values=["задание", "запись", "направление", "преподаватель", "студент", "учебныематериалы"], state="readonly")
table_choice.pack(pady=5)

# Кнопки
btn_add = tk.Button(root, text="Добавить запись", command=add_record)
btn_add.pack(pady=5)

btn_update = tk.Button(root, text="Изменить запись", command=update_record)
btn_update.pack(pady=5)

btn_delete = tk.Button(root, text="Удалить запись", command=delete_record)
btn_delete.pack(pady=5)

btn_search = tk.Button(root, text="Найти запись", command=search_record)
btn_search.pack(pady=5)

# Добавляем новую кнопку для анализа данных
btn_analyze = tk.Button(root, text="Анализ данных", command=analyze_data)
btn_analyze.pack(pady=5)

btn_download = tk.Button(root, text="Скачать отчет", command=download_report)
btn_download.pack(pady=10)


# Запуск программы
root.mainloop()
