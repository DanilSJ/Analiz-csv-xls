import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl import Workbook
from openpyxl.styles import Border, Side, Alignment

# Убираем предупреждения macOS
os.environ['TK_SILENCE_DEPRECATION'] = '1'


def load_data(file_paths):
    """Загружает данные из списка файлов"""
    all_data = []
    for file_path in file_paths:
        try:
            if file_path.endswith('.csv'):
                df = pd.read_csv(file_path, encoding='utf-8', on_bad_lines='skip')
            elif file_path.endswith(('.xlsx', '.xls')):
                df = pd.read_excel(file_path, engine='openpyxl')
            else:
                continue  # Пропускаем неподдерживаемые форматы

            df['Источник'] = os.path.basename(file_path)  # Добавляем колонку с именем файла
            all_data.append(df)
        except Exception as e:
            print(f"Ошибка загрузки {file_path}: {e}")

    return pd.concat(all_data, ignore_index=True) if all_data else pd.DataFrame()


def search_data(df, search_terms):
    """Ищет в DataFrame указанные фразы и цифры"""
    try:
        if df.empty:
            return pd.DataFrame(), "Нет данных для поиска!"

        results = []
        for term in search_terms:
            mask = df.apply(lambda row: row.astype(str).str.contains(term, case=False).any(), axis=1)
            found_rows = df[mask]
            if not found_rows.empty:
                results.append(found_rows)

        return (pd.concat(results), None) if results else (pd.DataFrame(), "Ничего не найдено.")
    except Exception as e:
        return pd.DataFrame(), f"Ошибка поиска: {str(e)}"


# Интерфейс
root = tk.Tk()
root.title("Анализатор Excel/CSV (Мультифайловый)")
root.geometry("1000x700")

current_df = None

# Выбор файлов
frame_file = ttk.LabelFrame(root, text="Файлы (до 100 XLSX/XLS/CSV)", padding=10)
frame_file.pack(pady=10, fill="x")

listbox_files = tk.Listbox(frame_file, width=80, height=5, selectmode=tk.EXTENDED)
listbox_files.pack(side="left", padx=5)

scrollbar = ttk.Scrollbar(frame_file, orient="vertical", command=listbox_files.yview)
scrollbar.pack(side="right", fill="y")
listbox_files.configure(yscrollcommand=scrollbar.set)


def browse_files():
    file_paths = filedialog.askopenfilenames(
        title="Выберите файлы",
        filetypes=[("Excel/CSV", "*.xlsx *.xls *.csv")]
    )
    if file_paths:
        listbox_files.delete(0, tk.END)
        for file_path in file_paths:
            listbox_files.insert(tk.END, file_path)


ttk.Button(frame_file, text="Обзор", command=browse_files).pack(side="left", padx=5)

# Поиск
frame_search = ttk.LabelFrame(root, text="Поиск (фразы через запятую)", padding=10)
frame_search.pack(pady=10, fill="x")

entry_search = ttk.Entry(frame_search, width=80)
entry_search.pack(side="left", padx=5)

# Результаты
frame_output = ttk.LabelFrame(root, text="Результаты (с указанием файла-источника)", padding=10)
frame_output.pack(pady=10, fill="both", expand=True)

text_output = tk.Text(frame_output, wrap="none", font=('Courier', 10))
text_output.pack(fill="both", expand=True)

scroll_y = ttk.Scrollbar(frame_output, orient="vertical", command=text_output.yview)
scroll_y.pack(side="right", fill="y")
text_output.configure(yscrollcommand=scroll_y.set)

scroll_x = ttk.Scrollbar(frame_output, orient="horizontal", command=text_output.xview)
scroll_x.pack(side="bottom", fill="x")
text_output.configure(xscrollcommand=scroll_x.set)


# Кнопки
def perform_search():
    global current_df
    file_paths = listbox_files.get(0, tk.END)
    terms = [t.strip() for t in entry_search.get().split(",") if t.strip()]

    if not file_paths:
        messagebox.showerror("Ошибка", "Выберите файлы!")
        return
    if not terms:
        messagebox.showerror("Ошибка", "Введите фразы для поиска!")
        return

    df = load_data(file_paths)
    if df.empty:
        messagebox.showerror("Ошибка", "Не удалось загрузить данные!")
        return

    current_df, error = search_data(df, terms)
    text_output.delete(1.0, tk.END)

    if not current_df.empty:
        # Форматируем вывод: добавляем имя файла к каждой строке
        output = current_df.to_string(index=False)
        text_output.insert(tk.END, output)
    else:
        text_output.insert(tk.END, error or "Ничего не найдено.")


ttk.Button(root, text="Поиск", command=perform_search).pack(side="left", padx=5, pady=5)


def export_to_csv():
    if current_df is None or current_df.empty:
        messagebox.showerror("Ошибка", "Нет данных для экспорта!")
        return

    file_path = filedialog.asksaveasfilename(
        defaultextension=".csv",
        filetypes=[("CSV", "*.csv")]
    )
    if file_path:
        try:
            current_df.to_csv(file_path, index=False, encoding='utf-8')
            messagebox.showinfo("Успех", f"Файл сохранён: {file_path}")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить: {str(e)}")


ttk.Button(root, text="Экспорт в CSV", command=export_to_csv).pack(side="left", padx=5, pady=5)


def export_to_excel():
    if current_df is None or current_df.empty:
        messagebox.showerror("Ошибка", "Нет данных для экспорта!")
        return

    file_path = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel", "*.xlsx")]
    )
    if not file_path:
        return  # Пользователь отменил сохранение

    try:
        # Создаём Excel-файл с форматированием
        wb = Workbook()
        ws = wb.active
        ws.title = "Результаты поиска"

        # Записываем данные
        for row in dataframe_to_rows(current_df, index=False, header=True):
            ws.append(row)

        # Форматируем таблицу (границы, выравнивание)
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )

        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
            for cell in row:
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center', vertical='center')

        # Автонастройка ширины столбцов
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = (max_length + 2) * 1.2
            ws.column_dimensions[column].width = adjusted_width

        wb.save(file_path)
        messagebox.showinfo("Успех", f"Файл сохранён: {file_path}")
    except Exception as e:
        messagebox.showerror("Ошибка", f"Не удалось сохранить: {str(e)}")


# В интерфейсе заменяем кнопку экспорта на:
ttk.Button(root, text="Экспорт в Excel", command=export_to_excel).pack(side="left", padx=5, pady=5)
root.mainloop()