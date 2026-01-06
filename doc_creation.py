import tkinter as tk
from tkinter import ttk
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os


class TreeviewToDocx:
    def __init__(self, root):
        self.root = root
        self.root.title("Экспорт Treeview в DOCX")
        self.root.geometry("600x400")

        self.create_widgets()
        self.fill_treeview()

    def create_widgets(self):
        # Создаем Treeview
        columns = ("ID", "Имя", "Должность", "Зарплата", "Дата приема")
        self.tree = ttk.Treeview(self.root, columns=columns, show="headings", height=15)

        # Настраиваем заголовки
        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=100)

        # Полоса прокрутки
        scrollbar = ttk.Scrollbar(self.root, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)

        self.tree.pack(side="left", fill="both", expand=True, padx=10, pady=10)
        scrollbar.pack(side="right", fill="y", padx=(0, 10), pady=10)

        # Кнопка экспорта
        btn_frame = tk.Frame(self.root)
        btn_frame.pack(fill="x", padx=10, pady=5)

        tk.Button(btn_frame, text="Экспорт в DOCX", command=self.export_to_docx,
                  bg="#4CAF50", fg="white", font=("Arial", 10, "bold")).pack(pady=5)

        tk.Button(btn_frame, text="Экспорт выбранных строк",
                  command=self.export_selected_to_docx,
                  bg="#2196F3", fg="white", font=("Arial", 10)).pack(pady=5)

    def fill_treeview(self):
        # Заполняем тестовыми данными
        data = [
            (1, "Иван Петров", "Менеджер", 75000, "2023-01-15"),
            (2, "Мария Сидорова", "Разработчик", 95000, "2022-03-10"),
            (3, "Алексей Иванов", "Дизайнер", 65000, "2023-05-20"),
            (4, "Ольга Николаева", "Аналитик", 85000, "2022-11-05"),
            (5, "Дмитрий Смирнов", "Тестировщик", 60000, "2023-07-30"),
            (6, "Елена Кузнецова", "Маркетолог", 70000, "2023-02-14"),
            (7, "Сергей Васильев", "Бухгалтер", 80000, "2022-09-22"),
            (8, "Наталья Орлова", "HR-менеджер", 65000, "2023-04-18"),
            (9, "Павел Федоров", "DevOps", 110000, "2022-12-01"),
            (10, "Анна Павлова", "Проджект-менеджер", 90000, "2023-03-25")
        ]

        for item in data:
            self.tree.insert("", "end", values=item)

    def export_to_docx(self, filename="treeview_export.docx"):
        """Экспорт всей таблицы Treeview в DOCX"""
        try:
            # Создаем новый документ
            doc = Document()

            # Добавляем заголовок
            title = doc.add_heading('Экспорт данных из Treeview', 0)
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER

            # Добавляем дату
            from datetime import datetime
            date_para = doc.add_paragraph(f"Дата экспорта: {datetime.now().strftime('%d.%m.%Y %H:%M:%S')}")
            date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

            doc.add_paragraph()  # Пустая строка

            # Получаем данные из Treeview
            columns = self.tree["columns"]
            all_data = []

            # Собираем данные всех строк
            for child in self.tree.get_children():
                values = self.tree.item(child)["values"]
                all_data.append(values)

            # Создаем таблицу в документе
            table = doc.add_table(rows=1, cols=len(columns))
            table.style = 'Table Grid'

            # Заголовки таблицы
            header_cells = table.rows[0].cells
            for i, col in enumerate(columns):
                header_cells[i].text = col
                # Форматирование заголовков
                header_cells[i].paragraphs[0].runs[0].bold = True
                header_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

            # Добавляем данные
            for row_data in all_data:
                row_cells = table.add_row().cells
                for i, cell_value in enumerate(row_data):
                    row_cells[i].text = str(cell_value)
                    # Выравнивание для числовых колонок
                    if i in [0, 3]:  # ID и Зарплата
                        row_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    else:
                        row_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT

            # Добавляем итоги
            doc.add_paragraph()  # Пустая строка

            if all_data:
                total_salary = sum(float(row[3]) for row in all_data)
                avg_salary = total_salary / len(all_data)

                stats = doc.add_paragraph()
                stats.add_run("Статистика:").bold = True
                stats.add_run(f"\nВсего записей: {len(all_data)}")
                stats.add_run(f"\nОбщая сумма зарплат: {total_salary:,.2f} ₽")
                stats.add_run(f"\nСредняя зарплата: {avg_salary:,.2f} ₽")

            # Сохраняем файл
            doc.save(filename)

            # Открываем файл (опционально)
            os.startfile(filename)  # Для Windows
            # Для Linux/Mac используйте:
            # import subprocess
            # subprocess.run(['xdg-open', filename])

            print(f"Документ сохранен как '{filename}'")

        except Exception as e:
            print(f"Ошибка при экспорте: {str(e)}")

    def export_selected_to_docx(self, filename="selected_export.docx"):
        """Экспорт только выбранных строк"""
        selected_items = self.tree.selection()

        if not selected_items:
            print("Нет выбранных строк для экспорта!")
            return

        try:
            doc = Document()

            # Заголовок
            title = doc.add_heading('Выбранные записи', 0)
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER

            # Таблица
            columns = self.tree["columns"]
            table = doc.add_table(rows=1, cols=len(columns))
            table.style = 'Table Grid'

            # Заголовки
            header_cells = table.rows[0].cells
            for i, col in enumerate(columns):
                header_cells[i].text = col
                header_cells[i].paragraphs[0].runs[0].bold = True

            # Данные выбранных строк
            for item_id in selected_items:
                values = self.tree.item(item_id)["values"]
                row_cells = table.add_row().cells
                for i, cell_value in enumerate(values):
                    row_cells[i].text = str(cell_value)

            doc.save(filename)
            print(f"Выбранные строки сохранены в '{filename}'")

        except Exception as e:
            print(f"Ошибка: {str(e)}")


# Запуск приложения
if __name__ == "__main__":
    root = tk.Tk()
    app = TreeviewToDocx(root)
    root.mainloop()