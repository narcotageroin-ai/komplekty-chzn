import tkinter as tk
from tkinter import messagebox, filedialog, ttk
import openpyxl
import datetime

class KomplektyApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Формирование комплектов")
        self.root.geometry("700x400")

        self.komplekty = {}
        self.current_set = None

        # Фрейм для ввода
        frame_input = tk.Frame(root)
        frame_input.pack(pady=10)

        tk.Label(frame_input, text="Введите/сканируйте код:").grid(row=0, column=0, padx=5)
        self.entry_code = tk.Entry(frame_input, width=40, font=("Arial", 12))
        self.entry_code.grid(row=0, column=1, padx=5)
        self.entry_code.bind("<Return>", self.process_code)

        # Таблица
        self.tree = ttk.Treeview(root, columns=("set", "items"), show="headings")
        self.tree.heading("set", text="ШК комплекта")
        self.tree.heading("items", text="Составляющие (маркировка)")
        self.tree.column("set", width=200)
        self.tree.column("items", width=450)
        self.tree.pack(expand=True, fill="both", pady=10)

        # Кнопки
        frame_buttons = tk.Frame(root)
        frame_buttons.pack(pady=10)

        tk.Button(frame_buttons, text="Завершить комплект", command=self.finish_set, bg="#ddd").grid(row=0, column=0, padx=10)
        tk.Button(frame_buttons, text="Сохранить в Excel", command=self.save_excel, bg="#aaf").grid(row=0, column=1, padx=10)
        tk.Button(frame_buttons, text="Выход", command=root.quit, bg="#faa").grid(row=0, column=2, padx=10)

    def process_code(self, event=None):
        code = self.entry_code.get().strip()
        self.entry_code.delete(0, tk.END)

        if not code:
            return

        if self.current_set is None:
            # новый комплект
            self.current_set = code
            self.komplekty[self.current_set] = []
            messagebox.showinfo("Комплект начат", f"Начат новый комплект: {code}")
        else:
            # добавляем товар
            self.komplekty[self.current_set].append(code)
            self.update_table()

    def finish_set(self):
        if self.current_set is None:
            messagebox.showwarning("Нет комплекта", "Сначала отсканируйте ШК комплекта.")
            return
        messagebox.showinfo("Комплект завершён", f"Комплект {self.current_set} завершён.")
        self.current_set = None
        self.update_table()

    def update_table(self):
        # очистка
        for row in self.tree.get_children():
            self.tree.delete(row)

        # заполнение
        for set_code, items in self.komplekty.items():
            self.tree.insert("", "end", values=(set_code, ", ".join(items)))

    def save_excel(self):
        if not self.komplekty:
            messagebox.showwarning("Нет данных", "Нет комплектов для сохранения.")
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Комплекты"
        ws.append(["ШК комплекта", "Составляющие (маркировка)"])

        for set_code, items in self.komplekty.items():
            ws.append([set_code, ", ".join(items)])

        filename = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel файлы", "*.xlsx")],
            initialfile=f"komplekty_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )
        if filename:
            wb.save(filename)
            messagebox.showinfo("Успех", f"Файл сохранён:\n{filename}")


if __name__ == "__main__":
    root = tk.Tk()
    app = KomplektyApp(root)
    root.mainloop()
