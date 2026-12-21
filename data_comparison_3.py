from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

# Импортируем наши 4 функции из модуля processor.py
from processor import (
    load_source_excel,
    load_ovzr_data,
    load_ozac_data,
    create_result_excel,
)


class FileSelectorApp:

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Выяснение принадлежности платежа")
        self.root.geometry("1240x330")
        self.root.resizable(False, False)

        # Переменные для хранения путей
        self.excel_path = tk.StringVar()
        self.folder_path = tk.StringVar()
        self.result_path = tk.StringVar()

        self._build_ui()

    def _build_ui(self):
        main_frame = tk.Frame(self.root, padx=35, pady=25)
        main_frame.pack(fill=tk.BOTH, expand=True)
        main_frame.columnconfigure(0, weight=1)

        # --- Блок 1: Выбор Excel-файла ---
        tk.Label(
            main_frame, text="Выберите Excel-файл", font=("Arial", 10)
        ).grid(row=0, column=0, sticky="w", pady=(0, 5))

        excel_entry = tk.Entry(
            main_frame,
            textvariable=self.excel_path,
            font=("Arial", 10),
        )
        excel_entry.grid(row=1, column=0, ipady=3, sticky="we")

        btn_excel = tk.Button(
            main_frame,
            text="Обзор...",
            width=10,
            font=("Arial", 10),
            command=self.select_excel_file,
        )
        btn_excel.grid(row=1, column=1, padx=(5, 0))

        # --- Блок 2: Выбор папки с XML-файлами ---
        tk.Label(
            main_frame,
            text='Выберите папку с файлами "OVZR" и "OZAC"',
            font=("Arial", 10),
        ).grid(row=2, column=0, sticky="w", pady=(20, 5))

        folder_entry = tk.Entry(
            main_frame,
            textvariable=self.folder_path,
            font=("Arial", 10),
        )
        folder_entry.grid(row=3, column=0, ipady=3, sticky="we")

        btn_folder = tk.Button(
            main_frame,
            text="Обзор...",
            width=10,
            font=("Arial", 10),
            command=self.select_folder,
        )
        btn_folder.grid(row=3, column=1, padx=(5, 0))

        # --- Блок 3: Результат ---
        tk.Label(
            main_frame,
            text="Результат сравнения в Excel-файле",
            font=("Arial", 10),
        ).grid(row=4, column=0, sticky="w", pady=(25, 5))

        self.result_entry = tk.Entry(
            main_frame,
            textvariable=self.result_path,
            font=("Arial", 10),
            state="readonly",
            readonlybackground="white",
        )
        self.result_entry.grid(row=5, column=0, ipady=3, sticky="we")

        # Контекстное меню для копирования правой кнопкой мыши
        self.context_menu = tk.Menu(self.root, tearoff=0)
        self.context_menu.add_command(
            label="Копировать", command=self.copy_result_to_clipboard
        )
        self.result_entry.bind("<Button-3>", self.show_context_menu)

        # --- Панель нижних кнопок ---
        buttons_frame = tk.Frame(main_frame)
        buttons_frame.grid(row=6, column=0, columnspan=2, sticky="we", pady=(25, 0))

        self.btn_run = tk.Button(
            buttons_frame,
            text="Выполнить сравнение",
            font=("Arial", 10),
            command=self.run_comparison,
        )
        self.btn_run.pack(side=tk.LEFT)

        btn_exit = tk.Button(
            buttons_frame,
            text="Завершить",
            font=("Arial", 10),
            width=14,
            command=self.root.destroy,
        )
        btn_exit.pack(side=tk.RIGHT)

    def select_excel_file(self):
        filepath = filedialog.askopenfilename(
            title="Выберите Excel-файл",
            #initialdir="/home/user/py",
            initialdir=str(Path.home()),
            filetypes=[
                ("Excel файлы", "*.xlsx *.xls *.xlsm"),
                ("Все файлы", "*.*"),
            ],
        )
        if filepath:
            self.excel_path.set(filepath)

    def select_folder(self):
        filepath = filedialog.askopenfilename(
            title='Откройте файл "OVZR" или "OZAC". Будет выбран весь каталог.',
            #initialdir="/home/user/py",
            initialdir=str(Path.home()),
            filetypes=[
                ("XML файлы (OVZR, OZAC)", "*OVZR*.XML *OZAC*.XML *ovzr*.xml *ozac*.xml"),
                ("Все XML файлы", "*.xml *.XML"),
            ],
        )
        if filepath:
            selected_dir = Path(filepath).parent
            self.folder_path.set(str(selected_dir))

    def run_comparison(self):
        excel_file_str = self.excel_path.get().strip()
        folder_str = self.folder_path.get().strip()

        if not excel_file_str or not folder_str:
            messagebox.showwarning(
                "Внимание", "Сначала выберите Excel-файл и папку!"
            )
            return

        if not Path(excel_file_str).is_file():
            messagebox.showerror("Ошибка", "Указанный Excel-файл не найден!")
            return

        if not Path(folder_str).is_dir():
            messagebox.showerror("Ошибка", "Указанная папка с XML-файлами не найдена!")
            return

        # Визуальная индикация работы (блокируем кнопку и меняем курсор)
        self.btn_run.config(state=tk.DISABLED, text="Выполняется...")
        self.root.config(cursor="watch")
        self.result_path.set("")
        self.root.update()

        try:
            # 1. Читаем исходный Excel
            df_excel = load_source_excel(excel_file_str)

            # 2. Читаем XML OVZR
            df_ovzr = load_ovzr_data(folder_str)

            # 3. Читаем XML OZAC
            df_ozac = load_ozac_data(folder_str)

            # 4. Формируем итоговый Excel и получаем полный путь к нему
            output_file = create_result_excel(
                source_excel_path=excel_file_str,
                df_excel=df_excel,
                df_ovzr=df_ovzr,
                df_ozac=df_ozac,
            )

            # Записываем путь в поле результата и уведомляем пользователя
            self.result_path.set(output_file)
            messagebox.showinfo(
                "Готово",
                f"Сравнение успешно завершено!\n\n"
                f"Обработано строк Excel: {len(df_excel)}\n"
                f"Найдено записей OVZR: {len(df_ovzr)}\n"
                f"Найдено записей OZAC: {len(df_ozac)}\n\n"
                f"Файл сохранен:\n{output_file}",
            )

        except Exception as e:
            messagebox.showerror("Ошибка при обработке", f"Произошла ошибка:\n{e}")

        finally:
            # Возвращаем кнопку и курсор в исходное состояние при любом исходе
            self.btn_run.config(state=tk.NORMAL, text="Выполнить сравнение")
            self.root.config(cursor="")

    def show_context_menu(self, event):
        if self.result_path.get():
            self.context_menu.tk_popup(event.x_root, event.y_root)

    def copy_result_to_clipboard(self):
        text = self.result_path.get()
        if text:
            self.root.clipboard_clear()
            self.root.clipboard_append(text)
            self.root.update()


if __name__ == "__main__":
    root = tk.Tk()
    app = FileSelectorApp(root)
    root.mainloop()
