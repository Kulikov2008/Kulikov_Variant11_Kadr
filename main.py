import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import csv
from db import get_connection

class HRApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Кадровый учёт предприятия")
        self.root.geometry("1150x700")

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=10, pady=10)

        self.tab_emp = tk.Frame(self.notebook)
        self.tab_dept = tk.Frame(self.notebook)
        self.tab_mov = tk.Frame(self.notebook)

        self.notebook.add(self.tab_emp, text="Сотрудники")
        self.notebook.add(self.tab_dept, text="Отделы")
        self.notebook.add(self.tab_mov, text="Передвижения")

        self._build_emp_tab()
        self._build_dept_tab()
        self._build_mov_tab()

        self.load_all_data()

    def _build_emp_tab(self):
        bar = tk.Frame(self.tab_emp, padx=5, pady=5)
        bar.pack(fill="x")
        tk.Button(bar, text="Обновить", command=self.load_all_data).pack(side="left", padx=2)
        tk.Button(bar, text="Добавить", command=self.add_employee).pack(side="left", padx=2)
        tk.Button(bar, text="Редактировать", command=self.edit_employee, bg="#e2e3e5").pack(side="left", padx=2)
        tk.Button(bar, text="Удалить", command=self.del_employee).pack(side="left", padx=2)

        tk.Button(bar, text="Экспорт в DOCX", command=self.export_docx, bg="#cce5ff").pack(side="left", padx=(20, 2))
        tk.Button(bar, text="Экспорт в XLSX", command=self.export_xlsx, bg="#d4edda").pack(side="left", padx=2)
        tk.Button(bar, text="Экспорт в PDF", command=self.export_pdf, bg="#f8d7da").pack(side="left", padx=2)
        tk.Button(bar, text="Импорт из CSV", command=self.import_csv, bg="#fff3cd").pack(side="left", padx=(20, 2))
        tk.Button(bar, text="Формирование отчетов", command=self.show_report_form, bg="#e2e3e5").pack(side="left", padx=(20, 2))

        filter_bar = tk.Frame(self.tab_emp, padx=5, pady=3)
        filter_bar.pack(fill="x")

        tk.Label(filter_bar, text="Поиск (ФИО / должность):").pack(side="left", padx=(0, 5))
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *args: self.load_employees())
        tk.Entry(filter_bar, textvariable=self.search_var, width=30).pack(side="left", padx=(0, 15))

        tk.Label(filter_bar, text="Фильтр по отделу:").pack(side="left", padx=(0, 5))
        self.filter_dept_var = tk.StringVar(value="Все отделы")
        self.combo_filter_dept = ttk.Combobox(filter_bar, textvariable=self.filter_dept_var, state="readonly", width=22)
        self.combo_filter_dept.pack(side="left", padx=(0, 10))
        self.combo_filter_dept.bind("<<ComboboxSelected>>", lambda e: self.load_employees())

        tk.Button(filter_bar, text="Сбросить", command=self.reset_filters).pack(side="left")

        cols = ("id", "full_name", "position", "dept_name", "salary", "order_number")
        self.tree_emp = ttk.Treeview(self.tab_emp, columns=cols, show="headings")
        for c, t, w in [("id", "ID", 40), ("full_name", "ФИО", 200),
                        ("position", "Должность", 150), ("dept_name", "Отдел", 150),
                        ("salary", "Оклад", 100), ("order_number", "№ Приказа", 100)]:
            self.tree_emp.heading(c, text=t)
            self.tree_emp.column(c, width=w)
        self.tree_emp.pack(fill="both", expand=True, padx=5, pady=5)
        
        self.tree_emp.bind("<Double-1>", lambda e: self.edit_employee())

    def _build_dept_tab(self):
        bar = tk.Frame(self.tab_dept, padx=5, pady=5)
        bar.pack(fill="x")
        tk.Button(bar, text="Обновить", command=self.load_all_data).pack(side="left", padx=2)
        
        cols = ("id", "name", "description")
        self.tree_dept = ttk.Treeview(self.tab_dept, columns=cols, show="headings")
        for c, t, w in [("id", "ID", 50), ("name", "Название", 200), ("description", "Описание", 400)]:
            self.tree_dept.heading(c, text=t)
            self.tree_dept.column(c, width=w)
        self.tree_dept.pack(fill="both", expand=True, padx=5, pady=5)

    def _build_mov_tab(self):
        bar = tk.Frame(self.tab_mov, padx=5, pady=5)
        bar.pack(fill="x")
        tk.Button(bar, text="Обновить", command=self.load_all_data).pack(side="left", padx=2)
        
        cols = ("id", "emp_name", "mov_type", "mov_date", "order_number", "comments")
        self.tree_mov = ttk.Treeview(self.tab_mov, columns=cols, show="headings")
        for c, t, w in [("id", "ID", 40), ("emp_name", "Сотрудник", 200), 
                        ("mov_type", "Тип (Приказ)", 150), ("mov_date", "Дата", 100), 
                        ("order_number", "№ Приказа", 100), ("comments", "Комментарий", 200)]:
            self.tree_mov.heading(c, text=t)
            self.tree_mov.column(c, width=w)
        self.tree_mov.pack(fill="both", expand=True, padx=5, pady=5)

    def reset_filters(self):
        self.search_var.set("")
        self.filter_dept_var.set("Все отделы")
        self.load_employees()

    def load_employees(self):
        for i in self.tree_emp.get_children():
            self.tree_emp.delete(i)
        search_text = f"%{self.search_var.get().strip()}%"
        selected_dept = self.filter_dept_var.get()

        try:
            with get_connection() as conn:
                with conn.cursor() as cur:
                    query = """
                        SELECT e.id, e.full_name, p.title as position, d.name as dept_name, 
                               p.salary, wb.order_number
                        FROM employees e
                        LEFT JOIN work_books wb ON e.id = wb.employee_id
                        LEFT JOIN staffing s ON e.id = s.employee_id
                        LEFT JOIN departments d ON s.department_id = d.id
                        LEFT JOIN positions p ON s.position_id = p.id
                        WHERE (e.full_name ILIKE %s OR p.title ILIKE %s)
                    """
                    params = [search_text, search_text]
                    
                    if selected_dept and selected_dept != "Все отделы":
                        query += " AND d.name = %s"
                        params.append(selected_dept)
                        
                    query += " ORDER BY e.id"
                    cur.execute(query, tuple(params))

                    for row in cur.fetchall():
                        self.tree_emp.insert("", "end", values=(
                            row['id'], row['full_name'], row['position'] or "—", 
                            row['dept_name'] or "—", row['salary'] or 0, row['order_number'] or "—"
                        ))
        except Exception as e:
            messagebox.showerror("Ошибка БД", str(e))

    def load_all_data(self):
        for i in self.tree_dept.get_children(): self.tree_dept.delete(i)
        try:
            with get_connection() as conn:
                with conn.cursor() as cur:
                    cur.execute("SELECT * FROM departments ORDER BY id")
                    dept_names = ["Все отделы"]
                    for row in cur.fetchall():
                        self.tree_dept.insert("", "end", values=(row['id'], row['name'], row['description'] or ""))
                        dept_names.append(row['name'])

                    self.combo_filter_dept['values'] = dept_names
                    if self.filter_dept_var.get() not in dept_names:
                        self.filter_dept_var.set("Все отделы")

                    cur.execute("""
                        SELECT m.id, e.full_name as emp_name, m.movement_type, m.movement_date, m.order_number, m.comments
                        FROM movements m
                        JOIN work_books wb ON m.work_book_id = wb.id
                        JOIN employees e ON wb.employee_id = e.id
                        ORDER BY m.id
                    """)
                    for i in self.tree_mov.get_children(): self.tree_mov.delete(i)
                    for row in cur.fetchall():
                        self.tree_mov.insert("", "end", values=(
                            row['id'], row['emp_name'], row['movement_type'],
                            row['movement_date'], row['order_number'] or "", row['comments'] or ""
                        ))
            self.load_employees()
        except Exception as e:
            messagebox.showerror("Ошибка БД", str(e))

    def add_employee(self):
        self._show_employee_dialog()

    def edit_employee(self):
        sel = self.tree_emp.selection()
        if not sel:
            messagebox.showwarning("Внимание", "Выберите сотрудника для редактирования!")
            return
        values = self.tree_emp.item(sel[0])["values"]
        self._show_employee_dialog(values)

    def _show_employee_dialog(self, current_values=None):
        is_edit = current_values is not None
        
        dlg = tk.Toplevel(self.root)
        dlg.title("Редактирование сотрудника" if is_edit else "Новый сотрудник")
        dlg.geometry("320x400")
        dlg.grab_set()

        tk.Label(dlg, text="ФИО:").pack(pady=(10, 0))
        ent_fio = tk.Entry(dlg, width=32)
        ent_fio.pack()

        tk.Label(dlg, text="Телефон:").pack(pady=(8, 0))
        ent_phone = tk.Entry(dlg, width=32)
        ent_phone.pack()

        tk.Label(dlg, text="Должность (Оклад):").pack(pady=(8, 0))
        combo_pos = ttk.Combobox(dlg, width=29, state="readonly")
        combo_pos.pack()

        positions = {}
        try:
            with get_connection() as conn:
                with conn.cursor() as cur:
                    cur.execute("SELECT id, title, salary FROM positions")
                    for r in cur.fetchall():
                        positions[f"{r['title']} ({r['salary']} руб.)"] = r['id']
            combo_pos['values'] = list(positions.keys())
            if positions: combo_pos.current(0)
        except Exception as e:
            messagebox.showerror("Ошибка", str(e), parent=dlg)

        tk.Label(dlg, text="Номер приказа о приеме:").pack(pady=(8, 0))
        ent_order = tk.Entry(dlg, width=32)
        ent_order.pack()

        if is_edit:
            ent_fio.insert(0, str(current_values[1]))
            ent_order.insert(0, str(current_values[5]))
            
            cur_pos_str = str(current_values[2])
            for key in positions.keys():
                if key.startswith(cur_pos_str):
                    combo_pos.set(key)
                    break

        def save():
            try:
                fio = ent_fio.get().strip()
                phone = ent_phone.get().strip()
                pos_key = combo_pos.get()
                pos_id = positions.get(pos_key)
                order_num = ent_order.get().strip()

                if not fio:
                    raise ValueError("ФИО обязательно!")

                with get_connection() as conn:
                    with conn.cursor() as cur:
                        if is_edit:
                            cur.execute(
                                "UPDATE employees SET full_name = %s, phone = COALESCE(NULLIF(%s, ''), phone) WHERE id = %s",
                                (fio, phone, current_values[0])
                            )
                            cur.execute(
                                "UPDATE work_books SET order_number = %s WHERE employee_id = %s",
                                (order_num, current_values[0])
                            )
                        else:
                            cur.execute(
                                "INSERT INTO employees (full_name, phone) VALUES (%s, %s) RETURNING id",
                                (fio, phone)
                            )
                            emp_id = cur.fetchone()['id']

                            cur.execute(
                                "INSERT INTO work_books (employee_id, order_number, comments) VALUES (%s, %s, %s)",
                                (emp_id, order_num, "Принят на работу")
                            )
                        conn.commit()
                dlg.destroy()
                self.load_all_data()
            except Exception as e:
                messagebox.showerror("Ошибка", str(e), parent=dlg)

        tk.Button(dlg, text="Сохранить изменения" if is_edit else "Сохранить", command=save, width=22, bg="#d4edda").pack(pady=20)

    def del_employee(self):
        sel = self.tree_emp.selection()
        if sel:
            eid = self.tree_emp.item(sel[0])["values"][0]
            if messagebox.askyesno("Удалить", f"Уволить сотрудника #{eid}?"):
                with get_connection() as conn:
                    with conn.cursor() as cur:
                        cur.execute("DELETE FROM employees WHERE id = %s", (eid,))
                        conn.commit()
                self.load_all_data()

    def _get_selected_employee_full_data(self):
        sel = self.tree_emp.selection()
        if not sel:
            messagebox.showwarning("Внимание", "Сначала выберите сотрудника в таблице!")
            return None
        emp_id = self.tree_emp.item(sel[0])["values"][0]
        with get_connection() as conn:
            with conn.cursor() as cur:
                cur.execute("""
                    SELECT e.id, e.full_name, e.phone, e.email, e.hire_date,
                           p.title AS position, p.salary, d.name AS dept_name,
                           wb.id AS work_book_id, wb.order_number
                    FROM employees e
                    LEFT JOIN work_books wb ON e.id = wb.employee_id
                    LEFT JOIN staffing s ON e.id = s.employee_id
                    LEFT JOIN departments d ON s.department_id = d.id
                    LEFT JOIN positions p ON s.position_id = p.id
                    WHERE e.id = %s
                """, (emp_id,))
                return cur.fetchone()

    def export_docx(self):
        from export import export_order_docx
        try:
            emp_data = self._get_selected_employee_full_data()
            if emp_data:
                path = export_order_docx(emp_data)
                messagebox.showinfo("Приказ сформирован", f"Приказ о назначении сохранён:\n{path}")
        except Exception as e:
            messagebox.showerror("Ошибка экспорта DOCX", str(e))

    def export_xlsx(self):
        from export import export_staffing_xlsx
        try:
            with get_connection() as conn:
                with conn.cursor() as cur:
                    cur.execute("""
                        SELECT d.id AS dept_id, d.name AS dept_name,
                               p.title AS position, p.salary,
                               COUNT(s.id) AS units
                        FROM staffing s
                        JOIN departments d ON s.department_id = d.id
                        JOIN positions p ON s.position_id = p.id
                        GROUP BY d.id, d.name, p.title, p.salary
                        ORDER BY d.id, p.salary DESC
                    """)
                    rows = cur.fetchall()
            if rows:
                path = export_staffing_xlsx(rows)
                messagebox.showinfo("Штатное расписание сформировано", f"Форма № Т-3 сохранена:\n{path}")
        except Exception as e:
            messagebox.showerror("Ошибка экспорта XLSX", str(e))

    def export_pdf(self):
        from export import export_card_t2_pdf
        try:
            emp_data = self._get_selected_employee_full_data()
            if emp_data:
                movements = []
                if emp_data.get('work_book_id'):
                    with get_connection() as conn:
                        with conn.cursor() as cur:
                            cur.execute("""
                                SELECT movement_date, movement_type, order_number, comments
                                FROM movements
                                WHERE work_book_id = %s
                                ORDER BY movement_date
                            """, (emp_data['work_book_id'],))
                            movements = cur.fetchall()
                path = export_card_t2_pdf(emp_data, movements)
                messagebox.showinfo("Личная карточка сформирована", f"Форма № Т-2 сохранена:\n{path}")
        except Exception as e:
            messagebox.showerror("Ошибка экспорта PDF", str(e))

    def import_csv(self):
        filepath = filedialog.askopenfilename(filetypes=[("CSV files", "*.csv")])
        if not filepath:
            return
        try:
            with open(filepath, mode='r', encoding='utf-8-sig') as f:
                reader = csv.reader(f, delimiter=';')
                count = 0
                with get_connection() as conn:
                    with conn.cursor() as cur:
                        for row in reader:
                            if len(row) >= 2:
                                cur.execute(
                                    "INSERT INTO employees (full_name, phone) VALUES (%s, %s)",
                                    (row[0], row[1] if len(row) > 1 else "")
                                )
                                count += 1
                        conn.commit()
            self.load_all_data()
            messagebox.showinfo("Успех", f"Импортировано записей: {count}")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка импорта: {e}")

    def show_report_form(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("Формирование отчетов")
        dlg.geometry("350x300")
        dlg.grab_set()

        tk.Label(dlg, text="Выберите тип отчета:", font=("Arial", 10, "bold")).pack(pady=(15, 5))

        report_type = tk.StringVar(value="docx")
        
        tk.Radiobutton(dlg, text="Штатное расписание (DOCX)", variable=report_type, value="docx").pack(anchor="w", padx=40, pady=2)
        tk.Radiobutton(dlg, text="Ведомость сотрудников (XLSX)", variable=report_type, value="xlsx").pack(anchor="w", padx=40, pady=2)
        tk.Radiobutton(dlg, text="Справка о доходах (PDF)", variable=report_type, value="pdf").pack(anchor="w", padx=40, pady=2)

        tk.Label(dlg, text="Период (для ведомости):").pack(pady=(15, 0))
        ent_period = tk.Entry(dlg, width=20)
        ent_period.insert(0, "Текущий месяц")
        ent_period.pack(pady=5)

        def generate():
            items = [self.tree_emp.item(i)["values"] for i in self.tree_emp.get_children()]
            if not items:
                messagebox.showwarning("Внимание", "Нет данных для отчета", parent=dlg)
                return

            r_type = report_type.get()
            try:
                if r_type == "docx":
                    from export import export_to_docx
                    path = export_to_docx(items)
                elif r_type == "xlsx":
                    from export import export_to_xlsx
                    path = export_to_xlsx(items)
                elif r_type == "pdf":
                    from export import export_to_pdf
                    path = export_to_pdf(items)
                
                messagebox.showinfo("Успех", f"Отчет сформирован и сохранен:\n{path}", parent=dlg)
                dlg.destroy()
            except Exception as e:
                messagebox.showerror("Ошибка", str(e), parent=dlg)

        tk.Button(dlg, text="Сформировать", command=generate, width=20, bg="#d4edda").pack(pady=20)

if __name__ == "__main__":
    root = tk.Tk()
    app = HRApp(root)
    root.mainloop()
#Активация:
#.\venv\Scripts\Activate.ps1
#cd HR_Manager
#python main.py