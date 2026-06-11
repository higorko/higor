import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd

# =====================
# Завантаження
# =====================
teachers_df = pd.read_excel("teachers.xlsx")
subjects_df = pd.read_excel("subjects.xlsx")

teachers_df.columns = teachers_df.columns.str.strip()
subjects_df.columns = subjects_df.columns.str.strip()

# fallback-и
if "Макс години" not in teachers_df.columns:
    teachers_df["Макс години"] = 1000

if "Тиждень 1" not in subjects_df.columns:
    subjects_df["Тиждень 1"] = 0

if "Тиждень 2" not in subjects_df.columns:
    subjects_df["Тиждень 2"] = 0

subjects_df["Тиждень 1"] = subjects_df["Тиждень 1"].fillna(0)
subjects_df["Тиждень 2"] = subjects_df["Тиждень 2"].fillna(0)

subjects_df["Назва"] = subjects_df["Предмет"] + " (" + subjects_df["Група"] + ")"

teachers = list(teachers_df["ПІБ"])
subjects = list(subjects_df["Назва"])

TOTAL_PLAN_HOURS = subjects_df["Години"].sum()

data = []
edit_index = None

# =====================
# ФУНКЦІЇ
# =====================

def update_subjects_list():
    used = [(r[1], r[2]) for r in data]
    available = []
    for _, row in subjects_df.iterrows():
        if (row["Предмет"], row["Група"]) not in used:
            available.append(row["Назва"])
    subject_cb["values"] = available

def on_subject_select(event):
    if not subject_var.get():
        return
    row = subjects_df[subjects_df["Назва"] == subject_var.get()].iloc[0]
    group_var.set(row["Група"])
    students_var.set(row["Кількість студентів"])
    hours_var.set(row["Години"])
    semester_var.set(row["Семестр"])
    week1_var.set(row["Тиждень 1"])
    week2_var.set(row["Тиждень 2"])

def refresh_table():
    for i in table.get_children():
        table.delete(i)
    for row in data:
        r = list(row)
        if r[6] == 0: r[6] = ""
        if r[7] == 0: r[7] = ""
        table.insert("", "end", values=r)

def check_week_limit(teacher, w1, w2, skip=None):
    sum1 = sum(r[6] for i, r in enumerate(data) if r[0] == teacher and i != skip)
    sum2 = sum(r[7] for i, r in enumerate(data) if r[0] == teacher and i != skip)
    if sum1 + w1 > 38: return False, 1
    if sum2 + w2 > 38: return False, 2
    return True, None

def update_summary():
    summary_text.config(state="normal")
    summary_text.delete("1.0", "end")

    # 🔹 стилі (теги)
    summary_text.tag_config("teacher", foreground="yellow")
    summary_text.tag_config("ok", foreground="green")
    summary_text.tag_config("over", foreground="red")

    summary = {}
    distributed = 0

    for r in data:
        t, s, g, st, h, _, w1, w2 = r
        distributed += h

        if t not in summary:
            summary[t] = {"h": 0, "w1": 0, "w2": 0, "sub": []}

        summary[t]["h"] += h
        summary[t]["w1"] += w1
        summary[t]["w2"] += w2
        summary[t]["sub"].append((s, g, st, h))

    summary_text.insert("end", "Поточне навантаження:\n\n")

    for t, v in summary.items():
        # 🔵 викладач
        summary_text.insert("end", f"{t}\n", "teacher")

        for s, g, st, h in v["sub"]:
            summary_text.insert(
            "end",
             f"  {s} ({g}, {st} студ.) — {h} год\n"
        )

        summary_text.insert("end", "\n")

        # 🔍 отримуємо максимум
        max_hours = teachers_df[teachers_df["ПІБ"] == t]["Макс години"].values[0]

        # 🟢 або 🔴 години
        tag = "ok" if v["h"] <= max_hours else "over"

        summary_text.insert("end", f"  Річні: {v['h']} год\n", tag)

        if v["w1"] > 0:
            summary_text.insert("end", f"  Семестр 1: {v['w1']} год/тиж\n")

        if v["w2"] > 0:
            summary_text.insert("end", f"  Семестр 2: {v['w2']} год/тиж\n")

        summary_text.insert("end", "\n")

    rem = TOTAL_PLAN_HOURS - distributed

    summary_text.insert("end", "----------------------\n")
    summary_text.insert("end", f"Всього: {TOTAL_PLAN_HOURS}\n")
    summary_text.insert("end", f"Розподілено: {distributed}\n")
    summary_text.insert("end", f"Залишилось: {rem}\n")

    if rem == 0:
        summary_text.insert("end", "✅ Години розподілено\n")

    summary_text.config(state="disabled")

def add_record():
    teacher = teacher_var.get()
    sel = subject_var.get()

    if not teacher or not sel:
        messagebox.showwarning("Помилка", "Заповніть поля")
        return

    row = subjects_df[subjects_df["Назва"] == sel].iloc[0]
    subject, group = row["Предмет"], row["Група"]
    students = row["Кількість студентів"]
    hours, sem = row["Години"], row["Семестр"]
    w1, w2 = row["Тиждень 1"], row["Тиждень 2"]

    # унікальність
    for r in data:
        if r[1] == subject and r[2] == group:
            messagebox.showwarning("Помилка", "Вже призначено")
            return

    ok, sem_lim = check_week_limit(teacher, w1, w2)
    if not ok:
        messagebox.showwarning("Перевантаження", f">38 у семестрі {sem_lim}")
        return

    data.append([teacher, subject, group, students, hours, sem, w1, w2])
    refresh_table()
    update_summary()
    update_subjects_list()

def load_selected():
    global edit_index
    sel = table.selection()
    if not sel: return
    i = table.index(sel[0])
    v = data[i]
    teacher_var.set(v[0])
    subject_var.set(f"{v[1]} ({v[2]})")
    on_subject_select(None)
    edit_index = i

def save_edit():
    global edit_index
    if edit_index is None: return

    teacher = teacher_var.get()
    sel = subject_var.get()

    row = subjects_df[subjects_df["Назва"] == sel].iloc[0]
    subject, group = row["Предмет"], row["Група"]
    students = row["Кількість студентів"]
    hours, sem = row["Години"], row["Семестр"]
    w1, w2 = row["Тиждень 1"], row["Тиждень 2"]

    # унікальність (з урахуванням редагування)
    for i, r in enumerate(data):
        if i != edit_index and r[1] == subject and r[2] == group:
            messagebox.showwarning("Помилка", "Вже призначено")
            return

    ok, sem_lim = check_week_limit(teacher, w1, w2, edit_index)
    if not ok:
        messagebox.showwarning("Перевантаження", f">38 у семестрі {sem_lim}")
        return

    data[edit_index] = [teacher, subject, group, students, hours, sem, w1, w2]
    edit_index = None
    refresh_table()
    update_summary()
    update_subjects_list()

def delete_record():
    sel = table.selection()
    if not sel: return
    i = table.index(sel[0])
    del data[i]
    refresh_table()
    update_summary()
    update_subjects_list()

def generate_excel():
    if not data:
        messagebox.showwarning("Помилка", "Немає даних")
        return

    df = pd.DataFrame(data, columns=[
        "Викладач","Предмет","Група","Кількість студентів","Години","Семестр","Семестр 1","Семестр 2"
    ])

    df["Викладач"] = df["Викладач"].astype(str).str.strip()

    file = "Навантаження_по_викладачах.xlsx"

    with pd.ExcelWriter(file, engine="openpyxl") as writer:

        for teacher, group in df.groupby("Викладач"):
            if group.empty:
                continue

            group = group.copy().reset_index(drop=True)  # 🔥 фікс

            total_hours = group["Години"].sum()

            group.loc[len(group)] = [
                None, "РАЗОМ", None, None, total_hours, None, None, None
            ]

            sheet_name = str(teacher)[:31]

            group.to_excel(writer, sheet_name=sheet_name, index=False)

    messagebox.showinfo("OK", "Excel сформовано по всіх викладачах")

# =====================
# НОВЕ: збереження/відкриття ПРОЄКТУ
# =====================
def save_project():
    if not data:
        messagebox.showwarning("Помилка", "Немає даних")
        return

    path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                        filetypes=[("Excel files", "*.xlsx")])
    if not path:
        return

    df = pd.DataFrame(data, columns=[
        "Викладач","Предмет","Група","Кількість студентів","Години","Семестр","Семестр 1","Семестр 2"
    ])
    df.to_excel(path, index=False)
    messagebox.showinfo("OK", "Проєкт збережено")

def load_project():
    global data, edit_index
    path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
    if not path:
        return

    df = pd.read_excel(path)
    data = df.values.tolist()
    edit_index = None

    refresh_table()
    update_summary()
    update_subjects_list()

    messagebox.showinfo("OK", "Проєкт завантажено")

# =====================
# GUI (той самий покращений)
# =====================
root = tk.Tk()
root.title("Система навантаження")
root.geometry("1000x700")

# змінні
teacher_var = tk.StringVar()
subject_var = tk.StringVar()
group_var = tk.StringVar()
hours_var = tk.StringVar()
semester_var = tk.StringVar()
week1_var = tk.StringVar()
week2_var = tk.StringVar()
students_var = tk.StringVar()

# layout
root.grid_rowconfigure(2, weight=1)
root.grid_columnconfigure(0, weight=1)

# ---------- ВВІД ----------
input_frame = ttk.LabelFrame(root, text="Введення")
input_frame.grid(row=0, column=0, sticky="ew", padx=10, pady=5)

for i in range(4):
    input_frame.columnconfigure(i, weight=1)

ttk.Label(input_frame, text="Викладач").grid(row=0, column=0)
ttk.Label(input_frame, text="Дисципліна").grid(row=1, column=0)
ttk.Label(input_frame, text="Група").grid(row=2, column=0)
ttk.Label(input_frame, text="Кількість студентів").grid(row=3, column=0)

ttk.Label(input_frame, text="Години").grid(row=0, column=2)
ttk.Label(input_frame, text="Семестр").grid(row=1, column=2)
ttk.Label(input_frame, text="Семестр 1").grid(row=2, column=2)
ttk.Label(input_frame, text="Семестр 2").grid(row=3, column=2)

ttk.Combobox(input_frame, textvariable=teacher_var, values=teachers)\
    .grid(row=0, column=1, sticky="ew")

subject_cb = ttk.Combobox(input_frame, textvariable=subject_var)
subject_cb.grid(row=1, column=1, sticky="ew")
subject_cb.bind("<<ComboboxSelected>>", on_subject_select)

ttk.Entry(input_frame, textvariable=group_var).grid(row=2, column=1, sticky="ew")
ttk.Entry(input_frame, textvariable=students_var, state="readonly").grid(row=3, column=1, sticky="ew")
ttk.Entry(input_frame, textvariable=hours_var).grid(row=0, column=3, sticky="ew")
ttk.Entry(input_frame, textvariable=semester_var).grid(row=1, column=3, sticky="ew")
ttk.Entry(input_frame, textvariable=week1_var).grid(row=2, column=3, sticky="ew")
ttk.Entry(input_frame, textvariable=week2_var).grid(row=3, column=3, sticky="ew")

# ---------- КНОПКИ ----------
btn_frame = ttk.Frame(root)
btn_frame.grid(row=1, column=0, pady=5)

ttk.Button(btn_frame, text="Додати", command=add_record).grid(row=0, column=0, padx=5)
ttk.Button(btn_frame, text="Редагувати", command=load_selected).grid(row=0, column=1, padx=5)
ttk.Button(btn_frame, text="Зберегти", command=save_edit).grid(row=0, column=2, padx=5)
ttk.Button(btn_frame, text="Видалити", command=delete_record).grid(row=0, column=3, padx=5)
ttk.Button(btn_frame, text="Excel", command=generate_excel).grid(row=0, column=4, padx=5)

# НОВІ кнопки (проєкт)
ttk.Button(btn_frame, text="💾 Проєкт", command=save_project).grid(row=0, column=5, padx=5)
ttk.Button(btn_frame, text="📂 Відкрити", command=load_project).grid(row=0, column=6, padx=5)

# ---------- ТАБЛИЦЯ ----------
table_frame = ttk.LabelFrame(root, text="Розподіл")
table_frame.grid(row=2, column=0, sticky="nsew", padx=10, pady=5)

table_frame.rowconfigure(0, weight=1)
table_frame.columnconfigure(0, weight=1)

table = ttk.Treeview(table_frame, columns=(
    "Викладач","Предмет","Група","Кількість студентів","Години","Семестр","Семестр 1","Семестр 2"
), show="headings")

for c in table["columns"]:
    table.heading(c, text=c)

table.grid(row=0, column=0, sticky="nsew")

scroll_table = ttk.Scrollbar(table_frame, command=table.yview)
scroll_table.grid(row=0, column=1, sticky="ns")
table.configure(yscrollcommand=scroll_table.set)

# ---------- АНАЛІТИКА ----------
summary_frame = ttk.LabelFrame(root, text="Аналітика")
summary_frame.grid(row=3, column=0, sticky="nsew", padx=10, pady=5)

summary_frame.rowconfigure(0, weight=1)
summary_frame.columnconfigure(0, weight=1)

summary_text = tk.Text(summary_frame, wrap="word")
summary_text.grid(row=0, column=0, sticky="nsew")

scroll = ttk.Scrollbar(summary_frame, command=summary_text.yview)
scroll.grid(row=0, column=1, sticky="ns")
summary_text.configure(yscrollcommand=scroll.set)

# старт
update_subjects_list()
root.mainloop()