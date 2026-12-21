# -*- coding: utf-8 -*-
"""
Аптека "Здоровье" — АРМ заведующего аптекой
Интерфейс в стиле 1С (зелёно-белая тема)
Работа с реальной БД PostgreSQL: apteka_zdorovie

Установка зависимостей:
    pip install openpyxl psycopg2-binary

ВАЖНО: ниже в блоке НАСТРОЙКИ ПОДКЛЮЧЕНИЯ укажи свой пароль от PostgreSQL!
"""

import os
import sys
import datetime
import tempfile
import subprocess
import webbrowser
import re
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import psycopg2
from psycopg2 import OperationalError

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError:
    openpyxl = None

# ============================================================
# НАСТРОЙКИ ПОДКЛЮЧЕНИЯ К БД  —  впиши сюда свой пароль!
# ============================================================
DB_HOST = "localhost"
DB_PORT = 5432
DB_NAME = "apteka_zdorovie"
DB_USER = "postgres"
DB_PASSWORD = "12345"      # <-- ЗАМЕНИ на свой пароль PostgreSQL

MARKUP = 1.32  # наценка 32%

# Цвета зелёно-белой темы
C_HEADER   = "#1E6B45"   # тёмно-зелёная шапка
C_HEADER2  = "#2E8B57"
C_PANEL    = "#EAF4EE"   # светло-зелёная панель
C_ROW      = "#F4FAF6"
C_ROW2     = "#FFFFFF"
C_GREEN_D  = "#14532D"   # тёмно-зелёный текст (заголовки таблиц)
C_GREEN_M  = "#3A7D5C"
C_BORDER   = "#BFDCCB"

FONT_BASE   = ("Segoe UI", 10)
FONT_BOLD   = ("Segoe UI", 10, "bold")
FONT_TITLE  = ("Segoe UI", 14, "bold")
FONT_HEAD   = ("Segoe UI", 9, "bold")

CURRENT_USER = None  # dict: iduser, fio, post

# ------------------------------------------------------------
# Работа с БД
# ------------------------------------------------------------
def get_conn():
    return psycopg2.connect(
        host=DB_HOST, port=DB_PORT, dbname=DB_NAME,
        user=DB_USER, password=DB_PASSWORD)

def db_exec(sql, params=()):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute(sql, params)
        conn.commit()
    finally:
        conn.close()

def db_fetch(sql, params=()):
    conn = get_conn()
    try:
        cur = conn.cursor()
        cur.execute(sql, params)
        return cur.fetchall()
    finally:
        conn.close()

def ensure_seed():
    """Если таблицы пустые — заполняет их данными из учебного SQL-скрипта."""
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("SELECT COUNT(*) FROM post")
    if cur.fetchone()[0] == 0:
        cur.execute("INSERT INTO post (title) VALUES (%s)", ("Заведующий аптекой",))

    cur.execute("SELECT COUNT(*) FROM \"user\"")
    if cur.fetchone()[0] == 0:
        cur.execute(
            "INSERT INTO \"user\" (surname, name, middle_name, login, password, idpost) "
            "VALUES (%s, %s, %s, %s, %s, 1)",
            ("Шкварин", "Сергей", "Александрович", "zav.zdorovie", "admin123"))

    cur.execute("SELECT COUNT(*) FROM product")
    if cur.fetchone()[0] == 0:
        products = [
            ("Парацетамол 500 мг таблетки №20", "Фармстандарт", 28.00, 36.96, 120),
            ("Нурофен 200 мг таблетки №10", "Reckitt Benckiser", 95.00, 125.40, 60),
            ("Цитрамон П таблетки №20", "Фармстандарт", 42.00, 55.44, 80),
            ("Анальгин 500 мг таблетки №10", "Фармстандарт", 35.00, 46.20, 90),
            ("Аскорбиновая кислота 500 мг таблетки №50", "Марбиофарм", 30.00, 39.60, 100),
        ]
        for t, m, pp, rp, q in products:
            cur.execute(
                "INSERT INTO product (title, manufacturer, purchase_price, retail_price, quantity) "
                "VALUES (%s, %s, %s, %s, %s)", (t, m, pp, rp, q))

    cur.execute("SELECT COUNT(*) FROM purchase")
    if cur.fetchone()[0] == 0:
        purchases = [
            ("Парацетамол 500 мг таблетки №20", 50, 28.00, "2026-03-10", 'ООО "ФармДистрибуция"'),
            ("Нурофен 200 мг таблетки №10", 20, 95.00, "2026-03-11", 'ООО "Протек"'),
            ("Цитрамон П таблетки №20", 30, 42.00, "2026-03-13", 'ООО "Катрен"'),
            ("Анальгин 500 мг таблетки №10", 25, 35.00, "2026-03-14", 'ООО "ФармДистрибуция"'),
            ("Аскорбиновая кислота 500 мг таблетки №50", 40, 30.00, "2026-03-16", 'ООО "Аптечная сеть"'),
        ]
        for title, qty, price, date, supplier in purchases:
            cur.execute("SELECT idproduct FROM product WHERE title = %s", (title,))
            row = cur.fetchone()
            pid = row[0] if row else None
            cur.execute(
                "INSERT INTO purchase (idproduct, quantity, purchase_price, date, supplier, iduser) "
                "VALUES (%s, %s, %s, %s, %s, 1)", (pid, qty, price, date, supplier))

    conn.commit()
    conn.close()

# ------------------------------------------------------------
# Вспомогательное
# ------------------------------------------------------------
def fmt_money(x):
    try:
        return f"{float(x):.2f}"
    except (TypeError, ValueError):
        return "0.00"

def check_printers():
    """Возвращает список принтеров или None, если проверить не удалось."""
    try:
        r = subprocess.run(
            ["powershell", "-NoProfile", "-Command",
             "(Get-CimInstance -ClassName Win32_Printer).Name"],
            capture_output=True, text=True, timeout=20)
        names = [s.strip() for s in r.stdout.splitlines() if s.strip()]
        return names
    except Exception:
        return None

def build_report_html(rows, totals, date_from, date_to, user_fio):
    parts = []
    parts.append("<html><head><meta charset='utf-8'></head>")
    parts.append("<body style='font-family: Times New Roman; font-size: 12pt;'>")
    parts.append("<h2 style='text-align:center;'>Аптека &laquo;Здоровье&raquo;</h2>")
    parts.append("<h3 style='text-align:center;'>Отчет по закупкам "
                 f"с {date_from} по {date_to}</h3>")
    parts.append("<table border='1' cellpadding='4' cellspacing='0' "
                 "style='border-collapse:collapse; width:100%;'>")
    parts.append("<tr style='background:#EAF4EE; color:#14532D;'>"
                 "<th>№</th><th>Наименование</th><th>Поставщик</th>"
                 "<th>Дата</th><th>Кол-во</th><th>Цена закупки</th>"
                 "<th>Сумма закупки</th><th>Сумма розницы</th></tr>")
    for i, (title, supplier, date, qty, price, ssum, rsum) in enumerate(rows, 1):
        parts.append(
            f"<tr><td align='center'>{i}</td><td>{title}</td><td>{supplier}</td>"
            f"<td align='center'>{date}</td><td align='center'>{qty}</td>"
            f"<td align='right'>{fmt_money(price)}</td>"
            f"<td align='right'>{fmt_money(ssum)}</td>"
            f"<td align='right'>{fmt_money(rsum)}</td></tr>")
    pos_cnt, qty_sum, s_sum, r_sum, marg = totals
    parts.append(
        f"<tr style='background:#EAF4EE; font-weight:bold;'>"
        f"<td colspan='4'>ИТОГО: позиций — {pos_cnt}</td>"
        f"<td align='center'>{qty_sum}</td>"
        f"<td></td><td align='right'>{fmt_money(s_sum)}</td>"
        f"<td align='right'>{fmt_money(r_sum)}</td></tr>")
    parts.append("</table>")
    parts.append(f"<p>Наценка 32%: <b>{fmt_money(marg)} руб.</b></p>")
    parts.append(f"<p>Составил: {user_fio} (заведующий аптекой)&nbsp;&nbsp;&nbsp;"
                 f"Дата: {datetime.date.today().strftime('%d.%m.%Y')}</p>")
    parts.append("</body></html>")
    return "\n".join(parts)

# ------------------------------------------------------------
# Окно авторизации
# ------------------------------------------------------------
class LoginWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Аптека «Здоровье» — авторизация")
        self.geometry("380x300")
        self.resizable(False, False)
        self.configure(bg="white")
        self.attempts = 3
        self.user = None
        self.center()
        self.build()
        self.protocol("WM_DELETE_WINDOW", self.on_close)

    def center(self):
        self.update_idletasks()
        w, h = 380, 300
        x = (self.winfo_screenwidth() - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    def build(self):
        head = tk.Frame(self, bg=C_HEADER, height=64)
        head.pack(fill="x")
        tk.Label(head, text="АПТЕКА «ЗДОРОВЬЕ»", bg=C_HEADER, fg="white",
                 font=FONT_TITLE).pack(pady=14)
        tk.Label(head, text="вход в систему", bg=C_HEADER, fg="#CFE8D8",
                 font=FONT_HEAD).pack()

        body = tk.Frame(self, bg="white")
        body.pack(fill="both", expand=True, padx=30, pady=16)

        tk.Label(body, text="Логин:", bg="white", fg=C_GREEN_D, font=FONT_BOLD)\
            .grid(row=0, column=0, sticky="w", pady=4)
        self.e_login = tk.Entry(body, font=FONT_BASE, width=24,
                                relief="solid", bd=1)
        self.e_login.grid(row=0, column=1, pady=4, padx=6)
        self.e_login.insert(0, "zav.zdorovie")

        tk.Label(body, text="Пароль:", bg="white", fg=C_GREEN_D, font=FONT_BOLD)\
            .grid(row=1, column=0, sticky="w", pady=4)
        self.e_pass = tk.Entry(body, font=FONT_BASE, width=24, show="•",
                               relief="solid", bd=1)
        self.e_pass.grid(row=1, column=1, pady=4, padx=6)

        btn = tk.Button(body, text="Войти", font=FONT_BOLD, bg=C_HEADER2,
                        fg="white", relief="flat", padx=20, pady=4,
                        cursor="hand2", activebackground=C_GREEN_M,
                        command=self.do_login)
        btn.grid(row=2, column=0, columnspan=2, pady=14)

        self.lbl_state = tk.Label(body, text="Осталось попыток: 3",
                                  bg="white", fg=C_GREEN_M, font=FONT_BASE)
        self.lbl_state.grid(row=3, column=0, columnspan=2)

        tk.Label(self, text="База данных: apteka_zdorovie (PostgreSQL)",
                 bg="white", fg="#9CA3AF", font=("Segoe UI", 8))\
            .pack(side="bottom", pady=4)

        self.e_pass.bind("<Return>", lambda e: self.do_login())
        self.e_login.focus_set()

    def do_login(self):
        login = self.e_login.get().strip()
        password = self.e_pass.get().strip()
        if not login or not password:
            messagebox.showwarning("Вход", "Введите логин и пароль.")
            return
        try:
            rows = db_fetch(
                'SELECT u.iduser, u.surname, u.name, u.middle_name, p.title '
                'FROM "user" u JOIN post p ON u.idpost = p.idpost '
                'WHERE u.login = %s AND u.password = %s', (login, password))
        except OperationalError as e:
            messagebox.showerror(
                "Нет подключения к БД",
                "Не удалось подключиться к базе apteka_zdorovie.\n\n"
                f"{e}\n\nПроверьте:\n• запущен ли сервер PostgreSQL;\n"
                "• пароль в строке DB_PASSWORD в начале файла программы.")
            return

        if rows:
            iduser, sn, nm, mn, post = rows[0]
            fio = f"{sn} {nm[0]}."
            if mn:
                fio += f" {mn[0]}."
            self.user = {"iduser": iduser, "fio": fio, "post": post}
            self.destroy()
        else:
            self.attempts -= 1
            if self.attempts <= 0:
                messagebox.showerror("Отказ в доступе",
                                     "Попытки исчерпаны. Программа закрывается.")
                self.destroy()
                sys.exit(0)
            messagebox.showwarning("Ошибка входа",
                                   f"Неверный логин или пароль.\n"
                                   f"Осталось попыток: {self.attempts}")
            self.lbl_state.config(text=f"Осталось попыток: {self.attempts}")

    def on_close(self):
        self.destroy()
        sys.exit(0)

# ------------------------------------------------------------
# Главное окно приложения
# ------------------------------------------------------------
class App(tk.Tk):
    def __init__(self, user):
        super().__init__()
        CURRENT_USER = user
        self.user = user
        self.title("Аптека «Здоровье» — АРМ заведующего аптекой")
        self.geometry("1050x660")
        self.configure(bg="white")
        self.build_header()
        self.build_body()
        self.show_section("purchases")
        self.center()

    def center(self):
        self.update_idletasks()
        w, h = 1050, 660
        x = (self.winfo_screenwidth() - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    # ---------- шапка ----------
    def build_header(self):
        head = tk.Frame(self, bg=C_HEADER, height=56)
        head.pack(fill="x")
        head.pack_propagate(False)
        tk.Label(head, text="АПТЕКА «ЗДОРОВЬЕ»", bg=C_HEADER, fg="white",
                 font=FONT_TITLE).pack(side="left", padx=16)
        tk.Label(head,
                 text=f"{self.user['fio']} — {self.user['post']}",
                 bg=C_HEADER, fg="#CFE8D8", font=FONT_BOLD)\
            .pack(side="right", padx=16)

    # ---------- каркас ----------
    def build_body(self):
        body = tk.Frame(self, bg="white")
        body.pack(fill="both", expand=True)

        nav = tk.Frame(body, bg=C_PANEL, width=190)
        nav.pack(side="left", fill="y")
        nav.pack_propagate(False)

        tk.Label(nav, text="РАЗДЕЛЫ", bg=C_PANEL, fg=C_GREEN_D,
                 font=FONT_BOLD).pack(pady=(14, 6))

        self.nav_buttons = {}
        for key, name in [("purchases", "Закупки"),
                          ("products", "Товары"),
                          ("reports", "Отчёты"),
                          ("admin", "Администрирование")]:
            b = tk.Button(nav, text=name, font=FONT_BOLD, relief="flat",
                          bg=C_PANEL, fg=C_GREEN_D, anchor="w", padx=14,
                          cursor="hand2",
                          activebackground="#D2EADC",
                          command=lambda k=key: self.show_section(k))
            b.pack(fill="x", pady=1, padx=8)
            self.nav_buttons[key] = b

        self.content = tk.Frame(body, bg="white")
        self.content.pack(side="right", fill="both", expand=True)

        self.frames = {}
        self.frames["purchases"] = self.build_purchases()
        self.frames["products"] = self.build_products()
        self.frames["reports"] = self.build_reports()
        self.frames["admin"] = self.build_admin()

    def show_section(self, key):
        for k, f in self.frames.items():
            f.pack_forget()
            self.nav_buttons[k].config(bg=C_PANEL, fg=C_GREEN_D)
        self.frames[key].pack(fill="both", expand=True, padx=12, pady=10)
        self.nav_buttons[key].config(bg="#D2EADC", fg=C_GREEN_D)
        if key == "purchases":
            self.refresh_purchases()
        elif key == "products":
            self.refresh_products()
        elif key == "reports":
            self.refresh_report_journal()

    # ---------- вспомогательные виджеты ----------
    def make_tree(self, parent, columns, widths):
        wrapper = tk.Frame(parent, bg="white")
        style = ttk.Style()
        style.configure("Green.Treeview.Heading",
                        background="#D2EADC", foreground=C_GREEN_D,
                        font=FONT_HEAD, relief="flat")
        style.configure("Green.Treeview", rowheight=24, font=FONT_BASE)
        tree = ttk.Treeview(wrapper, columns=columns, show="headings",
                            style="Green.Treeview")
        for col, w in zip(columns, widths):
            tree.heading(col, text=col)
            tree.column(col, width=w, anchor="w")
        vsb = ttk.Scrollbar(wrapper, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        tree.tag_configure("odd", background=C_ROW)
        tree.tag_configure("even", background=C_ROW2)
        wrapper.pack(fill="both", expand=True)
        return tree

    def make_btn(self, parent, text, cmd, kind="normal"):
        colors = {"normal": (C_HEADER2, "white"),
                  "danger": ("#B23B3B", "white")}
        bg, fg = colors.get(kind, colors["normal"])
        return tk.Button(parent, text=text, font=FONT_BOLD, bg=bg, fg=fg,
                         relief="flat", padx=12, pady=4, cursor="hand2",
                         activebackground=C_GREEN_M if kind == "normal" else "#8F2E2E",
                         command=cmd)

    # ---------- ЗАКУПКИ ----------
    def build_purchases(self):
        f = tk.Frame(self.content, bg="white")
        tk.Label(f, text="Журнал документов «Закупка»", bg="white",
                 fg=C_GREEN_D, font=FONT_TITLE).pack(anchor="w", pady=(0, 8))

        cols = ("ID", "Дата", "Товар", "Кол-во", "Цена закупки", "Сумма", "Поставщик")
        widths = (40, 90, 300, 70, 100, 100, 220)
        self.tree_purch = self.make_tree(f, cols, widths)

        self.lbl_purch_summary = tk.Label(f, text="", bg="white", fg=C_GREEN_M,
                                          font=FONT_BOLD)
        self.lbl_purch_summary.pack(anchor="w", pady=4)

        form = tk.LabelFrame(f, text="Новый документ закупки", bg="white",
                             fg=C_GREEN_D, font=FONT_BOLD)
        form.pack(fill="x", pady=8)

        tk.Label(form, text="Товар:", bg="white", fg=C_GREEN_D, font=FONT_BASE)\
            .grid(row=0, column=0, sticky="w", padx=6, pady=5)
        self.cb_product = ttk.Combobox(form, width=40, state="readonly",
                                       font=FONT_BASE)
        self.cb_product.grid(row=0, column=1, padx=6, pady=5)

        tk.Label(form, text="Кол-во:", bg="white", fg=C_GREEN_D,
                 font=FONT_BASE).grid(row=0, column=2, sticky="w", padx=6)
        self.e_qty = tk.Entry(form, width=8, relief="solid", bd=1)
        self.e_qty.grid(row=0, column=3, padx=6)

        tk.Label(form, text="Закуп. цена:", bg="white", fg=C_GREEN_D,
                 font=FONT_BASE).grid(row=0, column=4, sticky="w", padx=6)
        self.e_price = tk.Entry(form, width=10, relief="solid", bd=1)
        self.e_price.grid(row=0, column=5, padx=6)

        tk.Label(form, text="Поставщик:", bg="white", fg=C_GREEN_D,
                 font=FONT_BASE).grid(row=1, column=0, sticky="w", padx=6)
        self.e_supplier = tk.Entry(form, width=40, relief="solid", bd=1)
        self.e_supplier.grid(row=1, column=1, padx=6, pady=5)

        tk.Label(form, text="Дата:", bg="white", fg=C_GREEN_D,
                 font=FONT_BASE).grid(row=1, column=2, sticky="w", padx=6)
        self.e_date = tk.Entry(form, width=12, relief="solid", bd=1)
        self.e_date.insert(0, datetime.date.today().strftime("%Y-%m-%d"))
        self.e_date.grid(row=1, column=3, padx=6)

        btns = tk.Frame(f, bg="white")
        btns.pack(fill="x", pady=4)
        self.make_btn(btns, "Провести документ", self.do_conduct)\
            .pack(side="left", padx=(0, 8))
        self.make_btn(btns, "Удалить закупку (списать остаток)",
                      self.do_delete_purchase, "danger").pack(side="left")
        self.make_btn(btns, "Обновить", self.refresh_purchases)\
            .pack(side="left", padx=8)
        return f

    def refresh_purchases(self):
        self.tree_purch.delete(*self.tree_purch.get_children())
        rows = db_fetch(
            "SELECT p.idpurchase, p.date, pr.title, p.quantity, p.purchase_price, "
            "p.quantity * p.purchase_price, p.supplier "
            "FROM purchase p LEFT JOIN product pr ON p.idproduct = pr.idproduct "
            "ORDER BY p.date, p.idpurchase")
        total = 0.0
        for i, r in enumerate(rows):
            tag = "odd" if i % 2 else "even"
            self.tree_purch.insert("", "end", values=(
                r[0], r[1], r[2], r[3], fmt_money(r[4]),
                fmt_money(r[5]), r[6] or ""), tags=(tag,))
            total += float(r[5] or 0)
        self.lbl_purch_summary.config(
            text=f"Документов: {len(rows)} | Общая сумма закупок: "
                 f"{fmt_money(total)} руб.")

        # список товаров для формы
        prods = db_fetch(
            "SELECT idproduct, title, purchase_price FROM product ORDER BY title")
        self._prod_map = {f"{t}  (закуп. {fmt_money(pp)} руб.)": (pid, pp)
                          for pid, t, pp in prods}
        self.cb_product["values"] = list(self._prod_map.keys())
        if self._prod_map:
            self.cb_product.current(0)

    def do_conduct(self):
        key = self.cb_product.get()
        if key not in self._prod_map:
            messagebox.showwarning("Закупка", "Выберите товар из списка.")
            return
        try:
            qty = int(self.e_qty.get())
            price = float(self.e_price.get().replace(",", "."))
        except ValueError:
            messagebox.showwarning("Закупка",
                                   "Количество — целое число, цена — число.")
            return
        if qty <= 0 or price < 0:
            messagebox.showwarning("Закупка",
                                   "Количество должно быть больше нуля, "
                                   "цена — не меньше нуля.")
            return
        date = self.e_date.get().strip()
        try:
            datetime.date.fromisoformat(date)
        except ValueError:
            messagebox.showwarning("Закупка",
                                   "Дата в формате ГГГГ-ММ-ДД, например 2026-03-20.")
            return
        pid, _ = self._prod_map[key]
        retail = round(price * MARKUP, 2)
        db_exec(
            "INSERT INTO purchase (idproduct, quantity, purchase_price, date, supplier, iduser) "
            "VALUES (%s, %s, %s, %s, %s, %s)",
            (pid, qty, price, date, self.e_supplier.get().strip() or None,
             self.user["iduser"]))
        db_exec(
            "UPDATE product SET quantity = quantity + %s, retail_price = %s "
            "WHERE idproduct = %s", (qty, retail, pid))
        messagebox.showinfo("Документ проведён",
                            f"Закупка проведена.\nРозничная цена (наценка 32%): "
                            f"{fmt_money(retail)} руб.")
        self.e_qty.delete(0, "end")
        self.e_price.delete(0, "end")
        self.refresh_purchases()

    def do_delete_purchase(self):
        sel = self.tree_purch.selection()
        if not sel:
            messagebox.showwarning("Удаление", "Выберите закупку в журнале.")
            return
        pid = self.tree_purch.item(sel[0], "values")[0]
        row = self.tree_purch.item(sel[0], "values")
        qty = int(row[3])
        if not messagebox.askyesno(
                "Удаление закупки",
                f"Удалить закупку № {pid}? Остаток товара будет уменьшен "
                f"на {qty} шт."):
            return
        product_title = row[2]
        db_exec(
            "UPDATE product SET quantity = GREATEST(quantity - %s, 0) "
            "WHERE idproduct = (SELECT idproduct FROM purchase WHERE idpurchase = %s)",
            (qty, pid))
        db_exec("DELETE FROM purchase WHERE idpurchase = %s", (pid,))
        messagebox.showinfo("Удалено", "Закупка удалена, остаток списан.")
        self.refresh_purchases()

    # ---------- ТОВАРЫ ----------
    def build_products(self):
        f = tk.Frame(self.content, bg="white")
        tk.Label(f, text="Справочник товаров", bg="white", fg=C_GREEN_D,
                 font=FONT_TITLE).pack(anchor="w", pady=(0, 8))

        cols = ("ID", "Наименование", "Производитель", "Закуп. цена",
                "Розн. цена (+32%)", "Остаток")
        widths = (40, 320, 190, 110, 130, 90)
        self.tree_prod = self.make_tree(f, cols, widths)

        self.lbl_prod_summary = tk.Label(f, text="", bg="white", fg=C_GREEN_M,
                                         font=FONT_BOLD)
        self.lbl_prod_summary.pack(anchor="w", pady=4)

        btns = tk.Frame(f, bg="white")
        btns.pack(fill="x", pady=4)
        self.make_btn(btns, "Обновить", self.refresh_products)\
            .pack(side="left", padx=8)
        return f

    def refresh_products(self):
        self.tree_prod.delete(*self.tree_prod.get_children())
        rows = db_fetch(
            "SELECT idproduct, title, manufacturer, purchase_price, "
            "retail_price, quantity FROM product ORDER BY idproduct")
        cnt = 0
        for i, r in enumerate(rows):
            tag = "odd" if i % 2 else "even"
            self.tree_prod.insert("", "end", values=(
                r[0], r[1], r[2], fmt_money(r[3]), fmt_money(r[4]), r[5]),
                tags=(tag,))
            cnt += int(r[5] or 0)
        self.lbl_prod_summary.config(
            text=f"Позиций в справочнике: {len(rows)} | "
                 f"Товаров на остатке: {cnt} уп.")

    def build_reports(self):
        f = tk.Frame(self.content, bg="white")
        tk.Label(f, text="Отчеты", bg="white", fg=C_GREEN_D,
                 font=FONT_TITLE).pack(anchor="w", pady=(0, 8))

        period = tk.Frame(f, bg="white")
        period.pack(fill="x", pady=(0, 6))
        tk.Label(period, text="Период с:", bg="white", fg=C_GREEN_D,
                 font=FONT_BOLD).pack(side="left")
        self.e_from = tk.Entry(period, width=12, relief="solid", bd=1)
        self.e_from.insert(0, "2026-03-01")
        self.e_from.pack(side="left", padx=6)
        tk.Label(period, text="по:", bg="white", fg=C_GREEN_D,
                 font=FONT_BOLD).pack(side="left")
        self.e_to = tk.Entry(period, width=12, relief="solid", bd=1)
        self.e_to.insert(0, "2026-03-31")
        self.e_to.pack(side="left", padx=6)

        btns = tk.Frame(f, bg="white")
        btns.pack(fill="x", pady=4)
        self.make_btn(btns, "Сформировать отчет", self.do_make_report)\
            .pack(side="left", padx=(0, 8))
        self.make_btn(btns, "Печать", self.do_print).pack(side="left", padx=(0, 8))
        self.make_btn(btns, "Сохранить (Excel)", self.do_export).pack(side="left")

        self.lbl_report = tk.Label(f, text="Отчет не сформирован", bg="white",
                                   fg="#9CA3AF", font=FONT_HEAD)
        self.lbl_report.pack(anchor="w", pady=(8, 4))

        cols = ("№", "Наименование", "Поставщик", "Дата", "Кол-во",
                "Цена закупки", "Сумма закупки", "Сумма розницы")
        widths = (36, 260, 170, 85, 60, 95, 105, 105)
        self.tree_report = self.make_tree(f, cols, widths)

        self.lbl_totals = tk.Label(f, text="", bg="white", fg=C_GREEN_M,
                                   font=FONT_BOLD)
        self.lbl_totals.pack(anchor="w", pady=4)

        jf = tk.LabelFrame(f, text="Журнал отчетов", bg="white",
                           fg=C_GREEN_D, font=FONT_BOLD)
        jf.pack(fill="x", pady=8)
        cols2 = ("ID", "Дата регистрации", "Содержание")
        widths2 = (40, 140, 700)
        self.tree_rjournal = self.make_tree(jf, cols2, widths2)
        self.tree_rjournal.configure(height=4)

        jbtns = tk.Frame(jf, bg="white")
        jbtns.pack(fill="x", pady=4)
        self.make_btn(jbtns, "Открыть", self.do_open_report).pack(side="left")
        self.make_btn(jbtns, "Удалить отчет", self.do_delete_report, "danger")\
            .pack(side="left", padx=8)
        tk.Label(jf, text="или двойной клик по строке журнала — открыть отчет",
                 bg="white", fg="#9CA3AF", font=("Segoe UI", 8)).pack(side="right")

        self.current_report = None  # (rows, totals, from, to)
        self.tree_rjournal.bind("<Double-1>",
                                lambda e: self.do_open_report())
        return f

    def refresh_report_journal(self):
        self.tree_rjournal.delete(*self.tree_rjournal.get_children())
        rows = db_fetch(
            "SELECT idreport, registration_date, content FROM report "
            "ORDER BY idreport DESC")
        for i, r in enumerate(rows):
            content = (r[2] or "").replace("\n", " ")
            self.tree_rjournal.insert("", "end", values=(r[0], r[1], content))

    def do_make_report(self):
        d_from, d_to = self.e_from.get().strip(), self.e_to.get().strip()
        try:
            datetime.date.fromisoformat(d_from)
            datetime.date.fromisoformat(d_to)
        except ValueError:
            messagebox.showwarning("Отчет",
                                   "Даты в формате ГГГГ-ММ-ДД, например 2026-03-01.")
            return
        rows = db_fetch(
            "SELECT pr.title, p.supplier, p.date, p.quantity, p.purchase_price, "
            "p.quantity * p.purchase_price, "
            "p.quantity * pr.retail_price "
            "FROM purchase p JOIN product pr ON p.idproduct = pr.idproduct "
            "WHERE p.date BETWEEN %s AND %s ORDER BY p.date, p.idpurchase",
            (d_from, d_to))
        pos_cnt = len(rows)
        qty_sum = sum(int(r[3] or 0) for r in rows)
        s_sum = sum(float(r[5] or 0) for r in rows)
        r_sum = sum(float(r[6] or 0) for r in rows)
        marg = r_sum - s_sum
        totals = (pos_cnt, qty_sum, s_sum, r_sum, marg)

        self.tree_report.delete(*self.tree_report.get_children())
        for i, r in enumerate(rows, 1):
            tag = "odd" if i % 2 else "even"
            self.tree_report.insert("", "end", values=(
                i, r[0], r[1] or "", r[2], r[3], fmt_money(r[4]),
                fmt_money(r[5]), fmt_money(r[6])), tags=(tag,))
        self.lbl_totals.config(
            text=f"Позиций: {pos_cnt} | Закуплено: {qty_sum} уп. | "
                 f"Сумма закупки: {fmt_money(s_sum)} руб. | "
                 f"Сумма розницы: {fmt_money(r_sum)} руб. | "
                 f"Наценка (32%): {fmt_money(marg)} руб.")
        self.lbl_report.config(
            text=f"Отчет по закупкам с {d_from} по {d_to}",
            fg=C_GREEN_D)
        self.current_report = (rows, totals, d_from, d_to)

        content = (f"Период: {d_from} — {d_to}\n"
                   f"Позиций: {pos_cnt} | Закуплено: {qty_sum} уп.\n"
                   f"Сумма закупки: {fmt_money(s_sum)} руб. | "
                   f"Сумма розницы: {fmt_money(r_sum)} руб. | "
                   f"Наценка: {fmt_money(marg)} руб.")
        db_exec(
            "INSERT INTO report (registration_date, content, iduser) "
            "VALUES (%s, %s, %s)",
            (datetime.date.today().isoformat(), content, self.user["iduser"]))
        self.refresh_report_journal()
        messagebox.showinfo("Отчет сформирован",
                            f"Отчет за период {d_from} — {d_to} сформирован "
                            f"и сохранен в журнал отчетов (таблица report).")

    def _selected_period_from_journal(self):
        sel = self.tree_rjournal.selection()
        if not sel:
            return None
        rid = self.tree_rjournal.item(sel[0], "values")[0]
        rows = db_fetch(
            "SELECT content FROM report WHERE idreport = %s", (rid,))
        if not rows:
            return None
        content = rows[0][0] or ""
        m = re.search(r"Период:\s*(\d{4}-\d{2}-\d{2})\s*—\s*(\d{4}-\d{2}-\d{2})",
                      content)
        if not m:
            return None
        return rid, content, m.group(1), m.group(2)

    def _load_report_data(self, d_from, d_to):
        rows = db_fetch(
            "SELECT pr.title, p.supplier, p.date, p.quantity, p.purchase_price, "
            "p.quantity * p.purchase_price, "
            "p.quantity * pr.retail_price "
            "FROM purchase p JOIN product pr ON p.idproduct = pr.idproduct "
            "WHERE p.date BETWEEN %s AND %s ORDER BY p.date, p.idpurchase",
            (d_from, d_to))
        pos_cnt = len(rows)
        qty_sum = sum(int(r[3] or 0) for r in rows)
        s_sum = sum(float(r[5] or 0) for r in rows)
        r_sum = sum(float(r[6] or 0) for r in rows)
        marg = r_sum - s_sum
        return rows, (pos_cnt, qty_sum, s_sum, r_sum, marg)

    def do_open_report(self):
        info = self._selected_period_from_journal()
        if not info:
            messagebox.showwarning("Журнал отчетов",
                                   "Выберите отчет в журнале (строку с периодом).")
            return
        rid, content, d_from, d_to = info
        self.e_from.delete(0, "end"); self.e_from.insert(0, d_from)
        self.e_to.delete(0, "end"); self.e_to.insert(0, d_to)
        rows, totals = self._load_report_data(d_from, d_to)
        self.tree_report.delete(*self.tree_report.get_children())
        for i, r in enumerate(rows, 1):
            tag = "odd" if i % 2 else "even"
            self.tree_report.insert("", "end", values=(
                i, r[0], r[1] or "", r[2], r[3], fmt_money(r[4]),
                fmt_money(r[5]), fmt_money(r[6])), tags=(tag,))
        pos_cnt, qty_sum, s_sum, r_sum, marg = totals
        self.lbl_totals.config(
            text=f"Позиций: {pos_cnt} | Закуплено: {qty_sum} уп. | "
                 f"Сумма закупки: {fmt_money(s_sum)} руб. | "
                 f"Сумма розницы: {fmt_money(r_sum)} руб. | "
                 f"Наценка (32%): {fmt_money(marg)} руб.")
        self.lbl_report.config(
            text=f"Отчет № {rid} от {rid} (период {d_from} — {d_to})",
            fg=C_GREEN_D)
        self.current_report = (rows, totals, d_from, d_to)

    def do_delete_report(self):
        sel = self.tree_rjournal.selection()
        if not sel:
            messagebox.showwarning("Удаление", "Выберите отчет в журнале.")
            return
        rid = self.tree_rjournal.item(sel[0], "values")[0]
        if not messagebox.askyesno("Удаление отчета",
                                   f"Удалить отчет № {rid} из журнала?"):
            return
        db_exec("DELETE FROM report WHERE idreport = %s", (rid,))
        self.refresh_report_journal()
        messagebox.showinfo("Удалено", "Отчет удален из журнала.")

    def do_print(self):
        if not self.current_report:
            messagebox.showwarning("Печать", "Сначала сформируйте отчет.")
            return
        printers = check_printers()
        if printers is not None and not printers:
            messagebox.showerror(
                "Не удалось напечатать",
                "Подключенных принтеров не обнаружено.\n\n"
                "Подключите принтер:\n"
                "Пуск → Параметры → Bluetooth и устройства → "
                "Принтеры и сканеры → Добавить принтер.")
            return
        rows, totals, d_from, d_to = self.current_report
        html = build_report_html(rows, totals, d_from, d_to, self.user["fio"])
        path = os.path.join(tempfile.gettempdir(), "otchet_apteka.html")
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(html)
        if printers is None:
            # список принтеров получить не удалось — открываем в браузере
            webbrowser.open("file:///" + path.replace("\\", "/"))
            messagebox.showinfo("Печать",
                                "Отчет открыт в браузере — нажмите Ctrl+P "
                                "для печати.")
            return
        try:
            subprocess.run(["rundll32", "mshtml.dll,PrintHTML", path],
                           check=False, timeout=60)
        except Exception:
            webbrowser.open("file:///" + path.replace("\\", "/"))
            messagebox.showinfo("Печать",
                                "Отчет открыт в браузере — нажмите Ctrl+P "
                                "для печати.")

    def do_export(self):
        if not self.current_report:
            messagebox.showwarning("Экспорт", "Сначала сформируйте отчет.")
            return
        if openpyxl is None:
            messagebox.showerror("Экспорт",
                                 "Не установлена библиотека openpyxl.\n"
                                 "Выполните: pip install openpyxl")
            return
        rows, totals, d_from, d_to = self.current_report
        default_dir = os.path.join(os.path.expanduser("~"), "Desktop")
        if not os.path.isdir(default_dir):
            default_dir = os.path.expanduser("~")
        fname = filedialog.asksaveasfilename(
            initialdir=default_dir,
            initialfile=f"Отчет_закупки_{d_from}_{d_to}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Книга Excel", "*.xlsx")])
        if not fname:
            return
        pos_cnt, qty_sum, s_sum, r_sum, marg = totals
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Отчет"

        thin = Side(style="thin", color="9BBFA7")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        head_fill = PatternFill("solid", fgColor="D2EADC")
        head_font = Font(bold=True, color="14532D")
        center = Alignment(horizontal="center", vertical="center", wrap_text=True)

        ws.merge_cells("A1:H1")
        c = ws["A1"]
        c.value = "Аптека «Здоровье» — отчет по закупкам"
        c.font = Font(bold=True, size=14, color="14532D")
        c.alignment = center
        ws.merge_cells("A2:H2")
        c = ws["A2"]
        c.value = f"Период: с {d_from} по {d_to}"
        c.alignment = center
        ws.row_dimensions[1].height = 24

        headers = ["№", "Наименование", "Поставщик", "Дата", "Кол-во",
                   "Цена закупки", "Сумма закупки", "Сумма розницы"]
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=4, column=col, value=h)
            cell.font = head_font
            cell.fill = head_fill
            cell.alignment = center
            cell.border = border

        r = 5
        for i, (title, supplier, date, qty, price, ssum, rsum) in enumerate(rows, 1):
            vals = [i, title, supplier or "", date, qty,
                    float(price), float(ssum), float(rsum)]
            for col, v in enumerate(vals, 1):
                cell = ws.cell(row=r, column=col, value=v)
                cell.border = border
                if col >= 6:
                    cell.number_format = "#,##0.00"
                if col in (1, 4, 5):
                    cell.alignment = center
            r += 1

        total_vals = ["ИТОГО", f"позиций: {pos_cnt}", "", "", qty_sum,
                      "", float(s_sum), float(r_sum)]
        for col, v in enumerate(total_vals, 1):
            cell = ws.cell(row=r, column=col, value=v)
            cell.font = Font(bold=True, color="14532D")
            cell.fill = head_fill
            cell.border = border
            if col in (7, 8):
                cell.number_format = "#,##0.00"
        r += 2
        ws.cell(row=r, column=1,
                value=f"Наценка 32%: {fmt_money(marg)} руб.").font = Font(bold=True)
        r += 2
        ws.cell(row=r, column=1,
                value=f"Составил: {self.user['fio']} (заведующий аптекой)")
        ws.cell(row=r + 1, column=1,
                value=f"Дата: {datetime.date.today().strftime('%d.%m.%Y')}")

        widths = [5, 42, 24, 12, 8, 13, 14, 14]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

        try:
            wb.save(fname)
        except PermissionError:
            messagebox.showerror("Экспорт",
                                 "Файл занят (открыт в Excel). "
                                 "Закройте его и повторите сохранение.")
            return
        messagebox.showinfo("Отчет сохранен", f"Файл сохранен:\n{fname}")

    # ---------- АДМИНИСТРИРОВАНИЕ ----------
    def build_admin(self):
        f = tk.Frame(self.content, bg="white")
        tk.Label(f, text="Администрирование", bg="white", fg=C_GREEN_D,
                 font=FONT_TITLE).pack(anchor="w", pady=(0, 8))

        card = tk.LabelFrame(f, text="Учетная запись заведующего", bg="white",
                             fg=C_GREEN_D, font=FONT_BOLD)
        card.pack(fill="x")
        rows = db_fetch(
            "SELECT surname, name, middle_name, login, p.title "
            "FROM \"user\" u JOIN post p ON u.idpost = p.idpost "
            "WHERE u.iduser = %s", (self.user["iduser"],))
        if rows:
            sn, nm, mn, login, post = rows[0]
            info = (f"ФИО: {sn} {nm} {mn or ''}\n"
                    f"Логин: {login}\nДолжность: {post}")
        else:
            info = "Запись не найдена в базе."
        tk.Label(card, text=info, bg="white", fg="#333333",
                 font=FONT_BASE, justify="left").pack(anchor="w", padx=12, pady=8)

        pw = tk.LabelFrame(f, text="Смена пароля", bg="white",
                           fg=C_GREEN_D, font=FONT_BOLD)
        pw.pack(fill="x", pady=8)
        tk.Label(pw, text="Новый пароль:", bg="white", fg=C_GREEN_D,
                 font=FONT_BASE).pack(side="left", padx=6, pady=8)
        self.e_newpass = tk.Entry(pw, width=24, show="•",
                                  relief="solid", bd=1)
        self.e_newpass.pack(side="left", padx=6)
        self.make_btn(pw, "Сменить пароль", self.do_change_pass)\
            .pack(side="left", padx=6)

        info2 = tk.LabelFrame(f, text="О программе", bg="white",
                              fg=C_GREEN_D, font=FONT_BOLD)
        info2.pack(fill="x", pady=8)
        tk.Label(info2,
                 text="АРМ заведующего аптекой «Здоровье».\n"
                      "СУБД: PostgreSQL, база apteka_zdorovie.\n"
                      "Таблицы: post, \"user\", product, purchase, report.\n"
                      "Наценка при формировании розничной цены — 32%.",
                 bg="white", fg="#333333", font=FONT_BASE,
                 justify="left").pack(anchor="w", padx=12, pady=8)
        return f

    def do_change_pass(self):
        new = self.e_newpass.get().strip()
        if len(new) < 4:
            messagebox.showwarning("Пароль",
                                   "Пароль должен быть не короче 4 символов.")
            return
        db_exec('UPDATE "user" SET password = %s WHERE iduser = %s',
                (new, self.user["iduser"]))
        self.e_newpass.delete(0, "end")
        messagebox.showinfo("Пароль изменен",
                            "Новый пароль сохранен в базе. "
                            "Он будет запрошен при следующем входе.")

# ------------------------------------------------------------
# Запуск
# ------------------------------------------------------------
def main():
    # проверка подключения до открытия окна входа
    try:
        ensure_seed()
    except OperationalError as e:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(
            "Нет подключения к БД",
            "Не удалось подключиться к базе apteka_zdorovie.\n\n"
            f"{e}\n\nПроверьте:\n"
            "1) запущен ли сервер PostgreSQL (pgAdmin открывается?);\n"
            "2) правильно ли указаны имя базы, пользователь и пароль\n"
            "    в строках DB_* в начале файла программы;\n"
            "3) установлена ли библиотека: pip install psycopg2-binary")
        sys.exit(1)

    login = LoginWindow()
    login.mainloop()
    if not getattr(login, "user", None):
        return
    app = App(login.user)
    app.mainloop()

if __name__ == "__main__":
    main()

