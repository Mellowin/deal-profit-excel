import csv
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path
import sys

# --- Определяем папку, где лежит программа (важно для EXE) ---
def get_base_dir() -> Path:
    # Если это EXE (PyInstaller)
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    # Если это обычный .py
    return Path(__file__).resolve().parent


BASE_DIR = get_base_dir()
CSV_FILE = BASE_DIR / "deals.csv"
REPORT_FILE = BASE_DIR / "deals_report.xlsx"


def init_csv():
    """Создаёт CSV с заголовками (Excel-friendly: ; + UTF-8 BOM)."""
    if CSV_FILE.exists():
        return
    with open(CSV_FILE, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerow([
            "datetime", "name", "currency", "rate_uah_to_usd",
            "deal_price", "commission_percent", "commission_value",
            "expenses", "profit", "profit_usd", "note"
        ])


def safe_float(value: str) -> float:
    """Преобразует строку в float (поддерживает запятую)."""
    s = value.strip().replace(",", ".")
    if s == "":
        raise ValueError("Поле не может быть пустым.")
    return float(s)


class DealProfitApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Deal Profit Calculator (GUI)")
        self.root.geometry("650x560")
        self.root.minsize(650, 560)

        init_csv()

        self.name_var = tk.StringVar(value="")
        self.currency_var = tk.StringVar(value="USD")
        self.rate_var = tk.StringVar(value="40")
        self.deal_price_var = tk.StringVar(value="")
        self.commission_percent_var = tk.StringVar(value="3")
        self.expenses_var = tk.StringVar(value="0")
        self.note_var = tk.StringVar(value="")
        self.result_var = tk.StringVar(value="Заполните поля и нажмите «Посчитать».")

        self._build_ui()
        self._sync_rate_state()

        # Тест №2: по умолчанию "Сохранить" выключена
        self.save_btn.config(state="disabled")

    def _build_ui(self):
        pad = {"padx": 10, "pady": 6}

        ttk.Label(self.root, text="Deal Profit Calculator", font=("Segoe UI", 16, "bold")).pack(pady=10)

        main = ttk.Frame(self.root)
        main.pack(fill="both", expand=True, padx=12, pady=6)

        # Имя
        row1 = ttk.Frame(main); row1.pack(fill="x", **pad)
        ttk.Label(row1, text="Ваше имя:").pack(side="left")
        ttk.Entry(row1, textvariable=self.name_var, width=30).pack(side="left", padx=10)

        # Валюта
        row2 = ttk.Frame(main); row2.pack(fill="x", **pad)
        ttk.Label(row2, text="Валюта:").pack(side="left")
        currency_box = ttk.Combobox(row2, textvariable=self.currency_var, values=["USD", "UAH"], state="readonly", width=10)
        currency_box.pack(side="left", padx=10)
        currency_box.bind("<<ComboboxSelected>>", lambda e: self._sync_rate_state())

        # Курс
        row3 = ttk.Frame(main); row3.pack(fill="x", **pad)
        ttk.Label(row3, text="Курс UAH → USD (только для UAH):").pack(side="left")
        self.rate_entry = ttk.Entry(row3, textvariable=self.rate_var, width=12)
        self.rate_entry.pack(side="left", padx=10)

        # Сумма сделки
        row4 = ttk.Frame(main); row4.pack(fill="x", **pad)
        ttk.Label(row4, text="Сумма сделки:").pack(side="left")
        ttk.Entry(row4, textvariable=self.deal_price_var, width=18).pack(side="left", padx=10)

        # Комиссия %
        row5 = ttk.Frame(main); row5.pack(fill="x", **pad)
        ttk.Label(row5, text="Комиссия (%):").pack(side="left")
        ttk.Entry(row5, textvariable=self.commission_percent_var, width=18).pack(side="left", padx=10)

        # Расходы
        row6 = ttk.Frame(main); row6.pack(fill="x", **pad)
        ttk.Label(row6, text="Расходы:").pack(side="left")
        ttk.Entry(row6, textvariable=self.expenses_var, width=18).pack(side="left", padx=10)

        # Комментарий
        row7 = ttk.Frame(main); row7.pack(fill="x", **pad)
        ttk.Label(row7, text="Комментарий (адрес/клиент):").pack(side="left")
        ttk.Entry(row7, textvariable=self.note_var, width=45).pack(side="left", padx=10)

        # Кнопки 1 ряд
        row_btn1 = ttk.Frame(main)
        row_btn1.pack(fill="x", pady=12, padx=10)

        ttk.Button(row_btn1, text="Посчитать", command=self.calculate).pack(side="left")

        self.save_btn = ttk.Button(row_btn1, text="Сохранить в CSV", command=self.save)
        self.save_btn.pack(side="left", padx=10)

        ttk.Button(row_btn1, text="Очистить", command=self.clear).pack(side="left", padx=10)

        # Кнопки 2 ряд (отчёт)
        row_btn2 = ttk.Frame(main)
        row_btn2.pack(fill="x", pady=(0, 10), padx=10)

        ttk.Button(row_btn2, text="Сделать Excel-отчёт (.xlsx)", command=self.export_excel).pack(side="left")

        # Результат
        result_frame = ttk.LabelFrame(main, text="Результат")
        result_frame.pack(fill="both", expand=True, padx=10, pady=10)

        ttk.Label(result_frame, textvariable=self.result_var, justify="left", font=("Consolas", 11)).pack(anchor="w", padx=10, pady=10)

        self.status = ttk.Label(self.root, text=f"Файлы: {CSV_FILE.name} / {REPORT_FILE.name}", anchor="w")
        self.status.pack(fill="x", padx=10, pady=(0, 8))

    def _sync_rate_state(self):
        self.rate_entry.config(state="normal" if self.currency_var.get() == "UAH" else "disabled")

    def _validate(self):
        name = self.name_var.get().strip() or "Пользователь"
        currency = self.currency_var.get().strip().upper()
        if currency not in ("USD", "UAH"):
            raise ValueError("Валюта должна быть USD или UAH.")

        rate = ""
        rate_num = 1.0
        if currency == "UAH":
            rate_num = safe_float(self.rate_var.get())
            if rate_num <= 0:
                raise ValueError("Курс должен быть > 0.")
            rate = rate_num  # число в CSV

        deal_price = safe_float(self.deal_price_var.get())
        commission_percent = safe_float(self.commission_percent_var.get())
        expenses = safe_float(self.expenses_var.get())

        if deal_price < 0 or commission_percent < 0 or expenses < 0:
            raise ValueError("Числа должны быть >= 0.")

        note = self.note_var.get().strip()
        return name, currency, rate, rate_num, deal_price, commission_percent, expenses, note

    def calculate(self):
        try:
            name, currency, rate, rate_num, deal_price, commission_percent, expenses, note = self._validate()

            commission_value = deal_price * commission_percent / 100.0
            profit = commission_value - expenses
            profit_usd = (profit / rate_num) if currency == "UAH" else profit
            sign = "✅ В плюсе" if profit >= 0 else "❌ В минусе"

            self._last_calc = {
                "datetime": datetime.now().isoformat(timespec="seconds"),
                "name": name,
                "currency": currency,
                "rate": rate,
                "deal_price": deal_price,
                "commission_percent": commission_percent,
                "commission_value": commission_value,
                "expenses": expenses,
                "profit": profit,
                "profit_usd": profit_usd,
                "note": note
            }

            self.result_var.set(
                f"Имя: {name}\n"
                f"Валюта: {currency}\n"
                f"Курс UAH→USD: {rate if currency=='UAH' else '—'}\n\n"
                f"Сумма сделки: {deal_price} {currency}\n"
                f"Комиссия: {commission_percent}% = {commission_value:.2f} {currency}\n"
                f"Расходы: {expenses:.2f} {currency}\n"
                f"Прибыль: {profit:.2f} {currency}\n"
                f"Эквивалент в USD: {profit_usd:.2f} $\n\n"
                f"{sign}"
            )

            # Тест №2: включаем "Сохранить" только после успешного расчёта
            self.save_btn.config(state="normal")

        except Exception as e:
            messagebox.showerror("Ошибка", str(e))

    def save(self):
        try:
            if not hasattr(self, "_last_calc"):
                raise ValueError("Сначала нажмите «Посчитать».")

            d = self._last_calc

            with open(CSV_FILE, "a", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f, delimiter=";")
                writer.writerow([
                    d["datetime"], d["name"], d["currency"], d["rate"],
                    d["deal_price"], d["commission_percent"], f"{d['commission_value']:.2f}",
                    f"{d['expenses']:.2f}", f"{d['profit']:.2f}", f"{d['profit_usd']:.2f}",
                    d["note"]
                ])

            self.status.config(text=f"Сохранено ✅  {CSV_FILE.name} | Можно сделать отчёт: {REPORT_FILE.name}")
            messagebox.showinfo("Готово", f"Сделка сохранена в {CSV_FILE.name}")

        except Exception as e:
            messagebox.showerror("Ошибка", str(e))

    def clear(self):
        self.deal_price_var.set("")
        self.expenses_var.set("0")
        self.note_var.set("")
        self.result_var.set("Заполните поля и нажмите «Посчитать».")

        if hasattr(self, "_last_calc"):
            delattr(self, "_last_calc")

        # Тест №2: выключаем "Сохранить"
        self.save_btn.config(state="disabled")

    def export_excel(self):
        """Обновляет (или создаёт) deals_report.xlsx, не ломая оформление клиента, и открывает файл."""
        try:
            import os
            from openpyxl import load_workbook, Workbook
            from copy import copy

            if not CSV_FILE.exists():
                raise ValueError(f"Файл {CSV_FILE.name} не найден. Сначала сохраните хотя бы одну сделку.")

            # Читаем CSV
            with open(CSV_FILE, "r", encoding="utf-8-sig", newline="") as f:
                reader = csv.reader(f, delimiter=";")
                rows = list(reader)

            if len(rows) < 2:
                raise ValueError("В CSV нет данных. Сначала сохраните хотя бы одну сделку.")

            headers = rows[0]
            data_rows = rows[1:]

            # Если отчёта нет — создаём базовый
            if not REPORT_FILE.exists():
                wb = Workbook()
                ws = wb.active
                ws.title = "Deals"
                ws.append(headers)
                for r in data_rows:
                    ws.append(r)

                try:
                    wb.save(REPORT_FILE)
                except PermissionError:
                    raise ValueError(f"Не могу создать {REPORT_FILE.name}. Закройте Excel и попробуйте снова.")

                os.startfile(REPORT_FILE)
                messagebox.showinfo(
                    "Готово",
                    f"Отчёт создан и открыт: {REPORT_FILE.name}\n"
                    f"Можете навести красоту, сохранить — и дальше она будет сохраняться."
                )
                return

            # Если отчёт есть — обновляем данные, не трогая оформление
            try:
                wb = load_workbook(REPORT_FILE)
            except PermissionError:
                raise ValueError(f"Закройте {REPORT_FILE.name} в Excel и нажмите кнопку ещё раз.")

            ws = wb["Deals"] if "Deals" in wb.sheetnames else wb.active

            # Если почему-то шапки нет — добавим
            if ws.max_row < 1:
                ws.append(headers)

           # --- Шаблон стиля: берём строку 2 (клиент оформил её как хочет) ---
            template = None
            if ws.max_row >= 2:
                template = []
                for col in range(1, len(headers) + 1):
                    c = ws.cell(row=2, column=col)
                    template.append({
                        "font": copy(c.font),
                        "fill": copy(c.fill),
                        "border": copy(c.border),
                        "alignment": copy(c.alignment),
                        "number_format": c.number_format,
                        "protection": copy(c.protection),
                    })

            # --- 1) Чистим старые значения, но не трогаем оформление ---
            max_existing = ws.max_row
            for r in range(2, max_existing + 1):
                for col in range(1, len(headers) + 1):
                    ws.cell(row=r, column=col).value = None

            # --- 2) Если данных больше, чем строк — добавляем строки и применяем стиль ---
            need_rows = len(data_rows)
            have_rows = max_existing - 1

            if need_rows > have_rows:
                for _ in range(need_rows - have_rows):
                    ws.append([None] * len(headers))
                    new_r = ws.max_row
                    if template is not None:
                        for col in range(1, len(headers) + 1):
                            cell = ws.cell(row=new_r, column=col)
                            st = template[col - 1]
                            cell.font = copy(st["font"])
                            cell.fill = copy(st["fill"])
                            cell.border = copy(st["border"])
                            cell.alignment = copy(st["alignment"])
                            cell.number_format = st["number_format"]
                            cell.protection = copy(st["protection"])

            # --- 3) Записываем актуальные данные в строки 2.. ---
            for i, row in enumerate(data_rows, start=2):
                for col, val in enumerate(row, start=1):
                    ws.cell(row=i, column=col).value = val
            try:
                wb.save(REPORT_FILE)
            except PermissionError:
                raise ValueError(f"Отчёт открыт в Excel.\nЗакройте {REPORT_FILE.name} и нажмите кнопку ещё раз.")

            # Открываем отчёт
            os.startfile(REPORT_FILE)
            self.status.config(text=f"Отчёт обновлён ✅  {REPORT_FILE.name}")
            messagebox.showinfo("Готово", f"Отчёт обновлён и открыт: {REPORT_FILE.name}")

        except Exception as e:
            messagebox.showerror("Ошибка", str(e))


def main():
    root = tk.Tk()
    try:
        style = ttk.Style()
        style.theme_use("vista")
    except Exception:
        pass

    DealProfitApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
