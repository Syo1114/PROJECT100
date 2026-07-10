import json
import shutil
import traceback
from datetime import datetime

import tkinter as tk
from tkinter import ttk, messagebox

import openpyxl

from config import (
    APP_DIR,
    OUTPUT_DIR,
    FAVORITES_FILE,
    PRICE_MASTER_FILE,
    TAX_RATE,
    STAFF_LIST,
    CUSTOMER_LIST,
    UNIT_LIST,
    PART_LIST,
    SPEC_LIST,
    PART_SPEC_MASTER,
    DETAIL_TEMPLATES,
)
from utils import (
    to_halfwidth_text,
    find_template_file,
    to_float,
    yen,
    estimate_no,
    clean_filename,
)
from excel_helpers import (
    top_left_cell,
    write_value,
    clear_value,
    pick_sheet,
)


class App:
    def __init__(self, root):
        self.root = root
        self.root.title("PROJECT100 Ver2 Build019")
        self.root.geometry("1380x800")
        self.rows = []
        self.favorites = self.load_favorites()
        self.price_master = self.load_price_master()

        self.create_top()
        self.create_input_support()
        self.create_rows()
        self.create_total()
        self.add_row()

    def load_favorites(self):
        if not FAVORITES_FILE.exists():
            return []

        try:
            data = json.loads(FAVORITES_FILE.read_text(encoding="utf-8"))
            return data if isinstance(data, list) else []
        except (OSError, json.JSONDecodeError):
            return []

    def save_favorites(self):
        try:
            FAVORITES_FILE.write_text(
                json.dumps(self.favorites, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        except OSError as error:
            messagebox.showerror(
                "保存ｴﾗｰ",
                f"お気に入りを保存できませんでした。\n\n{error}",
            )

    def open_spec_selector(self, data):
        part = to_halfwidth_text(data["part"].get().strip())

        if not part:
            messagebox.showwarning(
                "確認",
                "先に部位を選択してください。",
            )
            return

        window = tk.Toplevel(self.root)
        window.title("仕様を複数選択")
        window.transient(self.root)
        window.grab_set()
        window.geometry("980x560")
        window.minsize(860, 500)

        recommended_specs = PART_SPEC_MASTER.get(part, SPEC_LIST)

        current = {
            item.strip()
            for item in data["spec"].get().split("/")
            if item.strip()
        }

        show_all = tk.BooleanVar(value=False)
        search_text = tk.StringVar()
        variables = {}

        # 上部固定
        top_frame = ttk.Frame(window)
        top_frame.pack(fill="x", padx=14, pady=(12, 6))

        ttk.Label(
            top_frame,
            text=f"部位：{part}",
            font=("Yu Gothic", 11, "bold"),
        ).pack(side="left")

        ttk.Checkbutton(
            top_frame,
            text="全仕様を表示",
            variable=show_all,
        ).pack(side="right")

        search_frame = ttk.Frame(window)
        search_frame.pack(fill="x", padx=14, pady=(0, 8))

        ttk.Label(
            search_frame,
            text="検索",
        ).pack(side="left", padx=(0, 6))

        search_entry = ttk.Entry(
            search_frame,
            textvariable=search_text,
            width=32,
        )
        search_entry.pack(side="left")

        ttk.Label(
            search_frame,
            text="文字を入力すると候補を絞り込みます。",
        ).pack(side="left", padx=10)

        # 中央
        center_frame = ttk.Frame(window)
        center_frame.pack(fill="both", expand=True, padx=14, pady=(0, 8))

        # 左：候補一覧
        left_frame = ttk.LabelFrame(center_frame, text="仕様候補")
        left_frame.pack(side="left", fill="both", expand=True, padx=(0, 8))

        canvas = tk.Canvas(left_frame, highlightthickness=0)
        scrollbar = ttk.Scrollbar(
            left_frame,
            orient="vertical",
            command=canvas.yview,
        )
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True, padx=(8, 0), pady=8)
        scrollbar.pack(side="right", fill="y", padx=(0, 8), pady=8)

        check_frame = ttk.Frame(canvas)
        canvas_window = canvas.create_window(
            (0, 0),
            window=check_frame,
            anchor="nw",
        )

        def update_scroll_region(_event=None):
            canvas.configure(scrollregion=canvas.bbox("all"))

        def resize_inner(event):
            canvas.itemconfigure(canvas_window, width=event.width)

        check_frame.bind("<Configure>", update_scroll_region)
        canvas.bind("<Configure>", resize_inner)

        # 右：選択中プレビュー
        preview_frame = ttk.LabelFrame(center_frame, text="選択中")
        preview_frame.pack(side="right", fill="y", padx=(8, 0))

        preview_list = tk.Listbox(
            preview_frame,
            width=38,
            height=18,
            activestyle="none",
        )
        preview_list.pack(fill="both", expand=True, padx=8, pady=(8, 4))

        preview_text = tk.StringVar()
        ttk.Label(
            preview_frame,
            text="連結結果",
            font=("Yu Gothic", 9, "bold"),
        ).pack(anchor="w", padx=8, pady=(4, 2))

        preview_entry = ttk.Entry(
            preview_frame,
            textvariable=preview_text,
            state="readonly",
            width=42,
        )
        preview_entry.pack(fill="x", padx=8, pady=(0, 8))

        def update_preview(*_args):
            selected = [
                spec
                for spec in SPEC_LIST
                if spec in variables and variables[spec].get()
            ]

            preview_list.delete(0, tk.END)
            for spec in selected:
                preview_list.insert(tk.END, spec)

            preview_text.set("/".join(selected))

        def rebuild_checks(*_args):
            selected_now = {
                spec
                for spec, variable in variables.items()
                if variable.get()
            }
            selected_now.update(current)

            for child in check_frame.winfo_children():
                child.destroy()

            base_specs = SPEC_LIST if show_all.get() else recommended_specs
            keyword = to_halfwidth_text(search_text.get().strip()).lower()

            if keyword:
                display_specs = [
                    spec
                    for spec in base_specs
                    if keyword in to_halfwidth_text(spec).lower()
                ]
            else:
                display_specs = list(base_specs)

            old_states = {
                spec: spec in selected_now
                for spec in SPEC_LIST
            }

            variables.clear()

            if not display_specs:
                ttk.Label(
                    check_frame,
                    text="該当する仕様がありません。",
                ).grid(row=0, column=0, sticky="w", padx=4, pady=8)
                update_preview()
                return

            for index, spec in enumerate(display_specs):
                variable = tk.BooleanVar(value=old_states.get(spec, False))
                variables[spec] = variable
                variable.trace_add("write", update_preview)

                row = index // 2
                column = index % 2

                ttk.Checkbutton(
                    check_frame,
                    text=spec,
                    variable=variable,
                ).grid(
                    row=row,
                    column=column,
                    sticky="w",
                    padx=(4, 28),
                    pady=7,
                )

            check_frame.columnconfigure(0, weight=1)
            check_frame.columnconfigure(1, weight=1)

            update_scroll_region()
            update_preview()

        # 下部固定
        button_frame = ttk.Frame(window)
        button_frame.pack(fill="x", padx=14, pady=(0, 12))

        def clear_selection():
            for variable in variables.values():
                variable.set(False)
            update_preview()

        def apply_selection():
            selected = [
                spec
                for spec in SPEC_LIST
                if spec in variables and variables[spec].get()
            ]
            data["spec"].set("/".join(selected))
            self.auto_fill_price(data)
            window.destroy()

        ttk.Button(
            button_frame,
            text="反映",
            width=12,
            command=apply_selection,
        ).pack(side="right", padx=(6, 0))

        ttk.Button(
            button_frame,
            text="ｷｬﾝｾﾙ",
            width=12,
            command=window.destroy,
        ).pack(side="right")

        ttk.Button(
            button_frame,
            text="選択解除",
            width=12,
            command=clear_selection,
        ).pack(side="left")

        show_all.trace_add("write", rebuild_checks)
        search_text.trace_add("write", rebuild_checks)

        rebuild_checks()
        search_entry.focus_set()

        window.update_idletasks()
        x = self.root.winfo_rootx() + max(
            (self.root.winfo_width() - window.winfo_width()) // 2,
            0,
        )
        y = self.root.winfo_rooty() + max(
            (self.root.winfo_height() - window.winfo_height()) // 2,
            0,
        )
        window.geometry(f"+{x}+{y}")


    def load_price_master(self):
        if not PRICE_MASTER_FILE.exists():
            return {}

        try:
            data = json.loads(
                PRICE_MASTER_FILE.read_text(encoding="utf-8")
            )
            return data if isinstance(data, dict) else {}
        except (OSError, json.JSONDecodeError):
            return {}

    def save_price_master(self):
        try:
            PRICE_MASTER_FILE.write_text(
                json.dumps(
                    self.price_master,
                    ensure_ascii=False,
                    indent=2,
                    sort_keys=True,
                ),
                encoding="utf-8",
            )
            self.update_price_master_count()
        except OSError as error:
            messagebox.showerror(
                "保存ｴﾗｰ",
                f"単価ﾏｽﾀを保存できませんでした。\n\n{error}",
            )

    def price_master_key(self, part, spec, unit):
        return "｜".join([
            to_halfwidth_text(part).strip(),
            to_halfwidth_text(spec).strip(),
            to_halfwidth_text(unit).strip(),
        ])

    def update_price_master_count(self):
        if hasattr(self, "price_master_count_label"):
            self.price_master_count_label.config(
                text=f"単価ﾏｽﾀ：{len(self.price_master)}件"
            )

    def register_price(self, data):
        part = to_halfwidth_text(data["part"].get().strip())
        spec = to_halfwidth_text(data["spec"].get().strip())
        unit = to_halfwidth_text(data["unit"].get().strip())
        price = to_float(data["price"].get())

        if not part:
            messagebox.showwarning("確認", "部位を入力してください。")
            return
        if not spec:
            messagebox.showwarning("確認", "仕様を入力してください。")
            return
        if not unit:
            messagebox.showwarning("確認", "単位を選択してください。")
            return
        if price <= 0:
            messagebox.showwarning(
                "確認",
                "0円より大きい単価を入力してください。",
            )
            return

        key = self.price_master_key(part, spec, unit)
        old_price = self.price_master.get(key)

        if old_price is not None and float(old_price) != price:
            overwrite = messagebox.askyesno(
                "単価ﾏｽﾀ更新",
                f"登録済み単価：{yen(old_price)}円\n"
                f"新しい単価：{yen(price)}円\n\n"
                "新しい単価へ更新しますか？",
            )
            if not overwrite:
                return

        self.price_master[key] = price
        self.save_price_master()

        messagebox.showinfo(
            "単価ﾏｽﾀ",
            f"単価を登録しました。\n\n"
            f"{part}\n{spec}\n{unit}　{yen(price)}円",
        )

    def auto_fill_price(self, data, show_message=False):
        part = to_halfwidth_text(data["part"].get().strip())
        spec = to_halfwidth_text(data["spec"].get().strip())
        unit = to_halfwidth_text(data["unit"].get().strip())

        if not part or not spec or not unit:
            return False

        key = self.price_master_key(part, spec, unit)
        registered_price = self.price_master.get(key)

        if registered_price is None:
            return False

        data["price"].set(
            str(int(registered_price))
            if float(registered_price).is_integer()
            else str(registered_price)
        )
        self.calc_row(data)

        if show_message:
            messagebox.showinfo(
                "単価自動入力",
                f"登録単価 {yen(registered_price)}円を反映しました。",
            )
        return True

    def create_top(self):
        frame = ttk.LabelFrame(self.root, text="見積情報")
        frame.pack(fill="x", padx=10, pady=(10, 5))

        ttk.Label(frame, text="提出先").grid(row=0, column=0, padx=5, pady=5)
        self.customer = tk.StringVar()
        ttk.Combobox(
            frame,
            textvariable=self.customer,
            values=CUSTOMER_LIST,
            width=35,
        ).grid(row=0, column=1, padx=5)

        ttk.Label(frame, text="工事件名").grid(row=0, column=2, padx=5)
        self.project = tk.StringVar()
        ttk.Entry(
            frame,
            textvariable=self.project,
            width=45,
        ).grid(row=0, column=3, padx=5)

        ttk.Label(frame, text="担当者").grid(row=0, column=4, padx=5)
        self.staff = tk.StringVar(value="大石将平")
        ttk.Combobox(
            frame,
            textvariable=self.staff,
            values=STAFF_LIST,
            state="readonly",
            width=15,
        ).grid(row=0, column=5, padx=5)

        ttk.Label(frame, text="現場住所").grid(row=1, column=0, padx=5, pady=5)
        self.address = tk.StringVar()
        ttk.Entry(
            frame,
            textvariable=self.address,
            width=60,
        ).grid(row=1, column=1, columnspan=3, padx=5, sticky="w")

        ttk.Label(frame, text="値引").grid(row=1, column=4, padx=5)
        self.discount = tk.StringVar(value="0")
        discount_entry = ttk.Entry(
            frame,
            textvariable=self.discount,
            width=15,
        )
        discount_entry.grid(row=1, column=5, padx=5)
        discount_entry.bind("<KeyRelease>", lambda _event: self.update_total())

        ttk.Button(
            frame,
            text="Excel作成",
            command=self.save_excel,
        ).grid(row=2, column=5, padx=5, pady=5)

    def create_input_support(self):
        frame = ttk.LabelFrame(self.root, text="入力支援（Build019）")
        frame.pack(fill="x", padx=10, pady=5)

        ttk.Label(frame, text="テンプレート").pack(side="left", padx=(8, 4), pady=7)
        self.template_name = tk.StringVar(value="外壁塗装")
        ttk.Combobox(
            frame,
            textvariable=self.template_name,
            values=list(DETAIL_TEMPLATES.keys()),
            state="readonly",
            width=18,
        ).pack(side="left", padx=4)

        ttk.Button(
            frame,
            text="テンプレート追加",
            command=self.apply_template,
        ).pack(side="left", padx=6)

        ttk.Separator(frame, orient="vertical").pack(
            side="left", fill="y", padx=12, pady=4
        )

        ttk.Label(frame, text="お気に入り").pack(side="left", padx=4)
        self.favorite_name = tk.StringVar()
        self.favorite_combo = ttk.Combobox(
            frame,
            textvariable=self.favorite_name,
            values=[item["label"] for item in self.favorites],
            state="readonly",
            width=32,
        )
        self.favorite_combo.pack(side="left", padx=4)

        ttk.Button(
            frame,
            text="選択行へ反映",
            command=self.apply_favorite,
        ).pack(side="left", padx=6)

        self.price_master_count_label = ttk.Label(frame)
        self.price_master_count_label.pack(side="right", padx=10)
        self.update_price_master_count()

        ttk.Label(
            frame,
            text="お気に入り・単価は自動保存",
        ).pack(side="right", padx=6)

    def create_rows(self):
        outer = ttk.LabelFrame(self.root, text="明細")
        outer.pack(fill="both", expand=True, padx=10, pady=5)

        header = ttk.Frame(outer)
        header.pack(fill="x")

        headers = [
            "選択", "部位", "仕様", "数量", "単位",
            "単価", "金額", "摘要", "お気に入り",
            "単価ﾏｽﾀ", "前行ｺﾋﾟｰ", ""
        ]
        widths = [5, 18, 32, 10, 8, 12, 14, 24, 11, 11, 11, 8]

        for index, text in enumerate(headers):
            ttk.Label(
                header,
                text=text,
                width=widths[index],
                anchor="center",
            ).grid(row=0, column=index, padx=2)

        self.row_area = ttk.Frame(outer)
        self.row_area.pack(fill="both", expand=True)

        ttk.Button(
            outer,
            text="＋ 行追加",
            command=self.add_row,
        ).pack(anchor="w", pady=5)

    def create_total(self):
        frame = ttk.LabelFrame(self.root, text="合計")
        frame.pack(fill="x", padx=10, pady=10)

        self.subtotal_label = ttk.Label(
            frame, text="小計：0円", font=("Yu Gothic", 12)
        )
        self.subtotal_label.pack(side="left", padx=20)

        self.discount_label = ttk.Label(
            frame, text="値引：0円", font=("Yu Gothic", 12)
        )
        self.discount_label.pack(side="left", padx=20)

        self.tax_label = ttk.Label(
            frame, text="消費税：0円", font=("Yu Gothic", 12)
        )
        self.tax_label.pack(side="left", padx=20)

        self.total_label = ttk.Label(
            frame, text="総合計：0円", font=("Yu Gothic", 14, "bold")
        )
        self.total_label.pack(side="left", padx=20)

    def add_row(self, values=None):
        values = values or {}
        data = {
            "selected": tk.BooleanVar(value=False),
            "part": tk.StringVar(value=values.get("part", "")),
            "spec": tk.StringVar(value=values.get("spec", "")),
            "qty": tk.StringVar(value=values.get("qty", "")),
            "unit": tk.StringVar(value=values.get("unit", "㎡")),
            "price": tk.StringVar(value=values.get("price", "")),
            "amount": tk.StringVar(value="0"),
            "note": tk.StringVar(value=values.get("note", "")),
        }

        row_frame = ttk.Frame(self.row_area)
        row_frame.pack(fill="x", pady=2)
        data["frame"] = row_frame

        ttk.Checkbutton(
            row_frame,
            variable=data["selected"],
            command=lambda: self.select_only(data),
        ).grid(row=0, column=0, padx=8)

        part_combo = ttk.Combobox(
            row_frame,
            textvariable=data["part"],
            values=PART_LIST,
            width=18,
        )
        part_combo.grid(row=0, column=1, padx=2)
        part_combo.bind(
            "<<ComboboxSelected>>",
            lambda _event: self.on_part_selected(data),
        )

        spec_frame = ttk.Frame(row_frame)
        spec_frame.grid(row=0, column=2, padx=2)

        spec_entry = ttk.Entry(
            spec_frame,
            textvariable=data["spec"],
            width=29,
        )
        spec_entry.pack(side="left")
        spec_entry.bind(
            "<Double-Button-1>",
            lambda _event: self.open_spec_selector(data),
        )

        ttk.Button(
            spec_frame,
            text="選択",
            width=5,
            command=lambda: self.open_spec_selector(data),
        ).pack(side="left", padx=(3, 0))

        quantity_entry = ttk.Entry(
            row_frame,
            textvariable=data["qty"],
            width=12,
        )
        quantity_entry.grid(row=0, column=3, padx=2)

        unit_combo = ttk.Combobox(
            row_frame,
            textvariable=data["unit"],
            values=UNIT_LIST,
            state="readonly",
            width=7,
        )
        unit_combo.grid(row=0, column=4, padx=2)
        unit_combo.bind(
            "<<ComboboxSelected>>",
            lambda _event: self.auto_fill_price(data),
        )

        price_entry = ttk.Entry(
            row_frame,
            textvariable=data["price"],
            width=14,
        )
        price_entry.grid(row=0, column=5, padx=2)

        ttk.Label(
            row_frame,
            textvariable=data["amount"],
            width=16,
            anchor="e",
        ).grid(row=0, column=6, padx=2)

        note_entry = ttk.Entry(
            row_frame,
            textvariable=data["note"],
            width=26,
        )
        note_entry.grid(row=0, column=7, padx=2)

        ttk.Button(
            row_frame,
            text="★登録",
            command=lambda: self.register_favorite(data),
        ).grid(row=0, column=8, padx=2)

        ttk.Button(
            row_frame,
            text="単価登録",
            command=lambda: self.register_price(data),
        ).grid(row=0, column=9, padx=2)

        ttk.Button(
            row_frame,
            text="前行ｺﾋﾟｰ",
            command=lambda: self.copy_previous_row(data),
        ).grid(row=0, column=10, padx=2)

        ttk.Button(
            row_frame,
            text="削除",
            command=lambda: self.delete_row(data),
        ).grid(row=0, column=11, padx=2)

        quantity_entry.bind("<KeyRelease>", lambda _event: self.calc_row(data))
        price_entry.bind("<KeyRelease>", lambda _event: self.calc_row(data))

        # Enterで次の入力欄へ移動
        part_combo.bind(
            "<Return>",
            lambda _event: self.move_focus(spec_entry),
        )
        spec_entry.bind(
            "<Return>",
            lambda _event: self.move_focus(quantity_entry),
        )
        quantity_entry.bind(
            "<Return>",
            lambda _event: self.move_focus(price_entry),
        )
        price_entry.bind(
            "<Return>",
            lambda _event: self.move_focus(note_entry),
        )
        note_entry.bind(
            "<Return>",
            lambda _event: self.add_row_and_focus(),
        )

        data["widgets"] = {
            "part": part_combo,
            "spec": spec_entry,
            "qty": quantity_entry,
            "price": price_entry,
            "note": note_entry,
        }

        self.rows.append(data)
        if not data["price"].get().strip():
            self.auto_fill_price(data)
        self.calc_row(data)

    def move_focus(self, widget):
        widget.focus_set()
        try:
            widget.icursor(tk.END)
        except tk.TclError:
            pass
        return "break"

    def add_row_and_focus(self):
        self.add_row()
        new_row = self.rows[-1]
        new_row["widgets"]["part"].focus_set()
        return "break"

    def copy_previous_row(self, target_data):
        try:
            index = self.rows.index(target_data)
        except ValueError:
            return

        if index == 0:
            messagebox.showwarning(
                "確認",
                "この行より前にコピーできる行がありません。",
            )
            return

        source = self.rows[index - 1]

        target_data["part"].set(source["part"].get())
        target_data["spec"].set(source["spec"].get())
        target_data["unit"].set(source["unit"].get())
        target_data["price"].set(source["price"].get())
        target_data["note"].set(source["note"].get())
        target_data["qty"].set("")

        self.calc_row(target_data)
        target_data["widgets"]["qty"].focus_set()

    def select_only(self, selected_data):
        if not selected_data["selected"].get():
            return
        for data in self.rows:
            if data is not selected_data:
                data["selected"].set(False)

    def selected_row(self):
        for data in self.rows:
            if data["selected"].get():
                return data
        return None

    def on_part_selected(self, data):
        part = to_halfwidth_text(data["part"].get().strip())

        unit_by_part = {
            "水洗い": "㎡",
            "外壁": "㎡",
            "内壁": "㎡",
            "天井": "㎡",
            "軒天": "㎡",
            "鉄部": "ヶ所",
            "鉄骨": "㎡",
            "柱": "㎡",
            "梁": "㎡",
            "階段": "㎡",
            "床": "㎡",
            "屋根": "㎡",
            "建具": "ヶ所",
        }

        if part in unit_by_part:
            data["unit"].set(unit_by_part[part])

        self.auto_fill_price(data)

    def delete_row(self, data):
        data["frame"].destroy()
        self.rows.remove(data)
        self.update_total()

    def calc_row(self, data):
        amount = to_float(data["qty"].get()) * to_float(data["price"].get())
        data["amount"].set(yen(amount))
        self.update_total()

    def apply_template(self):
        template_name = self.template_name.get()
        template_rows = DETAIL_TEMPLATES.get(template_name, [])

        if not template_rows:
            messagebox.showwarning("確認", "テンプレートが選択されていません。")
            return

        for part, spec, unit, price in template_rows:
            self.add_row({
                "part": to_halfwidth_text(part),
                "spec": to_halfwidth_text(spec),
                "unit": to_halfwidth_text(unit),
                "price": price,
            })
            self.auto_fill_price(self.rows[-1])

        messagebox.showinfo(
            "テンプレート追加",
            f"{template_name}を明細の末尾に追加しました。",
        )

    def register_favorite(self, data):
        favorite = {
            "part": to_halfwidth_text(data["part"].get().strip()),
            "spec": to_halfwidth_text(data["spec"].get().strip()),
            "unit": to_halfwidth_text(data["unit"].get().strip()),
            "price": to_halfwidth_text(data["price"].get().strip()),
            "note": to_halfwidth_text(data["note"].get().strip()),
        }

        if not favorite["part"] and not favorite["spec"]:
            messagebox.showwarning(
                "確認",
                "部位または仕様を入力してから登録してください。",
            )
            return

        favorite["label"] = (
            f'{favorite["part"]}｜{favorite["spec"]}'
            f'｜{favorite["unit"]}｜{favorite["price"] or "単価未入力"}'
        )

        if any(item["label"] == favorite["label"] for item in self.favorites):
            messagebox.showinfo("お気に入り", "同じ内容はすでに登録されています。")
            return

        self.favorites.append(favorite)
        self.save_favorites()
        labels = [item["label"] for item in self.favorites]
        self.favorite_combo["values"] = labels
        self.favorite_name.set(favorite["label"])

        messagebox.showinfo(
            "お気に入り",
            "お気に入りに登録して保存しました。",
        )

    def apply_favorite(self):
        label = self.favorite_name.get()
        favorite = next(
            (item for item in self.favorites if item["label"] == label),
            None,
        )

        if favorite is None:
            messagebox.showwarning("確認", "お気に入りを選択してください。")
            return

        target = self.selected_row()
        if target is None:
            messagebox.showwarning(
                "確認",
                "反映先の行の「選択」にチェックを入れてください。",
            )
            return

        target["part"].set(favorite["part"])
        target["spec"].set(favorite["spec"])
        target["unit"].set(favorite["unit"])
        target["price"].set(favorite["price"])
        target["note"].set(favorite["note"])

        if favorite["price"]:
            self.calc_row(target)
        else:
            self.auto_fill_price(target)

    def get_valid_rows(self):
        valid_rows = []

        for data in self.rows:
            part = to_halfwidth_text(data["part"].get().strip())
            spec = to_halfwidth_text(data["spec"].get().strip())
            qty = to_float(data["qty"].get())
            unit = to_halfwidth_text(data["unit"].get().strip())
            price = to_float(data["price"].get())
            amount = qty * price
            note = to_halfwidth_text(data["note"].get().strip())

            if part or spec or qty or price or note:
                valid_rows.append(
                    (part, spec, qty, unit, price, amount, note)
                )

        return valid_rows

    def update_total(self):
        rows = self.get_valid_rows()
        subtotal = sum(row[5] for row in rows)
        discount = to_float(self.discount.get())
        taxable = max(subtotal - discount, 0)
        tax = round(taxable * TAX_RATE)
        total = taxable + tax

        self.subtotal_label.config(text=f"小計：{yen(subtotal)}円")
        self.discount_label.config(text=f"値引：{yen(discount)}円")
        self.tax_label.config(text=f"消費税：{yen(tax)}円")
        self.total_label.config(text=f"総合計：{yen(total)}円")

    def write_to_template(
        self,
        ws,
        estimate_number,
        rows,
        subtotal,
        discount,
    ):
        write_value(ws, "AK2", datetime.today())
        top_left_cell(ws, "AK2").number_format = (
            '[$-ja-JP-x-gannen]ggge"年"m"月"d"日"'
        )

        write_value(ws, "AN3", estimate_number)
        write_value(ws, "C3", self.customer.get().strip())
        write_value(ws, "G5", self.project.get().strip())
        write_value(ws, "H9", self.address.get().strip())
        write_value(ws, "H11", "発行日より2ヶ月間")
        write_value(ws, "H12", "御社指定日より")

        detail_rows = (
            list(range(16, 28))
            + list(range(34, 61))
            + list(range(64, 91))
        )

        for row_number in detail_rows:
            for address in (
                f"A{row_number}",
                f"C{row_number}",
                f"V{row_number}",
                f"AF{row_number}",
                f"AG{row_number}",
                f"AH{row_number}",
                f"AI{row_number}",
                f"AM{row_number}",
            ):
                clear_value(ws, address)

        for index, row_data in enumerate(
            rows[: len(detail_rows)],
            start=1,
        ):
            row_number = detail_rows[index - 1]
            part, spec, qty, unit, price, amount, note = row_data

            write_value(ws, f"A{row_number}", index)
            write_value(ws, f"C{row_number}", part)
            write_value(ws, f"V{row_number}", spec)
            write_value(ws, f"AF{row_number}", qty)
            write_value(ws, f"AG{row_number}", unit)
            write_value(ws, f"AH{row_number}", price)
            write_value(ws, f"AI{row_number}", amount)
            write_value(ws, f"AM{row_number}", note)

            top_left_cell(ws, f"AF{row_number}").number_format = "#,##0.0"
            top_left_cell(ws, f"AH{row_number}").number_format = "#,##0"
            top_left_cell(ws, f"AI{row_number}").number_format = "#,##0"

            for address in (
                f"C{row_number}",
                f"V{row_number}",
                f"AF{row_number}",
                f"AG{row_number}",
                f"AH{row_number}",
                f"AI{row_number}",
                f"AM{row_number}",
            ):
                cell = top_left_cell(ws, address)
                cell.alignment = cell.alignment.copy(
                    wrap_text=False,
                    vertical="bottom",
                )

        after_discount = max(subtotal - discount, 0)

        write_value(ws, "AI28", subtotal)
        write_value(ws, "AI29", -discount if discount else 0)
        write_value(ws, "AI30", after_discount)

        top_left_cell(ws, "AI28").number_format = "#,##0"
        top_left_cell(ws, "AI29").number_format = "#,##0"
        top_left_cell(ws, "AI30").number_format = "#,##0"

        write_value(ws, "H7", "=AI30")

        try:
            ws.parent.calculation.fullCalcOnLoad = True
            ws.parent.calculation.forceFullCalc = True
            ws.parent.calculation.calcMode = "auto"
        except Exception:
            pass

    def save_excel(self):
        template = find_template_file()

        if template is None:
            messagebox.showerror(
                "エラー",
                "PROJECT100フォルダ内に template.xlsx が見つかりません。",
            )
            return

        customer = self.customer.get().strip()
        project = self.project.get().strip()
        rows = self.get_valid_rows()

        if not customer:
            messagebox.showwarning("確認", "提出先を入力してください。")
            return

        if not project:
            messagebox.showwarning("確認", "工事件名を入力してください。")
            return

        if not rows:
            messagebox.showwarning("確認", "明細を1行以上入力してください。")
            return

        estimate_number = estimate_no()
        save_path = OUTPUT_DIR / (
            f"{estimate_number} {clean_filename(project)}.xlsx"
        )

        try:
            shutil.copy2(template, save_path)

            workbook = openpyxl.load_workbook(save_path)
            ws = pick_sheet(workbook)

            subtotal = sum(row[5] for row in rows)
            discount = to_float(self.discount.get())

            self.write_to_template(
                ws=ws,
                estimate_number=estimate_number,
                rows=rows,
                subtotal=subtotal,
                discount=discount,
            )

            workbook.save(save_path)
            workbook.close()

        except Exception as error:
            try:
                if save_path.exists():
                    save_path.unlink()
            except OSError:
                pass

            traceback.print_exc()
            messagebox.showerror(
                "Excel作成エラー",
                f"Excelを作成できませんでした。\n\n{error}",
            )
            return

        messagebox.showinfo(
            "完了",
            f"Excelを作成しました。\n\n{save_path}",
        )

