import tkinter as tk
from tkinter import ttk, messagebox
import json
from pathlib import Path

from excel import export_estimate_to_excel
from estimate_number import get_next_estimate_no


CLIENT_FILE = Path("data/clients.json")

STAFF_LIST = [
    "将平",
    "大石猪",
    "波多野",
    "萩野谷",
    "勇介",
]


def load_clients():
    if not CLIENT_FILE.exists():
        return []

    with open(CLIENT_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)

    # 旧形式 ["会社名"] でも読めるようにする
    if isinstance(data, list):
        new_data = []
        for name in data:
            new_data.append({
                "name": name,
                "address": "",
                "tel": "",
                "fax": "",
                "memo": ""
            })
        save_clients(new_data)
        return new_data

    return data.get("clients", [])


def save_clients(clients):
    CLIENT_FILE.parent.mkdir(exist_ok=True)

    with open(CLIENT_FILE, "w", encoding="utf-8") as f:
        json.dump({"clients": clients}, f, ensure_ascii=False, indent=4)


def get_client_names():
    return [client["name"] for client in load_clients()]


def find_client(name):
    for client in load_clients():
        if client["name"] == name:
            return client
    return None


def save_client(client):
    clients = load_clients()

    for i, existing in enumerate(clients):
        if existing["name"] == client["name"]:
            clients[i] = client
            save_clients(clients)
            return "updated"

    clients.append(client)
    clients.sort(key=lambda x: x["name"])
    save_clients(clients)
    return "created"


def open_main_window():
    window = tk.Tk()
    window.title("PROJECT100")
    window.geometry("700x620")

    tk.Label(
        window,
        text="PROJECT100 見積作成",
        font=("Meiryo", 18, "bold")
    ).pack(pady=15)

    frame = tk.Frame(window)
    frame.pack()

    # 提出先
    tk.Label(frame, text="提出先").grid(row=0, column=0, padx=10, pady=8, sticky="e")

    client_combo = ttk.Combobox(
        frame,
        values=get_client_names(),
        width=45
    )
    client_combo.grid(row=0, column=1, padx=10)

    # 会社住所
    tk.Label(frame, text="会社住所").grid(row=1, column=0, padx=10, pady=8, sticky="e")

    client_address_entry = tk.Entry(frame, width=48)
    client_address_entry.grid(row=1, column=1, padx=10)

    # TEL
    tk.Label(frame, text="TEL").grid(row=2, column=0, padx=10, pady=8, sticky="e")

    tel_entry = tk.Entry(frame, width=48)
    tel_entry.grid(row=2, column=1, padx=10)

    # FAX
    tk.Label(frame, text="FAX").grid(row=3, column=0, padx=10, pady=8, sticky="e")

    fax_entry = tk.Entry(frame, width=48)
    fax_entry.grid(row=3, column=1, padx=10)

    # 工事件名
    tk.Label(frame, text="工事件名").grid(row=4, column=0, padx=10, pady=8, sticky="e")

    project_entry = tk.Entry(frame, width=48)
    project_entry.grid(row=4, column=1, padx=10)

    # 現場住所
    tk.Label(frame, text="現場住所").grid(row=5, column=0, padx=10, pady=8, sticky="e")

    site_address_entry = tk.Entry(frame, width=48)
    site_address_entry.grid(row=5, column=1, padx=10)

    # 担当者
    tk.Label(frame, text="担当者").grid(row=6, column=0, padx=10, pady=8, sticky="e")

    staff_combo = ttk.Combobox(
        frame,
        values=STAFF_LIST,
        width=45,
        state="readonly"
    )
    staff_combo.grid(row=6, column=1, padx=10)
    staff_combo.current(0)

    def clear_client_detail():
        client_address_entry.delete(0, tk.END)
        tel_entry.delete(0, tk.END)
        fax_entry.delete(0, tk.END)

    def fill_client_detail(event=None):
        client = find_client(client_combo.get().strip())

        clear_client_detail()

        if client:
            client_address_entry.insert(0, client.get("address", ""))
            tel_entry.insert(0, client.get("tel", ""))
            fax_entry.insert(0, client.get("fax", ""))

    client_combo.bind("<<ComboboxSelected>>", fill_client_detail)

    def register_client():
        name = client_combo.get().strip()

        if name == "":
            messagebox.showwarning("入力エラー", "提出先を入力してください。")
            return

        client = {
            "name": name,
            "address": client_address_entry.get().strip(),
            "tel": tel_entry.get().strip(),
            "fax": fax_entry.get().strip(),
            "memo": ""
        }

        result = save_client(client)
        client_combo["values"] = get_client_names()

        if result == "created":
            messagebox.showinfo("登録完了", f"{name}\nを新規登録しました。")
        else:
            messagebox.showinfo("更新完了", f"{name}\nの情報を更新しました。")

    tk.Button(
        frame,
        text="＋会社登録 / 更新",
        command=register_client,
        width=18
    ).grid(row=0, column=2, padx=10)

    def create_estimate():
        client_name = client_combo.get().strip()
        project_name = project_entry.get().strip()

        if client_name == "" or project_name == "":
            messagebox.showwarning(
                "入力不足",
                "提出先と工事件名は必ず入力してください。"
            )
            return

        data = {
            "estimate_no": get_next_estimate_no(),
            "client_name": client_name,
            "project_name": project_name,
            "site_address": site_address_entry.get().strip(),
            "staff_name": staff_combo.get(),
        }

        path = export_estimate_to_excel(data)

        messagebox.showinfo(
            "完成",
            f"見積書を作成しました。\n\n{path}"
        )

    tk.Button(
        window,
        text="見積作成",
        command=create_estimate,
        width=25,
        height=2,
        font=("Meiryo", 12, "bold")
    ).pack(pady=25)

    window.mainloop()