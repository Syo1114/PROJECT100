from PySide6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton,
    QLineEdit, QComboBox, QTableWidget, QTableWidgetItem,
    QHeaderView, QMessageBox, QFrame
)
from database.db import save_estimate, next_estimate_number

class EstimatePage(QWidget):
    def __init__(self, on_home):
        super().__init__()
        self.on_home = on_home
        self.build_ui()

    def build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(24, 18, 24, 18)
        root.setSpacing(12)

        top = QHBoxLayout()
        title = QLabel("新規見積")
        title.setObjectName("Title")
        btn_home = QPushButton("🏠 HOME")
        btn_home.clicked.connect(self.on_home)
        top.addWidget(title)
        top.addStretch()
        top.addWidget(btn_home)
        root.addLayout(top)

        form = QFrame()
        form.setObjectName("Card")
        form_layout = QVBoxLayout(form)

        row1 = QHBoxLayout()
        self.project_name = self.input_box("工事件名")
        self.client_name = self.input_box("提出先")
        self.site_name = self.input_box("現場名")
        row1.addLayout(self.project_name["layout"])
        row1.addLayout(self.client_name["layout"])
        row1.addLayout(self.site_name["layout"])
        form_layout.addLayout(row1)

        row2 = QHBoxLayout()
        self.site_address = self.input_box("現場住所")
        self.person = QComboBox()
        self.person.addItems(["大石将平", "大石", "波多野", "萩野谷", "村井"])
        person_box = QVBoxLayout()
        person_box.addWidget(QLabel("担当者"))
        person_box.addWidget(self.person)
        row2.addLayout(self.site_address["layout"], 2)
        row2.addLayout(person_box, 1)
        form_layout.addLayout(row2)
        root.addWidget(form)

        self.table = QTableWidget(10, 7)
        self.table.setHorizontalHeaderLabels(["部位", "仕様", "数量", "単位", "単価", "金額", "摘要"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.verticalHeader().setVisible(False)
        root.addWidget(self.table)

        bottom = QHBoxLayout()
        self.total_label = QLabel("合計: 0円")
        btn_calc = QPushButton("再計算")
        btn_calc.clicked.connect(self.calculate)
        btn_save = QPushButton("💾 下書き保存")
        btn_save.clicked.connect(self.save_draft)
        btn_formal = QPushButton("✅ 正式保存")
        btn_formal.setObjectName("Primary")
        btn_formal.clicked.connect(self.save_formal)

        bottom.addWidget(self.total_label)
        bottom.addStretch()
        bottom.addWidget(btn_calc)
        bottom.addWidget(btn_save)
        bottom.addWidget(btn_formal)
        root.addLayout(bottom)

    def input_box(self, label):
        layout = QVBoxLayout()
        l = QLabel(label)
        e = QLineEdit()
        e.setMinimumHeight(34)
        layout.addWidget(l)
        layout.addWidget(e)
        return {"layout": layout, "edit": e}

    def text(self, row, col):
        item = self.table.item(row, col)
        return item.text().strip() if item else ""

    def calculate(self):
        total = 0
        for row in range(self.table.rowCount()):
            try:
                qty = float(self.text(row, 2) or 0)
                price = float(self.text(row, 4) or 0)
                amount = int(qty * price)
            except ValueError:
                amount = 0
            self.table.setItem(row, 5, QTableWidgetItem(str(amount) if amount else ""))
            total += amount
        self.total_label.setText(f"合計: {total:,}円")
        return total

    def collect_rows(self):
        rows = []
        for r in range(self.table.rowCount()):
            row = {
                "part": self.text(r, 0), "spec": self.text(r, 1), "qty": self.text(r, 2),
                "unit": self.text(r, 3), "price": self.text(r, 4), "amount": self.text(r, 5),
                "note": self.text(r, 6)
            }
            if any(row.values()):
                rows.append(row)
        return rows

    def save_draft(self):
        self._save("下書き")

    def save_formal(self):
        if not self.project_name["edit"].text().strip():
            QMessageBox.warning(self, "確認", "工事件名を入力してください。")
            return
        if not self.client_name["edit"].text().strip():
            QMessageBox.warning(self, "確認", "提出先を入力してください。")
            return
        self._save("正式保存")

    def _save(self, status):
        total = self.calculate()
        estimate_no = next_estimate_number() if status == "正式保存" else ""
        data = {
            "estimate_no": estimate_no,
            "project_name": self.project_name["edit"].text().strip(),
            "client_name": self.client_name["edit"].text().strip(),
            "site_name": self.site_name["edit"].text().strip(),
            "site_address": self.site_address["edit"].text().strip(),
            "person": self.person.currentText(),
            "status": status,
            "total": total,
            "details": self.collect_rows(),
        }
        save_estimate(data)
        msg = "保存しました。"
        if estimate_no:
            msg += f"\n見積番号: {estimate_no}"
        QMessageBox.information(self, "保存完了", msg)
