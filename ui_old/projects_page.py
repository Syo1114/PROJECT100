from PySide6.QtWidgets import QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, QTableWidget, QTableWidgetItem, QLineEdit, QHeaderView
from database.db import list_estimates

class ProjectsPage(QWidget):
    def __init__(self, on_home):
        super().__init__()
        self.on_home = on_home
        self.build_ui()

    def build_ui(self):
        root = QVBoxLayout(self)
        top = QHBoxLayout()
        title = QLabel("案件一覧")
        title.setObjectName("Title")
        btn_home = QPushButton("🏠 HOME")
        btn_home.clicked.connect(self.on_home)
        self.search = QLineEdit()
        self.search.setPlaceholderText("検索：見積番号 / 工事件名 / 提出先")
        self.search.textChanged.connect(self.refresh)
        top.addWidget(title)
        top.addWidget(self.search)
        top.addWidget(btn_home)
        root.addLayout(top)

        self.table = QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels(["見積番号", "工事件名", "提出先", "担当", "状態", "合計"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.verticalHeader().setVisible(False)
        root.addWidget(self.table)

    def refresh(self):
        keyword = self.search.text().strip() if hasattr(self, "search") else ""
        rows = list_estimates(keyword)
        self.table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            values = [
                row["estimate_no"], row["project_name"], row["client_name"],
                row["person"], row["status"], f'{row["total"]:,}' if row["total"] else ""
            ]
            for c, value in enumerate(values):
                self.table.setItem(r, c, QTableWidgetItem(str(value)))
