from PySide6.QtWidgets import QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, QFrame
from PySide6.QtCore import Qt

class HomePage(QWidget):
    def __init__(self, on_new_estimate, on_open_projects):
        super().__init__()
        self.on_new_estimate = on_new_estimate
        self.on_open_projects = on_open_projects
        self.build_ui()

    def build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(28, 22, 28, 22)
        root.setSpacing(18)

        header = QHBoxLayout()
        title_box = QVBoxLayout()
        title = QLabel("PROJECT100")
        title.setObjectName("Title")
        subtitle = QLabel("Ver.0.1α Developer Preview 1 / Developed for 大石産業")
        subtitle.setObjectName("SubTitle")
        title_box.addWidget(title)
        title_box.addWidget(subtitle)

        user = QLabel("ﾛｸﾞｲﾝ: 大石将平")
        user.setAlignment(Qt.AlignRight | Qt.AlignVCenter)

        header.addLayout(title_box)
        header.addStretch()
        header.addWidget(user)
        root.addLayout(header)

        button_row = QHBoxLayout()
        btn_new = QPushButton("＋ 新規見積")
        btn_new.setObjectName("Primary")
        btn_new.clicked.connect(self.on_new_estimate)
        btn_projects = QPushButton("📋 案件一覧")
        btn_projects.clicked.connect(self.on_open_projects)
        btn_draft = QPushButton("📂 下書き")
        btn_setting = QPushButton("⚙ 設定")

        for b in [btn_new, btn_projects, btn_draft, btn_setting]:
            b.setMinimumHeight(92)
            button_row.addWidget(b)

        root.addLayout(button_row)

        body = QHBoxLayout()
        body.addWidget(self.card("最近使用案件", [
            "26070001 日石横浜ﾋﾞﾙ外壁塗装工事",
            "26070002 きらぼし銀行相模原支店金庫室事務所化工事",
            "26070003 図南鍛工㈱大和工場耐震補強計画工事",
        ]), 2)
        body.addWidget(self.card("今日の作業", [
            "下書き: 0件",
            "提出待ち: 0件",
            "最近保存: 0件",
        ]), 1)
        root.addLayout(body)

        footer = QLabel("PROJECT100 DP1 - HOME / 次: 見積入力→保存→Excel出力")
        footer.setObjectName("SubTitle")
        root.addWidget(footer)

    def card(self, title, rows):
        frame = QFrame()
        frame.setObjectName("Card")
        layout = QVBoxLayout(frame)
        layout.setContentsMargins(18, 14, 18, 14)
        layout.setSpacing(8)
        t = QLabel(title)
        t.setStyleSheet("font-size: 13pt; font-weight: bold; color: #333;")
        layout.addWidget(t)
        for row in rows:
            label = QLabel(row)
            label.setStyleSheet("padding: 6px; border-bottom: 1px solid #eee;")
            layout.addWidget(label)
        layout.addStretch()
        return frame
