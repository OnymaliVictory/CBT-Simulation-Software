import sys
import os
from datetime import datetime
from PyQt6.QtWidgets import (
    QApplication, QWidget, QLabel, QVBoxLayout,
    QPushButton, QLineEdit, QRadioButton, QButtonGroup,
    QHBoxLayout, QProgressBar
)
from PyQt6.QtCore import QTimer, Qt
from openpyxl import Workbook, load_workbook

# ---------------- QUESTIONS ---------------- #
questions = [
    {
        "question": "What is the capital of Nigeria?",
        "options": ["Lagos", "Abuja", "Kano", "Ibadan"],
        "answer": "Abuja"
    },
    {
        "question": "2 + 2 = ?",
        "options": ["3", "4", "5", "6"],
        "answer": "4"
    }
]

EXAM_TIME = 35 * 60


class CBTApp(QWidget):
    def __init__(self):
        super().__init__()

        self.setWindowTitle("CBT Exam System")
        self.setGeometry(300, 100, 700, 500)

        self.setStyleSheet(self.get_styles())

        self.init_variables()
        self.init_login()

    # ---------------- RESET ---------------- #
    def init_variables(self):
        self.student_name = ""
        self.student_class = ""
        self.current_question = 0
        self.score = 0
        self.selected_answers = []
        self.time_left = EXAM_TIME
        self.total_time = EXAM_TIME

        self.timer = QTimer()
        self.timer.timeout.connect(self.update_timer)

    # ---------------- LOGIN ---------------- #
    def init_login(self):
        self.clear_layout_safe()

        self.layout = QVBoxLayout()
        self.layout.setAlignment(Qt.AlignmentFlag.AlignCenter)

        title = QLabel("CBT EXAM SYSTEM")
        title.setObjectName("title")

        self.name_input = QLineEdit()
        self.name_input.setPlaceholderText("Enter Name")

        self.class_input = QLineEdit()
        self.class_input.setPlaceholderText("Enter Class")

        self.start_btn = QPushButton("Start Exam")
        self.start_btn.clicked.connect(self.start_exam)

        self.layout.addWidget(title)
        self.layout.addWidget(self.name_input)
        self.layout.addWidget(self.class_input)
        self.layout.addWidget(self.start_btn)

        self.setLayout(self.layout)

    def start_exam(self):
        self.student_name = self.name_input.text().strip()
        self.student_class = self.class_input.text().strip()

        if not self.student_name or not self.student_class:
            self.name_input.setPlaceholderText("Fill all fields!")
            return

        self.showFullScreen()
        self.timer.start(1000)
        self.show_question()

    # ---------------- TIMER ---------------- #
    def update_timer(self):
        self.time_left -= 1
        self.update_timer_display()

        if self.time_left <= 0:
            self.timer.stop()
            self.finish_exam()

    def update_timer_display(self):
        minutes = self.time_left // 60
        seconds = self.time_left % 60

        self.timer_label.setText(f"⏱ {minutes:02}:{seconds:02}")
        self.progress.setValue(self.time_left)

        if self.time_left > 600:
            color = "#22c55e"
        elif self.time_left > 120:
            color = "#facc15"
        else:
            color = "#ef4444"

        self.timer_label.setStyleSheet(
            f"color: {color}; font-size: 18px; font-weight: bold;"
        )

        if self.time_left <= 30:
            self.timer_label.setVisible(self.time_left % 2 == 1)

    # ---------------- QUESTIONS ---------------- #
    def show_question(self):
        self.clear_layout()

        top_layout = QHBoxLayout()

        self.timer_label = QLabel()
        self.progress = QProgressBar()
        self.progress.setMaximum(self.total_time)
        self.progress.setValue(self.time_left)
        self.progress.setTextVisible(False)

        top_layout.addWidget(self.timer_label)
        top_layout.addWidget(self.progress)

        self.layout.addLayout(top_layout)
        self.update_timer_display()

        q = questions[self.current_question]

        self.q_label = QLabel(f"Q{self.current_question+1}: {q['question']}")
        self.q_label.setWordWrap(True)
        self.q_label.setObjectName("question")

        self.layout.addWidget(self.q_label)

        self.options_group = QButtonGroup(self)
        self.radio_buttons = []

        for option in q["options"]:
            rb = QRadioButton(option)
            self.layout.addWidget(rb)
            self.options_group.addButton(rb)
            self.radio_buttons.append(rb)

        btn_layout = QHBoxLayout()

        self.next_btn = QPushButton(
            "Submit" if self.current_question == len(questions) - 1 else "Next"
        )
        self.next_btn.clicked.connect(self.next_question)

        btn_layout.addStretch()
        btn_layout.addWidget(self.next_btn)

        self.layout.addLayout(btn_layout)

    def next_question(self):
        selected = None
        for rb in self.radio_buttons:
            if rb.isChecked():
                selected = rb.text()

        if selected is None:
            self.q_label.setText("⚠️ Please select an answer!")
            return

        self.selected_answers.append(selected)
        self.current_question += 1

        if self.current_question < len(questions):
            self.show_question()
        else:
            self.timer.stop()
            self.finish_exam()

    # ---------------- FINISH ---------------- #
    def finish_exam(self):
        self.calculate_score()
        self.save_to_excel()

        self.init_variables()
        self.showNormal()
        self.init_login()

    def calculate_score(self):
        self.score = 0
        for i, q in enumerate(questions):
            if i < len(self.selected_answers):
                if self.selected_answers[i] == q["answer"]:
                    self.score += 1

    # ---------------- SAVE TO EXCEL (FIXED) ---------------- #
    def save_to_excel(self):
        file_path = os.path.join(
            os.path.expanduser("~"),
            "Documents",
            "CBT_Results.xlsx"
        )

        # Create file if it doesn't exist
        if not os.path.exists(file_path):
            wb = Workbook()
            ws = wb.active
            ws.title = "Results"
            ws.append(["Name", "Class", "Score", "Date"])
            wb.save(file_path)

        # Load existing file
        wb = load_workbook(file_path)
        ws = wb.active

        # Append new row (ALWAYS adds to bottom)
        ws.append([
            self.student_name,
            self.student_class,
            f"{self.score}/{len(questions)}",
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ])

        wb.save(file_path)

    # ---------------- UTIL ---------------- #
    def clear_layout(self):
        while self.layout.count():
            item = self.layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
            elif item.layout():
                self.clear_sub_layout(item.layout())

    def clear_sub_layout(self, layout):
        while layout.count():
            item = layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()

    def clear_layout_safe(self):
        try:
            self.clear_layout()
        except:
            pass

    def get_styles(self):
        return """
        QWidget {
            background-color: #0f172a;
            color: white;
            font-family: Arial;
        }

        #title {
            font-size: 30px;
            font-weight: bold;
            margin-bottom: 20px;
        }

        QLineEdit {
            padding: 10px;
            margin: 5px;
            border-radius: 8px;
        }

        QPushButton {
            padding: 10px;
            border-radius: 8px;
            background-color: #2563eb;
            color: white;
        }

        QPushButton:hover {
            background-color: #1d4ed8;
        }

        #question {
            font-size: 20px;
            margin: 20px 0;
        }

        QProgressBar {
            height: 10px;
            border-radius: 5px;
            background-color: #1e293b;
        }

        QProgressBar::chunk {
            background-color: #2563eb;
            border-radius: 5px;
        }
        """


# ---------------- RUN ---------------- #
app = QApplication(sys.argv)
window = CBTApp()
window.show()
sys.exit(app.exec())