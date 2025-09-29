import sys
import time
import random
import pyautogui
import pyperclip
import pandas as pd
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QTextEdit, QPushButton, QFileDialog,
    QProgressBar, QMessageBox, QTableWidget, QTableWidgetItem, QHeaderView
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal

# ---------------- Automation Worker ----------------
class AutomationWorker(QThread):
    progress_updated = pyqtSignal(int, str)
    finished = pyqtSignal()
    error = pyqtSignal(str)

    def __init__(self, excel_data, subject, body):
        super().__init__()
        self.excel_data = excel_data
        self.subject = subject
        self.body = body

    def switch_window(self, account_index):
        pyautogui.hotkey('win', str(account_index))
        time.sleep(1)
            

    def send_email(self, email):
        try:
            # Click "New message" button - adjust coordinates if needed
            pyautogui.hotkey('n')  # Change these coordinates to match your New Message button
            time.sleep(2)

            # Paste recipient email
            pyperclip.copy(email)
            pyautogui.hotkey('ctrl', 'a')
            pyautogui.hotkey('ctrl', 'v')
            time.sleep(1)
            pyautogui.press('tab')  # Move to Subject field

            # Paste subject
            pyperclip.copy(self.subject)
            pyautogui.hotkey('ctrl', 'a')
            pyautogui.hotkey('ctrl', 'v')
            time.sleep(1)
            pyautogui.press('tab')  # Move to body

            # Paste body
            pyperclip.copy(self.body)
            pyautogui.hotkey('ctrl', 'a')
            pyautogui.hotkey('ctrl', 'v')
            time.sleep(1)

            # Press Send
            pyautogui.hotkey('ctrl', 'enter')
            time.sleep(1.5)

            return True
        except Exception as e:
            self.error.emit(f"Failed to send email to {email}: {str(e)}")
            return False

    def run(self):
        time.sleep(15)
        try:
            total_sent = 0
            total_accounts = 10
            for index, row in self.excel_data.iterrows():
                progress = int((index / total_accounts) * 70)
                self.progress_updated.emit(progress, f"Processing account: {row['Email']}")

                # Switch to correct Chrome window, accounting for GUI
                self.switch_window((index % total_accounts) + 1)
                total_sent += 1
                if total_sent % 230 == 0:
                    pyautogui.hotkey('ctrl', 'win', 'right')
                    time.sleep(1)

                print(total_sent)

                # Send email
                if self.send_email(row['Email']):
                    self.progress_updated.emit(progress, f"Email sent to {row['Email']}")

                time.sleep(4)  # random delay

            self.progress_updated.emit(100, "All emails processed")
            self.finished.emit()
        except Exception as e:
            self.error.emit(f"Error in automation: {str(e)}")
# ---------------- GUI ----------------
class OutlookAutomationGUI(QMainWindow):
    def __init__(self):
        super().__init__()
        self.excel_data = None
        self.initUI()

    def initUI(self):
        self.setWindowTitle('Outlook Email Automation (Manual Login + Multiple Chrome)')
        self.setGeometry(100, 100, 800, 600)

        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        layout = QVBoxLayout(central_widget)

        # Excel file selection
        excel_layout = QHBoxLayout()
        self.excel_path = QLineEdit()
        excel_button = QPushButton('Select Excel File')
        excel_button.clicked.connect(self.select_excel_file)
        excel_layout.addWidget(QLabel('Excel File:'))
        excel_layout.addWidget(self.excel_path)
        excel_layout.addWidget(excel_button)
        layout.addLayout(excel_layout)

        # Data preview table
        self.table = QTableWidget()
        self.table.setVisible(False)
        layout.addWidget(self.table)

        # Email details
        self.subject = QLineEdit()
        self.body = QTextEdit()
        form_layout = QVBoxLayout()
        form_layout.addWidget(QLabel('Subject:'))
        form_layout.addWidget(self.subject)
        form_layout.addWidget(QLabel('Body:'))
        form_layout.addWidget(self.body)
        layout.addLayout(form_layout)

        # Progress bar
        self.progress_bar = QProgressBar()
        self.progress_label = QLabel('Ready')
        layout.addWidget(self.progress_bar)
        layout.addWidget(self.progress_label)

        # Start button
        self.start_button = QPushButton('Start Automation')
        self.start_button.clicked.connect(self.start_automation)
        self.start_button.setEnabled(False)
        layout.addWidget(self.start_button)

    def select_excel_file(self):
        file_name, _ = QFileDialog.getOpenFileName(self, 'Select Excel File', '', 'Excel Files (*.xlsx *.xls)')
        if file_name:
            self.excel_path.setText(file_name)
            self.load_excel_data(file_name)

    def load_excel_data(self, file_name):
        try:
            self.excel_data = pd.read_excel(file_name)
            required_columns = ['Email']
            missing_columns = [col for col in required_columns if col not in self.excel_data.columns]
            if missing_columns:
                QMessageBox.critical(self, 'Error', f"Missing required columns: {', '.join(missing_columns)}")
                return

            # Update table
            self.table.setVisible(True)
            self.table.setRowCount(len(self.excel_data))
            self.table.setColumnCount(len(self.excel_data.columns))
            self.table.setHorizontalHeaderLabels(self.excel_data.columns)
            for i in range(len(self.excel_data)):
                for j in range(len(self.excel_data.columns)):
                    item = QTableWidgetItem(str(self.excel_data.iloc[i, j]))
                    self.table.setItem(i, j, item)
            self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
            self.start_button.setEnabled(True)
        except Exception as e:
            QMessageBox.critical(self, 'Error', f"Error reading Excel file: {str(e)}")

    def start_automation(self):
        if not all([self.excel_data is not None, self.subject.text(), self.body.toPlainText()]):
            QMessageBox.warning(self, 'Warning', 'Please fill in all fields')
            return

        self.start_button.setEnabled(False)
        self.worker = AutomationWorker(self.excel_data, self.subject.text(), self.body.toPlainText())
        self.worker.progress_updated.connect(self.update_progress)
        self.worker.finished.connect(self.automation_finished)
        self.worker.error.connect(self.show_error)
        self.worker.start()

    def update_progress(self, value, message):
        self.progress_bar.setValue(value)
        self.progress_label.setText(message)

    def automation_finished(self):
        self.start_button.setEnabled(True)
        QMessageBox.information(self, 'Complete', 'Automation completed successfully!')

    def show_error(self, message):
        QMessageBox.critical(self, 'Error', message)

# ---------------- Main ----------------
def main():
    app = QApplication(sys.argv)
    ex = OutlookAutomationGUI()
    ex.show()
    sys.exit(app.exec_())

if __name__ == '__main__':
    main()