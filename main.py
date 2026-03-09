import sys
import os
from PyQt6.QtWidgets import (
    QApplication,
    QMainWindow,
    QWidget,
    QVBoxLayout,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QFileDialog,
    QMessageBox,
)
from PyQt6.QtCore import Qt
from PyQt6.QtGui import QDragEnterEvent, QDropEvent, QFont

from payroll_processor import PayrollProcessor


class DropZone(QLabel):
    def __init__(self, on_file_dropped, parent=None):
        super().__init__(parent)
        self.on_file_dropped = on_file_dropped
        self.setAcceptDrops(True)
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setStyleSheet("""
            QLabel {
                border: 3px dashed #aaa;
                border-radius: 10px;
                background-color: #f5f5f5;
                color: #666;
                padding: 40px;
                font-size: 14px;
            }
            QLabel:hover {
                border-color: #666;
                background-color: #eee;
            }
        """)
        self.setText("Drag & Drop Payroll Excel File Here\n\nor click Browse")

    def dragEnterEvent(self, a0: QDragEnterEvent | None):
        if a0 is None:
            return
        mime_data = a0.mimeData()
        if mime_data and mime_data.hasUrls():
            urls = mime_data.urls()
            if urls and urls[0].toLocalFile().lower().endswith(".xlsx"):
                a0.acceptProposedAction()
                self.setStyleSheet("""
                    QLabel {
                        border: 3px dashed #4CAF50;
                        border-radius: 10px;
                        background-color: #e8f5e9;
                        color: #2e7d32;
                        padding: 40px;
                        font-size: 14px;
                    }
                """)
                return
        a0.ignore()

    def dragLeaveEvent(self, a0):
        self.setStyleSheet("""
            QLabel {
                border: 3px dashed #aaa;
                border-radius: 10px;
                background-color: #f5f5f5;
                color: #666;
                padding: 40px;
                font-size: 14px;
            }
            QLabel:hover {
                border-color: #666;
                background-color: #eee;
            }
        """)

    def dropEvent(self, a0: QDropEvent | None):
        if a0 is None:
            return
        mime_data = a0.mimeData()
        urls = mime_data.urls() if mime_data else []
        if urls:
            file_path = urls[0].toLocalFile()
            self.on_file_dropped(file_path)
            a0.acceptProposedAction()


class PayrollGUI(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Payroll Consolidator")
        self.setMinimumSize(600, 400)

        central_widget = QWidget()
        self.setCentralWidget(central_widget)

        layout = QVBoxLayout(central_widget)
        layout.setSpacing(20)
        layout.setContentsMargins(40, 40, 40, 40)

        title = QLabel("Payroll Consolidator")
        title.setFont(QFont("Arial", 24, QFont.Weight.Bold))
        title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(title)

        subtitle = QLabel(
            "Rebuild PAYROLL CONSOLIDATION sheet from employee sheets"
        )
        subtitle.setFont(QFont("Arial", 11))
        subtitle.setAlignment(Qt.AlignmentFlag.AlignCenter)
        subtitle.setStyleSheet("color: #666; margin-bottom: 20px;")
        layout.addWidget(subtitle)

        self.drop_zone = DropZone(self.process_file, self)
        layout.addWidget(self.drop_zone)

        browse_layout = QHBoxLayout()
        browse_layout.addStretch()
        self.browse_btn = QPushButton("Browse File")
        self.browse_btn.setStyleSheet("""
            QPushButton {
                background-color: #2196F3;
                color: white;
                border: none;
                padding: 10px 20px;
                border-radius: 5px;
                font-size: 13px;
            }
            QPushButton:hover {
                background-color: #1976D2;
            }
        """)
        self.browse_btn.clicked.connect(self.browse_file)
        browse_layout.addWidget(self.browse_btn)
        browse_layout.addStretch()
        layout.addLayout(browse_layout)

        self.status_label = QLabel("")
        self.status_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.status_label.setStyleSheet("color: #666; margin-top: 20px;")
        layout.addWidget(self.status_label)

        layout.addStretch()

    def browse_file(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Select Payroll Excel File", "", "Excel Files (*.xlsx)"
        )
        if file_path:
            self.process_file(file_path)

    def process_file(self, file_path):
        if not os.path.exists(file_path):
            QMessageBox.critical(self, "Error", "File not found!")
            return

        self.status_label.setText(f"Processing: {os.path.basename(file_path)}")
        self.status_label.setStyleSheet("color: #2196F3; margin-top: 20px;")
        QApplication.processEvents()

        try:
            processor = PayrollProcessor()
            output_path = processor.process(file_path)

            self.status_label.setText(
                f"✓ Done! Saved to: {os.path.basename(output_path)}"
            )
            self.status_label.setStyleSheet(
                "color: #4CAF50; margin-top: 20px; font-weight: bold;"
            )

            reply = QMessageBox.question(
                self,
                "Success",
                f"Consolidation rebuilt successfully!\n\nOutput: {os.path.basename(output_path)}\n\nOpen output folder?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if reply == QMessageBox.StandardButton.Yes:
                output_dir = os.path.dirname(output_path)
                if sys.platform == "win32":
                    os.startfile(output_dir)
                elif sys.platform == "darwin":
                    os.system(f"open '{output_dir}'")
                else:
                    os.system(f"xdg-open '{output_dir}'")

        except Exception as e:
            self.status_label.setText(f"Error: {str(e)}")
            self.status_label.setStyleSheet("color: #f44336; margin-top: 20px;")
            QMessageBox.critical(self, "Error", f"Failed to process file:\n{str(e)}")


def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = PayrollGUI()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
