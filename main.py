import os
import sys
from pathlib import Path
import io
import math

from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, 
    QFrame, QLabel, QPushButton, QComboBox, QGridLayout, QProgressBar, 
    QFileDialog, QGraphicsDropShadowEffect, QSizePolicy
)
from PySide6.QtCore import Qt, QThread, Signal, QPropertyAnimation, QEasingCurve, QTimer
from PySide6.QtGui import QFont, QColor

from pdf2docx import Converter
import pythoncom
import win32com.client
import pdfplumber
import pandas as pd
import fitz  # PyMuPDF
from pptx import Presentation
from pptx.util import Inches

LIGHT_THEME = """
QMainWindow {
    background-color: #F3F4F6;
}
QFrame#sidebar {
    background-color: #FFFFFF;
    border-right: 1px solid #E5E7EB;
}
QLabel {
    color: #1F2937;
}
QComboBox {
    background-color: #F9FAFB;
    border: 1px solid #D1D5DB;
    border-radius: 5px;
    padding: 5px;
    color: #1F2937;
}
QPushButton#conversion_card {
    background-color: #FFFFFF;
    border: 1px solid #E5E7EB;
    border-radius: 12px;
    color: #1F2937;
    font-size: 16px;
    font-weight: bold;
    text-align: center;
}
QPushButton#conversion_card:hover {
    background-color: #F9FAFB;
    border: 1px solid #D1D5DB;
}
QPushButton#conversion_card:disabled {
    background-color: #E5E7EB;
    color: #9CA3AF;
}
QProgressBar {
    border: 1px solid #E5E7EB;
    border-radius: 4px;
    background-color: #F3F4F6;
    text-align: center;
    color: #1F2937;
    font-weight: bold;
}
QProgressBar::chunk {
    background-color: #3B82F6;
    border-radius: 4px;
}
"""

DARK_THEME = """
QMainWindow {
    background-color: #111827;
}
QFrame#sidebar {
    background-color: #1F2937;
    border-right: 1px solid #374151;
}
QLabel {
    color: #F9FAFB;
}
QComboBox {
    background-color: #374151;
    border: 1px solid #4B5563;
    border-radius: 5px;
    padding: 5px;
    color: #F9FAFB;
}
QPushButton#conversion_card {
    background-color: #1F2937;
    border: 1px solid #374151;
    border-radius: 12px;
    color: #F9FAFB;
    font-size: 16px;
    font-weight: bold;
    text-align: center;
}
QPushButton#conversion_card:hover {
    background-color: #374151;
    border: 1px solid #4B5563;
}
QPushButton#conversion_card:disabled {
    background-color: #111827;
    color: #4B5563;
}
QProgressBar {
    border: 1px solid #374151;
    border-radius: 4px;
    background-color: #111827;
    text-align: center;
    color: #F9FAFB;
    font-weight: bold;
}
QProgressBar::chunk {
    background-color: #3B82F6;
    border-radius: 4px;
}
"""

class ConversionWorker(QThread):
    status_updated = Signal(str, str) # text, color_hex
    conversion_finished = Signal()
    
    def __init__(self, conversion_type, file_path):
        super().__init__()
        self.conversion_type = conversion_type
        self.file_path = file_path

    def run(self):
        # COM automation requires initialization in the worker thread
        pythoncom.CoInitialize()
        try:
            if self.conversion_type == "word_to_pdf":
                self.word_to_pdf(self.file_path)
            elif self.conversion_type == "excel_to_pdf":
                self.excel_to_pdf(self.file_path)
            elif self.conversion_type == "ppt_to_pdf":
                self.ppt_to_pdf(self.file_path)
            elif self.conversion_type == "pdf_to_word":
                self.pdf_to_word(self.file_path)
            elif self.conversion_type == "pdf_to_excel":
                self.pdf_to_excel(self.file_path)
            elif self.conversion_type == "pdf_to_ppt":
                self.pdf_to_ppt(self.file_path)
        finally:
            pythoncom.CoUninitialize()
            self.conversion_finished.emit()

    def get_output_dir(self):
        output_dir = os.path.join(os.getcwd(), "output")
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
        return output_dir

    def get_absolute_paths(self, input_file, ext):
        in_path = os.path.normpath(os.path.abspath(input_file))
        output_dir = self.get_output_dir()
        out_filename = Path(in_path).with_suffix(ext).name
        out_path = os.path.normpath(os.path.join(output_dir, out_filename))
        return in_path, out_path

    def word_to_pdf(self, file_path):
        try:
            in_path, out_path = self.get_absolute_paths(file_path, ".pdf")
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            doc = word.Documents.Open(in_path)
            doc.SaveAs(out_path, FileFormat=17) # 17 is wdFormatPDF
            doc.Close()
            word.Quit()
            self.status_updated.emit("✓ Success: Saved to output folder", "#10B981")
        except Exception as e:
            self.status_updated.emit(f"✗ Failed: {e}", "#EF4444")

    def excel_to_pdf(self, file_path):
        try:
            in_path, out_path = self.get_absolute_paths(file_path, ".pdf")
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Interactive = False
            excel.Visible = False
            wb = excel.Workbooks.Open(in_path)
            wb.ExportAsFixedFormat(0, out_path) # 0 is xlTypePDF
            wb.Close(False)
            excel.Quit()
            self.status_updated.emit("✓ Success: Saved to output folder", "#10B981")
        except Exception as e:
            self.status_updated.emit(f"✗ Failed: {e}", "#EF4444")

    def ppt_to_pdf(self, file_path):
        try:
            in_path, out_path = self.get_absolute_paths(file_path, ".pdf")
            ppt = win32com.client.DispatchEx("PowerPoint.Application")
            presentation = ppt.Presentations.Open(in_path, WithWindow=0)
            presentation.SaveAs(out_path, 32) # 32 is ppSaveAsPDF
            presentation.Close()
            ppt.Quit()
            self.status_updated.emit("✓ Success: Saved to output folder", "#10B981")
        except Exception as e:
            self.status_updated.emit(f"✗ Failed: {e}", "#EF4444")

    def pdf_to_word(self, pdf_path):
        try:
            in_path, out_path = self.get_absolute_paths(pdf_path, ".docx")
            cv = Converter(in_path)
            cv.convert(out_path)
            cv.close()
            self.status_updated.emit("✓ Success: Saved to output folder", "#10B981")
        except Exception as e:
            self.status_updated.emit(f"✗ Failed: {e}", "#EF4444")

    def pdf_to_excel(self, pdf_path):
        try:
            in_path, out_path = self.get_absolute_paths(pdf_path, ".xlsx")
            with pdfplumber.open(in_path) as pdf:
                all_tables = []
                for page in pdf.pages:
                    tables = page.extract_tables()
                    for table in tables:
                        if table:
                            df = pd.DataFrame(table[1:], columns=table[0])
                            all_tables.append(df)
                
                if all_tables:
                    with pd.ExcelWriter(out_path, engine='xlsxwriter') as writer:
                        for i, df in enumerate(all_tables):
                            df.to_excel(writer, sheet_name=f"Table_{i+1}", index=False)
                    self.status_updated.emit("✓ Success: Saved to output folder", "#10B981")
                else:
                    self.status_updated.emit("✗ Failed: No tables found in PDF", "#EF4444")
        except Exception as e:
            self.status_updated.emit(f"✗ Failed: {e}", "#EF4444")

    def pdf_to_ppt(self, pdf_path):
        try:
            in_path, out_path = self.get_absolute_paths(pdf_path, ".pptx")
            prs = Presentation()
            blank_slide_layout = prs.slide_layouts[6]
            
            doc = fitz.open(in_path)
            for page in doc:
                pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
                img_bytes = pix.tobytes("png")
                img_stream = io.BytesIO(img_bytes)
                
                slide = prs.slides.add_slide(blank_slide_layout)
                slide.shapes.add_picture(img_stream, Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)
                
            prs.save(out_path)
            doc.close()
            self.status_updated.emit("✓ Success: Saved to output folder", "#10B981")
        except Exception as e:
            self.status_updated.emit(f"✗ Failed: {e}", "#EF4444")


class ConversionCard(QPushButton):
    def __init__(self, text, parent=None):
        super().__init__(text, parent)
        self.setObjectName("conversion_card")
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumHeight(70)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        
        # Drop shadow effect for depth
        self.shadow = QGraphicsDropShadowEffect(self)
        self.shadow.setBlurRadius(8)
        self.shadow.setColor(QColor(0, 0, 0, 40))
        self.shadow.setOffset(0, 2)
        self.setGraphicsEffect(self.shadow)
        
        # Hover Animations
        self.anim_blur = QPropertyAnimation(self.shadow, b"blurRadius")
        self.anim_blur.setDuration(250)
        self.anim_blur.setEasingCurve(QEasingCurve.OutCubic)
        
        self.anim_offset = QPropertyAnimation(self.shadow, b"yOffset")
        self.anim_offset.setDuration(250)
        self.anim_offset.setEasingCurve(QEasingCurve.OutCubic)

    def enterEvent(self, event):
        if not self.isEnabled():
            return super().enterEvent(event)
        self.anim_blur.stop()
        self.anim_blur.setEndValue(15)
        self.anim_blur.start()
        
        self.anim_offset.stop()
        self.anim_offset.setEndValue(5)
        self.anim_offset.start()
        super().enterEvent(event)

    def leaveEvent(self, event):
        self.anim_blur.stop()
        self.anim_blur.setEndValue(8)
        self.anim_blur.start()
        
        self.anim_offset.stop()
        self.anim_offset.setEndValue(2)
        self.anim_offset.start()
        super().leaveEvent(event)

class UniversalConverterApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Universal Office/PDF Converter")
        self.resize(800, 500)
        self.setMinimumSize(750, 450)
        
        # Central widget and main layout
        self.central_widget = QWidget()
        self.setCentralWidget(self.central_widget)
        self.main_layout = QHBoxLayout(self.central_widget)
        self.main_layout.setContentsMargins(0, 0, 0, 0)
        self.main_layout.setSpacing(0)
        
        self.setup_sidebar()
        self.setup_content()
        
        # Initial Theme
        self.change_theme("Dark")
        
        # Trigger staggered entry animation
        for i, card in enumerate(self.cards):
            QTimer.singleShot((i + 1) * 100, card.show)

    def setup_sidebar(self):
        self.sidebar = QFrame()
        self.sidebar.setObjectName("sidebar")
        self.sidebar.setFixedWidth(240)
        
        self.sidebar_layout = QVBoxLayout(self.sidebar)
        self.sidebar_layout.setContentsMargins(25, 40, 25, 40)
        
        self.logo_label = QLabel("Universal\nConverter")
        font = QFont()
        font.setPointSize(22)
        font.setBold(True)
        self.logo_label.setFont(font)
        
        self.sidebar_layout.addWidget(self.logo_label)
        self.sidebar_layout.addStretch()
        
        self.theme_label = QLabel("Appearance Mode:")
        font_theme = QFont()
        font_theme.setPointSize(10)
        self.theme_label.setFont(font_theme)
        
        self.theme_combo = QComboBox()
        self.theme_combo.addItems(["Dark", "Light", "System"])
        self.theme_combo.currentTextChanged.connect(self.change_theme)
        self.theme_combo.setMinimumHeight(35)
        
        self.sidebar_layout.addWidget(self.theme_label)
        self.sidebar_layout.addSpacing(5)
        self.sidebar_layout.addWidget(self.theme_combo)
        
        self.main_layout.addWidget(self.sidebar)

    def setup_content(self):
        self.content = QWidget()
        self.content_layout = QVBoxLayout(self.content)
        self.content_layout.setContentsMargins(50, 50, 50, 50)
        self.content_layout.setSpacing(20)
        
        self.header_label = QLabel("Select a conversion option below:")
        font_header = QFont()
        font_header.setPointSize(18)
        font_header.setBold(True)
        self.header_label.setFont(font_header)
        
        self.content_layout.addWidget(self.header_label)
        
        # Grid for cards
        self.grid_layout = QGridLayout()
        self.grid_layout.setSpacing(20)
        
        self.cards = []
        conversions = [
            ("📝 Word ➔ 📄 PDF", "word_to_pdf"),
            ("📊 Excel ➔ 📄 PDF", "excel_to_pdf"),
            ("📽️ PPT ➔ 📄 PDF", "ppt_to_pdf"),
            ("📄 PDF ➔ 📝 Word", "pdf_to_word"),
            ("📄 PDF ➔ 📊 Excel", "pdf_to_excel"),
            ("📄 PDF ➔ 📽️ PPT", "pdf_to_ppt")
        ]
        
        for i, (text, conv_type) in enumerate(conversions):
            btn = ConversionCard(text, parent=self.content)
            # Late-binding resolution:
            btn.clicked.connect(lambda checked=False, ct=conv_type: self.start_conversion(ct))
            self.grid_layout.addWidget(btn, i // 2, i % 2)
            self.cards.append(btn)
            btn.hide() # Hidden initially for animation
            
        self.content_layout.addLayout(self.grid_layout)
        self.content_layout.addStretch()
        
        # Status area
        self.status_label = QLabel("")
        font_status = QFont()
        font_status.setPointSize(12)
        font_status.setBold(True)
        self.status_label.setFont(font_status)
        self.content_layout.addWidget(self.status_label, alignment=Qt.AlignCenter)
        
        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setFixedHeight(24)
        self.progress_bar.hide()
        self.content_layout.addWidget(self.progress_bar)
        
        self.main_layout.addWidget(self.content)

    def change_theme(self, theme_name):
        if theme_name == "System":
            # For simplicity, fallback to Dark
            theme_name = "Dark" 
            
        if theme_name == "Dark":
            self.setStyleSheet(DARK_THEME)
        else:
            self.setStyleSheet(LIGHT_THEME)

    def set_status(self, text, color=None):
        if color:
            self.status_label.setStyleSheet(f"color: {color};")
            self.last_status_color = color
        else:
            self.status_label.setStyleSheet("")
            self.last_status_color = None
        self.status_label.setText(text)

    def start_conversion(self, conversion_type):
        filetypes = ""
        if conversion_type == "word_to_pdf":
            filetypes = "Word Documents (*.docx *.doc)"
        elif conversion_type == "excel_to_pdf":
            filetypes = "Excel Files (*.xlsx *.xls)"
        elif conversion_type == "ppt_to_pdf":
            filetypes = "PowerPoint Files (*.pptx *.ppt)"
        elif conversion_type.startswith("pdf_to"):
            filetypes = "PDF Files (*.pdf)"

        file_path, _ = QFileDialog.getOpenFileName(self, "Select File", "", filetypes)
        
        if file_path:
            self.set_status("Converting... Please wait.", "#F59E0B")
            for card in self.cards:
                card.setDisabled(True)
            self.progress_bar.setValue(0)
            self.progress_bar.setFormat("0% - Calculating time...")
            self.progress_bar.show()
            
            # Start simulated progress
            self.elapsed_ms = 0
            self.estimated_ms = 12000 # 12 seconds estimation
            if not hasattr(self, 'progress_timer'):
                self.progress_timer = QTimer()
                self.progress_timer.timeout.connect(self.update_progress)
            self.progress_timer.start(50)
            
            # Start worker thread
            self.worker = ConversionWorker(conversion_type, file_path)
            self.worker.status_updated.connect(self.set_status)
            self.worker.conversion_finished.connect(self.on_conversion_finished)
            self.worker.start()
        else:
            self.set_status("Conversion cancelled.", "#9CA3AF")

    def update_progress(self):
        self.elapsed_ms += 50
        if self.elapsed_ms < self.estimated_ms:
            # Smoothly go to 90% using an ease-out quad curve
            t = self.elapsed_ms / self.estimated_ms
            progress = (1 - (1 - t) * (1 - t)) * 90
            rem_s = max(1, (self.estimated_ms - self.elapsed_ms) // 1000)
            self.progress_bar.setValue(int(progress))
            self.progress_bar.setFormat(f"{int(progress)}% - Time remaining: ~{rem_s}s")
        else:
            # Creep from 90% to 99%
            extra_time = self.elapsed_ms - self.estimated_ms
            progress = 90 + 9 * (1 - math.exp(-extra_time / 3000))
            self.progress_bar.setValue(int(progress))
            self.progress_bar.setFormat(f"{int(progress)}% - Finishing up...")

    def on_conversion_finished(self):
        if hasattr(self, 'progress_timer'):
            self.progress_timer.stop()
            
        is_success = getattr(self, 'last_status_color', '') == "#10B981"
        
        if is_success:
            self.progress_bar.setFormat("%p% - Complete!")
            self.finish_anim = QPropertyAnimation(self.progress_bar, b"value")
            self.finish_anim.setDuration(400)
            self.finish_anim.setStartValue(self.progress_bar.value())
            self.finish_anim.setEndValue(100)
            self.finish_anim.start()
        else:
            self.progress_bar.setFormat("Failed")
            
        QTimer.singleShot(2000, self.reset_ui)

    def reset_ui(self):
        for card in self.cards:
            card.setDisabled(False)
        self.progress_bar.hide()
        self.progress_bar.setValue(0)

if __name__ == "__main__":
    app = QApplication(sys.argv)
    
    # Optional: Set a nice global font
    app_font = QFont("Segoe UI", 10)
    app.setFont(app_font)
    
    window = UniversalConverterApp()
    window.show()
    sys.exit(app.exec())