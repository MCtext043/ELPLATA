"""
QR Excel Processor - Desktop Application
Десктопное приложение для обработки QR-кодов в Excel файлах
Совместимость с Python 3.12+
"""

import sys
import os
import io
import logging
from pathlib import Path
from datetime import datetime

# Импорт с обработкой ошибок для совместимости
try:
    from PyQt5.QtWidgets import (
        QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
        QPushButton, QLabel, QFileDialog, QTextEdit, QProgressBar,
        QGroupBox, QGridLayout, QMessageBox, QLineEdit, QCheckBox
    )
    from PyQt5.QtCore import QThread, pyqtSignal, Qt
    from PyQt5.QtGui import QFont, QIcon, QPixmap
except ImportError:
    print("Ошибка: PyQt5 не установлен. Установите: pip install PyQt5")
    sys.exit(1)

try:
    from openpyxl import load_workbook
except ImportError:
    print("Ошибка: openpyxl не установлен. Установите: pip install openpyxl")
    sys.exit(1)

try:
    from PIL import Image, ImageOps, ImageEnhance
except ImportError:
    print("Ошибка: Pillow не установлен. Установите: pip install Pillow")
    sys.exit(1)

try:
    import numpy as np
except ImportError:
    print("Ошибка: numpy не установлен. Установите: pip install numpy")
    sys.exit(1)

try:
    import cv2
except ImportError:
    print("Ошибка: opencv-python не установлен. Установите: pip install opencv-python")
    sys.exit(1)

try:
    import zxingcpp
except ImportError:
    print("Ошибка: zxing-cpp не установлен. Установите: pip install zxing-cpp")
    sys.exit(1)

try:
    from pyzbar.pyzbar import decode as zbar_decode
    HAS_ZBAR = True
except Exception:
    HAS_ZBAR = False

# Настройка логирования
logging.basicConfig(level=logging.INFO, format="%(message)s")


class QRProcessor(QThread):
    """Поток для обработки QR-кодов"""
    progress = pyqtSignal(int)
    log = pyqtSignal(str)
    finished = pyqtSignal(bool, int, int)  # success, ok_count, fail_count

    def __init__(self, source_file, target_file):
        super().__init__()
        self.source_file = source_file
        self.target_file = target_file
        self.is_running = True

    def stop(self):
        self.is_running = False

    def run(self):
        try:
            self.process_all_qrs()
        except Exception as e:
            self.log.emit(f"Ошибка: {str(e)}")
            import traceback
            self.log.emit(traceback.format_exc())
            self.finished.emit(False, 0, 0)

    # ---------- Подготовка изображения ----------
    def prepare_variants(self, image_bytes):
        """Создает несколько вариантов изображения для повышения
        вероятности успешного распознавания QR."""
        img = Image.open(io.BytesIO(image_bytes)).convert("RGBA")

        bg = Image.new("RGBA", img.size, "WHITE")
        bg.alpha_composite(img)
        rgb = bg.convert("RGB")

        variants = []

        # оригинал
        variants.append(rgb)

        # оттенки серого
        gray = ImageOps.grayscale(rgb)
        variants.append(gray)

        # увеличенный
        variants.append(gray.resize((gray.width * 2, gray.height * 2)))

        # высокий контраст
        contrast = ImageEnhance.Contrast(gray).enhance(2.5)
        variants.append(contrast)

        # бинаризация
        thr = contrast.point(lambda p: 255 if p > 140 else 0)
        variants.append(thr)

        # OpenCV адаптивная бинаризация
        cv_img = np.array(gray)
        cv_img = cv2.adaptiveThreshold(
            cv_img,
            255,
            cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
            cv2.THRESH_BINARY,
            31,
            5,
        )
        variants.append(Image.fromarray(cv_img))

        return variants

    # ---------- ZXing ----------
    def decode_zxing(self, img):
        """Пытается прочитать QR через ZXing."""
        try:
            result = zxingcpp.read_barcode(img)
            if result:
                return result.text
        except Exception:
            pass
        return None

    # ---------- pyzbar ----------
    def decode_pyzbar(self, img):
        """Резервное распознавание через pyzbar."""
        if not HAS_ZBAR:
            return None

        try:
            codes = zbar_decode(img)
            if codes:
                return codes[0].data.decode("utf-8", errors="ignore")
        except Exception:
            pass

        return None

    # ---------- Основное распознавание ----------
    def decode_image_bytes(self, image_bytes):
        """Перебирает варианты изображения и движки распознавания."""
        for variant in self.prepare_variants(image_bytes):

            text = self.decode_zxing(variant)
            if text:
                break

            text = self.decode_pyzbar(variant)
            if text:
                break
        else:
            return None

        # исправление cp1251
        try:
            text = text.encode("latin1").decode("cp1251")
        except Exception:
            pass

        return text

    # ---------- Разбор ГОСТ QR ----------
    def parse_gost_qr(self, text):
        if not text:
            return {}

        data = {}

        parts = text.split("|")

        if parts:
            data["Format"] = parts[0]

        for part in parts[1:]:
            if "=" in part:
                k, v = part.split("=", 1)
                data[k] = v

        return data

    # ---------- Обработка ----------
    def process_all_qrs(self):
        source = load_workbook(self.source_file)
        sheet = source.active

        target = load_workbook(self.target_file)
        ws = target.active

        # строим индекс ЛС → строка
        ls_index = {}

        for row in range(2, ws.max_row + 1):
            val = ws.cell(row=row, column=1).value
            if val:
                ls_index[str(val).strip()] = row

        self.log.emit(f"Загружено изображений: {len(sheet._images)}")
        self.log.emit(f"Найдено записей в целевом файле: {len(ls_index)}")

        ok = 0
        fail = 0
        total = len(sheet._images)

        for i, img in enumerate(sheet._images, 1):
            if not self.is_running:
                self.log.emit("Обработка прервана пользователем")
                break

            self.log.emit(f"\n[{i}/{total}] Обработка...")

            qr = self.decode_image_bytes(img._data())

            if not qr:
                self.log.emit(f"  ❌ QR не найден")
                fail += 1
                self.progress.emit(int((i / total) * 100))
                continue

            info = self.parse_gost_qr(qr)

            ls = info.get("persAcc", "").strip()

            if ls not in ls_index:
                self.log.emit(f"  ❌ ЛС {ls} отсутствует в целевом файле")
                fail += 1
                self.progress.emit(int((i / total) * 100))
                continue

            row = ls_index[ls]

            purpose = info.get("Purpose", "")
            group = "гр. 1"

            if "гр. " in purpose:
                try:
                    group = "гр. " + purpose.split("гр. ")[1].split()[0]
                except Exception:
                    pass

            fio = info.get("childFio", "")

            parts = fio.split()
            if len(parts) >= 2:
                fio = parts[0] + " " + parts[1]

            ws.cell(row=row, column=3).value = group
            ws.cell(row=row, column=4).value = fio
            ws.cell(row=row, column=5).value = group
            ws.cell(row=row, column=6).value = "Устиновский район"
            ws.cell(row=row, column=7).value = info.get("PayeeINN", "") + "_1"

            cbc = info.get("CBC", "")
            ws.cell(row=row, column=8).value = cbc[-4:] if len(cbc) >= 4 else ""

            ws.cell(row=row, column=9).value = info.get("OKTMO", "")

            s = info.get("Sum", "0")
            value = int(s) / 100 if s.isdigit() else 0

            cell = ws.cell(row=row, column=10)
            cell.value = value
            cell.number_format = "0.00"

            ok += 1
            self.log.emit(f"  ✅ OK: {ls} - {fio}")
            self.progress.emit(int((i / total) * 100))

        target.save(self.target_file)

        self.log.emit(f"\n{'='*50}")
        self.log.emit(f"Обработка завершена!")
        self.log.emit(f"✅ Успешно: {ok}")
        self.log.emit(f"❌ Ошибок: {fail}")
        self.log.emit(f"📁 Результат сохранен: {self.target_file}")
        self.log.emit(f"{'='*50}")

        self.finished.emit(True, ok, fail)


class MainWindow(QMainWindow):
    """Главное окно приложения"""

    def __init__(self):
        super().__init__()
        self.processor = None
        self.source_file = ""
        self.target_file = ""
        self.init_ui()

    def init_ui(self):
        self.setWindowTitle("QR Excel Processor")
        self.setFixedSize(800, 650)

        # Центральный виджет
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        layout = QVBoxLayout(central_widget)
        layout.setSpacing(15)

        # Заголовок
        title = QLabel("📱 QR Excel Processor")
        title.setFont(QFont("Arial", 18, QFont.Bold))
        title.setAlignment(Qt.AlignCenter)
        layout.addWidget(title)

        # Группа выбора файлов
        file_group = QGroupBox("Выбор файлов")
        file_layout = QGridLayout()

        # Исходный файл
        file_layout.addWidget(QLabel("📄 Исходный файл (с QR):"), 0, 0)
        self.source_path = QLineEdit()
        self.source_path.setReadOnly(True)
        file_layout.addWidget(self.source_path, 0, 1)
        self.source_btn = QPushButton("Обзор")
        self.source_btn.clicked.connect(self.select_source_file)
        file_layout.addWidget(self.source_btn, 0, 2)

        # Целевой файл
        file_layout.addWidget(QLabel("📄 Целевой файл (ИТОГ):"), 1, 0)
        self.target_path = QLineEdit()
        self.target_path.setReadOnly(True)
        file_layout.addWidget(self.target_path, 1, 1)
        self.target_btn = QPushButton("Обзор")
        self.target_btn.clicked.connect(self.select_target_file)
        file_layout.addWidget(self.target_btn, 1, 2)

        file_group.setLayout(file_layout)
        layout.addWidget(file_group)

        # Группа управления
        control_group = QGroupBox("Управление")
        control_layout = QHBoxLayout()

        self.process_btn = QPushButton("▶ Старт обработки")
        self.process_btn.setStyleSheet("QPushButton { background-color: #4CAF50; color: white; font-weight: bold; }")
        self.process_btn.clicked.connect(self.start_processing)
        self.process_btn.setEnabled(False)
        control_layout.addWidget(self.process_btn)

        self.stop_btn = QPushButton("⏹ Стоп")
        self.stop_btn.setStyleSheet("QPushButton { background-color: #f44336; color: white; font-weight: bold; }")
        self.stop_btn.clicked.connect(self.stop_processing)
        self.stop_btn.setEnabled(False)
        control_layout.addWidget(self.stop_btn)

        control_layout.addStretch()
        control_group.setLayout(control_layout)
        layout.addWidget(control_group)

        # Прогресс бар
        self.progress = QProgressBar()
        self.progress.setValue(0)
        layout.addWidget(self.progress)

        # Лог
        log_group = QGroupBox("Лог обработки")
        log_layout = QVBoxLayout()

        self.log_area = QTextEdit()
        self.log_area.setReadOnly(True)
        self.log_area.setFont(QFont("Consolas", 10))
        log_layout.addWidget(self.log_area)

        clear_btn = QPushButton("Очистить лог")
        clear_btn.clicked.connect(self.clear_log)
        log_layout.addWidget(clear_btn)

        log_group.setLayout(log_layout)
        layout.addWidget(log_group)

        # Статус бар
        self.statusBar().showMessage("Готов к работе")

    def select_source_file(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Выберите файл с QR-кодами",
            "",
            "Excel Files (*.xlsx *.xls);;All Files (*)"
        )
        if file_path:
            self.source_file = file_path
            self.source_path.setText(file_path)
            self.update_buttons()

    def select_target_file(self):
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "Выберите целевой файл",
            "ИТОГ.xlsx",
            "Excel Files (*.xlsx)"
        )
        if file_path:
            self.target_file = file_path
            self.target_path.setText(file_path)
            self.update_buttons()

    def update_buttons(self):
        if self.source_file and self.target_file:
            self.process_btn.setEnabled(True)
            self.statusBar().showMessage("Все файлы выбраны. Нажмите 'Старт обработки'")
        else:
            self.process_btn.setEnabled(False)

    def start_processing(self):
        if not self.source_file or not self.target_file:
            QMessageBox.warning(self, "Ошибка", "Выберите оба файла!")
            return

        # Проверка существования исходного файла
        if not os.path.exists(self.source_file):
            QMessageBox.warning(self, "Ошибка", f"Файл {self.source_file} не найден!")
            return

        # Проверка существования целевого файла
        if not os.path.exists(self.target_file):
            reply = QMessageBox.question(
                self,
                "Создать файл?",
                f"Файл {self.target_file} не существует. Создать новый?",
                QMessageBox.Yes | QMessageBox.No
            )
            if reply == QMessageBox.No:
                return
            # Создаем пустой файл
            from openpyxl import Workbook
            wb = Workbook()
            wb.save(self.target_file)

        self.log_area.clear()
        self.log_area.append("🚀 Запуск обработки...")
        self.log_area.append("=" * 50)

        self.process_btn.setEnabled(False)
        self.stop_btn.setEnabled(True)
        self.source_btn.setEnabled(False)
        self.target_btn.setEnabled(False)

        self.progress.setValue(0)

        # Запуск обработки в потоке
        self.processor = QRProcessor(self.source_file, self.target_file)
        self.processor.progress.connect(self.update_progress)
        self.processor.log.connect(self.add_log)
        self.processor.finished.connect(self.processing_finished)
        self.processor.start()

        self.statusBar().showMessage("⏳ Идет обработка...")

    def stop_processing(self):
        if self.processor and self.processor.isRunning():
            reply = QMessageBox.question(
                self,
                "Остановить обработку?",
                "Вы уверены, что хотите остановить обработку?",
                QMessageBox.Yes | QMessageBox.No
            )
            if reply == QMessageBox.Yes:
                self.processor.stop()
                self.add_log("⏹ Остановка обработки...")
                self.statusBar().showMessage("⏹ Остановка...")

    def processing_finished(self, success, ok_count, fail_count):
        self.process_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        self.source_btn.setEnabled(True)
        self.target_btn.setEnabled(True)

        if success:
            self.statusBar().showMessage(f"✅ Обработка завершена. Успешно: {ok_count}, Ошибок: {fail_count}")
        else:
            self.statusBar().showMessage("❌ Обработка завершена с ошибкой")

    def update_progress(self, value):
        self.progress.setValue(value)

    def add_log(self, message):
        self.log_area.append(message)
        # Автоскролл вниз
        scrollbar = self.log_area.verticalScrollBar()
        scrollbar.setValue(scrollbar.maximum())

    def clear_log(self):
        self.log_area.clear()

    def closeEvent(self, event):
        if self.processor and self.processor.isRunning():
            reply = QMessageBox.question(
                self,
                "Закрыть приложение?",
                "Обработка еще выполняется. Закрыть приложение?",
                QMessageBox.Yes | QMessageBox.No
            )
            if reply == QMessageBox.Yes:
                self.processor.stop()
                self.processor.wait()
                event.accept()
            else:
                event.ignore()
        else:
            event.accept()


def main():
    app = QApplication(sys.argv)
    app.setStyle('Fusion')

    # Установка иконки приложения (опционально)
    # app.setWindowIcon(QIcon('icon.png'))

    window = MainWindow()
    window.show()

    sys.exit(app.exec_())


if __name__ == "__main__":
    main()