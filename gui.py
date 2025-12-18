import sys
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout,
    QPushButton, QLineEdit, QLabel, QListWidget, QMessageBox, QFileDialog, QScrollArea,
    QListWidgetItem, QFrame, QCheckBox, QInputDialog, QDialogButtonBox
)
from PyQt6.QtCore import Qt
import zipfile
import os

from logic import (
    sanitize_filename, load_product_list, extract_and_save_info,
    process_excel_files, process_uploaded_file_core, process_and_move_subfolders
)

class FileManagerApp(QMainWindow):
    """
    Основной класс графического интерфейса приложения для управления файлами.
    Предоставляет функционал для загрузки, удаления, поиска и экспорта Excel-файлов.
    """
    def __init__(self, root_folder):
        super().__init__()
        self.root_folder = root_folder
        self.current_folder = self.root_folder
        self.setWindowTitle("Менеджер файлов")
        self.setGeometry(100, 100, 1000, 600)

        # Настройка стилей интерфейса
        self.setStyleSheet("""
            QPushButton {
                padding: 8px; font-size: 12px; border-radius: 5px; background-color: #0078d4; color: white; min-width: 113px;
            }
            QPushButton:hover { background-color: #005ea2; }
            QLineEdit {
                padding: 6px; font-size: 12px; border: 2px solid #0078d4; border-radius: 4px; background-color: #ffffff;
            }
            QLineEdit:focus { border: 2px solid #005ea2; background-color: #f0f8ff; }
            QListWidget { font-size: 12px; border: 1px solid #ccc; border-radius: 4px; padding: 5px; }
            QLabel { font-size: 12px; }
            #file_list_frame { border: 2px solid #0078d4; border-radius: 5px; padding: 5px; }
            QScrollArea { border: 1px solid #ddd; border-radius: 4px; min-height: 100px; max-height: 500px; }
            QScrollBar:vertical { border: 1px solid #ddd; background: #f1f1f1; width: 12px; margin: 0px; border-radius: 4px; }
            QScrollBar::handle:vertical { background: #0078d4; min-height: 20px; border-radius: 4px; }
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0px; }
            QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical { background: none; }
            QScrollBar:horizontal { border: 1px solid #ddd; background: #f1f1f1; height: 12px; margin: 0px; border-radius: 4px; }
            QScrollBar::handle:horizontal { background: #0078d4; min-width: 20px; border-radius: 4px; }
            QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal { width: 0px; }
            QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal { background: none; }
            QCheckBox { padding: 4px 8px; margin: 2px 0; font-size: 12px; background-color: #ffffff; border-bottom: 1px solid #eee; spacing: 8px; }
            QCheckBox::indicator { width: 16px; height: 16px; border: 1px solid #aaa; background-color: #fff; border-radius: 3px; }
            QCheckBox::indicator:checked { background-color: #0078d4; border: 1px solid #0078d4; }
            QCheckBox::indicator:unchecked:hover { border: 1px solid #0078d4; }
            QComboBox { padding: 6px; font-size: 12px; border: 2px solid #0078d4; border-radius: 4px; background-color: #ffffff; }
            QComboBox:focus { border: 2px solid #005ea2; background-color: #f0f8ff; }
            QComboBox::drop-down { width: 20px; border-left: 1px solid #0078d4; }
            QComboBox::down-arrow { image: url(:/icons/down-arrow.png); }
        """)

        # Настройка основного макета
        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        main_layout = QGridLayout()
        main_widget.setLayout(main_layout)

        # Верхняя панель с кнопками
        top_layout = QHBoxLayout()
        button_layout = QHBoxLayout()
        self.open_button = QPushButton("Открыть файл")
        self.open_button.clicked.connect(self.open_file)
        button_layout.addWidget(self.open_button)

        self.delete_button = QPushButton("Удалить файл")
        self.delete_button.clicked.connect(self.delete_file)
        button_layout.addWidget(self.delete_button)

        self.upload_button = QPushButton("Загрузить файл")
        self.upload_button.clicked.connect(self.upload_file)
        button_layout.addWidget(self.upload_button)

        self.export_button = QPushButton("Экспорт файлов")
        self.export_button.clicked.connect(self.export_files)
        button_layout.addWidget(self.export_button)

        top_layout.addLayout(button_layout)
        top_layout.addStretch()
        main_layout.addLayout(top_layout, 1, 0, 1, 2)

        # Левая панель с поиском и фильтрами
        left_panel = QWidget()
        left_layout = QVBoxLayout()
        left_panel.setLayout(left_layout)
        left_panel.setFixedWidth(400)
        left_panel.setStyleSheet("border: 1px solid #ddd; border-radius: 4px;")

        self.search_entry = QLineEdit()
        self.search_entry.setPlaceholderText("Введите название файла")
        left_layout.addWidget(self.search_entry)
        self.search_button = QPushButton("Поиск")
        self.search_button.clicked.connect(self.search_files)
        left_layout.addWidget(self.search_button)

        separator = QFrame()
        separator.setFrameShape(QFrame.Shape.HLine)
        separator.setFrameShadow(QFrame.Shadow.Sunken)
        left_layout.addWidget(separator)

        advanced_label = QLabel("Расширенный поиск:")
        advanced_label.setStyleSheet("font-weight: bold;")
        left_layout.addWidget(advanced_label)

        self.nomenclature_search = QLineEdit()
        self.nomenclature_search.setPlaceholderText("Поиск номенклатуры")
        left_layout.addWidget(self.nomenclature_search)
        scroll_nomenclature = QScrollArea()
        nomenclature_widget = QWidget()
        self.nomenclature_layout = QVBoxLayout()
        nomenclature_widget.setLayout(self.nomenclature_layout)
        self.nomenclature_checks = []
        self.nomenclature_layout.addStretch()
        scroll_nomenclature.setWidget(nomenclature_widget)
        scroll_nomenclature.setWidgetResizable(True)
        left_layout.addWidget(scroll_nomenclature)

        self.units_search = QLineEdit()
        self.units_search.setPlaceholderText("Поиск единиц измерения")
        left_layout.addWidget(self.units_search)
        scroll_units = QScrollArea()
        units_widget = QWidget()
        self.units_layout = QVBoxLayout()
        units_widget.setLayout(self.units_layout)
        self.units_checks = []
        self.units_layout.addStretch()
        scroll_units.setWidget(units_widget)
        scroll_units.setWidgetResizable(True)
        left_layout.addWidget(scroll_units)

        self.year_search = QLineEdit()
        self.year_search.setPlaceholderText("Поиск года")
        left_layout.addWidget(self.year_search)
        scroll_year = QScrollArea()
        year_widget = QWidget()
        self.year_layout = QVBoxLayout()
        year_widget.setLayout(self.year_layout)
        self.year_checks = []
        self.year_layout.addStretch()
        scroll_year.setWidget(year_widget)
        scroll_year.setWidgetResizable(True)
        left_layout.addWidget(scroll_year)

        left_layout.addStretch()

        self.nomenclature_search.textChanged.connect(self.filter_checkboxes)
        self.units_search.textChanged.connect(self.filter_checkboxes)
        self.year_search.textChanged.connect(self.filter_checkboxes)

        main_layout.addWidget(left_panel, 2, 0)

        # Правая панель со списком файлов
        right_panel = QWidget()
        right_layout = QVBoxLayout()
        right_panel.setLayout(right_layout)

        file_list_frame = QFrame()
        file_list_frame.setObjectName("file_list_frame")
        file_list_layout = QVBoxLayout()
        file_list_frame.setLayout(file_list_layout)

        self.file_list = QListWidget()
        scroll_area = QScrollArea()
        scroll_area.setWidget(self.file_list)
        scroll_area.setWidgetResizable(True)
        file_list_layout.addWidget(scroll_area)

        right_layout.addWidget(file_list_frame)
        main_layout.addWidget(right_panel, 2, 1)
        main_layout.setColumnStretch(1, 1)

        # Инициализация списка файлов и фильтров
        self.load_unique_values()
        self.update_file_list(show_message=False)

    def export_files(self):
        """Экспортирует выбранные файлы и их txt-описания в ZIP-архив, структурированный по годам."""
        if not self.current_folder:
            return
        files_to_archive = []
        for index in range(self.file_list.count()):
            item = self.file_list.item(index)
            if item.data(Qt.ItemDataRole.UserRole) != "placeholder":
                files_to_archive.append(item.text())

        if not files_to_archive:
            QMessageBox.information(self, "Информация", "В списке нет файлов для экспорта.")
            return

        try:
            archive_path, _ = QFileDialog.getSaveFileName(self, "Сохранить архив", "", "ZIP files (*.zip)")
            if not archive_path:
                return
            with zipfile.ZipFile(archive_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
                for filename in files_to_archive:
                    base_name = os.path.splitext(filename)[0]
                    info_filename = f"{base_name}_info.txt"
                    info_filepath = os.path.join(self.current_folder, info_filename)
                    year = "Неизвестно"
                    if os.path.exists(info_filepath):
                        with open(info_filepath, 'r', encoding='utf-8') as f:
                            for line in f:
                                if line.startswith("Год:"):
                                    year = line.replace("Год:", "").strip()
                                    break
                    file_path = os.path.join(self.current_folder, filename)
                    zipf.write(file_path, os.path.join(year, filename))
                    if os.path.exists(info_filepath):
                        zipf.write(info_filepath, os.path.join(year, info_filename))
            QMessageBox.information(self, "Успех", f"Архив успешно создан: {archive_path}")
        except Exception as e:
            QMessageBox.critical(self, "Ошибка", f"Не удалось создать архив: {e}")

    def load_unique_values(self):
        """Загружает уникальные значения года, номенклатуры и единиц измерения из txt-файлов для фильтров."""
        if not self.current_folder:
            return
        years = set()
        nomenclatures = set()
        units = set()
        try:
            for filename in os.listdir(self.current_folder):
                if filename.endswith('_info.txt'):
                    filepath = os.path.join(self.current_folder, filename)
                    try:
                        with open(filepath, 'r', encoding='utf-8') as f:
                            lines = f.readlines()
                            for line in lines:
                                if line.startswith("Год:"):
                                    year = line.replace("Год:", "").strip()
                                    if year and year != "Неизвестно":
                                        years.add(year)
                                elif line.startswith("Номенклатура:"):
                                    nomenclature = line.replace("Номенклатура:", "").strip()
                                    if nomenclature and nomenclature != "Неизвестно":
                                        nomenclatures.add(nomenclature)
                                elif line.startswith("Мера исчисления:"):
                                    unit = line.replace("Мера исчисления:", "").strip()
                                    if unit and unit != "Неизвестно":
                                        units.add(unit)
                    except Exception as e:
                        print(f"Ошибка при чтении {filename}: {e}")
                        continue
        except Exception as e:
            print(f"Ошибка при доступе к папке {self.current_folder}: {e}")

        # Очистка текущих чекбоксов
        for cb in self.nomenclature_checks:
            cb.deleteLater()
        for cb in self.units_checks:
            cb.deleteLater()
        for cb in self.year_checks:
            cb.deleteLater()
        self.nomenclature_checks = []
        self.units_checks = []
        self.year_checks = []

        while self.nomenclature_layout.count():
            item = self.nomenclature_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
        while self.units_layout.count():
            item = self.units_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
        while self.year_layout.count():
            item = self.year_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()

        # Добавление новых чекбоксов
        for nomenclature in sorted(nomenclatures):
            cb = QCheckBox(nomenclature)
            self.nomenclature_checks.append(cb)
            self.nomenclature_layout.addWidget(cb)
        for unit in sorted(units):
            cb = QCheckBox(unit)
            self.units_checks.append(cb)
            self.units_layout.addWidget(cb)
        for year in sorted(years):
            cb = QCheckBox(year)
            self.year_checks.append(cb)
            self.year_layout.addWidget(cb)

        self.nomenclature_layout.addStretch()
        self.units_layout.addStretch()
        self.year_layout.addStretch()

    def filter_checkboxes(self):
        """Фильтрует чекбоксы в зависимости от текста в полях поиска."""
        nomenclature_filter = self.nomenclature_search.text().lower()
        units_filter = self.units_search.text().lower()
        year_filter = self.year_search.text().lower()
        for cb in self.nomenclature_checks:
            cb.setVisible(nomenclature_filter in cb.text().lower())
        for cb in self.units_checks:
            cb.setVisible(units_filter in cb.text().lower())
        for cb in self.year_checks:
            cb.setVisible(year_filter in cb.text().lower())

    def update_file_list(self, search_term="", nomenclature_filters=None, units_filters=None, year_filters=None, show_message=False):
        """
        Обновляет список файлов в интерфейсе, фильтруя по имени файла, номенклатуре, единицам измерения и году.
        Если файлов нет, отображает сообщение-заглушку.
        """
        try:
            if not self.current_folder:
                return
            if not os.path.exists(self.current_folder):
                QMessageBox.critical(self, "Ошибка", f"Папка {self.current_folder} не найдена.")
                return

            self.file_list.clear()
            file_count = 0
            for filename in os.listdir(self.current_folder):
                if filename.endswith(('.xlsx', '.xls')):
                    try:
                        matches = True
                        base_name = os.path.splitext(filename)[0]
                        info_filepath = os.path.join(self.current_folder, f"{base_name}_info.txt")
                        if search_term and search_term.lower() not in filename.lower():
                            matches = False
                        year, nomenclature, unit = "Неизвестно", "Неизвестно", "Неизвестно"
                        if os.path.exists(info_filepath):
                            with open(info_filepath, 'r', encoding='utf-8') as f:
                                lines = f.readlines()
                                for line in lines:
                                    if line.startswith("Год:"):
                                        year = line.replace("Год:", "").strip()
                                    elif line.startswith("Номенклатура:"):
                                        nomenclature = line.replace("Номенклатура:", "").strip()
                                    elif line.startswith("Мера исчисления:"):
                                        unit = line.replace("Мера исчисления:", "").strip()
                        if nomenclature_filters and nomenclature not in nomenclature_filters:
                            matches = False
                        if units_filters and unit not in units_filters:
                            matches = False
                        if year_filters and year not in year_filters:
                            matches = False
                        if matches:
                            self.file_list.addItem(filename)
                            file_count += 1
                    except UnicodeEncodeError:
                        continue
            if file_count == 0:
                placeholder_item = QListWidgetItem("Ни одного файла по введённым параметрам не найдено.")
                placeholder_item.setFlags(placeholder_item.flags() & ~Qt.ItemFlag.ItemIsSelectable)
                placeholder_item.setData(Qt.ItemDataRole.UserRole, "placeholder")
                self.file_list.addItem(placeholder_item)
            if show_message:
                QMessageBox.information(self, "Успех", "Список файлов успешно обновлен.")
        except Exception as e:
            QMessageBox.critical(self, "Ошибка", f"Не удалось обновить список файлов: {e}")

    def search_files(self):
        """Запускает поиск файлов с учетом введенных фильтров и обновляет список файлов."""
        search_term = self.search_entry.text()
        nomenclature_filters = {cb.text() for cb in self.nomenclature_checks if cb.isChecked()}
        units_filters = {cb.text() for cb in self.units_checks if cb.isChecked()}
        year_filters = {cb.text() for cb in self.year_checks if cb.isChecked()}
        self.update_file_list(
            search_term=search_term,
            nomenclature_filters=nomenclature_filters,
            units_filters=units_filters,
            year_filters=year_filters,
            show_message=False
        )

    def open_file(self):
        """Открывает выбранный файл в стандартном приложении операционной системы."""
        selected_items = self.file_list.selectedItems()
        if selected_items:
            filename = selected_items[0].text()
            if filename == "Ни одного файла по введённым параметрам не найдено.":
                return
            filepath = os.path.join(self.current_folder, filename)
            try:
                os.startfile(filepath)  # Для Windows
            except Exception as e:
                QMessageBox.critical(self, "Ошибка", f"Не удалось открыть файл: {e}")

    def delete_file(self):
        """Удаляет выбранный файл и его txt-описание после подтверждения пользователем."""
        selected_items = self.file_list.selectedItems()
        if selected_items:
            filename = selected_items[0].text()
            if filename == "Ни одного файла по введённым параметрам не найдено.":
                return
            filepath = os.path.join(self.current_folder, filename)
            reply = QMessageBox.question(
                self, "Подтверждение", f"Удалить {filename}?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
            )
            if reply == QMessageBox.StandardButton.Yes:
                try:
                    os.remove(filepath)
                    base_name = os.path.splitext(filename)[0]
                    info_filepath = os.path.join(self.current_folder, f"{base_name}_info.txt")
                    if os.path.exists(info_filepath):
                        os.remove(info_filepath)
                    self.update_file_list(show_message=True)
                    self.load_unique_values()
                except Exception as e:
                    QMessageBox.critical(self, "Ошибка", f"Не удалось удалить файл: {e}")

    def upload_file(self):
        """
        Обрабатывает загрузку нового Excel-файла:
        - Открывает диалог выбора файла.
        - Обрабатывает конфликт имен (замена или переименование).
        - Вызывает process_uploaded_file_core для обработки файла.
        """
        if not self.current_folder:
            return
        file_path, _ = QFileDialog.getOpenFileName(self, "Выберите файл", "", "Excel files (*.xlsx *.xls)")
        if file_path:
            base_name = os.path.splitext(os.path.basename(file_path))[0]
            dest_path = os.path.join(self.current_folder, os.path.basename(file_path))

            if os.path.exists(dest_path) and file_path != dest_path:
                while True:
                    msg = QMessageBox(self)
                    msg.setWindowTitle("Файл уже существует")
                    msg.setText(f"Файл '{os.path.basename(file_path)}' уже существует в папке.\n"
                                "Хотите заменить существующий файл или переименовать новый?")
                    msg.setStandardButtons(
                        QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No | QMessageBox.StandardButton.Cancel)
                    msg.button(QMessageBox.StandardButton.Yes).setText("Заменить")
                    msg.button(QMessageBox.StandardButton.No).setText("Переименовать")
                    msg.button(QMessageBox.StandardButton.Cancel).setText("Отмена")
                    result = msg.exec()

                    if result == QMessageBox.StandardButton.Cancel:
                        return
                    elif result == QMessageBox.StandardButton.Yes:
                        success, message, _ = process_uploaded_file_core(file_path, self.current_folder, overwrite=True)
                        break
                    elif result == QMessageBox.StandardButton.No:
                        while True:
                            counter = 1
                            suggested_name = f"{base_name}_{counter}"
                            while os.path.exists(os.path.join(self.current_folder, f"{suggested_name}{os.path.splitext(file_path)[1]}")):
                                counter += 1
                                suggested_name = f"{base_name}_{counter}"

                            dialog = QInputDialog(self)
                            dialog.setWindowTitle("Переименование файла")
                            dialog.setLabelText(f"Введите новое имя файла (без расширения):\nПредложенное имя: {suggested_name}")
                            dialog.setTextValue(suggested_name)
                            dialog.setInputMode(QInputDialog.InputMode.TextInput)
                            button_box = dialog.findChild(QDialogButtonBox, "qt_msgbox_buttonbox")
                            if button_box:
                                ok_button = button_box.button(QDialogButtonBox.StandardButton.Ok)
                                cancel_button = button_box.button(QDialogButtonBox.StandardButton.Cancel)
                                if ok_button:
                                    ok_button.setText("ОК")
                                if cancel_button:
                                    cancel_button.setText("Отмена")
                            ok = dialog.exec()
                            new_filename = dialog.textValue()

                            if not ok:
                                return
                            if not new_filename.strip():
                                new_filename = suggested_name
                            new_filename = sanitize_filename(new_filename)
                            new_dest_path = os.path.join(self.current_folder, f"{new_filename}{os.path.splitext(file_path)[1]}")
                            if os.path.exists(new_dest_path):
                                QMessageBox.warning(
                                    self,
                                    "Ошибка",
                                    f"Файл с именем '{new_filename}{os.path.splitext(file_path)[1]}' уже существует. Пожалуйста, введите другое имя."
                                )
                                continue
                            success, message, _ = process_uploaded_file_core(file_path, self.current_folder, new_base_name=new_filename)
                            break
                        break
            else:
                success, message, _ = process_uploaded_file_core(file_path, self.current_folder)

            if success:
                QMessageBox.information(self, "Успех", message)
                self.update_file_list(show_message=True)
                self.load_unique_values()
            else:
                if "Файл существует" in message:
                    pass  # Уже обработано выше
                else:
                    QMessageBox.critical(self, "Ошибка", message)