import sys
import os
import pandas as pd
import numpy as np
from scipy import interpolate
import matplotlib.pyplot as plt
from matplotlib.backends.backend_qt5agg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.backends.backend_qt5agg import NavigationToolbar2QT as NavigationToolbar
from matplotlib.figure import Figure
from PyQt5.QtWidgets import *
from PyQt5.QtCore import *
from PyQt5.QtGui import *
import openpyxl
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter


class ExcelImportDialog(QDialog):

    def __init__(self, parent=None):
        super().__init__(parent)
        self.parent = parent
        self.setWindowTitle("Импорт данных из Excel")
        self.setGeometry(200, 200, 800, 600)
        self.initUI()

    def initUI(self):
        layout = QVBoxLayout()

        # Выбор файла
        file_layout = QHBoxLayout()
        file_layout.addWidget(QLabel("Файл Excel:"))
        self.file_path_edit = QLineEdit()
        self.file_path_edit.setPlaceholderText("Выберите файл Excel...")
        browse_btn = QPushButton("Обзор...")
        browse_btn.clicked.connect(self.browse_file)
        file_layout.addWidget(self.file_path_edit)
        file_layout.addWidget(browse_btn)
        layout.addLayout(file_layout)

        # Выбор листа
        sheet_layout = QHBoxLayout()
        sheet_layout.addWidget(QLabel("Лист:"))
        self.sheet_combo = QComboBox()
        self.sheet_combo.setEnabled(False)
        sheet_layout.addWidget(self.sheet_combo)
        layout.addLayout(sheet_layout)

        # Просмотр данных
        layout.addWidget(QLabel("<h4>Просмотр данных (первые 20 строк):</h4>"))
        self.data_preview = QTableWidget()
        self.data_preview.setMaximumHeight(300)
        layout.addWidget(self.data_preview)

        # Настройки импорта
        settings_group = QGroupBox("Настройки импорта")
        settings_layout = QFormLayout()

        # Выбор диапазонов для каждой колонки
        ranges_group = QGroupBox("Диапазоны ячеек")
        ranges_layout = QVBoxLayout()

        # E (потенциал)
        e_layout = QHBoxLayout()
        e_layout.addWidget(QLabel("E (В):"))
        self.e_range_edit = QLineEdit()
        self.e_range_edit.setPlaceholderText("Например: A5:A16")
        e_layout.addWidget(self.e_range_edit)
        ranges_layout.addLayout(e_layout)

        # I_bg (фон)
        bg_layout = QHBoxLayout()
        bg_layout.addWidget(QLabel("I_bg (фон):"))
        self.bg_range_edit = QLineEdit()
        self.bg_range_edit.setPlaceholderText("Например: B5:B16")
        bg_layout.addWidget(self.bg_range_edit)
        ranges_layout.addLayout(bg_layout)

        # I_sig (сигнал)
        sig_layout = QHBoxLayout()
        sig_layout.addWidget(QLabel("I_sig (сигнал):"))
        self.sig_range_edit = QLineEdit()
        self.sig_range_edit.setPlaceholderText("Например: C5:C16")
        sig_layout.addWidget(self.sig_range_edit)
        ranges_layout.addLayout(sig_layout)

        ranges_group.setLayout(ranges_layout)
        settings_layout.addRow(ranges_group)

        settings_group.setLayout(settings_layout)
        layout.addWidget(settings_group)

        info_label = QLabel(
            "<small><i>Примечание: Указывайте диапазон включая последнюю ячейку (A5:A16, а не A5:A15)</i></small>",
        )
        layout.addWidget(info_label)

        # Кнопки
        button_layout = QHBoxLayout()
        preview_btn = QPushButton("Предпросмотр")
        preview_btn.clicked.connect(self.preview_data)
        preview_btn.setStyleSheet("background-color: #2196F3; color: white;")

        import_btn = QPushButton("Импортировать")
        import_btn.clicked.connect(self.import_data)
        import_btn.setStyleSheet("background-color: #4CAF50; color: white;")

        cancel_btn = QPushButton("Отмена")
        cancel_btn.clicked.connect(self.reject)
        cancel_btn.setStyleSheet("background-color: #f44336; color: white;")

        button_layout.addWidget(preview_btn)
        button_layout.addWidget(import_btn)
        button_layout.addWidget(cancel_btn)
        layout.addLayout(button_layout)

        self.setLayout(layout)

    def browse_file(self):
        """Выбор файла Excel."""

        file_name, _ = QFileDialog.getOpenFileName(
            self, "Выберите файл Excel", "",
            "Excel files (*.xlsx *.xls);;All files (*.*)"
        )

        if file_name:
            self.file_path_edit.setText(file_name)
            self.load_sheets(file_name)

    def load_sheets(self, file_path):
        """Загрузка списка листов из файла."""

        try:
            wb = load_workbook(file_path, read_only=True, data_only=True)
            sheets = wb.sheetnames
            self.sheet_combo.clear()
            self.sheet_combo.addItems(sheets)
            self.sheet_combo.setEnabled(True)
            wb.close()
        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Не удалось загрузить файл:\n{str(e)}")

    def preview_data(self):
        """Предпросмотр данных."""

        file_path = self.file_path_edit.text()
        sheet_name = self.sheet_combo.currentText()

        if not file_path or not os.path.exists(file_path):
            QMessageBox.warning(self, "Ошибка", "Файл не выбран или не существует")
            return

        if not sheet_name:
            QMessageBox.warning(self, "Ошибка", "Лист не выбран")
            return

        try:
            wb = load_workbook(file_path, read_only=True, data_only=True)
            sheet = wb[sheet_name]

            max_row = min(20, sheet.max_row)
            max_col = min(10, sheet.max_column)

            self.data_preview.setRowCount(max_row)
            self.data_preview.setColumnCount(max_col)

            for col in range(max_col):
                letter = get_column_letter(col + 1)
                self.data_preview.setHorizontalHeaderItem(col, QTableWidgetItem(letter))

            # Заполняем таблицу данными
            for row in range(1, max_row + 1):
                for col in range(1, max_col + 1):
                    cell = sheet.cell(row=row, column=col)
                    cell_value = cell.value

                    if cell_value is None:
                        display_value = ""
                    elif isinstance(cell_value, (int, float)):
                        if cell_value == int(cell_value):
                            display_value = str(int(cell_value))
                        else:
                            display_value = str(cell_value)
                    else:
                        display_value = str(cell_value)

                    item = QTableWidgetItem(display_value)

                    if isinstance(cell_value, (int, float)):
                        item.setForeground(QColor(0, 100, 0))  # Темно-зеленый для чисел
                    elif isinstance(cell_value, str) and cell_value.strip():
                        item.setForeground(QColor(0, 0, 150))  # Синий для текста

                    self.data_preview.setItem(row - 1, col - 1, item)

            self.data_preview.resizeColumnsToContents()
            wb.close()
            self.auto_fill_ranges(sheet, max_row)

        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Не удалось загрузить данные:\n{str(e)}")

    def auto_fill_ranges(self, sheet, max_row):
        """Автоматическое заполнение диапазонов на основе найденных данных."""

        try:
            found_data = False

            for start_row in range(1, max_row - 5):
                row_has_numbers = False
                for col in range(1, 4):
                    cell = sheet.cell(row=start_row, column=col)
                    if isinstance(cell.value, (int, float)):
                        row_has_numbers = True
                        break

                if row_has_numbers:
                    consecutive_numbers = 0
                    for check_row in range(start_row, min(start_row + 4, max_row)):
                        check_cell = sheet.cell(row=check_row, column=1)
                        if isinstance(check_cell.value, (int, float)):
                            consecutive_numbers += 1

                    if consecutive_numbers >= 3:
                        end_row = start_row + 10
                        end_row = min(end_row, max_row)

                        if not self.e_range_edit.text().strip():
                            self.e_range_edit.setText(f"A{start_row}:A{end_row}")

                        if not self.bg_range_edit.text().strip():
                            self.bg_range_edit.setText(f"B{start_row}:B{end_row}")

                        if not self.sig_range_edit.text().strip():
                            self.sig_range_edit.setText(f"C{start_row}:C{end_row}")

                        found_data = True
                        break

            if not found_data:
                if not self.e_range_edit.text().strip():
                    self.e_range_edit.setText("A5:A15")

                if not self.bg_range_edit.text().strip():
                    self.bg_range_edit.setText("B5:B15")

                if not self.sig_range_edit.text().strip():
                    self.sig_range_edit.setText("C5:C15")

        except Exception as e:
            print(f"Ошибка при авто-заполнении диапазонов: {e}")

    def parse_excel_range(self, range_str, sheet):
        """Парсинг диапазона Excel вида 'A1:B10'."""

        try:
            if ':' in range_str:
                start_cell, end_cell = range_str.split(':')
            else:
                start_cell = end_cell = range_str

            start_col = ''.join(filter(str.isalpha, start_cell.upper()))
            start_row = int(''.join(filter(str.isdigit, start_cell)))

            end_col = ''.join(filter(str.isalpha, end_cell.upper()))
            end_row = int(''.join(filter(str.isdigit, end_cell)))

            start_col_idx = column_index_from_string(start_col)
            end_col_idx = column_index_from_string(end_col)

            if start_col_idx != end_col_idx:
                raise ValueError(f"Диапазон должен быть одной колонкой: {range_str}")

            data = []
            for row in range(start_row, end_row + 1):
                cell = sheet[f"{start_col}{row}"]
                cell_value = cell.value

                if cell_value is not None:
                    try:
                        if isinstance(cell_value, str):
                            clean_value = str(cell_value).strip()
                            clean_value = clean_value.replace(',', '.')

                            data.append(float(clean_value))
                        else:
                            data.append(float(cell_value))
                    except (ValueError, TypeError):
                        data.append(0.0)
                else:
                    data.append(0.0)

            return data

        except Exception as e:
            raise ValueError(f"Ошибка парсинга диапазона '{range_str}': {str(e)}")

    def import_data(self):
        """Импорт данных в основную таблицу."""

        try:
            file_path = self.file_path_edit.text()
            sheet_name = self.sheet_combo.currentText()

            if not file_path:
                QMessageBox.warning(self, "Ошибка", "Выберите файл Excel")
                return

            if not sheet_name:
                QMessageBox.warning(self, "Ошибка", "Выберите лист")
                return

            if not all([self.e_range_edit.text().strip(),
                        self.bg_range_edit.text().strip(),
                        self.sig_range_edit.text().strip()]):
                QMessageBox.warning(self, "Ошибка", "Заполните все диапазоны ячеек")
                return

            wb = load_workbook(file_path, data_only=True)
            sheet = wb[sheet_name]

            e_data = self.parse_excel_range(self.e_range_edit.text().strip(), sheet)
            bg_data = self.parse_excel_range(self.bg_range_edit.text().strip(), sheet)
            sig_data = self.parse_excel_range(self.sig_range_edit.text().strip(), sheet)

            min_len = min(len(e_data), len(bg_data), len(sig_data))
            if min_len == 0:
                QMessageBox.warning(self, "Ошибка", "Не удалось извлечь данные из указанных диапазонов")
                wb.close()
                return

            self.parent.table.setRowCount(0)

            for i in range(min_len):
                row = self.parent.table.rowCount()
                self.parent.table.insertRow(row)

                e_val = e_data[i] if i < len(e_data) else 0
                bg_val = bg_data[i] if i < len(bg_data) else 0
                sig_val = sig_data[i] if i < len(sig_data) else 0

                self.parent.table.setItem(row, 0, QTableWidgetItem(f"{e_val:.3f}".rstrip('0').rstrip('.')))
                self.parent.table.setItem(row, 1, QTableWidgetItem(f"{bg_val:.3f}".rstrip('0').rstrip('.')))
                self.parent.table.setItem(row, 2, QTableWidgetItem(f"{sig_val:.3f}".rstrip('0').rstrip('.')))

            wb.close()

            QMessageBox.information(self, "Успех", f"Импортировано {min_len} строк данных")
            self.accept()

        except Exception as e:
            import traceback
            error_details = traceback.format_exc()
            print(f"Ошибка импорта: {error_details}")
            QMessageBox.critical(self, "Ошибка импорта", f"Не удалось импортировать данные:\n{str(e)}")


class VoltAmpereApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.data = pd.DataFrame(columns=['E', 'I_bg', 'I_sig'])
        self.initUI()

    def initUI(self):
        self.setWindowTitle('Вольт-амперная характеристика амперометрического датчика')
        self.setGeometry(100, 100, 1400, 800)

        # Центральный виджет
        central_widget = QWidget()
        self.setCentralWidget(central_widget)

        # Основной layout
        main_layout = QHBoxLayout(central_widget)

        # Левая панель - таблица и кнопки
        left_panel = QVBoxLayout()

        # Таблица для ввода данных
        self.table = QTableWidget()
        self.table.setColumnCount(3)
        self.table.setHorizontalHeaderLabels(['E (В)', 'I_bg (мкА)', 'I_sig (мкА)'])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)

        # Заполняем начальными данными
        self.load_example_data()

        # Кнопки для управления таблицей
        button_layout = QGridLayout()

        add_row_btn = QPushButton('Добавить строку')
        add_row_btn.clicked.connect(self.add_row)

        delete_row_btn = QPushButton('Удалить строку')
        delete_row_btn.clicked.connect(self.delete_row)

        clear_btn = QPushButton('Очистить все')
        clear_btn.clicked.connect(self.clear_table)

        load_example_btn = QPushButton('Пример данных')
        load_example_btn.clicked.connect(self.load_example_data)

        import_excel_btn = QPushButton('Импорт из Excel')
        import_excel_btn.clicked.connect(self.import_from_excel)
        import_excel_btn.setStyleSheet(
            """
            QPushButton {
                background-color: #FF9800;
                color: white;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #F57C00;
            }
            """,
        )

        button_layout.addWidget(add_row_btn, 0, 0)
        button_layout.addWidget(delete_row_btn, 0, 1)
        button_layout.addWidget(clear_btn, 1, 0)
        button_layout.addWidget(load_example_btn, 1, 1)
        button_layout.addWidget(import_excel_btn, 2, 0, 1, 2)

        params_group = QGroupBox("Параметры анализа")
        params_layout = QFormLayout()

        self.threshold_edit = QLineEdit("0.005")
        self.threshold_edit.setToolTip("Порог производной для определения плато (рекомендуется 0.005)")
        params_layout.addRow("Порог производной:", self.threshold_edit)

        self.min_plateau_edit = QLineEdit("2")
        self.min_plateau_edit.setToolTip("Минимальная длина плато (количество точек)")
        params_layout.addRow("Мин. длина плато:", self.min_plateau_edit)

        self.n_points_edit = QLineEdit("3")
        self.n_points_edit.setToolTip("Количество точек для построения касательных")
        params_layout.addRow("Точек для касательных:", self.n_points_edit)

        params_group.setLayout(params_layout)

        calculate_btn = QPushButton('Рассчитать')
        calculate_btn.clicked.connect(self.calculate)
        calculate_btn.setStyleSheet(
            """
            QPushButton {
                background-color: #4CAF50;
                color: white;
                font-weight: bold;
                padding: 10px;
                border-radius: 5px;
            }
            QPushButton:hover {
                background-color: #45a049;
            }
            """,
        )

        # Кнопка сохранения результатов
        self.save_btn = QPushButton('Сохранить результаты')
        self.save_btn.clicked.connect(self.save_results)
        self.save_btn.setStyleSheet(
            """
            QPushButton {
                background-color: #2196F3;
                color: white;
                font-weight: bold;
                padding: 8px;
                border-radius: 4px;
            }
            QPushButton:hover {
                background-color: #1976D2;
            }
            """,
        )
        self.save_btn.setEnabled(False)

        self.info_text = QTextEdit()
        self.info_text.setReadOnly(True)
        self.info_text.setMaximumHeight(250)

        left_panel.addWidget(QLabel("<h3>Ввод данных:</h3>"))
        left_panel.addWidget(self.table)
        left_panel.addLayout(button_layout)
        left_panel.addWidget(params_group)
        left_panel.addWidget(calculate_btn)
        left_panel.addWidget(self.save_btn)
        left_panel.addWidget(QLabel("<h3>Результаты:</h3>"))
        left_panel.addWidget(self.info_text)

        right_panel = QVBoxLayout()

        self.figure = Figure(figsize=(10, 8))
        self.canvas = FigureCanvas(self.figure)
        self.toolbar = NavigationToolbar(self.canvas, self)

        right_panel.addWidget(self.toolbar)
        right_panel.addWidget(self.canvas)

        main_layout.addLayout(left_panel, 40)
        main_layout.addLayout(right_panel, 60)

        self.statusBar().showMessage('Готов к работе')

    def add_row(self):
        row = self.table.rowCount()
        self.table.insertRow(row)

    def delete_row(self):
        current_row = self.table.currentRow()
        if current_row >= 0:
            self.table.removeRow(current_row)

    def clear_table(self):
        self.table.setRowCount(0)

    def import_from_excel(self):
        """Открытие диалога импорта из Excel."""

        dialog = ExcelImportDialog(self)
        if dialog.exec_() == QDialog.Accepted:
            self.statusBar().showMessage('Данные успешно импортированы из Excel')

    def load_example_data(self):
        """Загрузка примера данных."""

        self.table.setRowCount(0)

        example_data = {
            'E': [0.0, 0.5, 1.0, 1.5, 2.0, 2.5, 3.0, 3.5, 4.0, 4.5, 5.0, 5.5],
            'I_bg': [0.0, 0.1, 0.2, 0.3, 0.4, 0.6, 0.8, 0.9, 1.0, 1.1, 1.1, 1.1],  # H2O
            'I_sig': [0.0, 0.2, 0.4, 0.6, 0.8, 1.2, 1.9, 2.6, 3.1, 3.2, 3.3, 3.4]  # MMT
        }

        # Заполняем таблицу
        for i in range(len(example_data['E'])):
            self.table.insertRow(i)
            self.table.setItem(i, 0, QTableWidgetItem(str(example_data['E'][i])))
            self.table.setItem(i, 1, QTableWidgetItem(str(example_data['I_bg'][i])))
            self.table.setItem(i, 2, QTableWidgetItem(str(example_data['I_sig'][i])))

    def get_data_from_table(self):
        """Извлекает данные из таблицы в DataFrame."""

        data = {'E': [], 'I_bg': [], 'I_sig': []}

        for row in range(self.table.rowCount()):
            try:
                e_item = self.table.item(row, 0)
                bg_item = self.table.item(row, 1)
                sig_item = self.table.item(row, 2)

                if e_item and bg_item and sig_item:
                    e_val = float(e_item.text()) if e_item.text() else 0
                    bg_val = float(bg_item.text()) if bg_item.text() else 0
                    sig_val = float(sig_item.text()) if sig_item.text() else 0

                    data['E'].append(e_val)
                    data['I_bg'].append(bg_val)
                    data['I_sig'].append(sig_val)
            except ValueError:
                QMessageBox.warning(self, 'Ошибка ввода данных', f'Неверные данные в строке {row + 1}. Проверьте числовые значения.')

                return None

        if len(data['E']) < 3:
            QMessageBox.warning(self, 'Недостаточно данных', 'Недостаточно данных. Нужно минимум 3 точки.')

            return None

        return pd.DataFrame(data)

    def calculate_working_potential(self, df, threshold, min_plateau_length, n_points):
        """Расчет рабочего потенциала."""

        try:
            # Рассчитываем производные
            df['dI_dE'] = df['I_sig'].diff() / df['E'].diff()
            df['d2I_dE2'] = df['dI_dE'].diff() / df['E'].diff()

            # Находим точку перегиба (максимум второй производной)
            inflection_idx = df['d2I_dE2'].idxmax()
            E_inflection = df.loc[inflection_idx, 'E']
            I_inflection = df.loc[inflection_idx, 'I_sig']

            # Первая касательная (до волны)
            pre_wave = df.iloc[:inflection_idx]
            if len(pre_wave) >= 2:
                pre_fit = np.polyfit(pre_wave['E'], pre_wave['I_sig'], 1)
                pre_line = np.poly1d(pre_fit)
            else:
                pre_fit = None
                pre_line = None

            # Находим плато
            threshold_slope = df['dI_dE'].min() + threshold
            low_slope_indices = df[df['dI_dE'] < threshold_slope].index.tolist()

            plateau_starts = []
            if low_slope_indices:
                current_group = [low_slope_indices[0]]

                for i in range(1, len(low_slope_indices)):
                    if low_slope_indices[i] == low_slope_indices[i - 1] + 1:
                        current_group.append(low_slope_indices[i])
                    else:
                        if len(current_group) >= min_plateau_length:
                            plateau_starts.append(current_group[0])
                        current_group = [low_slope_indices[i]]

                if len(current_group) >= min_plateau_length:
                    plateau_starts.append(current_group[0])

            # Находим максимальную производную
            max_slope_idx = df['dI_dE'].idxmax()

            # Определяем рабочий потенциал
            if plateau_starts:
                plateau_after_max = [idx for idx in plateau_starts if idx > max_slope_idx]

                if plateau_after_max:
                    work_idx = min(plateau_after_max)
                else:
                    work_idx = plateau_starts[-1]
            else:
                work_idx = df['I_sig'].idxmax()

            # Получаем значения в рабочей точке
            if work_idx > 0:
                E_work = df.loc[work_idx - 1, 'E']
                I_work = df.loc[work_idx - 1, 'I_sig']
            else:
                E_work = df.loc[work_idx, 'E']
                I_work = df.loc[work_idx, 'I_sig']

            # Построение касательных для полуволны
            # Вторая касательная (середина волны)
            mid_points = df.iloc[inflection_idx:work_idx - 1] if work_idx > inflection_idx else df.iloc[inflection_idx:inflection_idx + n_points]

            # Третья касательная (после волны)
            after_points = df.iloc[work_idx - 1:min(work_idx + n_points, len(df))]

            # Линейная аппроксимация
            if len(mid_points) >= 2:
                mid_fit = np.polyfit(mid_points['E'], mid_points['I_sig'], 1)
                mid_line = np.poly1d(mid_fit)
            else:
                mid_fit = None
                mid_line = None

            if len(after_points) >= 2:
                after_fit = np.polyfit(after_points['E'], after_points['I_sig'], 1)
                after_line = np.poly1d(after_fit)
            else:
                after_fit = None
                after_line = None

            # Расчет потенциалов полуволны
            E_half = None
            E_half_2 = None
            E_half_avg = None
            I_half = None

            if mid_fit is not None and after_fit is not None and pre_fit is not None:
                # Первая точка пересечения (середина и после)
                if mid_fit[0] != after_fit[0]:
                    E_half = (after_fit[1] - mid_fit[1]) / (mid_fit[0] - after_fit[0])
                    I_half = mid_line(E_half)

                # Вторая точка пересечения (до и середина)
                if pre_fit[0] != mid_fit[0]:
                    E_half_2 = (mid_fit[1] - pre_fit[1]) / (pre_fit[0] - mid_fit[0])

                # Средний потенциал полуволны
                if E_half is not None and E_half_2 is not None:
                    E_half_avg = (E_half_2 + E_half) / 2

            return {
                'df': df,
                'inflection_idx': inflection_idx,
                'E_inflection': E_inflection,
                'I_inflection': I_inflection,
                'pre_fit': pre_fit,
                'pre_line': pre_line,
                'mid_fit': mid_fit,
                'mid_line': mid_line,
                'after_fit': after_fit,
                'after_line': after_line,
                'plateau_starts': plateau_starts,
                'max_slope_idx': max_slope_idx,
                'work_idx': work_idx,
                'E_work': E_work,
                'I_work': I_work,
                'E_half': E_half,
                'E_half_2': E_half_2,
                'E_half_avg': E_half_avg,
                'I_half': I_half
            }

        except Exception as e:
            print(f"Ошибка в calculate_working_potential: {e}")
            import traceback
            traceback.print_exc()

            return None

    def calculate(self):
        """Основная функция расчета."""
        try:
            df = self.get_data_from_table()

            if df is None:
                return

            try:
                threshold = float(self.threshold_edit.text())
                min_plateau_length = int(self.min_plateau_edit.text())
                n_points = int(self.n_points_edit.text())
            except ValueError:
                QMessageBox.warning(self, 'Ошибка параметров', 'Некорректные значения параметров анализа. Используйте числовые значения.')

                return

            # Выполняем расчет
            result = self.calculate_working_potential(df, threshold, min_plateau_length, n_points)

            if result is None:
                QMessageBox.warning(self, 'Ошибка расчета', 'Не удалось выполнить расчет. Проверьте данные.')

                return

            # Извлекаем результаты
            df = result['df']
            E_inflection = result['E_inflection']
            I_inflection = result['I_inflection']
            pre_line = result['pre_line']
            mid_line = result['mid_line']
            after_line = result['after_line']
            plateau_starts = result['plateau_starts']
            max_slope_idx = result['max_slope_idx']
            E_work = result['E_work']
            I_work = result['I_work']
            E_half = result['E_half']
            E_half_2 = result['E_half_2']
            E_half_avg = result['E_half_avg']
            I_half = result['I_half']

            # Строим график
            self.figure.clear()
            ax = self.figure.add_subplot(111)

            # Основные кривые
            ax.plot(df['E'], df['I_bg'], 'b-', label='Фон', alpha=0.7, linewidth=2)
            ax.plot(df['E'], df['I_sig'], 'r-', linewidth=3, label='Сигнал')

            # Рисуем касательные
            if pre_line is not None:
                ax.plot(df['E'], pre_line(df['E']), 'g--', alpha=0.6, linewidth=1.5)

            if mid_line is not None:
                ax.plot(df['E'], mid_line(df['E']), 'g--', alpha=0.6, linewidth=1.5)

            if after_line is not None:
                ax.plot(df['E'], after_line(df['E']), 'g--', alpha=0.6, linewidth=1.5,)

            # Отмечаем потенциалы полуволны
            if E_half is not None:
                ax.axvline(x=E_half, color='k', linestyle=':', alpha=0.7, linewidth=1.5)
                if I_half is not None:
                    ax.plot(E_half, I_half, 'k+', markersize=10)

            if E_half_2 is not None:
                ax.axvline(x=E_half_2, color='k', linestyle=':', alpha=0.7, linewidth=1.5)

            if E_half_avg is not None:
                ax.axvline(x=E_half_avg, color='b', linestyle=':', linewidth=2,
                           label=f'E₁/₂ = {E_half_avg:.3f} В')

            # Рабочий потенциал
            ax.axvline(x=E_work, color='k', linestyle='--', linewidth=2, alpha=0.7)
            ax.plot(E_work, I_work, 'ko', markersize=10,
                    label=f'Е(предельное) = {E_work:.2f} В')

            # Настройки графика
            ax.set_xlabel('Потенциал, E (В)', fontsize=12)
            ax.set_ylabel('Ток, I (мкА)', fontsize=12)
            ax.set_title('Вольт-амперная зависимость амперометрического датчика', fontsize=14)
            ax.grid(True, alpha=0.3)
            ax.legend(loc='best', fontsize=9)

            # Обновляем canvas
            self.canvas.draw()

            # Выводим информацию
            self.display_results(result)

            # Активируем кнопку сохранения
            self.save_btn.setEnabled(True)
            self.calculation_result = result

            self.statusBar().showMessage('Расчет завершен успешно')

        except Exception as e:
            import traceback
            error_details = traceback.format_exc()
            print(f"Ошибка: {e}\nДетали: {error_details}")
            QMessageBox.critical(self, 'Ошибка расчета', f'Произошла ошибка при расчете:\n{str(e)}')
            self.statusBar().showMessage('Ошибка при расчете')

    def display_results(self, result):
        """Отображение результатов расчета."""

        info = "=" * 60 + "\n"
        info += "АНАЛИЗ ВОЛЬТ-АМПЕРНОЙ ХАРАКТЕРИСТИКИ\n"
        info += "=" * 60 + "\n\n"

        df = result['df']

        info += "1. ПРОИЗВОДНЫЕ И ТОЧКА ПЕРЕГИБА:\n"
        info += f"   • Точка перегиба: E={result['E_inflection']:.3f} В, I={result['I_inflection']:.3f} мкА\n"
        info += f"   • Максимальная производная при E={df.loc[result['max_slope_idx'], 'E']:.3f} В\n"

        info += "\n2. АНАЛИЗ ПЛАТО:\n"
        if result['plateau_starts']:
            info += f"   • Найдено {len(result['plateau_starts'])} участков плато\n"
            for i, idx in enumerate(result['plateau_starts']):
                if idx < len(df):
                    info += f"     Плато {i + 1}: начинается при E={df.loc[idx, 'E']:.3f} В\n"
        else:
            info += "   • Участки плато не обнаружены\n"

        info += "\n3. ПОТЕНЦИАЛ ПОЛУВОЛНЫ:\n"
        if result['E_half'] is not None:
            info += f"   • Пересечение 1 (середина-после): E={result['E_half']:.3f} В\n"

        if result['E_half_2'] is not None:
            info += f"   • Пересечение 2 (до-середина): E={result['E_half_2']:.3f} В\n"

        if result['E_half_avg'] is not None:
            info += f"   • Средний потенциал полуволны (E½): {result['E_half_avg']:.3f} В\n"

        info += "\n4. РАБОЧИЙ РЕЖИМ:\n"
        info += f"   • Рабочий (предельный) потенциал: {result['E_work']:.3f} В\n"
        info += f"   • Сигнал при рабочем потенциале: {result['I_work']:.3f} мкА\n"

        # Находим фон в рабочей точке
        work_idx = (df['E'] - result['E_work']).abs().idxmin()
        work_row = df.loc[work_idx]
        info += f"   • Фон при рабочем потенциале: {work_row['I_bg']:.3f} мкА\n"
        info += f"   • Чистый сигнал: {work_row['I_sig'] - work_row['I_bg']:.3f} мкА\n"

        if work_row['I_bg'] != 0:
            s_b_ratio = work_row['I_sig'] / work_row['I_bg']
            info += f"   • Отношение сигнал/фон: {s_b_ratio:.2f}\n"

        info += "\n5. КАЧЕСТВО КРИВОЙ:\n"
        info += f"   • Всего точек измерения: {len(df)}\n"
        info += f"   • Диапазон потенциалов: {df['E'].min():.3f} - {df['E'].max():.3f} В\n"
        info += f"   • Диапазон сигнального тока: {df['I_sig'].min():.3f} - {df['I_sig'].max():.3f} мкА\n"

        # Оценка формы кривой
        if result['E_half_avg'] is not None and result['E_work'] is not None:
            if result['E_half_avg'] < result['E_work'] - 0.1:
                info += "   • Форма: ХОРОШАЯ (четкая волна с плато)\n"
            elif abs(result['E_half_avg'] - result['E_work']) <= 0.1:
                info += "   • Форма: УДОВЛЕТВОРИТЕЛЬНАЯ\n"
            else:
                info += "   • Форма: ТРЕБУЕТ ПРОВЕРКИ\n"

        info += "\n" + "=" * 60

        self.info_text.setPlainText(info)

    def save_results(self):
        """Сохранение результатов в файл."""

        try:
            if not hasattr(self, 'calculation_result'):
                QMessageBox.warning(self, "Ошибка", "Сначала выполните расчет")
                return

            # Выбор файла для сохранения
            file_name, _ = QFileDialog.getSaveFileName(
                self, "Сохранить результаты", "",
                "Текстовые файлы (*.txt);;Все файлы (*.*)"
            )

            if file_name:
                # Сохраняем текстовые результаты
                with open(file_name, 'w', encoding='utf-8') as f:
                    f.write(self.info_text.toPlainText())

                # Сохраняем график
                plot_file = file_name.replace('.txt', '_график.png')
                if not plot_file.endswith('.png'):
                    plot_file += '_график.png'

                self.figure.savefig(plot_file, dpi=300, bbox_inches='tight')

                # Сохраняем данные в CSV
                data_file = file_name.replace('.txt', '_данные.csv')
                if not data_file.endswith('.csv'):
                    data_file += '_данные.csv'

                if hasattr(self, 'calculation_result') and 'df' in self.calculation_result:
                    self.calculation_result['df'].to_csv(data_file, index=False, encoding='utf-8-sig')

                QMessageBox.information(
                    self,
                    'Сохранение',
                    f'Результаты сохранены:\n\n'
                    f'Текст: {file_name}\n'
                    f'График: {plot_file}\n'
                    f'Данные: {data_file}'
                )

        except Exception as e:
            QMessageBox.warning(self, 'Ошибка сохранения', f'Не удалось сохранить результаты:\n{str(e)}')


def main():
    app = QApplication(sys.argv)

    app.setStyle('Fusion')

    window = VoltAmpereApp()
    window.show()

    sys.exit(app.exec_())


if __name__ == '__main__':
    main()