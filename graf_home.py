import sys
import threading
import time
import random
from datetime import datetime
from io import BytesIO
import psycopg2
import tkinter as tk
from tkinter import ttk, messagebox
import json
import os
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QPushButton, QVBoxLayout, QWidget,
    QFileDialog, QMessageBox, QLabel, QSizePolicy, QHBoxLayout, QGridLayout
)
from PyQt5.QtWidgets import QMenuBar, QMenu, QAction
from PyQt5.QtCore import QThread, pyqtSignal, Qt, QTimer, QBuffer, QByteArray
import pyqtgraph as pg
from PyQt5 import QtGui
from PyQt5.QtGui import QFont, QColor, QPen
from pyqtgraph.exporters import ImageExporter
from docx import Document
import openpyxl
from openpyxl import load_workbook
from PIL import Image
import io
import tempfile
import numpy as np
from pymodbus.client.serial import ModbusSerialClient as ModbusClient
# --- Работа с БД ---


def get_db_connection():
    try:
        return psycopg2.connect(
            user='postgres', password='postgres',
            host='localhost', port='5432', database='mydb'
        )
    except Exception as e:
        print(f"Ошибка подключения: {e}")
        return None

def init_db():
    conn = get_db_connection()
    if conn:
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute("""
                    CREATE TABLE IF NOT EXISTS data_points2 (
                        id SERIAL PRIMARY KEY,
                        time TIMESTAMP,
                        value FLOAT,
                        value2 FLOAT
                    )
                """)
                cursor.close()
                conn.commit()
        except Exception as e:
            print(f"Ошибка инициализации базы данных: {e}")
        finally:
            conn.close()

def insert_random_value(value, value2):
    conn = get_db_connection()
    if conn:
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute(
                    "INSERT INTO data_points2 (time, value, value2) VALUES (%s, %s, %s)",
                    (datetime.now(), value, value2)
                )
                cursor.close()
                conn.commit()
        except Exception as e:
            print(f"Ошибка вставки данных: {e}")
        finally:
            conn.close()

def get_all_values():
    conn = get_db_connection()
    if conn:
        try:
            cursor = conn.cursor()
            cursor.execute("SELECT time, value, value2 FROM data_points2 ORDER BY time")
            data = cursor.fetchall()
            cursor.close()
            return data
        except Exception as e:
            print(f"Ошибка получения данных: {e}")
            return []
        finally:
            conn.close()
    return []


class Application:
    def __init__(self, root):
        self.root = root
        self.root.title("Информация об испытаниях")
        width = 1000
        height = 400
        self.root.update_idletasks()  # обновляем, чтобы размеры были актуальны
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        self.root.geometry(f"{width}x{height}+{x}+{y}")

        # Загрузка сохранённых данных
        self.saved_params_file = 'saved_params.json'
        self.data = {}
        if os.path.exists(self.saved_params_file):
            with open(self.saved_params_file, 'r', encoding='utf-8') as f:
                try:
                    self.saved_profiles = json.load(f)
                except json.JSONDecodeError:
                    self.saved_profiles = []
        else:
            self.saved_profiles = []

        # Создаем основной контейнер
        self.frame = ttk.Frame(root, padding=10)
        self.frame.pack(fill='both', expand=True)

        # Переключатель режимов
        self.mode = 'auto' if self.saved_profiles else 'manual'

        # Запускаем
        if self.mode == 'auto' and self.saved_profiles:
            # Используем последний профиль
            self.data = self.saved_profiles[-1]
            self.create_step1(auto=True)
        else:
            self.create_profile_selection()

    def create_profile_selection(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Выберите профиль или создайте новый").pack(pady=10)
        ttk.Button(self.frame, text="Создать новый профиль", command=self.create_new_profile).pack(pady=5)
        ttk.Label(self.frame, text="или выберите из сохранённых профилей:").pack(pady=5)

        for idx, profile in enumerate(self.saved_profiles):
            btn = ttk.Button(self.frame, text=f"Профиль {idx+1}", command=lambda p=profile: self.load_profile(p))
            btn.pack(pady=2)

    def create_new_profile(self):
        self.data = {}
        self.create_step1()

    def load_profile(self, profile):
        self.data = profile
        self.create_step1(auto=True)

    def clear_frame(self):
        for widget in self.frame.winfo_children():
            widget.destroy()

    def create_step1(self, auto=False):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 1: Введите номер протокола").pack()
        self.entry_protocol = ttk.Entry(self.frame)
        self.entry_protocol.pack(pady=5)
        if auto:
            self.entry_protocol.insert(0, self.data.get('Номер протокола', ''))
        ttk.Button(self.frame, text="Далее", command=self.next_step1).pack(pady=10)

    def next_step1(self):
        self.data['Номер протокола'] = self.entry_protocol.get()
        self.create_step2()

    def create_step2(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 2: Введите номер Опросного листа").pack()
        self.entry_opl = ttk.Entry(self.frame)
        self.entry_opl.pack(pady=5)
        if 'Номер Опросного листа' in self.data:
            self.entry_opl.insert(0, self.data['Номер Опросного листа'])
        ttk.Button(self.frame, text="Далее", command=self.next_step2).pack(pady=10)

    def next_step2(self):
        self.data['Номер Опросного листа'] = self.entry_opl.get()
        self.create_step3()

    def create_step3(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 3: Введите номер ТЗ").pack()
        self.entry_tz = ttk.Entry(self.frame)
        self.entry_tz.pack(pady=5)
        if 'Номер ТЗ' in self.data:
            self.entry_tz.insert(0, self.data['Номер ТЗ'])
        ttk.Button(self.frame, text="Далее", command=self.next_step3).pack(pady=10)

    def next_step3(self):
        self.data['Номер ТЗ'] = self.entry_tz.get()
        self.create_step4()

    def create_step4(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 4: Введите Имя Заказчика").pack()
        self.entry_name = ttk.Entry(self.frame)
        self.entry_name.pack(pady=5)
        if 'Имя Заказчика' in self.data:
            self.entry_name.insert(0, self.data['Имя Заказчика'])
        ttk.Button(self.frame, text="Далее", command=self.next_step4).pack(pady=10)

    def next_step4(self):
        self.data['Имя Заказчика'] = self.entry_name.get()
        self.create_step6()

    def create_step6(self):
        self.clear_frame()
        ttk.Label(self.frame, text="Шаг 6: Введите Входное Давление").pack()
        self.entry_upper_pressure = ttk.Entry(self.frame)
        self.entry_upper_pressure.pack(pady=5)
        if 'Входное Давление' in self.data:
            self.entry_upper_pressure.insert(0, self.data['Входное Давление'])

        ttk.Label(self.frame, text="Введите Выходное Давление").pack()
        self.entry_lower_pressure = ttk.Entry(self.frame)
        self.entry_lower_pressure.pack(pady=5)
        if 'Выходное Давление' in self.data:
            self.entry_lower_pressure.insert(0, self.data['Выходное Давление'])

        ttk.Button(self.frame, text="Завершить", command=self.finish_input).pack(pady=10)

    def finish_input(self):
        # Сохраняем параметры
        self.data['Входное Давление'] = self.entry_upper_pressure.get()
        self.data['Выходное Давление'] = self.entry_lower_pressure.get()

        # Добавляем или обновляем профиль
        if self.data not in self.saved_profiles:
            self.saved_profiles.append(self.data)

        # Сохраняем в файл
        with open(self.saved_params_file, 'w', encoding='utf-8') as f:
            json.dump(self.saved_profiles, f, ensure_ascii=False, indent=4)

        # Создаём Word-документ
        self.data['Дата'] = datetime.now().strftime("%d.%m.%Y")
        self.create_word_document()

        messagebox.showinfo("Готово", "Информация заполнена и сохранена.")
        self.root.quit()
        self.root.withdraw()

    def create_word_document(self):
        doc = Document()
        # Текущая дата и время
        current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        doc.add_heading("Информация об испытаниях", level=1)
        # Добавляем дату и время
        doc.add_paragraph(f"Дата создания: {current_datetime}")
        # Заполняем остальную информацию
        for key, value in self.data.items():
            doc.add_paragraph(f"{key}: {value}")
        # Название файла по имени заказчика
        filename = f"{self.data.get('Имя Заказчика', 'Заказчик')}.docx"
        # Очистка имени файла от недопустимых символов
        filename = "".join(c for c in filename if c.isalnum() or c in (' ', '.', '_')).rstrip()
        doc.save(filename)



# Класс для потока генерации чисел
class NumberGeneratorThread(QThread):
    new_number = pyqtSignal(int, int)  # индекс окна, число
    def __init__(self, index):
        super().__init__()
        self.index = index
        self.running = True

    def run(self):
        while self.running:
            num = random.randint(0, 10000)
            self.new_number.emit(self.index, num)
            time.sleep(random.uniform(0.5, 2))

    def stop(self):
        self.running = False

# --- Поток генерации данных ---

class InsertRandomDataThread(QThread):
    def __init__(self):
        super().__init__()
        self._stop_event = threading.Event()
        # self.client1 = ModbusClient(
        #     framer='rtu',  # RTU протокол
        #     port='COM10',  # Замените на ваш порт, например '/dev/ttyUSB0' в Linux
        #     baudrate=9600,  # Скорость передачи
        #     parity='E',  # parity: 'N' - None, 'E' - Even, 'O' - Odd
        #     stopbits=1,
        #     bytesize=8,
        #     timeout=1  # таймаут в секундах
        # )
        # self.client1.connect()

    def run(self):
        while not self._stop_event.is_set():
            # num1 = self.client1.read_holding_registers(address=4140, count=1, device_id=5)
            # num2 = self.client1.read_holding_registers(address=5206, count=1, device_id=5)
            # num_res1 = num1.registers[0] / 1000
            # num_res2 = num2.registers[0] / 10
            # value = round(num_res1, 1)
            # value2 = round(num_res2, 1)
            value = random.randint(0, 10000)
            value2 = random.randint(0, 10000)
            insert_random_value(value, value2)
            self.msleep(1000)
            # self.client1.close()

    def stop(self):
        self._stop_event.set()


class NumbersWindow(QWidget):
    closed = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Настройка параметров ООО НПП АГРЕГАТ")
        self.setFixedSize(1500, 650)  # фиксированный размер окна
        self.labels = []
        self.threads = []

        self.standard_style = "border: 2px solid black; font-size: 40px; font-family: Arial; background-color: none;"
        self.active_style = "border: 2px solid black; font-size: 40px; font-family: Arial; background-color: green;"
        self.inactive_style = "border: 2px solid black; font-size: 40px; font-family: Arial; background-color: red;"

        self.pressure_labels = [
            "D32",
            "-",
            "D220",
            "P вых"
        ]

        self.init_ui()
        # Настройка Modbus клиента
        # self.client = ModbusClient(
        #                         framer='rtu',  # RTU протокол
        #                         port='COM10',  # Замените на ваш порт, например '/dev/ttyUSB0' в Linux
        #                         baudrate=9600,  # Скорость передачи
        #                         parity='E',  # parity: 'N' - None, 'E' - Even, 'O' - Odd
        #                         stopbits=1,
        #                         bytesize=8,
        #                         timeout=1  # таймаут в секундах
        #                     )
        # self.client.connect()


        # Таймер для опроса
        self.poll_timer = QTimer()
        # self.poll_timer.timeout.connect(self.poll_modbus)
        self.poll_timer.start(1000)  # каждые 1 секунда

        # Начальное выделение первого числа
        self.update_number(0, 0)

        #self.start_threads()

    def set_active_number(self, index):
        for i, label in enumerate(self.labels):
            if i == index:
                label.setStyleSheet(self.active_style)
            else:
                label.setStyleSheet(self.standard_style)

    def init_ui(self):
        main_layout = QVBoxLayout()

        # Верхний layout с кнопкой
        top_layout = QHBoxLayout()
        self.btn_close = QPushButton("Закрыть")
        self.btn_close.setFixedSize(60, 50)
        self.btn_close.setStyleSheet("background-color: red; color: white; font-weight: bold;")
        self.btn_close.clicked.connect(self.close_and_notify)
        top_layout.addStretch()
        top_layout.addWidget(self.btn_close)

        main_layout.addLayout(top_layout)

        # Размещение чисел по сетке
        grid_layout = QGridLayout()

        # Предположим, что у вас 4 блока (по 2 в ряд и 2 по столбцам)
        for i in range(4):
            row = i // 2  # 0 или 1
            col = i % 2  # 0 или 1

            v_layout = QVBoxLayout()  # Навесной layout для каждого блока

            label_title = QLabel(self.pressure_labels[i])
            label_title.setFixedSize(350, 50)
            label_title.setAlignment(Qt.AlignCenter)
            label_title.setStyleSheet("font-size: 24px; font-weight: bold;")
            label_title.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

            label_value = QLabel("0")
            label_value.setMinimumSize(350, 160)
            # label_value.setFixedSize(350, 160)
            label_value.setAlignment(Qt.AlignCenter)
            label_value.setStyleSheet("border: 2px solid black; font-size: 100px; font-family: Arial;")
            label_value.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

            v_layout.addWidget(label_title)
            v_layout.addWidget(label_value)

            # Добавляем layout в сетку
            container_widget = QWidget()
            container_widget.setLayout(v_layout)

            # Распределяем по сетке
            grid_layout.addWidget(container_widget, row, col)

            self.labels.append(label_value)

        # Устанавливаем растяжки для равномерного заполнения
        main_layout.addStretch()
        main_layout.addLayout(grid_layout)
        main_layout.addStretch()

        self.setLayout(main_layout)

    def start_threads(self):
        # Запуск потоков
        for i in range(0, 4):
            thread = NumberGeneratorThread(i)
            thread.new_number.connect(self.update_number)
            self.threads.append(thread)
            thread.start()

    def update_number(self, index, value):
        # Обновление значения в QLabel
        label = self.labels[index]
        label.setText(str(value))
        if index < 4:
            # Активный
            label.setStyleSheet(self.active_style)
            # выделяем только активный
            for i in range(4):
                if i != index:
                    self.labels[i].setStyleSheet(self.inactive_style)
        else:
            # остальные постоянные красные
            label.setStyleSheet(self.inactive_style)

    def poll_modbus(self):
        # Адреса регистров
        addresses = [4127, 5207, 4316, 4140]
        self.client.write_register(address=4622, value=352, device_id=5)
        self.client.write_register(address=4626, value=96, device_id=5)
        self.client.write_register(address=4638, value=96, device_id=5)
        self.client.write_register(address=4642, value=96, device_id=5)
        for i, addr in enumerate(addresses):
            try:
                result = self.client.read_holding_registers(addr, count=1, device_id=5)
                if not result.isError():
                    if i == 0:
                        value = result.registers[0]
                    elif i == 3:
                        value = result.registers[0] / 1000
                    else:
                        value = result.registers[0]
                else:
                    value = 0
            except:
                value = 0
            # Обновление значения и выделение активного
            self.update_number(i, value)
        self.client.close()


    def close_and_notify(self, event):
        # Перед закрытием эмитируем сигнал
        self.closed.emit()
        # Остановим потоки и вызовем родительский обработчик
        for thread in getattr(self, 'threads', []):
            thread.stop()
        for thread in getattr(self, 'threads', []):
            thread.wait()
        super().close()


    def closeEvent(self, event):
        self.closed.emit()
        # Остановим потоки и вызовем родительский обработчик
        for thread in getattr(self, 'threads', []):
            thread.stop()
        for thread in getattr(self, 'threads', []):
            thread.wait()
        super().close()
        event.accept()


# --- Главное окно ---

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Программа анализа данных и визуализации")
        self.resize(1000, 700)
        self.debug_mode = False
        init_db()
        self.imported_time = []
        self.imported_value = []

        self.numbers_window = None  # переменная для окна

        self.widget = QWidget()
        self.layout = QVBoxLayout()

        self.time_label = QLabel("Текущее время: --:--:--")
        self.layout.addWidget(self.time_label)

        # Графики
        self.top_plot = pg.PlotWidget(title="График данных")
        self.bottom_plot = pg.PlotWidget(title="Обзор данных и визуализация")
        self.top_plot.setTitle('<span style="color: green;">График данных</span>')
        self.bottom_plot.setTitle(
            'Обзор <span style="color: blue;">данных</span> и <span style="color: red;">визуализации</span>'
        )
        self.top_plot.setBackground((230, 230, 230))
        self.bottom_plot.setBackground((230, 230, 230))
        self.layout.addWidget(self.top_plot)
        self.layout.addWidget(self.bottom_plot)


        menubar = self.menuBar()
        file_menu = menubar.addMenu("File")

        self.action_clear_table = QAction("Очистить таблицу базы данных")
        file_menu.addAction(self.action_clear_table)
        self.action_clear_table.triggered.connect(self.clear_data_points2_table)

        self.action_open_numbers = QAction("Открыть числа")
        file_menu.addAction(self.action_open_numbers)
        self.action_open_numbers.triggered.connect(self.open_numbers_window)

        self.action_naladki = QAction("Режим наладки")
        file_menu.addAction(self.action_naladki)
        self.action_naladki.triggered.connect(self.toggle_debug_mode)

        self.action_start_stop = QAction("Start/Stop Вставки данных")
        file_menu.addAction(self.action_start_stop)
        self.action_start_stop.triggered.connect(self.toggle_insertion)

        self.action_export_graph = QAction("Экспорт графика в Word")
        file_menu.addAction(self.action_export_graph)
        self.action_export_graph.triggered.connect(self.export_graph_to_word)

        self.action_export_excel = QAction("Экспорт данных в Excel")
        file_menu.addAction(self.action_export_excel)
        self.action_export_excel.triggered.connect(self.export_data_to_excel)

        self.action_import_excel = QAction("Импортировать из Excel")
        file_menu.addAction(self.action_import_excel)
        self.action_import_excel.triggered.connect(self.import_data_from_excel)

        self.action_exit = QAction("Выход")
        file_menu.addAction(self.action_exit)
        self.action_exit.triggered.connect(self.close)


        self.btn_clear_table = QPushButton("Очистить таблицу базы данных")
        self.layout.insertWidget(0, self.btn_clear_table)  # вставляем в верхнюю часть макета

        # Кнопки управления
        self.btn_open_numbers = QPushButton("Открыть числа")
        self.pushButton_naladki = QPushButton("Режим наладки")
        self.layout.addWidget(self.pushButton_naladki)
        self.pushButton_naladki.clicked.connect(self.toggle_debug_mode)
        self.btn_start_stop = QPushButton("Start/Stop Вставки данных")
        self.btn_export_graph = QPushButton("Экспорт графика в Word")
        self.btn_export_excel = QPushButton("Экспорт данных в Excel")
        self.btn_import_excel = QPushButton("Импортировать из Excel")
        self.layout.addWidget(self.btn_import_excel)
        self.btn_import_excel.clicked.connect(self.import_data_from_excel)
        self.btn_exit = QPushButton("Выход")



        pg.setConfigOptions(antialias=True)

        # 2. Для хранения состояния видимости линии
        self.layout.insertWidget(1, self.btn_open_numbers)  # разместите там, где удобно
        self.btn_open_numbers.clicked.connect(self.open_numbers_window)
        self.btn_toggle_line = QPushButton("Скрыть линию", self)
        self.layout.insertWidget(2, self.btn_toggle_line)
        self.btn_toggle_line.clicked.connect(self.toggle_bottom_line)
        self.bottom_line_visible = True
        self.layout.addWidget(self.btn_start_stop)
        self.layout.addWidget(self.btn_export_graph)
        self.layout.addWidget(self.btn_export_excel)
        self.layout.addWidget(self.btn_exit)

        self.setup_graph(self.top_plot)
        self.setup_graph(self.bottom_plot)
        self.setup_lines_and_styles()

        # Для очистки графиков

        self.widget.setLayout(self.layout)
        self.setCentralWidget(self.widget)

        # Связи
        self.btn_start_stop.clicked.connect(self.toggle_insertion)
        self.btn_export_graph.clicked.connect(self.export_graph_to_word)
        self.btn_export_excel.clicked.connect(self.export_data_to_excel)
        self.btn_exit.clicked.connect(self.close)
        self.btn_clear_table.clicked.connect(self.clear_data_points2_table)


        # Поток вставки данных
        self.insert_thread = None

        # Таймер для обновления UI
        self.timer = QTimer()
        self.timer.timeout.connect(self.update_ui)
        self.timer.start(1000)

        #self.update_ui()


    def setup_graph(self, graph):
        """Настраиваем шрифты и подписи осей один раз при инициализации."""
        font = QFont()
        font.setPointSize(16)
        font.setBold(True)

        # Настройка боковой оси (Y)
        axis_y = graph.getAxis('left')
        axis_y.setLabel('Значение', font=font, color='black')
        axis_y.setTickFont(font)

        # Настройка нижней оси (X)
        axis_x = graph.getAxis('bottom')
        axis_x.setLabel('Время', font=font, color='black')
        axis_x.setTickFont(font)

    def clear_top_graph(self):
        self.top_line.setData([], [])

    def clear_bottom_graph(self):
        self.bottom_line1.setData([], [])
        self.bottom_line2.setData([], [])

    def toggle_bottom_line(self):
        """Переключение видимости линии на bottom_plot и смена текста кнопки."""
        line = getattr(self, 'bottom_line1', None)
        if line:
            self.bottom_line_visible = not self.bottom_line_visible
            line.setVisible(self.bottom_line_visible)
            # Можно также изменить цвет, если нужно выделение цветом
            if self.bottom_line_visible:
                line.setPen(pg.mkPen(color='r', width=4))  # вернуть синий цвет
                self.btn_toggle_line.setText("Скрыть линию")
            else:
                line.setPen(None)  # скрыть линию (или установить прозрачной)
                self.btn_toggle_line.setText("Показать линию")


    def open_numbers_window(self):
        if self.numbers_window is None or not self.numbers_window.isVisible():
            self.block_insertion()
            self.numbers_window = NumbersWindow()
            # Подключение сигнала закрытия
            self.numbers_window.closed.connect(self.restore_after_numbers_window)
            self.numbers_window.show()

    def restore_after_numbers_window(self):
        # Восстанавливаем интерфейс и вставки
        self.unblock_insertion()

    def on_numbers_window_closed(self):
        # Разблокируем интерфейс и вставку
        self.unblock_insertion()

    def block_insertion(self):
        """Останавливает поток вставки, если он запущен, и блокирует интерфейс."""
        if hasattr(self, 'insert_thread') and self.insert_thread and self.insert_thread.isRunning():
            self.insert_thread.stop()
            self.insert_thread.wait()
            self.insert_thread = None
            self.btn_start_stop.setText("Start/Stop Вставки данных")
        self.setEnabled(False)  # блокируем весь интерфейс

    def unblock_insertion(self):
        """Разблокирует интерфейс и запускает вставку, если она должна быть активна."""
        self.setEnabled(True)
        # По желанию, можно автоматически запускать вставку:
        # self.toggle_insertion()

    def clear_both_graph(self):
        self.top_plot.clear()
        self.bottom_plot.clear()
        self.top_plot.setBackground('w')
        self.bottom_plot.setBackground('w')

    def toggle_insertion(self):
        if self.insert_thread and self.insert_thread.isRunning():
            # Остановка существующего потока вставки данных
            self.insert_thread.stop()
            self.insert_thread.wait()
            self.insert_thread = None
            self.btn_start_stop.setText("Start/Stop Вставки данных")
        else:
            # Запуск нового потока вставки данных
            self.insert_thread = InsertRandomDataThread()
            self.insert_thread.start()
            self.btn_start_stop.setText("Остановить вставку")

    def toggle_debug_mode(self):
        self.debug_mode = not self.debug_mode
        mode_text = "Режим наладки" if self.debug_mode else "Обычный режим"
        self.pushButton_naladki.setText(mode_text)
        print(f"Текущий режим: {mode_text}")

        # Обновление графиков в режиме наладке
        self.clear_top_graph()
        self.clear_bottom_graph()
        if hasattr(self, 'imported_time') and hasattr(self, 'imported_value') and hasattr(self, 'imported_value2'):
            self.plot_data(self.imported_time, self.imported_value, self.top_plot)
            self.plot_data(self.imported_time, self.imported_value, self.bottom_plot)

    def clear_data_points2_table(self):
        import psycopg2  # убедитесь, что импорт есть
        try:
            conn = psycopg2.connect(
                user='postgres',
                password='postgres',
                host='localhost',
                port='5432',
                database='mydb'
            )
            cursor = conn.cursor()
            cursor.execute('TRUNCATE TABLE ONLY data_points2 RESTART IDENTITY')
            conn.commit()
            cursor.close()
            conn.close()
            print("Таблица data_points2 очищена.")
            self.top_line.setData([], [])
            self.bottom_line1.setData([], [])
            self.bottom_line2.setData([], [])
        except Exception as e:
            print(f"Ошибка при очистке таблицы: {e}")


    def setup_lines_and_styles(self):
        """
        Создаем линии, которые позже будем обновлять.
        """
        self.top_line = self.top_plot.plot([], [], pen=pg.mkPen(color='b', width=4))
        self.bottom_line1 = self.bottom_plot.plot([], [], pen=pg.mkPen(color='r', width=4))
        self.bottom_line2 = self.bottom_plot.plot([], [], pen=pg.mkPen(color='b', width=4))

    def plot_data(self, times, values, graph):
        """
        Обновляет линию Graph, которая уже создана в setup_lines_and_styles().
        """
        try:
            if hasattr(graph, 'setData'):
                if len(times) > 0 and len(values) > 0:
                    x = np.array(times)
                    y = np.array(values)
                    graph.setData(x, y)
                else:
                    # Очистка линии (убираем линию)
                    graph.setData([], [])
            else:
                print("Переданный объект графика не имеет метода setData")
        except Exception as e:
            print(f"Ошибка при отображении данных: {e}")

    def plot_bottom_data(self, times, values1, values2):
        """
        Обновляем существующие линии на нижнем графике.
        """
        try:
            if hasattr(self, 'bottom_line1'):
                self.bottom_line1.setData(times, values1)
            if hasattr(self, 'bottom_line2'):
                self.bottom_line2.setData(times, values2)
        except Exception as e:
            print(f"Ошибка при отображении нижних линий: {e}")

    def update_ui(self):
        data = get_all_values()
        if not data:
            if hasattr(self, 'bottom_line1'):
                self.bottom_line1.setData([], [])
            if hasattr(self, 'bottom_line2'):
                self.bottom_line2.setData([], [])
            if hasattr(self, 'top_line'):
                self.top_line.setData([], [])
            return

        data_top = data[-100:] if len(data) >= 100 else data

        if hasattr(self, 'top_line'):
            times_top = [dt[0].timestamp() for dt in data_top]
            values_top = [dt[1] for dt in data_top]
            self.top_line.setData(times_top, values_top)

        times_all = [dt[0].timestamp() for dt in data]
        values1_all = [dt[1] for dt in data]
        values2_all = [dt[2] for dt in data]
        times_full = times_all.copy()

        if hasattr(self, 'bottom_line1'):
            self.bottom_line1.setData(times_full, values1_all)
        if hasattr(self, 'bottom_line2'):
            self.bottom_line2.setData(times_full, values2_all)

        def timestamp_to_str(ts):
            return datetime.fromtimestamp(ts).strftime("%H:%M:%S")

        axis_bottom = self.bottom_plot.getAxis('bottom')
        axis_top = self.top_plot.getAxis('bottom')

        if len(times_full) > 1:
            step = max(1, len(times_full) // 10)
            tick_times = [times_full[i] for i in range(0, len(times_full), step)]
            tick_labels = [timestamp_to_str(ts) for ts in tick_times]
            ticks = list(zip(tick_times, tick_labels))
            axis_bottom.setTicks([ticks])
            axis_top.setTicks([ticks])

        self.top_plot.setLabel('left', 'Значения')
        self.top_plot.setLabel('bottom', 'Время')
        self.bottom_plot.setLabel('left', 'Значения')
        self.bottom_plot.setLabel('bottom', 'Время')

    def export_graph_to_word(self):
        try:
            with open('saved_params.json', 'r', encoding='utf-8') as f:
                profiles = json.load(f)  # предполагается, что файл содержит список словарей
        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Не удалось загрузить saved_params.json: {e}")
            return

        filename, _ = QFileDialog.getSaveFileName(self, "Сохранить файл Word", "", "Word Files (*.docx)")
        if not filename:
            return
        try:
            last_profile = profiles[-1]

            # Захватываем изображение графика
            pixmap = self.bottom_plot.grab()

            # Создаем QBuffer для получения байтов
            buffer = QBuffer()
            buffer.open(QBuffer.ReadWrite)
            pixmap.save(buffer, 'PNG')
            byte_array = buffer.data()

            # Временный файл для вставки
            import os
            with tempfile.NamedTemporaryFile(delete=False, suffix='.png') as tmp_file:
                tmp_path = tmp_file.name
                # Записываем изображение во временный файл
                tmp_file.write(byte_array)

            # Создаем документ Word
            doc = Document()

            current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            doc.add_heading("График и профили", level=1)
            doc.add_paragraph(f"Дата: {current_datetime}")

            # --- Вставляем таблицу профилей ---
            if isinstance(last_profile, dict):
                headers = list(last_profile.keys())
                values = list(last_profile.values())

                table = doc.add_table(rows=1, cols=len(headers))
                hdr_cells = table.rows[0].cells
                for i, header in enumerate(headers):
                    hdr_cells[i].text = header

                row_cells = table.add_row().cells
                for i, value in enumerate(values):
                    row_cells[i].text = str(value)
            else:
                # Если профиль не словарь, вставляем как текст
                doc.add_paragraph("Последний профиль не содержит данных.")

            # Получаем размеры изображения через PIL
            from PIL import Image
            with Image.open(tmp_path) as img:
                img_width, img_height = img.size  # в пикселях

            # Размеры страницы A4 в пунктах (1 дюйм = 72 пункта)
            page_width_pt = 595
            page_height_pt = 842
            margin_pt = 72  # 1 дюйм

            max_width_pt = page_width_pt - 2 * margin_pt
            max_height_pt = page_height_pt - 2 * margin_pt

            # Рассчитываем масштаб
            img_aspect = img_width / img_height
            page_aspect = max_width_pt / max_height_pt

            if img_width > max_width_pt or img_height > max_height_pt:
                if img_aspect > page_aspect:
                    scale_ratio = max_width_pt / img_width
                else:
                    scale_ratio = max_height_pt / img_height
            else:
                scale_ratio = 1

            # Рассчитываем размеры в пунктах
            display_width_pt = int(img_width * scale_ratio)
            display_height_pt = int(img_height * scale_ratio)

            # Обратите внимание: в add_picture лучше передавать параметры в единицах,
            # поддерживаемых `python-docx` (Points, Inches и т.д.)
            # Тут используют Inches, так как ширина/высота в пунктах, а 1 дюйм=72 пункта
            from docx.shared import Inches, Pt

            # Переводим в Inches
            def pts_to_inches(pt):
                return pt / 72

            width_in = pts_to_inches(display_width_pt)
            height_in = pts_to_inches(display_height_pt)

            # Вставляем изображение
            doc.add_picture(tmp_path, width=Inches(width_in), height=Inches(height_in))

            from PyQt5.QtWidgets import QInputDialog

            user_text, ok = QInputDialog.getMultiLineText(self, "Введите Комментарий",
                                                          "Введите комментарий для вставки в документ:")
            if ok and user_text.strip():
                doc.add_heading("Комментарий от испытывающего", level=2)
                doc.add_paragraph(user_text)

            # Сохраняем документ
            doc.save(filename)

            # Удаляем временный файл
            os.remove(tmp_path)

            QMessageBox.information(self, "Успех", "График успешно экспортирован в Word.")

        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Произошла ошибка при экспорте: {e}")

    def export_data_to_excel(self):
        """
        Экспорт данных в Excel (текущие все)
        """
        try:
            filename, _ = QFileDialog.getSaveFileName(self, "Сохранить данные в Excel", "", "Excel Files (*.xlsx)")
            if filename:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Данные"
                ws.append(["Время", "Значение 1", "Значение 2"])

                data = get_all_values()  # Эта функция для получения всех значений из базы данных postgreSQL
                for row in data:
                    ws.append([row[0].strftime("%Y-%m-%d %H:%M:%S"), row[1], row[2]])

                wb.save(filename)
                QMessageBox.information(self, "Успех", "Данные успешно экспортированы в Excel.")
        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Ошибка при экспорте: {e}")

    def import_data_from_excel(self):
        filename, _ = QFileDialog.getOpenFileName(
            self, "Выберите Excel-файл для импорта", "", "Excel Files (*.xlsx *.xls)"
        )
        if not filename:
            return

        try:
            # Открытие Excel файла
            wb = load_workbook(filename)
            sheet = wb.active

            parsed_times = []
            parsed_values = []
            parsed_values2 = []

            # Парсинг данных из Excel
            for row in sheet.iter_rows(min_row=3, values_only=True):
                time_cell, value_cell, value2_cell = row

                # Обработка времени
                if isinstance(time_cell, datetime):
                    dt = time_cell
                elif isinstance(time_cell, str):
                    try:
                        dt = datetime.strptime(time_cell, "%Y-%m-%d %H:%M:%S")
                    except ValueError:
                        continue  # пропускаем строки с некорректным форматом времени
                else:
                    continue  # пропускаем, если формат не распознан

                # Обработка значения
                try:
                    value = float(value_cell)
                    value2 = value2_cell
                except (TypeError, ValueError):
                    continue  # пропускаем некорректные значения

                parsed_times.append(dt)
                parsed_values.append(value)
                parsed_values2.append(value2)

            times_unix = []
            for dt in parsed_times:
                if isinstance(dt, datetime):
                    times_unix.append(dt.timestamp())
                else:
                    print(f"Неизвестный тип: {type(dt)}, значение: {dt}")

            # Конвертация времени в float (timestamp) для графика
            times_unix = [dt.timestamp() for dt in parsed_times]

            # Подключение к PostgreSQL
            conn = psycopg2.connect(
                user='postgres',
                password='postgres',
                host='localhost',
                port='5432',
                database='mydb'
            )
            cursor = conn.cursor()

            # Очистка таблицы
            cursor.execute("DELETE FROM data_points2")
            conn.commit()

            # Вставка новых данных
            data_to_insert = [(dt, v, c) for dt, v, c in zip(parsed_times, parsed_values, parsed_values2)]  # сохраняем как datetime
            insert_query = "INSERT INTO data_points2 (time, value, value2) VALUES (%s, %s, %s)"
            cursor.executemany(insert_query, data_to_insert)
            conn.commit()

            # Загрузка всех данных для отображения
            cursor.execute("SELECT time, value, value2 FROM data_points2 ORDER BY time")
            rows = cursor.fetchall()

            # Преобразование времени из базы (может быть datetime или строка)
            times = []
            for row in rows:
                time_obj = row[0]
                if isinstance(time_obj, datetime):
                    times.append(time_obj.timestamp())
                elif isinstance(time_obj, str):
                    try:
                        dt = datetime.strptime(time_obj, "%Y-%m-%d %H:%M:%S")
                        times.append(dt.timestamp())
                    except:
                        continue
                else:
                    continue

            values = [row[1] for row in rows]
            values2 = [row[2] for row in rows]
            cursor.close()
            conn.close()

            # Обновление графика
            self.top_line.setData([], [])
            self.bottom_line1.setData([], [])
            self.bottom_line2.setData([], [])

            # Передача данных в графики
            self.plot_data(times, values, self.top_line)
            self.plot_bottom_data(times, values2, self.bottom_line1)

            QMessageBox.information(self, "Импорт завершен", "Данные успешно импортированы из Excel.")

        except Exception as e:
            QMessageBox.warning(self, "Ошибка импорта", f"Не удалось импортировать данные:\n{e}")

    def closeEvent(self, event):
        if self.insert_thread and self.insert_thread.isRunning():
            self.insert_thread.stop()
            self.insert_thread.wait()
        event.accept()

# --- запуск ---
if __name__ == "__main__":
    root = tk.Tk()
    app1 = Application(root)
    root.mainloop()
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())