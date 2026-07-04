import sys, os, random, json

# Импортируем конфигурацию
from config import (
    IMAGES_DIR,
    EXCEL_FILE,
    VOSK_MODEL_PATH,
    BACKGROUND_IMAGE,
    SESSIONS,
    MASK_IMAGE
)


import sounddevice as sd
from datetime import datetime
from vosk import Model, KaldiRecognizer

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

from PIL import Image as PILImage
from collections import defaultdict
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QMessageBox,
    QLabel, QPushButton, QSlider, QComboBox, QFrame, QCheckBox, QGroupBox, QTextEdit, QButtonGroup
)

from PyQt6.QtGui import QPixmap, QPainter, QPen, QColor, QImage
from PyQt6.QtCore import Qt, QPoint, QTimer, QSize, QSettings
from PyQt6.QtCore import pyqtSignal
from PyQt6.QtCore import QObject


# Основные цвета ощущений
SENSATION_COLORS = {
    "Красный": (255, 0, 0),
    "Оранжевый": (255, 165, 0),
    "Желтый": (255, 255, 0),
    "Зеленый": (0, 128, 0),
    "Голубой": (0, 255, 255),
    "Синий": (0, 0, 255),
    "Фиолетовый": (128, 0, 128),
    "Розовый": (255, 192, 203),
    "Бирюзовый": (0, 206, 209),
    "Коричневый": (165, 42, 42),
    "Серый": (128, 128, 128),
    "Белый": (255, 255, 255),
    "Черный": (0, 0, 0),
    "Пурпурный": (128, 0, 128)
}

class Canvas(QWidget):
    def __init__(self):
        super().__init__()
        self.setMouseTracking(True)
        
        self.background = QPixmap(BACKGROUND_IMAGE)
        self.mask_image = QImage(MASK_IMAGE)

        self.drawing_layer = QImage(self.background.size(), QImage.Format.Format_ARGB32)
        self.drawing_layer.fill(Qt.GlobalColor.transparent)

        self.last_point = QPoint()
        self.cursor_pos = QPoint()
        self.drawing = False
        self.current_tool = "brush"
        
        self.brush_size = 20
        self.brush_opacity = 235
        self.intensity = 80
        self.brush_color = QColor(255, 0, 0)
        self.setCursor(Qt.CursorShape.CrossCursor)

    def export_image(self):
        result = QImage(self.background.size(), QImage.Format.Format_ARGB32)
        result.fill(Qt.GlobalColor.transparent)

        painter = QPainter(result)        
        painter.drawPixmap(0, 0, self.background)       # фон        
        painter.drawImage(0, 0, self.drawing_layer)     # рисунок
        painter.end()
        return result

    def wheelEvent(self, event):
        delta = event.angleDelta().y()
        modifiers = event.modifiers()

        # SHIFT = непрозрачность
        if modifiers & Qt.KeyboardModifier.ShiftModifier:
            if delta > 0:
                self.brush_opacity += 10
            else:
                self.brush_opacity -= 10

            self.brush_opacity = max(10, min(255, self.brush_opacity))
            print("Opacity:", self.brush_opacity)

        # CTRL = интенсивность
        elif modifiers & Qt.KeyboardModifier.ControlModifier:
            if delta > 0:
                self.intensity += 5
            else:
                self.intensity -= 5

            self.intensity = max(1, min(100, self.intensity))
            print("Intensity:", self.intensity)

        # Просто колесо = размер
        else:
            if delta > 0:
                self.brush_size += 2
            else:
                self.brush_size -= 2

            self.brush_size = max(3, min(300, self.brush_size))
            print("Size:", self.brush_size)

        if hasattr(self, "main_window"):

            self.main_window.size_slider.setValue(self.brush_size)
            self.main_window.opacity_slider.setValue(self.brush_opacity)
            self.main_window.intensity_slider.setValue(self.intensity)

        self.update()

    def set_tool(self, tool: str): self.current_tool = tool
    def set_brush_size(self, size: int): self.brush_size = max(3, size)
    def set_opacity(self, opacity: int): self.brush_opacity = opacity
    def set_intensity(self, intensity: int): self.intensity = max(1, min(100, intensity))
    def set_color(self, color: QColor): self.brush_color = color

    def mousePressEvent(self, event):
        # Средняя кнопка мыши = смена инструмента
        if event.button() == Qt.MouseButton.MiddleButton:
            tools = ["brush", "airbrush", "eraser"]

            if self.current_tool not in tools:
                self.current_tool = "brush"
            else:
                index = tools.index(self.current_tool)
                self.current_tool = tools[(index + 1) % len(tools)]

            print("Инструмент:", self.current_tool)

            if hasattr(self, "main_window"):
                tool_names = {
                    "brush": "Кисть",
                    "airbrush": "Распылитель",
                    "eraser": "Ластик"
                }

                self.main_window.tool_combo.setCurrentText(
                    tool_names[self.current_tool]
                )

            self.update()
            return

        # ЛКМ = рисование
        if event.button() == Qt.MouseButton.LeftButton:
            self.drawing = True
            self.last_point = self.map_to_original(event.position().toPoint())

    def map_to_original(self, widget_point: QPoint):
        if self.background.isNull():
            return widget_point
        scaled = self.background.scaled(self.size(), Qt.AspectRatioMode.KeepAspectRatio, 
                                      Qt.TransformationMode.SmoothTransformation)
        x_offset = (self.width() - scaled.width()) // 2
        y_offset = (self.height() - scaled.height()) // 2

        scale_x = self.background.width() / scaled.width()
        scale_y = self.background.height() / scaled.height()

        orig_x = int((widget_point.x() - x_offset) * scale_x)
        orig_y = int((widget_point.y() - y_offset) * scale_y)
        return QPoint(max(0, orig_x), max(0, orig_y))

    def get_touched_zones(self) -> dict:
        if self.mask_image.isNull():
            return {}

        zones = defaultdict(int)
        step = 2

        for x in range(0, self.drawing_layer.width(), step):
            for y in range(0, self.drawing_layer.height(), step):
                if self.drawing_layer.pixelColor(x, y).alpha() > 50:
                    m_color = self.mask_image.pixelColor(x, y)
                    if m_color.alpha() > 40:
                        key = f"{m_color.red()},{m_color.green()},{m_color.blue()}"
                        zones[key] += 1

        zone_names = {
            "255,0,0": "Голова",
            "255,100,0": "Шея",
            "0,255,0": "Левое плечо",
            "0,201,0": "Правое плечо",
            "0,0,255": "Грудь",
            "117,0,255": "Живот",
            "255,255,0": "Левая рука",
            "201,201,0": "Правая рука",
        }

        result = {}
        for key, count in zones.items():
            name = zone_names.get(key, f"Неизвестно ({key})")
            if count > 40:                    # порог
                result[name] = count

        print("🔍 Найденные зоны:", result)
        return result

    def paintEvent(self, event):
        painter = QPainter(self)

        if not self.background.isNull():

            scaled = self.background.scaled(
                self.size(),
                Qt.AspectRatioMode.KeepAspectRatio,
                Qt.TransformationMode.SmoothTransformation
            )

            x = (self.width() - scaled.width()) // 2
            y = (self.height() - scaled.height()) // 2

            painter.drawPixmap(x, y, scaled)

            scaled_drawing = self.drawing_layer.scaled(
                scaled.size(),
                Qt.AspectRatioMode.KeepAspectRatio,
                Qt.TransformationMode.SmoothTransformation
            )

            painter.drawImage(x, y, scaled_drawing)

            # Круг размера инструмента
            scale = scaled.width() / self.background.width()

            radius = int((self.brush_size * scale) / 2)

            cursor_pen = QPen(QColor(255, 255, 255, 180))
            cursor_pen.setWidth(2)

            painter.setPen(cursor_pen)
            painter.setBrush(Qt.BrushStyle.NoBrush)

            painter.drawEllipse(self.cursor_pos, radius, radius)

    def mouseMoveEvent(self, event):
        self.cursor_pos = event.position().toPoint()

        if not self.drawing:
            self.update()
            return

        painter = QPainter(self.drawing_layer)
        current = self.map_to_original(event.position().toPoint())

        color = QColor(self.brush_color)
        color.setAlpha(int(self.brush_opacity * (self.intensity / 100.0)))

        if self.current_tool == "eraser":
            painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_Clear)

            pen = QPen(
                Qt.GlobalColor.transparent,
                int(self.brush_size * 1.8),
                Qt.PenStyle.SolidLine,
                Qt.PenCapStyle.RoundCap,
                Qt.PenJoinStyle.RoundJoin
            )

            painter.setPen(pen)
            painter.drawLine(self.last_point, current)

        elif self.current_tool == "airbrush":
            painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_SourceOver)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(color)
            density = max(10, self.intensity)

            for _ in range(density):
                angle = random.uniform(0, 360)
                radius = random.uniform(0, self.brush_size)

                dx = radius * random.uniform(-1, 1)
                dy = radius * random.uniform(-1, 1)

                x = current.x() + dx
                y = current.y() + dy

                size = random.uniform(1, max(2, self.brush_size / 8))

                painter.drawEllipse(QPoint(int(x), int(y)), int(size), int(size))
        else:
            painter.setCompositionMode(QPainter.CompositionMode.CompositionMode_SourceOver)

            pen = QPen(
                color,
                self.brush_size,
                Qt.PenStyle.SolidLine,
                Qt.PenCapStyle.RoundCap,
                Qt.PenJoinStyle.RoundJoin
            )

            painter.setPen(pen)
            painter.drawLine(self.last_point, current)

        self.last_point = current
        self.update()

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self.drawing = False
            
            # Автоанализ после рисования
            if hasattr(self, "main_window"):

                # очищаем только основные галки зон
                for checkbox in self.main_window.zone_checkboxes.values():
                    checkbox.setChecked(False)

                self.main_window.start_analysis()

    def clear(self):
        self.drawing_layer.fill(Qt.GlobalColor.transparent)
        self.update()


class MainWindow(QMainWindow):

    voice_text_signal = pyqtSignal(str)

    def __init__(self):
        super().__init__()
        self.setWindowTitle("Тренажёр Интуиции — Рисование ощущений")
        self.settings = QSettings("intuition_app", "brush_settings")

        QTimer.singleShot(100, self.init_vosk)

        self.voice_active = False

        self.save_timer = QTimer()
        self.save_timer.setSingleShot(True)
        self.save_timer.timeout.connect(self.save_settings)

        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QHBoxLayout(central)
        main_layout.setContentsMargins(12, 12, 12, 12)
        main_layout.setSpacing(12)

        # Левая панель
        left_panel = QFrame()
        left_panel.setFrameShape(QFrame.Shape.StyledPanel)
        left_layout = QVBoxLayout(left_panel)
        self.canvas = Canvas()
        self.canvas.main_window = self
        
        # tools = QHBoxLayout()
        tools_layout = QVBoxLayout()
        top_tools = QHBoxLayout()
        bottom_tools = QHBoxLayout()

        self.tool_combo = QComboBox()
        self.tool_combo.addItems(["Кисть", "Распылитель", "Ластик"])
        self.tool_combo.currentTextChanged.connect(self.change_tool)

        self.size_slider = QSlider(Qt.Orientation.Horizontal)
        self.size_slider.setRange(5, 200)
        self.size_slider.setValue(20)

        self.opacity_slider = QSlider(Qt.Orientation.Horizontal)
        self.opacity_slider.setRange(30, 255)
        self.opacity_slider.setValue(235)

        self.intensity_slider = QSlider(Qt.Orientation.Horizontal)
        self.intensity_slider.setRange(1, 100)
        self.intensity_slider.setValue(80)

        red_btn = QPushButton("🔴 Красный")
        black_btn = QPushButton("⚫ Чёрный")
        red_btn.clicked.connect(lambda: self.set_quick_color(QColor(255, 0, 0)))
        black_btn.clicked.connect(lambda: self.set_quick_color(QColor(0, 0, 0)))

        clear_btn = QPushButton("🗑 Очистить рисунок")
        clear_btn.clicked.connect(self.canvas.clear)

        self.size_slider.valueChanged.connect(self.on_size_changed)
        self.opacity_slider.valueChanged.connect(self.on_opacity_changed)
        self.intensity_slider.valueChanged.connect(self.on_intensity_changed)

        top_tools.addWidget(QLabel("Инструмент:"))
        top_tools.addWidget(self.tool_combo)

        top_tools.addWidget(QLabel("Размер:"))
        top_tools.addWidget(self.size_slider)

        top_tools.addWidget(QLabel("Непрозрачность:"))
        top_tools.addWidget(self.opacity_slider)

        top_tools.addWidget(QLabel("Интенсивность:"))
        top_tools.addWidget(self.intensity_slider)

        bottom_tools.addWidget(red_btn)
        bottom_tools.addWidget(black_btn)
        bottom_tools.addStretch()
        bottom_tools.addWidget(clear_btn)

        tools_layout.addLayout(top_tools)
        tools_layout.addLayout(bottom_tools)

        left_layout.addLayout(tools_layout)
        left_layout.addWidget(self.canvas)

        # Правая панель
        right_panel = QFrame()
        right_panel.setFrameShape(QFrame.Shape.StyledPanel)
        right_layout = QVBoxLayout(right_panel)


        # =========================
        # ТЕКУЩИЙ ЦВЕТ КИСТИ
        # =========================

        brush_color_layout = QHBoxLayout()
        brush_color_layout.addWidget(QLabel("Цвет кисти:"))
        self.brush_color_preview = QLabel()
        self.brush_color_preview.setFixedSize(26, 26)
        self.update_brush_color_preview(QColor(255, 0, 0))
        brush_color_layout.addWidget(self.brush_color_preview)
        brush_color_layout.addStretch()
        right_layout.addLayout(brush_color_layout)

        # =========================
        # ВЫПАВШИЙ ЦВЕТ
        # =========================

        result_layout = QHBoxLayout()
        result_layout.addWidget(QLabel("Выпавший цвет:"))
        self.result_color_label = QLabel("------")
        self.result_color_label.setMinimumWidth(90)
        result_layout.addWidget(self.result_color_label)

        # Белый
        white_btn = QPushButton()
        white_btn.setFixedSize(28, 28)
        white_btn.setStyleSheet("""
            background-color: white;
            border: 1px solid gray;
            border-radius: 14px;
        """)

        # Красный
        red_result_btn = QPushButton()
        red_result_btn.setFixedSize(28, 28)
        red_result_btn.setStyleSheet("""
            background-color: red;
            border: 1px solid gray;
            border-radius: 14px;
        """)

        # Чёрный
        black_result_btn = QPushButton()
        black_result_btn.setFixedSize(28, 28)
        black_result_btn.setStyleSheet("""
            background-color: black;
            border: 1px solid gray;
            border-radius: 14px;
        """)

        white_btn.clicked.connect(lambda: self.set_result_color("------"))
        red_result_btn.clicked.connect(lambda: self.set_result_color("Красный"))
        black_result_btn.clicked.connect(lambda: self.set_result_color("Чёрный"))

        result_layout.addWidget(white_btn)
        result_layout.addWidget(red_result_btn)
        result_layout.addWidget(black_result_btn)

        result_layout.addStretch()
        right_layout.addLayout(result_layout)

        # =========================
        # ОПИСАНИЕ ОЩУЩЕНИЙ
        # =========================

        description_group = QGroupBox("Описание ощущений / звуков / образов")
        description_layout = QVBoxLayout()
        self.description_text = QTextEdit()

        # textarea примерно 5 строк высоты
        self.description_text.setFixedHeight(120)
        description_layout.addWidget(self.description_text)

        # =============================
        # КНОПКИ ХАРАКТЕРИСТИК ОЩУЩЕНИЙ

        characteristics_layout = QHBoxLayout()

        # Создаем горизонтальный макет для первой строки кнопок характеристик
        characteristics_layout_1 = QHBoxLayout()
        characteristics_1 = [
            "Легкое", "Тяжелое", "Воздушное", 
            "Твердое", "Гладкое", "Шершавое", "Пустота"
        ]

        # Создаем горизонтальный макет для второй строки кнопок характеристик
        characteristics_layout_2 = QHBoxLayout()
        characteristics_2 = [
            "Давящее", "Расширяющее"
        ]

        # Первая строка кнопок
        for char in characteristics_1:
            btn = QPushButton(char)
            btn.setFixedHeight(30)
            btn.clicked.connect(lambda checked, text=char: self.add_to_description(text))
            characteristics_layout_1.addWidget(btn)
            characteristics_layout_1.addSpacing(5)  # отступы между кнопками

        # Вторая строка кнопок
        for char in characteristics_2:
            btn = QPushButton(char)
            btn.setFixedSize(105, 30)
            btn.clicked.connect(lambda checked, text=char: self.add_to_description(text))
            characteristics_layout_2.addWidget(btn)
            characteristics_layout_2.addSpacing(5)  # отступы между кнопками

        # Выравнивание второй строки по левому краю
        characteristics_layout_2.setAlignment(Qt.AlignmentFlag.AlignLeft)
        
        # Добавляем обе строки в основной макет описания
        description_layout.addLayout(characteristics_layout_1)
        description_layout.addLayout(characteristics_layout_2)

        # // КНОПКИ ХАРАКТЕРИСТИК ОЩУЩЕНИЙ
        # ================================
       

        self.voice_text_signal.connect(self.append_voice_text)

        self.description_text.setPlaceholderText(
            "Опишите ощущения, звуки, образы, ассоциации..."
        )

        voice_buttons_layout = QHBoxLayout()

        self.voice_btn = QPushButton("🎤 Набрать текст голосом")
        self.voice_btn.clicked.connect(self.toggle_voice_input)

        self.clear_text_btn = QPushButton("🧹 Очистить текст")
        self.clear_text_btn.clicked.connect(self.description_text.clear)

        voice_buttons_layout.addWidget(self.voice_btn)
        voice_buttons_layout.addWidget(self.clear_text_btn)

        description_layout.addLayout(voice_buttons_layout)

        description_group.setLayout(description_layout)
        right_layout.addWidget(description_group)

        # =========================
        # ИНТЕНСИВНОСТЬ ОЩУЩЕНИЯ
        # =========================

        intensity_group = QGroupBox("Интенсивность ощущения 0 ... 10")

        intensity_layout = QHBoxLayout()

        # подпись слева
        intensity_layout.addWidget(QLabel("0"))

        self.feeling_button_group = QButtonGroup(self)
        self.feeling_button_group.setExclusive(True)

        self.feeling_buttons = []

        for i in range(1, 11):
            btn = QPushButton()
            btn.setCheckable(True)
            btn.setFixedSize(22, 22)

            btn.setStyleSheet("""
                QPushButton {
                    background-color: white;
                    border-radius: 11px;
                    border: 1px solid gray;
                }

                QPushButton:checked {
                    background-color: gray;
                    border: 1px solid gray;
                }
            """)
            # по умолчанию выбран 5
            if i == 5:
                btn.setChecked(True)

            self.feeling_button_group.addButton(btn, i)
            self.feeling_buttons.append(btn)
            intensity_layout.addWidget(btn)

        # подпись справа
        intensity_layout.addWidget(QLabel("10"))
        intensity_layout.addStretch()
        intensity_group.setLayout(intensity_layout)
        right_layout.addWidget(intensity_group)


        #===============
        # ЦВЕТА ОЩУЩЕНИЙ
        #===============

        # Создаем группу для цветов ощущений
        self.color_group = QGroupBox("Цвет ощущения")
        color_layout = QHBoxLayout()  # меняем на горизонтальное расположение

        self.color_buttons = {}

        # Добавляем хранение выбранных цветов  
        self.selected_colors = set()  # храним выбранные цвета

        for color_name in SENSATION_COLORS.keys():
            btn = QPushButton()
            btn.setFixedSize(30, 30)
            r, g, b = SENSATION_COLORS[color_name]
            btn.setStyleSheet(f"""
                background-color: rgb({r}, {g}, {b});
                border-radius: 15px;
            """)
            btn.setToolTip(color_name)
            
            # Исправляем лямбду, сохраняя значение color_name через параметр
            btn.clicked.connect(lambda checked, name=color_name: self.set_sensation_color(name))
            color_layout.addWidget(btn)
            color_layout.addSpacing(5)

            self.color_buttons[btn] = color_name

        # Добавляем растяжение, чтобы кнопки не слипались
        color_layout.addStretch()

        self.color_group.setLayout(color_layout)
        right_layout.addWidget(self.color_group)
        self.selected_color = None


        # Зоны
        zones_group = QGroupBox("Области ощущений")
        vl = QVBoxLayout()
        self.zone_checkboxes = {}
        main_zones = ["Голова", "Шея", "Грудь", "Левое плечо", "Правое плечо", "Живот", "Левая рука", "Правая рука"]
        for zone in main_zones:
            row = QHBoxLayout()
            cb = QCheckBox(zone)
            self.zone_checkboxes[zone] = cb
            row.addWidget(cb)
            row.addSpacing(30)
            # if zone in ["Голова", "Грудь", "Живот"]:
            #     for part in ["Верх", "Низ", "Лево", "Право", "Центр"]:
            #         scb = QCheckBox(part)
            #         row.addWidget(scb)
            row.addStretch()
            vl.addLayout(row)
        zones_group.setLayout(vl)
        
        # уменьшаем вертикальное растяжение
        zones_group.setMaximumHeight(220)
        right_layout.addWidget(zones_group)

        buttons_row = QHBoxLayout()

        self.analyze_btn = QPushButton("🔄 Обновить зоны - выставить галочки согласно закрашенным областям")
        self.analyze_btn.clicked.connect(self.start_analysis)

        clear_checks_btn = QPushButton("☑ Очистить все checkbox")
        clear_checks_btn.clicked.connect(self.clear_all_checkboxes)

        buttons_row.addWidget(self.analyze_btn)
        buttons_row.addWidget(clear_checks_btn)

        right_layout.addLayout(buttons_row)

        controls_group = QGroupBox("Управление")
        controls_layout = QVBoxLayout()

        controls_text = QLabel(
            "🖱 Колесо мыши — размер инструмента\n"
            "⇧ Shift + колесо — непрозрачность\n"
            "⌃ Ctrl + колесо — интенсивность\n"
            "🖲 Клик колёсиком — смена инструмента\n"
            "ЛКМ — рисование"
        )

        controls_text.setWordWrap(True)
        controls_layout.addWidget(controls_text)
        controls_group.setLayout(controls_layout)
        right_layout.addWidget(controls_group)

        self.done_btn = QPushButton("✔ Готово!")
        self.done_btn.clicked.connect(self.finish_round)
        right_layout.addWidget(self.done_btn)

        right_layout.addStretch(1)

        main_layout.addWidget(left_panel, stretch=55)
        main_layout.addWidget(right_panel, stretch=45)

        self.load_settings()


    def add_to_description(self, text):
        current_text = self.description_text.toPlainText()
        if current_text:
            self.description_text.setPlainText(f"{current_text} {text}")
        else:
            self.description_text.setPlainText(text)

    # метод для обработки выбора цвета
    def set_sensation_color(self, color_name):
        if color_name in self.selected_colors:
            self.selected_colors.remove(color_name)  # убираем если уже выбран
        else:
            self.selected_colors.add(color_name)     # добавляем новый
        
        # Обновляем стиль всех кнопок
        for btn, name in self.color_buttons.items():
            r, g, b = SENSATION_COLORS[name]
            
            if name in self.selected_colors:
                btn.setStyleSheet(f"""
                    background-color: rgb({r}, {g}, {b});
                    border: 2px solid white;
                    border-radius: 15px;
                """)
            else:
                btn.setStyleSheet(f"""
                    background-color: rgb({r}, {g}, {b});
                    border-radius: 15px;
                """)

    def init_vosk(self):
        self.vosk_model = Model(VOSK_MODEL_PATH) #vosk-model-small-ru-0.22
        # self.vosk_model = Model(r'D:\Users\Orinoko\Desktop\intuition\vosk-model-ru-0.22')

    def load_settings(self):
        size = self.settings.value("brush_size", 20, type=int)
        opacity = self.settings.value("brush_opacity", 235, type=int)
        intensity = self.settings.value("intensity", 80, type=int)

        color = self.settings.value("brush_color", "255,0,0")
        tool = self.settings.value("tool", "brush")
        if tool == "eraser":
            tool = "brush"

        tool_map = {
            "brush": "Кисть",
            "airbrush": "Распылитель",
            "eraser": "Ластик"
        }
        self.canvas.current_tool = tool
        self.tool_combo.setCurrentText(tool_map.get(tool, "Кисть"))


        # применяем в canvas
        self.canvas.brush_size = size
        self.canvas.brush_opacity = opacity
        self.canvas.intensity = intensity

        r, g, b = map(int, color.split(","))
        self.canvas.brush_color = QColor(r, g, b)
        self.canvas.current_tool = tool

        # синхронизация UI
        self.size_slider.setValue(size)
        self.opacity_slider.setValue(opacity)
        self.intensity_slider.setValue(intensity)

        self.update_brush_color_preview(QColor(r, g, b))

    def schedule_save(self):
        self.save_timer.start(800)  # 0.8 секунды после последнего изменения

    def save_settings(self):
        self.settings.setValue("brush_size", self.canvas.brush_size)
        self.settings.setValue("brush_opacity", self.canvas.brush_opacity)
        self.settings.setValue("intensity", self.canvas.intensity)

        c = self.canvas.brush_color
        self.settings.setValue("brush_color", f"{c.red()},{c.green()},{c.blue()}")
        if self.canvas.current_tool != "eraser":
            self.settings.setValue("tool", self.canvas.current_tool)

    def toggle_voice_input(self):
        if self.voice_active:
            self.voice_active = False
            self.voice_btn.setText("🎤 Голос")
            return

        self.voice_active = True
        self.voice_btn.setText("⏹ Слушаю...")

        self.recognizer = KaldiRecognizer(self.vosk_model, 16000)

        def callback(indata, frames, time, status):

            if not self.voice_active:
                return

            data = bytes(indata)

            if self.recognizer.AcceptWaveform(data):
                result = json.loads(self.recognizer.Result())
                text = result.get("text", "")

                if text:
                    self.voice_text_signal.emit(text)

        self.stream = sd.RawInputStream(
            samplerate=16000,
            blocksize=8000,
            dtype='int16',
            channels=1,
            callback=callback
        )

        self.stream.start()

    def update_brush_color_preview(self, color: QColor):
        self.brush_color_preview.setStyleSheet(f"""
            background-color: rgb({color.red()}, {color.green()}, {color.blue()});
            border: 1px solid gray;
            border-radius: 13px;
        """)

    def set_result_color(self, text: str):
        self.result_color_label.setText(text)

    def finish_round(self):
        # проверка: выбран ли выпавший цвет
        if not hasattr(self, "result_color_label") or self.result_color_label.text() == "------":
            QMessageBox.warning(
                self,
                "Внимание",
                "Сначала выберите выпавший цвет!"
            )
            return
        
        self.save_to_excel() # сохранение в excel
        self.save_to_json()   # сохранение в JSON

        self.canvas.clear() # очистка рисунка        
        self.clear_all_checkboxes()# очистка галок        
        self.result_color_label.setText("------")# сброс выпавшего цвета        
        self.description_text.clear() # очистка текстарии - описание ощущений
        self.feeling_button_group.button(5).setChecked(True)

    def clear_all_checkboxes(self):
        for checkbox in self.zone_checkboxes.values():
            checkbox.setChecked(False)

        # сброс интенсивности ощущения
        self.feeling_button_group.button(5).setChecked(True)

        # дополнительно снимаем вложенные галки
        for groupbox in self.findChildren(QGroupBox):
            for checkbox in groupbox.findChildren(QCheckBox):
                checkbox.setChecked(False)
        
        # Очищаем выбранные цвета
        self.selected_colors.clear()
        
        # Сброс стилей кнопок
        for btn, name in self.color_buttons.items():
            r, g, b = SENSATION_COLORS[name]
            btn.setStyleSheet(f"""
                background-color: rgb({r}, {g}, {b});
                border-radius: 15px;
            """)

    def get_feeling_intensity(self) -> int:
        val = self.feeling_button_group.checkedId()
        return val if val in range(1, 11) else 5    

    def append_voice_text(self, text):
        current = self.description_text.toPlainText()
        self.description_text.setPlainText(current + " " + text)

    def on_size_changed(self, v):
        self.canvas.set_brush_size(v)
        self.schedule_save()

    def on_opacity_changed(self, v):
        self.canvas.set_opacity(v)
        self.schedule_save()

    def on_intensity_changed(self, v):
        self.canvas.set_intensity(v)
        self.schedule_save()

    def set_quick_color(self, color: QColor):
        self.canvas.set_color(color)
        self.update_brush_color_preview(color)
        self.schedule_save()

    def change_tool(self, text: str):
        tool_map = {"Кисть": "brush", "Распылитель": "airbrush", "Ластик": "eraser"}
        self.canvas.set_tool(tool_map.get(text, "brush"))

    def start_analysis(self):
        self.analyze_btn.setText("⏳ Анализ...")
        self.analyze_btn.setEnabled(False)
        QTimer.singleShot(40, self.run_analysis)

    def run_analysis(self):
        zones = self.canvas.get_touched_zones()
        for name in zones.keys():
            if name in self.zone_checkboxes:
                self.zone_checkboxes[name].setChecked(True)
        self.analyze_btn.setText("🔄 Обновить зоны - выставить галочки согласно закрашенным областям")
        self.analyze_btn.setEnabled(True)

    def closeEvent(self, event):
        if hasattr(self, "stream"):
            self.stream.stop()
            self.stream.close()
    
        self.save_settings()
        event.accept()

    def color_name_to_rgb(self, name):
        mapping = {
            "Красный": "255,0,0",
            "Чёрный": "0,0,0",
            "------": "0,0,0"
        }
        return mapping.get(name, "0,0,0")

    def rgb_to_color_name(self, r, g, b):
        mapping = {
            (255, 0, 0): "Красный",
            (0, 0, 0): "Чёрный",
        }
        return mapping.get((r, g, b), f"{r},{g},{b}")
    
    # путь + имя для сохраняемого изображения
    def get_image_path(self):
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        image_path = os.path.join(IMAGES_DIR, f"image_{timestamp}.png")
        return image_path    
    
    # имя для сохраняемого изображения
    def get_image_name(self):
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        image_path = f"image_{timestamp}.png"
        return image_path    
    
    def save_to_excel(self):
        file_path = EXCEL_FILE

        # создаём или загружаем файл
        if os.path.exists(file_path):
            wb = load_workbook(file_path)
            ws = wb.active
        else:
            wb = Workbook()
            ws = wb.active
            ws.append([
                "Дата",
                "Интенсивность",
                "Описание",
                "Зоны",
                "Выпавший цвет",
                "Угаданный цвет",
                "Совпало",
                "Цвета ощущения",    # столбец H
                "Изображение"       # столбец I
            ])

            # =========================
            # ШИРИНА СТОЛБЦОВ
            # =========================

            columns = {
                "A": 12,   # Дата
                "B": 17,   # Интенсивность ~120 px
                "C": 70,   # Описание ~500 px
                "D": 18,   # Зоны ~130 px
                "E": 14,   # Выпавший цвет ~100 px
                "F": 14,   # Угаданный цвет ~100 px
                "G": 11,   # Совпало ~80 px
                "H": 16,   # Цвета ощущения
                "I": 30    # Изображение
            }

            for col, width in columns.items():
                ws.column_dimensions[col].width = width

        # =========================
        # СТИЛЬ ЗАГОЛОВКОВ
        # =========================

        header_font = Font(bold=True)

        header_alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

        for cell in ws[1]:
            cell.font = header_font
            cell.alignment = header_alignment

        # =========================
        #  ДАННЫЕ 
        # =========================

        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        intensity = self.get_feeling_intensity()
        description = self.description_text.toPlainText()

        zones_list = list(self.canvas.get_touched_zones().keys())
        if zones_list:
            zones = ",\n".join(zones_list)
        else:
            zones = "—"

        c = self.canvas.brush_color
        guessed_color = self.rgb_to_color_name(c.red(), c.green(), c.blue())
        result_color = self.result_color_label.text()
        match = (result_color == guessed_color)

        # -------- картинка --------
        self.canvas.export_image().save(self.get_image_path())

        # вставка строки
        ws.append([
            now,
            intensity,
            description,
            zones,
            self.result_color_label.text(),
            self.rgb_to_color_name(
                self.canvas.brush_color.red(),
                self.canvas.brush_color.green(),
                self.canvas.brush_color.blue()
            ),
            match,
            ",\n".join(self.selected_colors),  # цвета ощущения
            # место для изображения в I
        ])

        #######################
        # ОФОРМЛЕНИЕ СТРОК
        #######################

        row = ws.max_row

        # Дата
        ws[f"A{row}"].alignment = Alignment(
            wrap_text=True, # перенос текста
            horizontal="center",
            vertical="top"
        )

        # Интенсивность
        ws[f"B{row}"].alignment = Alignment(
            horizontal="center",
            vertical="top"
        )

        # Описание
        ws[f"C{row}"].alignment = Alignment(
            wrap_text=True, # перенос текста
            horizontal="left",
            vertical="top"
        )

        # Зоны
        ws[f"D{row}"].alignment = Alignment(
            horizontal="center",
            vertical="top",
            wrap_text=True
        )

        # Выпавший цвет
        ws[f"E{row}"].alignment = Alignment(
            horizontal="center",
            vertical="top"
        )

        # Угаданный цвет
        ws[f"F{row}"].alignment = Alignment(
            horizontal="center",
            vertical="top"
        )

        # Совпало
        ws[f"G{row}"].alignment = Alignment(
            horizontal="center",
            vertical="top"
        )
        
        # цвет ощущения
        ws[f"H{row}"].alignment = Alignment(
            wrap_text=True, # перенос текста
            horizontal="center",
            vertical="top"
        )

        img = XLImage(self.get_image_path())

        max_size = 300
        w, h = img.width, img.height
        scale = min(max_size / w, max_size / h)

        img.width = int(w * scale)
        img.height = int(h * scale)

        row = ws.max_row
        ws.row_dimensions[row].height = 230

        ws.add_image(img, f"I{row}")

        wb.save(file_path)

    def save_to_json(self):
        # Собираем все необходимые данные
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        intensity = self.get_feeling_intensity()
        description = self.description_text.toPlainText()
        
        zones = self.canvas.get_touched_zones()
        zones_list = list(zones.keys())
        
        result_color = self.result_color_label.text()
        
        c = self.canvas.brush_color
        guessed_color = self.rgb_to_color_name(c.red(), c.green(), c.blue())
        
        match = (result_color == guessed_color)
        
        # Формируем путь к файлу JSON
        json_filename = os.path.join(
            SESSIONS, 
            f"session_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
        )
        
        # Создаем структуру данных
        data = {
            "datetime": now,
            "intensity": intensity,
            "description": description,
            "zones": zones_list,
            "result_color": result_color,
            "guessed_color": guessed_color,
            "match": match,
            "tool": self.canvas.current_tool,
            "brush_size": self.canvas.brush_size,
            "brush_opacity": self.canvas.brush_opacity,
            "intensity_level": self.canvas.intensity,
            "sensation_colors": list(self.selected_colors),  # сохраняем список цветов
            "image_path": self.get_image_name()
            
        }
        
        # Сохраняем в JSON
        with open(json_filename, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=4)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = MainWindow()
    # window.show()
    window.showMaximized()
    sys.exit(app.exec())