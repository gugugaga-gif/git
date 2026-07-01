"""温度数据采集与热误差补偿专家系统"""

import sys
import os
import time
import struct
import math
import json
import configparser
import serial
import serial.tools.list_ports
import openpyxl
import shutil
import numpy as np
import requests
from datetime import datetime
from collections import deque

from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout,
    QLabel, QPushButton, QComboBox, QSpinBox, QDoubleSpinBox, QLineEdit,
    QTableWidget, QTableWidgetItem, QHeaderView, QGroupBox, QMessageBox, QSplitter,
    QTabWidget, QStackedWidget, QFileDialog, QSizePolicy, QScrollArea
)
from PyQt5.QtCore import QTimer, Qt
from PyQt5.QtGui import QColor, QPixmap, QFont, QPainter, QIcon
import pyqtgraph as pg

# ================= 配置 =================
CONFIG_FILE = "DTM_PY.ini"
DEFAULT_CONFIG = {
    'ExeSet': {'Lang': 'zh_JTCN', 'HisDir': './温度数据', 'Mode': '1'},
    'ComSet': {'Address': '1', 'Interval': '1', 'StartAddr': '0000', 'ChannelCount': '15'}
                 }
DEFAULT_COLORS = ['#FF0000', '#00AA00', '#0000FF', '#FF00FF', '#00AAAA', '#800000', '#FF7F00', '#800080',
                  '#008000', '#000080', '#F0C8A6', '#808000', '#008080', '#FFFF00', '#A52A2A']

# ================= 配置文件 =================
class ConfigManager:
    def __init__(self, filepath=CONFIG_FILE):
        self.filepath = filepath
        self.config = configparser.ConfigParser()
        self.load()

    def load(self):
        if os.path.exists(self.filepath):
            self.config.read(self.filepath, encoding='utf-8')
        else:
            for k, v in DEFAULT_CONFIG.items():
                self.config[k] = v
            self.save()

    def save(self):
        with open(self.filepath, 'w', encoding='utf-8') as f:
            self.config.write(f)

    def get(self, section, key, default=''):
        return self.config.get(section, key, fallback=default)

    def set(self, section, key, value):
        if section not in self.config:
            self.config[section] = {}
        self.config[section][key] = str(value)

# ================= 通讯模块=================
class ModbusRTU:
    def __init__(self, port, baud=9600):
        self.port = port
        self.baud = baud
        self.ser = None

    def connect(self):
        try:
            self.ser = serial.Serial(port=self.port, baudrate=self.baud, bytesize=8, parity='N', stopbits=1, timeout=1)
            return True, "串口连接成功"
        except Exception as e:
            return False, f"串口连接失败: {e}"

    def disconnect(self):
        if self.ser and self.ser.is_open:
            self.ser.close()

    @staticmethod
    def _crc16(data):
        crc = 0xFFFF
        for byte in data:
            crc ^= byte
            for _ in range(8):
                crc = (crc >> 1) ^ 0xA001 if crc & 1 else crc >> 1
        return crc.to_bytes(2, 'little')

    def read_holding_registers(self, slave_id, start_addr, count):
        if not self.ser or not self.ser.is_open:
            return None, "未连接"
        req = bytes([slave_id, 0x03, (start_addr >> 8) & 0xFF, start_addr & 0xFF, 0x00, count])
        req += self._crc16(req)
        try:
            self.ser.reset_input_buffer()
            self.ser.write(req)
            time.sleep(0.15)
            expected = 5 + 2 * count
            resp = self.ser.read(expected)
            if len(resp) < expected:
                return None, f"响应不完整 ({len(resp)}/{expected})"
            if resp[0] != slave_id or resp[1] != 0x03:
                return None, "响应异常"
            values = []
            for i in range(count):
                raw = resp[3 + 2 * i: 5 + 2 * i]
                values.append(struct.unpack('>h', raw)[0])
            return values, "OK"
        except Exception as e:
            return None, f"通讯异常: {e}"

# ================= 格式转换文件 =================
class TimeAxisItem(pg.AxisItem):
    def tickStrings(self, values, scale, spacing):
        strs = []
        for v in values:
            if v < 0:
                strs.append("")
                continue
            v = int(v)
            if v == 0:
                strs.append("0s")
                continue
            if v % 3600 == 0:
                strs.append(f"{v // 3600}h")
            elif v % 60 == 0:
                strs.append(f"{v // 60}min")
            else:
                strs.append(f"{v}s")
        return strs

    def tickSpacing(self, minVal, maxVal, size):
        dif = maxVal - minVal
        if dif <= 0:
            return []
        target_ticks = max(2, size / 80)
        raw_spacing = dif / target_ticks
        spacing = max(5, int(round(raw_spacing / 5.0)) * 5)
        return [(spacing, 0)]

# ================= 开始界面 =================
class WelcomeWidget(QWidget):
    def __init__(self, start_callback):
        super().__init__()
        self.start_callback = start_callback
        self.bg_pixmap = QPixmap("cover.png")
        self.init_ui()

    def init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.addStretch(2)

        btn_layout = QHBoxLayout()
        self.btn_start = QPushButton(" 进 入 系 统 ")
        self.btn_start.setFixedSize(300, 100)
        self.btn_start.setFont(QFont("微软雅黑", 20, QFont.Bold))
        self.btn_start.setStyleSheet("""
            QPushButton { background-color: rgba(128, 130, 132, 0.9); color: white; border-radius: 27px; border: 2px solid rgba(255, 255, 255, 0.7); }
            QPushButton:hover { background-color: rgba(150, 152, 155, 1); border: 2px solid rgba(255, 255, 255, 1); }
            QPushButton:pressed { background-color: rgba(90, 92, 95, 1); }
        """)
        self.btn_start.clicked.connect(self.start_callback)

        btn_layout.addStretch(5)
        btn_layout.addWidget(self.btn_start)
        btn_layout.addStretch(4)
        layout.addLayout(btn_layout)
        layout.addStretch(1)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.fillRect(self.rect(), QColor("#FFFFFF"))
        if not self.bg_pixmap.isNull():
            scaled = self.bg_pixmap.scaled(self.size(), Qt.IgnoreAspectRatio, Qt.SmoothTransformation)
            painter.drawPixmap(0, 0, scaled)

# ================= 温度采集模块 =================
class TempAcqWidget(QWidget):
    def __init__(self, cfg):
        super().__init__()
        self.cfg = cfg
        self.comm = None
        self.channel_count = int(self.cfg.get('ComSet', 'ChannelCount', '15'))
        self.is_recording = False
        self.is_collecting = False
        self.start_time = None
        self.latest_temps = []
        self.time_buffer = deque(maxlen=7200)
        self.temp_buffers = [deque(maxlen=7200) for _ in range(self.channel_count)]

        self.save_dir = "./温度数据"
        self.demo_dir = os.path.join(self.save_dir, "demo")
        self.current_wb = None
        self.demo_filepath = ""

        self.init_ui()
        self.sample_timer = QTimer()
        self.sample_timer.timeout.connect(self.do_sample)

    def init_ui(self):
        main_layout = QVBoxLayout(self)
        main_layout.setContentsMargins(10, 10, 10, 10)

        config_group = QGroupBox("参数配置与控制")
        config_group.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Maximum)
        cl = QGridLayout(config_group)
        cl.setContentsMargins(5, 5, 5, 5)

        cl.addWidget(QLabel("串口:"), 0, 0)
        self.com_combo = QComboBox()
        self.refresh_com_ports()
        cl.addWidget(self.com_combo, 0, 1)

        cl.addWidget(QLabel("从站地址:"), 0, 2)
        self.slave_spin = QSpinBox()
        self.slave_spin.setValue(1)
        cl.addWidget(self.slave_spin, 0, 3)

        cl.addWidget(QLabel("起始地址(0x):"), 0, 4)
        self.addr_edit = QLineEdit("0000")
        cl.addWidget(self.addr_edit, 0, 5)

        cl.addWidget(QLabel("通道数:"), 0, 6)
        self.channel_spin = QSpinBox()
        self.channel_spin.setValue(self.channel_count)
        self.channel_spin.valueChanged.connect(self.on_channel_count_changed)
        cl.addWidget(self.channel_spin, 0, 7)

        cl.addWidget(QLabel("采样间隔(s):"), 1, 0)
        self.interval_spin = QDoubleSpinBox()
        self.interval_spin.setValue(1.0)
        cl.addWidget(self.interval_spin, 1, 1)

        cl.addWidget(QLabel("小数位:"), 1, 2)
        self.decimal_spin = QSpinBox()
        self.decimal_spin.setValue(1)
        cl.addWidget(self.decimal_spin, 1, 3)

        self.btn_start = QPushButton("开始采集")
        self.btn_start.setStyleSheet("background-color: #409EFF; color: white; font-weight: bold;")
        self.btn_start.clicked.connect(self.start_recording)
        self.btn_start.setFixedWidth(200)

        self.btn_stop = QPushButton("停止采集")
        self.btn_stop.setStyleSheet("background-color: #F56C6C; color: white; font-weight: bold;")
        self.btn_stop.setEnabled(False)
        self.btn_stop.clicked.connect(self.stop_recording)
        self.btn_stop.setFixedWidth(200)

        self.btn_collect = QPushButton("开始收集数据")
        self.btn_collect.setStyleSheet("background-color: #E6A23C; color: white; font-weight: bold;")
        self.btn_collect.setEnabled(False)
        self.btn_collect.clicked.connect(self.start_collecting)
        self.btn_collect.setFixedWidth(200)

        self.btn_save = QPushButton("保存至Excel")
        self.btn_save.setStyleSheet("background-color: #67C23A; color: white; font-weight: bold;")
        self.btn_save.setEnabled(False)
        self.btn_save.clicked.connect(self.save_to_excel)
        self.btn_save.setFixedWidth(200)

        self.btn_refresh = QPushButton("清空绘图面板")
        self.btn_refresh.clicked.connect(self.refresh_ui)
        self.btn_refresh.setFixedWidth(200)

        cl.addWidget(self.btn_start, 1, 4)
        cl.addWidget(self.btn_stop, 1, 5)
        cl.addWidget(self.btn_collect, 1, 6)
        cl.addWidget(self.btn_save, 1, 7)
        cl.addWidget(self.btn_refresh, 1, 8)
        cl.setColumnStretch(9, 1)
        main_layout.addWidget(config_group, stretch=0)

        splitter = QSplitter(Qt.Horizontal)
        splitter.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)

        self.temp_table = QTableWidget(self.channel_count, 2)
        self.temp_table.setHorizontalHeaderLabels(['测点', '实时温度(°C)'])
        self.temp_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        splitter.addWidget(self.temp_table)

        right = QWidget()
        rl = QVBoxLayout(right)
        rl.setContentsMargins(0, 0, 0, 0)
        ctrl_l = QHBoxLayout()
        ctrl_l.addWidget(QLabel("显示通道:"))
        self.cb_view = QComboBox()
        self.cb_view.addItem("所有通道")
        for i in range(self.channel_count):
            self.cb_view.addItem(f"T{i + 1}")
        self.cb_view.currentIndexChanged.connect(self.update_curve_view)
        ctrl_l.addWidget(self.cb_view)
        ctrl_l.addStretch()
        rl.addLayout(ctrl_l)

        pg.setConfigOption('background', 'w')
        pg.setConfigOption('foreground', 'k')

        time_axis = TimeAxisItem(orientation='bottom')
        self.plot_widget = pg.PlotWidget(axisItems={'bottom': time_axis}, title="温度数据采集")
        self.plot_widget.setLabel('left', '温度', units='°C')
        self.plot_widget.setLabel('bottom', '时间')
        self.plot_widget.showGrid(x=True, y=True, alpha=0.3)

        pen_black = pg.mkPen(color='k', width=2)
        for axis_pos in ['top', 'bottom', 'left', 'right']:
            self.plot_widget.showAxis(axis_pos)
            self.plot_widget.getAxis(axis_pos).setPen(pen_black)
        self.plot_widget.getAxis('top').setStyle(showValues=False)
        self.plot_widget.getAxis('right').setStyle(showValues=False)

        self.curves = []
        for i in range(self.channel_count):
            pen = pg.mkPen(color=DEFAULT_COLORS[i % len(DEFAULT_COLORS)], width=2)
            self.curves.append(self.plot_widget.plot([], [], pen=pen, name=f'T{i + 1}'))
        rl.addWidget(self.plot_widget)
        splitter.addWidget(right)
        splitter.setSizes([200, 800])
        main_layout.addWidget(splitter, 1)

        self.update_table_init()
        self.update_curve_view(0)

    def refresh_com_ports(self):
        self.com_combo.clear()
        for p in serial.tools.list_ports.comports():
            self.com_combo.addItem(p.device)
        if self.com_combo.count() == 0:
            self.com_combo.addItem("COM1")

    def on_channel_count_changed(self, value):
        old_count = self.channel_count
        self.channel_count = value

        self.temp_table.setRowCount(value)
        for i in range(value):
            if not self.temp_table.item(i, 0):
                self.temp_table.setItem(i, 0, QTableWidgetItem(f"T{i + 1}"))
            if not self.temp_table.item(i, 1):
                self.temp_table.setItem(i, 1, QTableWidgetItem("--"))

        if value > old_count:
            for i in range(old_count, value):
                self.temp_buffers.append(deque(maxlen=7200))
                pen = pg.mkPen(color=DEFAULT_COLORS[i % len(DEFAULT_COLORS)], width=2)
                curve = self.plot_widget.plot([], [], pen=pen, name=f'T{i + 1}')
                self.curves.append(curve)
        elif value < old_count:
            for i in range(old_count - 1, value - 1, -1):
                self.temp_buffers.pop()
                curve = self.curves.pop()
                self.plot_widget.removeItem(curve)

        current_idx = self.cb_view.currentIndex()
        self.cb_view.blockSignals(True)
        self.cb_view.clear()
        self.cb_view.addItem("所有通道")
        for i in range(self.channel_count):
            self.cb_view.addItem(f"T{i + 1}")
        self.cb_view.setCurrentIndex(current_idx if current_idx < self.cb_view.count() else 0)
        self.cb_view.blockSignals(False)
        self.update_curve_view(self.cb_view.currentIndex())

    def update_table_init(self):
        for i in range(self.channel_count):
            self.temp_table.setItem(i, 0, QTableWidgetItem(f"T{i + 1}"))
            self.temp_table.setItem(i, 1, QTableWidgetItem("--"))

    def update_curve_view(self, idx):
        for i in range(self.channel_count):
            is_visible = (idx == 0) or (i == idx - 1)
            self.temp_table.setRowHidden(i, not is_visible)
            self.curves[i].setVisible(is_visible)

        if self.plot_widget.plotItem.legend is not None:
            self.plot_widget.plotItem.legend.scene().removeItem(self.plot_widget.plotItem.legend)
            self.plot_widget.plotItem.legend = None

        legend = self.plot_widget.addLegend(colCount=2)
        for i in range(self.channel_count):
            if (idx == 0) or (i == idx - 1):
                legend.addItem(self.curves[i], f'T{i + 1}')

    def start_recording(self):
        if not self.com_combo.currentText():
            return QMessageBox.warning(self, "警告", "未检测到有效串口")
        self.comm = ModbusRTU(self.com_combo.currentText(), 9600)
        ok, msg = self.comm.connect()
        if not ok:
            return QMessageBox.critical(self, "连接失败", msg)

        self.channel_count = self.channel_spin.value()
        self.refresh_ui()
        self.start_time = datetime.now()

        self.is_recording = True
        self.btn_start.setEnabled(False)
        self.btn_collect.setEnabled(True)
        self.btn_stop.setEnabled(True)

        self.sample_timer.start(int(self.interval_spin.value() * 1000))

    def start_collecting(self):
        if not self.is_recording:
            return QMessageBox.warning(self, "警告", "请先点击【开始采集】建立连接！")

        try:
            if not os.path.exists(self.demo_dir):
                os.makedirs(self.demo_dir)

            time_str = datetime.now().strftime('%Y%m%d_%H%M%S')
            self.demo_filepath = os.path.join(self.demo_dir, f"demo_{time_str}.xlsx")
            self.current_wb = openpyxl.Workbook()
            ws = self.current_wb.active
            ws.title = "温度时序数据"
            ws.append(["时间(s)"] + [f"T{i + 1}(℃)" for i in range(self.channel_count)])
            self.current_wb.save(self.demo_filepath)

            self.is_collecting = True
            self.btn_collect.setEnabled(False)
            self.btn_save.setEnabled(True)

        except Exception as e:
            return QMessageBox.critical(self, "错误", f"创建 Demo 数据暂存文件失败:\n{e}")

    def stop_recording(self):
        self.sample_timer.stop()
        if self.comm:
            self.comm.disconnect()

        self.is_recording = False
        self.is_collecting = False

        self.btn_start.setEnabled(True)
        self.btn_stop.setEnabled(False)
        self.btn_collect.setEnabled(False)

        if self.current_wb:
            try:
                self.current_wb.save(self.demo_filepath)
            except:
                pass
            finally:
                self.current_wb = None

    def save_to_excel(self):
        if not self.demo_filepath or not os.path.exists(self.demo_filepath):
            return QMessageBox.warning(self, "警告", "当前没有处于收集状态或可保存的数据！")

        if self.current_wb:
            try:
                self.current_wb.save(self.demo_filepath)
                self.current_wb = None
            except:
                pass

        if not os.path.exists(self.save_dir):
            os.makedirs(self.save_dir)

        filename = os.path.basename(self.demo_filepath).replace("demo_", "")
        final_path = os.path.join(self.save_dir, filename)

        try:
            shutil.move(self.demo_filepath, final_path)
            self.demo_filepath = ""
            self.btn_save.setEnabled(False)
            QMessageBox.information(self, "保存成功", f"数据已成功归档至:\n{final_path}")
        except Exception as e:
            QMessageBox.critical(self, "保存失败", f"文件转移失败:\n{e}")

    def refresh_ui(self):
        if self.demo_filepath and os.path.exists(self.demo_filepath):
            try:
                if self.current_wb:
                    self.current_wb = None
                os.remove(self.demo_filepath)
            except:
                pass
        self.demo_filepath = ""
        self.is_collecting = False
        self.btn_save.setEnabled(False)
        if self.is_recording:
            self.btn_collect.setEnabled(True)

        self.time_buffer.clear()
        for buf in self.temp_buffers:
            buf.clear()
        for curve in self.curves:
            curve.setData([], [])
        self.latest_temps = []
        for i in range(self.channel_count):
            item = self.temp_table.item(i, 1)
            if item:
                item.setText("--")
        if self.is_recording:
            self.start_time = datetime.now()

    def do_sample(self):
        vals, msg = self.comm.read_holding_registers(
            self.slave_spin.value(),
            int(self.addr_edit.text(), 16),
            self.channel_count
        )
        if not vals:
            return
        div = 10 ** self.decimal_spin.value()
        self.latest_temps = [round(v / div, self.decimal_spin.value()) for v in vals]
        elapsed = round((datetime.now() - self.start_time).total_seconds(), 1)

        self.time_buffer.append(elapsed)
        for i, t in enumerate(self.latest_temps):
            if i < self.temp_table.rowCount():
                self.temp_table.item(i, 1).setText(str(t))
                self.temp_buffers[i].append(t)
                self.curves[i].setData(list(self.time_buffer), list(self.temp_buffers[i]))

        if self.is_collecting and self.current_wb:
            row_data = [elapsed] + self.latest_temps[:self.channel_count]
            self.current_wb.active.append(row_data)

# ================= 热误差分析与补偿模块 =================
class AxisCompensationWidget(QWidget):
    def __init__(self, temp_acq_widget, axis_name="X"):
        super().__init__()
        self.temp_acq = temp_acq_widget
        self.axis_name = axis_name

        # 几何误差系数
        self.geo_coeffs = []
        self.geo_x_data = []

        # 状态存储文件路径
        self.states_file = f"states_{self.axis_name}.json"

        # 热误差状态列表：拟合热误差斜率
        self.thermal_states = []
        self.state_buttons = []

        self.init_ui()
        self.update_geo_formula_display()

        # 初始化时加载本地存储的状态
        self.load_states()

        self.machine_error_shown = False
        self.calc_timer = QTimer()
        self.calc_timer.timeout.connect(self.do_realtime_compensation)
        self.calc_timer.start(20)

    def init_ui(self):
        main_layout = QVBoxLayout(self)
        main_layout.setContentsMargins(5, 5, 5, 5)

        self.tabs = QTabWidget()
        self.tab_geo = QWidget()
        self.tab_thermal = QWidget()

        self.init_geo_tab()
        self.init_thermal_tab()

        self.tabs.addTab(self.tab_geo, f"几何误差建模 ({self.axis_name}轴)")
        self.tabs.addTab(self.tab_thermal, f"热误差建模与补偿 ({self.axis_name}轴)")
        self.tabs.setStyleSheet("""
            QTabBar::tab { padding: 8px 18px; font-weight: bold; font-size: 14px; background-color: #E4E7ED; border-top-left-radius: 4px; border-top-right-radius: 4px; margin-right: 2px;}
            QTabBar::tab:selected { background-color: white; color: #409EFF; }
        """)
        main_layout.addWidget(self.tabs)

    # ---------------- 几何误差建模 ----------------
    def init_geo_tab(self):
        main_vbox = QVBoxLayout(self.tab_geo)
        main_vbox.setContentsMargins(5, 5, 5, 5)

        layout = QHBoxLayout()
        main_vbox.addLayout(layout)

        splitter = QSplitter(Qt.Horizontal)
        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        left_layout.setContentsMargins(0, 0, 0, 0)
        left_top_layout = QHBoxLayout()

        data_group = QGroupBox("定位误差数据")
        dl = QVBoxLayout(data_group)
        btn_load_geo = QPushButton("导入数据 (Excel)")
        btn_load_geo.clicked.connect(self.load_geo_data)
        dl.addWidget(btn_load_geo)

        self.geo_table = QTableWidget(0, 2)
        self.geo_table.setHorizontalHeaderLabels(['目标位置(mm)', '定位误差(μm)'])
        self.geo_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        dl.addWidget(self.geo_table)
        left_top_layout.addWidget(data_group, stretch=1)

        ctrl_group = QGroupBox("多项式拟合控制")
        cl = QVBoxLayout(ctrl_group)
        cl.setContentsMargins(5, 5, 5, 5)
        large_font = QFont("微软雅黑", 14, QFont.Bold)

        deg_hbox = QHBoxLayout()
        lbl_deg = QLabel("多项式次数:")
        lbl_deg.setFont(large_font)
        deg_hbox.addWidget(lbl_deg)
        self.poly_degree_spin = QSpinBox()
        self.poly_degree_spin.setRange(1, 10)
        self.poly_degree_spin.setValue(4)
        self.poly_degree_spin.setFont(large_font)
        self.poly_degree_spin.valueChanged.connect(self.update_geo_formula_display)
        deg_hbox.addWidget(self.poly_degree_spin)
        cl.addLayout(deg_hbox)

        self.btn_fit_geo = QPushButton("生成拟合模型")
        self.btn_fit_geo.setFont(large_font)
        self.btn_fit_geo.clicked.connect(lambda: self.fit_geometric_error(save=True))
        cl.addWidget(self.btn_fit_geo)

        left_top_layout.addWidget(ctrl_group, stretch=1)
        left_layout.addLayout(left_top_layout, stretch=1)

        self.plot_geo = pg.PlotWidget(title=f"定位误差曲线 ({self.axis_name}轴)")
        self.plot_geo.setLabel('left', '定位误差', units='um')
        self.plot_geo.setLabel('bottom', '目标位置', units='mm')
        self.plot_geo.addLegend()
        self.plot_geo.showGrid(x=True, y=True, alpha=0.3)
        self.plot_geo.setMouseEnabled(x=True, y=True)

        pen_black = pg.mkPen(color='k', width=2)
        for axis_pos in ['top', 'bottom', 'left', 'right']:
            self.plot_geo.showAxis(axis_pos)
            self.plot_geo.getAxis(axis_pos).setPen(pen_black)
        self.plot_geo.getAxis('top').setStyle(showValues=False)
        self.plot_geo.getAxis('right').setStyle(showValues=False)

        self.scatter_raw = pg.ScatterPlotItem(size=8, pen=pg.mkPen(None), brush=pg.mkBrush('k'), name="实测点")
        self.curve_geo = self.plot_geo.plot(pen=pg.mkPen('r', width=2), name="拟合曲线")
        self.plot_geo.addItem(self.scatter_raw)
        left_layout.addWidget(self.plot_geo, stretch=2)
        splitter.addWidget(left_widget)

        right_widget = QWidget()
        right_layout = QVBoxLayout(right_widget)
        right_layout.setContentsMargins(0, 0, 0, 0)

        formula_group = QGroupBox("多项式拟合公式与系数")
        fl = QVBoxLayout(formula_group)
        self.lbl_geo_formula = QLabel()
        self.lbl_geo_formula.setAlignment(Qt.AlignCenter)
        self.lbl_geo_formula.setStyleSheet(
            "color: black; font-family: 'Times New Roman'; font-size: 26px; font-weight: bold;")
        fl.addWidget(self.lbl_geo_formula)

        self.tbl_geo_coeffs = QTableWidget(0, 5)
        self.tbl_geo_coeffs.horizontalHeader().setVisible(False)
        self.tbl_geo_coeffs.verticalHeader().setVisible(False)
        self.tbl_geo_coeffs.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.tbl_geo_coeffs.verticalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.tbl_geo_coeffs.setStyleSheet("QTableWidget { border: 2px solid black; gridline-color: black; }")
        self.tbl_geo_coeffs.setShowGrid(True)
        fl.addWidget(self.tbl_geo_coeffs)
        right_layout.addWidget(formula_group, stretch=1)

        metrics_group = QGroupBox("评估指标")
        ml = QVBoxLayout(metrics_group)
        self.metrics_table = QTableWidget(4, 2)
        self.metrics_table.setHorizontalHeaderLabels(['指标', '数值'])
        self.metrics_table.setFont(QFont("微软雅黑", 14, QFont.Bold))
        self.metrics_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.metrics_table.verticalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.metrics_table.verticalHeader().setVisible(False)
        self.metrics_table.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)

        metrics_names = ["拟合次数", "R² (决定系数)", "RMSE (均方根误差)", "最大残差(绝对值)"]
        for i, name in enumerate(metrics_names):
            item_name = QTableWidgetItem(name)
            item_name.setTextAlignment(Qt.AlignCenter)
            self.metrics_table.setItem(i, 0, item_name)
            item_val = QTableWidgetItem("--")
            item_val.setTextAlignment(Qt.AlignCenter)
            self.metrics_table.setItem(i, 1, item_val)

        ml.addWidget(self.metrics_table)
        right_layout.addWidget(metrics_group, stretch=2)
        splitter.addWidget(right_widget)
        splitter.setSizes([600, 600])
        layout.addWidget(splitter)

    # ---------------- 热误差建模与补偿 ----------------
    def init_thermal_tab(self):
        main_vbox = QVBoxLayout(self.tab_thermal)
        main_vbox.setContentsMargins(5, 5, 5, 5)

        layout = QVBoxLayout()
        main_vbox.addLayout(layout)

        splitter = QSplitter(Qt.Horizontal)

        # ========== 左侧：状态生成与管理 ==========
        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        left_layout.setContentsMargins(5, 5, 5, 5)

        group_step1 = QGroupBox("配置温度状态")
        g1_layout = QVBoxLayout(group_step1)

        row_layout = QHBoxLayout()
        row_layout.addWidget(QLabel("设置温度状态个数:"))
        self.spin_state_count = QSpinBox()
        self.spin_state_count.setRange(1, 50)
        self.spin_state_count.setValue(9)
        self.spin_state_count.setFixedWidth(60)
        row_layout.addWidget(self.spin_state_count)
        # ====== 生成/更新状态按钮 ======
        btn_gen_states = QPushButton("生成/更新状态")
        btn_gen_states.setStyleSheet("background-color: #409EFF; color: white; font-weight: bold;")
        btn_gen_states.clicked.connect(lambda: self.generate_state_buttons(save=True))
        row_layout.addWidget(btn_gen_states)
        # ====== 清除全部状态按钮 ======
        btn_clear_states = QPushButton("清除全部状态")
        btn_clear_states.setStyleSheet("background-color: #F56C6C; color: white; font-weight: bold;")
        btn_clear_states.clicked.connect(self.clear_all_thermal_states)
        row_layout.addWidget(btn_clear_states)

        g1_layout.addLayout(row_layout)
        left_layout.addWidget(group_step1)

        group_step2 = QGroupBox("各状态热误差导入与建模")
        g2_layout = QVBoxLayout(group_step2)

        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_content = QWidget()
        self.grid_states = QGridLayout(self.scroll_content)
        self.scroll_area.setWidget(self.scroll_content)
        g2_layout.addWidget(self.scroll_area)

        left_layout.addWidget(group_step2)
        splitter.addWidget(left_widget)

        # ========== 右侧：显示与实时补偿 ==========
        right_widget = QWidget()
        right_layout = QVBoxLayout(right_widget)
        right_layout.setContentsMargins(5, 5, 5, 5)

        # 1. 顶部：热误差斜率建模与系数
        group_formula = QGroupBox("热误差斜率建模与系数")
        rf_layout = QVBoxLayout(group_formula)

        self.lbl_thermal_formula = QLabel(f"δ{self.axis_name}(T) = b₀ + b₁T₁ + b₂T₂ + b₃T₃")
        self.lbl_thermal_formula.setAlignment(Qt.AlignCenter)
        self.lbl_thermal_formula.setStyleSheet(
            "color: black; font-family: 'Times New Roman'; font-size: 20px; font-weight: bold; margin: 10px;")
        rf_layout.addWidget(self.lbl_thermal_formula)

        self.table_thermal_coeffs = QTableWidget(2, 4)
        self.table_thermal_coeffs.horizontalHeader().setVisible(False)
        self.table_thermal_coeffs.verticalHeader().setVisible(False)
        self.table_thermal_coeffs.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table_thermal_coeffs.verticalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table_thermal_coeffs.setStyleSheet("QTableWidget { border: 2px solid black; gridline-color: black; }")
        self.table_thermal_coeffs.setShowGrid(True)
        self.table_thermal_coeffs.setMaximumHeight(70)

        headers = ["b₀", "b₁", "b₂", "b₃"]
        for col, title in enumerate(headers):
            item = QTableWidgetItem(title)
            item.setTextAlignment(Qt.AlignCenter)
            item.setFont(QFont("微软雅黑", 10, QFont.Bold))
            self.table_thermal_coeffs.setItem(0, col, item)

            val_item = QTableWidgetItem("--")
            val_item.setTextAlignment(Qt.AlignCenter)
            val_item.setFont(QFont("微软雅黑", 10))
            self.table_thermal_coeffs.setItem(1, col, val_item)
        rf_layout.addWidget(self.table_thermal_coeffs)
        right_layout.addWidget(group_formula)

        # 2. 曲线与右侧控制面板
        h_plot_ctrl_layout = QHBoxLayout()

        self.plot_thermal_error = pg.PlotWidget(title=f"误差曲线 ({self.axis_name}轴)")
        self.plot_thermal_error.setLabel('left', '误差值', units='μm')
        self.plot_thermal_error.setLabel('bottom', '目标位置', units='mm')
        self.plot_thermal_error.addLegend()
        self.plot_thermal_error.showGrid(x=True, y=True, alpha=0.3)
        pen_black = pg.mkPen(color='k', width=2)
        for axis_pos in ['top', 'bottom', 'left', 'right']:
            self.plot_thermal_error.showAxis(axis_pos)
            self.plot_thermal_error.getAxis(axis_pos).setPen(pen_black)
        self.plot_thermal_error.getAxis('top').setStyle(showValues=False)
        self.plot_thermal_error.getAxis('right').setStyle(showValues=False)

        h_plot_ctrl_layout.addWidget(self.plot_thermal_error, stretch=4)

        v_ctrl_layout = QVBoxLayout()
        v_ctrl_layout.setContentsMargins(5, 0, 0, 0)

        # 3. 实时温度显示
        group_live_temp = QGroupBox("实时温度显示")
        lt_layout = QVBoxLayout(group_live_temp)
        labels = ["前轴承 (T1):", "丝杠螺母 (T2):", "后轴承 (T3):"]
        self.combo_sensors = []
        self.lbl_live_temps = []
        for i, text in enumerate(labels):
            lbl = QLabel(text)
            lbl.setFont(QFont("微软雅黑", 10, QFont.Bold))
            lt_layout.addWidget(lbl)

            cb = QComboBox()
            for ch in range(self.temp_acq.channel_count):
                cb.addItem(f"传感器 T{ch + 1}")
            cb.setCurrentIndex(min(i, self.temp_acq.channel_count - 1))
            self.combo_sensors.append(cb)
            lt_layout.addWidget(cb)

            lbl_live = QLabel("-- ℃")
            lbl_live.setAlignment(Qt.AlignCenter)
            lbl_live.setStyleSheet(
                "color: #303133; font-weight: bold; font-size: 14px; border: 1px solid #DCDFE6; border-radius: 4px; padding: 4px; background-color: #F2F6FC;")
            self.lbl_live_temps.append(lbl_live)
            lt_layout.addWidget(lbl_live)

            if i < len(labels) - 1:
                lt_layout.addSpacing(15)

        v_ctrl_layout.addWidget(group_live_temp)

        # 4. 综合误差补偿计算
        group_comp = QGroupBox("综合误差补偿计算")
        rc_layout = QVBoxLayout(group_comp)

        h_x = QHBoxLayout()
        # 新增/修改：标签更改为实时位置，输入框变为自动获取只读框
        h_x.addWidget(QLabel(f"实时位置 {self.axis_name.lower()} (mm):"))
        self.le_target_x = QLineEdit("0.0")
        self.le_target_x.setFixedWidth(120)
        self.le_target_x.setReadOnly(True)
        self.le_target_x.setStyleSheet("font-size: 14px; padding: 4px; background-color: #F2F6FC; color: #409EFF; font-weight: bold;")
        h_x.addWidget(self.le_target_x)
        h_x.addStretch()
        rc_layout.addLayout(h_x)

        # 5. δ(p) 和 δ(T) 展示 ---------
        self.lbl_geo_err = QLabel("当前几何误差 δ(p):\n-- μm")
        self.lbl_geo_err.setAlignment(Qt.AlignCenter)
        self.lbl_geo_err.setStyleSheet(
            "color: white; background-color: #E6A23C; font-size: 14px; font-weight: bold; padding: 8px; border-radius: 5px;")
        rc_layout.addWidget(self.lbl_geo_err)

        self.lbl_thermal_slope = QLabel("当前热误差斜率 δ(T):\n--")
        self.lbl_thermal_slope.setAlignment(Qt.AlignCenter)
        self.lbl_thermal_slope.setStyleSheet(
            "color: white; background-color: #F56C6C; font-size: 14px; font-weight: bold; padding: 8px; border-radius: 5px;")
        rc_layout.addWidget(self.lbl_thermal_slope)

        rc_layout.addSpacing(10)
        # -----------------------------------------------------

        self.lbl_final_comp = QLabel("综合补偿量:\n0.000 μm")
        self.lbl_final_comp.setAlignment(Qt.AlignCenter)
        self.lbl_final_comp.setStyleSheet(
            "color: white; background-color: #67C23A; font-size: 16px; font-weight: bold; padding: 10px; border-radius: 5px;")
        rc_layout.addWidget(self.lbl_final_comp)

        lbl_formula_comp = QLabel(f"公式: 综合补偿 = -(δ(p) + x.δ(T))")
        lbl_formula_comp.setAlignment(Qt.AlignCenter)
        lbl_formula_comp.setStyleSheet("color: #606266; font-style: italic; font-weight: bold; margin-top: 5px;")
        rc_layout.addWidget(lbl_formula_comp)

        v_ctrl_layout.addWidget(group_comp)
        v_ctrl_layout.addStretch()

        h_plot_ctrl_layout.addLayout(v_ctrl_layout, stretch=1)
        right_layout.addLayout(h_plot_ctrl_layout, stretch=5)

        splitter.addWidget(right_widget)
        splitter.setSizes([450, 950])
        layout.addWidget(splitter)

        self.generate_state_buttons(save=False)

    # ================= 状态存储功能 =================
    def save_states(self):
        geo_data = []
        for r in range(self.geo_table.rowCount()):
            try:
                p_item = self.geo_table.item(r, 0)
                e_item = self.geo_table.item(r, 1)
                if p_item and e_item:
                    geo_data.append((float(p_item.text()), float(e_item.text())))
            except Exception:
                pass

        data = {
            'state_count': self.spin_state_count.value(),
            'thermal_states': self.thermal_states,
            'geo_raw_data': geo_data,
            'geo_poly_degree': self.poly_degree_spin.value()
        }
        try:
            with open(self.states_file, 'w', encoding='utf-8') as f:
                json.dump(data, f, indent=4)
        except Exception as e:
            print(f"保存状态失败 ({self.axis_name}): {e}")

    def load_states(self):
        if os.path.exists(self.states_file):
            try:
                with open(self.states_file, 'r', encoding='utf-8') as f:
                    data = json.load(f)

                    # 1. 数据并自动拟合
                    geo_data = data.get('geo_raw_data', [])
                    deg = data.get('geo_poly_degree', 4)
                    self.poly_degree_spin.setValue(deg)

                    if geo_data:
                        self.geo_table.setRowCount(len(geo_data))
                        for r, (p, e) in enumerate(geo_data):
                            self.geo_table.setItem(r, 0, QTableWidgetItem(str(p)))
                            self.geo_table.setItem(r, 1, QTableWidgetItem(str(e)))
                        self.fit_geometric_error(save=False)

                    # 2. 温度状态配置及热误差数据
                    count = data.get('state_count', 9)
                    self.spin_state_count.setValue(count)
                    self.thermal_states = data.get('thermal_states', [None] * count)

                    self.generate_state_buttons(save=False)
                    for idx, state in enumerate(self.thermal_states):
                        if state:
                            t1, t2, t3 = state['T']
                            btn = self.state_buttons[idx]
                            btn.setText(f"状态 {idx + 1} [已录入]\n(T1:{t1:.1f} T2:{t2:.1f} T3:{t3:.1f})")
                            btn.setStyleSheet(
                                "background-color: #67C23A; color: white; font-weight: bold; border-radius: 4px;")
            except Exception as e:
                print(f"加载状态失败 ({self.axis_name}): {e}")

    # ================= 核心功能函数 =================
    def generate_state_buttons(self, save=True):
        count = self.spin_state_count.value()

        new_states = [None] * count
        for i in range(min(count, len(self.thermal_states))):
            new_states[i] = self.thermal_states[i]
        self.thermal_states = new_states

        self.state_buttons = []

        for i in reversed(range(self.grid_states.count())):
            widget = self.grid_states.itemAt(i).widget()
            if widget:
                widget.setParent(None)

        cols = 2 if count > 10 else 1

        for i in range(count):
            btn = QPushButton(f"状态 {i + 1}\n(点击导入数据)")
            btn.setMinimumHeight(60)
            btn.setStyleSheet("""
                QPushButton { background-color: #F2F6FC; border: 1px solid #DCDFE6; border-radius: 4px; color: #606266; }
                QPushButton:hover { border-color: #409EFF; color: #409EFF; }
            """)
            btn.clicked.connect(lambda checked, idx=i: self.import_thermal_error_for_state(idx))

            row = i // cols
            col = i % cols
            self.grid_states.addWidget(btn, row, col)
            self.state_buttons.append(btn)

            if self.thermal_states[i] is not None:
                t1, t2, t3 = self.thermal_states[i]['T']
                btn.setText(f"状态 {i + 1} [已录入]\n(T1:{t1:.1f} T2:{t2:.1f} T3:{t3:.1f})")
                btn.setStyleSheet("background-color: #67C23A; color: white; font-weight: bold; border-radius: 4px;")

        if save:
            self.save_states()

    def import_thermal_error_for_state(self, idx):
        if len(self.geo_coeffs) == 0:
            QMessageBox.warning(self, "操作失败", "请先在【几何误差建模】页完成多项式模型拟合！")
            return

        filepath, _ = QFileDialog.getOpenFileName(self, f"导入 状态{idx + 1} 的热误差数据", "",
                                                  "Excel/CSV Files (*.xlsx *.xls *.csv)")
        if not filepath:
            return

        try:
            rows_data = []
            if filepath.lower().endswith('.csv'):
                import csv
                with open(filepath, 'r', encoding='utf-8-sig') as f:
                    reader = csv.reader(f)
                    rows_data = list(reader)
            else:
                wb = openpyxl.load_workbook(filepath, data_only=True)
                ws = wb.active
                rows_data = list(ws.iter_rows(values_only=True))

            if len(rows_data) < 3:
                QMessageBox.warning(self, "数据结构错误", "所选文件行数过少，必须包含表头、温度参数行以及数据行。")
                return

            t1, t2, t3 = 20.0, 20.0, 20.0
            row1 = rows_data[1]
            if len(row1) >= 5:
                try:
                    t1 = float(row1[2]) if row1[2] not in (None, "") else 20.0
                    t2 = float(row1[3]) if row1[3] not in (None, "") else 20.0
                    t3 = float(row1[4]) if row1[4] not in (None, "") else 20.0
                except:
                    pass

            A_list = []
            Y_list = []

            for row in rows_data[2:]:
                if len(row) >= 2:
                    try:
                        x = float(row[0])
                        e_total = float(row[1])

                        if not math.isnan(x) and not math.isnan(e_total):
                            e_geo = np.polyval(self.geo_coeffs, x)
                            e_th = e_total - e_geo

                            if abs(x) > 1e-6:
                                k = e_th / x
                                A_list.append([1.0, t1, t2, t3])
                                Y_list.append(k)
                    except (ValueError, TypeError):
                        pass

            if len(A_list) < 4:
                QMessageBox.warning(self, "有效数据不足",
                                    "提取到的有效数据点不足4个（请检查位置和误差列），无法进行解算拟合。")
                return

            A = np.array(A_list)
            Y = np.array(Y_list)
            coeffs, residuals, rank, s = np.linalg.lstsq(A, Y, rcond=None)
            b0, b1, b2, b3 = coeffs

            self.thermal_states[idx] = {
                'T': [t1, t2, t3],
                'coeffs': [float(b0), float(b1), float(b2), float(b3)]
            }

            btn = self.state_buttons[idx]
            btn.setText(f"状态 {idx + 1} [已录入]\n(T1:{t1:.1f} T2:{t2:.1f} T3:{t3:.1f})")
            btn.setStyleSheet("background-color: #67C23A; color: white; font-weight: bold; border-radius: 4px;")

            self.save_states()

            QMessageBox.information(self, "导入成功",
                                    f"状态 {idx + 1} 成功解析完毕且已保存。\n获取到温度: T1={t1}, T2={t2}, T3={t3}\n"
                                    f"热误差斜率系数:\nb0 = {b0:.4e}\nb1 = {b1:.4e}\nb2 = {b2:.4e}\nb3 = {b3:.4e}")
        except Exception as e:
            QMessageBox.critical(self, "导入失败", f"导入数据时发生未知错误：\n{str(e)}")

    def update_thermal_coeffs_table(self, coeffs):
        for col, val in enumerate(coeffs):
            item = QTableWidgetItem(f"{val:.3e}")
            item.setTextAlignment(Qt.AlignCenter)
            item.setFont(QFont("微软雅黑", 10))
            self.table_thermal_coeffs.setItem(1, col, item)

    # ================= 新增：通过 NC-Link API 获取实时位置 =================
    def get_machine_realtime_position(self):
        """
        从 NC-Link API 获取当前轴的实时坐标。
        返回 (success, position, error_msg)
        """
        api_url = "http://192.168.1.12:19002/v1/NCDM4125A00864/data"
        headers = {
            'Content-Type': 'application/json',
            'Accept': 'application/json'
        }

        if self.axis_name.upper() == 'X':
            path = "/MACHINE/AXIS@0/SCREW/POSITION"
        elif self.axis_name.upper() == 'Y':
            path = "/MACHINE/AXIS@1/SCREW/POSITION"
        elif self.axis_name.upper() == 'Z':
            path = "/MACHINE/AXIS@2/SCREW/POSITION"
        else:
            return False, 0.0, f"未知的轴名称: {self.axis_name}"

        payload = {
            "operation": "get_value",
            "items": [{"path": path}]
        }

        try:
            # timeout=0.5 秒，防止机床掉线时请求卡死导致整个 UI 界面无响应
            response = requests.post(api_url, headers=headers, data=json.dumps(payload), timeout=0.5)

            if response.status_code == 200:
                result = response.json()
                if result.get("status") == "SUCCESS" and result.get("code") == 0:
                    values = result.get("value", [])
                    if values and len(values) > 0 and len(values[0]) > 0:
                        try:
                            position = float(values[0][0])
                            return True, position, ""
                        except (ValueError, TypeError):
                            return False, 0.0, "解析位置数据失败（数据格式异常）"
                    else:
                        return False, 0.0, "响应中未包含有效的位置数据"
                else:
                    return False, 0.0, f"API返回状态异常: {result.get('status')}"
            else:
                return False, 0.0, f"HTTP错误: {response.status_code}"

        except requests.exceptions.Timeout:
            return False, 0.0, "连接机床API超时(请检查网络或机床状态)"
        except requests.exceptions.ConnectionError:
            return False, 0.0, "拒绝连接或网络断开"
        except Exception as e:
            return False, 0.0, f"请求异常: {str(e)}"

    def do_realtime_compensation(self):
        # 1. 尝试从 NC-Link 接口获取实时坐标
        success, current_pos, error_msg = self.get_machine_realtime_position()

        if success:
            self.le_target_x.setText(f"{current_pos:.4f}")
            x = current_pos
            self.machine_error_shown = False # 恢复成功后，重置弹窗标志
        else:
            x = 0.0
            self.le_target_x.setText("获取失败")
            # 只有在未弹窗时才弹窗，防止每秒弹出一个框卡死主界面
            if not self.machine_error_shown:
                self.machine_error_shown = True
                QMessageBox.critical(self, "机床通讯错误", f"获取 {self.axis_name} 轴位置失败！\n原因: {error_msg}")
            # 如果获取失败，直接 return 中止此次补偿计算
            return

        # 2. 获取最新温度数据
        latest = self.temp_acq.latest_temps
        t_vals = [0.0, 0.0, 0.0]
        for i in range(3):
            cb = self.combo_sensors[i]
            idx = cb.currentIndex()
            if idx < len(latest) and latest:
                val = latest[idx]
            else:
                val = 0.0
            t_vals[i] = val
            self.lbl_live_temps[i].setText(f"{val:.1f} ℃")

        best_dist = float('inf')
        best_state = None
        best_idx = -1

        for i, state in enumerate(self.thermal_states):
            if state is not None:
                st_T = state['T']
                dist = math.sqrt((t_vals[0] - st_T[0]) ** 2 + (t_vals[1] - st_T[1]) ** 2 + (t_vals[2] - st_T[2]) ** 2)
                if dist < best_dist:
                    best_dist = dist
                    best_state = state
                    best_idx = i

        if best_state is None:
            return

        b0, b1, b2, b3 = best_state['coeffs']
        self.update_thermal_coeffs_table(best_state['coeffs'])

        # --------- 分解计算并更新新标签 ---------
        geo_err = 0.0
        if len(self.geo_coeffs) > 0:
            geo_err = np.polyval(self.geo_coeffs, x)

        current_slope = b0 + b1 * t_vals[0] + b2 * t_vals[1] + b3 * t_vals[2]
        thermal_err = current_slope * x

        self.lbl_geo_err.setText(f"当前几何误差 δ(p):\n{geo_err:.3f} μm")
        self.lbl_thermal_slope.setText(f"当前热误差斜率 δ(T):\n{current_slope:.5e}")

        total_error = geo_err + thermal_err
        comp = -total_error
        self.lbl_final_comp.setText(f"综合补偿量:\n{comp:+.3f} μm")

        self.plot_thermal_error.clear()
        if len(self.geo_x_data) > 0:
            max_x = max(self.geo_x_data)
        else:
            max_x = max(1000, x * 1.5) if x > 0 else 1000

        x_arr = np.linspace(0, max_x, 200)
        geo_arr = np.polyval(self.geo_coeffs, x_arr) if len(self.geo_coeffs) > 0 else np.zeros_like(x_arr)

        colors = ['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd', '#8c564b', '#e377c2', '#7f7f7f', '#bcbd22',
                  '#17becf']

        for i, state in enumerate(self.thermal_states):
            if state is not None:
                st_b0, st_b1, st_b2, st_b3 = state['coeffs']
                st_T = state['T']

                state_slope = st_b0 + st_b1 * st_T[0] + st_b2 * st_T[1] + st_b3 * st_T[2]
                state_error_arr = geo_arr + state_slope * x_arr

                pen_color = colors[i % len(colors)]
                if i == best_idx:
                    pen_style = pg.mkPen(color=pen_color, width=4, style=Qt.SolidLine)
                else:
                    pen_style = pg.mkPen(color=pen_color, width=2, style=Qt.SolidLine)

                curve_name = f"状态 {i + 1}"
                self.plot_thermal_error.plot(x_arr, state_error_arr, pen=pen_style, name=curve_name)

        self.plot_thermal_error.plot([x], [total_error], symbol='star', symbolSize=16, symbolBrush='#F56C6C',
                                     name="当前目标坐标")

    # ---------------- 几何误差功能 ----------------
    def update_geo_formula_display(self):
        deg = self.poly_degree_spin.value()
        self.lbl_geo_formula.setText(f"δ{self.axis_name}(p) = Σ aᵢ pⁱ  (i=0~{deg})")

    def fit_geometric_error(self, save=True):
        data = self.get_table_data(self.geo_table, 2, 0)
        if len(data) == 0:
            if save:
                QMessageBox.warning(self, "警告", "请先导入几何误差数据！")
            return

        x, y = data[:, 0], data[:, 1]
        self.geo_x_data = x
        deg = self.poly_degree_spin.value()
        self.geo_coeffs = np.polyfit(x, y, deg)
        p_func = np.poly1d(self.geo_coeffs)

        coeffs = self.geo_coeffs[::-1]
        n = len(coeffs)
        cols = 5
        rows = ((n + cols - 1) // cols) * 2
        self.tbl_geo_coeffs.setRowCount(rows)
        self.tbl_geo_coeffs.setColumnCount(min(n, cols))
        for i in range(n):
            r = (i // cols) * 2
            c = i % cols
            name_item = QTableWidgetItem(f"a{i}")
            name_item.setTextAlignment(Qt.AlignCenter)
            name_item.setFont(QFont("Arial", 10, QFont.Bold))
            self.tbl_geo_coeffs.setItem(r, c, name_item)
            val_item = QTableWidgetItem(f"{coeffs[i]:.2e}")
            val_item.setTextAlignment(Qt.AlignCenter)
            val_item.setFont(QFont("Arial", 9))
            self.tbl_geo_coeffs.setItem(r + 1, c, val_item)

        self.scatter_raw.setData(x, y)
        x_smooth = np.linspace(min(x), max(x), 200)
        y_smooth = p_func(x_smooth)
        self.curve_geo.setData(x_smooth, y_smooth)
        self.plot_geo.setXRange(0, max(x) + 10, padding=0.0)
        self.plot_geo.setYRange(min(0, np.min(y)), np.max(y), padding=0.0)

        y_fit = p_func(x)
        r2 = 1 - (np.sum((y - y_fit) ** 2) / np.sum((y - np.mean(y)) ** 2))
        rmse = np.sqrt(np.mean((y - y_fit) ** 2))
        max_res = np.max(np.abs(y - y_fit))

        def set_val(r, val):
            item = QTableWidgetItem(val)
            item.setTextAlignment(Qt.AlignCenter)
            self.metrics_table.setItem(r, 1, item)

        set_val(0, str(deg))
        set_val(1, f"{r2:.5f}")
        set_val(2, f"{rmse:.3f}")
        set_val(3, f"{max_res:.3f}")

        if save:
            self.save_states()

    def load_geo_data(self):
        filepath, _ = QFileDialog.getOpenFileName(self, "导入几何误差数据", "", "Excel/CSV Files (*.xlsx *.xls *.csv)")
        if not filepath:
            return
        try:
            rows_data = []
            if filepath.lower().endswith('.csv'):
                import csv
                with open(filepath, 'r', encoding='utf-8-sig') as f:
                    reader = csv.reader(f)
                    rows_data = list(reader)
            else:
                wb = openpyxl.load_workbook(filepath, data_only=True)
                ws = wb.active
                rows_data = list(ws.iter_rows(values_only=True))

            data = []
            for row in rows_data:
                try:
                    x = float(row[0])
                    y = float(row[1])
                    if not math.isnan(x) and not math.isnan(y):
                        data.append((x, y))
                except (ValueError, IndexError, TypeError):
                    pass

            self.geo_table.setRowCount(len(data))
            for r, (p, e) in enumerate(data):
                self.geo_table.setItem(r, 0, QTableWidgetItem(str(p)))
                self.geo_table.setItem(r, 1, QTableWidgetItem(str(e)))

            self.fit_geometric_error(save=True)
        except Exception as e:
            QMessageBox.critical(self, "错误", f"解析失败:\n{str(e)}")

    def get_table_data(self, table, cols, start):
        return np.array(
            [[float(table.item(i, 0).text()), float(table.item(i, 1).text())] for i in range(table.rowCount())])

    def clear_all_thermal_states(self):
        reply = QMessageBox.warning(
            self,
            "操作确认",
            f"\n确定要清除【{self.axis_name}轴】的所有热误差状态数据\n",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No
        )

        if reply == QMessageBox.Yes:
            count = self.spin_state_count.value()
            self.thermal_states = [None] * count

            for i, btn in enumerate(self.state_buttons):
                btn.setText(f"状态 {i + 1}\n(点击导入数据)")
                btn.setStyleSheet("""
                    QPushButton { background-color: #F2F6FC; border: 1px solid #DCDFE6; border-radius: 4px; color: #606266; }
                    QPushButton:hover { border-color: #409EFF; color: #409EFF; }
                """)

            for col in range(4):
                item = self.table_thermal_coeffs.item(1, col)
                if item:
                    item.setText("--")

            self.lbl_thermal_slope.setText("当前热误差斜率 δ(T):\n--")
            self.lbl_final_comp.setText("综合补偿量:\n0.000 μm")
            self.plot_thermal_error.clear()
            self.save_states()

            QMessageBox.information(self, "操作成功", f"【{self.axis_name}轴】的所有状态数据已成功清除。")

# ================= 主窗口 =================
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("机床热误差补偿专家系统(武汉理工大学)")

        self.setWindowIcon(QIcon("wuli.png"))
        self.resize(1500, 950)
        self.cfg = ConfigManager()

        self.stacked_widget = QStackedWidget()
        self.setCentralWidget(self.stacked_widget)
        self.stacked_widget.addWidget(WelcomeWidget(lambda: self.stacked_widget.setCurrentIndex(1)))

        main_app = QWidget()
        layout = QVBoxLayout(main_app)

        self.main_tabs = QTabWidget()
        self.main_tabs.setStyleSheet("""
            QTabBar::tab { padding: 10px 25px; font-weight: bold; font-size: 16px; background-color: #DCDFE6; border-top-left-radius: 6px; border-top-right-radius: 6px;}
            QTabBar::tab:selected { background-color: white; color: #409EFF; }
        """)

        temp_monitor_module = TempAcqWidget(self.cfg)
        x_axis_module = AxisCompensationWidget(temp_monitor_module, axis_name="X")
        y_axis_module = AxisCompensationWidget(temp_monitor_module, axis_name="Y")

        self.main_tabs.addTab(temp_monitor_module, "实时温度监控")
        self.main_tabs.addTab(x_axis_module, "X轴热误差补偿")
        self.main_tabs.addTab(y_axis_module, "Y轴热误差补偿")

        layout.addWidget(self.main_tabs)
        self.stacked_widget.addWidget(main_app)

if __name__ == '__main__':
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())