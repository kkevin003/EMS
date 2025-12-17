# 檔案位置：modules/sys_tools/monitor.py
# -*- coding: utf-8 -*-
# System Monitor Ultimate S-16 (Hardware Specs & PowerShell Clock)
# 修正：
# 1. 【硬體規格】新增抓取 CPU 型號、硬碟型號，並顯示在卡片上 (GPU 原本已有)
# 2. 【CPU 時脈】改用 PowerShell 抓取效能計數器，嘗試解決時脈不動的問題
# 3. 【介面優化】RichInfoCard 增加一行顯示硬體型號 (Spec)，資訊更完整

import sys
import psutil
import time
import subprocess
import threading
import socket 
from collections import deque

from PyQt6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QGridLayout, QLabel, QTreeWidget, QTreeWidgetItem, 
                             QFrame, QMenu, QMessageBox, QTabWidget, QSplitter)
from PyQt6.QtCore import Qt, QTimer, QThread, pyqtSignal
from PyQt6.QtGui import QAction, QColor, QFont

import pyqtgraph as pg

# --- 全域樣式 ---
STYLESHEET = """
QMainWindow { background-color: #121212; }
QLabel { color: #E0E0E0; font-family: 'Segoe UI', 'Microsoft JhengHei'; }

/* 分頁與列表 */
QTabWidget::pane { border: 1px solid #333; background: #121212; }
QTabBar::tab {
    background: #1E1E1E; color: #888; padding: 8px 20px;
    border: 1px solid #333; margin-right: 2px;
}
QTabBar::tab:selected { 
    background: #2D2D2D; color: #FFF; font-weight: bold; border-bottom: 2px solid #2979FF;
}
QTreeWidget {
    background-color: #1E1E1E; color: #E0E0E0; border: 1px solid #333;
    font-family: 'Consolas', 'Segoe UI'; font-size: 13px; outline: none;
}
QTreeWidget::item { height: 28px; border-bottom: 1px solid #252525; }
QTreeWidget::item:hover { background-color: #333333; }
QTreeWidget::item:selected { background-color: #1565C0; color: white; }
QHeaderView::section {
    background-color: #2D2D2D; color: #FFFFFF; padding: 5px; border: none; font-weight: bold;
}

/* Rich Card 樣式 (高度增加以容納型號) */
QFrame#RichCard {
    background-color: #1E1E1E;
    border-radius: 6px;
    border-left: 4px solid #555;
    border-top: 1px solid #333;
    border-right: 1px solid #333;
    border-bottom: 1px solid #333;
}
QLabel#RichTitle { font-size: 12px; font-weight: bold; color: #AAAAAA; }
QLabel#RichValue { font-size: 20px; font-weight: bold; margin-top: 0px; margin-bottom: 0px; }
QLabel#RichSpec { font-size: 11px; color: #DDDDDD; font-weight: bold; } /* 新增：硬體型號 */
QLabel#RichDetail { font-size: 11px; color: #888888; }
"""

class NumericSortItem(QTreeWidgetItem):
    def __lt__(self, other):
        column = self.treeWidget().sortColumn()
        text1 = self.text(column)
        text2 = other.text(column)
        try:
            if column == 0: return int(text1)
            if column in [2, 3, 4]:
                val1 = float(text1.replace(',', '').replace('%', '').replace('N/A', '-1'))
                val2 = float(text2.replace(',', '').replace('%', '').replace('N/A', '-1'))
                return val1 < val2
            return text1.lower() < text2.lower()
        except: return text1 < text2

# ----------------- Workers -----------------

class HardwareInfoWorker(QThread):
    """【S-16】啟動時抓取一次硬體型號資訊"""
    specs_ready = pyqtSignal(dict) # {cpu: str, disk: str}

    def run(self):
        specs = {"cpu": "Unknown CPU", "disk": "Unknown Disk"}
        try:
            # 1. CPU Name
            cmd = "wmic cpu get name"
            out = subprocess.check_output(cmd, shell=True, encoding='utf-8')
            lines = [line.strip() for line in out.split('\n') if line.strip()]
            if len(lines) > 1: specs["cpu"] = lines[1]
            
            # 2. Disk Model (取第一個)
            cmd = "wmic diskdrive get model"
            out = subprocess.check_output(cmd, shell=True, encoding='utf-8')
            lines = [line.strip() for line in out.split('\n') if line.strip()]
            if len(lines) > 1: specs["disk"] = lines[1] # 取第一顆硬碟
        except: pass
        
        self.specs_ready.emit(specs)

class CPUClockWorker(QThread):
    """
    【S-16】使用 PowerShell 抓取效能百分比
    這是目前 Windows 上最能抓到 Turbo Boost 的方法
    """
    clock_updated = pyqtSignal(float) # GHz

    def run(self):
        # 取得基礎頻率
        try:
            base_freq = psutil.cpu_freq().max
            if base_freq == 0: base_freq = 2500
        except: base_freq = 2500

        while True:
            try:
                # 使用 PowerShell 抓取 "% Processor Performance"
                # 這包含了 Turbo Boost (例如 120% = 超頻 20%)
                # 使用 -MaxSamples 1 抓取一次
                ps_cmd = "Get-Counter -Counter '\\Processor Information(_Total)\\% Processor Performance' -MaxSamples 1 | Select-Object -ExpandProperty CounterSamples | Select-Object -ExpandProperty CookedValue"
                
                # 注意：如果系統是中文，計數器名稱可能不同。
                # 這裡我們先嘗試英文，如果您的 Windows 是完全繁中版且沒有英文計數器映射，這可能會失敗。
                # 但 Win10/11 通常保留英文別名。
                
                startupinfo = subprocess.STARTUPINFO()
                startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
                startupinfo.wShowWindow = subprocess.SW_HIDE
                
                output = subprocess.check_output(["powershell", "-NoProfile", "-Command", ps_cmd], 
                                                 startupinfo=startupinfo, stderr=subprocess.DEVNULL, encoding='utf-8')
                
                val = float(output.strip())
                real_mhz = base_freq * (val / 100.0)
                self.clock_updated.emit(real_mhz / 1000.0)
                
            except Exception:
                # 如果 PowerShell 失敗，回退到 psutil current
                try:
                    curr = psutil.cpu_freq().current
                    if curr > 0: self.clock_updated.emit(curr / 1000.0)
                except: pass
            
            time.sleep(1.5) # PowerShell 比較重，稍微放慢頻率

class GPUProcessWorker(QThread):
    gpu_data_ready = pyqtSignal(dict)
    def run(self):
        while True:
            gpu_map = {}
            try:
                startupinfo = subprocess.STARTUPINFO()
                startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
                startupinfo.wShowWindow = subprocess.SW_HIDE
                cmd = ['nvidia-smi', 'pmon', '-c', '1', '-s', 'u']
                output = subprocess.check_output(cmd, startupinfo=startupinfo, stderr=subprocess.DEVNULL, encoding='utf-8')
                for line in output.strip().split('\n'):
                    if line.startswith('#') or not line.strip(): continue
                    parts = line.split()
                    if len(parts) >= 6 and parts[2].isdigit():
                        sm = parts[5]
                        if sm != '-': gpu_map[int(parts[2])] = float(sm)
            except: pass
            self.gpu_data_ready.emit(gpu_map)
            time.sleep(2)

class DataWorker(QThread):
    data_updated = pyqtSignal(dict)

    def __init__(self):
        super().__init__()
        self.running = True
        self.logical_cores = psutil.cpu_count(logical=True)
        self.ip_address = self.get_local_ip() 

    def get_local_ip(self):
        try:
            s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            s.connect(("8.8.8.8", 80))
            ip = s.getsockname()[0]
            s.close()
            return ip
        except: return "127.0.0.1"

    def get_gpu_global(self):
        try:
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            startupinfo.wShowWindow = subprocess.SW_HIDE
            cmd = ['nvidia-smi', '--query-gpu=utilization.gpu,memory.used,temperature.gpu,name', '--format=csv,noheader,nounits']
            output = subprocess.check_output(cmd, startupinfo=startupinfo, stderr=subprocess.DEVNULL, encoding='utf-8')
            lines = output.strip().split('\n')
            if lines:
                parts = lines[0].split(',')
                if len(parts) >= 4:
                    return {
                        "load": float(parts[0]), "mem": float(parts[1]), 
                        "temp": float(parts[2]), "name": parts[3].strip()
                    }
        except: pass
        return {"load": 0, "mem": 0, "temp": 0, "name": "N/A"}

    def run(self):
        psutil.cpu_percent(interval=None)
        last_net = psutil.net_io_counters()
        last_disk = psutil.disk_io_counters()
        last_time = time.time()

        while self.running:
            try:
                cpu_total = psutil.cpu_percent(interval=None)
                cpu_cores = psutil.cpu_percent(interval=None, percpu=True)
                ram = psutil.virtual_memory()
                
                curr_net = psutil.net_io_counters()
                curr_disk = psutil.disk_io_counters()
                curr_time = time.time()
                dt = curr_time - last_time if (time.time() - last_time) > 0 else 1.0

                net_sent = (curr_net.bytes_sent - last_net.bytes_sent) / dt / 1024
                net_recv = (curr_net.bytes_recv - last_net.bytes_recv) / dt / 1024
                disk_spd = ((curr_disk.read_bytes - last_disk.read_bytes) + 
                            (curr_disk.write_bytes - last_disk.write_bytes)) / dt / 1024 / 1024

                last_net = curr_net; last_disk = curr_disk; last_time = curr_time
                gpu = self.get_gpu_global()

                procs = []
                for p in psutil.process_iter(['pid', 'name', 'memory_info', 'cpu_percent', 'username']):
                    try:
                        cpu_val = p.info['cpu_percent']
                        cpu_norm = (cpu_val / self.logical_cores) if cpu_val else 0.0
                        procs.append({
                            'pid': p.info['pid'], 'name': p.info['name'],
                            'mem': p.info['memory_info'].rss / 1024 / 1024,
                            'cpu': cpu_norm, 'user': p.info['username'] or "Sys"
                        })
                    except: pass
                
                self.data_updated.emit({
                    "cpu": {"total": cpu_total, "cores": cpu_cores},
                    "ram": {"percent": ram.percent, "used": ram.used, "total": ram.total},
                    "net": {"up": net_sent, "down": net_recv, "ip": self.ip_address},
                    "disk": {"spd": disk_spd},
                    "gpu": gpu,
                    "procs": procs
                })
                time.sleep(0.5) 
            except: time.sleep(1)

    def stop(self):
        self.running = False
        self.wait()

# ----------------- GUI Components -----------------

class RichInfoCard(QFrame):
    """【S-16 介面升級】支援顯示硬體型號 (Spec)"""
    def __init__(self, title, accent_color, parent=None):
        super().__init__(parent)
        self.setObjectName("RichCard")
        self.setStyleSheet(f"#RichCard {{ border-left: 4px solid {accent_color}; }}")
        
        self.setMinimumWidth(180) # 加寬一點
        self.setMinimumHeight(100) # 加高一點
        
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 8, 12, 8)
        layout.setSpacing(1)

        self.lbl_title = QLabel(title)
        self.lbl_title.setObjectName("RichTitle")
        
        self.lbl_value = QLabel("initializing...")
        self.lbl_value.setObjectName("RichValue")
        self.lbl_value.setStyleSheet(f"color: {accent_color};")
        
        # 新增：硬體規格型號
        self.lbl_spec = QLabel("")
        self.lbl_spec.setObjectName("RichSpec")
        self.lbl_spec.setWordWrap(True) # 允許換行
        
        self.lbl_detail = QLabel("...")
        self.lbl_detail.setObjectName("RichDetail")

        layout.addWidget(self.lbl_title)
        layout.addWidget(self.lbl_value)
        layout.addWidget(self.lbl_spec)
        layout.addWidget(self.lbl_detail)
        layout.addStretch()

    def update_data(self, main_val, detail_text, spec_text=None):
        self.lbl_value.setText(main_val)
        self.lbl_detail.setText(detail_text)
        if spec_text: self.lbl_spec.setText(spec_text)

class ModernMonitor(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("🚀 系統資源戰情室 (Ultimate Pro)")
        self.resize(1300, 900)
        
        self.logical_cores = psutil.cpu_count(logical=True)
        self.history_len = 100 
        
        self.ram_history = deque([0]*self.history_len, maxlen=self.history_len)
        self.net_up_history = deque([0]*self.history_len, maxlen=self.history_len)
        self.net_down_history = deque([0]*self.history_len, maxlen=self.history_len)
        self.cores_history = [deque([0]*self.history_len, maxlen=self.history_len) for _ in range(self.logical_cores)]
        
        self.gpu_proc_cache = {} 
        self.current_cpu_ghz = 0.0
        self.specs = {"cpu": "Detecting...", "disk": "Detecting..."}

        self.setup_ui()
        
        # 啟動 Workers
        self.worker = DataWorker()
        self.worker.data_updated.connect(self.update_ui)
        self.worker.start()

        self.gpu_worker = GPUProcessWorker()
        self.gpu_worker.gpu_data_ready.connect(self.update_gpu_cache)
        self.gpu_worker.start()

        self.clock_worker = CPUClockWorker()
        self.clock_worker.clock_updated.connect(self.update_cpu_clock)
        self.clock_worker.start()
        
        # 啟動一次性規格抓取
        self.spec_worker = HardwareInfoWorker()
        self.spec_worker.specs_ready.connect(self.update_specs)
        self.spec_worker.start()

    def setup_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(10)

        # 1. Top Dash
        dash_widget = QWidget()
        dash_layout = QHBoxLayout(dash_widget)
        dash_layout.setContentsMargins(0, 0, 0, 0)
        dash_layout.setSpacing(10)
        
        self.card_cpu = RichInfoCard("CPU", "#FF5252")
        self.card_ram = RichInfoCard("記憶體", "#69F0AE")
        self.card_gpu = RichInfoCard("GPU", "#E040FB")
        self.card_disk = RichInfoCard("硬碟", "#40C4FF")
        self.card_net = RichInfoCard("網路", "#FFAB40")

        dash_layout.addWidget(self.card_cpu, 1)
        dash_layout.addWidget(self.card_ram, 1)
        dash_layout.addWidget(self.card_gpu, 1)
        dash_layout.addWidget(self.card_disk, 1)
        dash_layout.addWidget(self.card_net, 1)
        
        layout.addWidget(dash_widget)

        # 2. Splitter
        splitter = QSplitter(Qt.Orientation.Vertical)
        layout.addWidget(splitter)

        # 3. Tabs
        self.tabs = QTabWidget()
        splitter.addWidget(self.tabs)
        self.setup_cpu_tab()
        self.setup_trend_tab()

        # 4. List
        self.tree = QTreeWidget()
        self.tree.setHeaderLabels(["PID", "名稱", "記憶體 (MB)", "CPU %", "GPU %", "使用者"])
        self.tree.setSortingEnabled(True)
        self.tree.setColumnWidth(0, 70)
        self.tree.setColumnWidth(1, 200)
        self.tree.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.tree.customContextMenuRequested.connect(self.open_menu)
        
        splitter.addWidget(self.tree)
        splitter.setSizes([450, 400]) 

    def setup_cpu_tab(self):
        self.glw_cpu = pg.GraphicsLayoutWidget()
        self.glw_cpu.setBackground('#1E1E1E')
        self.glw_cpu.ci.layout.setSpacing(5)
        self.core_curves = []
        self.core_fills = []
        self.core_labels = []
        
        cols = 6 
        for i in range(self.logical_cores):
            if i > 0 and i % cols == 0: self.glw_cpu.nextRow()
            p = self.glw_cpu.addPlot()
            p.setYRange(0, 100)
            p.hideAxis('bottom'); p.hideAxis('left')
            p.showGrid(y=True, alpha=0.3)
            p.setMouseEnabled(x=False, y=False)
            
            text_id = pg.TextItem(f"Core {i}", color="#888888", anchor=(0, 0))
            text_id.setFont(QFont("Segoe UI", 8))
            p.addItem(text_id); text_id.setPos(0, 98) 

            text_val = pg.TextItem("0%", color="#FF5252", anchor=(0.5, 0.5))
            text_val.setFont(QFont("Segoe UI", 16, QFont.Weight.Bold))
            p.addItem(text_val); text_val.setPos(self.history_len // 2, 50)
            self.core_labels.append(text_val)

            curve = p.plot(pen=pg.mkPen(color='#FF5252', width=1))
            curve_base = p.plot(pen=pg.mkPen(color=(0,0,0,0)))
            fill = pg.FillBetweenItem(curve, curve_base, brush=pg.mkBrush(255, 82, 82, 30))
            p.addItem(fill)
            self.core_curves.append(curve); self.core_fills.append((curve, curve_base, fill))

        self.tabs.addTab(self.glw_cpu, f"CPU 多核心 ({self.logical_cores} Threads)")

    def setup_trend_tab(self):
        trend_widget = QWidget()
        vbox = QVBoxLayout(trend_widget)
        vbox.setContentsMargins(5, 5, 5, 5)

        self.plot_ram = self.create_plot("RAM 記憶體歷史", "#69F0AE")
        self.curve_ram = self.plot_ram.plot(pen=pg.mkPen(color='#69F0AE', width=2), name="RAM")
        self.curve_ram_base = self.plot_ram.plot(pen=pg.mkPen(color=(0,0,0,0)))
        self.fill_ram = pg.FillBetweenItem(self.curve_ram, self.curve_ram_base, brush=pg.mkBrush(105, 240, 174, 30))
        self.plot_ram.addItem(self.fill_ram)
        vbox.addWidget(self.plot_ram)

        self.plot_net = self.create_plot("網路流量歷史 (KB/s)", "#FFAB40")
        self.plot_net.addLegend()
        self.curve_up = self.plot_net.plot(pen=pg.mkPen(color='#FFAB40', width=2), name="Upload")
        self.curve_up_base = self.plot_net.plot(pen=pg.mkPen(color=(0,0,0,0)))
        self.fill_up = pg.FillBetweenItem(self.curve_up, self.curve_up_base, brush=pg.mkBrush(255, 171, 64, 30))
        self.plot_net.addItem(self.fill_up)

        self.curve_down = self.plot_net.plot(pen=pg.mkPen(color='#40C4FF', width=2), name="Download")
        self.curve_down_base = self.plot_net.plot(pen=pg.mkPen(color=(0,0,0,0)))
        self.fill_down = pg.FillBetweenItem(self.curve_down, self.curve_down_base, brush=pg.mkBrush(64, 196, 255, 30))
        self.plot_net.addItem(self.fill_down)

        vbox.addWidget(self.plot_net)
        self.tabs.addTab(trend_widget, "系統趨勢 (RAM & Network)")

    def create_plot(self, title, accent_color):
        plot = pg.PlotWidget()
        plot.setBackground('#1E1E1E')
        plot.setTitle(title, color=accent_color, size="10pt")
        plot.showGrid(x=True, y=True, alpha=0.2)
        plot.setMouseEnabled(x=False, y=False)
        return plot

    def update_gpu_cache(self, data):
        self.gpu_proc_cache = data

    def update_cpu_clock(self, ghz):
        self.current_cpu_ghz = ghz

    def update_specs(self, specs):
        """接收硬體規格並存入"""
        self.specs = specs

    def update_ui(self, data):
        # 1. CPU
        clock_str = f"{self.current_cpu_ghz:.2f} GHz" if self.current_cpu_ghz > 0 else "Loading..."
        self.card_cpu.update_data(f"{data['cpu']['total']}%", clock_str, self.specs['cpu'])
        
        # 2. RAM
        mem_used_gb = data['ram']['used'] / (1024**3)
        mem_total_gb = data['ram']['total'] / (1024**3)
        self.card_ram.update_data(f"{data['ram']['percent']}%", f"{mem_used_gb:.1f} / {mem_total_gb:.1f} GB")
        
        # 3. GPU
        gpu_d = data['gpu']
        if gpu_d['name'] != "N/A":
            self.card_gpu.update_data(f"{gpu_d['load']}%", f"{gpu_d['temp']}°C", gpu_d['name'])
        else:
            self.card_gpu.update_data("N/A", "無顯卡")
            
        # 4. Disk
        self.card_disk.update_data(f"{data['disk']['spd']:.1f} MB/s", "Disk Activity", self.specs['disk'])
        
        # 5. Net
        net_str = f"↑ {data['net']['up']:.0f} KB/s    ↓ {data['net']['down']:.0f} KB/s"
        self.card_net.update_data(net_str, f"IPv4: {data['net']['ip']}")


        # Charts & List
        x_axis = list(range(self.history_len))
        y_zero = [0] * self.history_len

        if self.tabs.currentIndex() == 0:
            cores_data = data['cpu']['cores']
            for i, usage in enumerate(cores_data):
                if i < len(self.cores_history):
                    self.cores_history[i].append(usage)
                    if usage < 50: color = "#69F0AE"
                    elif usage < 80: color = "#FFAB40"
                    else: color = "#FF5252"
                    
                    curve = self.core_curves[i]
                    curve.setPen(pg.mkPen(color=color, width=1))
                    curve_base = self.core_fills[i][1]
                    y_data = list(self.cores_history[i])
                    curve.setData(x_axis, y_data)
                    curve_base.setData(x_axis, y_zero)
                    
                    fill = self.core_fills[i][2]
                    r, g, b, _ = QColor(color).getRgb()
                    fill.setBrush(pg.mkBrush(r, g, b, 50))
                    
                    label = self.core_labels[i]
                    label.setText(f"{usage:.0f}%")
                    label.setColor(color)

        self.ram_history.append(data['ram']['percent'])
        self.net_up_history.append(data['net']['up'])
        self.net_down_history.append(data['net']['down'])

        if self.tabs.currentIndex() == 1:
            self.curve_ram.setData(x_axis, list(self.ram_history))
            self.curve_ram_base.setData(x_axis, y_zero)
            self.curve_up.setData(x_axis, list(self.net_up_history))
            self.curve_up_base.setData(x_axis, y_zero)
            self.curve_down.setData(x_axis, list(self.net_down_history))
            self.curve_down_base.setData(x_axis, y_zero)

        self.update_process_list(data['procs'])

    def update_process_list(self, procs):
        root = self.tree.invisibleRootItem()
        existing_items = {}
        for i in range(root.childCount()):
            item = root.child(i)
            existing_items[item.text(0)] = item

        new_pids = set()
        for p in procs:
            pid = p['pid']; pid_str = str(pid); new_pids.add(pid_str)
            gpu_usage = self.gpu_proc_cache.get(pid, 0.0)
            
            if pid_str in existing_items:
                item = existing_items[pid_str]
                item.setText(2, f"{p['mem']:.1f}")
                item.setText(3, f"{p['cpu']:.1f}")
                item.setText(4, f"{gpu_usage:.1f}" if gpu_usage > 0 else "0.0")
            else:
                item = NumericSortItem([
                    str(pid), p['name'], f"{p['mem']:.1f}", f"{p['cpu']:.1f}", 
                    f"{gpu_usage:.1f}" if gpu_usage > 0 else "0.0", p['user']
                ])
                for c in [2, 3, 4]: item.setTextAlignment(c, Qt.AlignmentFlag.AlignRight)
                self.tree.addTopLevelItem(item)

        for pid_str, item in list(existing_items.items()):
            if pid_str not in new_pids: root.removeChild(item)

    def open_menu(self, position):
        indexes = self.tree.selectedItems()
        if not indexes: return
        menu = QMenu()
        menu.setStyleSheet("QMenu { background-color: #2C2C2C; color: white; border: 1px solid #555; }"
                           "QMenu::item:selected { background-color: #1565C0; }")
        kill_action = QAction("❌ 結束工作", self)
        kill_action.triggered.connect(lambda: self.kill_process(indexes[0]))
        menu.addAction(kill_action)
        menu.exec(self.tree.viewport().mapToGlobal(position))

    def kill_process(self, item):
        try:
            psutil.Process(int(item.text(0))).terminate()
            self.tree.invisibleRootItem().removeChild(item)
        except Exception as e:
            QMessageBox.critical(self, "錯誤", str(e))

    def closeEvent(self, event):
        self.worker.stop()
        self.gpu_worker.terminate()
        self.clock_worker.terminate()
        self.spec_worker.terminate()
        event.accept()

def run_gui(parent_root=None):
    app = QApplication.instance()
    if not app: app = QApplication(sys.argv)
    app.setStyleSheet(STYLESHEET)
    window = ModernMonitor()
    window.show()
    app.exec()

if __name__ == "__main__": run_gui()
