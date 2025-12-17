# 檔案路徑: modules/dev_tools/py_packer.py
# -*- coding: utf-8 -*-

import sys
import os
import subprocess
import threading
import json

# --- 安全匯入區 ---
HAS_PYQT = False
try:
    from PyQt6.QtWidgets import (
        QApplication, QWidget, QLabel, QPushButton, QFileDialog, 
        QVBoxLayout, QCheckBox, QTextEdit, QLineEdit, QHBoxLayout, 
        QListWidget, QMessageBox, QGroupBox, QFormLayout
    )
    from PyQt6.QtCore import pyqtSignal, QThread, Qt
    from PyQt6.QtGui import QFont
    HAS_PYQT = True
except ImportError:
    # 定義假物件防止 NameError
    class QThread: pass
    class QWidget: pass
    def pyqtSignal(*args): return None

# 設定檔
CONFIG_FILE = "packer_config.json"

# --- 只有當 PyQt 存在時，這些類別才有意義 ---
if HAS_PYQT:
    class PackerWorker(QThread):
        """[邏輯層] 背景打包工作者"""
        log_signal = pyqtSignal(str)
        finish_signal = pyqtSignal(bool)

        def __init__(self, cmd, is_installer=False, iss_path=None, iscc_path=None):
            super().__init__()
            self.cmd = cmd
            self.is_installer = is_installer
            self.iss_path = iss_path
            self.iscc_path = iscc_path
            self._is_killed = False
            self.process = None

        def run(self):
            try:
                self.log_signal.emit(f"執行指令: {' '.join(self.cmd)}\n")
                
                # 隱藏 Console 視窗 (Windows)
                creation_flags = subprocess.CREATE_NO_WINDOW if sys.platform == 'win32' else 0
                
                self.process = subprocess.Popen(
                    self.cmd, 
                    stdout=subprocess.PIPE, 
                    stderr=subprocess.STDOUT, 
                    text=True,
                    creationflags=creation_flags
                )

                for line in self.process.stdout:
                    if self._is_killed: break
                    self.log_signal.emit(line.strip())

                self.process.wait()
                
                if self._is_killed:
                    self.log_signal.emit("\n⚠️ 已取消。")
                    self.finish_signal.emit(False)
                    return

                if self.process.returncode != 0:
                    self.log_signal.emit("\n❌ 打包失敗。")
                    self.finish_signal.emit(False)
                    return

                self.log_signal.emit("\n✅ EXE 打包成功！")

                # Inno Setup 流程
                if self.is_installer and self.iss_path and self.iscc_path:
                    self.log_signal.emit("\n🚀 編譯安裝檔...")
                    iscc_cmd = [self.iscc_path, self.iss_path]
                    self.process = subprocess.Popen(iscc_cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, creationflags=creation_flags)
                    for line in self.process.stdout:
                        self.log_signal.emit(line.strip())
                    self.process.wait()
                    
                    if self.process.returncode == 0:
                        self.log_signal.emit("\n🎉 安裝檔完成！")
                        self.finish_signal.emit(True)
                    else:
                        self.log_signal.emit("\n❌ 安裝檔失敗。")
                        self.finish_signal.emit(False)
                else:
                    self.finish_signal.emit(True)

            except Exception as e:
                self.log_signal.emit(f"錯誤: {e}")
                self.finish_signal.emit(False)

        def kill(self):
            self._is_killed = True
            if self.process: self.process.kill()

    class PyPackerUI(QWidget):
        """[表現層] PyQt6 介面"""
        def __init__(self):
            super().__init__()
            self.setWindowTitle("PyPacker Pro - 企業打包工具")
            self.resize(800, 700)
            self.init_ui()
            self.load_config()

        def init_ui(self):
            layout = QVBoxLayout(self)
            
            # 1. 專案設定
            grp1 = QGroupBox("專案來源")
            form1 = QFormLayout()
            
            self.ent_py = QLineEdit()
            btn_py = QPushButton("瀏覽")
            btn_py.clicked.connect(self.sel_py)
            h1 = QHBoxLayout(); h1.addWidget(self.ent_py); h1.addWidget(btn_py)
            form1.addRow("Python 主檔:", h1)
            
            self.ent_out = QLineEdit()
            btn_out = QPushButton("瀏覽")
            btn_out.clicked.connect(self.sel_out)
            h2 = QHBoxLayout(); h2.addWidget(self.ent_out); h2.addWidget(btn_out)
            form1.addRow("輸出資料夾:", h2)
            
            self.ent_icon = QLineEdit()
            btn_ico = QPushButton("瀏覽")
            btn_ico.clicked.connect(self.sel_ico)
            h3 = QHBoxLayout(); h3.addWidget(self.ent_icon); h3.addWidget(btn_ico)
            form1.addRow("圖示 (.ico):", h3)
            
            grp1.setLayout(form1)
            layout.addWidget(grp1)
            
            # 2. 選項
            grp2 = QGroupBox("打包選項")
            v2 = QVBoxLayout()
            self.chk_one = QCheckBox("單一執行檔 (--onefile)"); self.chk_one.setChecked(True)
            self.chk_con = QCheckBox("隱藏終端機 (--noconsole)"); self.chk_con.setChecked(True)
            self.chk_inst = QCheckBox("產生安裝檔 (Inno Setup)")
            v2.addWidget(self.chk_one); v2.addWidget(self.chk_con); v2.addWidget(self.chk_inst)
            grp2.setLayout(v2)
            layout.addWidget(grp2)
            
            # 3. 按鈕
            self.btn_run = QPushButton("開始打包")
            self.btn_run.clicked.connect(self.start)
            layout.addWidget(self.btn_run)
            
            # 4. 日誌
            self.log = QTextEdit()
            self.log.setReadOnly(True)
            layout.addWidget(self.log)

        def sel_py(self):
            f, _ = QFileDialog.getOpenFileName(self, "PY", "", "*.py")
            if f: self.ent_py.setText(f)
        def sel_out(self):
            d = QFileDialog.getExistingDirectory(self, "Dir")
            if d: self.ent_out.setText(d)
        def sel_ico(self):
            f, _ = QFileDialog.getOpenFileName(self, "ICO", "", "*.ico")
            if f: self.ent_icon.setText(f)

        def load_config(self):
            if os.path.exists(CONFIG_FILE):
                try:
                    with open(CONFIG_FILE, "r") as f: d = json.load(f)
                    self.ent_py.setText(d.get("py", ""))
                    self.ent_out.setText(d.get("out", ""))
                except: pass

        def save_config(self):
            d = {"py": self.ent_py.text(), "out": self.ent_out.text()}
            try:
                with open(CONFIG_FILE, "w") as f: json.dump(d, f)
            except: pass

        def start(self):
            py = self.ent_py.text()
            out = self.ent_out.text()
            if not py or not out:
                QMessageBox.warning(self, "警告", "請選擇檔案與輸出路徑")
                return
            
            self.save_config()
            self.btn_run.setEnabled(False)
            self.log.clear()
            
            # 組合指令
            cmd = ["pyinstaller", "--distpath", out, "--workpath", os.path.join(out, "build"), "--clean", "-y"]
            if self.chk_one.isChecked(): cmd.append("--onefile")
            if self.chk_con.isChecked(): cmd.append("--noconsole")
            if self.ent_icon.text(): cmd.extend(["--icon", self.ent_icon.text()])
            cmd.append(py)
            
            # Inno Setup 偵測
            iscc = r"C:\Program Files (x86)\Inno Setup 6\ISCC.exe"
            if not os.path.exists(iscc): iscc = None
            
            iss_path = os.path.join(out, "setup.iss") if self.chk_inst.isChecked() else None
            if iss_path: self._make_iss(iss_path, py, out)

            self.worker = PackerWorker(cmd, self.chk_inst.isChecked(), iss_path, iscc)
            self.worker.log_signal.connect(self.log.append)
            self.worker.finish_signal.connect(lambda: self.btn_run.setEnabled(True))
            self.worker.start()

        def _make_iss(self, path, py, out):
            name = os.path.splitext(os.path.basename(py))[0]
            content = f"""
[Setup]
AppName={name}
AppVersion=1.0
DefaultDirName={{autopf}}\\{name}
OutputBaseFilename={name}_Setup
Compression=lzma2
SolidCompression=yes
OutputDir={out}
[Files]
Source: "{os.path.join(out, name+'.exe')}"; DestDir: "{{app}}"; Flags: ignoreversion
"""
            with open(path, "w") as f: f.write(content)

# --- 獨立執行入口 ---
def run_standalone():
    if not HAS_PYQT:
        # 如果沒有 PyQt，使用 Tkinter 彈窗提示，避免無反應
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk(); root.withdraw()
        messagebox.showerror("錯誤", "未安裝 PyQt6，無法啟動打包工具。\n請執行: pip install PyQt6")
        return

    app = QApplication(sys.argv)
    win = PyPackerUI()
    win.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    run_standalone()
