# 檔案位置：modules/sys_tools/launcher.py
# -*- coding: utf-8 -*-
# App Launcher Module
# 功能：協助主程式啟動外部應用程式 (Excel, Chrome, LINE 等)

import os
import shutil
import subprocess
import tkinter.messagebox as messagebox
import sys

class AppLauncher:
    def __init__(self):
        """初始化啟動器"""
        # 定義常用軟體的系統指令名稱
        # Windows 通常可以直接用這些名稱啟動
        self.app_map = {
            "小算盤": "calc.exe",
            "記事本": "notepad.exe",
            "Chrome": "chrome.exe",
            "LINE": "Line.exe",
            "Word": "winword.exe",
            "Excel": "excel.exe",
            "PowerPoint": "powerpnt.exe"
        }

    def run_app(self, app_name):
        """執行應用程式"""
        cmd = self.app_map.get(app_name, app_name)
        
        try:
            # 1. 嘗試直接使用 os.startfile (Windows 最穩定的方法)
            if sys.platform == "win32":
                # 針對部分可能需要完整路徑的程式 (如 LINE/Chrome)，先嘗試直接呼叫
                # 如果系統 PATH 有設定，這樣就能跑
                try:
                    os.startfile(cmd)
                except FileNotFoundError:
                    # 如果找不到，嘗試搜尋常見安裝路徑 (進階救援)
                    if not self.try_find_and_run(app_name):
                        raise FileNotFoundError
            else:
                # Mac/Linux (備用)
                subprocess.Popen([cmd])
                
        except Exception as e:
            messagebox.showerror("啟動失敗", f"無法啟動 {app_name}。\n\n可能原因：\n1. 您未安裝此軟體\n2. 軟體未加入系統環境變數\n\n錯誤訊息：{e}")

    def try_find_and_run(self, app_name):
        """嘗試在常見的 Program Files 路徑搜尋"""
        common_paths = [
            r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
            r"C:\Users\%USERNAME%\AppData\Local\LINE\bin\Line.exe",
            os.path.expandvars(r"%LOCALAPPDATA%\LINE\bin\Line.exe")
        ]
        
        target_exe = self.app_map.get(app_name)
        
        # 簡單搜尋邏輯
        for path in common_paths:
            # 如果路徑結尾符合我們要找的 exe
            if path.lower().endswith(target_exe.lower()):
                if os.path.exists(path):
                    os.startfile(path)
                    return True
        return False

# 建立全域實體，讓 main.py 可以直接 import launcher
launcher = AppLauncher()
