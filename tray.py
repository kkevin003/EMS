# 檔案位置：modules/sys_tools/tray.py
# -*- coding: utf-8 -*-
# System Tray Module
# 功能：將程式縮小到系統匣，並支援右鍵選單

import pystray
from PIL import Image, ImageDraw
import threading
import tkinter as tk
import os

class SystemTrayIcon:
    def __init__(self, root, app_name="企業全功能系統"):
        self.root = root
        self.app_name = app_name
        self.icon = None
        self.is_running = False

    def create_image(self, width=64, height=64, color1="blue", color2="white"):
        """
        自動產生一個簡單的圖示 (若無圖片檔時使用)
        """
        image = Image.new('RGB', (width, height), color1)
        dc = ImageDraw.Draw(image)
        dc.rectangle(
            (width // 2, 0, width, height // 2),
            fill=color2)
        dc.rectangle(
            (0, height // 2, width // 2, height),
            fill=color2)
        return image

    def on_quit(self, icon, item):
        """點擊退出時"""
        self.is_running = False
        icon.stop()
        
        # 這裡需要透過 after 讓主執行緒去銷毀視窗，避免執行緒衝突
        self.root.after(0, self.root.destroy)

    def on_show(self, icon, item):
        """點擊顯示時"""
        self.show_window()

    def show_window(self):
        """還原視窗"""
        self.root.after(0, self.root.deiconify)

    def minimize_to_tray(self):
        """最小化到系統匣"""
        self.root.withdraw() # 隱藏主視窗
        
        # 如果托盤還沒啟動，就啟動它
        if not self.is_running:
            self.run_tray_thread()

    def run_tray_thread(self):
        """在背景執行緒啟動托盤，避免卡死 GUI"""
        # 嘗試讀取 logo.ico，如果沒有就自動畫一個
        icon_path = "assets/logo.ico" # 假設您有圖示
        if os.path.exists(icon_path):
            image = Image.open(icon_path)
        else:
            image = self.create_image()

        # 定義右鍵選單
        menu = (
            pystray.MenuItem('顯示主視窗', self.on_show, default=True),
            pystray.MenuItem('離開程式', self.on_quit)
        )

        self.icon = pystray.Icon("name", image, self.app_name, menu)
        self.is_running = True
        
        # 啟動執行緒
        threading.Thread(target=self.icon.run, daemon=True).start()

# 方便外部呼叫的介面
def setup_tray(root, app_name):
    return SystemTrayIcon(root, app_name)
