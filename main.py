# 檔案位置：main.py
# -*- coding: utf-8 -*-
# Enterprise System Main Console v4.4 (Fix Path)
# 修正：將 license_gen 指向 modules/admin 資料夾

import tkinter as tk
from tkinter import ttk, messagebox
import sys
import os

# --- 核心模組 ---
from core.license_auth import auth_system
from modules.sys_tools.tray import setup_tray
from modules.sys_tools.launcher import launcher 

class EnterpriseSystem(tk.Tk):
    def __init__(self):
        super().__init__()
        
        # 1. 基礎視窗設定
        self.title("企業全功能整合系統 v4.4 (Enterprise Resource Dashboard)")
        self.geometry("1450x900")
        if os.path.exists("assets/logo.ico"):
            self.iconbitmap("assets/logo.ico")
        
        # 2. 授權驗證
        #if not self.check_license_on_startup():
            self.destroy()
            return

        # 3. 系統匣初始化
        self.tray = setup_tray(self, "企業全功能整合系統")
        self.protocol("WM_DELETE_WINDOW", self.on_close_click)

        # 4. 建構主介面
        self.setup_layout()
        
        # 5. 預設顯示歡迎頁面
        self.show_home()

    def check_license_on_startup(self):
        valid, msg = auth_system.verify_license()
        if not valid:
            messagebox.showerror("❌ 授權驗證失敗", f"系統無法啟動：\n{msg}")
            return False
        return True

    def on_close_click(self):
        self.tray.minimize_to_tray()

    # ==========================================================================
    # UI 佈局 (Layout)
    # ==========================================================================
    def setup_layout(self):
        self.paned = tk.PanedWindow(self, orient=tk.HORIZONTAL, sashwidth=2)
        self.paned.pack(fill=tk.BOTH, expand=True)

        # --- 左側：導航側邊欄 ---
        self.sidebar = tk.Frame(self.paned, bg="#2C3E50", width=260)
        self.sidebar.pack_propagate(False)
        self.paned.add(self.sidebar)
        
        # 1. Logo
        lbl_logo = tk.Label(self.sidebar, text="🏢 EMS 企業戰情室", font=("微軟正黑體", 16, "bold"), 
                            bg="#2C3E50", fg="#ECF0F1", pady=20)
        lbl_logo.pack(side=tk.TOP, fill=tk.X)

        # 2. 底部常用工具
        self.create_app_launcher()

        # 3. 摺疊選單容器
        self.menu_canvas_frame = tk.Frame(self.sidebar, bg="#2C3E50")
        self.menu_canvas_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        
        self.create_accordion_menu(self.menu_canvas_frame)

        # --- 右側：內容顯示區 ---
        self.content_frame = tk.Frame(self.paned, bg="#ECF0F1")
        self.paned.add(self.content_frame)

    def create_accordion_menu(self, parent_frame):
        """建立可摺疊的分類選單"""
        canvas = tk.Canvas(parent_frame, bg="#2C3E50", highlightthickness=0)
        scrollbar = ttk.Scrollbar(parent_frame, orient="vertical", command=canvas.yview)
        self.menu_content = tk.Frame(canvas, bg="#2C3E50")
        
        self.menu_content.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.menu_content, anchor="nw", width=240)
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # --- 定義選單結構 ---
        menu_structure = {
            "🏠 戰情總覽": [
                ("首頁儀表板", self.show_home)
            ],
            "🏭 製造與工程": [
                ("OEE 生產效率看板", lambda: self.load_module("production", "production_oee")),
                ("設備與治具管理", lambda: self.load_module("engineering", "equip_manager")),
                ("廠區工安巡檢", lambda: self.load_module("safety", "safety_patrol"))
            ],
            "✅ 品質管理": [
                ("IQC 進料檢驗", lambda: self.load_module("qms", "iqc")),
                ("SPC 統計製程管制", lambda: self.load_module("qms", "spc")),
                ("WBGT 環境監測", lambda: self.load_module("qms", "wbgt"))
            ],
            "📂 辦公自動化": [
                ("Excel 自動填寫神器", lambda: self.load_module("office", "excel_autofill"))
            ],
            "⚙️ 系統核心": [
                ("資源監控戰情室", lambda: self.launch_popup("sys_tools", "monitor")),
                ("系統深度清理", lambda: self.launch_popup("sys_tools", "winclean")),
                # ------------------------------------------------------------
                # 【修正點】這裡改成 "admin", "license_gen"
                # ------------------------------------------------------------
                ("授權後台管理", lambda: self.launch_popup("admin", "license_gen")),
                ("匯出硬體特徵碼", lambda: self.launch_popup("sys_tools", "client_id"))
            ]
        }

        self.header_style = {"bg": "#34495E", "fg": "#ECF0F1", "font": ("微軟正黑體", 12, "bold"), 
                             "anchor": "w", "padx": 10, "pady": 5, "bd": 0, 
                             "activebackground": "#4e6a85", "activeforeground": "white", "cursor": "hand2"}
        self.item_style = {"bg": "#2C3E50", "fg": "#BDC3C7", "font": ("微軟正黑體", 10), 
                           "anchor": "w", "padx": 30, "pady": 2, "bd": 0, 
                           "activebackground": "#2C3E50", "activeforeground": "white", "cursor": "hand2"}

        for category, items in menu_structure.items():
            self.create_menu_section(self.menu_content, category, items)

    def create_menu_section(self, parent, title, items):
        section_frame = tk.Frame(parent, bg="#2C3E50")
        section_frame.pack(fill=tk.X, pady=1)

        content_frame = tk.Frame(section_frame, bg="#2C3E50")
        content_frame.is_expanded = True 

        def toggle(frame=content_frame, btn=None, t=title):
            if frame.is_expanded:
                frame.pack_forget()
                btn.config(text=f"▶ {t}")
                frame.is_expanded = False
            else:
                frame.pack(fill=tk.X)
                btn.config(text=f"▼ {t}")
                frame.is_expanded = True

        btn_header = tk.Button(section_frame, text=f"▼ {title}", 
                               command=lambda: toggle(content_frame, btn_header, title), 
                               **self.header_style)
        btn_header.pack(fill=tk.X)

        for name, cmd in items:
            btn = tk.Button(content_frame, text=name, command=cmd, **self.item_style)
            btn.pack(fill=tk.X)
            def on_enter(e, b=btn): b.config(bg="#34495E", fg="white")
            def on_leave(e, b=btn): b.config(bg="#2C3E50", fg="#BDC3C7")
            btn.bind("<Enter>", on_enter)
            btn.bind("<Leave>", on_leave)

        content_frame.pack(fill=tk.X)

    def create_app_launcher(self):
        launcher_container = tk.Frame(self.sidebar, bg="#2C3E50")
        launcher_container.pack(side=tk.BOTTOM, fill=tk.X, pady=10)
        spacer = tk.Frame(launcher_container, bg="#2C3E50", height=2)
        spacer.pack(fill=tk.X)
        
        tk.Label(launcher_container, text="常用工具", bg="#2C3E50", fg="#BDC3C7", font=("Arial", 9)).pack(anchor="w", padx=10, pady=(0, 5))

        apps = [("LINE", "#27ae60"), ("Chrome", "#e74c3c"), ("Word", "#2980b9"), 
                ("Excel", "#217346"), ("小算盤", "#7f8c8d"), ("記事本", "#f39c12")]

        grid_frame = tk.Frame(launcher_container, bg="#2C3E50")
        grid_frame.pack(fill=tk.X, padx=5)
        grid_frame.columnconfigure(0, weight=1)
        grid_frame.columnconfigure(1, weight=1)

        for i, (name, color) in enumerate(apps):
            btn = tk.Button(grid_frame, text=name, bg=color, fg="white", font=("Arial", 8, "bold"),
                            bd=0, command=lambda n=name: launcher.run_app(n))
            btn.grid(row=i//2, column=i%2, sticky="ew", padx=2, pady=2, ipady=3)

    def clear_content(self):
        for widget in self.content_frame.winfo_children():
            widget.destroy()

    def show_home(self):
        self.clear_content()
        home = tk.Frame(self.content_frame, bg="white")
        home.pack(fill=tk.BOTH, expand=True)
        tk.Label(home, text="歡迎使用企業全功能整合系統", font=("微軟正黑體", 32, "bold"), fg="#2C3E50", bg="white").pack(pady=(150, 20))
        tk.Label(home, text="請從左側選單選擇功能模組", font=("微軟正黑體", 16), fg="gray", bg="white").pack()
        info_frame = tk.Frame(home, bg="#ECF0F1", bd=1, relief="solid", padx=20, pady=20)
        info_frame.pack(pady=50)
        valid, msg = auth_system.verify_license()
        status_color = "green" if valid else "red"
        tk.Label(info_frame, text=msg, font=("Consolas", 12), fg=status_color, bg="#ECF0F1").pack()

    def load_module(self, package, module_name):
        self.clear_content()
        try:
            mod = __import__(f"modules.{package}.{module_name}", fromlist=['run_gui'])
            if hasattr(mod, 'run_gui'):
                mod.run_gui(self.content_frame)
            else:
                messagebox.showerror("錯誤", f"模組 {module_name} 缺少 run_gui()")
        except Exception as e:
            messagebox.showerror("載入失敗", f"無法載入 {module_name}：\n{e}")

    def launch_popup(self, package, module_name):
        try:
            mod = __import__(f"modules.{package}.{module_name}", fromlist=['run_gui'])
            if hasattr(mod, 'run_gui'):
                mod.run_gui(self)
            else:
                messagebox.showerror("錯誤", f"模組 {module_name} 缺少 run_gui()")
        except Exception as e:
            messagebox.showerror("啟動失敗", f"無法啟動 {module_name}：\n{e}")

if __name__ == "__main__":
    app = EnterpriseSystem()
    app.mainloop()
