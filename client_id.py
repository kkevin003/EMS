# 檔案位置：modules/sys_tools/client_id.py
# -*- coding: utf-8 -*-
# Client ID Generator v3.1 (Path Fix)
# 功能：協助使用者匯出硬體特徵碼 (Machine ID)
# 修正：解決 ModuleNotFoundError，自動定位專案根目錄

import tkinter as tk
from tkinter import messagebox, filedialog
import os
import sys

# ==========================================
# 🔧 路徑修正區塊 (Fix Path Issue)
# ==========================================
# 1. 取得目前檔案 (client_id.py) 的所在目錄 (.../modules/sys_tools)
current_dir = os.path.dirname(os.path.abspath(__file__))

# 2. 往上找兩層，定位到專案根目錄 (.../Enterprise_System)
#    (dirname 第一次 -> modules, 第二次 -> Enterprise_System)
project_root = os.path.dirname(os.path.dirname(os.path.dirname(current_dir)))
# 修正：上面多了一層 dirname，正確結構應為：
# Enterprise_System (Root)
#  L modules
#     L sys_tools
#        L client_id.py
# 所以 sys_tools -> modules -> Enterprise_System (需兩次 dirname)

# 重新修正路徑邏輯：
current_dir = os.path.dirname(os.path.abspath(__file__)) # .../sys_tools
modules_dir = os.path.dirname(current_dir)             # .../modules
root_dir = os.path.dirname(modules_dir)                # .../Enterprise_System

# 3. 將根目錄加入 Python 搜尋路徑
if root_dir not in sys.path:
    sys.path.insert(0, root_dir)

# ==========================================

# 現在可以正常 import core 了
try:
    from core.license_auth import auth_system 
except ImportError as e:
    # 萬一還是失敗，顯示更清楚的錯誤
    import tkinter.messagebox as mb
    mb.showerror("啟動錯誤", f"無法載入核心模組：\n{e}\n\n請確保您是在專案資料夾結構內執行此程式。")
    sys.exit(1)

class ClientIDApp:
    def __init__(self, parent_root=None):
        if parent_root:
            self.root = tk.Toplevel(parent_root)
        else:
            self.root = tk.Tk()
            
        self.root.title("授權申請助手 (Client ID Generator)")
        self.root.geometry("500x350")
        self.root.resizable(False, False)
        
        # 獲取新版硬體 ID
        self.hw_id = auth_system.get_hardware_id()
        
        self.setup_ui()

    def setup_ui(self):
        # 標題區
        header = tk.Label(self.root, text="軟體授權申請助手", font=("微軟正黑體", 16, "bold"), fg="#2980b9")
        header.pack(pady=20)
        
        # 說明文字
        desc = tk.Label(self.root, text="請將下方的「硬體特徵碼」複製並傳送給管理員，\n或是直接點擊「匯出申請檔」生成文字檔。", font=("微軟正黑體", 10))
        desc.pack(pady=5)
        
        # ID 顯示區 (唯讀)
        id_frame = tk.LabelFrame(self.root, text="您的硬體特徵碼 (Machine ID)", font=("Arial", 10, "bold"), padx=10, pady=10)
        id_frame.pack(fill="x", padx=20, pady=10)
        
        self.entry_id = tk.Entry(id_frame, font=("Consolas", 11), fg="#e74c3c", justify="center")
        self.entry_id.pack(fill="x")
        self.entry_id.insert(0, self.hw_id)
        self.entry_id.config(state="readonly") # 禁止手動修改
        
        # 按鈕區
        btn_frame = tk.Frame(self.root)
        btn_frame.pack(pady=20)
        
        btn_copy = tk.Button(btn_frame, text="複製到剪貼簿", command=self.copy_to_clipboard, width=15, height=2, bg="#ecf0f1")
        btn_copy.pack(side="left", padx=10)
        
        btn_export = tk.Button(btn_frame, text="📂 匯出申請檔", command=self.export_file, width=15, height=2, bg="#27ae60", fg="white", font=("微軟正黑體", 10, "bold"))
        btn_export.pack(side="left", padx=10)

    def copy_to_clipboard(self):
        self.root.clipboard_clear()
        self.root.clipboard_append(self.hw_id)
        self.root.update()
        messagebox.showinfo("成功", "硬體特徵碼已複製到剪貼簿！")

    def export_file(self):
        default_name = f"license_request_{os.getlogin()}.txt"
        file_path = filedialog.asksaveasfilename(
            initialfile=default_name,
            defaultextension=".txt",
            filetypes=[("Text Files", "*.txt")]
        )
        
        if file_path:
            try:
                with open(file_path, "w", encoding="utf-8") as f:
                    f.write("=== 企業全功能整合系統 - 授權申請單 ===\n")
                    f.write(f"申請日期: {import_datetime().now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                    f.write(f"使用者: {os.getlogin()}\n")
                    f.write(f"硬體特徵碼:\n{self.hw_id}\n")
                    f.write("=======================================\n")
                messagebox.showinfo("成功", f"申請檔已儲存於：\n{file_path}")
            except Exception as e:
                messagebox.showerror("錯誤", f"儲存失敗：{e}")

# 輔助 import
def import_datetime():
    from datetime import datetime
    return datetime

def run_gui(parent_root=None):
    app = ClientIDApp(parent_root)
    if not parent_root:
        app.root.mainloop()

if __name__ == "__main__":
    run_gui()
