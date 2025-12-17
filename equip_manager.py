# 檔案位置：modules/engineering/equip_manager.py
# -*- coding: utf-8 -*-
# Equipment Management System v1.0
# 功能：設備/治具清單管理、校正日期追蹤、狀態警示
# 適用：驗證中心、工程部、技轉中心

import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import sqlite3
import datetime
import os

class EquipManagerApp(tk.Frame):
    def __init__(self, parent, is_standalone=False):
        super().__init__(parent)
        self.pack(fill=tk.BOTH, expand=True)
        self.is_standalone = is_standalone
        
        if self.is_standalone:
            self.master.title("工程部 - 設備與治具管理系統")
            self.master.geometry("1000x600")

        # 資料庫路徑
        if not os.path.exists("data"): os.makedirs("data")
        self.db_path = "data/equipment.db"
        self.init_db()
        
        self.create_ui()
        self.load_data()

    def init_db(self):
        conn = sqlite3.connect(self.db_path)
        c = conn.cursor()
        c.execute('''CREATE TABLE IF NOT EXISTS equipment
                     (id INTEGER PRIMARY KEY AUTOINCREMENT,
                      eq_id TEXT, name TEXT, type TEXT, 
                      cal_date TEXT, next_cal_date TEXT, 
                      owner TEXT, status TEXT)''')
        conn.commit()
        conn.close()

    def create_ui(self):
        # 頂部工具列
        toolbar = tk.Frame(self, bg="#ECF0F1", pady=5)
        toolbar.pack(fill=tk.X)
        
        tk.Button(toolbar, text="➕ 新增設備", bg="#27AE60", fg="white", command=self.add_equip).pack(side=tk.LEFT, padx=10)
        tk.Button(toolbar, text="✏️ 編輯/校正", bg="#F39C12", fg="white", command=self.edit_equip).pack(side=tk.LEFT, padx=5)
        tk.Button(toolbar, text="❌ 刪除", bg="#C0392B", fg="white", command=self.delete_equip).pack(side=tk.LEFT, padx=5)
        
        # 搜尋
        tk.Label(toolbar, text="搜尋:", bg="#ECF0F1").pack(side=tk.LEFT, padx=(20, 5))
        self.search_var = tk.StringVar()
        self.search_var.trace("w", self.load_data)
        tk.Entry(toolbar, textvariable=self.search_var).pack(side=tk.LEFT)

        # 列表
        cols = ("ID", "設備編號", "名稱", "類型", "上次校正", "下次校正", "保管人", "狀態")
        self.tree = ttk.Treeview(self, columns=cols, show='headings')
        
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=100)
        
        # 狀態顏色標籤
        self.tree.tag_configure('expired', foreground='red')
        self.tree.tag_configure('warning', foreground='#D35400')
        self.tree.tag_configure('normal', foreground='green')
        
        sb = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

    def load_data(self, *args):
        for row in self.tree.get_children(): self.tree.delete(row)
        keyword = self.search_var.get()
        
        conn = sqlite3.connect(self.db_path)
        c = conn.cursor()
        
        if keyword:
            c.execute("SELECT * FROM equipment WHERE name LIKE ? OR eq_id LIKE ?", (f'%{keyword}%', f'%{keyword}%'))
        else:
            c.execute("SELECT * FROM equipment ORDER BY next_cal_date")
            
        today = datetime.date.today()
        for r in c.fetchall():
            # r = (id, code, name, type, last, next, owner, status)
            next_date_str = r[5]
            status_tag = 'normal'
            status_text = '正常'
            
            try:
                nd = datetime.datetime.strptime(next_date_str, "%Y-%m-%d").date()
                days_left = (nd - today).days
                if days_left < 0:
                    status_tag = 'expired'
                    status_text = f'過期 {abs(days_left)} 天'
                elif days_left < 30:
                    status_tag = 'warning'
                    status_text = f'剩 {days_left} 天'
            except: pass
            
            values = list(r)
            values[7] = status_text # 替換狀態文字
            self.tree.insert("", "end", values=values, tags=(status_tag,))
            
        conn.close()

    def add_equip(self):
        # 簡化版輸入 (實務上建議用 Toplevel 彈窗)
        id_code = simpledialog.askstring("新增", "設備編號:")
        if not id_code: return
        name = simpledialog.askstring("新增", "設備名稱:")
        
        # 自動計算日期
        today = datetime.date.today().strftime("%Y-%m-%d")
        next_year = (datetime.date.today() + datetime.timedelta(days=365)).strftime("%Y-%m-%d")
        
        conn = sqlite3.connect(self.db_path)
        c = conn.cursor()
        c.execute("INSERT INTO equipment (eq_id, name, type, cal_date, next_cal_date, owner, status) VALUES (?,?,?,?,?,?,?)",
                  (id_code, name, "一般儀器", today, next_year, "工程部", "正常"))
        conn.commit()
        conn.close()
        self.load_data()

    def delete_equip(self):
        sel = self.tree.selection()
        if not sel: return
        if messagebox.askyesno("確認", "刪除此設備？"):
            rid = self.tree.item(sel[0])['values'][0]
            conn = sqlite3.connect(self.db_path)
            conn.execute("DELETE FROM equipment WHERE id=?", (rid,))
            conn.commit()
            conn.close()
            self.load_data()

    def edit_equip(self):
        sel = self.tree.selection()
        if not sel: return
        rid = self.tree.item(sel[0])['values'][0]
        
        # 模擬校正更新
        if messagebox.askyesno("校正", "是否更新校正日期為今天？"):
            today = datetime.date.today().strftime("%Y-%m-%d")
            next_year = (datetime.date.today() + datetime.timedelta(days=365)).strftime("%Y-%m-%d")
            conn = sqlite3.connect(self.db_path)
            conn.execute("UPDATE equipment SET cal_date=?, next_cal_date=? WHERE id=?", (today, next_year, rid))
            conn.commit()
            conn.close()
            self.load_data()

def run_gui(parent_root=None):
    if parent_root:
        app = EquipManagerApp(parent_root)
    else:
        root = tk.Tk()
        app = EquipManagerApp(root, is_standalone=True)
        root.mainloop()

if __name__ == "__main__":
    run_gui()
