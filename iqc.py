# 檔案位置：modules/qms/iqc.py
# -*- coding: utf-8 -*-
# IQC System v4.1 (Fix PanedWindow Weight Error)
# 特色：SQLite 資料庫管理、AQL 邏輯判斷、Excel 報表輸出 (含圖片)
# 修正：將 tk.PanedWindow 改為 ttk.PanedWindow 以支援 weight 參數

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import sqlite3
import datetime
import os
import pandas as pd
from PIL import Image, ImageTk

class IQCApp(tk.Frame):
    def __init__(self, parent, is_standalone=False):
        super().__init__(parent)
        self.pack(fill=tk.BOTH, expand=True)
        self.is_standalone = is_standalone
        
        if self.is_standalone:
            self.master.title("IQC 數位檢驗工作站 (Real DB)")
            self.master.geometry("1100x750")

        # 資料庫初始化
        self.db_path = "data/iqc.db"
        self.init_db()

        # 變數
        self.var_date = tk.StringVar(value=datetime.date.today().strftime("%Y-%m-%d"))
        self.var_lot = tk.StringVar()
        self.var_part = tk.StringVar()
        self.var_qty = tk.IntVar(value=0)
        self.var_sample = tk.IntVar(value=0)
        self.var_ng = tk.IntVar(value=0)
        self.var_result = tk.StringVar(value="待判定")
        self.img_path = "" 

        self.create_ui()
        self.load_history()

    def init_db(self):
        if not os.path.exists("data"): os.makedirs("data")
        conn = sqlite3.connect(self.db_path)
        c = conn.cursor()
        c.execute('''CREATE TABLE IF NOT EXISTS inspections
                     (id INTEGER PRIMARY KEY AUTOINCREMENT,
                      date TEXT, lot_no TEXT, part_no TEXT,
                      qty INTEGER, sample INTEGER, ng INTEGER,
                      result TEXT, img_path TEXT)''')
        conn.commit()
        conn.close()

    def create_ui(self):
        # 主分割 (【修正點】改用 ttk.PanedWindow 才能支援 weight)
        paned = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        left_frame = ttk.LabelFrame(paned, text="檢驗輸入", padding=10)
        right_frame = ttk.LabelFrame(paned, text="歷史紀錄與匯出", padding=10)
        
        # 這裡的 weight 現在可以正常運作了
        paned.add(left_frame, weight=2)
        paned.add(right_frame, weight=3)

        # --- 左側：輸入表單 ---
        grid_opts = {'sticky': 'w', 'pady': 5}
        
        tk.Label(left_frame, text="檢驗日期:").grid(row=0, column=0, **grid_opts)
        tk.Entry(left_frame, textvariable=self.var_date).grid(row=0, column=1, sticky='ew')
        
        tk.Label(left_frame, text="批號 (Lot):").grid(row=1, column=0, **grid_opts)
        tk.Entry(left_frame, textvariable=self.var_lot).grid(row=1, column=1, sticky='ew')
        
        tk.Label(left_frame, text="料號 (P/N):").grid(row=2, column=0, **grid_opts)
        tk.Entry(left_frame, textvariable=self.var_part).grid(row=2, column=1, sticky='ew')
        
        tk.Label(left_frame, text="進貨數:").grid(row=3, column=0, **grid_opts)
        tk.Entry(left_frame, textvariable=self.var_qty).grid(row=3, column=1, sticky='ew')
        
        tk.Label(left_frame, text="抽樣數:").grid(row=4, column=0, **grid_opts)
        e_sample = tk.Entry(left_frame, textvariable=self.var_sample)
        e_sample.grid(row=4, column=1, sticky='ew')
        e_sample.bind("<KeyRelease>", self.judge_result)
        
        tk.Label(left_frame, text="NG 數:").grid(row=5, column=0, **grid_opts)
        e_ng = tk.Entry(left_frame, textvariable=self.var_ng, fg="red")
        e_ng.grid(row=5, column=1, sticky='ew')
        e_ng.bind("<KeyRelease>", self.judge_result)
        
        # 判定結果
        self.lbl_res = tk.Label(left_frame, textvariable=self.var_result, font=("Arial", 16, "bold"), bg="#EEE", width=10)
        self.lbl_res.grid(row=6, column=0, columnspan=2, pady=15)
        
        # 照片
        tk.Button(left_frame, text="📷 上傳照片", command=self.upload_photo).grid(row=7, column=0, sticky='ew')
        self.lbl_img_preview = tk.Label(left_frame, text="[無照片]", bg="gray", height=10)
        self.lbl_img_preview.grid(row=7, column=1, sticky='nsew', padx=5)
        
        # 按鈕
        btn_frame = tk.Frame(left_frame)
        btn_frame.grid(row=8, column=0, columnspan=2, pady=20)
        tk.Button(btn_frame, text="💾 寫入資料庫", bg="#27AE60", fg="white", font=("Arial", 12), command=self.save_db).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="🧹 清除", command=self.clear_form).pack(side=tk.LEFT)

        # --- 右側：歷史與匯出 ---
        cols = ("ID", "日期", "料號", "NG", "結果")
        self.tree = ttk.Treeview(right_frame, columns=cols, show='headings', selectmode='browse')
        for c in cols: 
            self.tree.heading(c, text=c)
            width = 40 if c == "ID" else 80
            self.tree.column(c, width=width)
            
        sb = ttk.Scrollbar(right_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 匯出按鈕
        btn_export = tk.Button(right_frame, text="📤 匯出選取項目為 Excel 報告", bg="#2980B9", fg="white", command=self.export_excel)
        btn_export.pack(side=tk.BOTTOM, fill=tk.X, pady=5)

    def judge_result(self, event=None):
        try:
            ng = self.var_ng.get()
            sample = self.var_sample.get()
            # 簡易 AQL 判定
            if ng == 0:
                self.var_result.set("PASS")
                self.lbl_res.config(fg="green", bg="#D5F5E3")
            else:
                self.var_result.set("FAIL")
                self.lbl_res.config(fg="white", bg="#C0392B")
        except: pass

    def upload_photo(self):
        path = filedialog.askopenfilename(filetypes=[("Images", "*.jpg *.png *.jpeg")])
        if path:
            self.img_path = path
            img = Image.open(path)
            img.thumbnail((150, 100))
            photo = ImageTk.PhotoImage(img)
            self.lbl_img_preview.config(image=photo, text="")
            self.lbl_img_preview.image = photo

    def save_db(self):
        try:
            conn = sqlite3.connect(self.db_path)
            c = conn.cursor()
            c.execute("INSERT INTO inspections (date, lot_no, part_no, qty, sample, ng, result, img_path) VALUES (?,?,?,?,?,?,?,?)",
                      (self.var_date.get(), self.var_lot.get(), self.var_part.get(), 
                       self.var_qty.get(), self.var_sample.get(), self.var_ng.get(), 
                       self.var_result.get(), self.img_path))
            conn.commit()
            conn.close()
            messagebox.showinfo("成功", "資料已存入 SQLite 資料庫")
            self.load_history()
            self.clear_form()
        except Exception as e:
            messagebox.showerror("錯誤", str(e))

    def load_history(self):
        for row in self.tree.get_children(): self.tree.delete(row)
        conn = sqlite3.connect(self.db_path)
        c = conn.cursor()
        c.execute("SELECT id, date, part_no, ng, result FROM inspections ORDER BY id DESC")
        for r in c.fetchall():
            self.tree.insert("", "end", values=r)
        conn.close()

    def export_excel(self):
        sel = self.tree.selection()
        if not sel: return messagebox.showwarning("警告", "請先選擇一筆紀錄")
        
        # 獲取完整資料
        iid = self.tree.item(sel[0])['values'][0]
        conn = sqlite3.connect(self.db_path)
        c = conn.cursor()
        c.execute("SELECT * FROM inspections WHERE id=?", (iid,))
        row = c.fetchone()
        conn.close()
        
        if row:
            # row: id, date, lot, part, qty, sample, ng, result, img
            df = pd.DataFrame([row], columns=["ID", "日期", "批號", "料號", "進貨數", "抽樣數", "NG數", "判定", "圖片路徑"])
            
            save_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
            if save_path:
                try:
                    # 使用 ExcelWriter 引擎
                    with pd.ExcelWriter(save_path, engine='xlsxwriter') as writer:
                        df.to_excel(writer, sheet_name='IQC報告', index=False)
                        workbook = writer.book
                        worksheet = writer.sheets['IQC報告']
                        
                        # 如果有圖片，插入圖片
                        img_p = row[8]
                        if img_p and os.path.exists(img_p):
                            worksheet.insert_image('J2', img_p, {'x_scale': 0.2, 'y_scale': 0.2})
                            
                    messagebox.showinfo("成功", "報表已匯出！")
                except Exception as e:
                    messagebox.showerror("匯出失敗", str(e))

    def clear_form(self):
        self.var_lot.set(""); self.var_part.set("")
        self.var_qty.set(0); self.var_sample.set(0); self.var_ng.set(0)
        self.var_result.set("待判定")
        self.img_path = ""
        self.lbl_img_preview.config(image="", text="[無照片]")

def run_gui(parent_root=None):
    if parent_root: app = IQCApp(parent_root)
    else:
        root = tk.Tk()
        app = IQCApp(root, is_standalone=True)
        root.mainloop()

if __name__ == "__main__":
    run_gui()
