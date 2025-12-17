# 檔案路徑: modules/qms/spec_editor.py
# -*- coding: utf-8 -*-

import tkinter as tk
from tkinter import filedialog, messagebox, ttk # 引入 ttk 模組
import os
import json
import xlsxwriter
# 圖片處理庫
from PIL import Image, ImageTk 

class SpecEditor:
    """
    [業務模組] 檢驗規範編輯器 (Specification Editor) - 修正版
    功能：
    1. 編輯檢驗規範 (單號、料號等)
    2. 載入產品圖片
    3. 編輯檢驗項目表格
    4. 儲存至 JSON 系統設定
    5. 匯出 Excel
    """
    
    JSON_FILE = "inspection_specifications_config.json"

    def __init__(self, parent_frame):
        self.parent = parent_frame
        self.image_path = None # 儲存圖片路徑
        self.photo_ref = None  # 防止圖片被垃圾回收
        self.rows = []         # 儲存每一列的輸入元件
        
        self.setup_ui()

    def setup_ui(self):
        # --- 頂部控制列 ---
        header = tk.Frame(self.parent, bg="#eee", height=40)
        header.pack(fill="x", pady=5)
        
        tk.Label(header, text="檢驗規範編輯器", font=("Arial", 14, "bold"), bg="#eee").pack(side="left", padx=10)
        
        # 功能按鈕
        tk.Button(header, text="💾 儲存至系統", command=self.save_to_system, bg="#2196F3", fg="white").pack(side="right", padx=5)
        tk.Button(header, text="📤 匯出 Excel", command=self.export_excel, bg="#4CAF50", fg="white").pack(side="right", padx=5)

        # --- 內容捲動區 (Canvas + Scrollbar) ---
        # 為了讓內容過多時可以捲動，我們使用 Canvas 包裹 Frame
        canvas = tk.Canvas(self.parent)
        scrollbar = ttk.Scrollbar(self.parent, orient="vertical", command=canvas.yview)
        
        # 這是實際放置內容的 Frame
        self.scroll_frame = ttk.Frame(canvas)

        # 當 scroll_frame 大小改變時，更新 canvas 的捲動範圍
        self.scroll_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        # 在 Canvas 中建立視窗
        canvas.create_window((0, 0), window=self.scroll_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        # 佈局
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # --- 1. 基本資料區 ---
        # 修正點：使用 ttk.LabelFrame 支援 padding
        info_frame = ttk.LabelFrame(self.scroll_frame, text="1. 基本資料", padding=10)
        info_frame.pack(fill="x", padx=10, pady=5)

        self.entries = {}
        fields = [
            ("單號 (Key)", "單號"), ("料號", "料號"), ("品名", "品名"), 
            ("圖號/版次", "圖號/版次"), ("申請日期", "申請日期")
        ]
        
        for i, (lbl, key) in enumerate(fields):
            ttk.Label(info_frame, text=lbl).grid(row=0, column=i*2, sticky="e", padx=5)
            ent = ttk.Entry(info_frame, width=15)
            ent.grid(row=0, column=i*2+1, sticky="w", padx=5)
            self.entries[key] = ent

        # --- 2. 圖面區 ---
        img_frame = ttk.LabelFrame(self.scroll_frame, text="2. 檢驗圖面", padding=10)
        img_frame.pack(fill="x", padx=10, pady=5)

        # 圖片 Canvas
        self.cv_img = tk.Canvas(img_frame, width=300, height=200, bg="#ddd", relief="sunken", bd=1)
        self.cv_img.pack(side="left", padx=10)
        
        # 預設文字
        self.cv_img.create_text(150, 100, text="點擊載入圖片", fill="#666", font=("Arial", 12))
        self.cv_img.bind("<Button-1>", lambda e: self.load_image())

        ttk.Label(img_frame, text="支援格式: PNG, JPG\n圖片將匯入 Excel").pack(side="left", padx=10)
        self.lbl_img_path = ttk.Label(img_frame, text="未選擇圖片", foreground="red")
        self.lbl_img_path.pack(side="left", padx=10)

        # --- 3. 檢驗表格區 ---
        table_frame = ttk.LabelFrame(self.scroll_frame, text="3. 檢驗項目列表", padding=10)
        table_frame.pack(fill="both", expand=True, padx=10, pady=5)

        # 表頭
        headers = ["項次", "檢驗項目", "重要度", "檢驗方式", "規格/範圍"]
        for i, h in enumerate(headers):
            # 使用 Label 模擬表頭，加上外框 relief
            lbl = tk.Label(table_frame, text=h, bg="#ddd", width=15, relief="raised")
            lbl.grid(row=0, column=i, sticky="nsew")

        self.table_inner = table_frame
        
        # 預設 5 列
        for _ in range(5):
            self.add_row()

        tk.Button(table_frame, text="➕ 增加一列", command=self.add_row).grid(row=999, column=0, columnspan=5, pady=10, sticky="ew")

    def add_row(self):
        """動態新增一列"""
        r = len(self.rows) + 1
        row_widgets = {}
        
        # 項次
        lbl_idx = tk.Label(self.table_inner, text=str(r))
        lbl_idx.grid(row=r, column=0)
        
        # 輸入欄位
        cols = ["item", "rank", "method", "spec"]
        for i, key in enumerate(cols):
            ent = ttk.Entry(self.table_inner)
            ent.grid(row=r, column=i+1, sticky="ew", padx=1, pady=1)
            row_widgets[key] = ent
            
        self.rows.append(row_widgets)

    def load_image(self):
        f = filedialog.askopenfilename(filetypes=[("Images", "*.png;*.jpg;*.jpeg")])
        if f:
            self.image_path = f
            self.lbl_img_path.config(text=os.path.basename(f), foreground="black")
            try:
                pil_img = Image.open(f)
                pil_img.thumbnail((300, 200))
                self.photo_ref = ImageTk.PhotoImage(pil_img)
                self.cv_img.create_image(150, 100, image=self.photo_ref)
            except Exception as e:
                messagebox.showerror("錯誤", str(e))

    def _collect_data(self):
        """收集資料"""
        spec_data = {k: ent.get() for k, ent in self.entries.items()}
        table_data = []
        for i, r in enumerate(self.rows):
            item = r['item'].get()
            if item:
                table_data.append({
                    "項次": i+1,
                    "檢驗項目": item,
                    "重要度": r['rank'].get(),
                    "檢驗方式": r['method'].get(),
                    "檢驗範圍": r['spec'].get()
                })
        return spec_data, table_data

    def save_to_system(self):
        """儲存 JSON"""
        spec_data, table_data = self._collect_data()
        if not spec_data["單號"]:
            messagebox.showwarning("警告", "單號必填")
            return

        full_data = {"inspection_specifications": []}
        if os.path.exists(self.JSON_FILE):
            try:
                with open(self.JSON_FILE, "r", encoding="utf-8") as f:
                    full_data = json.load(f)
            except: pass

        new_entry = {
            "spec_data": spec_data,
            "table_data": table_data,
            "image_path": self.image_path
        }

        # 更新或新增
        specs = full_data["inspection_specifications"]
        idx = next((i for i, s in enumerate(specs) if s["spec_data"]["單號"] == spec_data["單號"]), -1)
        if idx != -1: specs[idx] = new_entry
        else: specs.append(new_entry)

        with open(self.JSON_FILE, "w", encoding="utf-8") as f:
            json.dump(full_data, f, ensure_ascii=False, indent=4)
            
        messagebox.showinfo("成功", f"規範 {spec_data['單號']} 已儲存")

    def export_excel(self):
        """匯出 Excel"""
        spec_data, table_data = self._collect_data()
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=f"SPEC_{spec_data['單號']}.xlsx")
        if not path: return

        try:
            wb = xlsxwriter.Workbook(path)
            ws = wb.add_worksheet()
            
            fmt_head = wb.add_format({'bold': True, 'bg_color': '#ddd', 'border': 1})
            
            # 寫入資料
            row = 0
            for k, v in spec_data.items():
                ws.write(row, 0, k, fmt_head)
                ws.write(row, 1, v)
                row += 1
            
            if self.image_path:
                ws.insert_image('D1', self.image_path, {'x_scale': 0.3, 'y_scale': 0.3})

            row = 6
            headers = ["項次", "項目", "重要度", "方式", "規格"]
            for i, h in enumerate(headers):
                ws.write(row, i, h, fmt_head)
            
            row += 1
            for item in table_data:
                ws.write(row, 0, item["項次"])
                ws.write(row, 1, item["檢驗項目"])
                ws.write(row, 2, item["重要度"])
                ws.write(row, 3, item["檢驗方式"])
                ws.write(row, 4, item["檢驗範圍"])
                row += 1
                
            wb.close()
            messagebox.showinfo("成功", "Excel 已匯出")
        except Exception as e:
            messagebox.showerror("錯誤", str(e))

def run_in_frame(parent_frame):
    return SpecEditor(parent_frame)
