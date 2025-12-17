# 檔案路徑: modules/office/rtf_convert.py
# -*- coding: utf-8 -*-

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import os
import re
from openpyxl import load_workbook

# 嘗試匯入
try:
    from striprtf.striprtf import rtf_to_text
except ImportError:
    print("Warning: striprtf module missing")

class RtfParser:
    """[邏輯層] RTF 解析核心"""
    
    @staticmethod
    def parse_file(rtf_path):
        """讀取並解析單一 RTF"""
        with open(rtf_path, 'r', encoding='utf-8', errors='ignore') as f:
            content = f.read()
        
        # 轉純文字
        text = rtf_to_text(content)
        data = {}
        
        # 逐行解析 "Key : Value"
        for line in text.splitlines():
            # 支援全形與半形冒號
            if ':' in line:
                parts = line.split(':', 1)
            elif '：' in line:
                parts = line.split('：', 1)
            else:
                continue
                
            key = parts[0].strip()
            val = parts[1].strip()
            if key: 
                data[key] = val
        return data

    @staticmethod
    def get_group_info(filename):
        """
        從檔名解析分組資訊 (RC/FC)
        Ex: RC-GoodReport-123.rtf -> prefix=RC, id=GoodReport-123
        """
        base = os.path.splitext(os.path.basename(filename))[0]
        if '-' in base:
            prefix, rest = base.split('-', 1)
            return prefix.upper(), rest
        return "UNKNOWN", base

class RtfConverterUI:
    """[表現層] 雙模式轉換介面"""
    def __init__(self, parent_root=None):
        self.window = tk.Toplevel(parent_root) if parent_root else tk.Tk()
        self.window.title("RTF 智慧轉換工具")
        self.window.geometry("700x550")
        
        self.files = []
        self.setup_ui()

    def setup_ui(self):
        # 分頁控制
        nb = ttk.Notebook(self.window)
        nb.pack(fill="both", expand=True, padx=10, pady=10)
        
        # 分頁 1: 匯總模式 (合併多檔)
        tab_merge = ttk.Frame(nb)
        nb.add(tab_merge, text="模式一：批次匯總 (Excel)")
        self._build_merge_tab(tab_merge)
        
        # 分頁 2: 模板模式 (填入報告)
        tab_tpl = ttk.Frame(nb)
        nb.add(tab_tpl, text="模式二：填入模板 (Report)")
        self._build_template_tab(tab_tpl)

    def _build_merge_tab(self, parent):
        """建立匯總模式 UI"""
        frame_top = tk.Frame(parent, pady=10)
        frame_top.pack(fill="x")
        
        tk.Button(frame_top, text="加入 RTF 檔案", command=self.add_files).pack(side="left", padx=10)
        tk.Button(frame_top, text="清空列表", command=self.clear_files).pack(side="left")
        
        # 列表
        self.tree = ttk.Treeview(parent, columns=("file", "group"), show="headings")
        self.tree.heading("file", text="檔名")
        self.tree.heading("group", text="分組 ID (自動偵測)")
        self.tree.pack(fill="both", expand=True, padx=10)
        
        # 執行
        frame_bot = tk.Frame(parent, pady=10)
        frame_bot.pack(fill="x")
        
        tk.Label(frame_bot, text="將相同 ID 的檔案 (RC/FC) 合併為同一列").pack(side="left", padx=10)
        tk.Button(frame_bot, text="開始轉換", command=self.run_merge, bg="#4CAF50", fg="white").pack(side="right", padx=10)

    def _build_template_tab(self, parent):
        """建立模板模式 UI"""
        # 1. 選擇模板
        fr_tpl = ttk.LabelFrame(parent, text="設定模板", padding=10)
        fr_tpl.pack(fill="x", padx=10, pady=10)
        
        self.ent_tpl = ttk.Entry(fr_tpl)
        self.ent_tpl.pack(side="left", fill="x", expand=True)
        ttk.Button(fr_tpl, text="選擇 Excel 模板", command=self.sel_template).pack(side="left", padx=5)
        
        # 2. 選擇 RTF
        fr_src = ttk.LabelFrame(parent, text="來源 RTF (可多選)", padding=10)
        fr_src.pack(fill="both", expand=True, padx=10)
        
        self.list_tpl_files = tk.Listbox(fr_src)
        self.list_tpl_files.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(fr_src, command=self.list_tpl_files.yview)
        sb.pack(side="right", fill="y")
        self.list_tpl_files.config(yscrollcommand=sb.set)
        
        btn_add = ttk.Button(fr_src, text="加入檔案...", command=self.add_tpl_files)
        btn_add.pack(anchor="n", padx=5)

        # 3. 執行
        btn_run = tk.Button(parent, text="填入模板並產生檔案", command=self.run_template, bg="#2196F3", fg="white", font=("Arial", 12))
        btn_run.pack(fill="x", padx=20, pady=20)

    # --- 通用功能 ---
    def add_files(self):
        fs = filedialog.askopenfilenames(filetypes=[("RTF", "*.rtf")])
        for f in fs:
            prefix, gid = RtfParser.get_group_info(f)
            self.tree.insert("", "end", values=(os.path.basename(f), gid))
            self.files.append(f)

    def clear_files(self):
        self.tree.delete(*self.tree.get_children())
        self.files = []

    def add_tpl_files(self):
        fs = filedialog.askopenfilenames(filetypes=[("RTF", "*.rtf")])
        for f in fs:
            self.list_tpl_files.insert("end", f)

    def sel_template(self):
        f = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if f:
            self.ent_tpl.delete(0, "end")
            self.ent_tpl.insert(0, f)

    # --- 執行邏輯：模式一 (Merge) ---
    def run_merge(self):
        if not self.files: return
        
        save_path = filedialog.asksaveasfilename(defaultextension=".xlsx")
        if not save_path: return

        try:
            # 1. 解析所有檔案
            all_records = {} # key: group_id, value: dict(merged_data)
            
            for f in self.files:
                data = RtfParser.parse_file(f)
                prefix, gid = RtfParser.get_group_info(f)
                
                if gid not in all_records:
                    all_records[gid] = {"_ID": gid}
                
                # 如果是 RC，作為主檔；如果是 FC，作為附檔
                # 這裡簡單做：直接合併欄位，若重複則後蓋前 (或可依需求調整)
                all_records[gid].update(data)

            # 2. 轉 DataFrame
            df = pd.DataFrame(list(all_records.values()))
            
            # 3. 調整欄位順序 (ID 放最前)
            cols = list(df.columns)
            if "_ID" in cols:
                cols.insert(0, cols.pop(cols.index("_ID")))
            df = df[cols]

            df.to_excel(save_path, index=False)
            messagebox.showinfo("成功", f"已匯出 {len(df)} 筆資料")
            
        except Exception as e:
            messagebox.showerror("失敗", str(e))

    # --- 執行邏輯：模式二 (Template) ---
    def run_template(self):
        tpl_path = self.ent_tpl.get()
        if not os.path.exists(tpl_path):
            messagebox.showerror("錯誤", "模板不存在")
            return
            
        rtf_files = self.list_tpl_files.get(0, "end")
        if not rtf_files: return

        out_dir = filedialog.askdirectory(title="選擇輸出資料夾")
        if not out_dir: return

        success_count = 0
        try:
            # 預先讀取模板結構，尋找對應欄位
            # 假設模板中 B 欄是項目名稱，M 欄(13)是填寫位置
            wb_temp = load_workbook(tpl_path)
            ws_temp = wb_temp.active
            
            # 建立 Mapping: { "項目名稱": Row_Index }
            mapping = {}
            for r in range(1, ws_temp.max_row + 1):
                item_name = ws_temp.cell(row=r, column=2).value # B欄
                if item_name and isinstance(item_name, str):
                    mapping[item_name.strip()] = r

            # 逐一處理 RTF
            for rtf in rtf_files:
                data = RtfParser.parse_file(rtf)
                
                # 重新載入模板 (保持乾淨)
                wb = load_workbook(tpl_path)
                ws = wb.active
                
                # 填入資料
                sn = data.get("Product Serial Number", "Unknown")
                
                for key, val in data.items():
                    if key in mapping:
                        target_row = mapping[key]
                        # 填入 M 欄 (Column 13)
                        ws.cell(row=target_row, column=13).value = val
                        
                        # 特殊處理：如果是 SN，也填入 F 欄 (Column 6)
                        if key == "Product Serial Number":
                            ws.cell(row=target_row, column=6).value = val

                # 存檔
                base = os.path.splitext(os.path.basename(rtf))[0]
                out_name = f"{base}_Report.xlsx"
                wb.save(os.path.join(out_dir, out_name))
                success_count += 1

            messagebox.showinfo("完成", f"已產出 {success_count} 份報告")

        except Exception as e:
            messagebox.showerror("錯誤", str(e))

def run_gui(parent=None):
    app = RtfConverterUI(parent)
    if not parent: app.window.mainloop()

if __name__ == "__main__":
    run_gui()
