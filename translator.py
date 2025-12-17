# 檔案路徑: modules/dev_tools/translator.py
# -*- coding: utf-8 -*-

import tkinter as tk
from tkinter import filedialog, messagebox, ttk, simpledialog
import pandas as pd
import os
import threading
import json
import shutil
import time
import random

# 嘗試匯入外部依賴
try:
    from googletrans import Translator
    from openpyxl import load_workbook
    from docx import Document
    from pptx import Presentation
except ImportError:
    print("Warning: Missing translation dependencies (googletrans, openpyxl, python-docx, python-pptx)")

class TranslationService:
    """[邏輯層] 翻譯核心服務"""
    
    def __init__(self):
        self.translator = Translator()
        self.custom_dict = self._load_dict()

    def _load_dict(self):
        if os.path.exists("custom_terms.json"):
            try:
                with open("custom_terms.json", "r", encoding="utf-8") as f:
                    return json.load(f)
            except: pass
        return {"global": {}}

    def save_dict(self, data):
        self.custom_dict = data
        with open("custom_terms.json", "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=4)

    def translate_text(self, text, dest='en', retries=3):
        """
        具備重試機制的翻譯函式
        """
        if not text or str(text).strip() == "":
            return ""
        
        text = str(text)
        
        # 1. 應用自訂辭庫 (全域 + 語言特定)
        # Global
        for k, v in self.custom_dict.get("global", {}).items():
            text = text.replace(k, v)
        # Lang specific
        for k, v in self.custom_dict.get(dest, {}).items():
            text = text.replace(k, v)

        # 2. Google Translate
        for attempt in range(retries):
            try:
                result = self.translator.translate(text, dest=dest).text
                return result
            except Exception as e:
                print(f"Translate Error (Attempt {attempt+1}): {e}")
                time.sleep(random.uniform(0.5, 1.5)) # 隨機延遲避鎖
        
        return "[Error] Translation Failed"

class TranslatorApp:
    """[表現層] 翻譯器 UI"""
    
    LANG_MAP = {
        '英文': 'en', '繁體中文': 'zh-tw', '簡體中文': 'zh-cn',
        '日文': 'ja', '韓文': 'ko', '越南文': 'vi', 
        '泰文': 'th', '得文': 'de', '法文': 'fr'
    }

    def __init__(self, parent_root=None):
        self.window = tk.Toplevel(parent_root) if parent_root else tk.Tk()
        self.window.title("Office Translator Pro (Batch Edition)")
        self.window.geometry("900x650")
        
        self.service = TranslationService()
        self.files = [] # 待處理檔案列表
        
        self.setup_ui()

    def setup_ui(self):
        # 1. 工具列
        toolbar = tk.Frame(self.window, bd=1, relief="raised")
        toolbar.pack(fill="x")
        
        tk.Button(toolbar, text="📂 加入檔案", command=self.add_files).pack(side="left", padx=5, pady=5)
        tk.Button(toolbar, text="❌ 清空列表", command=self.clear_files).pack(side="left", padx=5)
        tk.Button(toolbar, text="📖 編輯辭庫", command=self.edit_dict).pack(side="left", padx=5)
        
        # 2. 檔案列表區
        list_frame = ttk.LabelFrame(self.window, text="待處理檔案列表")
        list_frame.pack(fill="both", expand=True, padx=10, pady=5)
        
        cols = ("file", "status")
        self.tree_files = ttk.Treeview(list_frame, columns=cols, show="headings")
        self.tree_files.heading("file", text="檔案路徑")
        self.tree_files.heading("status", text="狀態")
        self.tree_files.column("file", width=600)
        self.tree_files.pack(fill="both", expand=True, side="left")
        
        sb = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree_files.yview)
        sb.pack(side="right", fill="y")
        self.tree_files.configure(yscrollcommand=sb.set)

        # 3. 設定與執行區
        ctrl_frame = ttk.LabelFrame(self.window, text="翻譯設定")
        ctrl_frame.pack(fill="x", padx=10, pady=10)

        # 語言選擇
        tk.Label(ctrl_frame, text="目標語言:").pack(side="left", padx=5)
        self.combo_lang = ttk.Combobox(ctrl_frame, values=list(self.LANG_MAP.keys()), state="readonly", width=10)
        self.combo_lang.current(0)
        self.combo_lang.pack(side="left", padx=5)

        # 模式選擇
        self.var_mode = tk.StringVar(value="append")
        tk.Radiobutton(ctrl_frame, text="追加模式 (原文+譯文)", variable=self.var_mode, value="append").pack(side="left", padx=10)
        tk.Radiobutton(ctrl_frame, text="覆蓋模式 (僅譯文)", variable=self.var_mode, value="overwrite").pack(side="left", padx=10)

        # 執行按鈕
        self.btn_run = tk.Button(ctrl_frame, text="🚀 開始批次翻譯", command=self.run_batch, bg="#4CAF50", fg="white", font=("Arial", 11, "bold"))
        self.btn_run.pack(side="right", padx=10, pady=10)

        # 進度條
        self.progress = ttk.Progressbar(self.window, orient="horizontal", length=100, mode="determinate")
        self.progress.pack(fill="x", padx=10, pady=5)
        self.lbl_status = tk.Label(self.window, text="就緒")
        self.lbl_status.pack(anchor="w", padx=10, pady=5)

    # --- 功能實作 ---

    def add_files(self):
        fs = filedialog.askopenfilenames(filetypes=[("Documents", "*.xlsx *.docx *.pptx")])
        for f in fs:
            # 避免重複
            existing = [self.tree_files.item(i)['values'][0] for i in self.tree_files.get_children()]
            if f not in existing:
                self.tree_files.insert("", "end", values=(f, "等待中"))
                self.files.append(f)

    def clear_files(self):
        self.tree_files.delete(*self.tree_files.get_children())
        self.files = []

    def edit_dict(self):
        """彈出辭庫編輯視窗"""
        win = tk.Toplevel(self.window)
        win.title("自訂辭庫編輯")
        
        txt = tk.Text(win, width=60, height=20)
        txt.pack(padx=10, pady=10)
        
        # 載入現有辭庫 (顯示為 JSON 字串方便編輯)
        current_dict = self.service.custom_dict
        txt.insert("1.0", json.dumps(current_dict, indent=4, ensure_ascii=False))
        
        def save():
            try:
                new_data = json.loads(txt.get("1.0", "end"))
                self.service.save_dict(new_data)
                messagebox.showinfo("成功", "辭庫已更新")
                win.destroy()
            except json.JSONDecodeError:
                messagebox.showerror("錯誤", "JSON 格式錯誤，請檢查語法")

        tk.Button(win, text="儲存並關閉", command=save).pack(pady=10)

    def run_batch(self):
        if not self.files:
            messagebox.showwarning("提示", "沒有檔案")
            return
        
        dest_lang_name = self.combo_lang.get()
        dest_code = self.LANG_MAP[dest_lang_name]
        mode = self.var_mode.get()
        
        self.btn_run.config(state="disabled")
        threading.Thread(target=self._process_files, args=(dest_code, mode)).start()

    def _process_files(self, dest, mode):
        total = len(self.files)
        
        for idx, fpath in enumerate(self.files):
            # 更新 UI
            self.window.after(0, lambda i=idx: self._update_row_status(i, "處理中..."))
            self.lbl_status.config(text=f"正在翻譯: {os.path.basename(fpath)}")
            
            try:
                ext = os.path.splitext(fpath)[1].lower()
                new_path = os.path.splitext(fpath)[0] + f"_translated_{dest}{ext}"
                
                # 複製一份副本操作
                shutil.copy(fpath, new_path)
                
                if ext == ".xlsx":
                    self._trans_excel(new_path, dest, mode)
                elif ext == ".docx":
                    self._trans_word(new_path, dest, mode)
                elif ext == ".pptx":
                    self._trans_ppt(new_path, dest, mode)
                
                self.window.after(0, lambda i=idx: self._update_row_status(i, "✅ 完成"))
                
            except Exception as e:
                print(e)
                self.window.after(0, lambda i=idx, err=str(e): self._update_row_status(i, f"❌ 失敗: {err}"))
            
            # 更新進度條
            prog = (idx + 1) / total * 100
            self.window.after(0, lambda p=prog: self.progress.configure(value=p))

        self.window.after(0, lambda: self.btn_run.config(state="normal"))
        self.window.after(0, lambda: messagebox.showinfo("完成", "批次作業結束"))

    def _update_row_status(self, idx, status):
        # Treeview 的 item ID 預設是 I001, I002... 但若有刪除過會亂
        # 這裡簡單假設順序沒變，實際應用建議用 dict 管理 item id
        items = self.tree_files.get_children()
        if idx < len(items):
            self.tree_files.set(items[idx], "status", status)

    # --- 各格式處理邏輯 ---

    def _trans_excel(self, path, dest, mode):
        wb = load_workbook(path)
        ws = wb.active
        # 簡單遍歷所有儲存格
        for row in ws.iter_rows():
            for cell in row:
                if cell.value and isinstance(cell.value, str):
                    trans = self.service.translate_text(cell.value, dest)
                    if mode == "append":
                        cell.value = f"{cell.value}\n{trans}"
                    else:
                        cell.value = trans
        wb.save(path)

    def _trans_word(self, path, dest, mode):
        doc = Document(path)
        # 遍歷段落
        for para in doc.paragraphs:
            if para.text.strip():
                trans = self.service.translate_text(para.text, dest)
                if mode == "append":
                    para.text += f"\n{trans}"
                else:
                    para.text = trans
        # 遍歷表格
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        trans = self.service.translate_text(cell.text, dest)
                        cell.text = trans # 表格通常空間小，直接覆蓋較佳
        doc.save(path)

    def _trans_ppt(self, path, dest, mode):
        prs = Presentation(path)
        for slide in prs.slides:
            for shape in slide.shapes:
                if not shape.has_text_frame: continue
                for paragraph in shape.text_frame.paragraphs:
                    full_text = "".join(r.text for r in paragraph.runs)
                    if full_text.strip():
                        trans = self.service.translate_text(full_text, dest)
                        # PPT 結構複雜，直接改 text_frame.text 會遺失格式，這裡簡化處理
                        if mode == "append":
                            paragraph.text += f"\n{trans}"
                        else:
                            paragraph.text = trans
        prs.save(path)

def run_gui(parent=None):
    app = TranslatorApp(parent)
    if not parent: app.window.mainloop()

if __name__ == "__main__":
    run_gui()
