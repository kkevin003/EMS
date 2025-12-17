# 檔案路徑: modules/office/pdf_tool.py
# -*- coding: utf-8 -*-

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
import os
import sys
import time
import subprocess

# 嘗試匯入外部套件，若無則標記為不可用
try:
    from pdf2image import convert_from_path
    from pdf2docx import Converter
    import win32com.client
    HAS_LIBS = True
except ImportError:
    HAS_LIBS = False
    print("缺相依套件: pdf2image, pdf2docx, pywin32")

class PDFService:
    """
    [邏輯層] PDF 轉檔核心
    負責實際呼叫外部庫進行轉換，不含 UI 代碼。
    """
    
    @staticmethod
    def to_images(pdf_path, out_dir, dpi=300, poppler_path=None, callback=None):
        """
        將 PDF 轉為圖片 (JPEG)
        :param pdf_path: 來源 PDF
        :param out_dir: 輸出資料夾
        :param dpi: 解析度
        :param poppler_path: Poppler bin 路徑
        :param callback: 進度回呼函式 func(progress_percent, message)
        """
        if not os.path.exists(out_dir):
            os.makedirs(out_dir)
            
        # 呼叫 pdf2image
        # 如果 poppler_path 為 None，需確保系統環境變數有設定
        try:
            pages = convert_from_path(pdf_path, dpi=dpi, poppler_path=poppler_path)
            total = len(pages)
            base_name = os.path.splitext(os.path.basename(pdf_path))[0]
            
            for i, page in enumerate(pages):
                out_file = os.path.join(out_dir, f"{base_name}_p{i+1}.jpg")
                page.save(out_file, "JPEG")
                
                # 回報進度
                if callback:
                    percent = ((i + 1) / total) * 100
                    callback(percent, f"正在輸出第 {i+1} / {total} 頁")
                    
            return True, f"成功轉換 {total} 頁圖片"
        except Exception as e:
            return False, str(e)

    @staticmethod
    def to_word_com(pdf_path, out_path):
        """
        使用 MS Word COM 介面轉檔 (格式最準，但需安裝 Word)
        """
        word = None
        try:
            # 啟動 Word 應用程式 (背景執行)
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            
            # 開啟 PDF (Word 會自動進行轉換)
            doc = word.Documents.Open(os.path.abspath(pdf_path))
            # 另存為 docx (FileFormat=16)
            doc.SaveAs2(os.path.abspath(out_path), FileFormat=16)
            
            doc.Close()
            return True, "Word COM 轉換成功"
        except Exception as e:
            return False, str(e)
        finally:
            if word:
                try: word.Quit()
                except: pass

    @staticmethod
    def to_word_lib(pdf_path, out_path, callback=None):
        """
        使用 pdf2docx 函式庫轉檔 (不需安裝 Word，但格式較差)
        """
        try:
            cv = Converter(pdf_path)
            # convert 方法本身沒有細粒度的 callback，這裡只能做單次呼叫
            if callback: callback(10, "正在分析 PDF 結構...")
            
            cv.convert(out_path, start=0, end=None)
            cv.close()
            
            if callback: callback(100, "轉換完成")
            return True, "pdf2docx 轉換成功"
        except Exception as e:
            return False, str(e)

class PDFToolUI:
    """
    [表現層] 使用者介面
    """
    def __init__(self, parent_root=None):
        self.window = tk.Toplevel(parent_root) if parent_root else tk.Tk()
        self.window.title("PDF 全能轉換器 (Pro)")
        self.window.geometry("600x500")
        
        # 預設 Poppler 路徑 (請依實際安裝修改)
        # 建議放在專案目錄下的 bin/poppler
        self.poppler_path = tk.StringVar(value=r"C:\poppler\bin")
        
        self.setup_ui()

    def setup_ui(self):
        # 1. 設定區 (Poppler)
        frame_cfg = ttk.LabelFrame(self.window, text="環境設定", padding=10)
        frame_cfg.pack(fill="x", padx=10, pady=5)
        
        ttk.Label(frame_cfg, text="Poppler Bin 路徑:").pack(side="left")
        self.ent_pop = ttk.Entry(frame_cfg, textvariable=self.poppler_path)
        self.ent_pop.pack(side="left", fill="x", expand=True, padx=5)
        ttk.Button(frame_cfg, text="瀏覽", command=self.sel_poppler).pack(side="left")

        # 2. 檔案區
        frame_file = ttk.LabelFrame(self.window, text="檔案選擇", padding=10)
        frame_file.pack(fill="x", padx=10, pady=5)
        
        ttk.Label(frame_file, text="來源 PDF:").grid(row=0, column=0, sticky="e")
        self.ent_pdf = ttk.Entry(frame_file, width=50)
        self.ent_pdf.grid(row=0, column=1, padx=5, pady=5)
        ttk.Button(frame_file, text="選擇", command=self.sel_pdf).grid(row=0, column=2)

        ttk.Label(frame_file, text="輸出目錄:").grid(row=1, column=0, sticky="e")
        self.ent_out = ttk.Entry(frame_file, width=50)
        self.ent_out.grid(row=1, column=1, padx=5, pady=5)
        ttk.Button(frame_file, text="選擇", command=self.sel_out).grid(row=1, column=2)

        # 3. 模式選擇
        frame_mode = ttk.LabelFrame(self.window, text="轉換模式", padding=10)
        frame_mode.pack(fill="x", padx=10, pady=5)
        
        self.mode_var = tk.StringVar(value="JPG")
        
        rb1 = ttk.Radiobutton(frame_mode, text="轉為圖片 (JPEG)", variable=self.mode_var, value="JPG")
        rb1.pack(anchor="w")
        
        # 圖片選項
        frame_img_opt = ttk.Frame(frame_mode)
        frame_img_opt.pack(fill="x", padx=20)
        ttk.Label(frame_img_opt, text="解析度 (DPI):").pack(side="left")
        self.ent_dpi = ttk.Entry(frame_img_opt, width=5)
        self.ent_dpi.insert(0, "300")
        self.ent_dpi.pack(side="left", padx=5)

        rb2 = ttk.Radiobutton(frame_mode, text="轉為 Word (.docx)", variable=self.mode_var, value="WORD")
        rb2.pack(anchor="w", pady=(10, 0))
        
        self.use_com = tk.BooleanVar(value=True)
        cb_com = ttk.Checkbutton(frame_mode, text="優先使用 MS Word 引擎 (格式較佳)", variable=self.use_com)
        cb_com.pack(anchor="w", padx=20)

        # 4. 執行區
        self.btn_run = ttk.Button(self.window, text="開始轉換", command=self.run_task)
        self.btn_run.pack(fill="x", padx=20, pady=20)
        
        # 5. 進度條與狀態
        self.progress = ttk.Progressbar(self.window, maximum=100)
        self.progress.pack(fill="x", padx=20)
        self.lbl_status = ttk.Label(self.window, text="就緒", foreground="gray")
        self.lbl_status.pack(pady=5)

    def sel_poppler(self):
        d = filedialog.askdirectory()
        if d: self.poppler_path.set(d)

    def sel_pdf(self):
        f = filedialog.askopenfilename(filetypes=[("PDF", "*.pdf")])
        if f: 
            self.ent_pdf.delete(0, "end")
            self.ent_pdf.insert(0, f)
            # 自動設定輸出目錄為同目錄
            out_dir = os.path.dirname(f)
            self.ent_out.delete(0, "end")
            self.ent_out.insert(0, out_dir)

    def sel_out(self):
        d = filedialog.askdirectory()
        if d: 
            self.ent_out.delete(0, "end")
            self.ent_out.insert(0, d)

    def update_ui(self, val, msg):
        """跨執行緒更新 UI 輔助函式"""
        self.progress['value'] = val
        self.lbl_status.config(text=msg)

    def run_task(self):
        # 檢查輸入
        pdf = self.ent_pdf.get()
        out = self.ent_out.get()
        mode = self.mode_var.get()
        
        if not os.path.exists(pdf):
            messagebox.showerror("錯誤", "PDF 檔案不存在")
            return
        
        # 鎖定按鈕
        self.btn_run.state(["disabled"])
        
        # 啟動執行緒
        threading.Thread(target=self._thread_worker, args=(pdf, out, mode)).start()

    def _thread_worker(self, pdf, out, mode):
        try:
            if mode == "JPG":
                # 取得參數
                try:
                    dpi = int(self.ent_dpi.get())
                except: dpi = 300
                pop = self.poppler_path.get()
                
                # 定義回呼更新 UI
                def cb(p, m):
                    self.window.after(0, lambda: self.update_ui(p, m))
                
                success, msg = PDFService.to_images(pdf, out, dpi, pop, cb)
                
            elif mode == "WORD":
                out_file = os.path.join(out, os.path.splitext(os.path.basename(pdf))[0] + ".docx")
                
                self.window.after(0, lambda: self.update_ui(10, "正在啟動轉換引擎..."))
                
                # 優先嘗試 COM
                if self.use_com.get():
                    self.window.after(0, lambda: self.update_ui(30, "使用 MS Word 轉換中..."))
                    success, msg = PDFService.to_word_com(pdf, out_file)
                    
                    # 如果 COM 失敗且沒有安裝 Word，嘗試 fallback
                    if not success and "Invalid class string" in msg:
                        self.window.after(0, lambda: self.update_ui(50, "未偵測到 Word，切換至內建引擎..."))
                        def cb(p, m): self.window.after(0, lambda: self.update_ui(p, m))
                        success, msg = PDFService.to_word_lib(pdf, out_file, cb)
                else:
                    # 直接使用 lib
                    def cb(p, m): self.window.after(0, lambda: self.update_ui(p, m))
                    success, msg = PDFService.to_word_lib(pdf, out_file, cb)

            # 完成處理
            self.window.after(0, lambda: self.update_ui(100, "作業結束"))
            if success:
                self.window.after(0, lambda: messagebox.showinfo("成功", msg))
            else:
                self.window.after(0, lambda: messagebox.showerror("失敗", msg))

        except Exception as e:
            self.window.after(0, lambda: messagebox.showerror("嚴重錯誤", str(e)))
        finally:
            # 解鎖按鈕
            self.window.after(0, lambda: self.btn_run.state(["!disabled"]))

def run_gui(parent=None):
    app = PDFToolUI(parent)
    if not parent: app.window.mainloop()

if __name__ == "__main__":
    run_gui()
