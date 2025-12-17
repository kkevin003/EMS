# 檔案位置：modules/qms/spc.py
# -*- coding: utf-8 -*-
# SPC Analyst v4.0 (Real Data Import)
# 功能：讀取 CSV/Excel 真實數據，繪製管制圖與計算 Cpk
# 特色：檔案導入解析、圖表另存為圖片

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from scipy.stats import norm

class SPCApp(tk.Frame):
    def __init__(self, parent, is_standalone=False):
        super().__init__(parent)
        self.pack(fill=tk.BOTH, expand=True)
        self.is_standalone = is_standalone
        
        if self.is_standalone:
            self.master.title("SPC 統計製程管制 (Data Import)")
            self.master.geometry("1100x800")

        self.data_values = [] # 存放真實數據
        self.create_ui()

    def create_ui(self):
        # 左側控制面板
        left_panel = tk.Frame(self, width=320, bg="#F4F6F7")
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=10, pady=10)
        
        tk.Label(left_panel, text="📊 SPC 數據分析", font=("Arial", 14, "bold"), bg="#F4F6F7").pack(pady=10)
        
        # 1. 檔案導入區
        grp_file = ttk.LabelFrame(left_panel, text="數據來源 (Source)", padding=10)
        grp_file.pack(fill=tk.X, pady=5)
        
        btn_load = tk.Button(grp_file, text="📂 導入 Excel/CSV", bg="#3498DB", fg="white", 
                             command=self.load_file)
        btn_load.pack(fill=tk.X)
        self.lbl_file = tk.Label(grp_file, text="未選擇檔案", fg="gray", wraplength=280)
        self.lbl_file.pack(pady=5)

        # 2. 規格設定
        grp_spec = ttk.LabelFrame(left_panel, text="規格 (Spec)", padding=10)
        grp_spec.pack(fill=tk.X, pady=5)
        
        tk.Label(grp_spec, text="上限 (USL):").grid(row=0, column=0)
        self.entry_usl = tk.Entry(grp_spec, width=10); self.entry_usl.grid(row=0, column=1)
        
        tk.Label(grp_spec, text="下限 (LSL):").grid(row=1, column=0)
        self.entry_lsl = tk.Entry(grp_spec, width=10); self.entry_lsl.grid(row=1, column=1)
        
        tk.Label(grp_spec, text="目標 (Target):").grid(row=2, column=0)
        self.entry_target = tk.Entry(grp_spec, width=10); self.entry_target.grid(row=2, column=1)

        # 3. 操作區
        btn_calc = tk.Button(left_panel, text="🚀 執行分析", bg="#E74C3C", fg="white", font=("Arial", 12, "bold"),
                             command=self.calculate_spc)
        btn_calc.pack(fill=tk.X, pady=10)
        
        btn_save_img = tk.Button(left_panel, text="💾 儲存圖表", command=self.save_chart)
        btn_save_img.pack(fill=tk.X)

        # 4. 結果顯示
        self.lbl_result = tk.Label(left_panel, text="請先導入資料...", justify="left", bg="white", relief="sunken", padx=5, pady=5)
        self.lbl_result.pack(fill=tk.BOTH, expand=True, pady=10)

        # 右側：圖表區
        right_panel = tk.Frame(self)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        self.fig, (self.ax1, self.ax2) = plt.subplots(2, 1, figsize=(6, 8), dpi=100)
        self.fig.tight_layout(pad=3.0)
        self.canvas = FigureCanvasTkAgg(self.fig, master=right_panel)
        self.canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

    def load_file(self):
        path = filedialog.askopenfilename(filetypes=[("Data Files", "*.csv *.xlsx *.xls")])
        if not path: return
        
        try:
            self.lbl_file.config(text=os.path.basename(path))
            if path.endswith('.csv'):
                df = pd.read_csv(path)
            else:
                df = pd.read_excel(path)
            
            # 自動抓取第一欄作為數據 (假設格式是單欄數據，或是第一欄為數值)
            # 實務上可彈出視窗讓使用者選欄位，這裡簡化為抓取第一個數值欄位
            numeric_cols = df.select_dtypes(include=[np.number]).columns
            if len(numeric_cols) > 0:
                col = numeric_cols[0]
                self.data_values = df[col].dropna().values
                
                # 自動填入預設規格 (以數據分佈推估)
                mean = np.mean(self.data_values)
                std = np.std(self.data_values)
                self.entry_target.delete(0, tk.END); self.entry_target.insert(0, f"{mean:.2f}")
                self.entry_usl.delete(0, tk.END); self.entry_usl.insert(0, f"{mean + 4*std:.2f}")
                self.entry_lsl.delete(0, tk.END); self.entry_lsl.insert(0, f"{mean - 4*std:.2f}")
                
                messagebox.showinfo("載入成功", f"已讀取 {len(self.data_values)} 筆數據 (欄位: {col})")
            else:
                messagebox.showerror("錯誤", "檔案中找不到數值欄位")
                
        except Exception as e:
            messagebox.showerror("讀取錯誤", str(e))

    def calculate_spc(self):
        if len(self.data_values) == 0:
            return messagebox.showwarning("警告", "無數據，請先導入檔案")
            
        try:
            data = self.data_values
            usl = float(self.entry_usl.get())
            lsl = float(self.entry_lsl.get())
            
            mean = np.mean(data)
            std = np.std(data, ddof=1)
            
            cp = (usl - lsl) / (6 * std)
            cpu = (usl - mean) / (3 * std)
            cpl = (mean - lsl) / (3 * std)
            cpk = min(cpu, cpl)
            
            # 評級
            grade = "D"
            if cpk >= 1.67: grade = "A+"
            elif cpk >= 1.33: grade = "A"
            elif cpk >= 1.0: grade = "B"
            elif cpk >= 0.67: grade = "C"
            
            res = f"N: {len(data)}\nMean: {mean:.3f}\nStd: {std:.3f}\n\nCp: {cp:.3f}\nCpk: {cpk:.3f}\n等級: {grade}"
            self.lbl_result.config(text=res, fg="blue" if cpk>=1.33 else "red")
            
            # 繪圖
            self.ax1.clear()
            self.ax1.plot(data, 'o-', markersize=4)
            self.ax1.axhline(mean, color='g', label='Mean')
            self.ax1.axhline(usl, color='r', linestyle='--', label='USL')
            self.ax1.axhline(lsl, color='r', linestyle='--', label='LSL')
            self.ax1.set_title("Run Chart")
            self.ax1.legend()
            
            self.ax2.clear()
            self.ax2.hist(data, bins=15, density=True, alpha=0.6, color='orange')
            xmin, xmax = self.ax2.get_xlim()
            x = np.linspace(xmin, xmax, 100)
            p = norm.pdf(x, mean, std)
            self.ax2.plot(x, p, 'k', linewidth=2)
            self.ax2.axvline(usl, color='r', linestyle='--')
            self.ax2.axvline(lsl, color='r', linestyle='--')
            self.ax2.set_title(f"Histogram (Cpk={cpk:.2f})")
            
            self.canvas.draw()
            
        except Exception as e:
            messagebox.showerror("計算錯誤", str(e))

    def save_chart(self):
        path = filedialog.asksaveasfilename(defaultextension=".png", filetypes=[("PNG", "*.png")])
        if path:
            self.fig.savefig(path)
            messagebox.showinfo("成功", "圖表已儲存")

import os
def run_gui(parent_root=None):
    if parent_root: app = SPCApp(parent_root)
    else:
        root = tk.Tk()
        app = SPCApp(root, is_standalone=True)
        root.mainloop()

if __name__ == "__main__":
    run_gui()
