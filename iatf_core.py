# 檔案路徑: modules/qms/iatf_core.py
# -*- coding: utf-8 -*-

import tkinter as tk
from tkinter import ttk, messagebox
import pandas as pd

class IATFCoreUI:
    """
    [業務模組] IATF 16949 五大核心工具集
    包含 APQP, PPAP, FMEA, MSA, SPC (SPC 另有獨立模組，此處為簡易版)
    """
    
    def __init__(self, parent_frame):
        self.parent = parent_frame
        # 暫存資料 (實際應用應存入 DB)
        self.data_store = {
            "APQP": [], "PPAP": [], "FMEA": [], "MSA": [], "CP": []
        }
        self.setup_ui()

    def setup_ui(self):
        """建立分頁介面"""
        notebook = ttk.Notebook(self.parent)
        notebook.pack(fill="both", expand=True)

        # 建立各個工具的分頁
        self._init_apqp_tab(notebook)
        self._init_ppap_tab(notebook)
        self._init_fmea_tab(notebook)
        self._init_msa_tab(notebook)
        self._init_cp_tab(notebook)

    # --- 1. APQP (先期產品品質規劃) ---
    def _init_apqp_tab(self, nb):
        frame = ttk.Frame(nb)
        nb.add(frame, text="APQP")
        
        # 輸入區
        pnl = ttk.LabelFrame(frame, text="任務輸入")
        pnl.pack(fill="x", padx=10, pady=5)
        
        entry_phase = self._add_field(pnl, "階段 (1-5):", 0)
        entry_task = self._add_field(pnl, "任務名稱:", 2)
        
        def add():
            self.data_store["APQP"].append((entry_phase.get(), entry_task.get(), "進行中"))
            self._refresh_tree(tree, self.data_store["APQP"])
            
        ttk.Button(pnl, text="新增任務", command=add).grid(row=0, column=4, padx=10)
        
        # 列表
        cols = ("Phase", "Task", "Status")
        tree = self._create_tree(frame, cols)

    # --- 2. PPAP (生產件批准程序) ---
    def _init_ppap_tab(self, nb):
        frame = ttk.Frame(nb)
        nb.add(frame, text="PPAP")
        
        pnl = ttk.LabelFrame(frame, text="文件提交管理")
        pnl.pack(fill="x", padx=10, pady=5)
        
        entry_doc = self._add_field(pnl, "文件名稱:", 0)
        
        tk.Label(pnl, text="狀態:").grid(row=0, column=2, padx=5, sticky="e")
        combo_stat = ttk.Combobox(pnl, values=["提交", "核准", "退回"], width=10)
        combo_stat.grid(row=0, column=3, padx=5, sticky="w")
        
        def add():
            self.data_store["PPAP"].append((entry_doc.get(), combo_stat.get()))
            self._refresh_tree(tree, self.data_store["PPAP"])
            
        ttk.Button(pnl, text="新增文件", command=add).grid(row=0, column=4, padx=10)
        
        cols = ("Document", "Status")
        tree = self._create_tree(frame, cols)

    # --- 3. FMEA (失效模式與效應分析) ---
    def _init_fmea_tab(self, nb):
        frame = ttk.Frame(nb)
        nb.add(frame, text="FMEA")
        
        pnl = ttk.LabelFrame(frame, text="RPN 計算器")
        pnl.pack(fill="x", padx=10, pady=5)
        
        e_mode = self._add_field(pnl, "失效模式:", 0)
        e_s = self._add_field(pnl, "嚴重度 (S):", 2, width=5)
        e_o = self._add_field(pnl, "發生度 (O):", 4, width=5)
        e_d = self._add_field(pnl, "難檢度 (D):", 6, width=5)
        
        def add():
            try:
                s, o, d = int(e_s.get()), int(e_o.get()), int(e_d.get())
                rpn = s * o * d
                self.data_store["FMEA"].append((e_mode.get(), s, o, d, rpn))
                
                # 自動依 RPN 降冪排序 (風險高的在上面)
                self.data_store["FMEA"].sort(key=lambda x: x[4], reverse=True)
                self._refresh_tree(tree, self.data_store["FMEA"])
            except ValueError:
                messagebox.showerror("錯誤", "S/O/D 必須為數字 (1-10)")

        ttk.Button(pnl, text="計算 RPN 並新增", command=add).grid(row=0, column=8, padx=10)
        
        cols = ("Failure Mode", "Sev", "Occ", "Det", "RPN")
        tree = self._create_tree(frame, cols)

    # --- 4. MSA (量測系統分析) ---
    def _init_msa_tab(self, nb):
        frame = ttk.Frame(nb)
        nb.add(frame, text="MSA")
        
        pnl = ttk.LabelFrame(frame, text="Gage R&R 數據")
        pnl.pack(fill="x", padx=10, pady=5)
        
        e_op = self._add_field(pnl, "作業員:", 0)
        e_part = self._add_field(pnl, "零件編號:", 2)
        e_val = self._add_field(pnl, "量測值:", 4)
        
        def add():
            self.data_store["MSA"].append((e_op.get(), e_part.get(), e_val.get()))
            self._refresh_tree(tree, self.data_store["MSA"])
            
        ttk.Button(pnl, text="新增數據", command=add).grid(row=0, column=6, padx=10)
        
        cols = ("Operator", "Part", "Value")
        tree = self._create_tree(frame, cols)

    # --- 5. Control Plan (管制計畫) ---
    def _init_cp_tab(self, nb):
        frame = ttk.Frame(nb)
        nb.add(frame, text="Control Plan")
        
        pnl = ttk.LabelFrame(frame, text="管制計畫項目")
        pnl.pack(fill="x", padx=10, pady=5)
        
        e_step = self._add_field(pnl, "製程步驟:", 0)
        e_char = self._add_field(pnl, "管制特性:", 2)
        e_method = self._add_field(pnl, "管制方法:", 4)
        
        def add():
            self.data_store["CP"].append((e_step.get(), e_char.get(), e_method.get()))
            self._refresh_tree(tree, self.data_store["CP"])
            
        ttk.Button(pnl, text="新增管制", command=add).grid(row=0, column=6, padx=10)
        
        cols = ("Process Step", "Characteristics", "Control Method")
        tree = self._create_tree(frame, cols)

    # --- Helper Functions (輔助函式) ---
    
    def _add_field(self, parent, label, col, width=15):
        """快速建立 Label + Entry"""
        tk.Label(parent, text=label).grid(row=0, column=col, padx=5, sticky="e")
        entry = tk.Entry(parent, width=width)
        entry.grid(row=0, column=col+1, padx=5, sticky="w")
        return entry

    def _create_tree(self, parent, columns):
        """快速建立 Treeview"""
        tree = ttk.Treeview(parent, columns=columns, show="headings")
        for c in columns:
            tree.heading(c, text=c)
            tree.column(c, width=100, anchor="center")
        tree.pack(fill="both", expand=True, padx=10, pady=10)
        return tree

    def _refresh_tree(self, tree, data_list):
        """重新整理 Treeview 資料"""
        tree.delete(*tree.get_children())
        for row in data_list:
            tree.insert("", "end", values=row)

# 對外接口函式
def run_in_frame(parent_frame):
    return IATFCoreUI(parent_frame)
