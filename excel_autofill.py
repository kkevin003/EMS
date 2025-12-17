# 檔案位置：modules/office/excel_autofill.py
# -*- coding: utf-8 -*-
# AutoFill Excel Tool (Enterprise Integrated Version)
# 修正重點：
# 1. 視窗層級修復：使用 transient 確保子視窗永遠浮於主視窗之上。
# 2. 檢視模板修復：移除 50 行限制，顯示完整內容。
# 3. 功能完整保留：包含預覽、日誌、清除、SN 設定、批次處理等所有功能。

# ==============================================================================
# 模組導入區 (Module Imports)
# ==============================================================================
import os              # 用於處理作業系統路徑、檔案檢查、開啟資料夾
import re              # 正規表達式模組，用於 SN 提取與字串處理
import threading       # 多執行緒模組，用於執行耗時的批次處理以免卡死介面
import time            # 時間處理模組，用於計算耗時與執行延遲
import shutil          # 檔案操作模組，用於檔案複製與移動
import tkinter as tk   # Python 內建 GUI 函式庫 (標準元件)
import tkinter.font as tkFont # 字型處理模組
from tkinter import filedialog, messagebox, ttk, simpledialog # GUI 進階元件
from datetime import datetime # 日期時間物件
import pandas as pd    # 強大的資料處理庫，用於讀取與操作 Excel 總表數據
import openpyxl        # 用於讀取 Excel 模板結構 (不依賴 Excel 程式)
from openpyxl.utils import get_column_letter # 用於轉換 Excel 欄位 (如 1->A)

# 嘗試匯入外部依賴，若無則提示
try:
    import xlwings as xw   # 用於操控 Excel 應用程式 (保留原始格式的核心)
    from fuzzywuzzy import fuzz # 用於字串模糊比對 (Fuzzy Matching)
except ImportError:
    print("警告: 缺少 xlwings 或 fuzzywuzzy，部分自動化功能將無法使用")

# ==============================================================================
# 主應用程式類別 (Main Application Class)
# ==============================================================================
class AutoFillApp:
    def __init__(self, parent_root=None):
        """
        初始化應用程式
        :param parent_root: 若由主系統呼叫，傳入主視窗物件；若獨立執行則為 None
        """
        self.parent = parent_root # 儲存父視窗引用

        if parent_root:
            self.root = tk.Toplevel(parent_root) # 建立子視窗
            self.root.title("Excel 自動填寫神器 (AutoFill Pro Ultimate)")
            
            # 【視窗層級修復】
            # transient: 告訴視窗管理器這個視窗是 parent_root 的工具視窗
            # 效果：它會永遠浮在 parent_root 上面，且不會在工作列出現兩個圖示
            self.root.transient(parent_root) 
            self.root.lift()       # 提升到最上層
            self.root.focus_force() # 強制取得焦點
        else:
            self.root = tk.Tk() # 獨立啟動時建立主視窗
            self.root.title("Excel 自動填寫神器 (AutoFill Pro Ultimate)")

        self.root.geometry("1300x850") # 設定視窗初始大小

        # --- 核心資料變數初始化 ---
        self.df = None                 # 儲存載入的總表資料 (Pandas DataFrame)
        self.template_path = None      # 儲存模板檔案的絕對路徑
        self.output_dir = None         # 儲存輸出資料夾的路徑
        self.excel_path = None         # 儲存總表檔案的路徑
        
        # --- 進度控制變數 ---
        self.progress_window = None    # 進度視窗物件
        self.progress_bar = None       # 進度條元件
        self.pause_flag = False        # 暫停旗標 (True 表示暫停)
        self.stop_flag = False         # 停止旗標 (True 表示停止)
        self.progress_var = None       # 進度條變數 (DoubleVar)
        self.completed_label = None    # 完成數量顯示標籤
        self.time_label = None         # 時間顯示標籤
        self.animation_label = None    # 動畫文字標籤
        self.animation_id = None       # 動畫排程 ID
        self.start_time = None         # 批次處理開始時間
        self.processed_count = 0       # 已處理數量計數
        self.total_count = 0           # 總數量
        self.avg_time_per_item = 0     # 平均單項耗時
        
        # --- 模板解析與邏輯變數 ---
        self.item_rows = {}            # 模板解析結果 {行號: (檢驗項目, 檢驗方式, ...)}
        self.fill_vars = {}            # 儲存每個項目的「是否填值」勾選狀態 (BooleanVar)
        self.pass_vars = {}            # 儲存每個項目的「預設 PASS」勾選狀態 (BooleanVar)
        self.method_vars = {}          # 儲存「檢驗方式」的篩選勾選狀態
        self.method_default_pass = {}  # 儲存「檢驗方式」的預設 PASS 設定
        self.all_methods = set()       # 儲存所有出現過的檢驗方式 (集合，不重複)
        self.manual_values = {}        # 儲存使用者手動指定的欄位映射覆蓋值 {項目名: 固定值}

        # --- UI 綁定變數 (使用 Tkinter Var 實現資料與介面綁定) ---
        self.order_number_var = tk.StringVar()         # 單號輸入框變數
        self.order_cell_var = tk.StringVar(value="A2") # 單號在模板中的儲存格位置 (預設 A2)
        
        self.sn_fillin_column_var = tk.StringVar()     # 選擇的 SN 來源欄位名稱
        self.sn_start_var = tk.StringVar(value="-12")  # SN 截取起始位置 (預設倒數第 12 位)
        self.sn_length_var = tk.StringVar(value="12")  # SN 截取長度 (預設 12 碼)
        self.sn_extract_mode = tk.StringVar(value="位置截取") # SN 提取模式 (位置/純數字/分隔符)
        
        # --- 選項開關變數 ---
        self.no_order_var = tk.BooleanVar(value=False)       # 是否啟用「無單號模式」
        self.single_record_var = tk.BooleanVar(value=False)  # 是否啟用「單筆資料模式」
        self.filename_format = tk.StringVar(value="order-template-sn") # 輸出檔名格式選擇
        self.enable_naming_rule = tk.BooleanVar(value=True)  # 是否啟用命名規則
        self.overwrite_files = tk.BooleanVar(value=False)    # 是否覆蓋同名檔案
        self.custom_filename_format = tk.StringVar(value="{order}-{idx}_{template}_{sn}.xlsx") # 自訂檔名格式
        self.sheet_selector_var = tk.StringVar()             # 選擇的工作表名稱
        self.filename_preview_var = tk.StringVar()           # 檔名預覽變數
        
        # --- 正規化與比對設定變數 ---
        self.fuzzy_cutoff = tk.DoubleVar(value=0.7)          # 模糊比對閾值 (0.0 - 1.0)
        self.show_all_var = tk.BooleanVar(value=True)        # Treeview 是否顯示所有項目
        self.chk_default = tk.BooleanVar(value=True)         # 正規化：忽略括號與空白
        self.chk_symbol = tk.BooleanVar(value=False)         # 正規化：移除特殊符號
        self.chk_chinese = tk.BooleanVar(value=False)        # 正規化：只保留中文
        self.chk_custom = tk.BooleanVar(value=True)          # 正規化：啟用自訂排除關鍵字
        self.custom_normalize_patterns = tk.StringVar(value="sn, serial, number") # 自訂排除關鍵字預設值
        
        # --- SN 別名設定 (用於自動識別 SN 欄位) ---
        self.sn_alias_default = "sn,s/n,serialnumber,serialno,serial#,productserialnumber,產品編號,序號"
        self.sn_alias_text = tk.Text() # 使用 Text 元件儲存較長的字串
        self.current_sn_aliases = self.sn_alias_default # 初始化預設值

        # --- 日誌容器 ---
        self.action_log = []           # 操作日誌列表
        self.matched_items_log = []    # 匹配成功日誌
        self.unmatched_log = []        # 匹配失敗日誌

        # --- 初始化介面與事件 ---
        self.build_ui()       # 呼叫函式建構 GUI 介面
        self.bind_shortcuts() # 綁定鍵盤快捷鍵

        # 確保視窗關閉時釋放資源 (如 Excel 進程)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        
        # 監聽單號變數變更，即時更新預覽
        self.order_number_var.trace_add("write", lambda *args: self.update_sn_preview())

    def on_close(self):
        """關閉視窗時的清理動作"""
        self.stop_batch() # 停止所有執行中的任務
        self.cleanup_excel_instances() # 嘗試清理殘留的 Excel 進程
        self.root.destroy() # 銷毀視窗

    def bind_shortcuts(self):
        """綁定常用功能的鍵盤快捷鍵"""
        self.root.bind("<Control-l>", lambda e: self.load_excel())    # Ctrl+L 載入總表
        self.root.bind("<Control-t>", lambda e: self.load_template()) # Ctrl+T 載入模板
        self.root.bind("<Control-r>", lambda e: self.run_batch_threaded()) # Ctrl+R 執行批次

    # ==========================================================================
    # UI 建構區塊 (Layout Construction)
    # ==========================================================================
    def build_ui(self):
        """主介面佈局建構函式"""
        # 1. 頂部狀態列
        status_frame = tk.Frame(self.root)
        status_frame.pack(side=tk.TOP, fill=tk.X, padx=10, pady=5)
        self.status_label = tk.Label(status_frame, text="準備就緒 - 請先載入總表與模板", fg="blue", font=("Arial", 10, "bold"))
        self.status_label.pack(side=tk.LEFT)

        # 2. 主分割區 (使用 PanedWindow)
        # 使用 sashwidth (小寫) 設定分割條寬度
        paned = tk.PanedWindow(self.root, orient=tk.HORIZONTAL, sashwidth=5)
        paned.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # 建立三個主要面板 Frame
        left_frame = tk.Frame(paned)
        center_frame = tk.Frame(paned)
        right_frame = tk.Frame(paned)

        # 將面板加入分割視窗
        paned.add(left_frame, width=320)   # 左側設定區
        paned.add(center_frame, width=600) # 中間預覽區 (加大)
        paned.add(right_frame, width=350)  # 右側執行區

        # 分別填充三個面板的內容
        self.setup_left_panel(left_frame)
        self.setup_center_panel(center_frame)
        self.setup_right_panel(right_frame)
        self.setup_top_menu() # 建構頂部選單

    def setup_top_menu(self):
        """建構頂部下拉選單"""
        menubar = tk.Menu(self.root)
        
        # 建立「進階設定」選單
        setting_menu = tk.Menu(menubar, tearoff=0)
        setting_menu.add_command(label="🔍 欄位對應預覽", command=self.show_preview_mapping)
        setting_menu.add_command(label="🧩 自訂比對規則", command=self.open_match_settings)
        setting_menu.add_command(label="🧪 比對測試工具", command=self.open_match_test_tool)
        setting_menu.add_command(label="🔧 SN 同義字設置", command=self.open_sn_alias_editor)
        setting_menu.add_command(label="🧬 SN 同義詞診斷工具", command=self.debug_sn_check)
        
        menubar.add_cascade(label="⚙ 設置", menu=setting_menu)
        self.root.config(menu=menubar)

    # ================= UI 面板建構細節 =================

    def setup_left_panel(self, frame):
        """
        左側面板：檔案載入、模板選擇與日誌顯示 (UI 強制等寬對齊版)
        使用 Grid + Uniform 確保左右按鈕寬度完全一致，不受文字長短影響。
        """
        
        # 定義一個輔助函式來快速建立「強制等寬」的雙按鈕列
        def create_dual_btn_row(parent, txt1, cmd1, txt2, cmd2):
            row_frame = tk.Frame(parent)
            row_frame.pack(fill=tk.X, pady=2)
            # 關鍵：uniform="group1" 強制兩欄寬度物理相等 (50%/50%)
            row_frame.columnconfigure(0, weight=1, uniform="group1")
            row_frame.columnconfigure(1, weight=1, uniform="group1")
            
            b1 = tk.Button(row_frame, text=txt1, command=cmd1)
            b1.grid(row=0, column=0, sticky="ew", padx=2)
            
            b2 = tk.Button(row_frame, text=txt2, command=cmd2)
            b2.grid(row=0, column=1, sticky="ew", padx=2)
            return b1, b2

        # --- 群組 1：檔案操作 ---
        grp_file = ttk.LabelFrame(frame, text="1. 檔案載入", padding=5)
        grp_file.pack(fill=tk.X, padx=5, pady=5)

        # 1. 載入總表 / 清除總表
        create_dual_btn_row(grp_file, "📂 載入總表", self.load_excel, "清除總表", self.clear_data)
        
        self.data_label = tk.Label(grp_file, text="未選擇數據總表", fg="gray", anchor="w", justify="left")
        self.data_label.pack(fill=tk.X, padx=5, pady=(0, 5))

        # 2. 載入模板 / 清除模板
        create_dual_btn_row(grp_file, "📄 載入模板", self.load_template, "清除模板", self.clear_template)
        
        self.template_label = tk.Label(grp_file, text="未選擇模板", fg="gray", anchor="w", justify="left")
        self.template_label.pack(fill=tk.X, padx=5, pady=(0, 5))

        # 3. 工作表選擇 (單獨一列)
        tk.Label(grp_file, text="選擇工作表 (Sheet):").pack(anchor="w", padx=5)
        self.sheet_selector_menu = ttk.Combobox(grp_file, textvariable=self.sheet_selector_var, state="readonly")
        self.sheet_selector_menu.pack(fill=tk.X, padx=5, pady=2)
        self.sheet_selector_menu.bind("<<ComboboxSelected>>", self.on_sheet_change)

        # 4. 檢視模板 / 欄位對照表
        create_dual_btn_row(grp_file, "檢視模板", self.view_template, "欄位對照表", self.show_preview_mapping)

        # 5. 輸出資料夾 / 開啟資料夾
        # 這裡不使用輔助函式，因為我們需要捕捉 btn2 (open_dir_btn) 來控制狀態
        row_out = tk.Frame(grp_file)
        row_out.pack(fill=tk.X, pady=2)
        row_out.columnconfigure(0, weight=1, uniform="group1")
        row_out.columnconfigure(1, weight=1, uniform="group1")
        
        tk.Button(row_out, text="📂 輸出資料夾", command=self.choose_output_dir).grid(row=0, column=0, sticky="ew", padx=2)
        self.open_dir_btn = tk.Button(row_out, text="開啟資料夾", command=self.open_output_dir, state=tk.DISABLED)
        self.open_dir_btn.grid(row=0, column=1, sticky="ew", padx=2)
        
        self.output_dir_label = tk.Label(grp_file, text="未選擇輸出資料夾", fg="gray")
        self.output_dir_label.pack(anchor="w", padx=5)

        # --- 群組 2：系統日誌 ---
        grp_log_frame = ttk.LabelFrame(frame, text="系統日誌 (Log)", padding=5)
        grp_log_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # 6. 匹配紀錄 / 清除 LOG
        create_dual_btn_row(grp_log_frame, "匹配紀錄", self.show_log, "清除 LOG", self.clear_log)

        # 7. 操作紀錄 / 一鍵清除
        create_dual_btn_row(grp_log_frame, "操作紀錄", self.show_action_log, "一鍵清除", self.clear_all)
        
        # 8. 日誌顯示區
        self.log_text = tk.Text(grp_log_frame, height=10, bg="#222", fg="#0f0", font=("Consolas", 9))
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, pady=5)
        
        scrollbar = tk.Scrollbar(grp_log_frame, command=self.log_text.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y, pady=5)
        self.log_text.config(yscrollcommand=scrollbar.set)
        
        
    def setup_center_panel(self, frame):
        """中間面板：檢驗項目 TreeView 與預覽"""
        lbl = tk.Label(frame, text="2. 模板項目解析與設定 (勾選要填入的項目)", font=("Arial", 10, "bold"))
        lbl.pack(pady=5)

        # Treeview 設定
        cols = ("檢驗項目", "檢驗方式", "填值", "預設PASS")
        self.tree = ttk.Treeview(frame, columns=cols, show='headings', selectmode='browse')
        
        # 設定欄位標題與寬度
        self.tree.heading("檢驗項目", text="檢驗項目")
        self.tree.heading("檢驗方式", text="檢驗方式")
        self.tree.heading("填值", text="填值")
        self.tree.heading("預設PASS", text="預設PASS")
        
        self.tree.column("檢驗項目", width=220, anchor="w")
        self.tree.column("檢驗方式", width=120, anchor="center")
        self.tree.column("填值", width=50, anchor="center")
        self.tree.column("預設PASS", width=100, anchor="center")
        
        # 加上捲軸
        vsb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        hsb.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(fill=tk.BOTH, expand=True, padx=5)
        
        # 綁定點擊事件 (用於切換勾選狀態)
        self.tree.bind("<ButtonRelease-1>", self.toggle_tree_cell)
        # 綁定右鍵選單
        self.setup_tree_right_click()

        # 底部控制：顯示全部開關
        ctrl_frame = tk.Frame(frame)
        ctrl_frame.pack(fill=tk.X, padx=5, pady=5)
        tk.Checkbutton(ctrl_frame, text="顯示全部項目 (取消以套用篩選)", variable=self.show_all_var, command=self.refresh_tree).pack(side=tk.RIGHT)

    def setup_right_panel(self, frame):
        """右側面板：方法篩選、SN、執行"""
        
        # --- 群組 1：檢驗方式篩選區 (包含方法勾選與預設PASS) ---
        grp_method = ttk.LabelFrame(frame, text="檢驗方式篩選 & 預設PASS", padding=5)
        grp_method.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # 建立 canvas 實現捲動功能
        canvas = tk.Canvas(grp_method, height=150)
        scrollbar = ttk.Scrollbar(grp_method, orient="vertical", command=canvas.yview)
        self.method_scroll_frame = tk.Frame(canvas)
        
        self.method_scroll_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.method_scroll_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # --- 群組 2：SN 提取規則 ---
        grp_sn = ttk.LabelFrame(frame, text="3. SN 提取規則", padding=5)
        grp_sn.pack(fill=tk.X, padx=5, pady=5)

        tk.Label(grp_sn, text="提取模式:").pack(anchor="w")
        modes = ["位置截取", "純數字片段", "以 - 拆分取末段"]
        ttk.Combobox(grp_sn, textvariable=self.sn_extract_mode, values=modes, state="readonly").pack(fill=tk.X)

        tk.Label(grp_sn, text="SN 來源欄位 (總表):").pack(anchor="w")
        self.sn_fillin_menu = ttk.Combobox(grp_sn, textvariable=self.sn_fillin_column_var, state="readonly")
        self.sn_fillin_menu.pack(fill=tk.X)
        self.sn_fillin_menu.bind("<<ComboboxSelected>>", lambda e: self.update_sn_preview())

        f_idx = tk.Frame(grp_sn)
        f_idx.pack(fill=tk.X, pady=2)
        tk.Label(f_idx, text="起始:").pack(side=tk.LEFT)
        tk.Entry(f_idx, textvariable=self.sn_start_var, width=5).pack(side=tk.LEFT, padx=2)
        tk.Label(f_idx, text="長度:").pack(side=tk.LEFT)
        tk.Entry(f_idx, textvariable=self.sn_length_var, width=5).pack(side=tk.LEFT, padx=2)
        
        tk.Label(grp_sn, text="預覽: ", fg="gray").pack(anchor="w")
        self.sn_preview_label = tk.Label(grp_sn, text="--", fg="blue", font=("Consolas", 10, "bold"))
        self.sn_preview_label.pack(anchor="w")

        # 綁定變數觸發更新
        for v in [self.sn_start_var, self.sn_length_var, self.sn_extract_mode]:
            v.trace_add("write", lambda *a: self.update_sn_preview())

        # --- 群組 3：命名與單號設定 ---
        grp_ord = ttk.LabelFrame(frame, text="4. 命名與單號", padding=5)
        grp_ord.pack(fill=tk.X, padx=5, pady=5)

        tk.Label(grp_ord, text="單號開頭:").pack(anchor="w")
        tk.Entry(grp_ord, textvariable=self.order_number_var).pack(fill=tk.X)
        
        tk.Label(grp_ord, text="填入儲存格 (如 A2):").pack(anchor="w")
        tk.Entry(grp_ord, textvariable=self.order_cell_var).pack(fill=tk.X)

        tk.Checkbutton(grp_ord, text="單筆資料 (不加序號)", variable=self.single_record_var).pack(anchor="w")
        tk.Checkbutton(grp_ord, text="無單號模式", variable=self.no_order_var).pack(anchor="w")
        tk.Checkbutton(grp_ord, text="避免覆蓋檔案", variable=self.overwrite_files).pack(anchor="w")

        tk.Label(grp_ord, text="檔名預覽:", fg="gray").pack(anchor="w", pady=(5,0))
        self.filename_preview_text = tk.Label(grp_ord, text="--", fg="brown", wraplength=280, justify="left")
        self.filename_preview_text.pack(anchor="w")

        self.order_number_var.trace_add("write", lambda *a: self.update_sn_preview())

        # 執行按鈕
        self.run_btn = tk.Button(frame, text="🚀 開始批次執行", command=self.run_batch_threaded, 
                                 bg="#4CAF50", fg="white", font=("Arial", 12, "bold"), height=2)
        self.run_btn.pack(pady=15, padx=10, anchor="w", fill=tk.X)

    # ==========================================================================
    # 核心邏輯 (Logic Implementation)
    # ==========================================================================

    def append_log(self, msg, max_lines=1000):
        """新增日誌訊息，並顯示在介面上"""
        ts = datetime.now().strftime("%H:%M:%S")
        full_msg = f"[{ts}] {msg}"
        print(full_msg)
        self.action_log.append(full_msg)
        if hasattr(self, "log_text") and self.log_text:
            try:
                self.log_text.insert("end", full_msg + "\n")
                self.log_text.see("end")
                if int(self.log_text.index("end-1c").split(".")[0]) > max_lines:
                    self.log_text.delete("1.0", "2.0")
            except Exception as e:
                print(f"GUI log error: {e}")

    def log_action(self, msg):
        """記錄使用者操作"""
        self.append_log(f"[操作] {msg}")

    def update_status(self, text, color="black"):
        """更新頂部狀態列文字與顏色"""
        if hasattr(self, 'status_label') and self.status_label.winfo_exists():
            self.status_label.config(text=text, fg=color)

    # ==========================================================================
    # 缺失功能的完整補完 (The Missing Links - Fully Restored)
    # ==========================================================================

    def clear_data(self):
        """清除載入的總表資料，重置相關介面"""
        self.df = None
        self.data_label.config(text="未選擇數據總表", fg="gray")
        self.run_btn.config(state=tk.DISABLED)
        self.update_sn_preview()
        self.log_action("清除數據總表")

    def clear_template(self):
        """清除載入的模板，清空 TreeView 與方法篩選"""
        self.template_path = None
        self.template_label.config(text="未選擇模板", fg="gray")
        self.item_rows.clear()
        self.method_vars.clear()
        self.fill_vars.clear()
        self.pass_vars.clear()
        self.tree.delete(*self.tree.get_children())
        # 清除右側方法 checkbox
        for widget in self.method_scroll_frame.winfo_children():
            widget.destroy()
        self.log_action("清除模板")

    def clear_all(self):
        """一鍵清除所有設定與資料"""
        self.clear_data()
        self.clear_template()
        self.order_number_var.set("")
        self.sn_fillin_column_var.set("")
        self.filename_preview_text.config(text="--")
        self.log_action("一鍵清除所有設置")

    def clear_log(self):
        """清除系統日誌與匹配紀錄"""
        self.action_log = []
        self.log_text.delete("1.0", tk.END)
        self.matched_items_log = []
        self.unmatched_log = []
        messagebox.showinfo("已清除", "日誌紀錄已清除！")

    def show_log(self):
        """顯示匹配成功與失敗的日誌視窗"""
        win = tk.Toplevel(self.root)
        win.title("匹配結果 Log")
        win.geometry("750x500")
        # 讓日誌視窗浮在工具視窗上
        win.transient(self.root)
        
        btn_frame = tk.Frame(win)
        btn_frame.pack(fill=tk.X, pady=5)
        
        log_type = tk.StringVar(value="matched")
        
        def switch_view():
            logbox.delete("1.0", tk.END)
            if log_type.get() == "matched":
                content = "\n".join(self.matched_items_log)
            else:
                content = "\n".join(self.unmatched_log)
            logbox.insert(tk.END, content or "（無紀錄）")
            
        tk.Radiobutton(btn_frame, text="✅ 匹配成功", variable=log_type, value="matched", command=switch_view).pack(side=tk.LEFT, padx=10)
        tk.Radiobutton(btn_frame, text="❌ 匹配失敗", variable=log_type, value="unmatched", command=switch_view).pack(side=tk.LEFT)
        
        log_frame = tk.Frame(win)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        logbox = tk.Text(log_frame, wrap="word")
        logbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        sb = tk.Scrollbar(log_frame, command=logbox.yview)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        logbox.config(yscrollcommand=sb.set)
        
        switch_view() # 初始顯示
        tk.Button(win, text="關閉", command=win.destroy).pack(pady=10)

    def show_action_log(self):
        """顯示詳細操作日誌視窗"""
        win = tk.Toplevel(self.root)
        win.title("完整操作紀錄")
        win.geometry("600x400")
        win.transient(self.root) # 視窗層級修正
        
        text = tk.Text(win, wrap="word")
        text.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        text.insert("1.0", "\n".join(self.action_log) or "目前尚無紀錄")
        text.config(state=tk.DISABLED) # 唯讀
        tk.Button(win, text="關閉", command=win.destroy).pack(pady=10)

    # ---------------- 檔案載入與解析 ----------------

    def load_excel(self):
        """載入 Excel 總表，讀取資料"""
        file_path = filedialog.askopenfilename(title="選擇數據總表 Excel", filetypes=[("Excel Files", "*.xlsx *.xls")])
        if not file_path: return
        try:
            self.df = pd.read_excel(file_path, dtype=str).fillna("")
            self.excel_path = file_path
            self.data_label.config(text=f"已載入：{os.path.basename(file_path)}", fg="green")
            self.update_sn_fillin_dropdown()
            self.update_sn_preview()
            self.update_status(f"✅ 已載入總表，共 {len(self.df)} 筆資料", color="green")
            self.run_btn.config(state=tk.NORMAL)
            self.log_action(f"載入數據總表：{os.path.basename(file_path)}")
            messagebox.showinfo("完成", "數據總表載入完成！")
            self.append_log("📄 數據總表載入完成")
        except Exception as e:
            self.update_status("❌ 總表載入失敗", color="red")
            messagebox.showerror("錯誤", f"載入 Excel 檔案失敗：\n{e}")

    def load_template(self):
        """載入 Excel 模板，讀取結構"""
        path = filedialog.askopenfilename(title="選擇 Excel 模板檔", filetypes=[("Excel Files", "*.xlsx *.xlsm")])
        if not path: return
        try:
            self.template_path = path
            self.template_label.config(text=f"已載入：{os.path.basename(path)}", fg="green")
            
            wb = openpyxl.load_workbook(path, read_only=True)
            sheets = wb.sheetnames
            wb.close()
            
            self.sheet_selector_menu['values'] = sheets
            if "檢驗規格確認" in sheets:
                self.sheet_selector_menu.set("檢驗規格確認")
            else:
                self.sheet_selector_menu.current(0)
            
            if self.parse_template():
                self.append_log(f"✅ 載入模板成功：{path}")
                messagebox.showinfo("成功", "模板載入並解析完成！")
        except Exception as e:
            self.update_status("❌ 模板載入失敗", color="red")
            messagebox.showerror("錯誤", f"無法讀取模板：\n{e}")

    def parse_template(self):
        """解析模板中的檢驗項目，更新 TreeView 與方法篩選"""
        sheet_name = self.sheet_selector_var.get()
        if not self.template_path or not sheet_name: return False

        try:
            wb = openpyxl.load_workbook(self.template_path, data_only=True)
            ws = wb[sheet_name]
            
            self.item_rows = {}
            self.all_methods = set()
            self.fill_vars = {}
            self.pass_vars = {}

            # 解析邏輯：從第 20 行掃描到 200 行
            for row in range(20, 200): 
                item_val = ws.cell(row=row, column=2).value
                method_val = ws.cell(row=row, column=8).value
                
                if not item_val: continue
                item_str = str(item_val).strip()
                method_str = str(method_val).strip() if method_val else ""
                norm_item = self.normalize_string(item_str)
                
                is_sn = norm_item == "sn"
                is_default_method = method_str in ["目視", "檢具", "檢查", "量測"]
                
                # 排除標題列
                if norm_item in ["檢驗項目", "日期"] and not is_sn: continue
                
                self.item_rows[row] = (item_str, method_str, "")
                self.all_methods.add(method_str)
                
                if method_str not in self.method_vars:
                    self.method_vars[method_str] = tk.BooleanVar(value=bool(method_str.strip()))
                if method_str not in self.method_default_pass:
                    self.method_default_pass[method_str] = tk.BooleanVar(value=is_default_method)
                    
                self.fill_vars[row] = tk.BooleanVar(value=is_sn or bool(method_str.strip()))
                self.pass_vars[row] = tk.BooleanVar(value=is_default_method)

            wb.close()
            self.refresh_tree()
            self.update_method_checkboxes() 
            self.append_log(f"解析完成，共找到 {len(self.item_rows)} 個檢驗項目")
            return True

        except Exception as e:
            self.append_log(f"解析模板錯誤：{e}")
            return False

    def update_method_checkboxes(self):
        """更新右側的方法篩選區 (包含方法與預設 PASS)"""
        for widget in self.method_scroll_frame.winfo_children():
            widget.destroy()
            
        self.method_vars = {}
        self.method_default_pass = {}
        
        hdr = tk.Frame(self.method_scroll_frame)
        hdr.pack(fill=tk.X)
        tk.Label(hdr, text="方法", width=12, anchor="w", font=("Arial", 9, "bold")).pack(side=tk.LEFT)
        tk.Label(hdr, text="預設PASS", width=10, font=("Arial", 9, "bold")).pack(side=tk.LEFT)

        for m in sorted(list(self.all_methods)):
            if not m: continue
            
            row = tk.Frame(self.method_scroll_frame)
            row.pack(fill=tk.X, pady=2)
            
            var_filter = tk.BooleanVar(value=True)
            self.method_vars[m] = var_filter
            # 寬度設定於此，不使用 pack 的 width
            tk.Checkbutton(row, text=m, variable=var_filter, command=self.refresh_tree, width=15, anchor="w").pack(side=tk.LEFT)
            
            var_pass = tk.BooleanVar(value=(m in ["目視", "檢具"]))
            self.method_default_pass[m] = var_pass
            tk.Checkbutton(row, variable=var_pass, command=lambda meth=m: self.apply_method_pass(meth)).pack(side=tk.LEFT, padx=10)

    def apply_method_pass(self, method):
        """將某種檢驗方式的所有項目，統一設為 PASS"""
        is_pass = self.method_default_pass[method].get()
        for row_id, (item, m, _) in self.item_rows.items():
            if m == method:
                self.pass_vars[row_id].set(is_pass)
        self.refresh_tree()

    def refresh_tree(self):
        """更新 TreeView 列表，根據篩選條件顯示"""
        self.tree.delete(*self.tree.get_children())
        show_all = self.show_all_var.get()
        
        for row_id, (item, method, _) in self.item_rows.items():
            is_checked = True
            if method in self.method_vars:
                is_checked = self.method_vars[method].get()
                
            if not show_all and not is_checked: continue

            fill = "✔" if self.fill_vars[row_id].get() else ""
            auto_pass = "✔" if self.pass_vars[row_id].get() else ""
            self.tree.insert("", "end", values=(item, method, fill, auto_pass), tags=(str(row_id),))

    def on_sheet_change(self, event):
        """當使用者切換工作表時，重新解析"""
        sheet = self.sheet_selector_var.get()
        self.append_log(f"📄 使用者切換工作表為：{sheet}")
        if self.parse_template():
            pass
        else:
            self.append_log("⚠️ 模板解析失敗，請確認模板內容與工作表名稱。")

    def toggle_tree_cell(self, event):
        """點擊 TreeView 切換勾選狀態 (填值 / PASS)"""
        region = self.tree.identify("region", event.x, event.y)
        if region != "cell": return
        row = self.tree.identify_row(event.y)
        col = self.tree.identify_column(event.x)
        if not row: return
        
        tags = self.tree.item(row, "tags")
        if not tags: return
        row_id = int(tags[0])
        col_idx = int(col.replace('#', ''))
        
        if col_idx == 3: # 填值
            var = self.fill_vars[row_id]
            var.set(not var.get())
        elif col_idx == 4: # PASS
            var = self.pass_vars[row_id]
            var.set(not var.get())
        self.refresh_tree()

    def setup_tree_right_click(self):
        """設定右鍵選單功能"""
        menu = tk.Menu(self.root, tearoff=0)
        menu.add_command(label="全部填值✔", command=lambda: self.set_all_check(True, "fill"))
        menu.add_command(label="全部不填值", command=lambda: self.set_all_check(False, "fill"))
        menu.add_separator()
        menu.add_command(label="全部PASS✔", command=lambda: self.set_all_check(True, "pass"))
        menu.add_command(label="全部不PASS", command=lambda: self.set_all_check(False, "pass"))
        
        def show_menu(event):
            menu.post(event.x_root, event.y_root)
        self.tree.bind("<Button-3>", show_menu)

    def set_all_check(self, state, check_type):
        """批次設定所有項目的勾選狀態"""
        vars_dict = self.fill_vars if check_type == "fill" else self.pass_vars
        for var in vars_dict.values():
            var.set(state)
        self.refresh_tree()

    # ================= SN 相關邏輯 =================
    
    def normalize_string(self, s):
        """字串正規化與 SN 判斷"""
        if not s: return ""
        try:
            s = str(s).strip().lower()
            sn_text = self.current_sn_aliases
            sn_aliases = [x.strip() for x in sn_text.split(',') if x.strip()]
            cleaned = re.sub(r'[^\w]', '', s)
            for alias in sn_aliases:
                if alias and alias in cleaned:
                    return "sn"
            if self.chk_default.get():
                s = re.sub(r'[()（）\[\]{}]', '', s)
                s = re.sub(r'\s+', '', s)
            if self.chk_symbol.get():
                s = re.sub(r'[^\w]', '', s)
            if self.chk_chinese.get():
                s = re.sub(r'[^\u4e00-\u9fa5]', '', s)
            if self.chk_custom.get():
                patterns = self.custom_normalize_patterns.get().split(',')
                for p in patterns:
                    s = s.replace(p.strip().lower(), '')
            return s
        except Exception as e:
            print(f"❌ normalize_string() 錯誤：{e}")
            return ""

    def extract_sn(self, serial_number):
        """根據設定模式，從原始字串中截取 SN"""
        if not isinstance(serial_number, str): return serial_number
        mode = self.sn_extract_mode.get()
        try:
            if mode == "位置截取":
                start = int(self.sn_start_var.get())
                length = int(self.sn_length_var.get())
                if start < 0: start = len(serial_number) + start
                return serial_number[start:start+length]
            elif mode == "純數字片段":
                matches = re.findall(r'\d+', serial_number)
                return max(matches, key=len) if matches else serial_number
            elif mode == "以 - 拆分取末段":
                return serial_number.split("-")[-1]
        except:
            return serial_number
        return serial_number

    def update_sn_fillin_dropdown(self):
        """自動偵測 SN 欄位並更新下拉選單"""
        if self.df is not None and not self.df.empty:
            options = list(self.df.columns)
            self.sn_fillin_menu["values"] = options
            if options:
                self.sn_fillin_column_var.set(options[0])
                self.update_sn_preview()

    def update_sn_preview(self):
        """更新 SN 預覽與檔名預覽標籤"""
        if self.df is None or self.df.empty: return
        try:
            sn_col = self.sn_fillin_column_var.get()
            if sn_col not in self.df.columns: return
            sn_value = str(self.df.iloc[0][sn_col])
            extracted_sn = self.extract_sn(sn_value)
            base_order = self.order_number_var.get().strip()
            template_name = os.path.splitext(os.path.basename(self.template_path))[0] if self.template_path else "template"
            date_str = datetime.now().strftime("%Y%m%d")
            
            if self.enable_naming_rule.get():
                fmt = self.filename_format.get()
                if fmt == "sn-order":
                    if self.single_record_var.get():
                        preview = f"{extracted_sn}_{base_order}.xlsx" if not self.no_order_var.get() else f"{extracted_sn}.xlsx"
                    else:
                        preview = f"{extracted_sn}_{base_order}-1.xlsx" if not self.no_order_var.get() else f"{extracted_sn}-1.xlsx"
                elif fmt == "template-sn-date":
                    preview = f"{template_name}_{extracted_sn}_{date_str}.xlsx"
                else: # order-template-sn
                    if self.single_record_var.get():
                        preview = f"{base_order}_{template_name}_{extracted_sn}.xlsx" if not self.no_order_var.get() else f"{template_name}_{extracted_sn}.xlsx"
                    else:
                        preview = f"{base_order}-1_{template_name}_{extracted_sn}.xlsx" if not self.no_order_var.get() else f"1_{template_name}_{extracted_sn}.xlsx"
            else:
                preview = f"{template_name}_{extracted_sn}.xlsx"

            if hasattr(self, 'sn_preview_label') and self.sn_preview_label:
                self.sn_preview_label.config(text=extracted_sn)
            if hasattr(self, 'filename_preview_text') and self.filename_preview_text:
                self.filename_preview_text.config(text=preview)
        except Exception as e:
            print(f"更新預覽時發生錯誤：{e}")

    # ================= 功能視窗 (欄位預覽 / 測試工具 / SN別名) =================

    def show_preview_mapping(self):
        """顯示欄位對應預覽視窗"""
        if self.df is None or not self.item_rows:
            messagebox.showwarning("警告", "請先載入總表與模板")
            return
        
        win = tk.Toplevel(self.root)
        win.title("欄位對應預覽")
        win.geometry("1200x700")
        win.transient(self.root) # 視窗層級修正
        
        toolbar = tk.Frame(win)
        toolbar.pack(fill=tk.X, padx=5, pady=2)
        tk.Label(toolbar, text="預覽資料列：").pack(side=tk.LEFT)
        row_var = tk.StringVar()
        row_selector = ttk.Combobox(toolbar, textvariable=row_var, width=30, state="readonly")
        row_selector.pack(side=tk.LEFT, padx=5)

        def update_row_selector():
            options = []
            sn_col = self.sn_fillin_column_var.get()
            for idx, row in self.df.iterrows():
                preview = f"#{idx+1} - SN: {row[sn_col]}" if sn_col in row else f"#{idx+1}"
                options.append(preview)
            row_selector["values"] = options
            if options: row_selector.current(0)
        update_row_selector()

        tk.Label(toolbar, text="模糊比對閾值：").pack(side=tk.LEFT, padx=(20, 0))
        tk.Scale(toolbar, from_=0.1, to=1.0, resolution=0.1, orient=tk.HORIZONTAL, variable=self.fuzzy_cutoff, length=150, command=lambda _: refresh_preview()).pack(side=tk.LEFT, padx=5)

        filter_frame = tk.Frame(toolbar)
        filter_frame.pack(side=tk.RIGHT, padx=10)
        tk.Label(filter_frame, text="篩選：").pack(side=tk.LEFT)
        filter_var = tk.StringVar()
        filter_entry = tk.Entry(filter_frame, textvariable=filter_var, width=20)
        filter_entry.pack(side=tk.LEFT, padx=5)

        frame = ttk.Frame(win)
        frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        cols = ("項目", "檢驗方式", "目標儲存格", "來源欄位", "匹配類型", "預計填入值")
        tree = ttk.Treeview(frame, columns=cols, show="headings")
        widths = {"項目": 200, "檢驗方式": 80, "目標儲存格": 80, "來源欄位": 200, "匹配類型": 100, "預計填入值": 250}
        for c in cols:
            tree.heading(c, text=c)
            tree.column(c, width=widths.get(c, 150), anchor="center")
        
        vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(win, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        hsb.pack(side=tk.BOTTOM, fill=tk.X)

        tree.tag_configure("exact", foreground="green")
        tree.tag_configure("fuzzy", foreground="blue")
        tree.tag_configure("error", foreground="red")
        tree.tag_configure("pass", foreground="purple")
        tree.tag_configure("sn", foreground="orange")
        tree.tag_configure("order", foreground="brown")

        note_frame = ttk.Frame(win)
        note_frame.pack(fill=tk.X, padx=10, pady=5)
        notes = [("✅ 綠色：精準匹配", "green"), ("📍 藍色：模糊匹配", "blue"), ("❌ 紅色：未匹配", "red"), ("🟣 紫色：預設 PASS", "purple"), ("🟡 橙色：SN 欄位", "orange"), ("🟤 棕色：單號欄位", "brown")]
        for note, color in notes:
            ttk.Label(note_frame, text=note, foreground=color, font=("Arial", 9)).pack(side=tk.LEFT, padx=10)

        def setup_cell_editor(event):
            item = tree.focus()
            col = tree.identify_column(event.x)
            if col != '#6': return
            x, y, w, h = tree.bbox(item, col)
            val = tree.item(item)['values'][5]
            item_name = tree.item(item)['values'][0]
            entry = ttk.Entry(tree, width=30)
            entry.place(x=x, y=y, width=w, height=h)
            entry.insert(0, val)
            entry.select_range(0, tk.END)
            entry.focus()
            
            def save(event=None):
                self.manual_values[item_name] = entry.get()
                entry.destroy()
                refresh_preview()
            
            entry.bind('<Return>', save)
            entry.bind('<FocusOut>', save)
        tree.bind('<Double-1>', setup_cell_editor)

        def refresh_preview(*args):
            tree.delete(*tree.get_children())
            idx = row_selector.current()
            if idx < 0: return
            
            current_row = self.df.iloc[idx]
            mapping = self.simulate_column_mapping(current_row)
            filter_text = filter_var.get().lower()
            
            order_cell = self.order_cell_var.get() or "A2"
            tree.insert("", tk.END, values=("單號", "-", order_cell, "-", "✅ 指定儲存格", self.order_number_var.get()), tags=("order",))

            for row_id, (item, method, _) in self.item_rows.items():
                if not item: continue
                if filter_text and not any(filter_text in str(x).lower() for x in [item, method]): continue
                
                norm_item = self.normalize_string(item)
                df_col, target_cell = mapping.get(row_id, (None, None))
                
                status = ""
                tags = ()
                fill_val = ""
                
                if norm_item == "sn":
                    status = "✅ 使用 SN 欄位"
                    fill_val = self.extract_sn(str(current_row[df_col])) if df_col else "-"
                    tags = ("sn",)
                elif self.pass_vars.get(row_id, tk.BooleanVar()).get():
                    status = "✅ 預設 PASS"
                    fill_val = "PASS"
                    tags = ("pass",)
                elif df_col:
                    norm_col = self.normalize_string(df_col)
                    if norm_item == norm_col:
                        status = "✅ 精準匹配"
                        tags = ("exact",)
                    else:
                        status = "📍 模糊匹配"
                        tags = ("fuzzy",)
                    fill_val = str(current_row[df_col])
                else:
                    status = "❌ 未匹配"
                    fill_val = "-"
                    tags = ("error",)
                
                if item in self.manual_values: fill_val = self.manual_values[item]
                tree.insert("", tk.END, values=(item, method, target_cell, df_col or "-", status, fill_val), tags=tags)

        filter_var.trace("w", refresh_preview)
        row_selector.bind("<<ComboboxSelected>>", refresh_preview)
        refresh_preview()

    def simulate_column_mapping(self, row_data):
        mapping = {}
        norm = self.normalize_string
        df_cols = list(row_data.index)
        norm_df_cols = [norm(c) for c in df_cols]
        cutoff = self.fuzzy_cutoff.get()
        order_cell = self.order_cell_var.get().strip() or "A2"
        mapping[2] = (None, order_cell)
        
        for row_id, (item, method, _) in self.item_rows.items():
            if not item: continue
            norm_item = norm(item)
            target_cell = None
            df_col = None
            if norm_item == "sn":
                target_cell = f"F{row_id}"
                df_col = self.sn_fillin_column_var.get()
            elif norm_item == "單號": continue
            else:
                target_cell = f"M{row_id}"
                if self.pass_vars.get(row_id, tk.BooleanVar()).get():
                    mapping[row_id] = ("預設 PASS", target_cell)
                    continue
                best_ratio = 0
                for col, norm_col in zip(df_cols, norm_df_cols):
                    ratio = fuzz.ratio(norm_item, norm_col)
                    if ratio > best_ratio and ratio >= cutoff * 100:
                        best_ratio = ratio
                        df_col = col
            if norm_item != "單號":
                mapping[row_id] = (df_col, target_cell)
        return mapping

    def view_template(self):
        """開啟模板內容預覽 (表格化，無 50 行限制)"""
        if not self.template_path: 
            messagebox.showwarning("警告", "請先載入模板")
            return
        
        try:
            win = tk.Toplevel(self.root)
            win.title("檢視模板結構 (Raw View)")
            win.geometry("800x500")
            win.transient(self.root) # 視窗層級修正
            
            tree = ttk.Treeview(win, show="headings")
            wb = openpyxl.load_workbook(self.template_path, data_only=True)
            sheet_name = self.sheet_selector_var.get()
            ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
            
            max_cols = ws.max_column
            col_ids = [get_column_letter(c) for c in range(1, max_cols + 1)]
            tree["columns"] = col_ids
            for c in col_ids: 
                tree.heading(c, text=c)
                tree.column(c, width=100)
            
            tree.pack(fill=tk.BOTH, expand=True)
            
            # 【重要修正】不再限制 50 行，載入所有資料
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                tree.insert("", "end", values=[str(c) if c else "" for c in row])
                
        except Exception as e:
            messagebox.showerror("錯誤", f"預覽模板錯誤: {e}")

    def open_match_settings(self):
        win = tk.Toplevel(self.root)
        win.title("自訂比對規則")
        win.geometry("400x350")
        win.transient(self.root)
        tk.Label(win, text="模糊比對閾值:").pack(pady=5)
        tk.Scale(win, from_=0.1, to=1.0, resolution=0.1, orient=tk.HORIZONTAL, variable=self.fuzzy_cutoff).pack(fill=tk.X, padx=20)
        tk.Checkbutton(win, text="忽略符號與括號", variable=self.chk_default).pack(anchor="w", padx=20)
        tk.Checkbutton(win, text="移除特殊字元", variable=self.chk_symbol).pack(anchor="w", padx=20)
        tk.Checkbutton(win, text="僅保留中文", variable=self.chk_chinese).pack(anchor="w", padx=20)
        tk.Label(win, text="自訂排除關鍵字:").pack(pady=(10,0))
        tk.Entry(win, textvariable=self.custom_normalize_patterns).pack(fill=tk.X, padx=20)

    def open_match_test_tool(self):
        win = tk.Toplevel(self.root)
        win.title("比對測試工具")
        win.geometry("500x300")
        win.transient(self.root)
        tk.Label(win, text="字串 A:").pack(); e_a = tk.Entry(win, width=50); e_a.pack()
        tk.Label(win, text="字串 B:").pack(); e_b = tk.Entry(win, width=50); e_b.pack()
        lbl = tk.Label(win, text="結果: --", font=("Arial", 12)); lbl.pack(pady=20)
        def test():
            a = self.normalize_string(e_a.get())
            b = self.normalize_string(e_b.get())
            s = fuzz.ratio(a, b)
            lbl.config(text=f"相似度: {s}%")
        tk.Button(win, text="測試", command=test).pack()

    def open_sn_alias_editor(self):
        win = tk.Toplevel(self.root)
        win.title("SN 同義字設定")
        win.geometry("400x300")
        win.transient(self.root)
        txt = tk.Text(win, height=10)
        txt.pack(padx=10, pady=5)
        txt.insert("1.0", self.current_sn_aliases)
        def save():
            self.current_sn_aliases = txt.get("1.0", tk.END).strip()
            win.destroy()
            messagebox.showinfo("成功", "已更新")
        tk.Button(win, text="儲存", command=save).pack(pady=10)

    def debug_sn_check(self):
        """SN 診斷工具"""
        win = tk.Toplevel(self.root)
        win.title("SN 診斷工具")
        win.geometry("600x500")
        win.transient(self.root)
        txt = tk.Text(win)
        txt.pack(fill=tk.BOTH, expand=True)
        txt.insert(tk.END, f"當前 SN 別名設定:\n{self.current_sn_aliases}\n\n")
        txt.insert(tk.END, "掃描模板檢驗項目:\n")
        
        for rid, (item, _, _) in self.item_rows.items():
            norm = self.normalize_string(item)
            is_sn = "YES" if norm == "sn" else "NO"
            txt.insert(tk.END, f"Row {rid}: {item} -> {norm} [SN? {is_sn}]\n")

    # ================= 批次執行 =================

    def choose_output_dir(self):
        d = filedialog.askdirectory()
        if d:
            self.output_dir = d
            self.output_dir_label.config(text=d, fg="green")
            self.open_dir_btn.config(state=tk.NORMAL)

    def open_output_dir(self):
        if self.output_dir: os.startfile(self.output_dir)

    def run_batch_threaded(self):
        if not self.df is not None: 
            messagebox.showwarning("錯誤", "未載入總表")
            return
        if not self.template_path: 
            messagebox.showwarning("錯誤", "未載入模板")
            return
        if not self.output_dir: 
            messagebox.showwarning("錯誤", "未選擇輸出位置")
            return

        self.run_btn.config(state=tk.DISABLED)
        self.stop_flag = False
        self.pause_flag = False
        self.setup_progress_window("批次處理中", "準備開始處理...")
        threading.Thread(target=self.run_batch_with_merge_handling, daemon=True).start()

    def setup_progress_window(self, title, msg):
        self.cleanup_progress_window()
        self.progress_window = tk.Toplevel(self.root)
        self.progress_window.title(title)
        self.progress_window.geometry("400x250")
        # 視窗層級修正：設定為工具視窗並置頂
        self.progress_window.transient(self.root)
        self.progress_window.grab_set() # 鎖定焦點
        
        tk.Label(self.progress_window, text=msg).pack(pady=10)
        self.completed_label = tk.Label(self.progress_window, text="0/0")
        self.completed_label.pack()
        
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(self.progress_window, variable=self.progress_var, maximum=100)
        self.progress_bar.pack(fill=tk.X, padx=20)
        
        f = tk.Frame(self.progress_window)
        f.pack(pady=10)
        tk.Button(f, text="暫停", command=self.toggle_pause).pack(side=tk.LEFT, padx=5)
        tk.Button(f, text="停止", command=self.stop_batch, bg="red", fg="white").pack(side=tk.LEFT, padx=5)
        
        self.animate_progress()

    def animate_progress(self):
        if not self.progress_window: return
        # 簡單的動畫效果
        if self.pause_flag:
            self.progress_window.title("批次處理 (已暫停)")
        else:
            self.progress_window.title("批次處理中...")
        self.animation_id = self.root.after(500, self.animate_progress)

    def toggle_pause(self): self.pause_flag = not self.pause_flag
    def stop_batch(self): self.stop_flag = True
    def cleanup_progress_window(self):
        if self.animation_id: self.root.after_cancel(self.animation_id)
        if self.progress_window:
            self.progress_window.destroy()
            self.progress_window = None

    def update_progress(self, current, total, msg):
        self.processed_count = current
        if total > 0:
            self.progress_var.set((current/total)*100)
        self.completed_label.config(text=f"已完成：{current} / {total}")
        # 注意：不要在這裡改 title，因為 animate_progress 會覆蓋它

    def run_batch_with_merge_handling(self):
        try:
            self.start_time = time.time()
            rows = self.df.to_dict('records')
            total = len(rows)
            mapping = self.simulate_column_mapping(self.df.iloc[0])
            
            app = xw.App(visible=False)
            app.display_alerts = False
            app.screen_updating = False

            for idx, row in enumerate(rows, 1):
                if self.stop_flag: break
                while self.pause_flag: time.sleep(0.1)
                
                self.update_progress(idx, total, f"處理第 {idx}/{total} 筆...")
                
                sn_col = self.sn_fillin_column_var.get()
                sn_val = str(row.get(sn_col, f"noSN{idx}"))
                sn = self.extract_sn(sn_val)
                order = self.order_number_var.get()
                tpl_name = os.path.splitext(os.path.basename(self.template_path))[0]
                
                fname = f"{order}_{tpl_name}_{sn}.xlsx"
                if self.enable_naming_rule.get():
                     # 根據 format 調整
                     fmt = self.filename_format.get()
                     if fmt == "sn-order":
                         fname = f"{sn}_{order}.xlsx"
                     # 其他格式保留預設 fname

                out_path = os.path.join(self.output_dir, fname)
                if os.path.exists(out_path) and not self.overwrite_files.get():
                    fname = f"{order}_{tpl_name}_{sn}_{int(time.time())}.xlsx"
                    out_path = os.path.join(self.output_dir, fname)

                shutil.copy2(self.template_path, out_path)
                wb = app.books.open(out_path)
                ws = wb.sheets[self.sheet_selector_var.get()]
                
                # 填寫單號 (修正：加上 "單號：" 前綴)
                order_cell = self.order_cell_var.get()
                if order_cell:
                    prefix = "單號："
                    val = f"{prefix}{order}" if self.single_record_var.get() else f"{prefix}{order}-{idx}"
                    ws.range(order_cell).value = val
                
                filled_count = 0
                for row_id, (col, target) in mapping.items():
                    if not target or not self.fill_vars.get(row_id, tk.BooleanVar()).get(): continue
                    
                    val = row.get(col, "") if col else ""
                    if not val and self.pass_vars.get(row_id, tk.BooleanVar()).get():
                        val = "PASS"
                    
                    if val:
                        ws.range(target).value = f"'{val}"
                        filled_count += 1
                
                wb.save()
                wb.close()
                self.append_log(f"✅ 完成: {fname} (填入 {filled_count} 項)")

            app.quit()
            self.cleanup_progress_window()
            self.root.after(0, lambda: messagebox.showinfo("完成", f"共處理 {idx} 筆"))
            
        except Exception as e:
            self.cleanup_progress_window()
            self.append_log(f"❌ 錯誤: {e}")
            self.root.after(0, lambda: messagebox.showerror("錯誤", str(e)))

    def cleanup_excel_instances(self):
        pass

def run_gui(parent_root=None):
    app = AutoFillApp(parent_root)
    if not parent_root:
        app.root.mainloop()

if __name__ == "__main__":
    run_gui()
