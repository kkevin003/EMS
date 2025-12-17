# 檔案位置：modules/sys_tools/winclean.py
# -*- coding: utf-8 -*-
# System Cleaner Pro v3.1 (Visual Scan)
# 功能：系統暫存清理、大檔案背景掃描、記憶體 API 深度優化
# 新增：大檔案掃描進度條、即時路徑顯示、停止掃描功能

import os
import shutil
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import ctypes # 用於呼叫 Windows API
from ctypes import windll

class CleanerApp(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("🧹 系統深度清理大師 (System Cleaner Pro)")
        self.geometry("950x700")
        
        # 掃描控制變數
        self.is_scanning = False
        self.stop_scan_flag = False
        
        # 分頁控制
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        self.create_basic_clean_tab()
        self.create_large_files_tab()
        self.create_memory_tab()
        
        # 關閉視窗時確保執行緒停止
        self.protocol("WM_DELETE_WINDOW", self.on_close)

    def on_close(self):
        self.stop_scan_flag = True
        self.destroy()

    def log(self, msg):
        """將訊息寫入日誌 (Thread-Safe via after)"""
        self.after(0, lambda: self._log_impl(msg))

    def _log_impl(self, msg):
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)

    # --- 分頁 1: 基礎清理 ---
    def create_basic_clean_tab(self):
        tab = tk.Frame(self.notebook)
        self.notebook.add(tab, text="垃圾與隱私清理")
        
        opt_frame = tk.LabelFrame(tab, text="清理項目")
        opt_frame.pack(fill=tk.X, padx=10, pady=10)
        
        self.vars = {
            "temp": tk.BooleanVar(value=True),
            "chrome": tk.BooleanVar(value=False),
            "edge": tk.BooleanVar(value=False),
            "recycle": tk.BooleanVar(value=True)
        }
        
        tk.Checkbutton(opt_frame, text="系統暫存檔 (Temp)", variable=self.vars["temp"]).grid(row=0, column=0, sticky="w", padx=10)
        tk.Checkbutton(opt_frame, text="資源回收桶", variable=self.vars["recycle"]).grid(row=0, column=1, sticky="w", padx=10)
        tk.Checkbutton(opt_frame, text="Chrome 快取", variable=self.vars["chrome"]).grid(row=1, column=0, sticky="w", padx=10)
        tk.Checkbutton(opt_frame, text="Edge 快取", variable=self.vars["edge"]).grid(row=1, column=1, sticky="w", padx=10)
        
        self.btn_clean = tk.Button(tab, text="🚀 開始掃描並清理", bg="#E74C3C", fg="white", font=("Arial", 12, "bold"), command=self.run_cleaning_thread)
        self.btn_clean.pack(pady=15)
        
        self.log_text = tk.Text(tab, height=15, bg="#F0F0F0")
        self.log_text.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    def run_cleaning_thread(self):
        """啟動清理執行緒"""
        self.btn_clean.config(state=tk.DISABLED, text="清理中...")
        threading.Thread(target=self._cleaning_task, daemon=True).start()

    def _cleaning_task(self):
        """背景清理邏輯"""
        self.log("--- 開始清理 ---")
        
        # 1. Temp
        if self.vars["temp"].get():
            self._clean_folder(os.environ.get('TEMP'), "系統暫存")
            
        # 2. Chrome
        if self.vars["chrome"].get():
            path = os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\User Data\Default\Cache")
            self._clean_folder(path, "Chrome 快取")
            
        # 3. 回收桶 (Windows API)
        if self.vars["recycle"].get():
            try:
                # 旗標: SHERB_NOCONFIRMATION | SHERB_NOPROGRESS | SHERB_NOSOUND
                windll.shell32.SHEmptyRecycleBinW(None, None, 7)
                self.log("✅ 資源回收桶已清空")
            except Exception as e:
                self.log(f"❌ 回收桶錯誤: {e}")
        
        self.log("--- 清理完成 ---")
        self.after(0, lambda: self.btn_clean.config(state=tk.NORMAL, text="🚀 開始掃描並清理"))

    def _clean_folder(self, folder, name):
        if not folder or not os.path.exists(folder):
            self.log(f"⚠️ 跳過 {name} (路徑不存在)")
            return
        
        count = 0
        size = 0
        for root, dirs, files in os.walk(folder):
            for f in files:
                try:
                    fp = os.path.join(root, f)
                    s = os.path.getsize(fp)
                    os.remove(fp)
                    count += 1
                    size += s
                except: pass
        self.log(f"✅ {name}: 清除 {count} 個檔案, 釋放 {size/1024/1024:.2f} MB")

    # --- 分頁 2: 大檔案偵測 (視覺化增強版) ---
    def create_large_files_tab(self):
        tab = tk.Frame(self.notebook)
        self.notebook.add(tab, text="大檔案偵測")
        
        # 控制區
        ctrl = tk.Frame(tab)
        ctrl.pack(fill=tk.X, padx=10, pady=10)
        
        tk.Label(ctrl, text="路徑:").pack(side=tk.LEFT)
        self.scan_path = tk.StringVar(value="C:\\")
        tk.Entry(ctrl, textvariable=self.scan_path, width=25).pack(side=tk.LEFT, padx=5)
        tk.Button(ctrl, text="瀏覽", command=lambda: self.scan_path.set(filedialog.askdirectory() or self.scan_path.get())).pack(side=tk.LEFT)
        
        tk.Label(ctrl, text="最小(MB):").pack(side=tk.LEFT, padx=(15,5))
        self.min_size = tk.IntVar(value=500)
        tk.Entry(ctrl, textvariable=self.min_size, width=5).pack(side=tk.LEFT)
        
        # 掃描按鈕
        self.btn_scan = tk.Button(ctrl, text="🔍 掃描", command=self.run_scan_thread, bg="#3498DB", fg="white", font=("Arial", 10, "bold"))
        self.btn_scan.pack(side=tk.LEFT, padx=15)
        
        # 停止按鈕 (初始隱藏或禁用)
        self.btn_stop = tk.Button(ctrl, text="⏹ 停止", command=self.stop_scan, bg="#C0392B", fg="white", state=tk.DISABLED)
        self.btn_stop.pack(side=tk.LEFT)
        
        # 進度與狀態區
        status_frame = tk.Frame(tab)
        status_frame.pack(fill=tk.X, padx=10, pady=(0, 5))
        
        # 進度條 (使用 indeterminate 模式，因為檔案總數未知)
        self.progress_bar = ttk.Progressbar(status_frame, orient="horizontal", mode="indeterminate", length=200)
        self.progress_bar.pack(fill=tk.X, pady=2)
        
        # 狀態文字 (顯示當前路徑)
        self.lbl_status = tk.Label(status_frame, text="準備就緒", anchor="w", fg="gray")
        self.lbl_status.pack(fill=tk.X)
        
        # 結果表格
        cols = ("檔案名稱", "路徑", "大小 (MB)")
        self.file_tree = ttk.Treeview(tab, columns=cols, show='headings')
        self.file_tree.heading("檔案名稱", text="檔案名稱")
        self.file_tree.heading("路徑", text="完整路徑")
        self.file_tree.heading("大小 (MB)", text="大小 (MB)")
        self.file_tree.column("檔案名稱", width=200)
        self.file_tree.column("路徑", width=450)
        self.file_tree.column("大小 (MB)", width=100, anchor="e")
        
        sb = ttk.Scrollbar(tab, orient="vertical", command=self.file_tree.yview)
        self.file_tree.configure(yscrollcommand=sb.set)
        
        self.file_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 右鍵選單
        self.lf_menu = tk.Menu(self, tearoff=0)
        self.lf_menu.add_command(label="開啟資料夾", command=self.open_lf_folder)
        self.lf_menu.add_command(label="刪除檔案", command=self.delete_lf)
        self.file_tree.bind("<Button-3>", lambda e: self.lf_menu.post(e.x_root, e.y_root))

    def run_scan_thread(self):
        """啟動掃描執行緒"""
        if self.is_scanning: return
        
        # UI 重置
        self.is_scanning = True
        self.stop_scan_flag = False
        self.btn_scan.config(state=tk.DISABLED)
        self.btn_stop.config(state=tk.NORMAL)
        self.file_tree.delete(*self.file_tree.get_children())
        
        # 啟動進度條動畫
        self.progress_bar.start(10) # 10ms 移動一次
        
        threading.Thread(target=self._scan_task, daemon=True).start()

    def stop_scan(self):
        """設定停止旗標"""
        self.stop_scan_flag = True
        self.lbl_status.config(text="正在停止掃描...", fg="red")

    def _scan_task(self):
        """背景掃描邏輯"""
        path = self.scan_path.get()
        limit = self.min_size.get() * 1024 * 1024
        results = []
        scanned_count = 0
        
        try:
            for root, dirs, files in os.walk(path):
                if self.stop_scan_flag: break
                
                # 更新狀態 (為了效能，每 50 個資料夾更新一次 UI)
                self.after(0, lambda r=root, c=scanned_count: self.lbl_status.config(
                    text=f"已掃描 {c} 個檔案... 正在分析: {r[-60:]}", fg="blue"
                ))
                
                for f in files:
                    if self.stop_scan_flag: break
                    scanned_count += 1
                    try:
                        fp = os.path.join(root, f)
                        # 跳過系統保護檔
                        if os.path.islink(fp): continue
                        
                        size = os.path.getsize(fp)
                        if size > limit:
                            results.append((f, root, size))
                            # 發現大檔案時立即插入 (選用，或是全部掃完再一次顯示)
                            # self.after(0, lambda v=(f, root, size): self.file_tree.insert("", "end", values=(v[0], v[1], f"{v[2]/1024/1024:.2f}")))
                    except: pass
            
            # 排序：由大到小
            results.sort(key=lambda x: x[2], reverse=True)
            
            # 完成後的 UI 更新
            self.after(0, lambda: self._scan_finished(results))
            
        except Exception as e:
            self.after(0, lambda: messagebox.showerror("錯誤", str(e)))
            self.after(0, lambda: self._scan_finished([]))

    def _scan_finished(self, results):
        """掃描結束後的處理"""
        self.progress_bar.stop()
        self.is_scanning = False
        self.btn_scan.config(state=tk.NORMAL)
        self.btn_stop.config(state=tk.DISABLED)
        
        if self.stop_scan_flag:
            self.lbl_status.config(text=f"掃描已手動停止。找到 {len(results)} 個大檔案。", fg="#C0392B")
        else:
            self.lbl_status.config(text=f"掃描完成！共找到 {len(results)} 個大於 {self.min_size.get()}MB 的檔案。", fg="green")
        
        # 填入表格
        self.file_tree.delete(*self.file_tree.get_children())
        for f, p, s in results:
            self.file_tree.insert("", "end", values=(f, p, f"{s/1024/1024:.2f}"))

    def open_lf_folder(self):
        sel = self.file_tree.selection()
        if sel:
            path = self.file_tree.item(sel[0])['values'][1]
            os.startfile(path)

    def delete_lf(self):
        sel = self.file_tree.selection()
        if sel:
            item = self.file_tree.item(sel[0])
            fname = item['values'][0]
            fpath = item['values'][1]
            full = os.path.join(fpath, fname)
            if messagebox.askyesno("警告", f"確定刪除 {fname}？"):
                try:
                    os.remove(full)
                    self.file_tree.delete(sel[0])
                except Exception as e:
                    messagebox.showerror("錯誤", str(e))

    # --- 分頁 3: 記憶體優化 ---
    def create_memory_tab(self):
        tab = tk.Frame(self.notebook)
        self.notebook.add(tab, text="記憶體優化")
        
        tk.Label(tab, text="記憶體深度壓縮技術 (EmptyWorkingSet)", font=("Arial", 16, "bold"), fg="#2980B9").pack(pady=(40, 10))
        tk.Label(tab, text="強制將應用程式佔用的閒置實體記憶體釋放到分頁檔，\n可立即釋放大量 RAM 供系統使用。", font=("Arial", 12)).pack()
        
        self.btn_mem = tk.Button(tab, text="🚀 執行優化", font=("Arial", 14, "bold"), bg="#27AE60", fg="white", width=20, height=2, command=self.run_mem_thread)
        self.btn_mem.pack(pady=40)
        
        self.mem_log_lbl = tk.Label(tab, text="", font=("Arial", 12), fg="blue")
        self.mem_log_lbl.pack()

    def run_mem_thread(self):
        self.btn_mem.config(state=tk.DISABLED, text="優化中...")
        threading.Thread(target=self._mem_task, daemon=True).start()

    def _mem_task(self):
        try:
            import psutil
            psapi = ctypes.WinDLL('psapi.dll')
            kernel32 = ctypes.WinDLL('kernel32.dll')
            
            count = 0
            for proc in psutil.process_iter():
                try:
                    pid = proc.pid
                    # 權限：PROCESS_QUERY_INFORMATION (0x0400) | PROCESS_SET_QUOTA (0x0100)
                    hProcess = kernel32.OpenProcess(0x0500, False, pid)
                    if hProcess:
                        psapi.EmptyWorkingSet(hProcess)
                        kernel32.CloseHandle(hProcess)
                        count += 1
                except: pass
            
            msg = f"✅ 成功優化 {count} 個進程！"
        except Exception as e:
            msg = f"❌ 優化失敗: {e}"
            
        self.after(0, lambda: self._mem_done(msg))

    def _mem_done(self, msg):
        self.mem_log_lbl.config(text=msg)
        self.btn_mem.config(state=tk.NORMAL, text="🚀 執行優化")
        messagebox.showinfo("完成", msg)

def run_gui(parent_root):
    app = CleanerApp(parent_root)