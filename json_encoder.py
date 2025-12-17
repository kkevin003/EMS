# 檔案路徑: modules/dev_tools/json_encoder.py
# -*- coding: utf-8 -*-

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import json
import os
import re
import threading
import xlsxwriter

class JsonLogService:
    """[邏輯層] Log 解析與 Excel 生成"""
    
    @staticmethod
    def extract_json_from_log(content):
        """
        使用 Regex 尋找最外層的 JSON 物件
        支援跨行 JSON
        """
        # 簡單模式：尋找 { ... }
        # 若 Log 很複雜，可能需要更強的 Parser
        match = re.search(r'(\{.*\})', content, re.DOTALL)
        if match:
            try:
                return json.loads(match.group(1))
            except:
                return None
        return None

    @staticmethod
    def process_files(file_paths, output_path):
        data_list = []
        pass_count = 0
        fail_count = 0

        for fpath in file_paths:
            try:
                with open(fpath, 'r', encoding='utf-8', errors='ignore') as f:
                    text = f.read()
                
                json_data = JsonLogService.extract_json_from_log(text)
                
                # 建立一筆紀錄
                record = {"Filename": os.path.basename(fpath)}
                
                if json_data:
                    # 扁平化 JSON (僅一層)
                    for k, v in json_data.items():
                        if isinstance(v, (dict, list)):
                            record[k] = str(v) # 複雜結構轉字串
                        else:
                            record[k] = v
                    
                    # 嘗試判斷結果
                    # 常見 key: result, status, test_result
                    res_val = str(record.get("result", record.get("status", ""))).upper()
                    if "PASS" in res_val:
                        pass_count += 1
                        record["_JUDGEMENT"] = "PASS"
                    elif "FAIL" in res_val:
                        fail_count += 1
                        record["_JUDGEMENT"] = "FAIL"
                    else:
                        record["_JUDGEMENT"] = "UNKNOWN"
                else:
                    record["_ERROR"] = "No JSON found"
                
                data_list.append(record)
            except Exception as e:
                data_list.append({"Filename": os.path.basename(fpath), "_ERROR": str(e)})

        # 轉 DataFrame
        df = pd.DataFrame(data_list)
        
        # 使用 xlsxwriter 輸出並繪圖
        with pd.ExcelWriter(output_path, engine='xlsxwriter') as writer:
            df.to_excel(writer, sheet_name='Data', index=False)
            
            workbook = writer.book
            worksheet = writer.sheets['Data']
            
            # 加入格式 (Header)
            header_fmt = workbook.add_format({'bold': True, 'fg_color': '#D7E4BC', 'border': 1})
            for col_num, value in enumerate(df.columns.values):
                worksheet.write(0, col_num, value, header_fmt)

            # 建立圖表 Sheet
            chart_sheet = workbook.add_worksheet('Chart')
            
            # 建立圓餅圖
            chart = workbook.add_chart({'type': 'pie'})
            
            # 寫入統計數據供圖表使用
            chart_sheet.write('A1', 'Result')
            chart_sheet.write('B1', 'Count')
            chart_sheet.write('A2', 'PASS')
            chart_sheet.write('B2', pass_count)
            chart_sheet.write('A3', 'FAIL')
            chart_sheet.write('B3', fail_count)
            
            chart.add_series({
                'name': 'Test Yield',
                'categories': '=Chart!$A$2:$A$3',
                'values':     '=Chart!$B$2:$B$3',
                'points': [
                    {'fill': {'color': 'green'}},
                    {'fill': {'color': 'red'}},
                ],
            })
            
            chart_sheet.insert_chart('D2', chart)

        return len(data_list), pass_count, fail_count

class JsonEncoderUI:
    """[表現層]"""
    def __init__(self, parent_root=None):
        self.window = tk.Toplevel(parent_root) if parent_root else tk.Tk()
        self.window.title("JSON Log Converter Pro")
        self.window.geometry("600x450")
        self.files = []
        self.setup_ui()

    def setup_ui(self):
        # 1. 檔案清單
        frame_list = ttk.LabelFrame(self.window, text="檔案列表")
        frame_list.pack(fill="both", expand=True, padx=10, pady=5)
        
        self.listbox = tk.Listbox(frame_list)
        self.listbox.pack(fill="both", expand=True, side="left")
        
        sb = ttk.Scrollbar(frame_list, orient="vertical", command=self.listbox.yview)
        sb.pack(fill="y", side="right")
        self.listbox.configure(yscrollcommand=sb.set)

        # 2. 按鈕區
        frame_btn = tk.Frame(self.window)
        frame_btn.pack(fill="x", padx=10, pady=5)
        
        tk.Button(frame_btn, text="加入檔案", command=self.add_files).pack(side="left", padx=5)
        tk.Button(frame_btn, text="清空", command=self.clear_files).pack(side="left", padx=5)
        
        tk.Button(frame_btn, text="轉換為 Excel", command=self.start_convert, bg="#2196F3", fg="white").pack(side="right", padx=5)

        # 3. 狀態
        self.lbl_status = tk.Label(self.window, text="就緒", fg="gray")
        self.lbl_status.pack(pady=5)

    def add_files(self):
        fs = filedialog.askopenfilenames(filetypes=[("Logs", "*.txt *.log *.json"), ("All", "*.*")])
        for f in fs:
            self.files.append(f)
            self.listbox.insert("end", os.path.basename(f))

    def clear_files(self):
        self.files = []
        self.listbox.delete(0, "end")

    def start_convert(self):
        if not self.files:
            messagebox.showwarning("提示", "請先加入檔案")
            return
            
        save_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not save_path: return
        
        self.lbl_status.config(text="處理中...", fg="blue")
        
        threading.Thread(target=self._run, args=(save_path,), daemon=True).start()

    def _run(self, save_path):
        try:
            total, p, f = JsonLogService.process_files(self.files, save_path)
            msg = f"轉換完成！\n總數: {total}\nPASS: {p}\nFAIL: {f}\n\n已建立 Excel 圖表。"
            self.window.after(0, lambda: messagebox.showinfo("成功", msg))
            self.window.after(0, lambda: self.lbl_status.config(text="完成", fg="green"))
        except Exception as e:
            self.window.after(0, lambda: messagebox.showerror("錯誤", str(e)))
            self.window.after(0, lambda: self.lbl_status.config(text="失敗", fg="red"))

def run_gui(parent=None):
    app = JsonEncoderUI(parent)
    if not parent: app.window.mainloop()

if __name__ == "__main__":
    run_gui()
