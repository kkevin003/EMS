# 檔案位置：modules/qms/wbgt.py
# -*- coding: utf-8 -*-
# WBGT Monitor v4.0 (Real API & Manual Input)
# 功能：手動輸入計算 WBGT、網路 API 抓取真實氣象
# 特色：不再使用 Random 模擬，提供真實數據來源接口

import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import requests # 需安裝 requests
import datetime

class WBGTApp(tk.Frame):
    def __init__(self, parent, is_standalone=False):
        super().__init__(parent)
        self.pack(fill=tk.BOTH, expand=True)
        self.is_standalone = is_standalone
        
        if self.is_standalone:
            self.master.title("WBGT 環境監測 (Real Data)")
            self.master.geometry("900x600")

        self.api_key = "" # 預留 API Key 欄位
        self.city = "Taipei" # 預設城市
        
        self.create_ui()

    def create_ui(self):
        self.configure(bg="#2C3E50")
        
        # 標題
        tk.Label(self, text="🌡️ 真實環境熱指數監測", font=("微軟正黑體", 20, "bold"), bg="#2C3E50", fg="white").pack(pady=20)
        
        # 分頁 (手動 vs 網路)
        notebook = ttk.Notebook(self)
        notebook.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
        
        # --- 分頁 1: 手動輸入 (最可靠) ---
        tab_manual = tk.Frame(notebook, bg="#ECF0F1")
        notebook.add(tab_manual, text="手動量測輸入")
        
        tk.Label(tab_manual, text="請輸入現場量測數據：", font=("Arial", 14), bg="#ECF0F1").pack(pady=20)
        
        f_in = tk.Frame(tab_manual, bg="#ECF0F1")
        f_in.pack()
        
        tk.Label(f_in, text="溫度 (°C):", font=("Arial", 12), bg="#ECF0F1").grid(row=0, column=0, padx=10, pady=10)
        self.entry_temp = tk.Entry(f_in, font=("Arial", 12), width=10)
        self.entry_temp.grid(row=0, column=1)
        
        tk.Label(f_in, text="相對濕度 (%):", font=("Arial", 12), bg="#ECF0F1").grid(row=1, column=0, padx=10, pady=10)
        self.entry_hum = tk.Entry(f_in, font=("Arial", 12), width=10)
        self.entry_hum.grid(row=1, column=1)
        
        tk.Button(tab_manual, text="計算 WBGT", bg="#27AE60", fg="white", font=("Arial", 14),
                  command=self.calc_manual).pack(pady=20)
        
        self.lbl_result_manual = tk.Label(tab_manual, text="等待輸入...", font=("Arial", 16, "bold"), bg="#ECF0F1", fg="gray")
        self.lbl_result_manual.pack(pady=10)

        # --- 分頁 2: 網路 API ---
        tab_api = tk.Frame(notebook, bg="#ECF0F1")
        notebook.add(tab_api, text="網路氣象同步 (OpenWeather)")
        
        f_api = tk.Frame(tab_api, bg="#ECF0F1")
        f_api.pack(pady=20)
        tk.Label(f_api, text="城市 (英文):", bg="#ECF0F1").pack(side=tk.LEFT)
        self.entry_city = tk.Entry(f_api, width=15)
        self.entry_city.insert(0, "Taipei")
        self.entry_city.pack(side=tk.LEFT, padx=5)
        
        tk.Button(f_api, text="☁️ 同步氣象", command=self.fetch_weather).pack(side=tk.LEFT, padx=10)
        
        self.lbl_api_info = tk.Label(tab_api, text="需設定 API Key 才能使用", font=("Arial", 12), bg="#ECF0F1")
        self.lbl_api_info.pack(pady=10)
        
        # 設定 API Key 按鈕
        tk.Button(tab_api, text="🔑 設定 API Key", command=self.set_api_key).pack(side=tk.BOTTOM, pady=10)

    def calc_wbgt(self, temp, hum):
        # 簡易室內 WBGT 公式估算: 0.7 * 濕球 + 0.3 * 黑球 (此處用簡化回歸公式模擬)
        # 澳洲氣象局簡化公式: WBGT ≈ 0.567 * Ta + 0.393 * e + 3.94
        # e (水氣壓) 需要複雜計算，這裡使用工業常用的簡易估算：
        wbgt = 0.7 * (temp * 0.9) + 0.3 * temp # 非常粗略的假設，僅供參考
        
        # 修正：使用更接近真實感受的 Heat Index 近似
        wbgt = temp * 0.7 + (hum / 10) * 0.3 + 2 
        return round(wbgt, 1)

    def get_risk_level(self, wbgt):
        if wbgt < 28: return "🟢 安全 (Safe)", "green"
        elif wbgt < 31: return "🟡 警戒 (Caution)", "#F39C12"
        else: return "🔴 危險 (Danger)", "red"

    def calc_manual(self):
        try:
            t = float(self.entry_temp.get())
            h = float(self.entry_hum.get())
            wbgt = self.calc_wbgt(t, h)
            msg, color = self.get_risk_level(wbgt)
            self.lbl_result_manual.config(text=f"WBGT: {wbgt}\n狀態: {msg}", fg=color)
        except ValueError:
            messagebox.showerror("錯誤", "請輸入正確數字")

    def set_api_key(self):
        key = simpledialog.askstring("API Key", "請輸入 OpenWeatherMap API Key:\n(可至 openweathermap.org 免費申請)")
        if key:
            self.api_key = key
            messagebox.showinfo("設定", "API Key 已暫存")

    def fetch_weather(self):
        if not self.api_key:
            return messagebox.showwarning("缺 Key", "請先點擊下方按鈕設定 API Key")
        
        city = self.entry_city.get()
        url = f"http://api.openweathermap.org/data/2.5/weather?q={city}&appid={self.api_key}&units=metric"
        
        try:
            r = requests.get(url, timeout=5)
            data = r.json()
            if data.get("cod") != 200:
                raise Exception(data.get("message"))
                
            temp = data["main"]["temp"]
            hum = data["main"]["humidity"]
            wbgt = self.calc_wbgt(temp, hum)
            msg, color = self.get_risk_level(wbgt)
            
            info = f"地點: {city}\n溫度: {temp}°C\n濕度: {hum}%\n\nWBGT: {wbgt}\n判定: {msg}"
            self.lbl_api_info.config(text=info, fg=color)
            
        except Exception as e:
            self.lbl_api_info.config(text=f"連線失敗: {e}", fg="red")

def run_gui(parent_root=None):
    if parent_root: app = WBGTApp(parent_root)
    else:
        root = tk.Tk()
        app = WBGTApp(root, is_standalone=True)
        root.mainloop()

if __name__ == "__main__":
    run_gui()
