# 檔案位置：modules/production/production_oee.py
# -*- coding: utf-8 -*-
# Production OEE Dashboard v1.0
# 功能：計算設備綜合效率 (OEE = Availability * Performance * Quality)
# 特色：視覺化圖表分析、停機工時統計

import tkinter as tk
from tkinter import ttk, messagebox
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

class OEECalculatorApp(tk.Frame):
    def __init__(self, parent, is_standalone=False):
        super().__init__(parent)
        self.pack(fill=tk.BOTH, expand=True)
        self.is_standalone = is_standalone
        
        if self.is_standalone:
            self.master.title("生產中心 - OEE 效率戰情室")
            self.master.geometry("1100x750")

        # 變數
        self.var_plan_time = tk.DoubleVar(value=480) # 計劃生產時間 (分)
        self.var_down_time = tk.DoubleVar(value=30)  # 停機時間 (分)
        self.var_ideal_cycle = tk.DoubleVar(value=1.5) # 理論週期 (秒/pcs)
        self.var_total_count = tk.IntVar(value=15000) # 總產量
        self.var_ng_count = tk.IntVar(value=250)      # 不良品數
        
        self.create_ui()

    def create_ui(self):
        # 左側：輸入區
        left_panel = tk.Frame(self, bg="#F4F6F7", width=350)
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=10, pady=10)
        
        tk.Label(left_panel, text="🏭 生產數據輸入", font=("微軟正黑體", 16, "bold"), bg="#F4F6F7").pack(pady=15)
        
        grp_time = ttk.LabelFrame(left_panel, text="1. 時間投入 (Availability)", padding=10)
        grp_time.pack(fill=tk.X, pady=5)
        self.create_entry(grp_time, "計劃生產時間 (分):", self.var_plan_time)
        self.create_entry(grp_time, "計畫/故障停機 (分):", self.var_down_time)
        
        grp_perf = ttk.LabelFrame(left_panel, text="2. 性能速度 (Performance)", padding=10)
        grp_perf.pack(fill=tk.X, pady=5)
        self.create_entry(grp_perf, "標準週期時間 (秒/pcs):", self.var_ideal_cycle)
        self.create_entry(grp_perf, "實際總產出 (pcs):", self.var_total_count)
        
        grp_qual = ttk.LabelFrame(left_panel, text="3. 品質水準 (Quality)", padding=10)
        grp_qual.pack(fill=tk.X, pady=5)
        self.create_entry(grp_qual, "不良品數量 (pcs):", self.var_ng_count)
        
        btn_calc = tk.Button(left_panel, text="🚀 計算 OEE", bg="#2980B9", fg="white", font=("Arial", 14, "bold"), command=self.calculate_oee)
        btn_calc.pack(fill=tk.X, pady=20)
        
        # 右側：儀表板
        right_panel = tk.Frame(self)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # 上方：數值卡片
        card_frame = tk.Frame(right_panel)
        card_frame.pack(fill=tk.X, pady=10)
        self.lbl_a = self.create_card(card_frame, "稼動率 (A)", 0)
        self.lbl_p = self.create_card(card_frame, "性能率 (P)", 1)
        self.lbl_q = self.create_card(card_frame, "良率 (Q)", 2)
        self.lbl_oee = self.create_card(card_frame, "OEE 指標", 3, is_main=True)
        
        # 下方：圖表
        self.fig, self.ax = plt.subplots(figsize=(6, 4), dpi=100)
        self.canvas = FigureCanvasTkAgg(self.fig, master=right_panel)
        self.canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

    def create_entry(self, parent, label, var):
        f = tk.Frame(parent)
        f.pack(fill=tk.X, pady=2)
        tk.Label(f, text=label, width=20, anchor="w").pack(side=tk.LEFT)
        tk.Entry(f, textvariable=var).pack(side=tk.RIGHT, expand=True, fill=tk.X)

    def create_card(self, parent, title, col, is_main=False):
        bg = "#27AE60" if is_main else "#34495E"
        f = tk.Frame(parent, bg=bg, relief="raised", bd=2)
        f.grid(row=0, column=col, padx=5, sticky="ew")
        parent.columnconfigure(col, weight=1)
        
        tk.Label(f, text=title, bg=bg, fg="white", font=("Arial", 10)).pack(pady=5)
        lbl = tk.Label(f, text="--%", bg=bg, fg="white", font=("Arial", 20, "bold"))
        lbl.pack(pady=(0, 10))
        return lbl

    def calculate_oee(self):
        try:
            plan_min = self.var_plan_time.get()
            down_min = self.var_down_time.get()
            cycle_sec = self.var_ideal_cycle.get()
            total = self.var_total_count.get()
            ng = self.var_ng_count.get()
            
            # 1. Availability (稼動率)
            run_min = plan_min - down_min
            a_rate = (run_min / plan_min) if plan_min > 0 else 0
            
            # 2. Performance (性能率)
            # 理論產能 = 運轉時間(秒) / 週期(秒)
            ideal_output = (run_min * 60) / cycle_sec if cycle_sec > 0 else 0
            p_rate = (total / ideal_output) if ideal_output > 0 else 0
            
            # 3. Quality (良率)
            good = total - ng
            q_rate = (good / total) if total > 0 else 0
            
            # 4. OEE
            oee = a_rate * p_rate * q_rate
            
            # 更新 UI
            self.update_labels(a_rate, p_rate, q_rate, oee)
            self.draw_chart(a_rate, p_rate, q_rate, oee)
            
        except Exception as e:
            messagebox.showerror("計算錯誤", str(e))

    def update_labels(self, a, p, q, oee):
        self.lbl_a.config(text=f"{a*100:.1f}%")
        self.lbl_p.config(text=f"{p*100:.1f}%")
        self.lbl_q.config(text=f"{q*100:.1f}%")
        self.lbl_oee.config(text=f"{oee*100:.1f}%")
        
        # 變色警示
        bg = "#27AE60" if oee >= 0.85 else "#C0392B" # 85% 為世界級水準
        self.lbl_oee.master.config(bg=bg)
        self.lbl_oee.config(bg=bg)

    def draw_chart(self, a, p, q, oee):
        self.ax.clear()
        factors = ['Availability', 'Performance', 'Quality', 'OEE']
        values = [a*100, p*100, q*100, oee*100]
        colors = ['#3498DB', '#9B59B6', '#F1C40F', '#2ECC71' if oee>=0.85 else '#E74C3C']
        
        bars = self.ax.bar(factors, values, color=colors)
        self.ax.set_ylim(0, 110)
        self.ax.set_ylabel("Percentage (%)")
        self.ax.set_title("OEE Loss Analysis")
        
        for bar in bars:
            height = bar.get_height()
            self.ax.text(bar.get_x() + bar.get_width()/2., height,
                         f'{height:.1f}%', ha='center', va='bottom')
        
        self.ax.axhline(y=85, color='gray', linestyle='--', label='World Class (85%)')
        self.ax.legend()
        self.canvas.draw()

def run_gui(parent_root=None):
    if parent_root:
        app = OEECalculatorApp(parent_root)
    else:
        root = tk.Tk()
        app = OEECalculatorApp(root, is_standalone=True)
        root.mainloop()

if __name__ == "__main__":
    run_gui()
