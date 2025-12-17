# 檔案位置：modules/safety/safety_patrol.py
# -*- coding: utf-8 -*-
# Safety Patrol System v1.0
# 功能：工安/職安衛 數位巡檢、缺失記錄、風險評估
# 適用：工安室、職安衛中心

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import datetime
from PIL import Image, ImageTk

class SafetyPatrolApp(tk.Frame):
    def __init__(self, parent, is_standalone=False):
        super().__init__(parent)
        self.pack(fill=tk.BOTH, expand=True)
        self.is_standalone = is_standalone
        
        if self.is_standalone:
            self.master.title("工安衛 - 數位巡檢系統")
            self.master.geometry("900x700")

        self.vars = {} # 存放檢查項目變數
        self.img_path = None
        self.create_ui()

    def create_ui(self):
        # 標題
        tk.Label(self, text="🛡️ 廠區職安衛巡檢表 (EHS Patrol)", font=("微軟正黑體", 18, "bold"), bg="#C0392B", fg="white").pack(fill=tk.X, pady=10)
        
        # 內容區
        main_frame = tk.Frame(self)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)
        
        # 左側：檢查清單
        left_frame = ttk.LabelFrame(main_frame, text="巡檢項目 (Checklist)", padding=10)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        items = [
            ("PPE01", "員工是否正確配戴安全帽/眼鏡"),
            ("FIRE01", "滅火器是否在有效期限內"),
            ("FIRE02", "消防通道是否暢通無阻礙"),
            ("ELEC01", "電氣設備是否有漏電保護"),
            ("CHEM01", "化學品是否有二次阻隔容器"),
            ("MACH01", "機械設備是否有安全護蓋"),
            ("ENV01", "地面是否乾燥無油漬")
        ]
        
        for code, desc in items:
            var = tk.BooleanVar(value=True)
            self.vars[code] = var
            f = tk.Frame(left_frame)
            f.pack(fill=tk.X, pady=5)
            tk.Checkbutton(f, variable=var).pack(side=tk.LEFT)
            tk.Label(f, text=f"[{code}] {desc}", font=("Arial", 11)).pack(side=tk.LEFT, padx=5)

        # 右側：缺失報告
        right_frame = ttk.LabelFrame(main_frame, text="缺失記錄與照片", padding=10)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(10,0))
        
        tk.Label(right_frame, text="缺失描述:").pack(anchor="w")
        self.text_note = tk.Text(right_frame, height=5, width=30)
        self.text_note.pack(fill=tk.X, pady=5)
        
        self.lbl_img = tk.Label(right_frame, text="[點此上傳照片]", bg="#ECF0F1", relief="sunken", height=10)
        self.lbl_img.pack(fill=tk.BOTH, expand=True, pady=10)
        
        btn_img = tk.Button(right_frame, text="📷 上傳現場照片", command=self.upload_photo)
        btn_img.pack(fill=tk.X)
        
        # 底部：提交
        btn_submit = tk.Button(self, text="✅ 提交巡檢報告", bg="#27AE60", fg="white", font=("Arial", 14, "bold"),
                               command=self.submit_report)
        btn_submit.pack(fill=tk.X, padx=20, pady=20)

    def upload_photo(self):
        path = filedialog.askopenfilename(filetypes=[("Images", "*.jpg *.png")])
        if path:
            self.img_path = path
            img = Image.open(path)
            img.thumbnail((250, 200))
            photo = ImageTk.PhotoImage(img)
            self.lbl_img.config(image=photo, text="")
            self.lbl_img.image = photo

    def submit_report(self):
        # 計算不合格數
        fail_count = 0
        for code, var in self.vars.items():
            if not var.get(): fail_count += 1
            
        risk_level = "低風險"
        if fail_count >= 3: risk_level = "高風險 (立即停工)"
        elif fail_count >= 1: risk_level = "中風險 (限期改善)"
        
        msg = f"巡檢完成！\n\n不合格項目: {fail_count} 項\n風險評估: {risk_level}\n\n資料已存入資料庫 (模擬)。"
        messagebox.showinfo("提交成功", msg)
        
        # 清除
        self.text_note.delete("1.0", tk.END)
        self.lbl_img.config(image="", text="[點此上傳照片]")

def run_gui(parent_root=None):
    if parent_root:
        app = SafetyPatrolApp(parent_root)
    else:
        root = tk.Tk()
        app = SafetyPatrolApp(root, is_standalone=True)
        root.mainloop()

if __name__ == "__main__":
    run_gui()
