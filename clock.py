# 檔案路徑: modules/office/clock.py
# -*- coding: utf-8 -*-

import tkinter as tk
import time

class ModernClock(tk.Toplevel):
    """
    [UI層] 浮動式桌面時鐘
    """
    def __init__(self, parent=None):
        super().__init__(parent)
        
        # 視窗設定
        self.overrideredirect(True) # 去除邊框
        self.geometry("350x120+100+100") # 預設位置
        self.configure(bg='#222')
        self.attributes('-topmost', True) # 預設置頂
        self.attributes('-alpha', 0.9)    # 半透明

        # 時間標籤
        self.lbl_time = tk.Label(self, text="00:00:00", font=("Helvetica", 48, "bold"), bg='#222', fg='#00ff00')
        self.lbl_time.pack(expand=True)
        
        self.lbl_date = tk.Label(self, text="YYYY-MM-DD", font=("Arial", 12), bg='#222', fg='#aaa')
        self.lbl_date.pack(side="bottom", pady=5)

        # 拖曳功能
        self._offsetx = 0
        self._offsety = 0
        self.bind('<Button-1>', self.click_window)
        self.bind('<B1-Motion>', self.drag_window)

        # 右鍵選單
        self.menu = tk.Menu(self, tearoff=0)
        self.menu.add_command(label="切換置頂", command=self.toggle_top)
        self.menu.add_command(label="關閉時鐘", command=self.destroy)
        self.bind("<Button-3>", self.show_menu)

        # 啟動計時
        self.update_clock()

    def click_window(self, event):
        self._offsetx = event.x
        self._offsety = event.y

    def drag_window(self, event):
        x = self.winfo_x() + event.x - self._offsetx
        y = self.winfo_y() + event.y - self._offsety
        self.geometry(f'+{x}+{y}')

    def show_menu(self, event):
        self.menu.post(event.x_root, event.y_root)

    def toggle_top(self):
        is_top = self.attributes('-topmost')
        self.attributes('-topmost', not is_top)

    def update_clock(self):
        now = time.localtime()
        t_str = time.strftime("%H:%M:%S", now)
        d_str = time.strftime("%Y-%m-%d %A", now)
        
        self.lbl_time.config(text=t_str)
        self.lbl_date.config(text=d_str)
        
        self.after(1000, self.update_clock)

def run_gui(parent=None):
    if not parent:
        root = tk.Tk()
        root.withdraw()
        ModernClock(root)
        root.mainloop()
    else:
        ModernClock(parent)

if __name__ == "__main__":
    run_gui()
