# 檔案位置：modules/sys_tools/license_gen.py
# -*- coding: utf-8 -*-
# License Generator v3.6 (Fix Window & Import)
# 修正：
# 1. 解決獨立執行時多出空白 "tk" 視窗 (使用 withdraw)
# 2. 增強 TXT 導入，完美支援 Client ID Generator 的輸出格式

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import json
import base64
import os
import sqlite3
import datetime
from datetime import timedelta

try:
    import rsa
except ImportError:
    pass

class LicenseGeneratorApp(tk.Toplevel):
    def __init__(self, parent_root=None):
        self.is_standalone = False
        self.master_root = None
        
        if parent_root:
            super().__init__(parent_root)
        else:
            # 獨立執行：建立 Root 但隱藏它
            self.master_root = tk.Tk()
            self.master_root.withdraw()
            super().__init__(self.master_root)
            self.is_standalone = True
            self.protocol("WM_DELETE_WINDOW", self.on_close)
            
        self.title("🔐 企業授權後台管理工廠 (License Factory)")
        self.geometry("900x750")
        
        # --- 設定 ---
        base_dir = os.path.dirname(os.path.abspath(__file__))
        self.key_dir = os.path.join(base_dir, "keys")
        if not os.path.exists(self.key_dir): os.makedirs(self.key_dir)
        self.db_file = os.path.join(base_dir, "issued_licenses.db")
        self.init_db()
        
        self.create_ui()
        self.check_keys()

    def on_close(self):
        """關閉時，如果是獨立執行，需連同 Root 一起銷毀"""
        if self.is_standalone and self.master_root:
            self.master_root.destroy()
        else:
            self.destroy()

    def init_db(self):
        conn = sqlite3.connect(self.db_file)
        c = conn.cursor()
        c.execute('''CREATE TABLE IF NOT EXISTS licenses
                     (id INTEGER PRIMARY KEY AUTOINCREMENT, client_name TEXT, hw_id TEXT, 
                      expire_date TEXT, issue_date TEXT, remarks TEXT)''')
        conn.commit()
        conn.close()

    def create_ui(self):
        notebook = ttk.Notebook(self)
        notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        tab_gen = tk.Frame(notebook)
        notebook.add(tab_gen, text="生成授權 (Generate)")
        self.setup_gen_tab(tab_gen)
        
        tab_history = tk.Frame(notebook)
        notebook.add(tab_history, text="發證歷史 (History)")
        self.setup_history_tab(tab_history)
        
        tab_keys = tk.Frame(notebook)
        notebook.add(tab_keys, text="金鑰管理 (Keys)")
        self.setup_key_tab(tab_keys)

    def setup_gen_tab(self, frame):
        left_panel = tk.Frame(frame)
        left_panel.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        toolbar = tk.Frame(left_panel)
        toolbar.pack(fill=tk.X, pady=(0, 10))
        tk.Button(toolbar, text="📂 導入申請單 (TXT/JSON)", bg="#3498DB", fg="white", font=("Arial", 10, "bold"),
                  command=self.import_from_txt).pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        grp_input = ttk.LabelFrame(left_panel, text="授權資訊輸入", padding=10)
        grp_input.pack(fill=tk.X)
        
        tk.Label(grp_input, text="客戶名稱 / 使用者:").pack(anchor="w")
        self.entry_user = tk.Entry(grp_input, width=40)
        self.entry_user.pack(anchor="w", pady=(0, 10), fill=tk.X)
        
        tk.Label(grp_input, text="硬體特徵碼 (Machine ID):").pack(anchor="w")
        self.entry_hwid = tk.Entry(grp_input, width=40, bg="#FDF2E9")
        self.entry_hwid.pack(anchor="w", pady=(0, 10), fill=tk.X)
        
        tk.Label(grp_input, text="授權期限:").pack(anchor="w")
        self.expire_var = tk.StringVar(value="30")
        
        frm_radio = tk.Frame(grp_input)
        frm_radio.pack(anchor="w", pady=(0, 10))
        tk.Radiobutton(frm_radio, text="30 天試用", variable=self.expire_var, value="30").pack(side=tk.LEFT)
        tk.Radiobutton(frm_radio, text="1 年授權", variable=self.expire_var, value="365").pack(side=tk.LEFT, padx=10)
        tk.Radiobutton(frm_radio, text="永久授權", variable=self.expire_var, value="PERMANENT").pack(side=tk.LEFT)
        
        tk.Label(grp_input, text="備註 (內部記錄用):").pack(anchor="w")
        self.entry_note = tk.Entry(grp_input, width=40)
        self.entry_note.pack(anchor="w", pady=(0, 20), fill=tk.X)
        
        btn_gen = tk.Button(left_panel, text="🔑 生成並簽署 License Key", 
                            bg="#27AE60", fg="white", font=("Arial", 12, "bold"),
                            command=self.generate_license)
        btn_gen.pack(fill=tk.X, pady=10)
        
        right_panel = tk.Frame(frame)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        tk.Label(right_panel, text="當前使用之公鑰 (Public Key)\n請確保 core/license_auth.py 內的公鑰與此一致:", fg="blue", justify="left").pack(anchor="w")
        self.text_pubkey = tk.Text(right_panel, height=15, width=40, font=("Consolas", 9))
        self.text_pubkey.pack(fill=tk.BOTH, expand=True)

    def setup_history_tab(self, frame):
        toolbar = tk.Frame(frame)
        toolbar.pack(fill=tk.X, padx=5, pady=5)
        tk.Button(toolbar, text="🔄 重新整理", command=self.load_history).pack(side=tk.LEFT)
        tk.Button(toolbar, text="❌ 刪除紀錄", command=self.delete_history).pack(side=tk.LEFT, padx=5)
        
        cols = ("ID", "客戶", "硬體碼", "到期日", "發證時間", "備註")
        self.tree = ttk.Treeview(frame, columns=cols, show='headings')
        for c in cols: self.tree.heading(c, text=c)
        self.tree.column("ID", width=40); self.tree.column("硬體碼", width=150)
        
        sb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.load_history()

    def setup_key_tab(self, frame):
        tk.Label(frame, text="RSA 金鑰對管理", font=("Arial", 12, "bold"), fg="red").pack(pady=20)
        tk.Button(frame, text="⚠️ 重新生成新的 RSA 金鑰對", bg="#C0392B", fg="white", command=self.generate_new_keys).pack(pady=10)
        self.lbl_key_status = tk.Label(frame, text="狀態檢查中...", fg="gray")
        self.lbl_key_status.pack(pady=10)

    # --- 邏輯功能 ---
    def import_from_txt(self):
        path = filedialog.askopenfilename(filetypes=[("Text/JSON", "*.txt *.json"), ("All", "*.*")])
        if not path: return
        
        try:
            content = ""
            try:
                with open(path, 'r', encoding='utf-8') as f: content = f.read()
            except:
                with open(path, 'r', encoding='cp950') as f: content = f.read()
            
            user_val, hwid_val, note_val = "", "", ""
            
            # 解析邏輯
            if content.strip().startswith("{"): # JSON
                data = json.loads(content)
                user_val = data.get("user", "")
                hwid_val = data.get("hw_id", "")
            elif "企業全功能整合系統 - 授權申請單" in content: # 申請單格式
                lines = content.splitlines()
                for i, line in enumerate(lines):
                    clean = line.strip()
                    if "使用者:" in clean:
                        user_val = clean.split(":", 1)[1].strip()
                    elif "硬體特徵碼:" in clean:
                        # 檢查 ID 是否在下一行
                        if i+1 < len(lines):
                            next_line = lines[i+1].strip()
                            if len(next_line) > 20 and "=" not in next_line:
                                hwid_val = next_line
                note_val = "申請單導入"
            else: # 純文字行
                lines = [l.strip() for l in content.splitlines() if l.strip()]
                if len(lines)>=1: user_val = lines[0]
                if len(lines)>=2: hwid_val = lines[1]
                if len(lines)>=3: note_val = lines[2]
            
            self.entry_user.delete(0, tk.END); self.entry_user.insert(0, user_val)
            self.entry_hwid.delete(0, tk.END); self.entry_hwid.insert(0, hwid_val)
            self.entry_note.delete(0, tk.END); self.entry_note.insert(0, note_val)
            messagebox.showinfo("成功", f"導入成功：{user_val}")
            
        except Exception as e:
            messagebox.showerror("錯誤", f"讀取失敗: {e}")

    def check_keys(self):
        priv_path = os.path.join(self.key_dir, "private.pem")
        pub_path = os.path.join(self.key_dir, "public.pem")
        if os.path.exists(priv_path) and os.path.exists(pub_path):
            self.lbl_key_status.config(text="✅ 金鑰對完整", fg="green")
            try:
                with open(pub_path, 'r') as f:
                    self.text_pubkey.delete("1.0", tk.END)
                    self.text_pubkey.insert("1.0", f.read())
            except: pass
        else:
            self.lbl_key_status.config(text="❌ 缺少金鑰", fg="red")

    def generate_new_keys(self):
        if messagebox.askyesno("危險", "確定重新生成金鑰嗎？舊 License 將失效！"):
            try:
                (pub, priv) = rsa.newkeys(2048)
                with open(os.path.join(self.key_dir, "private.pem"), 'wb') as f: f.write(priv.save_pkcs1())
                with open(os.path.join(self.key_dir, "public.pem"), 'wb') as f: f.write(pub.save_pkcs1())
                messagebox.showinfo("成功", "金鑰已生成")
                self.check_keys()
            except Exception as e: messagebox.showerror("錯誤", str(e))

    def generate_license(self):
        user = self.entry_user.get().strip()
        hw_id = self.entry_hwid.get().strip()
        expire = self.expire_var.get()
        note = self.entry_note.get().strip()
        
        if not user or not hw_id: return messagebox.showwarning("警告", "資料不完整")
        priv_path = os.path.join(self.key_dir, "private.pem")
        if not os.path.exists(priv_path): return messagebox.showerror("錯誤", "無私鑰")

        try:
            if expire == "PERMANENT": exp_str = "PERMANENT"
            else: exp_str = (datetime.datetime.now() + timedelta(days=int(expire))).strftime("%Y-%m-%d")

            payload = {"user": user, "hw_id": hw_id, "expire_date": exp_str, "issue_date": datetime.datetime.now().strftime("%Y-%m-%d"), "version": "3.0"}
            data_bytes = json.dumps(payload, sort_keys=True).encode('utf-8')
            
            with open(priv_path, 'rb') as f: priv_key = rsa.PrivateKey.load_pkcs1(f.read())
            sig = base64.b64encode(rsa.sign(data_bytes, priv_key, 'SHA-256')).decode('utf-8')
            
            final_data = {"payload": payload, "signature": sig}
            path = filedialog.asksaveasfilename(defaultextension=".key", filetypes=[("License Key", "*.key")])
            if path:
                with open(path, 'w', encoding='utf-8') as f: json.dump(final_data, f, indent=4)
                self.save_to_history(user, hw_id, exp_str, note)
                messagebox.showinfo("成功", "授權已生成")
        except Exception as e: messagebox.showerror("錯誤", str(e))

    def save_to_history(self, u, h, e, n):
        try:
            conn = sqlite3.connect(self.db_file)
            c = conn.cursor()
            c.execute("INSERT INTO licenses (client_name, hw_id, expire_date, issue_date, remarks) VALUES (?,?,?,?,?)",
                      (u, h, e, datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), n))
            conn.commit(); conn.close(); self.load_history()
        except: pass

    def load_history(self):
        for row in self.tree.get_children(): self.tree.delete(row)
        try:
            conn = sqlite3.connect(self.db_file)
            c = conn.cursor()
            c.execute("SELECT * FROM licenses ORDER BY id DESC")
            for r in c.fetchall(): self.tree.insert("", "end", values=r)
            conn.close()
        except: pass

    def delete_history(self):
        sel = self.tree.selection()
        if sel and messagebox.askyesno("確認", "刪除此紀錄？"):
            rec_id = self.tree.item(sel[0])['values'][0]
            conn = sqlite3.connect(self.db_file)
            conn.execute("DELETE FROM licenses WHERE id=?", (rec_id,))
            conn.commit(); conn.close(); self.load_history()

def run_gui(parent_root=None):
    app = LicenseGeneratorApp(parent_root)
    if not parent_root: app.mainloop()

if __name__ == "__main__":
    run_gui()