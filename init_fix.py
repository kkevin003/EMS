# 檔案位置：init_fix.py
import os

def create_init_files():
    # 定義所有需要的資料夾結構 (加入 admin)
    dirs = [
        "core",
        "modules",
        "modules/sys_tools",
        "modules/admin",      # <--- 新增這個
        "modules/office",
        "modules/qms",
        "modules/production",
        "modules/engineering",
        "modules/safety"
    ]
    
    print("正在檢查與修復目錄結構...")
    
    for d in dirs:
        if not os.path.exists(d):
            print(f"建立目錄: {d}")
            os.makedirs(d)
        
        # 建立 __init__.py
        init_file = os.path.join(d, "__init__.py")
        if not os.path.exists(init_file):
            with open(init_file, 'w') as f:
                f.write("")
            print(f"補齊: {init_file}")
            
    print("\n目錄結構修復完成！")

if __name__ == "__main__":
    create_init_files()
