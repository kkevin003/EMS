# 檔案路徑: modules/sys_tools/privacy.py
# -*- coding: utf-8 -*-

import os
import glob

class PrivacyCleaner:
    """
    [邏輯層] 瀏覽器隱私資料清理器
    """

    @staticmethod
    def get_paths():
        """動態取得各瀏覽器預設 User Data 路徑"""
        local_app = os.getenv('LOCALAPPDATA')
        roaming_app = os.getenv('APPDATA')
        
        return {
            "Chrome": os.path.join(local_app, r"Google\Chrome\User Data\Default"),
            "Edge": os.path.join(local_app, r"Microsoft\Edge\User Data\Default"),
            "Firefox": os.path.join(roaming_app, r"Mozilla\Firefox\Profiles")
        }

    @staticmethod
    def clean_all():
        """執行清理，回傳統計結果"""
        browsers = PrivacyCleaner.get_paths()
        stats = {}

        # 關鍵字清單：只要檔名包含這些字，就會被視為隱私垃圾
        # 注意：不要刪除 Bookmarks 或 Preferences
        targets = [
            "Cache", "Code Cache", "GPUCache", 
            "History", "Visited Links", 
            "Cookies", "Web Data", 
            "Login Data", "Sessions", "Session Storage"
        ]

        for name, path in browsers.items():
            count = 0
            if not os.path.exists(path):
                stats[name] = 0
                continue

            # Firefox 的 Profile 路徑底下通常還有一層隨機字串資料夾 (*.default-release)
            if name == "Firefox":
                profiles = glob.glob(os.path.join(path, "*.default*"))
                search_paths = profiles
            else:
                search_paths = [path]

            for sp in search_paths:
                # 使用 os.walk 遞迴搜尋
                for root, dirs, files in os.walk(sp):
                    for file in files:
                        # 檢查是否命中目標
                        if any(t in file for t in targets):
                            full_path = os.path.join(root, file)
                            try:
                                os.remove(full_path)
                                count += 1
                            except PermissionError:
                                # 瀏覽器開啟時無法刪除，跳過
                                pass
                            except Exception:
                                pass
            stats[name] = count
        
        return stats

# 單元測試
if __name__ == "__main__":
    print("正在掃描瀏覽器垃圾...")
    res = PrivacyCleaner.clean_all()
    for browser, cnt in res.items():
        print(f"[{browser}] 清除檔案數: {cnt}")
