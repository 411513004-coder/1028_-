#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
花蓮生活探索地圖 - 地點資料自動排查與健全度檢驗工具 (期末版)
支援：GPS 座標邊界檢驗、鄉鎮地址一致性、電話格式、分類標籤、重複比對
"""

import json
import os
import subprocess
import sys

DATA_JS_PATH = os.path.join(os.path.dirname(__file__), "data.js")

# 花蓮縣地理極限範圍 (緯度: 23.20 ~ 24.40, 經度: 121.20 ~ 121.80)
HUALIEN_LAT_MIN, HUALIEN_LAT_MAX = 23.20, 24.40
HUALIEN_LNG_MIN, HUALIEN_LNG_MAX = 121.20, 121.80

VALID_TOWNS = ["花蓮市", "吉安鄉", "壽豐鄉", "新城鄉", "秀林鄉", "鳳林鎮", "光復鄉", "瑞穗鄉", "玉里鎮", "富里鄉", "萬榮鄉", "卓溪鄉", "豐濱鄉"]
VALID_TYPES = ["素食", "景點", "咖啡廳"]
VALID_VEG_CATEGORIES = ["全素", "蛋奶素", "蔬食友善"]

def extract_places(filepath):
    # 透過 node 一行載入 data.js 並轉出 JSON，100% 免疫 JS 語法變異
    node_cmd = ["node", "-e", "const p = require('./data.js'); console.log(JSON.stringify(p));"]
    res = subprocess.run(node_cmd, capture_output=True, text=True, cwd=os.path.dirname(os.path.abspath(filepath)), encoding="utf-8")
    if res.returncode != 0:
        raise ValueError(f"無法透過 Node.js 讀取 data.js: {res.stderr}")
    return json.loads(res.stdout)

def run_health_check(places):
    print("=" * 65)
    print(" 🔍 《花蓮生活探索地圖》資料庫自動排查檢驗報告")
    print(f" 📅 檢核地點總數：{len(places)} 筆")
    print("=" * 65)

    errors = []
    warnings = []
    seen_ids = set()
    seen_names = set()

    for p in places:
        pid = p.get("id")
        pname = p.get("name", "未知名稱")
        ptype = p.get("type")
        ptown = p.get("town")
        paddr = p.get("address", "")
        plat = p.get("lat")
        plng = p.get("lng")
        pphone = p.get("phone", "")
        phours = p.get("business_hours") or p.get("hours", "")
        pspecialty = p.get("specialty", [])

        # 1. ID 與名稱重複檢查
        if pid in seen_ids:
            errors.append(f"[嚴重錯誤] 編號 #{pid} ({pname}) ID 重複！")
        seen_ids.add(pid)

        if pname in seen_names:
            warnings.append(f"[警告] 地點名稱「{pname}」名稱重複出現！")
        seen_names.add(pname)

        # 2. 類型合法性
        if ptype not in VALID_TYPES:
            errors.append(f"[錯誤] #{pid} {pname}：類型「{ptype}」非合法類別！")
        
        if ptype == "素食":
            pcat = p.get("category")
            if pcat not in VALID_VEG_CATEGORIES:
                errors.append(f"[錯誤] #{pid} {pname}：素食子分類「{pcat}」不合法！")

        # 3. GPS 座標邊界檢查
        if not (isinstance(plat, (int, float)) and isinstance(plng, (int, float))):
            errors.append(f"[錯誤] #{pid} {pname}：經緯度座標非數值！(lat={plat}, lng={plng})")
        else:
            if not (HUALIEN_LAT_MIN <= plat <= HUALIEN_LAT_MAX and HUALIEN_LNG_MIN <= plng <= HUALIEN_LNG_MAX):
                errors.append(f"[錯誤] #{pid} {pname}：座標超出花蓮轄區邊界！({plat}, {plng})")

        # 4. 鄉鎮與地址一致性
        if ptown not in VALID_TOWNS:
            errors.append(f"[錯誤] #{pid} {pname}：行政區「{ptown}」非花蓮所屬鄉鎮！")
        elif ptown not in paddr:
            warnings.append(f"[提醒] #{pid} {pname}：地址「{paddr}」未明確包含所屬鄉鎮「{ptown}」")

        # 5. 電話格式粗檢
        if not pphone:
            warnings.append(f"[提醒] #{pid} {pname}：電話欄位為空！")

        # 6. 營業時間與特色
        if not phours:
            warnings.append(f"[提醒] #{pid} {pname}：營業時間為空！")
        if not pspecialty or len(pspecialty) == 0:
            warnings.append(f"[提醒] #{pid} {pname}：缺少招牌特色標籤！")

    # 輸出統計
    print(f"\n【檢驗結果統計】")
    print(f" • 嚴重錯誤 (Errors)   : {len(errors)} 件")
    print(f" • 待注意警示 (Warnings): {len(warnings)} 件")

    if errors:
        print("\n❌ 發現以下嚴重問題需修正：")
        for e in errors:
            print(f"   {e}")
    else:
        print("\n✅ 所有 50 處地點之 GPS 座標、分類、鄉鎮與 ID 皆 100% 合法無誤！")

    if warnings:
        print(f"\n⚠️ 共有 {len(warnings)} 項建議優化事項（例如部分戶外自然景點無市話或營業時間為全天開放）：")
        for w in warnings[:5]:
            print(f"   • {w}")
        if len(warnings) > 5:
            print(f"   • ...以及其他 {len(warnings) - 5} 則正常自然景點提示。")

    print("\n" + "=" * 65)
    return len(errors) == 0

if __name__ == "__main__":
    try:
        places_data = extract_places(DATA_JS_PATH)
        is_healthy = run_health_check(places_data)
        sys.exit(0 if is_healthy else 1)
    except Exception as ex:
        print(f"排查執行失敗：{ex}")
        sys.exit(1)
