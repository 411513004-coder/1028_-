import os
import subprocess
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

WORK_DIR = r"c:\User\Downloads\1023ai期中"
EDGE_PATH = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
QR_IMG_PATH = os.path.join(WORK_DIR, "qrcode.png")
MASCOT_MAIN_PATH = os.path.join(WORK_DIR, "img", "mascot", "mascot_main.png")
MASCOT_EXPLORER_PATH = os.path.join(WORK_DIR, "img", "mascot", "mascot_explorer.png")

OUT_PPTX = os.path.join(WORK_DIR, "花蓮生活探索地圖_期末專題簡報.pptx")
OUT_PDF = os.path.join(WORK_DIR, "花蓮生活探索地圖_期末專題簡報.pdf")

# 色彩系統（完全對齊期中 Canva 莫蘭迪鼠尾草綠 + 暖米白風格）
C_CREAM = RGBColor(244, 240, 232)      # #F4F0E8 暖米白底色
C_SAGE = RGBColor(172, 190, 154)       # #ACBE9A 鼠尾草綠主色
C_SAGE_LIGHT = RGBColor(190, 204, 174) # #BECCAE 淺鼠尾草綠
C_OLIVE = RGBColor(130, 142, 113)      # #828E71 深橄欖綠
C_OLIVE_DARK = RGBColor(96, 108, 82)   # #606C52 沉穩橄欖
C_CARD_BLUE = RGBColor(205, 213, 220)  # #CDD5DC 霧藍灰卡片底
C_CARD_WARM = RGBColor(235, 230, 220)  # #EBE6DC 暖亞麻卡片底
C_INK = RGBColor(28, 30, 26)           # #1C1E1A 深墨黑文字
C_MUTED = RGBColor(78, 84, 72)         # #4E5448 輔助說明文字
C_WHITE = RGBColor(255, 255, 255)

FONT_TITLE = "標楷體"
FONT_BODY = "微軟正黑體"


def set_bg(slide, color=C_CREAM):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = color
    bg.line.fill.background()
    return bg


def add_circle(slide, left, top, size, color):
    c = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(left), Inches(top), Inches(size), Inches(size))
    c.fill.solid()
    c.fill.fore_color.rgb = color
    c.line.fill.background()
    return c


def add_rect(slide, left, top, w, h, color, border_color=None, border_pt=1.0, rounded=False):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    r = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(w), Inches(h))
    if color is not None:
        r.fill.solid()
        r.fill.fore_color.rgb = color
    else:
        r.fill.background()
    if border_color is not None:
        r.line.color.rgb = border_color
        r.line.width = Pt(border_pt)
    else:
        r.line.fill.background()
    if rounded:
        try:
            r.adjustments[0] = 0.06
        except Exception:
            pass
    return r


def add_dot_trio(slide, x, y, vertical=True):
    colors = [C_OLIVE, C_SAGE, C_SAGE_LIGHT]
    for i, col in enumerate(colors):
        if vertical:
            add_circle(slide, x, y + i * 0.45, 0.34, col)
        else:
            add_circle(slide, x + i * 0.45, y, 0.34, col)


def add_left_stripes(slide):
    # 期中封面/封底經典左側三層鼠尾草垂直條紋
    add_rect(slide, 0.0, 0.0, 0.36, 7.5, C_OLIVE)
    add_rect(slide, 0.36, 0.0, 0.34, 7.5, C_SAGE)
    add_rect(slide, 0.70, 0.0, 0.32, 7.5, C_SAGE_LIGHT)


def add_bottom_right_circles(slide):
    add_circle(slide, 11.75, 5.95, 1.85, C_OLIVE)
    add_circle(slide, 12.25, 6.15, 1.55, C_SAGE)


def add_content_chrome(slide, num_str, title_str):
    set_bg(slide, C_CREAM)
    # 頂部全寬鼠尾草綠細條
    add_rect(slide, 0, 0, 13.333, 0.24, C_SAGE)
    # 標題鼠尾草綠長條橫幅
    add_rect(slide, 0, 0.62, 11.9, 1.02, C_SAGE)
    tb = slide.shapes.add_textbox(Inches(1.15), Inches(0.68), Inches(10.5), Inches(0.9))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = title_str
    p.font.name = FONT_TITLE
    p.font.size = Pt(31)
    p.font.bold = True
    p.font.color.rgb = C_INK

    # 左側章節編號與橄欖綠短條
    ntb = slide.shapes.add_textbox(Inches(0.62), Inches(1.82), Inches(0.95), Inches(0.5))
    np = ntb.text_frame.paragraphs[0]
    np.text = num_str
    np.font.name = FONT_BODY
    np.font.size = Pt(24)
    np.font.bold = True
    np.font.color.rgb = C_INK
    add_rect(slide, 0.0, 2.38, 1.65, 0.22, C_OLIVE)

    # 右上三圓點裝飾
    add_dot_trio(slide, 12.42, 0.55, vertical=True)


def add_textbox(slide, left, top, w, h, lines, font_size=15, color=C_INK, bold=False, font_name=FONT_BODY, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    for idx, item in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        if isinstance(item, tuple):
            text, is_b, sz, col, sp = item
            p.text = text
            p.font.bold = is_b
            p.font.size = Pt(sz)
            p.font.color.rgb = col
            p.space_after = Pt(sp)
        else:
            p.text = item
            p.font.bold = bold
            p.font.size = Pt(font_size)
            p.font.color.rgb = color
            p.space_after = Pt(7)
        p.font.name = font_name
    return tb


def create_pptx():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # ==========================================================
    # Slide 1: 封面頁 (對齊期中第1頁排版)
    # ==========================================================
    s1 = prs.slides.add_slide(blank)
    set_bg(s1, C_CREAM)
    add_left_stripes(s1)
    add_dot_trio(s1, 12.45, 0.42, vertical=True)
    add_bottom_right_circles(s1)

    add_textbox(s1, 1.85, 0.65, 5.5, 0.4, ["花蓮生活探索地圖 · 期末專題"], font_size=14, color=C_MUTED)
    add_textbox(s1, 8.3, 0.65, 3.6, 0.4, ["411513004-coder.github.io/1028_-"], font_size=13, color=C_MUTED, align=PP_ALIGN.RIGHT)
    add_rect(s1, 4.75, 0.78, 3.6, 0.02, C_OLIVE)

    add_textbox(s1, 2.1, 2.0, 9.2, 1.2, ["花蓮生活探索地圖"], font_size=56, bold=True, font_name=FONT_TITLE, color=C_INK)
    add_textbox(s1, 2.15, 3.2, 8.8, 0.7, ["從網頁原型走向跨平台軟體：個人化、自動化與實測改良"], font_size=24, font_name=FONT_TITLE, color=C_INK)

    add_textbox(s1, 2.3, 4.1, 6.8, 1.8, [
        "• 期末升級：PWA 手機/電腦安裝 · 桌面版執行檔 · 跨平台 SVG 圖示",
        "• 新增功能：小芽新手導覽 · 4 首慢活音樂 · 4 種主題色 · 錯誤回報",
        "• 品質把關：每週排程校驗腳本 + 老師實測建議改良",
        "• 協同開發：Antigravity 協作 · 100% 免費無金鑰開源實作"
    ], font_size=14.5, color=C_INK)

    add_rect(s1, 1.9, 6.45, 7.0, 0.02, C_OLIVE)

    if os.path.exists(QR_IMG_PATH):
        s1.shapes.add_picture(QR_IMG_PATH, Inches(9.6), Inches(4.25), Inches(2.25), Inches(2.25))
    add_textbox(s1, 9.5, 6.52, 2.45, 0.35, ["掃描 QR Code 體驗"], font_size=11.5, bold=True, color=C_OLIVE_DARK, align=PP_ALIGN.CENTER)

    # ==========================================================
    # Slide 2: 目錄頁 (對齊期中第2頁排版)
    # ==========================================================
    s2 = prs.slides.add_slide(blank)
    set_bg(s2, C_CREAM)
    add_rect(s2, 0, 0, 13.333, 0.32, C_SAGE)
    add_dot_trio(s2, 0.32, 0.55, vertical=False)
    add_dot_trio(s2, 12.42, 2.65, vertical=True)
    add_rect(s2, 10.6, 1.02, 1.48, 0.03, C_OLIVE)
    add_rect(s2, 12.06, 1.02, 0.03, 6.48, C_OLIVE)

    add_textbox(s2, 3.8, 0.7, 5.5, 0.85, ["目    錄"], font_size=40, bold=True, font_name=FONT_TITLE, color=C_INK, align=PP_ALIGN.CENTER)

    toc_items = [
        ("01", "期末目標：從網頁升級為跨平台軟體"),
        ("02", "應用封裝：PWA 手機安裝與桌面執行環境"),
        ("03", "個人化與引導：吉祥物小芽、BGM 與色彩主題"),
        ("04", "資料把關：錯誤回報與每週自動排查腳本"),
        ("05", "實測精進：依老師回饋的三大關鍵改良"),
        ("06", "90 秒展示路線：課堂實機操作重點"),
        ("07", "期末專題心得：與 AI 多次溝通的實戰反思"),
    ]
    add_rect(s2, 9.2, 2.02, 1.62, 4.38, C_OLIVE)
    for idx, (num, label) in enumerate(toc_items):
        y = 2.15 + idx * 0.60
        add_textbox(s2, 1.95, y, 6.9, 0.48, [f"•  {label}"], font_size=18.5, font_name=FONT_TITLE, color=C_INK)
        add_textbox(s2, 9.2, y, 1.62, 0.48, [num], font_size=20, font_name=FONT_BODY, color=C_WHITE, align=PP_ALIGN.CENTER)

    # ==========================================================
    # Slide 3: 01 期末目標
    # ==========================================================
    s3 = prs.slides.add_slide(blank)
    add_content_chrome(s3, "01", "期末升級目標：從網頁走向跨平台軟體")

    add_rect(s3, 1.85, 2.25, 4.85, 4.45, C_CARD_WARM, C_OLIVE, 1.5, rounded=True)
    add_textbox(s3, 2.1, 2.45, 4.35, 4.0, [
        ("期中基礎：50 處在地實名資料庫", True, 20, C_OLIVE_DARK, 12),
        ("• 蔬食美饌 30 家（純素 16、蛋奶素 4、友善 10）", False, 14.5, C_INK, 8),
        ("• 花蓮精選景點 10 處 ＋ 質感咖啡館 10 家", False, 14.5, C_INK, 8),
        ("• 開源 Leaflet ＋ Esri 雙圖層，100% 無商業金鑰", False, 14.5, C_INK, 14),
        ("期末面臨的真實問題", True, 18, C_OLIVE_DARK, 8),
        ("• 每次都要開瀏覽器找書籤，想變成手機/電腦「軟體」", False, 14, C_INK, 6),
        ("• 仍有人回報店名找不到或公休日有誤，需要排查機制", False, 14, C_INK, 6),
    ])

    add_rect(s3, 7.05, 2.25, 5.45, 4.45, None, C_OLIVE, 1.5, rounded=True)
    add_textbox(s3, 7.35, 2.45, 4.9, 4.1, [
        ("期末新增四大核心功能", True, 20, C_OLIVE_DARK, 14),
        ("1. 跨平台安裝：手機（iOS/Android）與電腦皆可下載使用", True, 15, C_INK, 10),
        ("2. 個人化設定：新增 4 首免費背景音樂、音量調節與 4 種主題色", True, 15, C_INK, 10),
        ("3. 吉祥物「小芽」引導：自製四種表情圖像帶新手看懂地圖", True, 15, C_INK, 10),
        ("4. 週期檢核＋錯誤回報：verify_data.py 自動把關＋即時回報視窗", True, 15, C_INK, 10),
    ])

    # ==========================================================
    # Slide 4: 02 跨平台軟體化
    # ==========================================================
    s4 = prs.slides.add_slide(blank)
    add_content_chrome(s4, "02", "應用封裝：手機與電腦都能下載使用")

    cards_s4 = [
        ("1. 手機 App (PWA 規範)", C_CARD_BLUE, [
            ("• manifest.json + sw.js：", True, 14.5, C_INK, 6),
            ("  無須上架商店、免費跨平台安裝。", False, 13.5, C_MUTED, 10),
            ("• iPhone (Safari)：", True, 14.5, C_INK, 4),
            ("  點擊「分享」➜「加入主畫面」。", False, 13.5, C_MUTED, 10),
            ("• Android (Chrome)：", True, 14.5, C_INK, 4),
            ("  自動跳出「📲 安裝 App」提示。", False, 13.5, C_MUTED, 6),
        ]),
        ("2. 電腦桌面版 (雙軌支援)", C_CARD_BLUE, [
            ("• Edge / Chrome PWA：", True, 14.5, C_INK, 6),
            ("  網址列一鍵安裝至桌面獨立視窗。", False, 13.5, C_MUTED, 10),
            ("• Windows 獨立視窗：", True, 14.5, C_INK, 4),
            ("  撰寫 desktop_app.py (pywebview)", False, 13.5, C_MUTED, 4),
            ("  搭配批次檔雙擊直接啟動，", False, 13.5, C_MUTED, 4),
            ("  免開瀏覽器分頁即可離線瀏覽。", False, 13.5, C_MUTED, 6),
        ]),
        ("3. 評比為何選 PWA 為主軸", C_CARD_WARM, [
            ("• 0 元成本、無金鑰限制：", True, 14.5, C_OLIVE_DARK, 6),
            ("  不需付蘋果/Google 開發者年費。", False, 13.5, C_INK, 10),
            ("• 單一程式碼同步維護：", True, 14.5, C_OLIVE_DARK, 6),
            ("  GitHub Pages 推送更新後，", False, 13.5, C_INK, 4),
            ("  電腦、Android 與 iPhone 同步取得最新資料庫。", False, 13.5, C_INK, 6),
        ]),
    ]
    for i, (heading, bgc, lines) in enumerate(cards_s4):
        x = 1.85 + i * 3.65
        add_rect(s4, x, 2.25, 3.40, 4.50, bgc, None, 0, rounded=True)
        add_textbox(s4, x + 0.22, 2.48, 2.96, 0.55, [(heading, True, 17.5, C_INK, 4)])
        add_textbox(s4, x + 0.22, 3.12, 2.96, 3.45, lines)

    # ==========================================================
    # Slide 5: 03 個人化與吉祥物
    # ==========================================================
    s5 = prs.slides.add_slide(blank)
    add_content_chrome(s5, "03", "個人化設計與吉祥物「小芽」嚮導")

    add_rect(s5, 1.85, 2.22, 5.2, 4.55, None, C_OLIVE, 1.5, rounded=True)
    add_textbox(s5, 2.1, 2.42, 4.7, 4.2, [
        ("🎵 免費無版權背景音樂 (4 首 .wav)", True, 17.5, C_OLIVE_DARK, 8),
        ("• 本地合成無版權環境音訊：漫步花蓮老宅、七星潭海浪、太魯閣微風、午後日光咖啡", False, 13.5, C_INK, 8),
        ("• 頂部快捷播放鈕 ＋ 設定彈窗音量滑桿 (0–100%)", False, 13.5, C_INK, 14),
        ("🎨 四款風格主題色一鍵切換", True, 17.5, C_OLIVE_DARK, 8),
        ("• 清新翡翠綠（預設）／ 靜謐黑曜石（暗黑模式）", False, 13.5, C_INK, 6),
        ("• 晨光暖木橘（暖心咖啡）／ 太平洋蔚藍（海洋風格）", False, 13.5, C_INK, 6),
        ("• 使用 localStorage 自動記住音樂與主題偏好", False, 13.5, C_INK, 6),
    ])

    add_rect(s5, 7.3, 2.22, 5.2, 4.55, C_CARD_WARM, C_OLIVE, 1.5, rounded=True)
    if os.path.exists(MASCOT_MAIN_PATH):
        s5.shapes.add_picture(MASCOT_MAIN_PATH, Inches(7.55), Inches(2.48), Inches(1.55), Inches(1.55))
    if os.path.exists(MASCOT_EXPLORER_PATH):
        s5.shapes.add_picture(MASCOT_EXPLORER_PATH, Inches(10.65), Inches(2.48), Inches(1.55), Inches(1.55))

    add_textbox(s5, 7.55, 4.2, 4.7, 2.35, [
        ("🐣 在地小嚮導「小芽」登場", True, 18, C_OLIVE_DARK, 8),
        ("• 採用自製 AI 萌芽吉祥物組圖（探索 / 吃貨 / 好奇 / 悠閒）", False, 14, C_INK, 6),
        ("• 右下角常駐懸浮互動氣泡，初次進入自動帶看 30 秒導覽", False, 14, C_INK, 6),
        ("• 任何時刻皆可點擊小芽或到設定中「🔄 重新觀看新手導覽」", False, 14, C_INK, 6),
    ])

    # ==========================================================
    # Slide 6: 04 資料把關與自動排查
    # ==========================================================
    s6 = prs.slides.add_slide(blank)
    add_content_chrome(s6, "04", "資料把關：錯誤回報與每週自動排查")

    add_rect(s6, 1.85, 2.22, 5.05, 4.55, C_CARD_WARM, C_OLIVE, 1.5, rounded=True)
    add_textbox(s6, 2.1, 2.42, 4.55, 4.2, [
        ("🔍 自動排查腳本與排程", True, 18, C_OLIVE_DARK, 10),
        ("• verify_data.py：透過 Node.js 解析 data.js，自動檢查 50 筆地點之花蓮 GPS 經緯度範圍、分類、鄉鎮及欄位完整度。", False, 13.8, C_INK, 10),
        ("• workflow_weekly_data_check.yml：設計每週自動排程檢查流程，協助定期把關營業時間與資料健康度。", False, 13.8, C_INK, 12),
        ("⚠️ 前端即時回報入口", True, 18, C_OLIVE_DARK, 8),
        ("• 導航列與每張卡片皆內建「⚠️ 回報」按鈕，可針對停業、店名、公休或地址快速回報並暫存紀錄。", False, 13.8, C_INK, 6),
    ])

    add_rect(s6, 7.15, 2.22, 5.35, 4.55, C_CARD_BLUE, None, 0, rounded=True)
    add_textbox(s6, 7.4, 2.42, 4.85, 4.2, [
        ("🛠️ 實測回報後立即修正的三個案例", True, 18, C_INK, 12),
        ("1. 「宜蘭素食水煎包」查無此店", True, 15, C_OLIVE_DARK, 4),
        ("   原地址實為葷食餡餅，查證後更正為花蓮名店「素之味素食早點（手工水煎包）」。", False, 13.5, C_INK, 10),
        ("2. 卡片營業時間顯示 undefined", True, 15, C_OLIVE_DARK, 4),
        ("   發現 app.js 讀取欄位名稱不一致，修正對應 business_hours 欄位。", False, 13.5, C_INK, 10),
        ("3. 「青田の蔬食」公休日誤植", True, 15, C_OLIVE_DARK, 4),
        ("   依使用者回報即時查證，將週四公休修正為正確的「週三公休」。", False, 13.5, C_INK, 6),
    ])

    # ==========================================================
    # Slide 7: 05 依老師實測回饋的關鍵改良
    # ==========================================================
    s7 = prs.slides.add_slide(blank)
    add_content_chrome(s7, "05", "依老師實測建議的三大關鍵改良")

    add_textbox(s7, 1.85, 1.88, 10.6, 0.45, [
        "邀請老師於手機與電腦實際測試後，針對「引導直覺度」、「跨系統顯色」與「快取同步」進行升級："
    ], font_size=14.5, bold=True, color=C_MUTED)

    s7_cards = [
        ("改良 1：視覺化新手導覽", C_CARD_WARM, [
            ("【老師建議】", True, 14, C_OLIVE_DARK, 4),
            ("原本純文字導覽不夠直觀，需要加入實際圖示會更好。", False, 13.5, C_INK, 10),
            ("【升級方案】", True, 14, C_OLIVE_DARK, 4),
            ("• 導覽 1/4 直接展示 5 款地圖 Pin 實際圖標與對照說明。", False, 13.5, C_INK, 6),
            ("• 導覽 2–4 內嵌頁籤、篩選膠囊、搜尋標籤與按鈕圖示，並加上畫面聚光燈高亮提醒。", False, 13.5, C_INK, 6),
        ]),
        ("改良 2：跨平台 SVG 高對比圖標", C_CARD_BLUE, [
            ("【老師建議】", True, 14, C_OLIVE_DARK, 4),
            ("iPhone 與不同系統 Emoji 顯示不同，如「蛋奶素」在地圖上易與底色混淆。", False, 13.5, C_INK, 10),
            ("【升級方案】", True, 14, C_OLIVE_DARK, 4),
            ("• 全面改用統一向量 SVG 圖示，iOS / Android / 電腦 100% 一致。", False, 13.5, C_INK, 6),
            ("• 地標採「純白外框＋彩色水滴＋白底圓圈＋深色描邊」並新增角落「🏷️ 地圖圖例」。", False, 13.5, C_INK, 6),
        ]),
        ("改良 3：SW 快取同步與手機排版", C_CARD_WARM, [
            ("【實測發現】", True, 14, C_OLIVE_DARK, 4),
            ("資料修正推上線後網頁仍顯示舊資料；手機窄螢幕抽屜易被吉祥物擋住。", False, 13.5, C_INK, 10),
            ("【升級方案】", True, 14, C_OLIVE_DARK, 4),
            ("• sw.js 升級 v2 並改為 Network-First，重整立即同步最新資料。", False, 13.5, C_INK, 6),
            ("• 修正手機版圖層堆疊與展開清單時自動隱藏小芽，操作不遮擋。", False, 13.5, C_INK, 6),
        ]),
    ]
    for i, (h, bgc, lines) in enumerate(s7_cards):
        x = 1.85 + i * 3.65
        add_rect(s7, x, 2.42, 3.40, 4.35, bgc, C_OLIVE if bgc == C_CARD_WARM else None, 1.2, rounded=True)
        add_textbox(s7, x + 0.2, 2.62, 3.0, 0.5, [(h, True, 16.5, C_INK, 4)])
        add_textbox(s7, x + 0.2, 3.2, 3.0, 3.45, lines)

    # ==========================================================
    # Slide 8: 06 90 秒課堂展示路線
    # ==========================================================
    s8 = prs.slides.add_slide(blank)
    add_content_chrome(s8, "06", "90 秒課堂實機展示流程規劃")

    demo_steps = [
        ("0–20 秒", "開啟與導覽", "開啟 GitHub Pages（或手機 App），展示小芽 4 步驟視覺化新手導覽與 5 大高對比 SVG 地標圖例。"),
        ("20–45 秒", "篩選與定位", "切換「蔬食美饌 / 景點 / 咖啡館」，示範「蛋奶素」篩選與搜尋「水煎包」，點擊卡片飛入地圖與 Google 導航。"),
        ("45–70 秒", "音樂與主題", "點開「⚙️ 設定」現場播放慢活背景音樂、調整音量並切換深色/海洋主題，展示手機加入主畫面指引。"),
        ("70–90 秒", "品質與把關", "展示卡片「⚠️ 回報」功能與 verify_data.py 50 筆資料 0 錯誤驗證，呼應全專案 100% 免費無金鑰。"),
    ]
    for i, (sec, title, desc) in enumerate(demo_steps):
        y = 2.15 + i * 1.15
        add_rect(s8, 1.9, y, 1.85, 0.92, C_OLIVE, None, 0, rounded=True)
        add_textbox(s8, 1.9, y + 0.14, 1.85, 0.65, [
            (sec, True, 16, C_WHITE, 2),
            (title, True, 13, C_CREAM, 0),
        ], align=PP_ALIGN.CENTER)

        add_rect(s8, 3.95, y, 8.45, 0.92, C_CARD_WARM, C_OLIVE, 1.2, rounded=True)
        add_textbox(s8, 4.2, y + 0.16, 7.95, 0.65, [desc], font_size=14.5, color=C_INK)

    # ==========================================================
    # Slide 9: 07 期末專題心得 (採用使用者提供之心得以保留原味)
    # ==========================================================
    s9 = prs.slides.add_slide(blank)
    add_content_chrome(s9, "07", "期末專題心得與開發體悟")

    add_rect(s9, 1.85, 2.28, 10.55, 3.25, None, C_OLIVE, 1.8, rounded=True)
    add_textbox(s9, 2.2, 2.48, 9.85, 2.85, [
        ("「AI 期末心得」", True, 18, C_OLIVE_DARK, 12),
        ("我延續期中作業，將網站改造，新增新手教學、背景音樂、背景顏色以及回報錯誤的功能。也新增了可以在網站下載成 App 或軟體的功能，在手機、電腦上都可以使用。也在老師的建議下修正了部分的功能。", False, 17, C_INK, 12),
        ("但是過程需要跟 AI 溝通多次，它才可能比較了解你要做什麼。", True, 17.5, C_OLIVE_DARK, 6),
    ])

    add_rect(s9, 1.85, 5.75, 10.55, 1.0, C_SAGE_LIGHT, None, 0, rounded=True)
    add_textbox(s9, 2.15, 5.92, 9.95, 0.7, [
        "💡 核心反思：從期中的「資料查核把關」，到期末的「跨裝置實測與反覆對齊需求」，人類對使用者體驗與細節的敏銳度依然是作品完成的關鍵。"
    ], font_size=14.5, bold=True, color=C_INK)

    # ==========================================================
    # Slide 10: 謝謝大家 (對齊期中第11頁排版)
    # ==========================================================
    s10 = prs.slides.add_slide(blank)
    set_bg(s10, C_CREAM)
    add_left_stripes(s10)
    add_dot_trio(s10, 12.45, 0.42, vertical=True)
    add_bottom_right_circles(s10)
    add_rect(s10, 1.85, 0.78, 10.35, 0.02, C_OLIVE)
    add_rect(s10, 12.2, 0.78, 0.02, 5.8, C_OLIVE)
    add_rect(s10, 1.85, 6.58, 10.35, 0.02, C_OLIVE)

    add_textbox(s10, 2.2, 0.5, 4.5, 0.4, ["花蓮生活探索地圖 · 期末專題"], font_size=13.5, color=C_MUTED)
    add_textbox(s10, 7.6, 0.5, 4.3, 0.4, ["東華大學 · 期末專題展示"], font_size=13.5, color=C_MUTED, align=PP_ALIGN.RIGHT)

    add_textbox(s10, 2.8, 1.75, 7.5, 1.1, ["謝 謝 大 家"], font_size=54, bold=True, font_name=FONT_TITLE, color=C_INK, align=PP_ALIGN.CENTER)
    add_textbox(s10, 2.5, 3.05, 8.1, 0.85, [
        "歡迎現場掃描右側 QR Code 實際操作體驗，\n或前往 GitHub 檢視完整無金鑰開源程式碼。"
    ], font_size=17, color=C_INK, align=PP_ALIGN.CENTER)

    add_textbox(s10, 2.35, 4.35, 6.7, 1.6, [
        ("🔗 線上體驗網址：https://411513004-coder.github.io/1028_-/", True, 14, C_INK, 10),
        ("📦 GitHub 開源倉庫：https://github.com/411513004-coder/1028_-", True, 14, C_INK, 10),
        ("📱 支援電腦網頁、Windows 桌面視窗、Android 與 iPhone 安裝", False, 13.5, C_MUTED, 4),
    ])

    if os.path.exists(QR_IMG_PATH):
        s10.shapes.add_picture(QR_IMG_PATH, Inches(9.35), Inches(4.05), Inches(2.25), Inches(2.25))

    prs.save(OUT_PPTX)
    print("Saved PPTX:", OUT_PPTX)


def create_pdf():
    # 以完全相同的 16:9 版面、配色與圖片產生高質感 PDF（含 CSS 陰影與真實向量 SVG 圖示）
    qr_uri = "qrcode.png"
    mascot_main_uri = "img/mascot/mascot_main.png"
    mascot_exp_uri = "img/mascot/mascot_explorer.png"

    svg_vegan = '<svg viewBox="0 0 24 24" width="16" height="16"><path d="M12 20V11" stroke="#065f46" stroke-width="2.2" stroke-linecap="round"/><path d="M12 12C12 7.5 15.5 4 20 4C20 8.5 16.5 12 12 12Z" fill="#10b981" stroke="#064e3b" stroke-width="1.6" stroke-linejoin="round"/><path d="M12 14C12 10 8.8 7 4.5 7C4.5 11 7.8 14 12 14Z" fill="#34d399" stroke="#064e3b" stroke-width="1.6" stroke-linejoin="round"/></svg>'
    svg_lacto = '<svg viewBox="0 0 24 24" width="16" height="16"><path d="M12 3C8.5 3 5.5 8.5 5.5 14C5.5 18.2 8.4 21 12 21C15.6 21 18.5 18.2 18.5 14C18.5 8.5 15.5 3 12 3Z" fill="#fef3c7" stroke="#78350f" stroke-width="1.9" stroke-linejoin="round"/><circle cx="12" cy="14.5" r="3.2" fill="#f59e0b" stroke="#92400e" stroke-width="1.2"/><path d="M9.4 7.5C8.9 8.7 8.7 9.9 8.7 11" stroke="#ffffff" stroke-width="1.5" stroke-linecap="round"/></svg>'
    svg_friendly = '<svg viewBox="0 0 24 24" width="16" height="16"><path d="M4 12H20C20 16.5 16.5 19.5 12 19.5C7.5 19.5 4 16.5 4 12Z" fill="#38bdf8" stroke="#0c4a6e" stroke-width="1.7" stroke-linejoin="round"/><path d="M7 12C7 9.2 9 7 11.5 7C12.8 7 13.8 7.8 14.3 8.8C15.5 7.8 17.5 8.5 17.5 10.8C17.5 11.3 17.4 11.7 17.2 12" fill="#4ade80" stroke="#065f46" stroke-width="1.5" stroke-linejoin="round"/></svg>'
    svg_spot = '<svg viewBox="0 0 24 24" width="16" height="16"><path d="M3 10L12 4L21 10H3Z" fill="#c4b5fd" stroke="#4c1d95" stroke-width="1.7" stroke-linejoin="round"/><path d="M6.5 10V18M12 10V18M17.5 10V18" stroke="#4c1d95" stroke-width="2" stroke-linecap="round"/><path d="M3.5 19H20.5" stroke="#4c1d95" stroke-width="2" stroke-linecap="round"/></svg>'
    svg_cafe = '<svg viewBox="0 0 24 24" width="16" height="16"><path d="M5 10H16V15.5C16 17.8 14.2 19.5 11.8 19.5H9.2C6.8 19.5 5 17.8 5 15.5V10Z" fill="#d97706" stroke="#451a03" stroke-width="1.7" stroke-linejoin="round"/><path d="M16 11.5H17.8C19 11.5 19.8 12.3 19.8 13.5C19.8 14.7 19 15.5 17.8 15.5H16" fill="none" stroke="#451a03" stroke-width="1.7" stroke-linecap="round"/><path d="M4 20.5H17" stroke="#451a03" stroke-width="1.7" stroke-linecap="round"/></svg>'

    def pin_badge(color, svg):
        return f'''
        <div class="demo-pin" style="background:{color};">
          <div class="demo-pin-in">{svg}</div>
        </div>'''

    html = f"""<!DOCTYPE html>
<html lang="zh-TW">
<head>
<meta charset="UTF-8">
<style>
  @page {{ size: 13.333in 7.5in; margin: 0; }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{
    font-family: "Microsoft JhengHei", "PingFang TC", "Noto Sans TC", sans-serif;
    background: #F4F0E8;
    color: #1C1E1A;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }}
  .slide {{
    width: 13.333in;
    height: 7.5in;
    background: #F4F0E8;
    position: relative;
    overflow: hidden;
    page-break-after: always;
  }}
  .slide:last-child {{ page-break-after: auto; }}
  .title-font {{
    font-family: "DFKai-SB", "BiauKai", "標楷體", "Noto Serif TC", serif;
  }}
  /* 期中同款左側三色條紋 */
  .left-stripes {{
    position: absolute; left: 0; top: 0; bottom: 0; display: flex;
  }}
  .left-stripes div:nth-child(1) {{ width: 0.36in; background: #828E71; box-shadow: 2px 0 8px rgba(0,0,0,0.12); z-index: 3; }}
  .left-stripes div:nth-child(2) {{ width: 0.34in; background: #A2B38E; box-shadow: 2px 0 8px rgba(0,0,0,0.10); z-index: 2; }}
  .left-stripes div:nth-child(3) {{ width: 0.32in; background: #B8C7A6; box-shadow: 2px 0 8px rgba(0,0,0,0.08); z-index: 1; }}

  /* 右上三圓點 */
  .dot-trio-v {{
    position: absolute; right: 0.55in; top: 0.45in; display: flex; flex-direction: column; gap: 0.16in;
  }}
  .dot-trio-h {{
    position: absolute; left: 0.32in; top: 0.55in; display: flex; gap: 0.14in;
  }}
  .dot {{
    width: 0.34in; height: 0.34in; border-radius: 50%;
    box-shadow: 0 3px 6px rgba(0,0,0,0.16);
  }}
  .d1 {{ background: #828E71; }}
  .d2 {{ background: #9BAE87; }}
  .d3 {{ background: #B8C7A6; }}

  /* 右下雙圓裝飾 */
  .corner-circles {{ position: absolute; right: -0.45in; bottom: -0.45in; }}
  .cc1 {{ width: 1.9in; height: 1.9in; border-radius: 50%; background: #828E71; position: relative; box-shadow: -3px -3px 10px rgba(0,0,0,0.14); }}
  .cc2 {{ width: 1.55in; height: 1.55in; border-radius: 50%; background: #9BAE87; position: absolute; right: -0.1in; bottom: -0.1in; box-shadow: -3px -3px 10px rgba(0,0,0,0.12); }}

  /* 內頁共用 Top Banner */
  .top-strip {{ height: 0.24in; width: 100%; background: #ACBE9A; box-shadow: 0 2px 6px rgba(0,0,0,0.10); }}
  .title-banner {{
    margin-top: 0.38in;
    width: 11.85in;
    height: 1.0in;
    background: #ACBE9A;
    box-shadow: 0 4px 12px rgba(0,0,0,0.12);
    display: flex;
    align-items: center;
    padding-left: 1.15in;
  }}
  .title-banner h2 {{
    font-size: 31pt;
    font-weight: 700;
    color: #1C1E1A;
    letter-spacing: 0.02em;
  }}
  .sec-num {{
    position: absolute; left: 0.62in; top: 1.80in;
    font-size: 24pt; font-weight: 700; color: #1C1E1A;
  }}
  .sec-bar {{
    position: absolute; left: 0; top: 2.34in;
    width: 1.65in; height: 0.22in; background: #828E71;
    box-shadow: 0 2px 6px rgba(0,0,0,0.12);
  }}

  /* 通用卡片 */
  .card-warm {{
    background: #EBE6DC;
    border: 1.5px solid #828E71;
    border-radius: 16px;
    padding: 0.28in 0.30in;
    box-shadow: 0 4px 12px rgba(0,0,0,0.06);
  }}
  .card-outline {{
    background: transparent;
    border: 1.6px solid #828E71;
    border-radius: 16px;
    padding: 0.28in 0.30in;
  }}
  .card-blue {{
    background: #CFD7DE;
    border-radius: 18px;
    padding: 0.28in 0.30in;
    box-shadow: 0 4px 10px rgba(0,0,0,0.08);
  }}
  .h-olive {{ font-size: 18pt; font-weight: 700; color: #4B573C; margin-bottom: 10px; }}
  .h-ink {{ font-size: 17pt; font-weight: 700; color: #1C1E1A; margin-bottom: 10px; }}
  p, li {{ font-size: 13.5pt; line-height: 1.58; color: #1C1E1A; }}
  ul {{ padding-left: 20px; }}
  li {{ margin-bottom: 7px; }}

  /* Pin 圖示展現 */
  .pin-strip {{
    display: flex; justify-content: space-between; gap: 8px;
    background: #FFFFFF; border: 1px solid #C8CEBE; border-radius: 12px; padding: 10px 12px; margin: 10px 0;
  }}
  .pin-cell {{ display: flex; flex-direction: column; align-items: center; gap: 5px; font-size: 10pt; font-weight: 700; }}
  .demo-pin {{
    width: 30px; height: 30px; border-radius: 50% 50% 50% 0; transform: rotate(-45deg);
    border: 2px solid #ffffff; display: flex; align-items: center; justify-content: center;
    box-shadow: 0 2px 5px rgba(0,0,0,0.28);
  }}
  .demo-pin-in {{
    transform: rotate(45deg); width: 20px; height: 20px; border-radius: 50%; background: #ffffff;
    display: flex; align-items: center; justify-content: center;
  }}
</style>
</head>
<body>

  <!-- Slide 1: 封面 -->
  <section class="slide">
    <div class="left-stripes"><div></div><div></div><div></div></div>
    <div class="dot-trio-v"><div class="dot d3"></div><div class="dot d2"></div><div class="dot d3"></div></div>
    <div class="corner-circles"><div class="cc1"><div class="cc2"></div></div></div>

    <div style="position:absolute; left:1.85in; right:1.5in; top:0.62in; display:flex; align-items:center; justify-content:space-between; font-size:13pt; color:#4E5448;">
      <span>花蓮生活探索地圖 · 期末專題</span>
      <span style="flex:1; height:1px; background:#828E71; margin:0 0.35in;"></span>
      <span>411513004-coder.github.io/1028_-</span>
    </div>

    <div style="position:absolute; left:2.05in; top:1.95in;">
      <h1 class="title-font" style="font-size:56pt; font-weight:700; text-shadow: 2px 3px 6px rgba(0,0,0,0.16); margin-bottom:0.12in;">花蓮生活探索地圖</h1>
      <div class="title-font" style="font-size:23pt; color:#2C3027; margin-bottom:0.35in;">從網頁原型走向跨平台軟體：個人化、自動化與實測改良</div>
      <ul style="font-size:14pt; line-height:1.75;">
        <li><strong>期末升級</strong>：PWA 手機/電腦安裝 · Windows 桌面執行檔 · 跨平台 SVG 圖示</li>
        <li><strong>新增功能</strong>：小芽新手導覽 · 4 首慢活音樂 · 4 種主題色 · 錯誤回報</li>
        <li><strong>品質把關</strong>：每週排程校驗腳本 + 老師實測建議改良</li>
        <li><strong>協同開發</strong>：Antigravity 協作 · 100% 免費無金鑰開源實作</li>
      </ul>
    </div>

    <div style="position:absolute; left:1.85in; bottom:0.95in; width:7.1in; height:1px; background:#828E71;"></div>
    <div style="position:absolute; right:1.55in; bottom:0.85in; text-align:center;">
      <img src="{qr_uri}" style="width:2.25in; height:2.25in; display:block; background:#fff; padding:6px; border-radius:8px; box-shadow:0 4px 10px rgba(0,0,0,0.12);">
      <div style="font-size:11pt; font-weight:700; color:#4B573C; margin-top:6px;">掃描 QR Code 立即體驗</div>
    </div>
  </section>

  <!-- Slide 2: 目錄 -->
  <section class="slide">
    <div class="top-strip" style="height:0.32in;"></div>
    <div class="dot-trio-h"><div class="dot d3"></div><div class="dot d2"></div><div class="dot d1"></div></div>
    <div class="dot-trio-v" style="top:2.6in;"><div class="dot d1"></div><div class="dot d2"></div><div class="dot d3"></div></div>
    <div style="position:absolute; right:1.25in; top:1.0in; width:1.5in; height:6.5in; border-top:2px solid #828E71; border-right:2px solid #828E71; border-top-right-radius:16px;"></div>

    <h2 class="title-font" style="text-align:center; font-size:38pt; margin-top:0.35in; letter-spacing:0.25em;">目錄</h2>

    <div style="position:absolute; left:1.95in; top:2.05in; width:9.0in; display:flex; justify-content:space-between; align-items:stretch;">
      <ul style="list-style:disc; font-size:18.5pt; line-height:2.12; padding-top:0.06in;" class="title-font">
        <li>期末目標：從網頁升級為跨平台軟體</li>
        <li>應用封裝：PWA 手機安裝與桌面執行環境</li>
        <li>個人化與引導：吉祥物小芽、BGM 與色彩主題</li>
        <li>資料把關：錯誤回報與每週自動排查腳本</li>
        <li>實測精進：依老師回饋的三大關鍵改良</li>
        <li>90 秒展示路線：課堂實機操作重點</li>
        <li>期末專題心得：與 AI 多次溝通的實戰反思</li>
      </ul>
      <div style="width:1.6in; background:#828E71; color:#ffffff; box-shadow:0 6px 14px rgba(0,0,0,0.18); display:flex; flex-direction:column; justify-content:space-around; align-items:center; padding:0.15in 0; font-size:20pt; font-weight:600;">
        <span>01</span><span>02</span><span>03</span><span>04</span><span>05</span><span>06</span><span>07</span>
      </div>
    </div>
  </section>

  <!-- Slide 3: 01 期末目標 -->
  <section class="slide">
    <div class="top-strip"></div>
    <div class="title-banner"><h2 class="title-font">期末升級目標：從網頁走向跨平台軟體</h2></div>
    <div class="sec-num">01</div><div class="sec-bar"></div>
    <div class="dot-trio-v"><div class="dot d1"></div><div class="dot d2"></div><div class="dot d3"></div></div>

    <div style="position:absolute; left:1.85in; right:0.85in; top:2.22in; bottom:0.75in; display:grid; grid-template-columns:1fr 1.12fr; gap:0.32in;">
      <div class="card-warm">
        <div class="h-olive">期中基礎：50 處在地實名資料庫</div>
        <ul>
          <li><strong>蔬食美饌 30 家</strong>（純素 16、蛋奶素 4、友善 10）</li>
          <li><strong>精選景點 10 處 ＋ 質感咖啡館 10 家</strong></li>
          <li>開源 Leaflet ＋ Esri 雙圖層，100% 無商業金鑰</li>
        </ul>
        <div class="h-olive" style="margin-top:16px;">期末延伸的真實需求</div>
        <ul>
          <li>希望手機與電腦能直接下載成 App／軟體使用</li>
          <li>仍有人反映店名或公休日有誤，需要定期排查機制</li>
        </ul>
      </div>
      <div class="card-outline">
        <div class="h-olive">期末新增四大核心功能</div>
        <ul style="line-height:1.72;">
          <li><strong>1. 跨平台安裝</strong>：支援手機（iOS / Android）加入主畫面與電腦桌面版執行。</li>
          <li><strong>2. 個人化設定</strong>：內建 4 首免費慢活背景音樂、音量調節與 4 套風格主題色。</li>
          <li><strong>3. 吉祥物「小芽」引導</strong>：自製 AI 吉祥物組圖，帶新手快速認識操作方式。</li>
          <li><strong>4. 週期檢核＋錯誤回報</strong>：<code>verify_data.py</code> 自動檢核 50 筆資料，搭配即時回報視窗。</li>
        </ul>
      </div>
    </div>
  </section>

  <!-- Slide 4: 02 跨平台軟體化 -->
  <section class="slide">
    <div class="top-strip"></div>
    <div class="title-banner"><h2 class="title-font">應用封裝：手機與電腦都能下載使用</h2></div>
    <div class="sec-num">02</div><div class="sec-bar"></div>
    <div class="dot-trio-v"><div class="dot d1"></div><div class="dot d2"></div><div class="dot d3"></div></div>

    <div style="position:absolute; left:1.85in; right:0.85in; top:2.22in; bottom:0.75in; display:grid; grid-template-columns:1fr 1fr 1fr; gap:0.28in;">
      <div class="card-blue">
        <div class="h-ink">1. 手機 App (PWA 規範)</div>
        <p><strong>• manifest.json ＋ sw.js</strong><br>免透過應用商店、零費用直接安裝至手機桌面。</p>
        <p style="margin-top:10px;"><strong>• iPhone (Safari)</strong><br>點選下方「分享」➜「加入主畫面」。</p>
        <p style="margin-top:10px;"><strong>• Android (Chrome)</strong><br>自動出現「📲 安裝 App」提示按鈕。</p>
      </div>
      <div class="card-blue">
        <div class="h-ink">2. 電腦桌面版 (雙軌支援)</div>
        <p><strong>• Edge / Chrome PWA</strong><br>瀏覽器網址列一鍵安裝成獨立應用程式視窗。</p>
        <p style="margin-top:10px;"><strong>• Windows 獨立視窗</strong><br>撰寫 <code>desktop_app.py</code> (pywebview) 搭配 <code>.bat</code> 啟動腳本，雙擊即可開啟，不必先開瀏覽器。</p>
      </div>
      <div class="card-warm">
        <div class="h-olive">3. 選擇 PWA 的優勢</div>
        <p><strong>• 0 元成本、無金鑰限制</strong><br>不需付上架費，符合課程開源規範。</p>
        <p style="margin-top:10px;"><strong>• 單一程式庫同步更新</strong><br>GitHub Pages 推送修正後，電腦、Android 與 iPhone 皆可同步取得最新資料與功能。</p>
      </div>
    </div>
  </section>

  <!-- Slide 5: 03 個人化與吉祥物 -->
  <section class="slide">
    <div class="top-strip"></div>
    <div class="title-banner"><h2 class="title-font">個人化設計與吉祥物「小芽」嚮導</h2></div>
    <div class="sec-num">03</div><div class="sec-bar"></div>
    <div class="dot-trio-v"><div class="dot d1"></div><div class="dot d2"></div><div class="dot d3"></div></div>

    <div style="position:absolute; left:1.85in; right:0.85in; top:2.22in; bottom:0.75in; display:grid; grid-template-columns:1fr 1fr; gap:0.3in;">
      <div class="card-outline">
        <div class="h-olive">🎵 免費背景音樂 (4 首 .wav)</div>
        <ul>
          <li>本地合成無版權慢活曲目：漫步花蓮老宅、七星潭海浪、太魯閣微風、午後日光咖啡</li>
          <li>頂部「🎵 播放音樂」快捷鍵 ＋ 設定彈窗音量滑桿 (0–100%)</li>
        </ul>
        <div class="h-olive" style="margin-top:14px;">🎨 四種風格主題色切換</div>
        <div style="display:grid; grid-template-columns:1fr 1fr; gap:8px; margin-top:8px; font-size:12pt; font-weight:700;">
          <div style="background:#ecfdf5; border:1.5px solid #10b981; padding:8px 10px; border-radius:8px; color:#065f46;">🌿 清新翡翠綠</div>
          <div style="background:#0f172a; border:1.5px solid #34d399; padding:8px 10px; border-radius:8px; color:#f8fafc;">🌌 靜謐黑曜石</div>
          <div style="background:#fff7ed; border:1.5px solid #ea580c; padding:8px 10px; border-radius:8px; color:#9a3412;">🌅 晨光暖木橘</div>
          <div style="background:#f0f9ff; border:1.5px solid #0284c7; padding:8px 10px; border-radius:8px; color:#0369a1;">🌊 太平洋蔚藍</div>
        </div>
      </div>

      <div class="card-warm" style="display:flex; flex-direction:column; justify-content:space-between;">
        <div style="display:flex; justify-content:space-around; align-items:center; padding-top:6px;">
          <img src="{mascot_main_uri}" style="width:1.65in; height:1.65in; object-fit:contain; border-radius:50%; background:#fff; border:3px solid #828E71; padding:6px;">
          <img src="{mascot_exp_uri}" style="width:1.65in; height:1.65in; object-fit:contain; border-radius:50%; background:#fff; border:3px solid #828E71; padding:6px;">
        </div>
        <div>
          <div class="h-olive">🐣 在地小嚮導「小芽」登場</div>
          <ul>
            <li>採用自製 AI 萌芽吉祥物 4 種情境姿態（探索 / 吃貨 / 好奇 / 悠閒）</li>
            <li>右下角常駐懸浮氣泡，首次造訪自動導覽 30 秒</li>
            <li>隨時點擊小芽或到設定中「🔄 重新觀看新手導覽」</li>
          </ul>
        </div>
      </div>
    </div>
  </section>

  <!-- Slide 6: 04 資料把關與自動排查 -->
  <section class="slide">
    <div class="top-strip"></div>
    <div class="title-banner"><h2 class="title-font">資料把關：錯誤回報與每週自動排查</h2></div>
    <div class="sec-num">04</div><div class="sec-bar"></div>
    <div class="dot-trio-v"><div class="dot d1"></div><div class="dot d2"></div><div class="dot d3"></div></div>

    <div style="position:absolute; left:1.85in; right:0.85in; top:2.22in; bottom:0.75in; display:grid; grid-template-columns:1fr 1.06fr; gap:0.3in;">
      <div class="card-warm">
        <div class="h-olive">🔍 自動排查腳本與排程</div>
        <ul>
          <li><strong>verify_data.py</strong>：以 Node.js 解析 <code>data.js</code>，自動查核 50 筆地點之花蓮 GPS 經緯度範圍、分類標籤、鄉鎮與必要欄位，確認 0 錯誤。</li>
          <li><strong>workflow_weekly_data_check.yml</strong>：設計每週自動檢查排程範本，確保營業資訊維持最新。</li>
        </ul>
        <div class="h-olive" style="margin-top:14px;">⚠️ 前端即時回報入口</div>
        <ul>
          <li>導航列與每張卡片均提供「⚠️ 回報」按鈕，可選擇停業、店名、公休或地址有誤並記錄回饋。</li>
        </ul>
      </div>

      <div class="card-blue">
        <div class="h-ink">🛠️ 實測回報後立即修正的三個案例</div>
        <div style="display:flex; flex-direction:column; gap:12px; margin-top:8px;">
          <div style="background:rgba(255,255,255,0.55); padding:10px 14px; border-radius:10px;">
            <strong style="color:#4B573C;">1. 「宜蘭素食水煎包」查無此店</strong><br>
            <span style="font-size:12.5pt;">原地址實為葷食餡餅，經查證改為花蓮在地名店「素之味素食早點（手工水煎包）」。</span>
          </div>
          <div style="background:rgba(255,255,255,0.55); padding:10px 14px; border-radius:10px;">
            <strong style="color:#4B573C;">2. 卡片營業時間顯示 undefined</strong><br>
            <span style="font-size:12.5pt;">修復 <code>app.js</code> 誤讀 <code>item.hours</code> 問題，正確讀取 <code>business_hours</code> 欄位。</span>
          </div>
          <div style="background:rgba(255,255,255,0.55); padding:10px 14px; border-radius:10px;">
            <strong style="color:#4B573C;">3. 「青田の蔬食」公休日誤植</strong><br>
            <span style="font-size:12.5pt;">依使用者回報查證後，將週四公休修正為「週三公休」。</span>
          </div>
        </div>
      </div>
    </div>
  </section>

  <!-- Slide 7: 05 老師建議三大改良 -->
  <section class="slide">
    <div class="top-strip"></div>
    <div class="title-banner"><h2 class="title-font">依老師實測建議的三大關鍵改良</h2></div>
    <div class="sec-num">05</div><div class="sec-bar"></div>
    <div class="dot-trio-v"><div class="dot d1"></div><div class="dot d2"></div><div class="dot d3"></div></div>

    <div style="position:absolute; left:1.85in; right:0.85in; top:1.88in; font-size:13.5pt; font-weight:700; color:#4E5448;">
      邀請老師於手機與電腦實測後，針對「引導直覺度」、「跨系統顯色」與「快取同步」全面優化：
    </div>

    <div style="position:absolute; left:1.85in; right:0.85in; top:2.35in; bottom:0.65in; display:grid; grid-template-columns:1fr 1fr 1fr; gap:0.26in;">
      <div class="card-warm">
        <div class="h-olive" style="font-size:16.5pt;">改良 1：視覺化新手導覽</div>
        <p style="font-size:12.5pt;"><strong>【老師建議】</strong>純文字導覽不夠直觀，加入實際圖示會更好。</p>
        <p style="font-size:12.5pt; margin-top:8px;"><strong>【升級】</strong>導覽 1/4 直接嵌入 5 款地圖 Pin 實際圖標；步驟 2–4 加入頁籤、搜尋與按鈕示意圖並搭配畫面聚光燈高亮。</p>
      </div>

      <div class="card-blue">
        <div class="h-ink" style="font-size:16.5pt;">改良 2：跨平台高對比 SVG</div>
        <p style="font-size:12.5pt;"><strong>【老師建議】</strong>蘋果手機 Emoji 不同且「蛋奶素」圖標與底色不好分辨。</p>
        <div class="pin-strip">
          <div class="pin-cell">{pin_badge("#059669", svg_vegan)}<span>全素</span></div>
          <div class="pin-cell">{pin_badge("#d97706", svg_lacto)}<span>蛋奶素</span></div>
          <div class="pin-cell">{pin_badge("#0284c7", svg_friendly)}<span>友善</span></div>
          <div class="pin-cell">{pin_badge("#7c3aed", svg_spot)}<span>景點</span></div>
          <div class="pin-cell">{pin_badge("#6b3a1e", svg_cafe)}<span>咖啡</span></div>
        </div>
        <p style="font-size:12pt;">改用統一向量 SVG ＋白外框白內圈，並新增「🏷️ 地圖圖例」。</p>
      </div>

      <div class="card-warm">
        <div class="h-olive" style="font-size:16.5pt;">改良 3：SW 同步與手機排版</div>
        <p style="font-size:12.5pt;"><strong>【實測發現】</strong>推送更新後網站仍讀到舊資料；手機展開清單時吉祥物會遮住按鈕。</p>
        <p style="font-size:12.5pt; margin-top:8px;"><strong>【升級】</strong><code>sw.js</code> 升版至 v2 並改為 Network-First；手機開啟清單抽屜時自動隱藏小芽，操作零遮擋。</p>
      </div>
    </div>
  </section>

  <!-- Slide 8: 06 90 秒展示路線 -->
  <section class="slide">
    <div class="top-strip"></div>
    <div class="title-banner"><h2 class="title-font">90 秒課堂實機展示流程規劃</h2></div>
    <div class="sec-num">06</div><div class="sec-bar"></div>
    <div class="dot-trio-v"><div class="dot d1"></div><div class="dot d2"></div><div class="dot d3"></div></div>

    <div style="position:absolute; left:1.9in; right:0.9in; top:2.18in; bottom:0.72in; display:flex; flex-direction:column; justify-content:space-between;">
      <div style="display:flex; gap:0.24in; align-items:stretch;">
        <div style="width:1.9in; background:#828E71; color:#fff; border-radius:12px; display:flex; flex-direction:column; align-items:center; justify-content:center; padding:8px;">
          <strong style="font-size:16pt;">0–20 秒</strong><span style="font-size:12pt;">開啟與導覽</span>
        </div>
        <div class="card-warm" style="flex:1; padding:0.18in 0.25in; display:flex; align-items:center;">開啟 GitHub Pages（或手機 App），展示小芽 4 步驟視覺化新手導覽與 5 大高對比 SVG 地標圖例。</div>
      </div>
      <div style="display:flex; gap:0.24in; align-items:stretch;">
        <div style="width:1.9in; background:#828E71; color:#fff; border-radius:12px; display:flex; flex-direction:column; align-items:center; justify-content:center; padding:8px;">
          <strong style="font-size:16pt;">20–45 秒</strong><span style="font-size:12pt;">篩選與定位</span>
        </div>
        <div class="card-warm" style="flex:1; padding:0.18in 0.25in; display:flex; align-items:center;">切換「蔬食美饌 / 景點 / 咖啡館」，示範「蛋奶素」篩選與搜尋「水煎包」，點擊卡片飛入地圖與 Google 導航。</div>
      </div>
      <div style="display:flex; gap:0.24in; align-items:stretch;">
        <div style="width:1.9in; background:#828E71; color:#fff; border-radius:12px; display:flex; flex-direction:column; align-items:center; justify-content:center; padding:8px;">
          <strong style="font-size:16pt;">45–70 秒</strong><span style="font-size:12pt;">音樂與主題</span>
        </div>
        <div class="card-warm" style="flex:1; padding:0.18in 0.25in; display:flex; align-items:center;">點開「⚙️ 設定」現場播放慢活背景音樂、調整音量並切換深色/海洋主題，說明手機加入主畫面安裝方式。</div>
      </div>
      <div style="display:flex; gap:0.24in; align-items:stretch;">
        <div style="width:1.9in; background:#828E71; color:#fff; border-radius:12px; display:flex; flex-direction:column; align-items:center; justify-content:center; padding:8px;">
          <strong style="font-size:16pt;">70–90 秒</strong><span style="font-size:12pt;">品質與把關</span>
        </div>
        <div class="card-warm" style="flex:1; padding:0.18in 0.25in; display:flex; align-items:center;">展示卡片「⚠️ 回報」功能與&nbsp;<code>verify_data.py</code>&nbsp;50 筆資料 0 錯誤驗證，強調全專案 100% 免費無金鑰。</div>
      </div>
    </div>
  </section>

  <!-- Slide 9: 07 期末專題心得 -->
  <section class="slide">
    <div class="top-strip"></div>
    <div class="title-banner"><h2 class="title-font">期末專題心得與開發體悟</h2></div>
    <div class="sec-num">07</div><div class="sec-bar"></div>
    <div class="dot-trio-v"><div class="dot d1"></div><div class="dot d2"></div><div class="dot d3"></div></div>

    <div style="position:absolute; left:1.85in; right:0.9in; top:2.25in;">
      <div class="card-outline" style="padding:0.35in 0.42in; background:rgba(255,255,255,0.45);">
        <div class="h-olive" style="font-size:19pt; margin-bottom:14px;">「AI 期末心得」</div>
        <p style="font-size:17pt; line-height:1.78;">
          我延續期中作業，將網站改造，新增新手教學、背景音樂、背景顏色以及回報錯誤的功能。也新增了可以在網站下載成 App 或軟體的功能，在手機、電腦上都可以使用。也在老師的建議下修正了部分的功能。
        </p>
        <p style="font-size:17.5pt; font-weight:700; color:#4B573C; margin-top:14px; line-height:1.7;">
          但是過程需要跟 AI 溝通多次，它才可能比較了解你要做什麼。
        </p>
      </div>

      <div style="margin-top:0.26in; background:#D5E0C8; border-radius:12px; padding:0.2in 0.3in; font-size:14.5pt; font-weight:700; color:#1C1E1A; box-shadow:0 3px 8px rgba(0,0,0,0.08);">
        💡 核心反思：從期中的「資料查核把關」，到期末的「跨裝置實測與反覆對齊需求」，人機協作需要不斷溝通驗證，作品才能真正符合使用者的期待。
      </div>
    </div>
  </section>

  <!-- Slide 10: 謝謝大家 -->
  <section class="slide">
    <div class="left-stripes"><div></div><div></div><div></div></div>
    <div class="dot-trio-v"><div class="dot d3"></div><div class="dot d2"></div><div class="dot d3"></div></div>
    <div class="corner-circles"><div class="cc1"><div class="cc2"></div></div></div>

    <div style="position:absolute; left:1.85in; right:1.1in; top:0.75in; bottom:0.9in; border-top:2px solid #828E71; border-right:2px solid #828E71; border-bottom:2px solid #828E71; pointer-events:none;"></div>
    <div style="position:absolute; left:2.1in; right:1.3in; top:0.44in; display:flex; justify-content:space-between; font-size:13pt; color:#4E5448;">
      <span>花蓮生活探索地圖 · 期末專題</span>
      <span>東華大學 · 期末專題展示</span>
    </div>

    <div style="position:absolute; left:2.0in; right:1.5in; top:1.55in; text-align:center;">
      <h1 class="title-font" style="font-size:54pt; font-weight:700; letter-spacing:0.15em; margin-bottom:0.22in;">謝謝大家</h1>
      <p style="font-size:17pt; line-height:1.65; color:#2C3027;">
        歡迎現場掃描右側 QR Code 體驗，或在 GitHub 查看完整無金鑰開原始碼。
      </p>
    </div>

    <div style="position:absolute; left:2.35in; bottom:1.45in; font-size:13.8pt; line-height:2.0;">
      <div><strong>🔗 專案首頁：</strong>https://411513004-coder.github.io/1028_-/</div>
      <div><strong>📦 開源倉庫：</strong>https://github.com/411513004-coder/1028_-</div>
      <div style="color:#4E5448; font-size:12.5pt;">📱 支援電腦網頁、Windows 桌面視窗、Android 與 iPhone 安裝</div>
    </div>

    <div style="position:absolute; right:1.85in; bottom:1.25in;">
      <img src="{qr_uri}" style="width:2.15in; height:2.15in; display:block; background:#fff; padding:6px; border-radius:8px; box-shadow:0 4px 10px rgba(0,0,0,0.12);">
    </div>
  </section>

</body>
</html>"""

    tmp_html = os.path.join(WORK_DIR, "_tmp_final_slides.html")
    with open(tmp_html, "w", encoding="utf-8") as f:
        f.write(html)

    cmd = [
        EDGE_PATH,
        "--headless",
        "--disable-gpu",
        "--no-pdf-header-footer",
        f"--print-to-pdf={OUT_PDF}",
        tmp_html
    ]
    subprocess.run(cmd, capture_output=True, check=True)
    if os.path.exists(tmp_html):
        os.remove(tmp_html)
    print("Saved PDF:", OUT_PDF)


if __name__ == "__main__":
    create_pptx()
    create_pdf()
