"""設計 tokens: 全專案唯一的顏色、字型、字級、間距、圓角與尺寸來源 (深色主題)

Design tokens: the single source of colors, fonts, spacing and sizes for the interface.

其他檔案不可寫色碼或魔術數字尺寸; 要新值就加在這裡並寫明用途。
對比度為 WCAG 2.x, 對應底色寫在註解 (tests/test_ui_shell.py 會重算驗證)。
表面四階: SIDEBAR < BG < PANEL < RAISED (越上層越亮); 層次靠表面色差與 1px 線, 只有浮層有陰影。
"""

from typing import NamedTuple

# --- 表面 ---
SIDEBAR = "#111215"  # 側邊欄底 (最深)
BG = "#16171B"  # 工作區、標頭、動作列、Log 面板底
PANEL = "#1B1C21"  # 工作區面板 (列表、進度、表格)
RAISED = "#24262C"  # 選單、對話框、側邊欄選取項、按鈕底
LOG_BG = "#121316"  # Log 與錯誤原文框底

# --- 文字 (對比: SIDEBAR / BG / PANEL / RAISED) ---
INK = "#E8E9EC"  # 主要文字; 15.4 / 14.8 / 14.0 / 12.5
TEXT_MUTED = "#B0B4BC"  # 次要文字、路徑、圖示; 9.0 / 8.6 / 8.2 / 7.3
TEXT_FAINT = "#8E939D"  # 區段標題、表頭、提示; 6.1 / 5.8 / 5.5 / 4.9
TEXT_DISABLED = "#5C616B"  # 停用文字 (WCAG 豁免); 3.0 / 2.9 / 2.7 / 2.4
ON_YELLOW = "#15171C"  # 黃底上的字; 對 BRAND_YELLOW 12.7

# --- 品牌與狀態 ---
BRAND_YELLOW = "#FFD60A"  # 主要按鈕、目前步驟、選取圖示、執行中點、選單勾; 對 BG 13.3
YELLOW_HOVER = "#FFE45C"  # 主要按鈕 hover
YELLOW_PRESS = "#E6C000"  # 主要按鈕 pressed
YELLOW_TINT = "#3A3420"  # 目前里程碑光暈 (裝飾)
SUCCESS = "#5FD394"  # 完成點、ok 回饋、工具正常點; 對 BG 9.6
WARNING = "#F0A93C"  # 會清除舊結果、取消中、更新橫幅; 對 BG 8.9, 對 WARNING_BG 7.7
WARNING_BG = "#2A2318"
WARNING_EDGE = "#5A4520"
ERROR = "#FF8A80"  # 欄位錯誤、失敗、工具橫幅; 對 BG 7.9, 對 ERROR_BG 7.0
ERROR_BG = "#2E1E1F"
ERROR_EDGE = "#663535"
BUBBLE = "#262A31"  # 側邊欄對話泡泡底
BUBBLE_TEXT = "#E3E7EE"  # 泡泡文字; 11.6
DONE_FILL = "#3E424A"  # 完成的編號圓與里程碑 (上面 INK 勾)
DONE_TRACK = "#6E747E"  # 完成的軌道與樣本格; 對 PANEL 3.6
TRACK = "#2E3036"  # 未到的軌道與樣本格 (裝飾)
SELECTION = YELLOW_TINT  # 選取文字底; INK 在其上 > 11

# --- 線與控制項 ---
EDGE = "#2A2C32"  # 面板外框、標頭與動作列分界 (裝飾)
SEP = "#24262B"  # 面板內列分隔 (裝飾)
CONTROL_EDGE = "#3A3D45"  # 按鈕框、未到步驟框、捲軸; 1.6 (按鈕靠文字辨識)
SCROLL_ON_RAISED = "#4A4E57"  # 對話框 (RAISED 底) 的捲軸把手; 1.8, 不低於頁面捲軸的 1.6
INPUT_EDGE = "#6E7480"  # 欄位 hover 框; 對 PANEL 3.6 (非文字 3:1)
CONTROL_HOVER = "#2C2F36"  # 次要按鈕與 ghost hover
CONTROL_PRESS = "#33363D"  # 次要按鈕 pressed
DISABLED_FILL_ON_RAISED = (
    "#30343B"  # 停用的主要按鈕放在 RAISED 底 (設定對話框) 時的底色, 讓它看得出是按鈕
)
NAV_HOVER = "#1A1B1F"  # 側邊欄項目 hover
ROW_HOVER = "#202227"  # 結果表列 hover
MENU_EDGE = "#3A3E46"  # 選單外框
MENU_HOVER = "#30343B"  # 選單項 hover
SCRIM = "#000000"  # 對話框遮罩 (55% 不透明)
SCRIM_ALPHA = 140  # 遮罩不透明度 (0-255, 約 55%)

# --- 字型 (Qt 6 QFont.setFamilies: 英數用 Segoe UI, 缺字自動落到正黑體) ---
UI_FAMILIES = ["Segoe UI", "Microsoft JhengHei UI"]  # 介面字型
MONO_FAMILIES = ["Cascadia Mono", "Consolas"]  # 只用於 log、原文、Primer 序列


class TypeStyle(NamedTuple):
    """字級: 像素大小、粗細 (CSS 數值)、行高 (像素)"""

    px: int
    weight: int
    line: int


# 系統字型的正黑體只有 400 與 700 兩個字重: 全程式只用這兩種 (theme.font_px 對其他值報錯), 最小字級 12。
# 層次靠字級 (14/13/12) 與顏色; 粗體只給目前頁、面板標題、主要按鈕、強調。字級由設計微調, 只從這裡取用。
TYPE: dict[str, TypeStyle] = {
    "body": TypeStyle(13, 400, 18),  # 正文、值
    "feedback": TypeStyle(
        13, 400, 18
    ),  # 回饋行、提示、狀態說明、表格內文 (需要被讀懂的句子一律 13)
    "meta": TypeStyle(12, 400, 16),  # 標籤型短字: 路徑、百分比、頁尾
    "doc_body": TypeStyle(
        14, 400, 24
    ),  # 說明文件的正文 (一行約 38 個全形字, 見 SIZE["doc_prose_chars"])
    "doc_h1": TypeStyle(22, 700, 30),  # 說明文件的標題
    "doc_h2": TypeStyle(18, 700, 26),
    "doc_h3": TypeStyle(15, 700, 22),
    "doc_h4": TypeStyle(14, 700, 20),  # 文件中的小標 (四級以下標題)
    "section": TypeStyle(12, 400, 16),  # 區段標題、側邊欄模式標題
    "table_head": TypeStyle(12, 400, 32),  # 結果表表頭
    "table_body": TypeStyle(13, 400, 32),  # 結果表內文
    "panel_title": TypeStyle(14, 700, 20),  # 進度面板標題、錯誤標題、對話框標題
    "button": TypeStyle(13, 400, 30),  # 按鈕
    "button_small": TypeStyle(12, 400, 28),  # 小按鈕
    "button_primary": TypeStyle(13, 700, 30),  # 主要按鈕
    "nav": TypeStyle(13, 400, 30),  # 側邊欄項目 (選取不加粗)
    "nav_small": TypeStyle(12, 400, 28),  # 側邊欄「切換到 …」、頁尾版本
    "crumb": TypeStyle(13, 400, 44),  # 標頭路徑
    "crumb_current": TypeStyle(13, 700, 44),  # 標頭路徑的目前分頁
    "header_meta": TypeStyle(12, 400, 44),  # 標頭右側事實
    "status": TypeStyle(13, 400, 30),  # 動作列左側
    "status_strong": TypeStyle(13, 700, 30),  # 動作列左側強調
    "bubble": TypeStyle(13, 400, 20),  # 泡泡
    "milestone_label": TypeStyle(12, 400, 16),  # 里程碑標籤 (目前步驟 700)
    "milestone_letter": TypeStyle(11, 700, 14),  # 里程碑字母
    "mono": TypeStyle(12, 400, 18),  # Log、原文、Primer 序列
    "menu_title": TypeStyle(13, 400, 18),  # 選單項標題
    "menu_sub": TypeStyle(12, 400, 16),  # 選單項副標、選單說明列
}
BADGE_FONT_RATIO = 0.55  # 編號圓數字字級 = 直徑 * 此值 (粗細 700)

# --- 間距 ---
SPACE = {"xs": 4, "sm": 8, "md": 12, "lg": 16, "xl": 20, "xxl": 24}

# --- 圓角 ---
RADIUS = {
    "panel": 6,  # 工作區面板
    "button": 6,  # 按鈕、圖示鈕
    "small": 6,  # 高 28 的小按鈕
    "nav": 6,  # 側邊欄項目
    "menu": 8,  # 選單
    "menu_item": 5,  # 選單項 hover
    "dialog": 8,  # 對話框
    "bubble": 10,  # 泡泡
    "banner": 6,  # 橫幅
    "path": 6,  # 路徑欄 hover 框
}

# --- 尺寸 (邏輯像素) ---
SIZE = {
    "window_default_w": 1040,
    "window_default_h": 660,
    "window_min_w": 900,  # 低於 860 就要做「側邊欄縮成 56 寬圖示條」, 目前不需要
    "window_min_h": 540,
    "screen_fraction_pct": 96,  # 螢幕可用區較小時, 視窗取可用區的百分比
    # 側邊欄
    "sidebar_w": 200,
    "sidebar_pad": 16,  # 標誌、標題、泡泡的左右內距
    "logo_w": 168,  # 標誌寬; 高度由 SVG 的 viewBox 比例算出 (不寫死, 導覽項目接在標誌下方)
    "logo_title_gap": 20,  # 標誌底到模式標題頂
    "title_nav_gap": 6,  # 模式標題底到第一個導覽項
    "nav_inset": 8,  # 導覽項目距側邊欄左右緣
    "nav_h": 30,
    "nav_gap": 2,
    "nav_icon_x": 18,  # 圖示左緣 (距側邊欄左緣)
    "nav_text_x": 42,  # 文字左緣
    "nav_count_right": 18,  # 樣本數右緣距側邊欄右緣
    "nav_dot_right": 24,  # 執行中黃點圓心距側邊欄右緣
    "nav_switch_h": 28,
    "nav_switch_gap": 6,  # 導覽項之後到切換入口的額外間距
    "nav_switch_icon": 14,
    "running_dot": 7,  # 「分析」旁的執行中黃點直徑
    "footer_h": 44,
    "footer_dot": 6,  # 版本旁的工具狀態點直徑
    "footer_dot_gap": 8,
    "footer_right": 12,  # 頁尾圖示鈕距側邊欄右緣
    "footer_btn_gap": 4,
    "icon_btn": 28,  # 圖示鈕邊長
    "goby_w": 150,  # 蝦虎顯示寬 (視窗高 >= goby_small_below)
    "goby_w_small": 120,
    "goby_small_below": 600,
    "goby_bottom": 12,  # 石頭底邊距頁尾上緣
    "bubble_gap": 4,  # 泡泡底到蝦虎圖頂
    "bubble_tail": 6,
    "bubble_pad_x": 12,
    "bubble_pad_y": 8,
    "bubble_max_lines": 6,  # 最長的彩蛋句 (英文保留中文團名) 需要 6 行
    "bubble_tail_min_pct": 15,  # 尾巴 x 限制在泡泡寬的 15%-85%
    "bubble_tail_max_pct": 85,
    "goby_head_pct": 80,  # 蝦虎頭部 x = 圖寬 80% 處
    # 工作區
    "header_h": 44,
    "bar_h": 52,  # 底部列高 (含上緣 1px 線)
    "bar_progress_h": 2,  # 執行中上緣的總進度線
    "banner_h": 40,
    "banner_gap": 8,
    "banner_top": 12,
    "banner_pad": 12,
    "banner_detail_lines": 4,
    "col_form": 640,  # 分析頁內容欄最寬
    "col_wide": 960,  # 結果頁內容欄最寬
    "col_margin": 24,  # 內容欄距工作區左右緣的最小邊距
    "compact_below": 500,  # 內容可視高低於此即緊湊模式
    "log_h": 200,
    "log_h_short": 160,
    "log_short_below": 300,  # 開 Log 後剩餘內容可視高低於此時用 log_h_short
    "log_head_h": 24,
    "log_pad_top": 6,
    "log_gap": 4,
    "log_bottom": 10,
    # 元件
    "icon": 16,
    "dot": 8,  # 一般狀態圓點
    "border": 1,
    "focus_border": 2,
    "field_h": 32,
    "btn_h": 30,
    "primary_min_w": 112,
    "btn_secondary_min_w": 80,
    "btn_small_h": 28,
    "btn_pad": 14,  # 次要與小按鈕左右內距 (寬 = 文字 + 2 倍)
    "btn_primary_pad": 16,
    "ghost_pad": 8,
    "ghost_gap": 6,
    "path_min_w": 110,
    "path_min_w_tight": 70,  # 回饋行要完整顯示 (Feedback.keep_text) 時, 路徑欄最小寬度
    "path_h": 28,
    "link_h": 20,
    # 說明視窗 (doc_viewer.py)
    "viewer_w": 880,
    "viewer_h": 640,
    "viewer_min_w": 640,
    "viewer_min_h": 480,
    "doc_col_w": 760,  # 文件欄 (表格與程式碼區塊) 最寬; 正文另受 doc_prose_chars 限制
    "doc_prose_chars": 38,  # 正文一行最多幾個全形字 (寬 = 字數 * doc_body 字級)
    "doc_toc_w": 220,  # 左側目錄欄寬 (固定)
    "doc_narrow_below": 760,  # 視窗寬低於此: 目錄收起, 改用按鈕展開
    "doc_h2_gap": 40,  # 二級標題上方的間距 (大於下方的 12, 讓章節分界看得出來)
    "doc_line_pct": 150,  # 正文行距 (百分比)
    "doc_search_h": 44,  # 搜尋列高
    "doc_search_w": 220,  # 搜尋欄寬
    "doc_toc_item_pad": 6,  # 目錄項目上下內距
    "doc_toc_indent": 14,  # 三級標題比二級多縮排的寬度
    "scrollbar_w": 9,
    "scrollbar_inset": 2,  # 把手兩側內縮: 把手實寬 = scrollbar_w - 2 * inset
    "scrollbar_min_h": 24,
    "menu_pad": 6,
    "menu_item_h": 32,
    "menu_item_h2": 46,
    "menu_text_x": 32,  # 選單項文字左緣 (距選單左緣)
    "menu_check_x": 10,
    "menu_min_w": 160,
    "menu_version_w": 300,
    "menu_language_w": 160,
    "menu_sep_h": 9,
    "menu_note_h": 24,
    "menu_gap": 4,  # 選單與觸發鈕的間距
    "help_edge": 12,  # 說明卡片距視窗邊緣的最小距離 (與參考區塊的間距另用 menu_gap)
    "help_w": 340,  # 說明卡片本體寬
    "help_pad": 16,  # 說明卡片內距
    "help_btn": 16,  # 區塊標題旁的「?」鈕邊長 (= section_h, 不撐高標題列)
    "help_icon": 14,  # 「?」圖示邊長
    # 里程碑與每樣本進度
    "badge_d": 20,
    "cell_h": 6,
    "cell_gap": 3,
    "cell_max": 24,  # 超過此樣本數改成連續進度條
    # 分析頁列樣板 (含 panel 的 1px 外框, 位置都以面板外緣起算)
    "row_h": 60,  # 步驟列
    "row_h_compact": 52,
    "set_row_h": 48,  # 設定列 (參數、對照表)
    "set_row_h_compact": 42,
    "row_pad": 16,  # 列左右內距
    "row_badge_cx": 26,  # 編號圓與設定列圖示的圓心 x
    "row_title_x": 52,  # 標題左緣
    "row_fb_gap": 6,  # 標題行底到回饋行頂
    "row_title_lh": 20,
    "row_fb_lh": 18,
    "row_fb_icon": 12,  # 回饋行圖示
    "row_fb_icon_gap": 6,  # 圖示到回饋文字
    "row_link_gap": 10,  # 回饋文字到連結
    "row_path_gap": 6,  # 路徑欄右緣到「選擇」左緣 (欄內距 6, 所以路徑文字右緣到按鈕是 12)
    "row_drop_right": 40,  # 下拉值右緣距面板右緣
    "row_drop_arrow": 34,  # 下拉上下箭頭左緣距面板右緣
    "row_chev_right": 32,  # 參數列右箭頭左緣距面板右緣
    "row_val_gap": 22,  # 路徑值與回饋行之間最少的空隙
    "row_fb_share_pct": 55,  # 回饋行最多佔標題區右側空間的比例 (其餘給路徑值)
    "set_btn_gap": 8,  # 設定列按鈕之間
    "set_status_gap": 12,  # 對照表狀態與按鈕之間
    "set_status_dot": 6,  # 對照表狀態點直徑
    "set_status_dot_gap": 6,  # 狀態點到文字
    "section_h": 16,  # 區段標題行高
    "section_gap": 8,  # 區段標題到面板
    "block_gap": 24,  # 區段之間 (緊湊 16)
    "block_gap_compact": 16,
    "progress_h": 132,  # 進度面板 (NGS 有每樣本進度)
    "progress_h_steps_only": 114,  # 沒有每樣本進度 (Sanger)
    "progress_pad": 16,
    "progress_title_y": 14,  # 標題行頂
    "progress_meta_gap": 10,  # 標題到「第 k/n 步」
    "progress_ms_y": 46,  # 里程碑區塊頂
    "progress_samples_y": 104,  # 「樣本 k/n」行頂
    "progress_cells_dy": 5,  # 樣本格頂距該行頂
    "progress_label_min_w": 80,
    "ro_row_h": 44,  # 「這次的設定」唯讀列
    "ro_row_h_compact": 40,  # 收成一列
    "list_row_h": 28,  # 「查看清單」展開的清單列
    "list_max_rows": 6,
    "list_gap": 12,  # 清單距列下緣
    "toast_max_w": 360,
    "table_row_h": 32,
    # 設定對話框
    "dialog_w": 560,
    "dialog_title_h": 52,
    "dialog_pad": 16,
    "dialog_row_h": 36,  # 40 → 36: 選已儲存的自訂組合時 (多一列名稱), 1040x660 仍一次看完
    "dialog_label_x": 14,
    "dialog_control_x": 140,  # 控制項左緣距面板左緣
    "dialog_error_h": 22,
    "dialog_footer_h": 52,
    "dialog_margin": 8,  # 對話框外圍留給陰影的透明邊
    "dialog_top_pad": 8,  # 標題列到第一個區段標題
    "dialog_group_gap": 16,  # 兩個區段之間
    "dialog_number_w": 64,
    "dialog_window_gap": 24,  # 對話框上下緣至少離主視窗邊緣這麼遠
    "dialog_max_h": 545,  # 舊螢幕的可用高度: 對話框不可更高
}

# 結果分頁 (results_view.py 專用, 其餘尺寸沿用 SIZE / SPACE / TYPE)
RESULTS = {
    "row_h_compact": 30,  # 緊湊模式的列高 (一般用 SIZE["table_row_h"])
    "narrow_below": 700,  # 表格寬低於此: OTU 與物種合欄, 列按鈕改圖示鈕
    "status_pad": 16,  # 狀態欄文字左緣距欄左緣 (也是表格左內距)
    "status_dot": 7,  # 狀態點直徑
    "status_text_x": 14,  # 狀態點左緣到文字
    "status_gap": 16,  # 狀態文字到樣本欄
    "sample_min": 90,  # 樣本欄寬下限 / 上限
    "sample_max": 200,
    "top_min": 190,  # 物種欄最小寬: 容得下「A. wuyiensis 46% +2」, 不夠時先縮樣本欄
    "sample_pad": 16,  # 最長顯示名之外多留的寬
    "sample_elide_gap": 12,  # 樣本名省略時距欄右緣
    "num_gap": 24,  # 數字欄 (OTU、物種) 之間的最小空隙
    "reads_gap": 12,  # 讀數欄左側的最小空隙 (樣本欄已有 sample_pad)
    "top_inset": 22,  # 物種欄文字左緣距欄左緣 (緊接在物種數之後)
    "top_inset_narrow": 18,  # 同上, 合欄時
    "nohit_pad": 16,  # NO HIT 欄左側的最小空隙
    "action_right": 12,  # 列按鈕右緣距表格右緣
    "action_gap": 16,  # NO HIT 欄到按鈕之間
    "btn_h": 24,  # 列按鈕高
    "btn_pad": 24,  # 列按鈕寬 = 文字寬 + 此值
    "btn_icon_w": 26,  # 窄表格的圖示鈕寬
    "btn_icon": 14,  # 窄表格的圖示大小
    "btn_radius": 5,  # 列按鈕圓角
    "species_gap": 14,  # 物種與物種之間
    "pct_gap": 4,  # 物種名與百分比
    "plus_gap": 8,  # 最後一個物種與「+n」
    "top_shown": 3,  # 物種欄最多列出幾個
    "sort_icon": 12,  # 表頭排序箭頭
    "sort_icon_gap": 2,
    "summary_h": 18,  # 摘要行高
    "summary_gap": 14,  # 摘要各段之間
    "summary_dot": 7,  # 摘要的狀態點直徑
    "summary_dot_gap": 5,  # 摘要狀態點到文字
    "dot_dy": 1,  # 狀態點往下微調 (文字墨跡中心比行框中心低約 1px, 點才看起來與字同高)
    "summary_below": 10,  # 摘要(含說明行)到表格
    "note_gap": 4,  # 說明行之間
    "suffix_gap": 10,  # 「共同後綴」標籤到後綴
    "err_pad": 16,  # 錯誤面板內距
    "err_pad_top": 14,
    "err_icon": 18,
    "err_icon_gap": 10,
    "err_title_h": 22,
    "err_text_h": 20,
    "err_raw_pad": 12,  # 原文框內距
    "err_raw_slack": 2,  # 原文框高度多留的像素 (文件行高有小數誤差, 不留會多出直向捲軸)
    "err_raw_min_lines": 3,
    "err_raw_max_lines": 8,
    "err_gap_text": 2,  # 標題到白話句
    "err_gap_raw": 12,  # 白話句到原文框
    "err_gap_buttons": 14,  # 原文框到按鈕
    "bar_gap": 8,  # 底部列各元件間距
    "bar_icon_gap": 8,  # 資料夾圖示到路徑
}

# 里程碑
MILESTONE = {
    "done_r": 10,
    "now_r": 11,
    "halo_r": 15,  # 也是首尾圓心內縮
    "todo_r": 9.5,
    "track": 2,
    "label_gap": 18,  # 標籤頂到圓心的距離
    "height": 52,
}


class Shadow(NamedTuple):
    """靜態柔和陰影 (paint.soft_shadow): 層數、往下偏移、疊起來的總不透明度 (0-255)"""

    layers: int
    dy: float
    alpha: int


SHADOW_SPREAD = 0.6  # 每層外擴像素
SHADOW = {
    "menu": Shadow(16, 6, 120),  # 選單
    "dialog": Shadow(24, 10, 150),  # 對話框
}

# --- 動效時間 (毫秒); easing 曲線在 theme.py ---
MOTION_MS = {
    "log_open": 180,
    "log_close": 140,
    "toast_in": 150,
    "toast_hold": 2500,
    "toast_out": 200,
    "hover": 100,  # 主要按鈕 hover 換色
    "bubble": 200,  # 蝦虎換神情、泡泡換句 (交叉淡化)
    "goby_bounce": 180,  # 點蝦虎: 整隻往上彈再回原位
    "menu_in": 120,
    "menu_out": 80,
    "track_fill": 240,  # 步驟前進: 軌道填滿、總進度線、樣本格換色
    "halo": 1600,  # 光暈呼吸一個來回
}
# 點蝦虎的小動作 (使用者明確要求的例外: 其餘地方角色不因點擊而反應)
GOBY_REACT_HOLD_MS = (
    500  # 換成「張嘴回望」的神情維持多久 (系統關閉動畫時仍會換神情, 只是不位移、不淡化)
)
GOBY_BOUNCE_PX = 4  # 往上彈的距離
MENU_SCALE_FROM = 0.97  # 選單出現的起始縮放
HALO_MIN_OPACITY = 0.4  # 光暈呼吸最低不透明度
