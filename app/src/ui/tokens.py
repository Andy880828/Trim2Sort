"""設計 tokens: 全專案唯一的顏色、字型、字級、間距、圓角與尺寸來源

Design tokens: the single source of colors, fonts, spacing and sizes for the interface.

其他檔案不可寫色碼或魔術數字尺寸; 要新值就加在這裡並寫明用途。
對比度為 WCAG 2.x, 對應底色寫在註解 (tests/test_ui_shell.py 會重算驗證)。
"""

from typing import NamedTuple

# --- 顏色 ---
INK = "#15171C"  # 主要文字; 白底 17.9:1, BG 16.7:1
TEXT_MUTED = "#5B6270"  # 次要文字; BG 5.7:1, 白 6.1:1
TEXT_DISABLED = "#9AA1AD"  # 停用文字 (WCAG 豁免); 白 2.6:1
BG = "#F6F7F9"  # 工作區底
SURFACE = "#FFFFFF"  # 欄位、表格、橫幅內容
SURFACE_HOVER = "#F0F2F5"  # 次要按鈕 hover、表格列 hover; INK 16.0:1
SURFACE_PRESS = "#E4E7EC"  # 次要按鈕 pressed、進度條軌道; INK 14.5:1
BORDER_INPUT = "#8C94A3"  # 欄位與次要按鈕框; 白 3.05:1 (非文字 3:1)
BORDER_SUBTLE = "#D5D9E0"  # 分隔線、表格格線 (裝飾, 不承載資訊)
FOCUS = "#15171C"  # 焦點框 2px
BRAND_YELLOW = "#FFD60A"  # 主要按鈕、目前步驟、左欄選取; INK 於其上 12.7:1
YELLOW_HOVER = "#FFE45C"  # 主要按鈕 hover; INK 14.1:1
YELLOW_PRESS = "#F2C200"  # 主要按鈕 pressed; INK 10.7:1
YELLOW_EDGE = "#8C7200"  # 黃色按鈕外框; 對 BG 4.3:1, 讓黃鍵在淺底上有邊界
RAIL_BG = "#15171C"  # 左欄底色 (品牌深色)
RAIL_TEXT = "#E9EBEF"  # 左欄文字; RAIL_BG 15.0:1
RAIL_MUTED = "#9097A3"  # 左欄次要文字; RAIL_BG 6.1:1, RAIL_HOVER 5.2:1
RAIL_HOVER = "#23262D"  # 左欄項目 hover 底
RAIL_PRESS = "#2B2F38"  # 左欄項目 pressed 底
RAIL_EDGE = "#4A505C"  # 左欄內按鈕與分隔線的框 (裝飾與非文字邊界)
RAIL_DOT_OK = "#3DD68C"  # 左欄對照表「正常」圓點 (深底上要夠亮; 圓點不承載文字, 旁邊一定有字)
RAIL_DOT_WARN = BRAND_YELLOW  # 左欄對照表「過期」圓點
RAIL_DOT_ERROR = "#FF6B5E"  # 左欄對照表「找不到」圓點
SUCCESS = "#186B45"  # 成功文字與圓點; SUCCESS_BG 5.7:1, 白 6.5:1
SUCCESS_BG = "#E6F4EC"  # 成功淺底
WARNING = "#8A5A00"  # 警告文字與圓點; WARNING_BG 5.4:1
WARNING_BG = "#FFF4D6"  # 警告淺底
WARNING_EDGE = "#E8C56A"  # 警告框線
ERROR = "#B42318"  # 錯誤文字與圓點; ERROR_BG 5.8:1
ERROR_BG = "#FDECEA"  # 錯誤淺底
ERROR_EDGE = "#F1A9A2"  # 錯誤框線
SELECTION_BG = "#FFF7CC"  # 選取列與選取文字底 (黃 15%); INK 16.0:1
PROGRESS_TRACK = SURFACE_PRESS  # 進度條軌道
PROGRESS_FILL = INK  # 進度條填色
STEP_DONE_BG = INK  # 已完成步驟色塊
STEP_DONE_TEXT = "#FFFFFF"  # 已完成步驟字; STEP_DONE_BG 17.9:1
STEP_NOW_BG = BRAND_YELLOW  # 目前步驟色塊
STEP_NOW_TEXT = INK  # 目前步驟字
STEP_TODO_BG = SURFACE  # 未到步驟色塊
STEP_TODO_EDGE = BORDER_INPUT  # 未到步驟框
STEP_TODO_TEXT = TEXT_MUTED  # 未到步驟字
STEP_IDLE_EDGE = BORDER_SUBTLE  # 還沒開始分析時的色塊框 (九格全是框, 降低雜訊)
STEP_IDLE_TEXT = TEXT_DISABLED  # 還沒開始分析時的色塊字 (步驟名稱在 tooltip)

# --- 字型 (Qt 6 QFont.setFamilies: 英數用 Segoe UI, 缺字自動落到正黑體) ---
UI_FAMILIES = ["Segoe UI", "Microsoft JhengHei UI"]  # 介面字型
MONO_FAMILIES = ["Cascadia Mono", "Consolas"]  # 只用於 Primer 序列、log、版本雜湊


class TypeStyle(NamedTuple):
    """字級: 像素大小、粗細 (CSS 數值)、行高 (像素)"""

    px: int
    weight: int
    line: int


TYPE: dict[str, TypeStyle] = {
    "page_title": TypeStyle(18, 600, 24),  # 「NGS 分析」
    "rail_item": TypeStyle(15, 600, 20),  # 左欄 NGS / Sanger
    "rail_sub": TypeStyle(12, 400, 16),  # 左欄副標
    "section": TypeStyle(13, 600, 18),  # 步驟標籤、結果標題的數字
    "body": TypeStyle(13, 400, 18),  # 欄位文字、回報文字、表格
    "small": TypeStyle(12, 400, 16),  # 回饋行、狀態列、版本、tooltip
    "button": TypeStyle(13, 600, 18),  # 按鈕文字
    "step_letter": TypeStyle(11, 700, 14),  # A-I 色塊上的字母
    "mono": TypeStyle(12, 400, 17),  # 等寬字型文字
}

# --- 間距 (4 的倍數) ---
SPACE = {"xs": 4, "sm": 8, "md": 12, "lg": 16, "xl": 20, "xxl": 24, "x3": 32}

# --- 圓角 ---
RADIUS = {"control": 6, "panel": 8, "step": 4, "dot": 4, "badge": 10}

# --- 尺寸 (邏輯像素) ---
SIZE = {
    "window_default_w": 1040,  # 視窗預設寬
    "window_default_h": 660,  # 視窗預設高
    "window_min_w": 900,  # 視窗最小寬
    "window_min_h": 540,  # 視窗最小高
    "screen_fraction_pct": 96,  # 螢幕可用區較小時, 視窗取可用區的百分比
    "rail_w": 208,  # 左欄固定寬
    "rail_item_h": 56,  # 左欄類型項高
    "logo_h": 40,  # 標誌高 (寬依原圖比例)
    "statusbar_h": 28,  # 狀態列高
    "header_h": 48,  # 頁標題列高
    "tab_h": 32,  # 分頁列高
    "field_h": 32,  # 欄位、下拉高
    "button_h": 32,  # 一般按鈕高
    "rail_button_h": 28,  # 左欄內小按鈕高
    "link_h": 26,  # 左欄文字連結高
    "primary_h": 36,  # 主要按鈕高
    "primary_min_w": 128,  # 主要按鈕最小寬
    "browse_w": 88,  # 「選擇」按鈕寬
    "step_badge": 22,  # 步驟編號圓直徑
    "step_cell_w": 26,  # 步驟色塊寬
    "step_cell_h": 22,  # 步驟色塊高
    "step_gap": 2,  # 步驟色塊間距
    "action_bar_h": 64,  # 動作列高
    "action_bar_running_h": 76,  # 動作列高 (執行中, 含進度條)
    "progress_h": 4,  # 進度條高
    "table_row_h": 28,  # 表格列高
    "log_h": 180,  # Log 面板展開高度
    "banner_min_h": 36,  # 橫幅最小高
    "icon": 16,  # 圖示邊長
    "field_max_w": 720,  # 路徑欄最大寬
    "dot": 8,  # 狀態圓點直徑
    "border": 1,  # 一般框線寬
    "focus_border": 2,  # 焦點框線寬
    "toast_max_w": 360,  # 狀態列提示最大寬
    "viewer_w": 760,  # 文件視窗寬
    "viewer_h": 600,  # 文件視窗高
    "scrollbar_w": 10,  # 捲軸寬
    "scrollbar_min_h": 24,  # 捲軸把手最短長度
    "seg_h": 24,  # 語言切換按鈕高
    "running_dot": 8,  # 左欄「執行中」圓點直徑
    "row_button_h": 22,  # 結果表列尾按鈕高 (列高 28 內置中)
    "row_button_min_w": 56,  # 結果表列尾按鈕最小寬
    "error_icon": 32,  # 結果分頁流程錯誤狀態的圖示邊長
    "error_text_min_h": 120,  # 結果分頁錯誤原文框最小高
    "tab_min_w": 48,  # 分頁最小寬 (停用的「結果」也要像一個分頁)
    "banner_link_h": 20,  # 橫幅內文字按鈕最小高 (比一般連結矮, 橫幅才不會被撐高)
    "icon_text_gap": 4,  # 按鈕內圖示右側補的留白 (QSS 無法設定圖示與文字的間距)
}

# --- 動效時間 (毫秒); easing 曲線在 theme.py ---
MOTION_MS = {
    "log_open": 180,  # Log 面板展開
    "log_close": 140,  # Log 面板收合
    "toast_in": 150,  # 狀態列提示淡入
    "toast_hold": 2500,  # 狀態列提示停留
    "toast_out": 200,  # 狀態列提示淡出
    "hover": 100,  # 主要按鈕 hover 顏色
}

# 左欄文字連結與標籤的內距
RAIL_PAD_X = 24  # 左欄標誌與連結的左右內距
RAIL_CARD_PAD_X = 16  # 左欄對照表區的左右內距
RAIL_PAD_TOP = 20  # 左欄上內距
# 工作區左右內距、上內距
WORK_PAD_X = 24
WORK_PAD_TOP = 16

# --- 分析頁 (NGS / Sanger 共用) ---
# 尺寸 (邏輯像素)
ANALYSIS_SIZE = {
    "step_gutter": 28,  # 步驟編號圓所在的溝槽寬 (欄位左緣對齊標籤左緣)
    "label_gap": 6,  # 步驟標籤到欄位
    "feedback_h": 20,  # 回饋行最小高
    "combo_w": 360,  # 資料庫下拉寬
    "combo_label_w": 56,  # 「資料庫」小標籤寬 (中英文都放得下)
    "feedback_text_max_w": 600,  # 回饋文字最大寬 (路徑欄最大寬扣掉「查看清單」, 文字折行才不會把它推到右緣)
    "list_max_rows": 8,  # 展開清單最多顯示的列數 (其餘捲動)
    "detail_lines": 6,  # 動作列「詳細」展開的文字行數
    "banner_detail_lines": 4,  # 橫幅「詳細」展開的文字行數 (更多就在框內捲動)
    "dialog_w": 600,  # 設定對話框寬
    "dialog_label_w": 168,  # 設定對話框的欄位標籤寬
    "number_field_w": 96,  # 設定對話框門檻欄寬
    "tab_gap": 4,  # 分頁列與表單的間距
    "status_min_w": 96,  # 動作列狀態文字最小寬
}
# 動效時間 (毫秒) 與數值
ANALYSIS_MOTION_MS = {
    "progress": 240,  # 進度條數值
    "step_color": 160,  # 步驟色塊換色
    "breathe": 1600,  # 目前步驟呼吸一個來回
    "tick": 1000,  # 經過時間更新間隔
    "poll": 200,  # 等上一個分析收尾的輪詢間隔
}
BREATHE_MIN_OPACITY = 0.65  # 呼吸時最低不透明度
PROGRESS_STEPS = 1000  # 進度條內部刻度 (比例乘上它)
STEP_NOW_EDGE_WARN = WARNING  # 取消等待時, 目前步驟的外框色

# =====================================================================
# 第二版介面 (規格 §4): 元件只用下面的語意名稱; 不假設背景是淺色 (側邊欄可能是深色)。
# 與上方舊 token 並存; 舊介面移除後再清掉舊的。
# =====================================================================
TEXT_FAINT = "#686D77"  # 群組標題、表頭、提示回饋、未到步驟; 白 5.2:1
SEPARATOR = "#E3E4E8"  # 列分隔、里程碑未完成軌道、每樣本未到格 (裝飾)
CONTROL_EDGE = "#C4C7CE"  # 小按鈕框、未到里程碑框、捲軸 (裝飾; 按鈕靠文字辨識)
INPUT_EDGE = "#8C94A3"  # 可編輯欄位 hover 框; 白 3.05:1 (非文字 3:1)
SEG_TRACK = "#E4E5E9"  # 分段控制底、模式膠囊底; INK 14.2:1
SEG_HOVER = "#EAEBEE"  # 分段控制未選項 hover 底
HOVER = "#F0F1F3"  # 次要鈕、ghost、選單項、結果列 hover 底
PRESS = "#E6E7EB"  # 同上 pressed 底
DISABLED_FILL = "#E8E9EC"  # 主要按鈕停用底
BUBBLE = "#FFF3BF"  # 對話泡泡、目前里程碑光暈; INK 16.1:1
CARD_BG = SURFACE  # 卡片、底部列、選單、Log 的底
EDGE_LINE = "#DADBE0"  # 頂端列、底部列、Log 面板的 1px 邊線 (裝飾)
MENU_EDGE = SEPARATOR  # 選單外框

# 小魚專用顏色 (只在 paint.py 的預設向量小魚內使用)
FISH_LINE = "#1D1E22"  # 外框線與瞳孔
FISH_BODY = "#FFD60A"  # 身體
FISH_BELLY = "#FFF1A8"  # 肚子
FISH_FIN = "#F5B700"  # 鰭
FISH_BLUSH = "#FF9E8A"  # 腮紅 (繪製時 43% 不透明)
FISH_BUBBLE = "#7FB8A8"  # 吐出的泡泡


class Shadow(NamedTuple):
    """靜態柔和陰影 (paint.soft_shadow): 層數、往下偏移、疊起來的總不透明度 (0-255)"""

    layers: int
    dy: float
    alpha: int


SHADOW_RGB = (21, 23, 28)  # 陰影色 = INK
SHADOW = {
    "card": Shadow(8, 1, 18),  # 分組卡片、進度卡、結果卡
    "seg": Shadow(4, 1, 34),  # 分段控制選取塊
    "menu": Shadow(14, 4, 46),  # 選單
    "dialog": Shadow(20, 8, 60),  # 對話框
}

TYPE.update(
    {
        "caption": TypeStyle(12, 600, 16),  # 群組標題
        "label": TypeStyle(13, 600, 20),  # 列標題
        "small_btn": TypeStyle(12, 600, 16),  # 小按鈕
        "primary": TypeStyle(14, 700, 20),  # 主要按鈕
        "title": TypeStyle(17, 700, 24),  # 進度卡步驟名
        "bubble": TypeStyle(13, 600, 20),  # 泡泡
        "step_label": TypeStyle(11, 400, 16),  # 里程碑標籤 (目前步驟 700)
        "menu_title": TypeStyle(13, 600, 18),  # 選單項標題
        "menu_sub": TypeStyle(12, 400, 16),  # 選單項副標
    }
)

RADIUS.update(
    {
        "card": 12,  # 卡片
        "dialog": 14,  # 對話框
        "menu": 10,  # 選單
        "banner": 10,  # 橫幅
        "button": 8,  # 主要、次要、ghost、圖示鈕
        "small": 7,  # 小按鈕、欄位
        "seg": 8,  # 分段控制外框
        "seg_block": 6,  # 分段控制選取塊
        "bubble": 12,  # 泡泡
        "pill": 12,  # 模式膠囊
        "path": 6,  # 路徑欄 hover 框
        "menu_item": 6,  # 選單項 hover 底
    }
)

SIZE.update(
    {
        "btn_h": 36,  # 主要、次要、ghost 按鈕高
        "btn_secondary_min_w": 96,  # 次要按鈕最小寬
        "btn_small_h": 28,  # 小按鈕高
        "btn_pad": 16,  # 次要按鈕左右內距 (寬 = 文字 + 2 倍)
        "btn_primary_pad": 20,  # 主要按鈕左右內距
        "btn_small_pad": 12,  # 小按鈕左右內距
        "ghost_pad": 10,  # ghost 按鈕左右內距
        "ghost_gap": 6,  # ghost 圖示與文字間距
        "icon_btn": 32,  # 頂端列圖示鈕邊長
        "seg_track_h": 30,  # 分段控制高
        "seg_pad": 2,  # 分段控制選取塊內縮
        "seg_min_w": 200,  # 分段控制最小寬
        "seg_extra_w": 48,  # 分段控制寬 = 項數 * 最長標籤 + 這個值
        "bubble_pad_x": 12,  # 泡泡左右內距
        "bubble_pad_y": 8,  # 泡泡上下內距
        "bubble_tail": 7,  # 泡泡尾巴長
        "bubble_max_lines": 2,  # 泡泡最多行數
        "menu_pad": 6,  # 選單內縮 (項目與外框間)
        "menu_item_h": 32,  # 單行選單項高
        "menu_item_h2": 46,  # 兩行選單項高
        "menu_text_x": 36,  # 選單項文字左內距 (勾在 x 12)
        "menu_check_x": 12,  # 選單勾的 x
        "menu_min_w": 160,  # 選單最小寬
        "menu_sep_h": 9,  # 選單分隔線占高
        "menu_note_h": 22,  # 選單底部說明一行高
        "path_min_w": 110,  # 路徑值最小寬
        "path_h": 28,  # 路徑欄高
        "fish_hero": 84,  # 空白狀態大插圖
        "fish_card": 64,  # 進度卡
        "fish_card_compact": 56,  # 進度卡 (緊湊)
        "fish_row": 56,  # 小魚列、結果摘要
        "fish_row_compact": 44,  # 小魚列 (緊湊)
        "fish_gap": 18,  # 小魚右緣到泡泡
        "fish_no_extras_below": 40,  # 小魚寬低於此值不畫泡泡與星星
        "banner_h": 44,  # 橫幅單行高
        "badge_d": 20,  # 步驟編號圓直徑
        "cell_h": 8,  # 每樣本格高
        "cell_gap": 4,  # 每樣本格間距
        "cell_max": 24,  # 超過此樣本數改成連續進度條
        "scrollbar_w2": 6,  # 第二版捲軸寬
        "row_text_x": 48,  # 卡片內標題左緣 (卡片左緣 + 此值); 列分隔線也從這裡畫起
    }
)

BADGE_FONT_RATIO = 0.55  # 編號圓數字字級 = 直徑 * 此值

# 里程碑 (規格 §5)
MILESTONE = {
    "done_r": 13,  # 完成: 實心半徑
    "now_r": 15,  # 目前: 黃圓半徑
    "halo_r": 21,  # 目前: 光暈半徑 (也是首尾圓心內縮)
    "todo_r": 12.5,  # 未到: 半徑
    "track": 4,  # 軌道粗
    "label_gap": 22,  # 標籤到圓心
    "height": 64,  # 區塊高
}

MOTION_MS.update(
    {
        "bubble": 200,  # 泡泡換句 (淡出 + 淡入)
        "fish": 160,  # 小魚換神情
        "segment": 180,  # 分段控制選取塊滑動
        "menu_in": 120,  # 選單出現
        "menu_out": 80,  # 選單關閉
        "tick_forward": 160,  # 步驟前進: 勾放大
        "track_fill": 240,  # 步驟前進: 軌道填滿、總進度線、每樣本格換色
        "halo": 1600,  # 光暈呼吸一個來回
    }
)
MENU_SCALE_FROM = 0.97  # 選單出現的起始縮放
HALO_MIN_OPACITY = 0.4  # 光暈呼吸最低不透明度
