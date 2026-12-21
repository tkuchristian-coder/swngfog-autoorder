import os
from datetime import datetime

# swngfog API 設定（支援 GitHub Actions Secrets 注入，本地執行 fallback 硬編碼）
SWNGFOG_API_KEY = os.environ.get("SWNGFOG_API_KEY", "")
SWNGFOG_API_URL = "https://www.swngfog.com/api/v1"

# Google Sheet 設定
SHEET_ID = os.environ.get("SHEET_ID", "1sbYoxrrMOPZsA2q6dPDqzU3OvoWykcsy-4ao9f9oyJk")
SHEET_TAB_NAME = os.environ.get("SHEET_TAB_NAME", "2026年3月")

# 從第幾列開始處理（含標題列後的第一行資料是第2列，index從1起算）
# 使用者執行前請修改此值
START_ROW = 6400  # 6400 以前不動（人工/舊系統已處理）

# ── 自動下單：服務名稱 → swngfog server ID ──────────────────
SERVICE_MAP = {
    # 粉絲類 (ID 3)
    "普通台灣粉":   3,
    "台港華人":     3,
    "快速台灣粉":   3,

    # 讚類 (ID 7) — 最低下單單位 = 10（swngfog 新規則）
    "台灣讚":           7,
    "快速台灣讚":       7,
    "真人讚":           7,
    "台港華人讚":       7,
    "陳輝自動讚/台港華人": 7,
    "台灣自動讚":       7,
    "真人自動讚":       7,
    "高品質台灣自動讚": 7,
    "普通台灣讚":       7,
}

# ── 白名單：只處理這些服務類別，其餘全部靜默跳過 ──
# 空集合 () 或 None 表示不啟用白名單（走原本 SERVICE_MAP / MANUAL_SERVICES 邏輯）
ALLOWED_SERVICES = {"普通台灣粉", "快速台灣粉", "台灣讚", "台灣自動讚", "台港華人讚"}

# 白名單外的服務(真人粉、高品質、內部使用…)從這列起寄 email 通知人工 + 標「已通知人工」
# 更早的舊列不寄(避免一次狂寄歷史單)
MANUAL_NOTIFY_START_ROW = 6400  # 12/6 改為 START_ROW:補寄所有歷史人工單(寄過會標「已通知人工」,不會重寄)

# ── 每服務下單單位（override 預設 BATCH_SIZE）──
# 未列出的服務走 BATCH_SIZE 預設值
# 註：此值同時作為該服務的最低單位（min quantity）；餘量小於此值時併入最後一批
SERVICE_BATCH_SIZE = {
    "台灣讚": 10,
    "台灣自動讚": 10,
    "台港華人讚": 10,
}

# ── 跳過名單：C 欄（IGID/連結）命中時直接標記完成，不送 swngfog ──
# 比對方式：case-insensitive 完全相符（去除前後空白）
SKIP_LINKS = {
    "c.chienc",
}

# ── 人工處理：遇到這些服務改寄 email，不自動下單 ────────────
# Email 內容會告知服務名稱、IGID、數量，請手動安排
MANUAL_SERVICES = {
    "真人粉",
    "高品質(頂級)80-200",
    "高品質(頂級)300",
    "高品質(頂級)500",
    "高品質(頂級)600",
    "高品質(頂級)800",
    "互動粉",
    "台灣按讚粉中高互動",
    "智能按讚粉超高互動",
    "優質或高品質讚(200-500)",
    "頂級讚(追蹤500)",
    "快速普通台灣粉",
}

# 欄位 index（0-based）
COL_ORDER_NO = 0   # A欄：訂單號
COL_SERVICE  = 1   # B欄：服務類型
COL_LINK     = 2   # C欄：IG連結/IGID
COL_QTY      = 3   # D欄：數量
COL_AI_TAG   = 6   # G欄：AI下單標記
COL_STATUS   = 8   # I欄：下單狀態(main.py 寫入:等待處理/處理中/完成/已通知人工)
COL_FOG_IDS  = 9   # J欄：fog 訂單 ID 記錄(first-last 範圍,供 verify 查交付)
COL_DELIVERY = 10  # K欄：實際交付狀態(verify_delivery.py 寫入:已到帳/派送中:X%/異常)

# ── smmengine.com:台灣讚 / 台灣自動讚 / 陳輝自動讚 改走這裡(smm_engine.py)──────
SMM_API_URL     = "https://smmengine.com/api/v2"
SMM_API_KEY     = os.environ.get("SMMENGINE_API_KEY", "")
SMM_SERVICE_ID  = 1077            # Instagram Chinese Likes [Traditional](min 5 / max 2000)
SMM_SERVICES    = {"台灣讚", "台灣自動讚", "陳輝自動讚/台港華人"}
SMM_START_ROW   = 10035           # 從這列起上面 3 種服務走 smmengine;之前的列照舊
SMM_MIN_QTY     = 5               # 下單/補單最低數量;Partial 剩餘 < 5 → 寄信
SMM_MAX_QTY     = 2000            # 服務上限;超過 → 寄信人工
SMM_MAX_REFILLS = 3               # Partial 最多補 3 次;第 3 次補單仍 Partial → 寄信
SMM_TAG         = "引擎下單"      # 全部完成後 G 欄寫這個
# I 欄狀態
SMM_ST_PLACING   = "smm下單中"    # 送出新單前先標;若腳本中途掛掉,下一輪看到會寄信請人工確認
SMM_ST_ACTIVE    = "smm處理中"    # 已下單,等每 6 小時的追蹤
SMM_ST_REFILLING = "smm補單中"    # 送出補單前先標
SMM_ST_WAITING   = "smm等待中"    # 同連結已有進行中的 smmengine 訂單被拒 → 等每 6 小時的追蹤再重下
SMM_ST_RETRYING  = "smm重下中"    # 6 小時追蹤重下「smm等待中」的列時,送出前先標

# 從哪一行起才寫 AI下單 標記（G欄）
AI_TAG_START_ROW = 818

# 每批固定數量
BATCH_SIZE = 10

# Email 通知設定
ALERT_EMAIL_TO   = "snowmiecpay@gmail.com"
ALERT_EMAIL_FROM = "snowmiecpay@gmail.com"
# Gmail App Password（16碼）
# 申請：Google 帳號 → 安全性 → 兩步驟驗證 → 應用程式密碼
ALERT_EMAIL_PASSWORD = os.environ.get("GMAIL_PASSWORD", "")
