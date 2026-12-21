"""
smmengine.com 下單 + Partial 補單追蹤(台灣讚 / 台灣自動讚 / 陳輝自動讚/台港華人)

用法:
  main.py 每 10 分鐘呼叫 place_new_orders()  → 下新單(一筆訂單 = 一張單,數量照 D 欄)
  python smm_engine.py track                 → 每 6 小時追蹤 + Partial 補單(smm-track workflow)
  python smm_engine.py check                 → 只查餘額 / 服務資訊 / 各狀態列數,不下單

I 欄狀態流:
  空 / 等待處理 → smm下單中 → smm處理中 ─(Completed)→ 完成 + G 欄「引擎下單」
                                        ─(Partial)──→ smm補單中 → smm處理中(J 欄接上補單編號)
  需要人看的情況(取消 / 補 3 次仍未完成 / 剩餘 < 5 / 下單錯誤 / 結果不明)→ 已通知人工 + 寄信

同連結已有進行中訂單(smmengine 回 "You have active order with this link"):
  - 新單被拒 → smm等待中(不寄信)→ 每 6 小時的追蹤 smm重下中 → 重下成功 smm處理中 / 仍被拒退回 smm等待中
  - 補單被拒 → 維持 smm處理中(不寄信),6 小時後的追蹤再補

防重複下單:
  - 送出前先把 I 欄標成 smm下單中 / smm補單中 / smm重下中,成功後 I、J 一次寫回。
    若腳本在送出途中被砍,下一輪看到殘留的 smm下單中 / smm補單中 / smm重下中 不會重下,而是寄信請人工確認。
  - J 欄已有訂單編號但 I 欄被清空 → 不自動重下(寄信),要重下請同時清空 I、J。
"""

import os
import sys
import smtplib
from datetime import datetime, timezone
from email.mime.text import MIMEText

import requests
import gspread
from gspread.exceptions import APIError

from config import (
    SHEET_ID, SHEET_TAB_NAME,
    COL_ORDER_NO, COL_SERVICE, COL_LINK, COL_QTY, COL_STATUS, COL_FOG_IDS,
    ALERT_EMAIL_TO, ALERT_EMAIL_FROM, ALERT_EMAIL_PASSWORD,
    SMM_API_URL, SMM_API_KEY, SMM_SERVICE_ID, SMM_SERVICES, SMM_START_ROW,
    SMM_MIN_QTY, SMM_MAX_QTY, SMM_MAX_REFILLS, SMM_TAG,
    SMM_ST_PLACING, SMM_ST_ACTIVE, SMM_ST_REFILLING, SMM_ST_WAITING, SMM_ST_RETRYING,
)

CREDENTIALS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "credentials.json")

# 欄位字母(1-based 欄號 → A1 表示法)
COL_G_LETTER = "G"
COL_I_LETTER = "I"
COL_J_LETTER = "J"

MANUAL = "已通知人工"
DONE = "完成"


def log(msg):
    print(msg, flush=True)


# ─────────────────────────────────────────────
# Email
# ─────────────────────────────────────────────

def send_email(subject, body):
    if not ALERT_EMAIL_PASSWORD:
        log(f"  [EMAIL 略過] 未設定 App Password。主旨:{subject}")
        return
    try:
        msg = MIMEText(body, "plain", "utf-8")
        msg["Subject"] = subject
        msg["From"] = ALERT_EMAIL_FROM
        msg["To"] = ALERT_EMAIL_TO
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=15) as smtp:
            smtp.login(ALERT_EMAIL_FROM, ALERT_EMAIL_PASSWORD)
            smtp.sendmail(ALERT_EMAIL_FROM, ALERT_EMAIL_TO, msg.as_string())
        log(f"  [EMAIL 已寄出] 主旨:{subject}")
    except Exception as e:
        log(f"  [EMAIL 失敗] {e}")


def _row_info(row_num, order_no, service, link, qty, ids=None):
    s = (
        f"  列號   :{row_num}\n"
        f"  訂單號 :{order_no}\n"
        f"  服務   :{service}\n"
        f"  連結   :{link}\n"
        f"  數量   :{qty}\n"
    )
    if ids:
        s += f"  smmengine 訂單:{', '.join(ids)}\n"
    return s


# ─────────────────────────────────────────────
# smmengine API
# ─────────────────────────────────────────────

class SmmUnknown(Exception):
    """送出後無法確定是否成功(timeout / 連線中斷 / 非預期回應)"""


class SmmSystemic(Exception):
    """整體性錯誤(餘額不足 / API key / 服務 ID / 被擋),之後的單也會失敗"""


SYSTEMIC_HINTS = ("fund", "balance", "api key", "service id", "invalid action")


def _post(data, timeout):
    r = requests.post(SMM_API_URL, data={"key": SMM_API_KEY, **data}, timeout=timeout)
    try:
        return r.status_code, r.json()
    except ValueError:
        return r.status_code, None


def smm_add(link, qty):
    """
    下單。成功回傳訂單編號(str)。
    明確失敗(單沒建立):單筆問題 raise ValueError(錯誤訊息),整體問題 raise SmmSystemic。
    結果不明:raise SmmUnknown。
    """
    try:
        code, j = _post({"action": "add", "service": SMM_SERVICE_ID,
                         "link": link, "quantity": int(qty)}, timeout=60)
    except requests.RequestException as e:
        raise SmmUnknown(f"連線錯誤:{e}") from e
    if isinstance(j, dict):
        if j.get("order"):
            return str(j["order"])
        if j.get("error"):
            err = str(j["error"])
            if any(h in err.lower() for h in SYSTEMIC_HINTS):
                raise SmmSystemic(err)
            raise ValueError(err)
    if j is None and code in (401, 403, 429):
        # 非 JSON 的 401/403/429 = 被防火牆擋在門外,請求沒進到系統
        raise SmmSystemic(f"HTTP {code}(非 JSON 回應,可能 IP 被擋或限流)")
    raise SmmUnknown(f"HTTP {code},回應:{str(j)[:200]}")


def is_link_busy(err):
    """smmengine 拒單原因是「同連結已有進行中訂單」(You have active order with this link)。"""
    return "active order" in str(err).lower()


def _parse_qty(qty_raw):
    try:
        qty = int(float(qty_raw))
        return qty if qty == float(qty_raw) else None
    except (ValueError, TypeError):
        return None


def smm_status_many(ids):
    """查多筆狀態。回傳 {order_id: dict};整體錯誤 raise SmmSystemic"""
    out = {}
    for i in range(0, len(ids), 100):
        chunk = ids[i:i + 100]
        code, j = _post({"action": "status", "orders": ",".join(chunk)}, timeout=60)
        if not isinstance(j, dict):
            raise SmmSystemic(f"查狀態失敗:HTTP {code},非 JSON 回應")
        if "error" in j and not any(k in j for k in chunk):
            raise SmmSystemic(f"查狀態失敗:{j['error']}")
        if "status" in j and len(chunk) == 1:
            out[chunk[0]] = j            # 有些 panel 單筆時不包 key
            continue
        for oid in chunk:
            v = j.get(oid)
            out[oid] = v if isinstance(v, dict) else {"error": f"回應缺少此訂單:{v}"}
    return out


def normalize_link(raw):
    link = raw.strip()
    if "instagram.com" in link:
        link = link.split("?")[0].split("#")[0]   # 去掉分享追蹤參數
    return link


def parse_ids(j_value):
    return [x.strip() for x in str(j_value or "").split(",") if x.strip().isdigit()]


# ─────────────────────────────────────────────
# Sheet 工具
# ─────────────────────────────────────────────

def get_ws():
    gc = gspread.service_account(filename=CREDENTIALS_FILE)
    return gc.open_by_key(SHEET_ID).worksheet(SHEET_TAB_NAME)


def _cell(row, col):
    return row[col].strip() if col < len(row) else ""


def resolve_row(ws, order_no, row_num):
    """用 A 欄訂單號在 live sheet 找實際列號(防使用者移列/刪列)。找不到回 None"""
    if not order_no:
        return row_num
    found = ws.find(order_no, in_column=1)
    return found.row if found else None


def read_live_ij(ws, r):
    v = ws.get(f"{COL_I_LETTER}{r}:{COL_J_LETTER}{r}")
    row = (v[0] if v else []) + ["", ""]
    return row[0].strip(), row[1].strip()


def write_ij(ws, r, status, j_value):
    ws.update(range_name=f"{COL_I_LETTER}{r}:{COL_J_LETTER}{r}",
              values=[[status, j_value]], value_input_option="RAW")


def write_i(ws, r, status):
    ws.update(range_name=f"{COL_I_LETTER}{r}", values=[[status]], value_input_option="RAW")


def write_done(ws, r):
    ws.batch_update([
        {"range": f"{COL_I_LETTER}{r}", "values": [[DONE]]},
        {"range": f"{COL_G_LETTER}{r}", "values": [[SMM_TAG]]},
    ], value_input_option="RAW")


def mark_manual(ws, r, subject, body):
    send_email(subject, body)
    try:
        write_i(ws, r, MANUAL)
        log(f"  [✓] 列{r} I 欄標「{MANUAL}」")
    except Exception as e:
        log(f"  [警告] 列{r} 寫「{MANUAL}」失敗:{e}")


def _systemic_email_due():
    # 整體性錯誤(餘額不足等)每 10 分鐘都會碰到,只在每小時的前 10 分鐘寄,約 1 小時 1 封
    return datetime.now(timezone.utc).minute < 10


# ─────────────────────────────────────────────
# 下新單(main.py 每 10 分鐘呼叫)
# ─────────────────────────────────────────────

def is_smm_row(row_num, service_name):
    return row_num >= SMM_START_ROW and service_name in SMM_SERVICES


def place_new_orders(ws, all_rows, dry_run=False):
    if not SMM_API_KEY:
        log("[smm] 未設定 SMMENGINE_API_KEY,略過 smmengine 下單")
        return
    placed = 0
    for idx in range(SMM_START_ROW - 1, len(all_rows)):
        row = all_rows[idx]
        row_num = idx + 1
        service = _cell(row, COL_SERVICE)
        if not is_smm_row(row_num, service):
            continue
        order_no = _cell(row, COL_ORDER_NO)
        link_raw = _cell(row, COL_LINK)
        qty_raw = _cell(row, COL_QTY)
        status = _cell(row, COL_STATUS)
        j_value = _cell(row, COL_FOG_IDS)

        if status not in ("", "等待處理", SMM_ST_PLACING):
            continue
        if not link_raw:
            continue

        try:
            r = resolve_row(ws, order_no, row_num)
        except Exception as e:
            log(f"[smm] 列{row_num} #{order_no} 查訂單號失敗,跳過:{e}")
            continue
        if r is None:
            log(f"[smm] 列{row_num} #{order_no} 在 live sheet 找不到(可能被刪),跳過")
            continue
        info = _row_info(r, order_no, service, link_raw, qty_raw, parse_ids(j_value))

        # 上一輪送單途中被中斷 → 不知道有沒有下成功,交給人工
        if status == SMM_ST_PLACING:
            log(f"[smm] 列{r} #{order_no} 殘留「{SMM_ST_PLACING}」,上一輪送單途中中斷")
            if not dry_run:
                mark_manual(ws, r,
                    f"[smmengine] ⚠️ 下單結果不明,請確認:訂單#{order_no}",
                    "上一輪送單到 smmengine 途中腳本被中斷,無法確定這筆有沒有下成功:\n\n"
                    f"{info}\n請到 smmengine 後台用連結搜尋確認:\n"
                    "  - 有下成功 → 把訂單編號填進 J 欄,I 欄改「smm處理中」即可接回自動追蹤\n"
                    "  - 沒下成功 → 把 I 欄清空,下一輪會自動下單")
            continue

        # J 欄已有編號但 I 欄是空的 → 可能已下過,不自動重下
        if j_value:
            log(f"[smm] 列{r} #{order_no} J 欄已有內容「{j_value}」但 I 欄為空,不自動下單")
            if not dry_run:
                mark_manual(ws, r,
                    f"[smmengine] 未自動下單(J 欄已有內容):訂單#{order_no}",
                    f"這筆的 J 欄已經有內容「{j_value}」,但 I 欄是空的。\n"
                    "為了避免重複下單,系統沒有自動下單:\n\n"
                    f"{info}\n確定要重新下單的話,請把 I 欄和 J 欄都清空。")
            continue

        qty = _parse_qty(qty_raw)
        if qty is None or qty < SMM_MIN_QTY or qty > SMM_MAX_QTY:
            reason = (f"數量「{qty_raw}」無法解析" if qty is None
                      else f"數量 {qty} 超出 smmengine 服務 {SMM_SERVICE_ID} 的範圍 {SMM_MIN_QTY}~{SMM_MAX_QTY}")
            log(f"[smm] 列{r} #{order_no} {reason},通知人工")
            if not dry_run:
                mark_manual(ws, r,
                    f"[smmengine] 需要人工:{service} × {qty_raw}(訂單#{order_no})",
                    f"{reason},沒有自動下單:\n\n{info}\n手動處理完後請把 I 欄改成「完成」。")
            continue

        link = normalize_link(link_raw)
        log(f"[smm] 列{r} #{order_no} {service} × {qty} → smmengine 服務 {SMM_SERVICE_ID}  {link}")
        if dry_run:
            log("  (dry-run,不送出)")
            continue

        # 先標「下單中」再送,中途被砍時下一輪才不會重下
        write_i(ws, r, SMM_ST_PLACING)
        try:
            oid = smm_add(link, qty)
        except SmmSystemic as e:
            log(f"  [smm 整體錯誤] {e} → 這筆退回待下單,本輪停止 smmengine 下單")
            write_i(ws, r, status)   # 退回原狀態,問題解決後自動重下
            if _systemic_email_due():
                send_email(f"[smmengine] ⛔ 無法下單:{e}",
                           f"smmengine 回應:{e}\n\n本輪起 smmengine 下單暫停,問題排除(例如充值)後會自動繼續,"
                           f"不需要改 Sheet。\n\n卡住的第一筆:\n{info}\n(此信約每小時寄一次,直到恢復)")
            return
        except ValueError as e:
            if is_link_busy(e):
                log(f"  [smm 同連結有進行中訂單] {e} → I=「{SMM_ST_WAITING}」,等每 6 小時的追蹤再重下")
                write_i(ws, r, SMM_ST_WAITING)
                continue
            log(f"  [smm 下單被拒] {e}")
            mark_manual(ws, r,
                f"[smmengine] 下單被拒:{service} × {qty}(訂單#{order_no})",
                f"smmengine 拒絕這筆下單,回應:{e}\n\n{info}\n"
                "請確認連結是否正確 / 貼文是否公開。要重下請把 I 欄清空;人工處理完請改「完成」。")
            continue
        except SmmUnknown as e:
            log(f"  [smm 結果不明] {e}")
            mark_manual(ws, r,
                f"[smmengine] ⚠️ 下單結果不明,請確認:訂單#{order_no}",
                f"送單到 smmengine 時發生錯誤,無法確定有沒有下成功:{e}\n\n{info}\n"
                "請到 smmengine 後台用連結搜尋確認:\n"
                "  - 有下成功 → 把訂單編號填進 J 欄,I 欄改「smm處理中」即可接回自動追蹤\n"
                "  - 沒下成功 → 把 I 欄清空,下一輪會自動下單")
            continue

        # 成功 → I、J 一次寫回(失敗重試,真的寫不進去就寄信附上訂單編號)
        for attempt in range(3):
            try:
                write_ij(ws, r, SMM_ST_ACTIVE, oid)
                log(f"  [✓] smmengine 訂單 {oid},列{r} I=「{SMM_ST_ACTIVE}」J={oid}")
                break
            except Exception as e:
                log(f"  [警告] 寫回 sheet 失敗({attempt + 1}/3):{e}")
        else:
            send_email(f"[smmengine] ⚠️ 已下單但寫回 Sheet 失敗:訂單#{order_no}",
                       f"smmengine 已成功下單,訂單編號 {oid},但寫回 Sheet 失敗:\n\n{info}\n"
                       f"請手動把 J 欄填 {oid}、I 欄改「{SMM_ST_ACTIVE}」。")
        placed += 1
    if placed:
        log(f"[smm] 本輪 smmengine 新下單 {placed} 筆")


# ─────────────────────────────────────────────
# 每 6 小時追蹤 + Partial 補單
# ─────────────────────────────────────────────

def _retry_waiting(ws, r, order_no, service, link_raw, qty_raw, ids, info,
                   can_order, summary, dry_run):
    """
    重下「smm等待中」的列(之前因同連結有進行中訂單被拒)。
    回傳 False 表示遇到整體錯誤(例如餘額不足),本輪之後不要再下單/補單。
    """
    if ids:
        log(f"  列{r} #{order_no}「{SMM_ST_WAITING}」但 J 欄已有編號 {ids} → 通知人工")
        summary["通知人工"] += 1
        if not dry_run:
            mark_manual(ws, r, f"[smmengine] ⚠️ 等待中的列 J 欄已有編號:訂單#{order_no}",
                        f"I 欄是「{SMM_ST_WAITING}」但 J 欄已經有 smmengine 編號,為避免重複下單沒有重下:\n\n{info}\n"
                        f"已下過的話 I 欄改「{SMM_ST_ACTIVE}」即可接回追蹤;確定要重下請清空 J 欄並把 I 欄改回「{SMM_ST_WAITING}」。")
        return True

    qty = _parse_qty(qty_raw)
    link = normalize_link(link_raw)
    if not link or qty is None or qty < SMM_MIN_QTY or qty > SMM_MAX_QTY:
        reason = ("C 欄連結為空" if not link
                  else f"數量「{qty_raw}」無法解析" if qty is None
                  else f"數量 {qty} 超出範圍 {SMM_MIN_QTY}~{SMM_MAX_QTY}")
        log(f"  列{r} #{order_no} 等待中但{reason} → 通知人工")
        summary["通知人工"] += 1
        if not dry_run:
            mark_manual(ws, r, f"[smmengine] 需要人工:{service} × {qty_raw}(訂單#{order_no})",
                        f"{reason},沒有自動重下:\n\n{info}\n手動處理完後請把 I 欄改成「完成」。")
        return True

    if not can_order:
        log(f"  列{r} #{order_no} 等待中,本輪已停止下單,下一輪再試")
        summary["略過"] += 1
        return True

    log(f"  列{r} #{order_no} 等待中 → 重下 {service} × {qty}  {link}")
    if dry_run:
        summary["重下"] += 1
        return True

    live_i, live_j = read_live_ij(ws, r)
    if live_i != SMM_ST_WAITING or live_j:
        log(f"    live sheet 已變動(I={live_i} J={live_j}),跳過")
        summary["略過"] += 1
        return True

    write_i(ws, r, SMM_ST_RETRYING)
    try:
        oid = smm_add(link, qty)
    except SmmSystemic as e:
        log(f"    [smm 整體錯誤] {e} → 退回「{SMM_ST_WAITING}」,本輪停止下單")
        write_i(ws, r, SMM_ST_WAITING)
        send_email(f"[smmengine] ⛔ 重下失敗:{e}",
                   f"smmengine 回應:{e}\n\n本輪停止下單/補單,6 小時後的追蹤會再試(不需要改 Sheet)。\n\n"
                   f"卡住的第一筆:\n{info}")
        summary["略過"] += 1
        return False
    except ValueError as e:
        if is_link_busy(e):
            log(f"    [同連結仍有進行中訂單] → 維持「{SMM_ST_WAITING}」,6 小時後再試")
            write_i(ws, r, SMM_ST_WAITING)
            summary["等待"] += 1
            return True
        log(f"    [smm 下單被拒] {e}")
        summary["通知人工"] += 1
        mark_manual(ws, r, f"[smmengine] 下單被拒:{service} × {qty}(訂單#{order_no})",
                    f"smmengine 拒絕這筆下單,回應:{e}\n\n{info}\n"
                    "請確認連結是否正確 / 貼文是否公開。要重下請把 I 欄清空;人工處理完請改「完成」。")
        return True
    except SmmUnknown as e:
        log(f"    [smm 結果不明] {e}")
        summary["通知人工"] += 1
        mark_manual(ws, r, f"[smmengine] ⚠️ 下單結果不明,請確認:訂單#{order_no}",
                    f"重下時發生錯誤,無法確定有沒有下成功:{e}\n\n{info}\n"
                    "請到 smmengine 後台用連結搜尋確認:\n"
                    "  - 有下成功 → 把訂單編號填進 J 欄,I 欄改「smm處理中」即可接回自動追蹤\n"
                    f"  - 沒下成功 → I 欄改「{SMM_ST_WAITING}」,下次追蹤會再重下")
        return True

    for attempt in range(3):
        try:
            write_ij(ws, r, SMM_ST_ACTIVE, oid)
            log(f"    [✓] 重下成功 smmengine 訂單 {oid},I=「{SMM_ST_ACTIVE}」J={oid}")
            break
        except Exception as e:
            log(f"    [警告] 寫回 sheet 失敗({attempt + 1}/3):{e}")
    else:
        send_email(f"[smmengine] ⚠️ 已下單但寫回 Sheet 失敗:訂單#{order_no}",
                   f"smmengine 已成功下單,訂單編號 {oid},但寫回 Sheet 失敗:\n\n{info}\n"
                   f"請手動把 J 欄填 {oid}、I 欄改「{SMM_ST_ACTIVE}」。")
    summary["重下"] += 1
    return True


def track_orders(dry_run=False):
    if not SMM_API_KEY:
        log("[smm] 未設定 SMMENGINE_API_KEY,結束")
        return
    ws = get_ws()
    all_rows = ws.get_all_values()

    targets = []   # (row_num, order_no, service, link, qty, status, ids)
    for idx in range(SMM_START_ROW - 1, len(all_rows)):
        row = all_rows[idx]
        status = _cell(row, COL_STATUS)
        if status not in (SMM_ST_ACTIVE, SMM_ST_REFILLING, SMM_ST_WAITING, SMM_ST_RETRYING):
            continue
        targets.append((idx + 1, _cell(row, COL_ORDER_NO), _cell(row, COL_SERVICE),
                        _cell(row, COL_LINK), _cell(row, COL_QTY), status,
                        parse_ids(_cell(row, COL_FOG_IDS))))
    log(f"[smm 追蹤] 需要追蹤 {len(targets)} 列")
    if not targets:
        return

    last_ids = [t[6][-1] for t in targets if t[5] == SMM_ST_ACTIVE and t[6]]
    try:
        statuses = smm_status_many(last_ids) if last_ids else {}
    except (SmmSystemic, requests.RequestException) as e:
        log(f"[smm 追蹤] 查狀態失敗:{e}")
        send_email(f"[smmengine] ⛔ 追蹤時查詢狀態失敗",
                   f"每 6 小時的 Partial 追蹤無法查詢 smmengine 訂單狀態:{e}\n\n下一輪(6 小時後)會再試。")
        return

    can_order = True
    summary = {"完成": 0, "進行中": 0, "補單": 0, "重下": 0, "等待": 0, "通知人工": 0, "略過": 0}
    for row_num, order_no, service, link_raw, qty_raw, status, ids in targets:
        try:
            r = resolve_row(ws, order_no, row_num)
        except Exception as e:
            log(f"  列{row_num} #{order_no} 查訂單號失敗,跳過:{e}")
            summary["略過"] += 1
            continue
        if r is None:
            log(f"  列{row_num} #{order_no} 找不到(可能被刪),跳過")
            summary["略過"] += 1
            continue
        info = _row_info(r, order_no, service, link_raw, qty_raw, ids)

        if status == SMM_ST_REFILLING:
            log(f"  列{r} #{order_no} 殘留「{SMM_ST_REFILLING}」,上一輪補單途中中斷 → 通知人工")
            summary["通知人工"] += 1
            if not dry_run:
                mark_manual(ws, r,
                    f"[smmengine] ⚠️ 補單結果不明,請確認:訂單#{order_no}",
                    "上一輪送補單到 smmengine 途中腳本被中斷,無法確定補單有沒有下成功:\n\n"
                    f"{info}\n請到 smmengine 後台確認:\n"
                    "  - 補單有下成功 → 把補單編號用逗號接在 J 欄後面,I 欄改「smm處理中」\n"
                    "  - 沒下成功 → I 欄改「smm處理中」,下次追蹤會重新判斷是否補單")
            continue

        if status == SMM_ST_RETRYING:
            log(f"  列{r} #{order_no} 殘留「{SMM_ST_RETRYING}」,上一輪重下途中中斷 → 通知人工")
            summary["通知人工"] += 1
            if not dry_run:
                mark_manual(ws, r,
                    f"[smmengine] ⚠️ 下單結果不明,請確認:訂單#{order_no}",
                    "上一輪追蹤重下這筆(原本因同連結有進行中訂單而等待)時腳本被中斷,"
                    "無法確定有沒有下成功:\n\n"
                    f"{info}\n請到 smmengine 後台用連結搜尋確認:\n"
                    "  - 有下成功 → 把訂單編號填進 J 欄,I 欄改「smm處理中」即可接回自動追蹤\n"
                    f"  - 沒下成功 → I 欄改「{SMM_ST_WAITING}」,下次追蹤會再重下")
            continue

        if status == SMM_ST_WAITING:
            if not _retry_waiting(ws, r, order_no, service, link_raw, qty_raw, ids, info,
                                  can_order, summary, dry_run):
                can_order = False
            continue

        if not ids:
            log(f"  列{r} #{order_no} I 欄是「{SMM_ST_ACTIVE}」但 J 欄沒有訂單編號 → 通知人工")
            summary["通知人工"] += 1
            if not dry_run:
                mark_manual(ws, r, f"[smmengine] ⚠️ J 欄缺少訂單編號:訂單#{order_no}",
                            f"I 欄是「{SMM_ST_ACTIVE}」但 J 欄沒有 smmengine 訂單編號,無法追蹤:\n\n{info}\n"
                            f"請補上 J 欄編號(I 欄維持「{SMM_ST_ACTIVE}」),或人工處理後改「完成」。")
            continue

        last = ids[-1]
        st = statuses.get(last) or {}
        s = str(st.get("status", "")).strip().lower()
        refills_done = len(ids) - 1

        if st.get("error"):
            err = str(st["error"])
            log(f"  列{r} #{order_no} 訂單 {last} 查詢錯誤:{err}")
            if "incorrect order" in err.lower():
                summary["通知人工"] += 1
                if not dry_run:
                    mark_manual(ws, r, f"[smmengine] ⚠️ 查不到 smmengine 訂單:訂單#{order_no}",
                                f"smmengine 回應訂單 {last} 不存在或不屬於這個帳號:{err}\n\n{info}")
            else:
                summary["略過"] += 1
            continue

        if s == "completed":
            log(f"  列{r} #{order_no} 訂單 {last} Completed → 完成")
            summary["完成"] += 1
            if not dry_run:
                write_done(ws, r)
            continue

        if s in ("pending", "in progress", "processing"):
            log(f"  列{r} #{order_no} 訂單 {last} {st.get('status')}(剩 {st.get('remains')}),等下一輪")
            summary["進行中"] += 1
            continue

        if s in ("canceled", "cancelled", "refunded"):
            log(f"  列{r} #{order_no} 訂單 {last} 被取消 → 通知人工")
            summary["通知人工"] += 1
            if not dry_run:
                mark_manual(ws, r,
                    f"[smmengine] 訂單被取消,請人工確認:{service}(訂單#{order_no})",
                    f"smmengine 訂單 {last} 狀態為 {st.get('status')}(整筆取消/退款)。\n"
                    "可能是貼文被刪除、帳號設私人或其他權限問題,請人工確認:\n\n"
                    f"{info}\n處理完後請把 I 欄改成「完成」。")
            continue

        if s == "partial":
            try:
                remains = int(float(st.get("remains", 0)))
            except (TypeError, ValueError):
                remains = -1
            if remains == 0:
                log(f"  列{r} #{order_no} 訂單 {last} Partial 但剩餘 0 → 完成")
                summary["完成"] += 1
                if not dry_run:
                    write_done(ws, r)
                continue
            if remains < 0:
                log(f"  列{r} #{order_no} 訂單 {last} Partial 但剩餘數量無法解析:{st.get('remains')} → 通知人工")
                summary["通知人工"] += 1
                if not dry_run:
                    mark_manual(ws, r, f"[smmengine] ⚠️ Partial 剩餘數量異常:訂單#{order_no}",
                                f"smmengine 訂單 {last} 為 Partial,但剩餘數量無法解析:{st.get('remains')}\n\n{info}")
                continue
            if refills_done >= SMM_MAX_REFILLS:
                log(f"  列{r} #{order_no} 已補 {refills_done} 次仍 Partial(剩 {remains})→ 通知人工")
                summary["通知人工"] += 1
                if not dry_run:
                    mark_manual(ws, r,
                        f"[smmengine] 補單 {refills_done} 次仍未完成:{service}(訂單#{order_no})",
                        f"這筆已經補單 {refills_done} 次,最後一張 {last} 仍是 Partial,還差 {remains}。\n"
                        f"已達補單上限,不再自動補:\n\n{info}\n處理完後請把 I 欄改成「完成」。")
                continue
            if remains < SMM_MIN_QTY:
                log(f"  列{r} #{order_no} Partial 剩 {remains} < {SMM_MIN_QTY} → 通知人工")
                summary["通知人工"] += 1
                if not dry_run:
                    mark_manual(ws, r,
                        f"[smmengine] 剩餘 {remains} 個低於最低下單量:{service}(訂單#{order_no})",
                        f"smmengine 訂單 {last} 為 Partial,還差 {remains},低於最低下單量 {SMM_MIN_QTY},"
                        f"無法自動補單:\n\n{info}\n處理完後請把 I 欄改成「完成」。")
                continue
            if not can_order:
                log(f"  列{r} #{order_no} Partial 剩 {remains},本輪已停止補單,下一輪再補")
                summary["略過"] += 1
                continue

            log(f"  列{r} #{order_no} 訂單 {last} Partial 剩 {remains} → 第 {refills_done + 1} 次補單")
            if dry_run:
                summary["補單"] += 1
                continue
            # 送出前確認 live sheet 狀態沒被改過,並先標「補單中」
            live_i, live_j = read_live_ij(ws, r)
            if live_i != SMM_ST_ACTIVE or parse_ids(live_j) != ids:
                log(f"    live sheet 已變動(I={live_i} J={live_j}),跳過")
                summary["略過"] += 1
                continue
            write_i(ws, r, SMM_ST_REFILLING)
            link = normalize_link(link_raw)
            try:
                oid = smm_add(link, remains)
            except SmmSystemic as e:
                log(f"    [smm 整體錯誤] {e} → 退回「{SMM_ST_ACTIVE}」,本輪停止補單")
                write_i(ws, r, SMM_ST_ACTIVE)
                can_order = False
                send_email(f"[smmengine] ⛔ 補單失敗:{e}",
                           f"smmengine 回應:{e}\n\n本輪停止補單,6 小時後的追蹤會再試(不需要改 Sheet)。\n\n"
                           f"卡住的第一筆:\n{info}\n  需補數量:{remains}")
                summary["略過"] += 1
                continue
            except ValueError as e:
                if is_link_busy(e):
                    log(f"    [同連結有進行中訂單] {e} → 退回「{SMM_ST_ACTIVE}」,6 小時後再補")
                    write_i(ws, r, SMM_ST_ACTIVE)
                    summary["等待"] += 1
                    continue
                summary["通知人工"] += 1
                mark_manual(ws, r, f"[smmengine] 補單被拒:{service}(訂單#{order_no})",
                            f"補 {remains} 個時 smmengine 拒絕,回應:{e}\n\n{info}\n處理完後請把 I 欄改成「完成」。")
                continue
            except SmmUnknown as e:
                summary["通知人工"] += 1
                mark_manual(ws, r, f"[smmengine] ⚠️ 補單結果不明,請確認:訂單#{order_no}",
                            f"補 {remains} 個時發生錯誤,無法確定有沒有下成功:{e}\n\n{info}\n"
                            "請到 smmengine 後台確認:\n"
                            "  - 補單有下成功 → 把補單編號用逗號接在 J 欄後面,I 欄改「smm處理中」\n"
                            "  - 沒下成功 → I 欄改「smm處理中」,下次追蹤會重新判斷是否補單")
                continue
            new_j = ",".join(ids + [oid])
            for attempt in range(3):
                try:
                    write_ij(ws, r, SMM_ST_ACTIVE, new_j)
                    log(f"    [✓] 補單 {oid}(× {remains}),J={new_j}")
                    break
                except Exception as e:
                    log(f"    [警告] 寫回 sheet 失敗({attempt + 1}/3):{e}")
            else:
                send_email(f"[smmengine] ⚠️ 已補單但寫回 Sheet 失敗:訂單#{order_no}",
                           f"補單已成功,編號 {oid}(× {remains}),但寫回 Sheet 失敗:\n\n{info}\n"
                           f"請手動把 J 欄改成 {new_j}、I 欄改「{SMM_ST_ACTIVE}」。")
            summary["補單"] += 1
            continue

        log(f"  列{r} #{order_no} 訂單 {last} 未知狀態「{st.get('status')}」,略過")
        summary["略過"] += 1

    log(f"[smm 追蹤] 結果:{summary}")


# ─────────────────────────────────────────────
# 只讀檢查
# ─────────────────────────────────────────────

def check():
    log(f"API key 已設定:{'是' if SMM_API_KEY else '否'}")
    code, j = _post({"action": "balance"}, timeout=30)
    if isinstance(j, dict) and "balance" in j:
        log(f"[balance] HTTP {code}:{j.get('balance')} {j.get('currency', '')}")
    else:
        log(f"[balance] HTTP {code}:{'錯誤 ' + str(j.get('error')) if isinstance(j, dict) else '非 JSON 回應'}")
    code, j = _post({"action": "services"}, timeout=60)
    svc = [s for s in (j or []) if str(s.get("service")) == str(SMM_SERVICE_ID)] if isinstance(j, list) else []
    log(f"[service {SMM_SERVICE_ID}] HTTP {code}:{svc[0] if svc else '找不到'}")
    try:
        ws = get_ws()
        rows = ws.get_all_values()
        cnt = {}
        for idx in range(SMM_START_ROW - 1, len(rows)):
            row = rows[idx]
            if _cell(row, COL_SERVICE) in SMM_SERVICES:
                st = _cell(row, COL_STATUS) or "(空)"
                cnt[st] = cnt.get(st, 0) + 1
        log(f"[sheet] 列{SMM_START_ROW} 起 3 種讚服務的 I 欄狀態:{cnt}")
    except Exception as e:
        log(f"[sheet] 讀取失敗:{e}")


if __name__ == "__main__":
    mode = sys.argv[1] if len(sys.argv) > 1 else "track"
    dry = "--dry-run" in sys.argv
    if mode == "check":
        check()
    elif mode == "track":
        try:
            track_orders(dry_run=dry)
        except Exception as e:
            import traceback
            tb = traceback.format_exc()
            log(f"[💥 CRASH] {e}\n{tb}")
            send_email("[smmengine] 💥 追蹤腳本 Crash", f"{e}\n\n{tb}")
            raise
    else:
        print("用法:python smm_engine.py [track|check] [--dry-run]")
        sys.exit(2)
