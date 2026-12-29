import base64
import calendar as py_calendar
from datetime import date, datetime, time, timezone, timedelta
import io
import json
import sqlite3
import time as py_time
import urllib.parse
import re
import gspread
from google.oauth2.service_account import Credentials
import pandas as pd
import streamlit as st
from streamlit_calendar import calendar

# 具備防呆保護的 Google 日曆 API 套件匯入
try:
    from googleapiclient.discovery import build
    HAS_CALENDAR_LIB = True
except ModuleNotFoundError:
    build = None
    HAS_CALENDAR_LIB = False

# 系統預設固定名單與參數
DEFAULT_EMPLOYEES = ["伊臻", "美釵", "涵玟", "勝順"]
DEVICES = ["平板-1", "平板-2", "平板-3", "投影機"]
DEFAULT_SUPPLIES = [
    "酒精", "漂白水", "衛生紙", "擦手紙", "洗手乳",
    "垃圾袋(小)", "垃圾袋(中)", "垃圾袋(大)", "廁所清潔劑", "洗碗精"
]

# 外部雲端「116年年度工作計畫行事」預設網址與分頁
DEFAULT_ANNUAL_PLAN_URL = "https://docs.google.com/spreadsheets/d/1LBhhFWl7XvQ5aozkOjaKmjnRW-fHm8hZbLvEK9lPj_U/edit?gid=1158028322#gid=1158028322"
ANNUAL_PLAN_SHEET_NAME = "116年月曆行事曆"
NEW_EVENT_LOG_SHEET_NAME = "新增行事登錄"
ANNUAL_PLAN_COLS = ["活動日期", "組別", "業務類別", "工作項目", "主責人員", "協助人員", "月曆顯示摘要", "活動時間", "來源分頁", "來源列號"]

# 雲端 Excel 與 Google 日曆對應追蹤表欄位（防止重複建立、支援修改與刪除同步）
ANNUAL_SYNC_MAP_COLS = ["plan_key", "event_date", "event_time", "group_name", "category", "title", "pic", "assist", "google_event_id"]

LOCAL_DB = "backup_storage.db"
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/calendar"
]

# 台灣標準時區 (UTC+8)
TAIWAN_TZ = timezone(timedelta(hours=8))

def get_tw_today() -> date:
    return datetime.now(TAIWAN_TZ).date()

def get_tw_now_str() -> str:
    return datetime.now(TAIWAN_TZ).strftime("%Y-%m-%d %H:%M:%S")

# 資料表欄位標準定義
EMPLOYEE_COLS = ["id", "name", "created_at"]
WORK_EVENT_COLS = ["id", "start_date", "end_date", "start_time", "end_time", "title", "person_in_charge", "description", "google_event_id"]
SCHEDULE_COLS = ["id", "employee_name", "leave_type", "start_datetime", "end_datetime", "start_date", "end_date", "note", "google_event_id"]
SWAP_COLS = ["id", "swap_date", "employee_name", "assigned_shift", "reason", "google_event_id"]

# 初始化本地備援資料庫
def init_local_fallback():
    conn = sqlite3.connect(LOCAL_DB)
    c = conn.cursor()
    c.execute("CREATE TABLE IF NOT EXISTS fallback_store (sheet_name TEXT PRIMARY KEY, json_data TEXT)")
    conn.commit()
    conn.close()

init_local_fallback()

def save_local_fallback(sheet_name: str, df: pd.DataFrame):
    try:
        conn = sqlite3.connect(LOCAL_DB)
        c = conn.cursor()
        c.execute("REPLACE INTO fallback_store (sheet_name, json_data) VALUES (?, ?)",
                  (sheet_name, df.to_json(orient="records", force_ascii=False)))
        conn.commit()
        conn.close()
    except Exception:
        pass

def load_local_fallback(sheet_name: str, default_cols: list) -> pd.DataFrame:
    try:
        conn = sqlite3.connect(LOCAL_DB)
        c = conn.cursor()
        row = c.execute("SELECT json_data FROM fallback_store WHERE sheet_name = ?", (sheet_name,)).fetchone()
        conn.close()
        if row and row[0]:
            df = pd.read_json(io.StringIO(row[0])).fillna("").astype(str)
            for col in default_cols:
                if col not in df.columns:
                    df[col] = ""
            return df
    except Exception:
        pass
    return pd.DataFrame(columns=default_cols)

def get_service_account_dict():
    service_account_info = None
    if "gcp_base64" in st.secrets:
        raw = str(st.secrets["gcp_base64"]).strip().strip('"').strip("'")
        if len(raw) > 20:
            service_account_info = json.loads(base64.b64decode(raw).decode("utf-8"))
    elif "gcp_service_account" in st.secrets:
        service_account_info = dict(st.secrets["gcp_service_account"])
        if "private_key" in service_account_info:
            service_account_info["private_key"] = str(service_account_info["private_key"]).strip().strip("'").strip('"').replace("\\n", "\n")
    elif "gcp_json" in st.secrets:
        raw_str = str(st.secrets["gcp_json"]).strip().strip("'''").strip('"""')
        if len(raw_str) > 20:
            service_account_info = json.loads(raw_str)
    return service_account_info

def get_credentials():
    info = get_service_account_dict()
    if not info:
        return None
    return Credentials.from_service_account_info(info, scopes=SCOPES)

@st.cache_resource
def get_gspread_authorized_client():
    creds = get_credentials()
    if not creds:
        return None
    try:
        return gspread.authorize(creds)
    except Exception:
        return None

@st.cache_resource
def get_gspread_client():
    try:
        client = get_gspread_authorized_client()
        if not client or "spreadsheet_url" not in st.secrets:
            return None
        sheet = client.open_by_url(str(st.secrets["spreadsheet_url"]).strip().strip('"').strip("'"))
        return sheet
    except Exception:
        return None

def parse_and_normalize_date(d_input) -> str:
    """相容 YYYY-MM-DD、YYYY/M/D、ISO 時間戳與民國年格式，統一輸出 YYYY-MM-DD"""
    if d_input is None:
        return ""
    s = str(d_input).strip()
    if not s or s.lower() in ["nan", "none", "nat", "-"]:
        return ""
    s = s.split("T")[0].split(" ")[0].replace("/", "-")
    parts = s.split("-")
    if len(parts) == 3 and parts[0].isdigit() and parts[1].isdigit() and parts[2].isdigit():
        y, m, d = int(parts[0]), int(parts[1]), int(parts[2])
        if y < 1911:
            y += 1911
        try:
            return date(y, m, d).strftime("%Y-%m-%d")
        except Exception:
            return ""
    return ""

def parse_and_normalize_time(t_input, default="09:00"):
    """相容並解析各種時間輸入格式"""
    if t_input is None:
        return default
    t_str = str(t_input).strip()
    if not t_str or t_str.lower() in ["nan", "none", ""]:
        return default

    match = re.search(r"(\d{1,2})[:：](\d{1,2})", t_str)
    if match:
        h = int(match.group(1))
        m = int(match.group(2))
        if ("下午" in t_str or "pm" in t_str.lower()) and h < 12:
            h += 12
        elif ("上午" in t_str or "am" in t_str.lower()) and h == 12:
            h = 0
        if 0 <= h <= 23 and 0 <= m <= 59:
            return f"{h:02d}:{m:02d}"

    match_zh = re.search(r"(\d{1,2})\s*點\s*(\d{1,2})?", t_str)
    if match_zh:
        h = int(match_zh.group(1))
        m = int(match_zh.group(2)) if match_zh.group(2) else 0
        if ("下午" in t_str or "pm" in t_str.lower()) and h < 12:
            h += 12
        if 0 <= h <= 23 and 0 <= m <= 59:
            return f"{h:02d}:{m:02d}"

    return default

def parse_time_range(t_range_str: str) -> tuple[str, str, bool]:
    """
    解析時間區間字串（如 '09:00-11:00' 或 '14:00~16:30'）。
    回傳: (開始時間HH:MM, 結束時間HH:MM, 是否為有效時段)
    """
    s = str(t_range_str or "").strip()
    if not s or s in ["-", "無", "全天", "nan", "None"]:
        return "09:00", "10:00", False
    parts = re.split(r"[-~至到—]+", s)
    if len(parts) >= 2:
        s_t = parse_and_normalize_time(parts[0], default="")
        e_t = parse_and_normalize_time(parts[1], default="")
        if s_t and e_t:
            return s_t, e_t, True
    elif len(parts) == 1:
        s_t = parse_and_normalize_time(parts[0], default="")
        if s_t:
            h, m = map(int, s_t.split(":"))
            e_h = min(h + 1, 23)
            return s_t, f"{e_h:02d}:{m:02d}", True
    return "09:00", "10:00", False

def get_worksheet(sheet_name: str, default_cols: list):
    sh = get_gspread_client()
    if not sh:
        return None
    try:
        return sh.worksheet(sheet_name)
    except Exception:
        try:
            ws = sh.add_worksheet(title=sheet_name, rows=100, cols=20)
            ws.append_row(default_cols)
            return ws
        except Exception:
            return None

@st.cache_data(ttl=30, show_spinner=False)
def load_data(sheet_name: str, default_cols: list) -> pd.DataFrame:
    ws = get_worksheet(sheet_name, default_cols)
    if ws:
        try:
            records = ws.get_all_records()
            if records:
                df = pd.DataFrame(records)
                for col in default_cols:
                    if col not in df.columns:
                        df[col] = ""
                df = df.fillna("").astype(str)
                save_local_fallback(sheet_name, df)
                return df
            else:
                df = pd.DataFrame(columns=default_cols)
                save_local_fallback(sheet_name, df)
                return df
        except Exception:
            pass
    return load_local_fallback(sheet_name, default_cols)

@st.cache_data(ttl=60, show_spinner=False)
def load_external_annual_plan() -> tuple[pd.DataFrame, str]:
    """
    連動讀取外部「116年年度工作計畫行事」試算表的『116年月曆行事曆』分頁 Q8:X 區域後台資料庫，
    並比對『新增行事登錄』分頁 (C10:O50) 標記可拖曳改期與彈窗編輯的來源列號。
    """
    plan_url = str(st.secrets.get("annual_plan_url", DEFAULT_ANNUAL_PLAN_URL)).strip().strip('"').strip("'")
    client = get_gspread_authorized_client()
    if client and plan_url:
        try:
            ext_sh = client.open_by_url(plan_url)
            try:
                ws = ext_sh.worksheet(ANNUAL_PLAN_SHEET_NAME)
            except Exception:
                ws = ext_sh.get_worksheet_by_id(1158028322)

            new_log_lookup = {}
            try:
                ws_new = ext_sh.worksheet(NEW_EVENT_LOG_SHEET_NAME)
                new_rows = ws_new.get("C10:O50")
                for offset, nr in enumerate(new_rows):
                    row_num = 10 + offset
                    n_title = str(nr[2]).strip() if len(nr) > 2 else ""
                    n_pic = str(nr[4]).strip() if len(nr) > 4 else ""
                    n_date_raw = str(nr[8]).strip() if len(nr) > 8 else ""
                    n_date = parse_and_normalize_date(n_date_raw)
                    if n_date and n_title:
                        new_log_lookup[(n_date, n_title, n_pic)] = str(row_num)
                        if (n_date, n_title) not in new_log_lookup:
                            new_log_lookup[(n_date, n_title)] = str(row_num)
            except Exception:
                pass

            raw_rows = ws.get("Q8:X500")
            if raw_rows and len(raw_rows) >= 2:
                headers = [str(h).strip() for h in raw_rows[0]]
                data_rows = []
                for r in raw_rows[1:]:
                    padded = [str(r[i]).strip() if i < len(r) else "" for i in range(len(headers))]
                    row_dict = dict(zip(headers, padded))
                    norm_date = parse_and_normalize_date(row_dict.get("活動日期", ""))
                    title = str(row_dict.get("工作項目", "")).strip()
                    pic = str(row_dict.get("主責人員", "")).strip()
                    if norm_date and title:
                        row_dict["活動日期"] = norm_date
                        matched_row = new_log_lookup.get((norm_date, title, pic)) or new_log_lookup.get((norm_date, title), "")
                        if matched_row:
                            row_dict["來源分頁"] = NEW_EVENT_LOG_SHEET_NAME
                            row_dict["來源列號"] = matched_row
                        else:
                            row_dict["來源分頁"] = "年度工作計畫日程表"
                            row_dict["來源列號"] = ""
                        data_rows.append(row_dict)

                df_plan = pd.DataFrame(data_rows)
                for col in ANNUAL_PLAN_COLS:
                    if col not in df_plan.columns:
                        df_plan[col] = ""
                df_plan = df_plan[ANNUAL_PLAN_COLS].fillna("").astype(str)
                save_local_fallback("external_annual_plan", df_plan)
                return df_plan, "雲端即時連動中"
        except Exception as e:
            cached = load_local_fallback("external_annual_plan", ANNUAL_PLAN_COLS)
            return cached, f"使用本地快取 ({e})"

    cached = load_local_fallback("external_annual_plan", ANNUAL_PLAN_COLS)
    return cached, "本地快取模式"

def save_data(sheet_name: str, df: pd.DataFrame):
    save_local_fallback(sheet_name, df)
    st.cache_data.clear()
    ws = get_worksheet(sheet_name, df.columns.tolist())
    if ws:
        try:
            ws.clear()
            header = df.columns.tolist()
            values = df.fillna("").astype(str).values.tolist()
            ws.update(range_name="A1", values=[header] + values)
        except Exception as e:
            st.error(f"雲端試算表同步暫時延遲，本地已安全備份：{e}")

# 動態人員載入
def get_current_employees():
    df_emp = load_data("employees", EMPLOYEE_COLS)
    if df_emp.empty or len(df_emp) == 0:
        now_time = get_tw_now_str()
        init_rows = [{"id": str(i + 1), "name": name, "created_at": now_time} for i, name in enumerate(DEFAULT_EMPLOYEES)]
        df_emp = pd.DataFrame(init_rows)
        save_data("employees", df_emp)
        return DEFAULT_EMPLOYEES

    names = [str(x).strip() for x in df_emp["name"].tolist() if str(x).strip()]
    return names if names else DEFAULT_EMPLOYEES

CURRENT_EMPLOYEES = get_current_employees()
EVENT_RESPONSIBLES = ["全體"] + CURRENT_EMPLOYEES

# ==================== Google 日曆雙向同步引擎 ====================
def parse_gcal_event_datetime(gcal_obj: dict) -> tuple[str, str, bool]:
    if not gcal_obj:
        return "", "09:00", False
    if "dateTime" in gcal_obj and gcal_obj["dateTime"]:
        dt_raw = str(gcal_obj["dateTime"]).strip()
        try:
            dt_parsed = datetime.fromisoformat(dt_raw.replace("Z", "+00:00"))
            dt_tw = dt_parsed.astimezone(TAIWAN_TZ)
            return dt_tw.strftime("%Y-%m-%d"), dt_tw.strftime("%H:%M"), False
        except Exception:
            d_part = parse_and_normalize_date(dt_raw)
            t_part = dt_raw.split("T")[1][:5] if "T" in dt_raw else "09:00"
            return d_part, parse_and_normalize_time(t_part, "09:00"), False
    elif "date" in gcal_obj and gcal_obj["date"]:
        d_part = parse_and_normalize_date(gcal_obj["date"])
        return d_part, "00:00", True
    return "", "09:00", False

def extract_pic_and_title_from_gcal_summary(summary: str) -> tuple[str, str]:
    clean_s = re.sub(r"^(?:💼|📗|🏖️|🔄)\s*", "", str(summary or "").strip()).strip()
    m = re.match(r"^[\[【]([^\]】]+)[\]】]\s*(.+)$", clean_s)
    if m:
        tag = m.group(1).strip()
        rest_title = m.group(2).strip()
        if tag in EVENT_RESPONSIBLES:
            return tag, rest_title
        for emp in CURRENT_EMPLOYEES:
            if emp in tag:
                return emp, rest_title
        return "全體", clean_s

    for emp in CURRENT_EMPLOYEES:
        if emp in clean_s:
            return emp, clean_s
    return "全體", clean_s

def sync_event_to_google_calendar(summary, description, s_date, e_date, s_time, e_time, existing_cal_id=""):
    if not HAS_CALENDAR_LIB:
        return False, "", "缺少日曆套件"

    try:
        calendar_id = st.secrets.get("calendar_id", "").strip().strip('"').strip("'")
        if not calendar_id:
            return False, "", "未設定 calendar_id"

        creds = get_credentials()
        if not creds:
            return False, "", "無法取得憑證"

        service = build("calendar", "v3", credentials=creds)

        s_time_norm = parse_and_normalize_time(s_time, "09:00")
        e_time_norm = parse_and_normalize_time(e_time, "10:00")

        start_rfc = f"{s_date}T{s_time_norm}:00+08:00"
        end_rfc = f"{e_date}T{e_time_norm}:00+08:00"

        event_body = {
            "summary": summary,
            "description": description,
            "start": {"dateTime": start_rfc, "timeZone": "Asia/Taipei"},
            "end": {"dateTime": end_rfc, "timeZone": "Asia/Taipei"},
            "reminders": {
                "useDefault": False,
                "overrides": [
                    {"method": "popup", "minutes": 15},
                    {"method": "popup", "minutes": 720}
                ],
            },
        }

        cal_event_id = str(existing_cal_id).strip()

        if cal_event_id:
            try:
                updated_event = service.events().update(
                    calendarId=calendar_id,
                    eventId=cal_event_id,
                    body=event_body
                ).execute()
                return True, updated_event.get("id", cal_event_id), "日曆活動已更新"
            except Exception:
                pass

        created_event = service.events().insert(calendarId=calendar_id, body=event_body).execute()
        return True, created_event.get("id", ""), "日曆活動已建立"
    except Exception as e:
        return False, "", f"日曆同步失敗：{e}"

def delete_google_calendar_event(cal_event_id):
    if not HAS_CALENDAR_LIB or not str(cal_event_id).strip():
        return False, "無日曆事件 ID 或缺少套件"

    try:
        calendar_id = st.secrets.get("calendar_id", "").strip().strip('"').strip("'")
        if not calendar_id:
            return False, "未設定 calendar_id"

        creds = get_credentials()
        if not creds:
            return False, "無法取得憑證"

        service = build("calendar", "v3", credentials=creds)
        service.events().delete(calendarId=calendar_id, eventId=str(cal_event_id).strip()).execute()
        return True, "手機 Google 日曆行程已同步移除！"
    except Exception as e:
        if "404" in str(e) or "410" in str(e):
            return True, "日曆活動原已不存在，已同步清除。"
        return False, f"日曆刪除失敗：{e}"

def sync_annual_plan_to_google_calendar(target_month_filter: str = "ALL", max_writes: int = 80) -> tuple[int, int, int, str]:
    """
    將雲端《116年年度工作計畫行事》增量同步至 Google 日曆，並透過 annual_plan_sync_map 記錄 google_event_id：
      - 新增的 Excel 行程 -> 建立 Google 日曆活動並寫入對照表
      - Excel 中日期、時間或人員變更的行程 -> 直接更新原 Google 日曆活動（不重複建立）
      - Excel 中已刪除的行程 -> 自動從 Google 日曆移除
    回傳: (新建數, 更新數, 刪除數, 狀態訊息)
    """
    if not HAS_CALENDAR_LIB:
        return 0, 0, 0, "缺少日曆套件"

    calendar_id = st.secrets.get("calendar_id", "").strip().strip('"').strip("'")
    if not calendar_id:
        return 0, 0, 0, "未在 Secrets 中設定 calendar_id"

    df_ann, _ = load_external_annual_plan()
    if df_ann.empty:
        return 0, 0, 0, "未讀取到雲端年度工作計畫資料"

    df_map = load_data("annual_plan_sync_map", ANNUAL_SYNC_MAP_COLS)
    existing_map = {}
    for _, mr in df_map.iterrows():
        pk = str(mr.get("plan_key", "")).strip()
        if pk:
            existing_map[pk] = dict(mr)

    # 依工作項目建立序號（處理同名稱項目在一年出現多次的情況）
    df_ann_sorted = df_ann.sort_values(by=["工作項目", "活動日期"]).reset_index(drop=True)
    occurrence_counter = {}
    current_records = {}

    for _, r in df_ann_sorted.iterrows():
        p_date = str(r.get("活動日期", "")).strip()
        p_group = str(r.get("組別", "")).strip()
        p_cat = str(r.get("業務類別", "")).strip()
        p_title = str(r.get("工作項目", "")).strip()
        p_pic = str(r.get("主責人員", "")).strip()
        p_assist = str(r.get("協助人員", "-")).strip()
        p_time = str(r.get("活動時間", "")).strip()
        if not p_date or not p_title:
            continue

        base_id = f"{p_group}|{p_title}"
        occurrence_counter[base_id] = occurrence_counter.get(base_id, 0) + 1
        plan_key = f"{base_id}#{occurrence_counter[base_id]}"

        current_records[plan_key] = {
            "plan_key": plan_key,
            "event_date": p_date,
            "event_time": p_time,
            "group_name": p_group,
            "category": p_cat,
            "title": p_title,
            "pic": p_pic,
            "assist": p_assist,
        }

    created_cnt = 0
    updated_cnt = 0
    deleted_cnt = 0
    api_calls = 0
    dirty = False

    # 1. 新增或更新
    for plan_key, rec in current_records.items():
        if target_month_filter != "ALL" and rec["event_date"][5:7] != target_month_filter:
            continue

        old_rec = existing_map.get(plan_key)
        need_sync = False
        cal_id = ""

        if not old_rec or not str(old_rec.get("google_event_id", "")).strip():
            need_sync = True
        else:
            cal_id = str(old_rec.get("google_event_id", "")).strip()
            if (
                old_rec.get("event_date") != rec["event_date"]
                or old_rec.get("event_time") != rec["event_time"]
                or old_rec.get("pic") != rec["pic"]
                or old_rec.get("assist") != rec["assist"]
            ):
                need_sync = True

        if need_sync:
            if api_calls >= max_writes:
                break
            s_t, e_t, _ = parse_time_range(rec["event_time"])
            summ = f"📗 【{rec['group_name']}】{rec['title']} ({rec['pic']})"
            desc = (
                f"來源：116年年度工作計畫行事\n"
                f"組別：{rec['group_name']}\n"
                f"業務類別：{rec['category']}\n"
                f"主責人員：{rec['pic']}\n"
                f"協助人員：{rec['assist']}"
            )
            ok, new_cal_id, _ = sync_event_to_google_calendar(
                summ, desc, rec["event_date"], rec["event_date"], s_t, e_t, existing_cal_id=cal_id
            )
            api_calls += 1
            py_time.sleep(0.08)
            if ok and new_cal_id:
                rec["google_event_id"] = new_cal_id
                existing_map[plan_key] = rec
                dirty = True
                if cal_id:
                    updated_cnt += 1
                else:
                    created_cnt += 1

    # 2. 若為全年度比對，清理已從 Excel 刪除的項目
    if target_month_filter == "ALL":
        removed_keys = [k for k in list(existing_map.keys()) if k not in current_records]
        for rk in removed_keys:
            if api_calls >= max_writes:
                break
            old_cal_id = str(existing_map[rk].get("google_event_id", "")).strip()
            if old_cal_id:
                delete_google_calendar_event(old_cal_id)
                api_calls += 1
                py_time.sleep(0.08)
            del existing_map[rk]
            deleted_cnt += 1
            dirty = True

    if dirty:
        new_df_map = pd.DataFrame(list(existing_map.values()))
        for col in ANNUAL_SYNC_MAP_COLS:
            if col not in new_df_map.columns:
                new_df_map[col] = ""
        new_df_map = new_df_map[ANNUAL_SYNC_MAP_COLS].fillna("").astype(str)
        save_data("annual_plan_sync_map", new_df_map)

    remaining = sum(
        1 for pk, rec in current_records.items()
        if (target_month_filter == "ALL" or rec["event_date"][5:7] == target_month_filter)
        and (pk not in existing_map or not str(existing_map[pk].get("google_event_id", "")).strip())
    )
    msg = f"年度計畫同步完成（新增 {created_cnt} 筆、更新 {updated_cnt} 筆、移除 {deleted_cnt} 筆"
    if remaining > 0:
        msg += f"，尚有 {remaining} 筆待下一次同步"
    msg += "）"
    return created_cnt, updated_cnt, deleted_cnt, msg

def pull_from_google_calendar() -> tuple[bool, str]:
    if not HAS_CALENDAR_LIB:
        return False, "缺少 Google 日曆 API 套件。"

    calendar_id = st.secrets.get("calendar_id", "").strip().strip('"').strip("'")
    if not calendar_id:
        return False, "尚未在 Secrets 設定 calendar_id。"

    creds = get_credentials()
    if not creds:
        return False, "無法取得服務帳號憑證。"

    try:
        service = build("calendar", "v3", credentials=creds)
        today_tw = get_tw_today()
        time_min = (datetime.combine(today_tw - timedelta(days=60), time(0, 0), tzinfo=TAIWAN_TZ)).isoformat()
        time_max = (datetime.combine(today_tw + timedelta(days=450), time(23, 59), tzinfo=TAIWAN_TZ)).isoformat()

        gcal_items = []
        page_token = None
        while True:
            resp = service.events().list(
                calendarId=calendar_id,
                timeMin=time_min,
                timeMax=time_max,
                singleEvents=True,
                showDeleted=True,
                maxResults=250,
                pageToken=page_token
            ).execute()
            gcal_items.extend(resp.get("items", []))
            page_token = resp.get("nextPageToken")
            if not page_token:
                break

        df_w = load_data("work_events", WORK_EVENT_COLS)
        df_sch = load_data("schedules", SCHEDULE_COLS)
        df_swaps = load_data("shift_swaps", SWAP_COLS)
        df_ann_map = load_data("annual_plan_sync_map", ANNUAL_SYNC_MAP_COLS)

        w_id_map = {str(r["google_event_id"]).strip(): idx for idx, r in df_w.iterrows() if str(r.get("google_event_id", "")).strip()}
        sch_id_map = {str(r["google_event_id"]).strip(): idx for idx, r in df_sch.iterrows() if str(r.get("google_event_id", "")).strip()}
        swap_id_map = {str(r["google_event_id"]).strip(): idx for idx, r in df_swaps.iterrows() if str(r.get("google_event_id", "")).strip()}
        ann_gcal_ids = {str(r["google_event_id"]).strip() for _, r in df_ann_map.iterrows() if str(r.get("google_event_id", "")).strip()}

        df_ann, _ = load_external_annual_plan()
        annual_signatures = set()
        if not df_ann.empty:
            for _, ar in df_ann.iterrows():
                annual_signatures.add((str(ar.get("活動日期", "")).strip(), str(ar.get("工作項目", "")).strip()))

        added_cnt = 0
        updated_cnt = 0
        deleted_cnt = 0
        w_dirty = False
        sch_dirty = False
        swap_dirty = False

        w_del_indices = []
        sch_del_indices = []
        swap_del_indices = []

        for ev in gcal_items:
            ev_id = str(ev.get("id", "")).strip()
            if not ev_id:
                continue
            status = str(ev.get("status", "confirmed")).strip()
            summary = str(ev.get("summary", "")).strip()
            description = str(ev.get("description", "")).strip()

            # 若為年度計畫已追蹤的 google_event_id，跳過避免重複抓回系統行事表
            if ev_id in ann_gcal_ids:
                continue

            if status == "cancelled":
                if ev_id in w_id_map:
                    w_del_indices.append(w_id_map[ev_id])
                    w_dirty = True
                    deleted_cnt += 1
                elif ev_id in sch_id_map:
                    sch_del_indices.append(sch_id_map[ev_id])
                    sch_dirty = True
                    deleted_cnt += 1
                elif ev_id in swap_id_map:
                    swap_del_indices.append(swap_id_map[ev_id])
                    swap_dirty = True
                    deleted_cnt += 1
                continue

            s_date, s_time, is_all_day = parse_gcal_event_datetime(ev.get("start", {}))
            e_date, e_time, _ = parse_gcal_event_datetime(ev.get("end", {}))
            if not s_date:
                continue
            if not e_date:
                e_date = s_date

            if is_all_day:
                try:
                    e_dt_obj = datetime.strptime(e_date, "%Y-%m-%d").date() - timedelta(days=1)
                    if e_dt_obj < datetime.strptime(s_date, "%Y-%m-%d").date():
                        e_dt_obj = datetime.strptime(s_date, "%Y-%m-%d").date()
                    e_date = e_dt_obj.strftime("%Y-%m-%d")
                except Exception:
                    e_date = s_date
                s_time = "08:00"
                e_time = "17:00"

            if ev_id in w_id_map:
                idx = w_id_map[ev_id]
                pic, new_title = extract_pic_and_title_from_gcal_summary(summary)
                if not new_title:
                    new_title = str(df_w.at[idx, "title"])

                old_vals = (
                    str(df_w.at[idx, "start_date"]).strip(),
                    str(df_w.at[idx, "end_date"]).strip(),
                    str(df_w.at[idx, "start_time"]).strip(),
                    str(df_w.at[idx, "end_time"]).strip(),
                    str(df_w.at[idx, "title"]).strip(),
                )
                new_vals = (s_date, e_date, s_time, e_time, new_title)
                if old_vals != new_vals:
                    df_w.at[idx, "start_date"] = s_date
                    df_w.at[idx, "end_date"] = e_date
                    df_w.at[idx, "start_time"] = s_time
                    df_w.at[idx, "end_time"] = e_time
                    df_w.at[idx, "title"] = new_title
                    df_w.at[idx, "person_in_charge"] = pic
                    w_dirty = True
                    updated_cnt += 1
                continue

            if ev_id in sch_id_map:
                idx = sch_id_map[ev_id]
                new_sdt = f"{s_date} {s_time}"
                new_edt = f"{e_date} {e_time}"
                old_vals = (
                    str(df_sch.at[idx, "start_date"]).strip(),
                    str(df_sch.at[idx, "end_date"]).strip(),
                    str(df_sch.at[idx, "start_datetime"]).strip(),
                    str(df_sch.at[idx, "end_datetime"]).strip(),
                )
                new_vals = (s_date, e_date, new_sdt, new_edt)
                if old_vals != new_vals:
                    df_sch.at[idx, "start_date"] = s_date
                    df_sch.at[idx, "end_date"] = e_date
                    df_sch.at[idx, "start_datetime"] = new_sdt
                    df_sch.at[idx, "end_datetime"] = new_edt
                    sch_dirty = True
                    updated_cnt += 1
                continue

            if ev_id in swap_id_map:
                idx = swap_id_map[ev_id]
                old_sd = str(df_swaps.at[idx, "swap_date"]).strip()
                if old_sd != s_date:
                    df_swaps.at[idx, "swap_date"] = s_date
                    swap_dirty = True
                    updated_cnt += 1
                continue

            if not summary:
                continue

            if summary.startswith("📗"):
                m_ann = re.match(r"^📗\s*【[^】]+】\s*(.+?)\s*\([^)]+\)$", summary)
                ann_t = m_ann.group(1).strip() if m_ann else summary
                if (s_date, ann_t) in annual_signatures:
                    continue

            pic, clean_title = extract_pic_and_title_from_gcal_summary(summary)
            clean_desc = description
            if clean_desc.startswith("負責人：") and "\n內容說明：" in clean_desc:
                clean_desc = clean_desc.split("\n內容說明：", 1)[1].strip()

            valid_ids = pd.to_numeric(df_w["id"], errors="coerce").dropna()
            new_id = int(valid_ids.max() + 1) if not valid_ids.empty else 1
            new_row = pd.DataFrame([{
                "id": str(new_id),
                "start_date": s_date,
                "end_date": e_date,
                "start_time": s_time,
                "end_time": e_time,
                "title": clean_title,
                "person_in_charge": pic,
                "description": clean_desc if clean_desc else "(由手機 Google 日曆同步匯入)",
                "google_event_id": ev_id
            }])
            df_w = pd.concat([df_w, new_row], ignore_index=True)
            w_id_map[ev_id] = df_w.index[-1]
            w_dirty = True
            added_cnt += 1

        if w_del_indices:
            df_w = df_w.drop(index=w_del_indices).reset_index(drop=True)
        if sch_del_indices:
            df_sch = df_sch.drop(index=sch_del_indices).reset_index(drop=True)
        if swap_del_indices:
            df_swaps = df_swaps.drop(index=swap_del_indices).reset_index(drop=True)

        if w_dirty:
            save_data("work_events", df_w)
        if sch_dirty:
            save_data("schedules", df_sch)
        if swap_dirty:
            save_data("shift_swaps", df_swaps)

        if added_cnt == 0 and updated_cnt == 0 and deleted_cnt == 0:
            return True, "手機日曆比對無新異動"
        return True, f"手機日曆拉取：新增 {added_cnt} 筆、更新 {updated_cnt} 筆、移除 {deleted_cnt} 筆"

    except Exception as e:
        return False, f"Google 日曆反向讀取失敗：{e}"

def batch_sync_all_to_google_calendar():
    calendar_id = st.secrets.get("calendar_id", "").strip().strip('"').strip("'")
    if not calendar_id:
        return 0, 0, "未在 Secrets 中設定 calendar_id"

    success_cnt = 0
    fail_cnt = 0

    df_w = load_data("work_events", WORK_EVENT_COLS)
    for idx, r in df_w.iterrows():
        title = str(r.get("title", "")).strip()
        if not title:
            continue
        s_d = str(r.get("start_date", "")).strip()
        e_d = str(r.get("end_date", "")).strip() if str(r.get("end_date", "")).strip() else s_d
        s_t = parse_and_normalize_time(r.get("start_time", "09:00"))
        e_t = parse_and_normalize_time(r.get("end_time", "10:00"))
        desc = f"負責人：{r.get('person_in_charge', '全體')}\n內容說明：{r.get('description', '')}"
        ok, new_id, _ = sync_event_to_google_calendar(f"💼 [{r.get('person_in_charge', '全體')}] {title}", desc, s_d, e_d, s_t, e_t, r.get("google_event_id", ""))
        if ok:
            df_w.at[idx, "google_event_id"] = new_id
            success_cnt += 1
        else:
            fail_cnt += 1
    save_data("work_events", df_w)

    df_sch = load_data("schedules", SCHEDULE_COLS)
    for idx, r in df_sch.iterrows():
        emp = str(r.get("employee_name", "")).strip()
        if not emp:
            continue
        s_d = str(r.get("start_date", "")).strip()
        e_d = str(r.get("end_date", "")).strip() if str(r.get("end_date", "")).strip() else s_d
        desc = f"請假同仁：{emp}\n假別：{r.get('leave_type', '')}\n原因備註：{r.get('note', '')}"
        ok, new_id, _ = sync_event_to_google_calendar(f"🏖️ [排休-{r.get('leave_type', '')}] {emp}", desc, s_d, e_d, "08:00", "17:00", r.get("google_event_id", ""))
        if ok:
            df_sch.at[idx, "google_event_id"] = new_id
            success_cnt += 1
        else:
            fail_cnt += 1
    save_data("schedules", df_sch)

    df_swaps = load_data("shift_swaps", SWAP_COLS)
    for idx, r in df_swaps.iterrows():
        emp = str(r.get("employee_name", "")).strip()
        if not emp:
            continue
        s_d = str(r.get("swap_date", "")).strip()
        shift = str(r.get("assigned_shift", ""))
        s_t = "08:00" if "A" in shift else "08:30"
        e_t = "16:30" if "A" in shift else "17:00"
        desc = f"調班同仁：{emp}\n調整班別：{shift}\n事由：{r.get('reason', '')}"
        ok, new_id, _ = sync_event_to_google_calendar(f"🔄 [調班] {emp} -> {shift}", desc, s_d, s_d, s_t, e_t, r.get("google_event_id", ""))
        if ok:
            df_swaps.at[idx, "google_event_id"] = new_id
            success_cnt += 1
        else:
            fail_cnt += 1
    save_data("shift_swaps", df_swaps)

    # 同步將雲端 Excel 年度工作計畫（增量比對）推送至 Google 日曆
    ann_c, ann_u, ann_d, ann_msg = sync_annual_plan_to_google_calendar(target_month_filter="ALL", max_writes=80)
    success_cnt += (ann_c + ann_u)

    return success_cnt, fail_cnt, f"系統行事與{ann_msg}"

# 處理月曆拖曳改期事件
def handle_calendar_event_drop(dropped_event: dict) -> tuple[bool, str]:
    ev_id = str(dropped_event.get("id", "")).strip()
    new_start_raw = str(dropped_event.get("start", "")).strip()
    new_start_date_str = parse_and_normalize_date(new_start_raw)

    if not ev_id or not new_start_date_str:
        return False, "無法解析拖曳後的日期或事件編號。"

    new_s_dt = datetime.strptime(new_start_date_str, "%Y-%m-%d").date()

    # 1. 系統工作行事 (work_<id>)
    if ev_id.startswith("work_"):
        record_id = ev_id.replace("work_", "", 1)
        df_w = load_data("work_events", WORK_EVENT_COLS)
        mask = df_w["id"].astype(str) == record_id
        if not mask.any():
            return False, "找不到對應的工作行事紀錄。"

        row = df_w[mask].iloc[0]
        old_sd_str = parse_and_normalize_date(row.get("start_date", "")) or new_start_date_str
        old_ed_str = parse_and_normalize_date(row.get("end_date", "")) or old_sd_str
        try:
            span_days = max(0, (datetime.strptime(old_ed_str, "%Y-%m-%d").date() - datetime.strptime(old_sd_str, "%Y-%m-%d").date()).days)
        except Exception:
            span_days = 0

        new_e_dt = new_s_dt + timedelta(days=span_days)
        new_ed_str = new_e_dt.strftime("%Y-%m-%d")

        s_t_norm = parse_and_normalize_time(row.get("start_time"), "09:00")
        e_t_norm = parse_and_normalize_time(row.get("end_time"), "10:00")
        if "T" in new_start_raw:
            t_part = new_start_raw.split("T")[1][:5]
            parsed_t = parse_and_normalize_time(t_part, "")
            if parsed_t:
                try:
                    old_dur = datetime.strptime(e_t_norm, "%H:%M") - datetime.strptime(s_t_norm, "%H:%M")
                    if old_dur.total_seconds() <= 0:
                        old_dur = timedelta(hours=1)
                    new_s_t_obj = datetime.strptime(parsed_t, "%H:%M")
                    new_e_t_obj = new_s_t_obj + old_dur
                    s_t_norm = new_s_t_obj.strftime("%H:%M")
                    e_t_norm = new_e_t_obj.strftime("%H:%M")
                except Exception:
                    pass

        title = str(row.get("title", "")).strip()
        pic = str(row.get("person_in_charge", "全體")).strip()
        desc_text = str(row.get("description", "")).strip()
        existing_cal_id = str(row.get("google_event_id", "")).strip()

        summary = f"💼 [{pic}] {title}"
        desc = f"負責人：{pic}\n內容說明：{desc_text}"
        synced, final_cal_id, sync_msg = sync_event_to_google_calendar(
            summary, desc, new_start_date_str, new_ed_str, s_t_norm, e_t_norm, existing_cal_id=existing_cal_id
        )

        df_w.loc[mask, ["start_date", "end_date", "start_time", "end_time", "google_event_id"]] = [
            new_start_date_str, new_ed_str, s_t_norm, e_t_norm, str(final_cal_id)
        ]
        save_data("work_events", df_w)

        cal_note = "並已同步更新 Google 日曆" if synced else f"（日曆提示：{sync_msg}）"
        date_disp = new_start_date_str if new_start_date_str == new_ed_str else f"{new_start_date_str} ~ {new_ed_str}"
        return True, f"✅ 已將工作行事「{title}」移動至 **{date_disp}**（{s_t_norm}~{e_t_norm}），{cal_note}！"

    # 2. 同仁排休 (leave_<id>)
    if ev_id.startswith("leave_"):
        record_id = ev_id.replace("leave_", "", 1)
        df_sch = load_data("schedules", SCHEDULE_COLS)
        mask = df_sch["id"].astype(str) == record_id
        if not mask.any():
            return False, "找不到對應的排休紀錄。"

        row = df_sch[mask].iloc[0]
        emp = str(row.get("employee_name", "")).strip()
        l_type = str(row.get("leave_type", "特休")).strip()
        note = str(row.get("note", "")).strip()

        old_sd_str = parse_and_normalize_date(row.get("start_date", "")) or new_start_date_str
        old_ed_str = parse_and_normalize_date(row.get("end_date", "")) or old_sd_str
        try:
            span_days = max(0, (datetime.strptime(old_ed_str, "%Y-%m-%d").date() - datetime.strptime(old_sd_str, "%Y-%m-%d").date()).days)
        except Exception:
            span_days = 0

        new_e_dt = new_s_dt + timedelta(days=span_days)
        new_ed_str = new_e_dt.strftime("%Y-%m-%d")

        c_rows = df_sch[
            (df_sch["id"].astype(str) != record_id) &
            (df_sch["employee_name"].astype(str) != emp) &
            ~((df_sch["end_date"].astype(str) < new_start_date_str) | (df_sch["start_date"].astype(str) > new_ed_str))
        ]
        if not c_rows.empty:
            conflict_info = "、".join(c_rows["employee_name"].tolist())
            return False, f"⚠️ 無法移動！目標日期（{new_start_date_str}）已有同仁排休：{conflict_info}。依規定每日僅限 1 人排休。"

        old_sdt = str(row.get("start_datetime", "")).strip()
        old_edt = str(row.get("end_datetime", "")).strip()
        s_t = parse_and_normalize_time(old_sdt.split(" ")[1] if " " in old_sdt else "08:00", "08:00")
        e_t = parse_and_normalize_time(old_edt.split(" ")[1] if " " in old_edt else "17:00", "17:00")

        new_sdt_str = f"{new_start_date_str} {s_t}"
        new_edt_str = f"{new_ed_str} {e_t}"
        existing_cal_id = str(row.get("google_event_id", "")).strip()

        summary = f"🏖️ [排休-{l_type}] {emp}"
        desc = f"請假同仁：{emp}\n假別：{l_type}\n時間：{new_sdt_str} 至 {new_edt_str}\n原因備註：{note}"
        synced, final_cal_id, sync_msg = sync_event_to_google_calendar(
            summary, desc, new_start_date_str, new_ed_str, s_t, e_t, existing_cal_id=existing_cal_id
        )

        df_sch.loc[mask, ["start_date", "end_date", "start_datetime", "end_datetime", "google_event_id"]] = [
            new_start_date_str, new_ed_str, new_sdt_str, new_edt_str, str(final_cal_id)
        ]
        save_data("schedules", df_sch)

        cal_note = "並已同步更新 Google 日曆" if synced else f"（日曆提示：{sync_msg}）"
        date_disp = new_start_date_str if new_start_date_str == new_ed_str else f"{new_start_date_str} ~ {new_ed_str}"
        return True, f"✅ 已將 **{emp}** 的【{l_type}】移動至 **{date_disp}**，{cal_note}！"

    # 3. 臨時調班 (swap_<id>)
    if ev_id.startswith("swap_"):
        record_id = ev_id.replace("swap_", "", 1)
        df_swaps = load_data("shift_swaps", SWAP_COLS)
        mask = df_swaps["id"].astype(str) == record_id
        if not mask.any():
            return False, "找不到對應的調班紀錄。"

        row = df_swaps[mask].iloc[0]
        emp = str(row.get("employee_name", "")).strip()
        assigned = str(row.get("assigned_shift", "")).strip()
        reason = str(row.get("reason", "")).strip()
        existing_cal_id = str(row.get("google_event_id", "")).strip()

        dup_rows = df_swaps[
            (df_swaps["id"].astype(str) != record_id) &
            (df_swaps["employee_name"].astype(str) == emp) &
            (df_swaps["swap_date"].astype(str) == new_start_date_str)
        ]
        if not dup_rows.empty:
            return False, f"⚠️ 無法移動！**{emp}** 在 {new_start_date_str} 已有另一筆調班紀錄。"

        s_t = "08:00" if "A" in assigned else "08:30"
        e_t = "16:30" if "A" in assigned else "17:00"
        summary = f"🔄 [調班] {emp} -> {assigned}"
        desc = f"調班同仁：{emp}\n變更為：{assigned}\n日期：{new_start_date_str}\n事由：{reason}"
        synced, final_cal_id, sync_msg = sync_event_to_google_calendar(
            summary, desc, new_start_date_str, new_start_date_str, s_t, e_t, existing_cal_id=existing_cal_id
        )

        df_swaps.loc[mask, ["swap_date", "google_event_id"]] = [new_start_date_str, str(final_cal_id)]
        save_data("shift_swaps", df_swaps)

        cal_note = "並已同步更新 Google 日曆" if synced else f"（日曆提示：{sync_msg}）"
        return True, f"✅ 已將 **{emp}** 的調班（{assigned}）移動至 **{new_start_date_str}**，{cal_note}！"

    # 4. 外部雲端試算表「新增行事登錄」分頁 (annual_newlog_<row_num>)
    if ev_id.startswith("annual_newlog_"):
        row_num_str = ev_id.replace("annual_newlog_", "", 1)
        if not row_num_str.isdigit():
            return False, "無法辨識試算表列號。"

        row_num = int(row_num_str)
        plan_url = str(st.secrets.get("annual_plan_url", DEFAULT_ANNUAL_PLAN_URL)).strip().strip('"').strip("'")
        client = get_gspread_authorized_client()
        if not client or not plan_url:
            return False, "無法連線至雲端試算表，請檢查服務帳號憑證。"

        try:
            ext_sh = client.open_by_url(plan_url)
            ws_new = ext_sh.worksheet(NEW_EVENT_LOG_SHEET_NAME)
            old_val = str(ws_new.acell(f"K{row_num}").value or "").strip()
            item_title = str(ws_new.acell(f"E{row_num}").value or "").strip()

            if " " in old_val:
                time_suffix = old_val.split(" ", 1)[1].strip()
                new_cell_val = f"{new_start_date_str} {time_suffix}" if time_suffix else new_start_date_str
            else:
                new_cell_val = new_start_date_str

            ws_new.update_acell(f"K{row_num}", new_cell_val)
            st.cache_data.clear()
            sync_annual_plan_to_google_calendar(target_month_filter="ALL", max_writes=20)
            return True, f"✅ 已將雲端《新增行事登錄》第 {row_num} 列的「{item_title}」更新為 **{new_cell_val}**，並已同步 Google 日曆！"
        except Exception as e:
            return False, f"⚠️ 寫回雲端試算表失敗：{e}"

    return False, "此項目為《年度工作計畫日程表》矩陣排程，請至雲端試算表修改日期。"

# ==================== 點擊行程彈出編輯視窗 (@st.dialog) ====================
@st.dialog("✏️ 檢視與編輯行事曆項目", width="large")
def open_event_edit_dialog(ev_payload: dict):
    ev_id = str(ev_payload.get("id", "")).strip()
    today_tw = get_tw_today()

    # 類型 1：系統工作行事 (work_<id>)
    if ev_id.startswith("work_"):
        record_id = ev_id.replace("work_", "", 1)
        df_w_all = load_data("work_events", WORK_EVENT_COLS)
        mask = df_w_all["id"].astype(str) == record_id
        if not mask.any():
            st.warning("找不到該筆工作行事紀錄，可能已被刪除。")
            return

        w_curr = df_w_all[mask].iloc[0]
        cur_title = str(w_curr.get("title", ""))
        cur_pic = str(w_curr.get("person_in_charge", "全體"))
        try:
            cur_sd = datetime.strptime(str(w_curr.get("start_date", "")).strip(), "%Y-%m-%d").date()
        except Exception:
            cur_sd = today_tw
        try:
            cur_ed = datetime.strptime(str(w_curr.get("end_date", "")).strip(), "%Y-%m-%d").date()
        except Exception:
            cur_ed = cur_sd
        try:
            cur_st = datetime.strptime(parse_and_normalize_time(w_curr.get("start_time"), "09:00"), "%H:%M").time()
        except Exception:
            cur_st = time(9, 0)
        try:
            cur_et = datetime.strptime(parse_and_normalize_time(w_curr.get("end_time"), "10:00"), "%H:%M").time()
        except Exception:
            cur_et = time(10, 0)
        cur_desc = str(w_curr.get("description", ""))

        st.caption(f"類別：💼 系統工作行事（編號 {record_id}）｜ 修改後自動同步 Google 日曆")
        c1, c2 = st.columns(2)
        with c1:
            new_title = st.text_input("活動/事項標題", value=cur_title, key=f"dlg_w_title_{record_id}")
            pic_idx = EVENT_RESPONSIBLES.index(cur_pic) if cur_pic in EVENT_RESPONSIBLES else 0
            new_pic = st.selectbox("負責人", EVENT_RESPONSIBLES, index=pic_idx, key=f"dlg_w_pic_{record_id}")
            new_sd = st.date_input("開始日期", value=cur_sd, key=f"dlg_w_sd_{record_id}")
            new_st = st.time_input("開始時間", value=cur_st, key=f"dlg_w_st_{record_id}")
        with c2:
            valid_ed = cur_ed if cur_ed >= new_sd else new_sd
            new_ed = st.date_input("結束日期", value=valid_ed, min_value=new_sd, key=f"dlg_w_ed_{record_id}")
            new_et = st.time_input("結束時間", value=cur_et, key=f"dlg_w_et_{record_id}")
            new_desc = st.text_area("內容說明", value=cur_desc, height=115, key=f"dlg_w_desc_{record_id}")

        st.divider()
        b_col1, b_col2 = st.columns(2)
        with b_col1:
            if st.button("💾 儲存修改並同步日曆", type="primary", use_container_width=True, key=f"dlg_w_save_{record_id}"):
                if not str(new_title).strip():
                    st.error("標題不能為空白！")
                elif new_sd == new_ed and new_st >= new_et:
                    st.error("同一天活動的結束時間必須晚於開始時間！")
                else:
                    s_t_norm = new_st.strftime("%H:%M")
                    e_t_norm = new_et.strftime("%H:%M")
                    existing_cal_id = str(w_curr.get("google_event_id", "")).strip()
                    summary = f"💼 [{new_pic}] {new_title.strip()}"
                    desc = f"負責人：{new_pic}\n內容說明：{new_desc.strip()}"
                    synced, final_cal_id, sync_msg = sync_event_to_google_calendar(
                        summary, desc, str(new_sd), str(new_ed), s_t_norm, e_t_norm, existing_cal_id=existing_cal_id
                    )
                    df_w_all.loc[mask, ["title", "person_in_charge", "start_date", "end_date", "start_time", "end_time", "description", "google_event_id"]] = [
                        str(new_title).strip(), str(new_pic), str(new_sd), str(new_ed), s_t_norm, e_t_norm, str(new_desc).strip(), str(final_cal_id)
                    ]
                    save_data("work_events", df_w_all)
                    cal_note = "並已同步更新 Google 日曆" if synced else f"（日曆提示：{sync_msg}）"
                    st.session_state["cal_drop_feedback"] = (True, f"✅ 已更新工作行事「{new_title.strip()}」，{cal_note}！")
                    st.rerun()
        with b_col2:
            confirm_del = st.checkbox("確認刪除此筆行事", key=f"dlg_w_chkdel_{record_id}")
            if st.button("🗑️ 刪除此行事", use_container_width=True, key=f"dlg_w_del_{record_id}"):
                if not confirm_del:
                    st.warning("請先勾選「確認刪除此筆行事」！")
                else:
                    cal_id = str(w_curr.get("google_event_id", "")).strip()
                    _, cal_msg = delete_google_calendar_event(cal_id)
                    df_w_all = df_w_all[~mask]
                    save_data("work_events", df_w_all)
                    st.session_state["cal_drop_feedback"] = (True, f"🗑️ 已刪除工作行事「{cur_title}」！{cal_msg}")
                    st.rerun()
        return

    # 類型 2：同仁排休 (leave_<id>)
    if ev_id.startswith("leave_"):
        record_id = ev_id.replace("leave_", "", 1)
        df_sch_all = load_data("schedules", SCHEDULE_COLS)
        mask = df_sch_all["id"].astype(str) == record_id
        if not mask.any():
            st.warning("找不到該筆排休紀錄，可能已被刪除。")
            return

        curr_sch = df_sch_all[mask].iloc[0]
        cur_emp = str(curr_sch.get("employee_name", ""))
        cur_type = str(curr_sch.get("leave_type", "特休"))
        try:
            cur_sd = datetime.strptime(str(curr_sch.get("start_date", "")).strip(), "%Y-%m-%d").date()
        except Exception:
            cur_sd = today_tw
        try:
            cur_ed = datetime.strptime(str(curr_sch.get("end_date", "")).strip(), "%Y-%m-%d").date()
        except Exception:
            cur_ed = cur_sd
        old_sdt = str(curr_sch.get("start_datetime", "")).strip()
        old_edt = str(curr_sch.get("end_datetime", "")).strip()
        try:
            cur_st = datetime.strptime(parse_and_normalize_time(old_sdt.split(" ")[1] if " " in old_sdt else "08:00", "08:00"), "%H:%M").time()
        except Exception:
            cur_st = time(8, 0)
        try:
            cur_et = datetime.strptime(parse_and_normalize_time(old_edt.split(" ")[1] if " " in old_edt else "17:00", "17:00"), "%H:%M").time()
        except Exception:
            cur_et = time(17, 0)
        cur_note = str(curr_sch.get("note", ""))

        st.caption(f"類別：🏖️ 同仁排休（編號 {record_id}）｜ 每日限 1 人排休，修改自動同步 Google 日曆")
        c1, c2 = st.columns(2)
        with c1:
            emp_idx = CURRENT_EMPLOYEES.index(cur_emp) if cur_emp in CURRENT_EMPLOYEES else 0
            ed_emp = st.selectbox("請假同仁", CURRENT_EMPLOYEES, index=emp_idx, key=f"dlg_l_emp_{record_id}")
            type_list = ["特休", "補休", "公假", "公出", "事假", "病假"]
            type_idx = type_list.index(cur_type) if cur_type in type_list else 0
            ed_type = st.selectbox("假別", type_list, index=type_idx, key=f"dlg_l_type_{record_id}")
            ed_sd = st.date_input("開始休假日期", value=cur_sd, key=f"dlg_l_sd_{record_id}")
            ed_st = st.time_input("開始時間", value=cur_st, key=f"dlg_l_st_{record_id}")
        with c2:
            valid_ed = cur_ed if cur_ed >= ed_sd else ed_sd
            ed_ed = st.date_input("結束休假日期", value=valid_ed, min_value=ed_sd, key=f"dlg_l_ed_{record_id}")
            ed_et = st.time_input("結束時間", value=cur_et, key=f"dlg_l_et_{record_id}")
            ed_note = st.text_area("備註原因", value=cur_note, height=115, key=f"dlg_l_note_{record_id}")

        st.divider()
        b_col1, b_col2 = st.columns(2)
        with b_col1:
            if st.button("💾 儲存排休修改並同步日曆", type="primary", use_container_width=True, key=f"dlg_l_save_{record_id}"):
                s_dt_str = f"{ed_sd} {ed_st.strftime('%H:%M')}"
                e_dt_str = f"{ed_ed} {ed_et.strftime('%H:%M')}"
                if datetime.strptime(s_dt_str, "%Y-%m-%d %H:%M") >= datetime.strptime(e_dt_str, "%Y-%m-%d %H:%M"):
                    st.error("結束時間必須晚於開始時間！")
                else:
                    c_rows = df_sch_all[
                        (df_sch_all["id"].astype(str) != record_id) &
                        (df_sch_all["employee_name"].astype(str) != ed_emp) &
                        ~((df_sch_all["end_date"].astype(str) < str(ed_sd)) | (df_sch_all["start_date"].astype(str) > str(ed_ed)))
                    ]
                    if not c_rows.empty:
                        conflict_info = "、".join(c_rows["employee_name"].tolist())
                        st.error(f"⚠️ 無法修改！該日期已有同仁排休：{conflict_info}。依規定每日僅限 1 人排休。")
                    else:
                        existing_cal_id = str(curr_sch.get("google_event_id", "")).strip()
                        summary = f"🏖️ [排休-{ed_type}] {ed_emp}"
                        desc = f"請假同仁：{ed_emp}\n假別：{ed_type}\n時間：{s_dt_str} 至 {e_dt_str}\n原因備註：{ed_note}"
                        synced, final_cal_id, sync_msg = sync_event_to_google_calendar(
                            summary, desc, str(ed_sd), str(ed_ed), ed_st.strftime("%H:%M"), ed_et.strftime("%H:%M"), existing_cal_id=existing_cal_id
                        )
                        df_sch_all.loc[mask, ["employee_name", "leave_type", "start_date", "end_date", "start_datetime", "end_datetime", "note", "google_event_id"]] = [
                            ed_emp, ed_type, str(ed_sd), str(ed_ed), s_dt_str, e_dt_str, str(ed_note), str(final_cal_id)
                        ]
                        save_data("schedules", df_sch_all)
                        cal_note = "並已同步更新 Google 日曆" if synced else f"（日曆提示：{sync_msg}）"
                        st.session_state["cal_drop_feedback"] = (True, f"✅ 已更新 **{ed_emp}** 的【{ed_type}】排休，{cal_note}！")
                        st.rerun()
        with b_col2:
            confirm_del = st.checkbox("確認刪除此筆排休", key=f"dlg_l_chkdel_{record_id}")
            if st.button("🗑️ 刪除此排休", use_container_width=True, key=f"dlg_l_del_{record_id}"):
                if not confirm_del:
                    st.warning("請先勾選「確認刪除此筆排休」！")
                else:
                    cal_id = str(curr_sch.get("google_event_id", "")).strip()
                    _, cal_msg = delete_google_calendar_event(cal_id)
                    df_sch_all = df_sch_all[~mask]
                    save_data("schedules", df_sch_all)
                    st.session_state["cal_drop_feedback"] = (True, f"🗑️ 已刪除 **{cur_emp}** 的排休紀錄！{cal_msg}")
                    st.rerun()
        return

    # 類型 3：臨時調班 (swap_<id>)
    if ev_id.startswith("swap_"):
        record_id = ev_id.replace("swap_", "", 1)
        df_swaps = load_data("shift_swaps", SWAP_COLS)
        mask = df_swaps["id"].astype(str) == record_id
        if not mask.any():
            st.warning("找不到該筆調班紀錄，可能已被刪除。")
            return

        curr_sw = df_swaps[mask].iloc[0]
        cur_emp = str(curr_sw.get("employee_name", ""))
        cur_shift = str(curr_sw.get("assigned_shift", "A班"))
        cur_reason = str(curr_sw.get("reason", ""))
        try:
            cur_swd = datetime.strptime(str(curr_sw.get("swap_date", "")).strip(), "%Y-%m-%d").date()
        except Exception:
            cur_swd = today_tw

        st.caption(f"類別：🔄 臨時調班（編號 {record_id}）｜ 修改後自動同步 Google 日曆")
        c1, c2 = st.columns(2)
        with c1:
            emp_idx = CURRENT_EMPLOYEES.index(cur_emp) if cur_emp in CURRENT_EMPLOYEES else 0
            ed_emp = st.selectbox("調班同仁", CURRENT_EMPLOYEES, index=emp_idx, key=f"dlg_s_emp_{record_id}")
            ed_swd = st.date_input("調班日期", value=cur_swd, key=f"dlg_s_date_{record_id}")
        with c2:
            shift_opts = ["A班 (08:00-16:30)", "B班 (08:30-17:00)", "休假/不排班"]
            sh_idx = next((i for i, opt in enumerate(shift_opts) if cur_shift in opt), 0)
            ed_shift_full = st.selectbox("變更為班別", shift_opts, index=sh_idx, key=f"dlg_s_shift_{record_id}")
            ed_reason = st.text_input("調班事由", value=cur_reason, key=f"dlg_s_reason_{record_id}")

        st.divider()
        b_col1, b_col2 = st.columns(2)
        with b_col1:
            if st.button("💾 儲存調班修改並同步日曆", type="primary", use_container_width=True, key=f"dlg_s_save_{record_id}"):
                assigned = str(ed_shift_full.split(" ")[0])
                dup_rows = df_swaps[
                    (df_swaps["id"].astype(str) != record_id) &
                    (df_swaps["employee_name"].astype(str) == ed_emp) &
                    (df_swaps["swap_date"].astype(str) == str(ed_swd))
                ]
                if not dup_rows.empty:
                    st.error(f"⚠️ **{ed_emp}** 在 {ed_swd} 已有另一筆調班紀錄！")
                else:
                    s_t = "08:00" if "A" in assigned else "08:30"
                    e_t = "16:30" if "A" in assigned else "17:00"
                    existing_cal_id = str(curr_sw.get("google_event_id", "")).strip()
                    summary = f"🔄 [調班] {ed_emp} -> {assigned}"
                    desc = f"調班同仁：{ed_emp}\n變更為：{assigned}\n日期：{ed_swd}\n事由：{ed_reason}"
                    synced, final_cal_id, sync_msg = sync_event_to_google_calendar(
                        summary, desc, str(ed_swd), str(ed_swd), s_t, e_t, existing_cal_id=existing_cal_id
                    )
                    df_swaps.loc[mask, ["swap_date", "employee_name", "assigned_shift", "reason", "google_event_id"]] = [
                        str(ed_swd), ed_emp, assigned, str(ed_reason), str(final_cal_id)
                    ]
                    save_data("shift_swaps", df_swaps)
                    cal_note = "並已同步更新 Google 日曆" if synced else f"（日曆提示：{sync_msg}）"
                    st.session_state["cal_drop_feedback"] = (True, f"✅ 已更新 **{ed_emp}** 的調班為【{assigned}】（{ed_swd}），{cal_note}！")
                    st.rerun()
        with b_col2:
            confirm_del = st.checkbox("確認刪除此筆調班", key=f"dlg_s_chkdel_{record_id}")
            if st.button("🗑️ 刪除此調班", use_container_width=True, key=f"dlg_s_del_{record_id}"):
                if not confirm_del:
                    st.warning("請先勾選「確認刪除此筆調班」！")
                else:
                    cal_id = str(curr_sw.get("google_event_id", "")).strip()
                    _, cal_msg = delete_google_calendar_event(cal_id)
                    df_swaps = df_swaps[~mask]
                    save_data("shift_swaps", df_swaps)
                    st.session_state["cal_drop_feedback"] = (True, f"🗑️ 已刪除 **{cur_emp}** 的調班紀錄！{cal_msg}")
                    st.rerun()
        return

    # 類型 4：雲端《新增行事登錄》分頁項目 (annual_newlog_<row_num>)
    if ev_id.startswith("annual_newlog_"):
        row_num_str = ev_id.replace("annual_newlog_", "", 1)
        row_num = int(row_num_str) if row_num_str.isdigit() else 0
        plan_url = str(st.secrets.get("annual_plan_url", DEFAULT_ANNUAL_PLAN_URL)).strip().strip('"').strip("'")
        client = get_gspread_authorized_client()

        if row_num >= 10 and client and plan_url:
            try:
                ext_sh = client.open_by_url(plan_url)
                ws_new = ext_sh.worksheet(NEW_EVENT_LOG_SHEET_NAME)
                row_vals = ws_new.row_values(row_num)
                cur_grp = row_vals[2] if len(row_vals) > 2 else "行政組"
                cur_cat = row_vals[3] if len(row_vals) > 3 else ""
                cur_title = row_vals[4] if len(row_vals) > 4 else ""
                cur_pic = row_vals[6] if len(row_vals) > 6 else ""
                cur_assist = row_vals[7] if len(row_vals) > 7 else ""
                cur_k = row_vals[10] if len(row_vals) > 10 else ""
                cur_note = row_vals[12] if len(row_vals) > 12 else ""
                cur_o_time = row_vals[14] if len(row_vals) > 14 else ""

                norm_d = parse_and_normalize_date(cur_k)
                try:
                    cur_d_obj = datetime.strptime(norm_d, "%Y-%m-%d").date() if norm_d else today_tw
                except Exception:
                    cur_d_obj = today_tw

                inline_t = cur_k.split(" ", 1)[1].strip() if " " in cur_k else ""
                display_time = inline_t or cur_o_time

                st.caption(f"類別：📗 雲端《新增行事登錄》第 {row_num} 列（{cur_grp} / {cur_cat}）｜ 修改後直接寫回 Google 試算表並同步日曆")
                c1, c2 = st.columns(2)
                with c1:
                    ed_title = st.text_input("工作項目名稱", value=cur_title, key=f"dlg_nl_title_{row_num}")
                    ed_date = st.date_input("活動具體日期", value=cur_d_obj, key=f"dlg_nl_date_{row_num}")
                    ed_time = st.text_input("活動時間（選填，如 09:00-11:00）", value=display_time, key=f"dlg_nl_time_{row_num}")
                with c2:
                    ed_pic = st.text_input("主責人員", value=cur_pic, key=f"dlg_nl_pic_{row_num}")
                    ed_assist = st.text_input("協助人員", value=cur_assist, key=f"dlg_nl_assist_{row_num}")
                    ed_note = st.text_area("注意事項說明", value=cur_note, height=90, key=f"dlg_nl_note_{row_num}")

                st.divider()
                if st.button("💾 儲存並同步雲端試算表與 Google 日曆", type="primary", use_container_width=True, key=f"dlg_nl_save_{row_num}"):
                    if not str(ed_title).strip():
                        st.error("工作項目不能為空白！")
                    else:
                        clean_t = str(ed_time).strip()
                        new_k_val = f"{ed_date} {clean_t}" if clean_t else str(ed_date)
                        ws_new.update_acell(f"E{row_num}", str(ed_title).strip())
                        ws_new.update_acell(f"G{row_num}", str(ed_pic).strip())
                        ws_new.update_acell(f"H{row_num}", str(ed_assist).strip())
                        ws_new.update_acell(f"K{row_num}", new_k_val)
                        ws_new.update_acell(f"M{row_num}", str(ed_note).strip())
                        ws_new.update_acell(f"O{row_num}", clean_t)
                        st.cache_data.clear()
                        sync_annual_plan_to_google_calendar(target_month_filter="ALL", max_writes=20)
                        st.session_state["cal_drop_feedback"] = (True, f"✅ 已將雲端《新增行事登錄》第 {row_num} 列的「{ed_title.strip()}」更新為 **{new_k_val}**，並已同步 Google 日曆！")
                        st.rerun()
                return
            except Exception as e:
                st.warning(f"讀取雲端試算表列資料失敗：{e}")

    # 類型 5：雲端《年度工作計畫日程表》總表矩陣項目（唯讀檢視詳情）
    detail = ev_payload.get("extendedProps", {})
    st.markdown(f"### 📌 {detail.get('項目', ev_payload.get('title', ''))}")
    c1, c2 = st.columns(2)
    c1.metric("類別與組別", detail.get("類別", ""))
    c2.metric("主責與協助人員", detail.get("對象", ""))
    st.markdown(f"**🗓️ 日期：** `{detail.get('日期區間', '')}` ｜ **⏰ 時段：** `{detail.get('時間明細', '')}`")
    st.info(detail.get("詳細內容/備註", "無"))
    st.caption("💡 提示：此項目來自《116年年度工作計畫行事》的年度總表矩陣，如需修改日期請至 Google 試算表調整後，按「📲 雙向同步 Google 日曆」即可更新。")

# 頁面配置
st.set_page_config(page_title="內部行政管理系統", layout="wide")
st.title("🏢 公司內部行政管理系統")

sh_conn = get_gspread_client()
if sh_conn:
    st.sidebar.success("🟢 雲端 Google 試算表：連線同步中")
else:
    st.sidebar.info("🟠 儲存狀態：本地安全儲存模式 (切換頁面不遺失)")

df_annual_plan, annual_plan_status = load_external_annual_plan()
if not df_annual_plan.empty:
    st.sidebar.success(f"📗 年度工作計畫行事：{annual_plan_status} ({len(df_annual_plan)} 筆)")
else:
    st.sidebar.warning(f"⚠️ 年度工作計畫行事：{annual_plan_status}")

if "calendar_id" in st.secrets and HAS_CALENDAR_LIB:
    st.sidebar.success("📲 Google 日曆雙向同步：已啟用 (含年度計畫)")
elif not HAS_CALENDAR_LIB:
    st.sidebar.warning("⚠️ 系統正在載入日曆套件，請稍候重整")
else:
    st.sidebar.warning("⚠️ Google 日曆同步：未在 Secrets 設定 calendar_id")

menu = st.sidebar.radio(
    "系統模組切換",
    [
        "🗓️ 互動月曆視圖",
        "👥 人員名單管理",
        "📤 匯出每月綜合報表",
        "📅 班表、排休與調班",
        "📌 工作行事登記",
        "📱 3C產品借用申請",
        "🖨️ 影印輸出登記",
        "📦 物資出入庫管理",
    ],
)

def get_daily_roster(query_date_str):
    q_date = datetime.strptime(query_date_str, "%Y-%m-%d")
    month = q_date.month
    roster = {}
    for emp in CURRENT_EMPLOYEES:
        if emp == "勝順":
            roster[emp] = "未排班"
        elif month % 2 != 0:
            roster[emp] = "A班" if emp in ["伊臻", "涵玟"] else "B班"
        else:
            roster[emp] = "A班" if emp == "美釵" else "B班"

    df_swaps = load_data("shift_swaps", SWAP_COLS)
    if not df_swaps.empty:
        swaps = df_swaps[df_swaps["swap_date"].astype(str) == str(query_date_str)]
        for _, row in swaps.iterrows():
            roster[str(row["employee_name"])] = str(row["assigned_shift"])
    return roster

# ==================== 模組 0: 互動月曆視圖 ====================
if menu == "🗓️ 互動月曆視圖":
    st.header("🗓️ 整合工作行事、年度計畫、排休與調班月曆")

    # 首次載入頁面時自動執行一次 Google 日曆雙向同步（拉取手機異動 + 增量推送 Excel 年度計畫）
    if "initial_gcal_pulled" not in st.session_state and "calendar_id" in st.secrets and HAS_CALENDAR_LIB:
        st.session_state["initial_gcal_pulled"] = True
        ok_init, msg_init = pull_from_google_calendar()
        ann_c, ann_u, ann_d, ann_msg = sync_annual_plan_to_google_calendar(target_month_filter="ALL", max_writes=40)
        if (ok_init and "無新異動" not in msg_init) or (ann_c + ann_u + ann_d) > 0:
            st.toast(f"{msg_init} ｜ {ann_msg}")

    if "cal_drop_feedback" in st.session_state:
        fb_ok, fb_msg = st.session_state.pop("cal_drop_feedback")
        if fb_ok:
            st.success(fb_msg)
        else:
            st.error(fb_msg)

    df_schedules = load_data("schedules", SCHEDULE_COLS)
    df_works = load_data("work_events", WORK_EVENT_COLS)
    df_swaps = load_data("shift_swaps", SWAP_COLS)

    c_m_top1, c_m_top2, c_m_top3 = st.columns([3.2, 1.1, 1.1])
    with c_m_top1:
        st.info(
            "💡 **色塊圖例**：📗 綠色【116年度計畫 / 新增行事登錄】｜ 💼 藍色【工作行事】｜ 🏖️ 橘色【同仁排休】｜ 🔄 紫色【臨時調班】。\n"
            "✨ **雙向同步**：點擊任意行程可彈出編輯視窗；按右側 **「📲 雙向同步 Google 日曆」** 可自動將雲端 Excel 與系統行程全部同步至手機日曆！"
        )
    with c_m_top2:
        if st.button("📲 雙向同步 Google 日曆", use_container_width=True):
            with st.spinner("正在雙向同步手機日曆、系統行事與雲端 Excel 年度計畫..."):
                ok_p, msg_p = pull_from_google_calendar()
                succ_b, fail_b, msg_b = batch_sync_all_to_google_calendar()
            full_msg = f"✅ {msg_p} ｜ {msg_b}"
            st.session_state["cal_drop_feedback"] = (True, full_msg)
            st.rerun()
    with c_m_top3:
        if st.button("🔄 重新整理雲端資料", use_container_width=True):
            st.cache_data.clear()
            if "calendar_id" in st.secrets and HAS_CALENDAR_LIB:
                ok_p, msg_p = pull_from_google_calendar()
                _, _, _, msg_a = sync_annual_plan_to_google_calendar(target_month_filter="ALL", max_writes=40)
                st.session_state["cal_drop_feedback"] = (True, f"✅ {msg_p} ｜ {msg_a}")
            st.rerun()

    col_f1, col_f2 = st.columns([2, 3])
    with col_f1:
        filter_group = st.selectbox(
            "🔍 篩選顯示項目",
            ["全部顯示 (含年度計畫與系統行事)", "僅顯示【116年度計畫 - 全部】", "僅顯示【116年度計畫 - 行政組】", "僅顯示【116年度計畫 - 教保組】", "僅顯示【系統臨時行事 / 排休 / 調班】"],
            key="cal_filter_group"
        )
    with col_f2:
        df_ann_map_cnt = load_data("annual_plan_sync_map", ANNUAL_SYNC_MAP_COLS)
        synced_ann_cnt = len(df_ann_map_cnt[df_ann_map_cnt["google_event_id"].astype(str).str.strip() != ""]) if not df_ann_map_cnt.empty else 0
        st.caption(
            f"📊 目前載入統計：📗 116年度計畫 {len(df_annual_plan)} 筆（已同步日曆 {synced_ann_cnt} 筆）｜ "
            f"💼 工作行事 {len(df_works)} 筆 ｜ 🏖️ 排休 {len(df_schedules)} 筆 ｜ 🔄 調班 {len(df_swaps)} 筆"
        )

    calendar_events = []

    show_system_items = filter_group in ["全部顯示 (含年度計畫與系統行事)", "僅顯示【系統臨時行事 / 排休 / 調班】"]
    show_annual_items = filter_group != "僅顯示【系統臨時行事 / 排休 / 調班】"

    if show_system_items:
        # 1. 排休事件
        for _, row in df_schedules.iterrows():
            emp = str(row.get("employee_name", "")).strip()
            s_date_raw = str(row.get("start_date", "")).strip()
            rec_id = str(row.get("id", "")).strip()
            if not emp or not s_date_raw or not rec_id:
                continue
            e_date_raw = str(row.get("end_date", "")).strip() if str(row.get("end_date", "")).strip() else s_date_raw

            try:
                e_dt_obj = datetime.strptime(e_date_raw, "%Y-%m-%d").date()
                cal_end_date = (e_dt_obj + timedelta(days=1)).strftime("%Y-%m-%d")
            except Exception:
                cal_end_date = e_date_raw

            calendar_events.append({
                "id": f"leave_{rec_id}",
                "title": f"🏖️ {emp} [{row.get('leave_type', '排休')}]",
                "start": s_date_raw,
                "end": cal_end_date,
                "allDay": True,
                "editable": True,
                "durationEditable": False,
                "backgroundColor": "#FF7A00",
                "borderColor": "#FF7A00",
                "textColor": "#FFFFFF",
                "extendedProps": {
                    "類別": "🏖️ 同仁排休（點擊可編輯 / 拖曳可改期）",
                    "對象": emp,
                    "項目": f"{row.get('leave_type', '休假')}假",
                    "日期區間": f"{s_date_raw} ~ {e_date_raw}" if s_date_raw != e_date_raw else s_date_raw,
                    "時間明細": f"{row.get('start_datetime', '')} 至 {row.get('end_datetime', '')}",
                    "詳細內容/備註": str(row.get("note", "")) if str(row.get("note", "")).strip() else "無填寫備註",
                },
            })

        # 2. 調班事件
        for _, row in df_swaps.iterrows():
            emp = str(row.get("employee_name", "")).strip()
            sw_d = str(row.get("swap_date", "")).strip()
            rec_id = str(row.get("id", "")).strip()
            if not emp or not sw_d or not rec_id:
                continue
            try:
                sw_dt_obj = datetime.strptime(sw_d, "%Y-%m-%d").date()
                cal_sw_end = (sw_dt_obj + timedelta(days=1)).strftime("%Y-%m-%d")
            except Exception:
                cal_sw_end = sw_d

            shift_title = str(row.get("assigned_shift", "調班"))
            calendar_events.append({
                "id": f"swap_{rec_id}",
                "title": f"🔄 {emp} -> {shift_title}",
                "start": sw_d,
                "end": cal_sw_end,
                "allDay": True,
                "editable": True,
                "durationEditable": False,
                "backgroundColor": "#8E24AA",
                "borderColor": "#8E24AA",
                "textColor": "#FFFFFF",
                "extendedProps": {
                    "類別": "🔄 臨時調班（點擊可編輯 / 拖曳可改期）",
                    "對象": emp,
                    "項目": f"變更班別為 {shift_title}",
                    "日期區間": sw_d,
                    "時間明細": "全日班表調整",
                    "詳細內容/備註": str(row.get("reason", "")) if str(row.get("reason", "")).strip() else "無填寫調班事由",
                },
            })

        # 3. 系統內工作行事事件
        for _, row in df_works.iterrows():
            title = str(row.get("title", "")).strip()
            s_d = str(row.get("start_date", "")).strip()
            rec_id = str(row.get("id", "")).strip()
            if not title or not s_d or not rec_id:
                continue
            e_d = str(row.get("end_date", "")).strip() if str(row.get("end_date", "")).strip() else s_d

            real_start_time = parse_and_normalize_time(row.get("start_time"), default="09:00")
            real_end_time = parse_and_normalize_time(row.get("end_time"), default="10:00")
            pic = str(row.get("person_in_charge", "全體")).strip()

            calendar_events.append({
                "id": f"work_{rec_id}",
                "title": f"[{pic}] {title}",
                "start": f"{s_d}T{real_start_time}:00",
                "end": f"{e_d}T{real_end_time}:00",
                "allDay": False,
                "editable": True,
                "durationEditable": False,
                "backgroundColor": "#1E88E5",
                "borderColor": "#1E88E5",
                "textColor": "#FFFFFF",
                "extendedProps": {
                    "類別": "💼 工作行事（點擊可編輯 / 拖曳可改期）",
                    "對象": pic,
                    "項目": title,
                    "日期區間": f"{s_d} 至 {e_d}" if s_d != e_d else s_d,
                    "時間明細": f"{real_start_time} ~ {real_end_time}",
                    "詳細內容/備註": str(row.get("description", "")) if str(row.get("description", "")).strip() else "無詳細說明",
                },
            })

    # 4. 雲端「116年年度工作計畫行事」連動事件
    if show_annual_items and not df_annual_plan.empty:
        df_plan_filtered = df_annual_plan.copy()
        if filter_group == "僅顯示【116年度計畫 - 行政組】":
            df_plan_filtered = df_plan_filtered[df_plan_filtered["組別"].str.contains("行政", na=False)]
        elif filter_group == "僅顯示【116年度計畫 - 教保組】":
            df_plan_filtered = df_plan_filtered[df_plan_filtered["組別"].str.contains("教保", na=False)]

        for idx, row in df_plan_filtered.iterrows():
            p_date = str(row.get("活動日期", "")).strip()
            p_title = str(row.get("工作項目", "")).strip()
            if not p_date or not p_title:
                continue

            p_group = str(row.get("組別", "")).strip()
            p_cat = str(row.get("業務類別", "")).strip()
            p_pic = str(row.get("主責人員", "")).strip()
            p_assist = str(row.get("協助人員", "-")).strip()
            p_summary = str(row.get("月曆顯示摘要", "")).strip()
            p_time_raw = str(row.get("活動時間", "")).strip()
            src_sheet = str(row.get("來源分頁", "")).strip()
            src_row = str(row.get("來源列號", "")).strip()

            s_t, e_t, has_time = parse_time_range(p_time_raw)
            if has_time:
                ev_start = f"{p_date}T{s_t}:00"
                ev_end = f"{p_date}T{e_t}:00"
                is_all_day = False
                time_desc = f"{s_t} ~ {e_t}"
            else:
                ev_start = p_date
                try:
                    p_dt_obj = datetime.strptime(p_date, "%Y-%m-%d").date()
                    ev_end = (p_dt_obj + timedelta(days=1)).strftime("%Y-%m-%d")
                except Exception:
                    ev_end = p_date
                is_all_day = True
                time_desc = "全天 / 未指定時段 (年度計畫)"

            is_from_newlog = (src_sheet == NEW_EVENT_LOG_SHEET_NAME and src_row.isdigit())
            ev_id = f"annual_newlog_{src_row}" if is_from_newlog else f"annual_base_{idx}"
            drag_label = "（點擊可編輯 / 拖曳改期）" if is_from_newlog else "（年度總表鎖定）"
            bg_color = "#2E7D32" if "行政" in p_group else "#00897B"
            display_label = p_summary if p_summary else f"【{p_group}】{p_title} ({p_pic})"

            calendar_events.append({
                "id": ev_id,
                "title": f"📗 {display_label}",
                "start": ev_start,
                "end": ev_end,
                "allDay": is_all_day,
                "editable": is_from_newlog,
                "durationEditable": False,
                "backgroundColor": bg_color,
                "borderColor": bg_color,
                "textColor": "#FFFFFF",
                "extendedProps": {
                    "類別": f"📗 116年度計畫（{p_group} / {p_cat}）{drag_label}",
                    "對象": f"主責：{p_pic} ｜ 協助：{p_assist}",
                    "項目": p_title,
                    "日期區間": p_date,
                    "時間明細": time_desc,
                    "詳細內容/備註": (
                        f"來源分頁：{src_sheet or '年度工作計畫日程表'}"
                        + (f"（第 {src_row} 列，點擊可編輯或直接拖曳改期）" if is_from_newlog else "（請至雲端試算表修改日期）")
                        + f"\n組別：{p_group}\n業務類別：{p_cat}\n主責人員：{p_pic}\n協助人員：{p_assist}"
                    ),
                },
            })

    calendar_options = {
        "headerToolbar": {
            "left": "today prev,next",
            "center": "title",
            "right": "dayGridMonth,timeGridWeek,listMonth",
        },
        "buttonText": {
            "today": "今天",
            "month": "月曆",
            "week": "週檢視",
            "list": "清單",
        },
        "initialView": "dayGridMonth",
        "navLinks": True,
        "selectable": True,
        "editable": True,
        "eventStartEditable": True,
        "eventDurationEditable": False,
        "eventLongPressDelay": 350,
        "locale": "zh-tw",
        "eventDisplay": "block",
        "displayEventTime": True,
        "displayEventEnd": True,
        "eventTimeFormat": {
            "hour": "2-digit",
            "minute": "2-digit",
            "hour12": False,
            "meridiem": False
        },
    }

    custom_css = """
        .fc-daygrid-day-frame {
            min-height: 120px !important;
        }
        .fc-event {
            padding: 3px 5px !important;
            margin: 2px 1px !important;
            border-radius: 4px !important;
            border: none !important;
            box-shadow: 0 1px 2px rgba(0,0,0,0.12) !important;
            cursor: pointer !important;
        }
        .fc-event-time {
            font-size: 0.75rem !important;
            font-weight: 700 !important;
            color: #FFFFFF !important;
            margin-right: 4px !important;
            display: inline-block !important;
        }
        .fc-event-title {
            font-size: 0.82rem !important;
            font-weight: 500 !important;
            color: #FFFFFF !important;
            white-space: normal !important;
            line-height: 1.3 !important;
        }
        .fc-button {
            background-color: #1E88E5 !important;
            border-color: #1E88E5 !important;
            font-size: 0.85rem !important;
        }
        .fc-button-active {
            background-color: #1565C0 !important;
            border-color: #1565C0 !important;
        }
    """

    cal_out = calendar(
        events=calendar_events,
        options=calendar_options,
        custom_css=custom_css,
        callbacks=["eventClick", "eventDrop"],
        key="main_calendar_view",
    )

    if cal_out and cal_out.get("callback") == "eventDrop":
        drop_info = cal_out.get("eventDrop", {})
        dropped_ev = drop_info.get("event", {})
        drop_sig = f"{dropped_ev.get('id', '')}_{dropped_ev.get('start', '')}_{dropped_ev.get('end', '')}"
        if dropped_ev and st.session_state.get("last_handled_drop") != drop_sig:
            st.session_state["last_handled_drop"] = drop_sig
            with st.spinner("正在更新行事曆日期並雙向同步雲端..."):
                ok, msg = handle_calendar_event_drop(dropped_ev)
            st.session_state["cal_drop_feedback"] = (ok, msg)
            st.rerun()

    if cal_out and (cal_out.get("callback") == "eventClick" or "eventClick" in cal_out):
        clicked_ev = cal_out.get("eventClick", {}).get("event", {})
        if clicked_ev:
            open_event_edit_dialog(clicked_ev)

    st.divider()
    st.subheader("📋 最新計畫、排休、調班與行事明細清單")
    list_tab0, list_tab1, list_tab2, list_tab3 = st.tabs([
        "📗 116年度工作計畫 (雲端連動)",
        "💼 系統工作行事清單",
        "🏖️ 同仁排休明細",
        "🔄 臨時調班紀錄"
    ])
    with list_tab0:
        if not df_annual_plan.empty:
            st.dataframe(df_annual_plan[["活動日期", "活動時間", "組別", "業務類別", "工作項目", "主責人員", "協助人員", "來源分頁"]], width="stretch")
        else:
            st.info("尚未讀取到雲端年度工作計畫資料，請確認服務帳號已具備該試算表檢視權限。")
    with list_tab1:
        if not df_works.empty:
            st.dataframe(df_works[["id", "start_date", "end_date", "start_time", "end_time", "person_in_charge", "title", "description"]].tail(30).iloc[::-1], width="stretch")
        else:
            st.info("目前尚無任何系統工作行事紀錄。")
    with list_tab2:
        if not df_schedules.empty:
            st.dataframe(df_schedules[["id", "employee_name", "leave_type", "start_date", "end_date", "start_datetime", "end_datetime", "note"]].tail(30).iloc[::-1], width="stretch")
        else:
            st.info("目前尚無任何同仁排休紀錄。")
    with list_tab3:
        if not df_swaps.empty:
            st.dataframe(df_swaps[["id", "swap_date", "employee_name", "assigned_shift", "reason"]].tail(30).iloc[::-1], width="stretch")
        else:
            st.info("目前尚無任何臨時調班紀錄。")

# ==================== 模組 1: 人員名單管理 ====================
elif menu == "👥 人員名單管理":
    st.header("👥 公司在職人員管理")
    st.info("💡 在此進行的人員【新增】、【編輯修改】或【刪減移除】，將會全自動即時連動至全系統所有下拉選單。")

    tab_add_emp, tab_edit_emp, tab_del_emp, tab_list_emp = st.tabs(
        ["➕ 新增同仁名單", "✏️ 編輯同仁姓名", "🗑️ 刪減同仁名單", "📋 在職員工總覽"]
    )

    with tab_add_emp:
        col_ne1, col_ne2 = st.columns([1, 1])
        with col_ne1:
            st.subheader("➕ 輸入新進同仁姓名")
            new_emp_name = st.text_input("同仁真實姓名", placeholder="例如：冠宇、志明", key="input_new_emp")

            if st.button("確認新增人員", key="btn_add_emp"):
                clean_name = str(new_emp_name).strip()
                if not clean_name:
                    st.warning("請填寫同仁姓名！")
                elif clean_name in CURRENT_EMPLOYEES:
                    st.error(f"⚠️ 同仁「{clean_name}」已經存在於系統名單中，請勿重複新增。")
                else:
                    df_emp = load_data("employees", EMPLOYEE_COLS)
                    valid_ids = pd.to_numeric(df_emp["id"], errors="coerce").dropna()
                    new_id = int(valid_ids.max() + 1) if not valid_ids.empty else 1
                    now_str = get_tw_now_str()

                    new_row = pd.DataFrame([{
                        "id": str(new_id),
                        "name": clean_name,
                        "created_at": now_str
                    }])
                    df_emp = pd.concat([df_emp, new_row], ignore_index=True)
                    save_data("employees", df_emp)

                    st.success(f"🎉 成功新增同仁「{clean_name}」！系統選單已即時同步更新。")
                    st.rerun()

        with col_ne2:
            st.subheader("💡 使用提示")
            st.write("1. 新增後，所有同仁在請假排班、行事曆選擇負責人、登記影印與借用設備時，皆能立即選擇該同仁。")
            st.write("2. 資料會即刻同步至雲端 Google 試算表 `employees` 表單與本地備援資料庫，確保永久留存。")

    with tab_edit_emp:
        col_ee1, col_ee2 = st.columns([1, 1])
        with col_ee1:
            st.subheader("✏️ 編輯修改現有同仁姓名")
            target_edit_name = st.selectbox("請選擇欲修改的同仁", CURRENT_EMPLOYEES, key="sel_edit_emp")
            updated_name = st.text_input("請輸入修改後的新姓名", value=target_edit_name, key="input_edit_name")

            if st.button("確認儲存修改", key="btn_edit_emp"):
                clean_up_name = str(updated_name).strip()
                if not clean_up_name:
                    st.warning("同仁姓名不能為空白！")
                elif clean_up_name == target_edit_name:
                    st.info("姓名未作任何更動。")
                elif clean_up_name in CURRENT_EMPLOYEES:
                    st.error(f"⚠️ 名稱「{clean_up_name}」已存在於其他同仁名單中，請使用其他名稱！")
                else:
                    df_emp = load_data("employees", EMPLOYEE_COLS)
                    df_emp.loc[df_emp["name"].astype(str) == target_edit_name, "name"] = clean_up_name
                    save_data("employees", df_emp)

                    st.success(f"✅ 已成功將「{target_edit_name}」更改為「{clean_up_name}」！全系統選單已同步更新。")
                    st.rerun()

        with col_ee2:
            st.subheader("💡 編輯注意事項")
            st.write("• 修改同仁姓名後，系統內的在職名單將立即更新。")
            st.write("• 過去已登記的歷史紀錄會保留，若歷史紀錄也需修改可至該模組編輯。")

    with tab_del_emp:
        col_de1, col_de2 = st.columns([1, 1])
        with col_de1:
            st.subheader("🗑️ 刪減移除離職同仁")
            target_del_name = st.selectbox("請選擇欲移除的同仁", CURRENT_EMPLOYEES, key="sel_del_emp")
            confirm_del = st.checkbox(f"我確認要從在職人員名單中移除「{target_del_name}」", key="chk_confirm_del")

            if st.button("確認刪除同仁", key="btn_del_emp"):
                if not confirm_del:
                    st.warning("⚠️ 為防止誤刪，請先勾選上方的確認方框！")
                elif len(CURRENT_EMPLOYEES) <= 1:
                    st.error("⚠️ 系統至少需保留 1 位在職人員，無法全數刪除！")
                else:
                    df_emp = load_data("employees", EMPLOYEE_COLS)
                    df_emp = df_emp[df_emp["name"].astype(str) != target_del_name]
                    save_data("employees", df_emp)

                    st.success(f"🗑️ 已成功自名單中移除同仁「{target_del_name}」！全系統名單已同步更新。")
                    st.rerun()

        with col_de2:
            st.subheader("⚠️ 刪減安全說明")
            st.write("1. 刪減同仁會將其自未來的排班、請假與工作行事負責人選單中除名。")
            st.write("2. 過去該同仁已留存之排班紀錄、行事曆歷史與影印數據**不會被刪除**，資料依然完整保留供日後備查。")

    with tab_list_emp:
        st.subheader("目前在職同仁名單")
        df_emp_disp = load_data("employees", EMPLOYEE_COLS)
        st.dataframe(df_emp_disp.rename(columns={"id": "系統編號", "name": "同仁姓名", "created_at": "建立時間"}), width="stretch")

# ==================== 模組 2: 匯出每月綜合報表 ====================
elif menu == "📤 匯出每月綜合報表":
    st.header("📤 每月工作行程、排班及影印報表輸出")
    today_tw = get_tw_today()
    col_y, col_m = st.columns(2)
    with col_y:
        selected_year = st.selectbox("選擇年份", [2025, 2026, 2027], index=1)
    with col_m:
        selected_month = st.selectbox("選擇月份", list(range(1, 13)), index=today_tw.month - 1)

    _, num_days = py_calendar.monthrange(selected_year, selected_month)
    month_str = f"{selected_year}-{selected_month:02d}"

    df_schedules = load_data("schedules", SCHEDULE_COLS)
    roster_rows = []
    weekdays_zh = ["週一", "週二", "週三", "週四", "週五", "週六", "週日"]

    for day in range(1, num_days + 1):
        cur_d_str = f"{selected_year}-{selected_month:02d}-{day:02d}"
        cur_dt = datetime.strptime(cur_d_str, "%Y-%m-%d")
        w_day = weekdays_zh[cur_dt.weekday()]
        daily_shifts = get_daily_roster(cur_d_str)

        row = {"日期": cur_d_str, "星期": w_day}
        for emp in CURRENT_EMPLOYEES:
            shift_info = daily_shifts.get(emp, "未排班")
            if not df_schedules.empty:
                emp_leaves = df_schedules[
                    (df_schedules["employee_name"].astype(str) == emp) &
                    (df_schedules["start_date"].astype(str) <= cur_d_str) &
                    (df_schedules["end_date"].astype(str) >= cur_d_str)
                ]
                if not emp_leaves.empty:
                    lv_type = emp_leaves.iloc[0]["leave_type"]
                    row[emp] = f"{shift_info} [休:{lv_type}]"
                else:
                    row[emp] = shift_info
            else:
                row[emp] = shift_info
        roster_rows.append(row)

    df_month_roster = pd.DataFrame(roster_rows)

    df_works = load_data("work_events", WORK_EVENT_COLS)
    if not df_works.empty:
        df_month_events = df_works[
            (df_works["start_date"].astype(str) <= f"{month_str}-{num_days:02d}") &
            (df_works["end_date"].astype(str) >= f"{month_str}-01")
        ].copy()
    else:
        df_month_events = pd.DataFrame()

    if not df_annual_plan.empty:
        df_month_annual = df_annual_plan[
            (df_annual_plan["活動日期"].astype(str) >= f"{month_str}-01") &
            (df_annual_plan["活動日期"].astype(str) <= f"{month_str}-{num_days:02d}")
        ].copy()
    else:
        df_month_annual = pd.DataFrame()

    df_p_all = load_data("print_logs", ["log_date", "user_name", "pages", "print_type", "purpose"])
    if not df_p_all.empty:
        df_p_all["pages_num"] = pd.to_numeric(df_p_all["pages"], errors="coerce").fillna(0).astype(int)
        df_month_prints = df_p_all[
            (df_p_all["log_date"].astype(str) >= f"{month_str}-01") &
            (df_p_all["log_date"].astype(str) <= f"{month_str}-{num_days:02d}")
        ].copy()
    else:
        df_month_prints = pd.DataFrame()

    tab_exp1, tab_exp2, tab_exp_ann, tab_exp3 = st.tabs([
        "📅 當月班表總覽",
        "💼 系統工作行程",
        "📗 年度計畫行程 (雲端)",
        "🖨️ 影印統計與明細"
    ])
    with tab_exp1:
        st.dataframe(df_month_roster, width="stretch")
    with tab_exp2:
        st.dataframe(df_month_events, width="stretch")
    with tab_exp_ann:
        st.dataframe(df_month_annual, width="stretch")
    with tab_exp3:
        if not df_month_prints.empty:
            summary_p = df_month_prints.groupby(["user_name", "print_type"])["pages_num"].sum().unstack(fill_value=0)
            for c in ["黑白", "彩色"]:
                if c not in summary_p.columns:
                    summary_p[c] = 0
            summary_p["個人總張數"] = summary_p["黑白"] + summary_p["彩色"]
            summary_p = summary_p.reset_index().rename(columns={"user_name": "登記人"})
            st.dataframe(summary_p, width="stretch")
            st.dataframe(df_month_prints[["log_date", "user_name", "pages", "print_type", "purpose"]].rename(
                columns={"log_date": "影印日期", "user_name": "登記人", "pages": "張數", "print_type": "色彩規格", "purpose": "用途"}
            ), width="stretch")
        else:
            st.info("該月份目前尚無影印輸出紀錄。")

    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        df_month_roster.to_excel(writer, sheet_name="當月班表總覽", index=False)
        df_month_events.to_excel(writer, sheet_name="系統工作行程", index=False)
        if not df_month_annual.empty:
            df_month_annual.to_excel(writer, sheet_name="年度計畫行程", index=False)
        if not df_month_prints.empty:
            summary_p.to_excel(writer, sheet_name="影印統計彙總", index=False)
            df_month_prints[["log_date", "user_name", "pages", "print_type", "purpose"]].to_excel(writer, sheet_name="影印明細流水帳", index=False)

    col_ebtn1, col_ebtn2 = st.columns(2)
    with col_ebtn1:
        st.download_button(
            label=f"📥 下載 {selected_year}年{selected_month}月 完整綜合 Excel 報表",
            data=excel_buffer.getvalue(),
            file_name=f"{selected_year}年{selected_month}月_公司綜合行政報表.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with col_ebtn2:
        st.download_button(
            label=f"📥 下載 {selected_year}年{selected_month}月 班表 CSV",
            data=df_month_roster.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"{selected_year}年{selected_month}月_班表.csv",
            mime="text/csv",
        )

# ==================== 模組 3: 班表、排休與調班 ====================
elif menu == "📅 班表、排休與調班":
    st.header("📅 班表排班、排休與調班 (支援即時自動連動 Google 日曆與提醒)")
    today_tw = get_tw_today()

    tab_leave_add, tab_leave_manage, tab_swap, tab_schedule_view = st.tabs(
        ["📝 請假/排休登記", "✏️ 編輯與刪除排休紀錄", "🔄 臨時調班申請", "👀 當日班表與休假查詢"]
    )

    with tab_leave_add:
        st.subheader("新增排休 (每日限制最多 1 人，登記自動寫入手機日曆)")
        col_l1, col_l2 = st.columns(2)
        with col_l1:
            emp = st.selectbox("請假同仁", CURRENT_EMPLOYEES, key="leave_emp")
            l_type = st.selectbox("假別", ["特休", "補休", "公假", "公出", "事假", "病假"], key="leave_type")
            s_date = st.date_input("開始休假日期", min_value=today_tw)
            s_time = st.time_input("開始休假時間", value=time(8, 0))
        with col_l2:
            e_date = st.date_input("結束休假日期", min_value=s_date)
            e_time = st.time_input("結束休假時間", value=time(17, 0))
            l_note = st.text_input("備註原因")

        if st.button("送出排休登記", key="btn_add_leave_submit"):
            start_dt_str = f"{s_date} {s_time.strftime('%H:%M')}"
            end_dt_str = f"{e_date} {e_time.strftime('%H:%M')}"

            if datetime.strptime(start_dt_str, "%Y-%m-%d %H:%M") >= datetime.strptime(end_dt_str, "%Y-%m-%d %H:%M"):
                st.error("結束時間必須晚於開始時間！")
            else:
                df_schedules = load_data("schedules", SCHEDULE_COLS)
                conflict = False
                if not df_schedules.empty:
                    c_rows = df_schedules[
                        (df_schedules["employee_name"].astype(str) != emp) &
                        ~((df_schedules["end_date"].astype(str) < str(s_date)) | (df_schedules["start_date"].astype(str) > str(e_date)))
                    ]
                    if not c_rows.empty:
                        conflict = True
                        conflict_info = "、".join(c_rows["employee_name"].tolist())
                        st.error(f"⚠️ 無法登記！當日已有同仁排休：{conflict_info}。依規定每日僅限 1 人排休。")

                if not conflict:
                    summary = f"🏖️ [排休-{l_type}] {emp}"
                    desc = f"請假同仁：{emp}\n假別：{l_type}\n時間：{start_dt_str} 至 {end_dt_str}\n原因備註：{l_note}"
                    synced, cal_id, sync_msg = sync_event_to_google_calendar(
                        summary, desc, str(s_date), str(e_date), s_time.strftime("%H:%M"), e_time.strftime("%H:%M")
                    )

                    valid_ids = pd.to_numeric(df_schedules["id"], errors="coerce").dropna()
                    new_id = int(valid_ids.max() + 1) if not valid_ids.empty else 1
                    new_row = pd.DataFrame([{
                        "id": str(new_id), "employee_name": emp, "leave_type": l_type,
                        "start_datetime": start_dt_str, "end_datetime": end_dt_str,
                        "start_date": str(s_date), "end_date": str(e_date), "note": str(l_note),
                        "google_event_id": str(cal_id)
                    }])
                    df_schedules = pd.concat([df_schedules, new_row], ignore_index=True)
                    save_data("schedules", df_schedules)

                    if synced:
                        st.success("✅ 排休登記成功！已全自動同步至手機 Google 日曆並排定提醒！")
                    else:
                        st.success("✅ 排休登記成功！(日曆同步已留存備援)")
                    st.rerun()

    with tab_leave_manage:
        st.subheader("✏️ 編輯或刪除排休紀錄 (自動連動手機 Google 日曆更新或移除)")

        df_sch_all = load_data("schedules", SCHEDULE_COLS)
        show_expired_leave = st.checkbox("🔍 包含已過期的歷史休假紀錄 (預設只顯示今天及未來的休假)", value=False, key="chk_show_exp_leave")

        if not df_sch_all.empty and len(df_sch_all) > 0:
            if not show_expired_leave:
                df_sch_valid = df_sch_all[df_sch_all["end_date"].astype(str) >= str(today_tw)]
            else:
                df_sch_valid = df_sch_all

            if not df_sch_valid.empty and len(df_sch_valid) > 0:
                sch_options = {}
                for _, r in df_sch_valid.iterrows():
                    r_emp = str(r.get("employee_name", "")).strip()
                    if not r_emp:
                        continue
                    r_id = str(r["id"])
                    r_type = str(r.get("leave_type", "排休"))
                    r_sd = str(r.get("start_date", ""))
                    r_ed = str(r.get("end_date", ""))
                    d_range = f"{r_sd} ~ {r_ed}" if r_sd != r_ed else r_sd
                    label = f"編號 {r_id} | {r_emp} - {r_type} ({d_range})"
                    sch_options[label] = r_id

                if sch_options:
                    selected_label = st.selectbox("請選擇欲修改或刪除的排休紀錄", list(sch_options.keys()), key="sel_manage_leave")
                    target_sch_id = sch_options[selected_label]
                    curr_sch = df_sch_all[df_sch_all["id"].astype(str) == target_sch_id].iloc[0]

                    cur_emp_name = str(curr_sch.get("employee_name", ""))
                    cur_leave_type = str(curr_sch.get("leave_type", "特休"))
                    try:
                        cur_sd_val = datetime.strptime(str(curr_sch.get("start_date", "")).strip(), "%Y-%m-%d").date()
                    except Exception:
                        cur_sd_val = today_tw
                    try:
                        cur_ed_val = datetime.strptime(str(curr_sch.get("end_date", "")).strip(), "%Y-%m-%d").date()
                    except Exception:
                        cur_ed_val = cur_sd_val
                    cur_note_val = str(curr_sch.get("note", ""))

                    c_e1, c_e2 = st.columns(2)
                    with c_e1:
                        emp_idx = CURRENT_EMPLOYEES.index(cur_emp_name) if cur_emp_name in CURRENT_EMPLOYEES else 0
                        edit_emp = st.selectbox("請假同仁", CURRENT_EMPLOYEES, index=emp_idx, key=f"ed_l_emp_{target_sch_id}")
                        type_list = ["特休", "補休", "公假", "公出", "事假", "病假"]
                        type_idx = type_list.index(cur_leave_type) if cur_leave_type in type_list else 0
                        edit_type = st.selectbox("假別", type_list, index=type_idx, key=f"ed_l_type_{target_sch_id}")
                        edit_sd = st.date_input("開始休假日期", value=cur_sd_val, key=f"ed_l_sd_{target_sch_id}")
                    with c_e2:
                        min_led = edit_sd
                        valid_led = cur_ed_val if cur_ed_val >= min_led else min_led
                        edit_ed = st.date_input("結束休假日期", value=valid_led, min_value=min_led, key=f"ed_l_ed_{target_sch_id}")
                        edit_note = st.text_input("原因備註", value=cur_note_val, key=f"ed_l_note_{target_sch_id}")

                    st.divider()
                    col_btn_lsave, col_btn_ldel = st.columns([1, 1])

                    with col_btn_lsave:
                        if st.button("💾 儲存排休修改 (連動更新日曆)", key=f"btn_lsave_{target_sch_id}"):
                            conflict = False
                            c_rows = df_sch_all[
                                (df_sch_all["id"].astype(str) != target_sch_id) &
                                (df_sch_all["employee_name"].astype(str) != edit_emp) &
                                ~((df_sch_all["end_date"].astype(str) < str(edit_sd)) | (df_sch_all["start_date"].astype(str) > str(edit_ed)))
                            ]
                            if not c_rows.empty:
                                conflict = True
                                conflict_info = "、".join(c_rows["employee_name"].tolist())
                                st.error(f"⚠️ 無法修改至該日期！當日已有同仁排休：{conflict_info}。依規定每日僅限 1 人排休。")

                            if not conflict:
                                s_dt = f"{edit_sd} 08:00"
                                e_dt = f"{edit_ed} 17:00"
                                existing_cal_id = str(curr_sch.get("google_event_id", "")).strip()

                                summary = f"🏖️ [排休-{edit_type}] {edit_emp}"
                                desc = f"請假同仁：{edit_emp}\n假別：{edit_type}\n時間：{s_dt} 至 {e_dt}\n原因備註：{edit_note}"
                                synced, final_cal_id, _ = sync_event_to_google_calendar(
                                    summary, desc, str(edit_sd), str(edit_ed), "08:00", "17:00", existing_cal_id=existing_cal_id
                                )

                                df_sch_all.loc[df_sch_all["id"].astype(str) == target_sch_id, ["employee_name", "leave_type", "start_date", "end_date", "start_datetime", "end_datetime", "note", "google_event_id"]] = [
                                    edit_emp, edit_type, str(edit_sd), str(edit_ed), s_dt, e_dt, str(edit_note), str(final_cal_id)
                                ]
                                save_data("schedules", df_sch_all)
                                st.success("✅ 排休資料已成功修改，且 Google 日曆已即時連動更新！")
                                st.rerun()

                    with col_btn_ldel:
                        confirm_del_leave = st.checkbox("確認刪除此筆排休", key=f"chk_ldel_{target_sch_id}")
                        if st.button("🗑️ 刪除此排休 (連動移除日曆)", key=f"btn_ldel_{target_sch_id}"):
                            if not confirm_del_leave:
                                st.warning("⚠️ 請先勾選「確認刪除此筆排休」以防止誤按！")
                            else:
                                cal_id = str(curr_sch.get("google_event_id", "")).strip()
                                cal_deleted, cal_msg = delete_google_calendar_event(cal_id)

                                df_sch_all = df_sch_all[df_sch_all["id"].astype(str) != target_sch_id]
                                save_data("schedules", df_sch_all)

                                st.success(f"🗑️ 排休紀錄已成功刪除！{cal_msg}")
                                st.rerun()
                else:
                    st.info("目前沒有符合條件的排休紀錄可供編輯。")
            else:
                st.info("目前沒有尚未過期之休假紀錄。若欲查看已結束之請假，請勾選上方的「包含已過期的歷史休假紀錄」。")
        else:
            st.info("目前尚無任何同仁排休紀錄。")

    with tab_swap:
        st.subheader("臨時調班登記 (自動連動至 Google 日曆並提醒)")
        col_s1, col_s2 = st.columns(2)
        with col_s1:
            swap_d = st.date_input("調班日期", value=today_tw, key="swap_date")
            swap_emp = st.selectbox("調班同仁", CURRENT_EMPLOYEES, key="swap_emp")
        with col_s2:
            new_shift = st.selectbox("變更為班別", ["A班 (08:00-16:30)", "B班 (08:30-17:00)", "休假/不排班"])
            swap_reason = st.text_input("調班事由")

        if st.button("確認調班並同步日曆"):
            assigned = str(new_shift.split(" ")[0])
            s_t = "08:00" if "A" in assigned else "08:30"
            e_t = "16:30" if "A" in assigned else "17:00"

            summary = f"🔄 [調班] {swap_emp} -> {assigned}"
            desc = f"調班同仁：{swap_emp}\n變更為：{assigned}\n日期：{swap_d}\n事由：{swap_reason}"
            synced, cal_id, _ = sync_event_to_google_calendar(
                summary, desc, str(swap_d), str(swap_d), s_t, e_t
            )

            df_swaps = load_data("shift_swaps", SWAP_COLS)
            if not df_swaps.empty:
                df_swaps = df_swaps[~((df_swaps["swap_date"].astype(str) == str(swap_d)) & (df_swaps["employee_name"].astype(str) == str(swap_emp)))]
            valid_ids = pd.to_numeric(df_swaps["id"], errors="coerce").dropna()
            new_id = int(valid_ids.max() + 1) if not valid_ids.empty else 1
            new_row = pd.DataFrame([{
                "id": str(new_id), "swap_date": str(swap_d), "employee_name": str(swap_emp),
                "assigned_shift": assigned, "reason": str(swap_reason),
                "google_event_id": str(cal_id)
            }])
            df_swaps = pd.concat([df_swaps, new_row], ignore_index=True)
            save_data("shift_swaps", df_swaps)
            st.success(f"✅ {swap_d} {swap_emp} 已成功調整為 {assigned}，並已同步至 Google 日曆！")
            st.rerun()

    with tab_schedule_view:
        st.subheader("查詢當日實際班表與提醒")
        check_date = st.date_input("選擇欲查詢日期", value=today_tw)
        daily_shifts = get_daily_roster(str(check_date))

        df_sch_check = load_data("schedules", SCHEDULE_COLS)
        today_leaves = df_sch_check[
            (df_sch_check["start_date"].astype(str) <= str(check_date)) &
            (df_sch_check["end_date"].astype(str) >= str(check_date))
        ]
        if not today_leaves.empty:
            for _, lv in today_leaves.iterrows():
                st.warning(f"🏖️ 休假提醒：**{lv['employee_name']}** 今日請【{lv['leave_type']}假】 (原因: {lv['note']})")

        df_sw_check = load_data("shift_swaps", SWAP_COLS)
        today_swaps = df_sw_check[df_sw_check["swap_date"].astype(str) == str(check_date)] if not df_sw_check.empty else pd.DataFrame()
        if not today_swaps.empty:
            for _, sw in today_swaps.iterrows():
                st.info(f"🔄 調班提醒：**{sw['employee_name']}** 今日臨時調整為【{sw['assigned_shift']}】 (原因: {sw['reason']})")

        col_a, col_b = st.columns(2)
        with col_a:
            st.markdown("#### 🅰️ A班 (08:00 - 16:30)")
            a_members = [k for k, v in daily_shifts.items() if "A班" in v]
            st.write("、".join(a_members) if a_members else "無")
        with col_b:
            st.markdown("#### 🅱️ B班 (08:30 - 17:00)")
            b_members = [k for k, v in daily_shifts.items() if "B班" in v]
            st.write("、".join(b_members) if b_members else "無")

# ==================== 模組 4: 工作行事登記 ====================
elif menu == "📌 工作行事登記":
    st.header("📌 工作行事管理 (雙向同步 Google 日曆：含雲端 Excel 年度計畫)")
    today_tw = get_tw_today()

    with st.expander("🔄 Google 日曆雙向同步工具箱 (點此展開)"):
        st.write("可手動執行「反向拉取手機日曆異動」或「全面推送系統與 Excel 年度計畫至手機日曆」：")
        col_b1, col_b2, col_b3 = st.columns([1.2, 1.4, 2])
        with col_b1:
            if st.button("📲 從 Google 日曆拉取手機異動"):
                with st.spinner("正在檢查手機 Google 日曆的新增、修改與刪除..."):
                    ok_p, msg_p = pull_from_google_calendar()
                if ok_p:
                    st.success(msg_p)
                else:
                    st.error(msg_p)
        with col_b2:
            if st.button("🚀 全面同步系統 + Excel 至 Google 日曆"):
                with st.spinner("正在逐筆寫入 Google 日曆中，請稍候..."):
                    succ, fail, b_msg = batch_sync_all_to_google_calendar()
                if succ > 0:
                    st.success(f"🎉 同步成功！{b_msg} (失敗 {fail} 筆)")
                else:
                    st.warning(f"提示：{b_msg} (成功 {succ} 筆, 失敗 {fail} 筆)")
        with col_b3:
            st.caption("註：年度計畫透過 `annual_plan_sync_map` 追蹤，重複點擊不會產生重複事件；若單次新增筆數多，可多按一次完成剩餘批次。")

    tab_act_add, tab_act_manage, tab_act_annual = st.tabs([
        "➕ 新增工作行事",
        "✏️ 編輯與刪除既有行事",
        "📗 116年度工作計畫連動明細"
    ])

    with tab_act_add:
        col_e1, col_e2 = st.columns([1, 2])
        with col_e1:
            st.subheader("填寫工作行事")
            event_s_date = st.date_input("開始日期", value=today_tw, key="we_s_date")
            event_e_date = st.date_input("結束日期", min_value=event_s_date, value=event_s_date, key="we_e_date")
            t_col1, t_col2 = st.columns(2)
            with t_col1:
                event_s_time = st.time_input("開始時間", value=time(9, 0), key="we_s_time")
            with t_col2:
                event_e_time = st.time_input("結束時間", value=time(10, 0), key="we_e_time")

            event_title = st.text_input("事項/活動標題", key="we_title")
            event_pic = st.selectbox("負責人", EVENT_RESPONSIBLES, key="we_pic")
            event_desc = st.text_area("內容說明 (選填)", key="we_desc")

            if st.button("新增工作行事"):
                if not str(event_title).strip():
                    st.warning("請填寫活動/事項標題。")
                elif event_s_date == event_e_date and event_s_time >= event_e_time:
                    st.error("同一天活動的結束時間必須晚於開始時間！")
                else:
                    s_t_str = event_s_time.strftime("%H:%M")
                    e_t_str = event_e_time.strftime("%H:%M")

                    summary = f"💼 [{event_pic}] {event_title.strip()}"
                    desc = f"負責人：{event_pic}\n內容說明：{event_desc.strip()}"
                    synced, cal_id, sync_msg = sync_event_to_google_calendar(
                        summary, desc, str(event_s_date), str(event_e_date),
                        s_t_str, e_t_str
                    )

                    df_w = load_data("work_events", WORK_EVENT_COLS)
                    valid_ids = pd.to_numeric(df_w["id"], errors="coerce").dropna()
                    new_id = int(valid_ids.max() + 1) if not valid_ids.empty else 1
                    new_row = pd.DataFrame([{
                        "id": str(new_id), "start_date": str(event_s_date), "end_date": str(event_e_date),
                        "start_time": s_t_str, "end_time": e_t_str,
                        "title": str(event_title).strip(), "person_in_charge": str(event_pic), "description": str(event_desc).strip(),
                        "google_event_id": str(cal_id)
                    }])
                    df_w = pd.concat([df_w, new_row], ignore_index=True)
                    save_data("work_events", df_w)

                    if synced:
                        st.success(f"✅ 工作行事登記成功！時間：{s_t_str}~{e_t_str}，已全自動同步至手機 Google 日曆！")
                    else:
                        st.warning(f"⚠️ 行事已登記，但日曆自動同步提示：{sync_msg}")
                    st.rerun()

        with col_e2:
            st.subheader("📋 最新工作行事清單")
            df_w = load_data("work_events", WORK_EVENT_COLS)
            disp_cols = ["id", "start_date", "end_date", "start_time", "end_time", "person_in_charge", "title", "description"]
            if not df_w.empty:
                st.dataframe(df_w[disp_cols].tail(30).iloc[::-1], width="stretch")
            else:
                st.info("目前尚無任何工作行事紀錄。")

    with tab_act_manage:
        st.subheader("✏️ 編輯或刪除工作行事 (操作一站搞定，連動更新/刪除手機日曆)")

        df_w_all = load_data("work_events", WORK_EVENT_COLS)
        show_expired = st.checkbox("🔍 包含已過期的歷史行程 (預設只顯示今天及未來的行事)", value=False, key="chk_show_expired")

        if not df_w_all.empty and len(df_w_all) > 0:
            if not show_expired:
                df_w_valid = df_w_all[df_w_all["end_date"].astype(str) >= str(today_tw)]
            else:
                df_w_valid = df_w_all

            if not df_w_valid.empty and len(df_w_valid) > 0:
                w_options = {}
                for _, r in df_w_valid.iterrows():
                    r_title = str(r.get("title", "")).strip()
                    if not r_title:
                        continue
                    r_id = str(r["id"])
                    r_pic = str(r.get("person_in_charge", "全體"))
                    r_sd = str(r.get("start_date", ""))
                    r_ed = str(r.get("end_date", ""))
                    r_st = parse_and_normalize_time(r.get("start_time"), "09:00")
                    r_et = parse_and_normalize_time(r.get("end_time"), "10:00")

                    date_range_str = f"{r_sd} {r_st}~{r_et}" if r_sd == r_ed else f"{r_sd}~{r_ed} {r_st}~{r_et}"
                    label = f"編號 {r_id} | [{r_pic}] {r_title} ({date_range_str})"
                    w_options[label] = r_id

                if w_options:
                    w_choice = st.selectbox("請選擇欲處理的工作事項", list(w_options.keys()), key="sel_manage_work")
                    target_w_id = w_options[w_choice]
                    w_curr = df_w_all[df_w_all["id"].astype(str) == target_w_id].iloc[0]

                    cur_title_val = str(w_curr.get("title", ""))
                    cur_pic_val = str(w_curr.get("person_in_charge", "全體"))
                    try:
                        cur_wsd_val = datetime.strptime(str(w_curr.get("start_date", "")).strip(), "%Y-%m-%d").date()
                    except Exception:
                        cur_wsd_val = today_tw
                    try:
                        cur_wed_val = datetime.strptime(str(w_curr.get("end_date", "")).strip(), "%Y-%m-%d").date()
                    except Exception:
                        cur_wed_val = cur_wsd_val
                    try:
                        cur_wst_str = parse_and_normalize_time(w_curr.get("start_time"), "09:00")
                        cur_wst_val = datetime.strptime(cur_wst_str, "%H:%M").time()
                    except Exception:
                        cur_wst_val = time(9, 0)
                    try:
                        cur_wet_str = parse_and_normalize_time(w_curr.get("end_time"), "10:00")
                        cur_wet_val = datetime.strptime(cur_wet_str, "%H:%M").time()
                    except Exception:
                        cur_wet_val = time(10, 0)
                    cur_desc_val = str(w_curr.get("description", ""))

                    ew_col1, ew_col2 = st.columns(2)
                    with ew_col1:
                        new_w_title = st.text_input("活動/事項標題", value=cur_title_val, key=f"ew_title_{target_w_id}")
                        pic_idx = EVENT_RESPONSIBLES.index(cur_pic_val) if cur_pic_val in EVENT_RESPONSIBLES else 0
                        new_w_pic = st.selectbox("負責人", EVENT_RESPONSIBLES, index=pic_idx, key=f"ew_pic_{target_w_id}")
                        new_w_sd = st.date_input("開始日期", value=cur_wsd_val, key=f"ew_sd_{target_w_id}")
                        new_w_st = st.time_input("開始時間", value=cur_wst_val, key=f"ew_st_{target_w_id}")
                    with ew_col2:
                        min_ed = new_w_sd
                        valid_wed = cur_wed_val if cur_wed_val >= min_ed else min_ed
                        new_w_ed = st.date_input("結束日期", value=valid_wed, min_value=min_ed, key=f"ew_ed_{target_w_id}")
                        new_w_et = st.time_input("結束時間", value=cur_wet_val, key=f"ew_et_{target_w_id}")
                        new_w_desc = st.text_area("內容說明", value=cur_desc_val, key=f"ew_desc_{target_w_id}")

                    st.divider()
                    col_btn_save, col_btn_del = st.columns([1, 1])

                    with col_btn_save:
                        if st.button("💾 儲存修改 (連動更新日曆)", key=f"btn_save_{target_w_id}"):
                            existing_cal_id = str(w_curr.get("google_event_id", "")).strip()
                            s_t_norm = new_w_st.strftime("%H:%M")
                            e_t_norm = new_w_et.strftime("%H:%M")

                            summary = f"💼 [{new_w_pic}] {new_w_title.strip()}"
                            desc = f"負責人：{new_w_pic}\n內容說明：{new_w_desc.strip()}"
                            synced, final_cal_id, sync_msg = sync_event_to_google_calendar(
                                summary, desc, str(new_w_sd), str(new_w_ed),
                                s_t_norm, e_t_norm,
                                existing_cal_id=existing_cal_id
                            )

                            df_w_all.loc[df_w_all["id"].astype(str) == target_w_id, ["title", "person_in_charge", "start_date", "end_date", "start_time", "end_time", "description", "google_event_id"]] = [
                                str(new_w_title).strip(), str(new_w_pic), str(new_w_sd), str(new_w_ed), s_t_norm, e_t_norm, str(new_w_desc).strip(), str(final_cal_id)
                            ]
                            save_data("work_events", df_w_all)

                            if synced:
                                st.success(f"✅ 工作行事已成功儲存！時間：{s_t_norm}~{e_t_norm}，且手機 Google 日曆已連動更新！")
                            else:
                                st.warning(f"⚠️ 資料已儲存，但日曆連動修改提示：{sync_msg}")
                            st.rerun()

                    with col_btn_del:
                        confirm_del = st.checkbox("確認刪除此事項", key=f"chk_del_{target_w_id}")
                        if st.button("🗑️ 刪除此行程 (連動移除日曆)", key=f"btn_del_{target_w_id}"):
                            if not confirm_del:
                                st.warning("⚠️ 請先勾選「確認刪除此事項」以防止誤按！")
                            else:
                                cal_id = str(w_curr.get("google_event_id", "")).strip()
                                cal_deleted, cal_msg = delete_google_calendar_event(cal_id)

                                df_w_all = df_w_all[df_w_all["id"].astype(str) != target_w_id]
                                save_data("work_events", df_w_all)

                                st.success(f"🗑️ 工作行事已成功刪除！{cal_msg}")
                                st.rerun()
                else:
                    st.info("目前沒有符合條件的工作行事可供編輯。")
            else:
                st.info("目前沒有尚未過期之工作行事。若欲查看已結束之行程，請勾選上方的「包含已過期的歷史行程」。")
        else:
            st.info("目前尚無任何工作行事紀錄。")

    with tab_act_annual:
        st.subheader("📗 116年年度工作計畫行事（雲端 Excel 即時連動）")
        st.caption("資料自動同步自《116年年度工作計畫行事》試算表，並自動記錄已同步至 Google 日曆的 ID，重複點擊不會產生重複事件。")

        col_a1, col_a2, col_a3 = st.columns([1, 1, 2])
        with col_a1:
            ann_month = st.selectbox("篩選月份", ["全部月份"] + [f"{m:02d}月" for m in range(1, 13)], key="ann_filter_m")
        with col_a2:
            ann_grp = st.selectbox("篩選組別", ["全部組別", "行政組", "教保組"], key="ann_filter_g")
        with col_a3:
            if st.button("🔄 立即重新抓取雲端年度計畫"):
                st.cache_data.clear()
                st.rerun()

        if not df_annual_plan.empty:
            df_ann_view = df_annual_plan.copy()
            if ann_month != "全部月份":
                m_num = ann_month.replace("月", "")
                df_ann_view = df_ann_view[df_ann_view["活動日期"].str.slice(5, 7) == m_num]
            if ann_grp != "全部組別":
                df_ann_view = df_ann_view[df_ann_view["組別"].str.contains(ann_grp.replace("組", ""), na=False)]

            st.dataframe(df_ann_view[["活動日期", "活動時間", "組別", "業務類別", "工作項目", "主責人員", "協助人員", "來源分頁"]], width="stretch")

            st.divider()
            st.markdown("#### 📲 將雲端 Excel 年度計畫智慧同步至 Google 日曆")
            st.caption("說明：自動比對新增與異動項目（已同步過且未變更者會自動跳過，改過日期或時間者會直接更新原日曆活動）。")
            m_filter_code = "ALL" if ann_month == "全部月份" else ann_month.replace("月", "")
            btn_label = "📤 智慧同步【全年度】Excel 計畫至 Google 日曆" if m_filter_code == "ALL" else f"📤 智慧同步【{ann_month}】Excel 計畫至 Google 日曆"
            if st.button(btn_label, key="btn_push_annual_cal"):
                with st.spinner("正在智慧比對並寫入 Google 日曆，請稍候..."):
                    _, _, _, sync_res_msg = sync_annual_plan_to_google_calendar(target_month_filter=m_filter_code, max_writes=100)
                st.success(f"✅ {sync_res_msg}")
        else:
            st.warning("⚠️ 無法讀取《116年年度工作計畫行事》試算表，請確認已將服務帳號信箱加入該試算表的共用權限。")

# ==================== 模組 5: 3C產品借用申請 ====================
elif menu == "📱 3C產品借用申請":
    st.header("📱 3C產品借用申請與狀況登記")
    today_tw = get_tw_today()
    tab_dev_add, tab_dev_edit = st.tabs(["➕ 登記借用", "✏️ 修改借用紀錄"])

    with tab_dev_add:
        col_b1, col_b2 = st.columns([1, 2])
        with col_b1:
            borrow_item = st.selectbox("借用申請物品", DEVICES, key="borrow_item")
            borrow_applicant = st.selectbox("申請人", CURRENT_EMPLOYEES, key="borrow_app")
            borrow_date = st.date_input("借用日期", value=today_tw, key="borrow_d")
            col_bt1, col_bt2 = st.columns(2)
            with col_bt1:
                borrow_s_time = st.time_input("借用開始時間", value=time(9, 0), key="borrow_st")
            with col_bt2:
                borrow_e_time = st.time_input("預計結束時間", value=time(17, 0), key="borrow_et")

            borrow_condition = st.radio("借用狀況檢查", ["良好", "故障"], horizontal=True, key="borrow_cond")
            fault_description = st.text_area("⚠️ 故障說明", key="dev_f_desc") if borrow_condition == "故障" else ""

            if st.button("送出借用申請"):
                if borrow_s_time >= borrow_e_time:
                    st.error("結束時間必須晚於開始時間！")
                elif borrow_condition == "故障" and not fault_description.strip():
                    st.warning("狀況為故障時，請務必填寫故障說明！")
                else:
                    df_b = load_data("device_borrows", ["id", "device_name", "applicant", "borrow_date", "start_time", "end_time", "condition", "fault_desc", "created_at"])
                    valid_ids = pd.to_numeric(df_b["id"], errors="coerce").dropna()
                    new_id = int(valid_ids.max() + 1) if not valid_ids.empty else 1
                    new_row = pd.DataFrame([{
                        "id": str(new_id), "device_name": borrow_item, "applicant": borrow_applicant,
                        "borrow_date": str(borrow_date), "start_time": borrow_s_time.strftime("%H:%M"),
                        "end_time": borrow_e_time.strftime("%H:%M"), "condition": borrow_condition,
                        "fault_desc": str(fault_description), "created_at": get_tw_now_str()
                    }])
                    df_b = pd.concat([df_b, new_row], ignore_index=True)
                    save_data("device_borrows", df_b)
                    st.success(f"{borrow_applicant} 借用 {borrow_item} 登記成功！")
                    st.rerun()

        with col_b2:
            df_b = load_data("device_borrows", ["id", "borrow_date", "applicant", "device_name", "start_time", "end_time", "condition", "fault_desc"])
            st.dataframe(df_b.tail(30).iloc[::-1], width="stretch")

    with tab_dev_edit:
        df_b = load_data("device_borrows", ["id", "device_name", "applicant", "borrow_date", "start_time", "end_time", "condition", "fault_desc"])
        if not df_b.empty and len(df_b) > 0:
            b_opts = {
                f"編號 {r['id']} | {r['applicant']} 借用 {r['device_name']} ({r['borrow_date']})": str(r['id'])
                for _, r in df_b.iterrows() if str(r['applicant']).strip()
            }
            if b_opts:
                b_choice = st.selectbox("請選擇欲修改的借用紀錄", list(b_opts.keys()))
                target_b_id = b_opts[b_choice]
                b_curr = df_b[df_b["id"].astype(str) == target_b_id].iloc[0]

                eb_col1, eb_col2 = st.columns(2)
                with eb_col1:
                    ed_item = st.selectbox("借用物品", DEVICES, index=DEVICES.index(b_curr["device_name"]) if b_curr["device_name"] in DEVICES else 0, key="ed_b_item")
                    ed_app = st.selectbox("申請同仁", CURRENT_EMPLOYEES, index=CURRENT_EMPLOYEES.index(b_curr["applicant"]) if b_curr["applicant"] in CURRENT_EMPLOYEES else 0, key="ed_b_app")
                    try:
                        cur_bd = datetime.strptime(str(b_curr["borrow_date"]).strip(), "%Y-%m-%d").date()
                    except Exception:
                        cur_bd = today_tw
                    ed_bd = st.date_input("借用日期", value=cur_bd, key="ed_b_date")
                with eb_col2:
                    try:
                        cur_st = datetime.strptime(str(b_curr["start_time"]).strip(), "%H:%M").time()
                    except Exception:
                        cur_st = time(9, 0)
                    ed_st = st.time_input("開始時間", value=cur_st, key="ed_b_st")
                    try:
                        cur_et = datetime.strptime(str(b_curr["end_time"]).strip(), "%H:%M").time()
                    except Exception:
                        cur_et = time(17, 0)
                    ed_et = st.time_input("結束時間", value=cur_et, key="ed_b_et")
                    ed_cond = st.radio("設備狀態", ["良好", "故障"], index=0 if b_curr["condition"] == "良好" else 1, horizontal=True, key="ed_b_cond")
                    ed_fault = st.text_area("故障說明", value=str(b_curr["fault_desc"]), key="ed_b_fault")

                if st.button("儲存借用修改", key="btn_save_edit_device"):
                    df_b.loc[df_b["id"].astype(str) == target_b_id, ["device_name", "applicant", "borrow_date", "start_time", "end_time", "condition", "fault_desc"]] = [
                        ed_item, ed_app, str(ed_bd), ed_st.strftime("%H:%M"), ed_et.strftime("%H:%M"), ed_cond, str(ed_fault)
                    ]
                    save_data("device_borrows", df_b)
                    st.success("3C 借用紀錄已成功更新！")
                    st.rerun()
            else:
                st.info("目前尚無有效的 3C 借用紀錄可供修改。")
        else:
            st.info("目前尚無 3C 借用紀錄可供修改。")

# ==================== 模組 6: 影印輸出登記 ====================
elif menu == "🖨️ 影印輸出登記":
    st.header("🖨️ 影印輸出登記與報表統計")
    today_tw = get_tw_today()
    tab_p_reg, tab_p_range = st.tabs(["📝 影印登記", "📊 自訂日期區間統計與匯出"])

    with tab_p_reg:
        with st.form("print_form"):
            col_p1, col_p2 = st.columns(2)
            with col_p1:
                p_user = st.selectbox("登記人姓名", CURRENT_EMPLOYEES)
                p_date = st.date_input("影印日期", value=today_tw)
                p_pages = st.number_input("輸出張數", min_value=1, value=1, step=1)
            with col_p2:
                p_type = st.selectbox("色彩規格", ["黑白", "彩色"])
                p_purpose = st.text_input("輸出用途")
            submit_print = st.form_submit_button("登記輸出")

            if submit_print:
                df_p = load_data("print_logs", ["log_date", "user_name", "pages", "print_type", "purpose"])
                new_p = pd.DataFrame([{"log_date": str(p_date), "user_name": str(p_user), "pages": str(p_pages), "print_type": str(p_type), "purpose": str(p_purpose)}])
                df_p = pd.concat([df_p, new_p], ignore_index=True)
                save_data("print_logs", df_p)
                st.success("影印紀錄已送出！切換頁面資料將安全留存。")
                st.rerun()

        st.divider()
        st.subheader("📋 最新影印登記明細 (最近 20 筆)")
        df_p = load_data("print_logs", ["log_date", "user_name", "pages", "print_type", "purpose"])
        st.dataframe(df_p.tail(20).iloc[::-1], width="stretch")

    with tab_p_range:
        st.subheader("📊 自行填寫計算日期範圍與輸出報表")
        st.write("可自行指定任意起始與結束日期（例如專案期間、單週或跨月份），系統將自動彙總計算該區間的影印張數：")

        default_start = today_tw.replace(day=1)
        default_end = today_tw

        col_dr1, col_dr2 = st.columns(2)
        with col_dr1:
            custom_s_date = st.date_input("📅 計算起始日期", value=default_start, key="custom_p_sdate")
        with col_dr2:
            custom_e_date = st.date_input("📅 計算結束日期", value=default_end, min_value=custom_s_date, key="custom_p_edate")

        df_all_prints = load_data("print_logs", ["log_date", "user_name", "pages", "print_type", "purpose"])
        if not df_all_prints.empty:
            df_all_prints["pages_num"] = pd.to_numeric(df_all_prints["pages"], errors="coerce").fillna(0).astype(int)
            df_filtered = df_all_prints[
                (df_all_prints["log_date"].astype(str) >= str(custom_s_date)) &
                (df_all_prints["log_date"].astype(str) <= str(custom_e_date))
            ].copy()
        else:
            df_filtered = pd.DataFrame()

        st.divider()

        if not df_filtered.empty:
            summary_p = df_filtered.groupby(["user_name", "print_type"])["pages_num"].sum().unstack(fill_value=0)
            for c in ["黑白", "彩色"]:
                if c not in summary_p.columns:
                    summary_p[c] = 0
            summary_p["個人合計"] = summary_p["黑白"] + summary_p["彩色"]
            summary_p = summary_p.reset_index().rename(columns={"user_name": "同仁姓名"})

            total_bw = summary_p["黑白"].sum()
            total_color = summary_p["彩色"].sum()
            total_all = summary_p["個人合計"].sum()

            m1, m2, m3 = st.columns(3)
            m1.metric("區間黑白總印量", f"{total_bw} 張")
            m2.metric("區間彩色總印量", f"{total_color} 張")
            m3.metric("區間總計輸出", f"{total_all} 張")

            st.markdown(f"#### 👤 同仁個別印量總計 (`{custom_s_date}` 至 `{custom_e_date}`)")
            st.dataframe(summary_p, width="stretch")

            st.markdown("#### 📄 該區間影印明細流水帳")
            disp_detail = df_filtered[["log_date", "user_name", "pages", "print_type", "purpose"]].rename(
                columns={"log_date": "影印日期", "user_name": "登記人", "pages": "張數", "print_type": "色彩規格", "purpose": "用途"}
            )
            st.dataframe(disp_detail, width="stretch")

            p_excel_buf = io.BytesIO()
            with pd.ExcelWriter(p_excel_buf, engine="openpyxl") as p_writer:
                summary_p.to_excel(p_writer, sheet_name="同仁影印統計彙總", index=False)
                disp_detail.to_excel(p_writer, sheet_name="影印明細流水帳", index=False)

            col_pd1, col_pd2 = st.columns(2)
            with col_pd1:
                st.download_button(
                    label=f"📥 下載 [{custom_s_date}至{custom_e_date}] 影印 Excel 報表",
                    data=p_excel_buf.getvalue(),
                    file_name=f"{custom_s_date}至{custom_e_date}_公司影印報表.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            with col_pd2:
                st.download_button(
                    label=f"📥 下載 [{custom_s_date}至{custom_e_date}] 影印統計 CSV",
                    data=summary_p.to_csv(index=False).encode("utf-8-sig"),
                    file_name=f"{custom_s_date}至{custom_e_date}_影印統計.csv",
                    mime="text/csv",
                )
        else:
            st.info(f"💡 在 `{custom_s_date}` 至 `{custom_e_date}` 區間內，目前尚無任何影印登記紀錄。")

# ==================== 模組 7: 物資出入庫管理 ====================
elif menu == "📦 物資出入庫管理":
    st.header("📦 物資申請出庫與採購入庫")
    today_tw = get_tw_today()
    df_supplies = load_data("supplies", ["item_name", "stock"])
    if df_supplies.empty:
        df_supplies = pd.DataFrame([{"item_name": name, "stock": "0"} for name in DEFAULT_SUPPLIES])
        save_data("supplies", df_supplies)

    items = [x for x in df_supplies["item_name"].astype(str).tolist() if x.strip()]

    tab_out, tab_in = st.tabs(["📤 領用出庫", "📥 採購入庫"])

    with tab_out:
        col_o1, col_o2 = st.columns(2)
        with col_o1:
            applicant = st.selectbox("領用人", CURRENT_EMPLOYEES, key="mat_out_user")
            out_item = st.selectbox("物資品項", items if items else DEFAULT_SUPPLIES, key="mat_out_item")
        with col_o2:
            out_qty = st.number_input("領用數量", min_value=1, value=1, step=1, key="mat_out_q")
            out_d = st.date_input("領用日期", value=today_tw)

        if st.button("確認出庫", key="btn_mat_out"):
            cur_rows = df_supplies[df_supplies["item_name"].astype(str) == out_item]
            cur_stock = int(cur_rows["stock"].values[0]) if not cur_rows.empty and str(cur_rows["stock"].values[0]).isdigit() else 0
            if cur_stock >= out_qty:
                df_supplies.loc[df_supplies["item_name"].astype(str) == out_item, "stock"] = str(cur_stock - out_qty)
                save_data("supplies", df_supplies)

                df_logs = load_data("inventory_logs", ["log_date", "log_type", "handler", "item_name", "quantity"])
                new_log = pd.DataFrame([{"log_date": str(out_d), "log_type": "領用出庫", "handler": str(applicant), "item_name": str(out_item), "quantity": str(out_qty)}])
                df_logs = pd.concat([df_logs, new_log], ignore_index=True)
                save_data("inventory_logs", df_logs)

                st.success(f"出庫成功！{out_item} 剩餘庫存：{cur_stock - out_qty}")
                st.rerun()
            else:
                st.error(f"庫存不足！{out_item} 目前僅剩 {cur_stock}")

    with tab_in:
        col_i1, col_i2 = st.columns(2)
        with col_i1:
            buyer = st.selectbox("入庫人", CURRENT_EMPLOYEES, key="mat_in_user")
            in_item = st.selectbox("入庫品項", items if items else DEFAULT_SUPPLIES, key="mat_in_item")
        with col_i2:
            in_qty = st.number_input("採購進貨數量", min_value=1, value=1, step=1, key="mat_in_q")
            in_d = st.date_input("入庫日期", value=today_tw)

        if st.button("確認入庫", key="btn_mat_in"):
            cur_rows = df_supplies[df_supplies["item_name"].astype(str) == in_item]
            cur_stock = int(cur_rows["stock"].values[0]) if not cur_rows.empty and str(cur_rows["stock"].values[0]).isdigit() else 0
            df_supplies.loc[df_supplies["item_name"].astype(str) == in_item, "stock"] = str(cur_stock + in_qty)
            save_data("supplies", df_supplies)

            df_logs = load_data("inventory_logs", ["log_date", "log_type", "handler", "item_name", "quantity"])
            new_log = pd.DataFrame([{"log_date": str(in_d), "log_type": "採購入庫", "handler": str(buyer), "item_name": str(in_item), "quantity": str(in_qty)}])
            df_logs = pd.concat([df_logs, new_log], ignore_index=True)
            save_data("inventory_logs", df_logs)

            st.success(f"入庫成功！{in_item} 增加 {in_qty}")
            st.rerun()

    st.divider()
    c_st1, c_st2 = st.columns(2)
    with c_st1:
        st.subheader("現有庫存總覽")
        st.dataframe(df_supplies, width="stretch")
    with c_st2:
        st.subheader("最近出入庫歷程")
        df_logs = load_data("inventory_logs", ["log_date", "log_type", "handler", "item_name", "quantity"])
        st.dataframe(df_logs.tail(10).iloc[::-1], width="stretch")
