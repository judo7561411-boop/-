import base64
import calendar as py_calendar
from datetime import date, datetime, time, timezone, timedelta
import io
import json
import sqlite3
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

# 預設外部雲端年度工作計畫試算表網址 (可於 st.secrets["external_calendar_url"] 覆寫)
DEFAULT_EXTERNAL_PLAN_URL = "https://docs.google.com/spreadsheets/d/1LBhhFWl7XvQ5aozkOjaKmjnRW-fHm8hZbLvEK9lPj_U/edit"

LOCAL_DB = "backup_storage.db"
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/calendar"
]

# 台灣標準時區 (UTC+8)
TAIWAN_TZ = timezone(timedelta(hours=8))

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
def get_gspread_client():
    try:
        creds = get_credentials()
        if not creds or "spreadsheet_url" not in st.secrets:
            return None
        client = gspread.authorize(creds)
        sheet = client.open_by_url(str(st.secrets["spreadsheet_url"]).strip().strip('"').strip("'"))
        return sheet
