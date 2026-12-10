from datetime import datetime
import hashlib
import html
import io
import os
import re
import smtplib
import time
import pandas as pd
from pypdf import PdfReader
import requests
from requests.exceptions import ReadTimeout, RequestException
import streamlit as st
from weasyprint import HTML as WeasyHTML

st.set_page_config(
    page_title="بوابة الإدارة والكنترول — Admin & Audit",
    layout="wide",
)


def get_secret(key: str, default: str = "") -> str:
  try:
    if key in st.secrets:
      return str(st.secrets[key]).strip()
  except Exception:
    pass
  return str(os.environ.get(key, default)).strip()


def clean_id(val) -> str:
  if val is None or pd.isna(val):
    return ""
  s = str(val).strip()
  return re.sub(r"\.0$", "", s).strip()


def normalize_name(name: str) -> str:
  if name is None or pd.isna(name):
    return ""
  return " ".join(str(name).lower().split())


def normalize_code(code: str) -> str:
  if code is None or pd.isna(code):
    return ""
  return re.sub(r"\s+", "", str(code).upper().strip())


def format_code_spaced(code: str) -> str:
  c = normalize_code(code)
  m = re.match(r"^([A-Z]{2,6})(\d{2,4}[A-Z]?)$", c)
  if m:
    return f"{m.group(1)} {m.group(2)}"
  return c


def normalize_lab_token(lab: str) -> str:
  if lab is None or pd.isna(lab):
    return ""
  s = str(lab).strip().upper()
  s = re.sub(
      r"^(LAB|SUB\s*GROUP|SUBGROUP|SUB\s*GRP|SUBGRP|GROUP|GRP|SECTION)\s*[:\-]?\s*",
      "",
      s,
  )
  return " ".join(s.split())


def _pick_col(
    df: pd.DataFrame, candidates: list, fallback_idx: int = None
) -> str:
  if df is None or df.empty:
    return ""
  lower_map = {str(c).strip().lower(): c for c in df.columns}
  for cand in candidates:
    key = cand.strip().lower()
    if key in lower_map:
      return lower_map[key]
  if fallback_idx is not None and 0 <= fallback_idx < len(df.columns):
    return df.columns[fallback_idx]
  return ""


def _bytes_sig(data: bytes) -> str:
  return hashlib.md5(data).hexdigest()


# ---------------- Google Sheets API ----------------


def call_sheet_api(
    action: str, sheet_name: str, rows=None, timeout: int = 35, retries: int = 1
) -> dict:
  url = get_secret("apps_script_url")
  token = get_secret("apps_script_token")
  if not url or not token:
    st.error(
        "بيانات الربط (apps_script_url / apps_script_token) غير موجودة في"
        " Secrets."
    )
    st.stop()

  payload = {"token": token, "action": action, "sheet": sheet_name}
  if rows is not None:
    payload["rows"] = rows

  for attempt in range(retries + 1):
    try:
      resp = requests.post(url, json=payload, timeout=timeout)
      resp.raise_for_status()
      data = resp.json()
      if data.get("status") != "ok":
        st.error(f"رد السيرفر ({sheet_name}): {data}")
        st.stop()
      return data
    except ReadTimeout:
      if attempt < retries:
        time.sleep(1.0)
        continue
      st.warning(
          f"استجابة Google Apps Script تأخرت لـ ({sheet_name}). اضغط (🔄 تحديث"
          " من Sheets)."
      )
      st.stop()
    except RequestException as e:
      st.error(f"تعذر الاتصال بـ Google Sheets ({sheet_name}): {e}")
      st.stop()


@st.cache_data(ttl=900, show_spinner=False)
def _cached_get_all(sheet_name: str) -> list:
  res = call_sheet_api("get_all", sheet_name, timeout=35, retries=1)
  return res.get("records", [])


def load_df(sheet_name: str) -> pd.DataFrame:
  try:
    records = _cached_get_all(sheet_name)
    return pd.DataFrame(records)
  except Exception:
    return pd.DataFrame()


def replace_sheet(sheet_name: str, rows: list):
  clean_rows = []
  for r in rows:
    clean_rows.append([
        ""
        if pd.isna(cell)
        else (
            cell.strftime("%Y-%m-%d %H:%M:%S")
            if hasattr(cell, "strftime")
            else str(cell)
        )
        for cell in r
    ])
  call_sheet_api("replace_all", sheet_name, rows=clean_rows, timeout=75, retries=1)
  _cached_get_all.clear()


# ---------------- Pinned Files Persistence (Across Sessions) ----------------

PINNED_META_HEADERS = [
    "Slot_Key",
    "File_Name",
    "Uploaded_At",
    "Rows_Count",
    "Students_Count",
]

ADVISORS_SHEET_HEADERS = [
    "Student_ID",
    "Student_Name",
    "Advisor_Name",
]

ACTUAL_REG_HEADERS = [
    "Source_File",
    "Sheet",
    "Advisor_Name",
    "Student_ID",
    "Student_Name",
    "Course_Code",
    "Course_Name",
    "Actual_Grp",
    "Actual_SubGrp",
    "Reg_Date",
]


def load_pinned_meta(force_reload: bool = False) -> dict:
  if not force_reload and "pinned_meta_state" in st.session_state:
    return dict(st.session_state.pinned_meta_state)

  df = load_df("Pinned_Files")
  meta = {}
  if df is not None and not df.empty and "Slot_Key" in df.columns:
    for _, r in df.iterrows():
      k = str(r.get("Slot_Key", "")).strip()
      if k:
        meta[k] = {
            "File_Name": str(r.get("File_Name", "")).strip(),
            "Uploaded_At": str(r.get("Uploaded_At", "")).strip(),
            "Rows_Count": str(r.get("Rows_Count", "")).strip(),
            "Students_Count": str(r.get("Students_Count", "")).strip(),
        }
  st.session_state.pinned_meta_state = dict(meta)
  return meta


def set_pinned_meta(slot_key: str, info: dict = None):
  current = load_pinned_meta(force_reload=False)
  if info is None:
    current.pop(slot_key, None)
  else:
    current[slot_key] = info

  rows = [PINNED_META_HEADERS]
  for k, v in current.items():
    rows.append([
        k,
        v.get("File_Name", ""),
        v.get("Uploaded_At", ""),
        v.get("Rows_Count", ""),
        v.get("Students_Count", ""),
    ])
  replace_sheet("Pinned_Files", rows)
  st.session_state.pinned_meta_state = dict(current)


def save_advisors_df(df: pd.DataFrame):
  clean_df = df.copy()
  for col in ADVISORS_SHEET_HEADERS:
    if col not in clean_df.columns:
      clean_df[col] = ""
  clean_df = clean_df[ADVISORS_SHEET_HEADERS].fillna("")
  rows = [ADVISORS_SHEET_HEADERS] + clean_df.values.tolist()
  replace_sheet("Advisors_Data", rows)
  st.session_state.advisors_df_state = clean_df.copy()


def load_advisors_cached(force_reload: bool = False) -> pd.DataFrame:
  if not force_reload and "advisors_df_state" in st.session_state:
    return st.session_state.advisors_df_state.copy()
  df = load_df("Advisors_Data")
  if df is None or df.empty:
    res = pd.DataFrame(columns=ADVISORS_SHEET_HEADERS)
  else:
    out = df.copy()
    for col in ADVISORS_SHEET_HEADERS:
      if col not in out.columns:
        out[col] = ""
    out["Student_ID"] = out["Student_ID"].apply(clean_id)
    res = out[out["Student_ID"] != ""][ADVISORS_SHEET_HEADERS].reset_index(
        drop=True
    )
  st.session_state.advisors_df_state = res.copy()
  return res.copy()


def save_actual_reg_df(df: pd.DataFrame):
  clean_df = df.copy()
  for col in ACTUAL_REG_HEADERS:
    if col not in clean_df.columns:
      clean_df[col] = ""
  clean_df = clean_df[ACTUAL_REG_HEADERS].fillna("")
  rows = [ACTUAL_REG_HEADERS] + clean_df.values.tolist()
  replace_sheet("Actual_Registrations", rows)
  st.session_state.actual_reg_df_state = clean_df.copy()


def load_actual_reg_cached(force_reload: bool = False) -> pd.DataFrame:
  if not force_reload and "actual_reg_df_state" in st.session_state:
    return st.session_state.actual_reg_df_state.copy()
  df = load_df("Actual_Registrations")
  if df is None or df.empty:
    res = pd.DataFrame(columns=ACTUAL_REG_HEADERS)
  else:
    out = df.copy()
    for col in ACTUAL_REG_HEADERS:
      if col not in out.columns:
        out[col] = ""
    out["Student_ID"] = out["Student_ID"].apply(clean_id)
    out["Course_Code"] = out["Course_Code"].apply(format_code_spaced)
    res = out[out["Student_ID"] != ""][ACTUAL_REG_HEADERS].reset_index(drop=True)
  st.session_state.actual_reg_df_state = res.copy()
  return res.copy()


# ---------------- Student Course History Engine ----------------

HISTORY_HEADERS = [
    "Student_ID",
    "Student_Name",
    "Course_Code",
    "Course_Name",
    "Best_Grade",
    "Status",
    "Is_Passed",
    "Attempts",
    "Last_Semester",
    "CGPA",
]

PASSED_GRADES_SET = {
    "A+",
    "A",
    "A-",
    "B+",
    "B",
    "B-",
    "C+",
    "C",
    "C-",
    "D+",
    "D",
    "PASS",
    "P",
}

GRADE_RANK_MAP = {
    "A+": 13,
    "A": 12,
    "A-": 11,
    "B+": 10,
    "B": 9,
    "B-": 8,
    "C+": 7,
    "C": 6,
    "C-": 5,
    "D+": 4,
    "D": 3,
    "PASS": 2,
    "P": 2,
    "W": 1,
    "FAIL": 0,
    "F": 0,
}


@st.cache_data(show_spinner=False)
def _parse_history_cached(file_sig: str, file_bytes: bytes, file_name: str) -> pd.DataFrame:
  name_l = file_name.lower()
  if name_l.endswith(".csv"):
    raw = pd.read_csv(io.BytesIO(file_bytes))
  else:
    raw = pd.read_excel(io.BytesIO(file_bytes))

  if raw is None or raw.empty:
    return pd.DataFrame(columns=HISTORY_HEADERS)

  sid_col = _pick_col(raw, ["StudentId", "Student_ID", "Student ID", "Code"])
  name_ar_col = _pick_col(raw, ["NameAr", "Student_Name", "Student Name", "Name"])
  name_en_col = _pick_col(raw, ["NameEn"])
  code_col = _pick_col(raw, ["CourseCode", "Course_Code", "Course Code"])
  cname_col = _pick_col(raw, ["CourseName", "Course_Name", "Course Name"])
  grade_col = _pick_col(raw, ["Grade", "Best_Grade"])
  sem_yr_col = _pick_col(raw, ["SemesterYear", "AcademicYear"])
  sem_col = _pick_col(raw, ["Semester", "Last_Semester"])
  cgpa_col = _pick_col(raw, ["CGPA"])

  if not sid_col or not code_col or not grade_col:
    return pd.DataFrame(columns=HISTORY_HEADERS)

  work = pd.DataFrame()
  work["Student_ID"] = raw[sid_col].apply(clean_id)
  if name_ar_col:
    work["Student_Name"] = raw[name_ar_col].fillna("").astype(str).str.strip()
    if name_en_col:
      en_s = raw[name_en_col].fillna("").astype(str).str.strip()
      work["Student_Name"] = work["Student_Name"].where(
          work["Student_Name"] != "", en_s
      )
  elif name_en_col:
    work["Student_Name"] = raw[name_en_col].fillna("").astype(str).str.strip()
  else:
    work["Student_Name"] = ""

  work["Course_Code"] = raw[code_col].apply(format_code_spaced)
  work["_ck"] = raw[code_col].apply(normalize_code)
  work["Course_Name"] = (
      raw[cname_col].fillna("").astype(str).str.strip() if cname_col else ""
  )
  work["Grade_Norm"] = (
      raw[grade_col].fillna("").astype(str).str.strip().str.upper()
  )

  if sem_yr_col and sem_col:
    work["Term_Label"] = (
        raw[sem_yr_col].fillna("").astype(str).str.strip()
        + " "
        + raw[sem_col].fillna("").astype(str).str.strip()
    ).str.strip()
  elif sem_col:
    work["Term_Label"] = raw[sem_col].fillna("").astype(str).str.strip()
  else:
    work["Term_Label"] = ""

  work["CGPA_Val"] = (
      raw[cgpa_col].fillna("").astype(str).str.strip() if cgpa_col else ""
  )

  work = work[
      (work["Student_ID"] != "")
      & (work["_ck"] != "")
      & (work["_ck"] != "NAN")
      & (work["Grade_Norm"] != "")
      & (work["Grade_Norm"] != "NAN")
  ].copy()

  if work.empty:
    return pd.DataFrame(columns=HISTORY_HEADERS)

  summary_rows = []
  for (sid, ck), gdf in work.groupby(["Student_ID", "_ck"], sort=False):
    st_names = [x for x in gdf["Student_Name"] if x]
    c_names = [x for x in gdf["Course_Name"] if x]
    grades_list = gdf["Grade_Norm"].tolist()
    ever_passed = any(g in PASSED_GRADES_SET for g in grades_list)

    best_grade = max(grades_list, key=lambda g: GRADE_RANK_MAP.get(g, -1))
    terms = [x for x in gdf["Term_Label"] if x]
    cgpas = [x for x in gdf["CGPA_Val"] if x and x.lower() != "nan"]

    summary_rows.append({
        "Student_ID": sid,
        "Student_Name": st_names[0] if st_names else "",
        "Course_Code": format_code_spaced(ck),
        "Course_Name": c_names[-1] if c_names else "",
        "Best_Grade": best_grade,
        "Status": "Passed (Locked)" if ever_passed else "Not Passed (Open)",
        "Is_Passed": "Yes" if ever_passed else "No",
        "Attempts": int(len(gdf)),
        "Last_Semester": terms[-1] if terms else "",
        "CGPA": cgpas[-1] if cgpas else "",
    })

  out_df = pd.DataFrame(summary_rows, columns=HISTORY_HEADERS)
  out_df = out_df.sort_values(
      by=["Student_ID", "Course_Code"]
  ).reset_index(drop=True)
  return out_df


def parse_uploaded_history_file(
    file_bytes: bytes, file_name: str
) -> pd.DataFrame:
  return _parse_history_cached(_bytes_sig(file_bytes), file_bytes, file_name)


def load_history_df(force_reload: bool = False) -> pd.DataFrame:
  if not force_reload and "history_df_state" in st.session_state:
    return st.session_state.history_df_state.copy()

  df = load_df("Student_History")
  if df is None or df.empty:
    res = pd.DataFrame(columns=HISTORY_HEADERS)
  else:
    out = df.copy()
    for col in HISTORY_HEADERS:
      if col not in out.columns:
        out[col] = ""
    out["Student_ID"] = out["Student_ID"].apply(clean_id)
    out["Course_Code"] = out["Course_Code"].apply(format_code_spaced)
    out["Is_Passed"] = (
        out["Is_Passed"]
        .fillna("No")
        .astype(str)
        .str.strip()
        .apply(
            lambda x: "Yes" if x.lower() in ("yes", "true", "1") else "No"
        )
    )
    res = out[out["Student_ID"] != ""][HISTORY_HEADERS].reset_index(drop=True)

  st.session_state.history_df_state = res.copy()
  return res.copy()


def save_history_df(df: pd.DataFrame):
  clean_df = df.copy()
  for col in HISTORY_HEADERS:
    if col not in clean_df.columns:
      clean_df[col] = ""
  clean_df = clean_df[HISTORY_HEADERS].fillna("")
  rows = [HISTORY_HEADERS] + clean_df.values.tolist()
  replace_sheet("Student_History", rows)
  st.session_state.history_df_state = clean_df.copy()


def build_passed_courses_lookup(history_df: pd.DataFrame) -> dict:
  lookup = {}
  if history_df is None or history_df.empty:
    return lookup
  passed_only = history_df[
      history_df["Is_Passed"].astype(str).str.lower() == "yes"
  ]
  for _, r in passed_only.iterrows():
    sid = clean_id(r.get("Student_ID", ""))
    ck = normalize_code(r.get("Course_Code", ""))
    if sid and ck:
      lookup.setdefault(sid, {})[ck] = r.to_dict()
  return lookup


# ---------------- Email Alert Settings & Sender ----------------

ALERT_SETTINGS_HEADERS = ["Key", "Value"]


def load_alert_settings(force_reload: bool = False) -> dict:
  if not force_reload and "alert_cfg_state" in st.session_state:
    return dict(st.session_state.alert_cfg_state)

  defaults = {
      "alerts_enabled": "Yes",
      "sender_email": get_secret("smtp_sender_email", ""),
      "sender_app_password": get_secret("smtp_app_password", ""),
      "recipient_email": get_secret("alert_recipient_email", ""),
      "smtp_host": get_secret("smtp_host", "smtp.gmail.com"),
      "smtp_port": get_secret("smtp_port", "587"),
  }
  df = load_df("Alert_Settings")
  if (
      df is not None
      and not df.empty
      and "Key" in df.columns
      and "Value" in df.columns
  ):
    for _, r in df.iterrows():
      k = str(r.get("Key", "")).strip()
      v = str(r.get("Value", "")).strip()
      if k in defaults:
        if k == "sender_app_password" and not v:
          continue
        defaults[k] = v
  st.session_state.alert_cfg_state = dict(defaults)
  return dict(defaults)


def save_alert_settings(cfg: dict):
  rows = [ALERT_SETTINGS_HEADERS]
  for k, v in cfg.items():
    rows.append([str(k), "" if v is None else str(v)])
  replace_sheet("Alert_Settings", rows)
  st.session_state.alert_cfg_state = dict(cfg)


def send_violation_email_alert(
    violations_df: pd.DataFrame, cfg: dict, scope_label: str
) -> tuple:
  sender = str(cfg.get("sender_email", "")).strip()
  app_pw = str(cfg.get("sender_app_password", "")).strip()
  recipient = str(cfg.get("recipient_email", "")).strip()
  host = str(cfg.get("smtp_host", "smtp.gmail.com")).strip() or "smtp.gmail.com"
  try:
    port = int(str(cfg.get("smtp_port", "587")).strip() or "587")
  except ValueError:
    port = 587

  if not sender or not app_pw or not recipient:
    return (
        False,
        "تأكد من إدخال إيميل المرسل (From)، وكلمة مرور التطبيق (App Password)، وإيميل المستقبل (To) في Settings.",
    )

  if violations_df is None or violations_df.empty:
    return False, "لا توجد مخالفات لإرسال تنبيه بشأنها."

  max_preview = 60
  sample_df = violations_df.head(max_preview)
  rows_html = []
  for i, r in sample_df.iterrows():
    rows_html.append(f"""
      <tr>
        <td>{i + 1}</td>
        <td><b>{html.escape(str(r['Severity']))}</b></td>
        <td>{html.escape(str(r['Status']))}</td>
        <td>{html.escape(str(r['Student_ID']))}</td>
        <td>{html.escape(str(r['Student_Name']))}</td>
        <td>{html.escape(str(r['Advisor_Name']))}</td>
        <td>{html.escape(str(r['Course_Code']))}</td>
        <td>{html.escape(str(r['Proposed_Lab']))}</td>
        <td>{html.escape(str(r['Actual_SubGrp']))} / {html.escape(str(r['Actual_Grp']))}</td>
      </tr>
    """)

  subject = f"[NVU Audit Alert] رصد {len(violations_df)} مخالفة/اختلاف في التسجيل ({scope_label})"
  html_body = f"""<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head><meta charset="UTF-8"></head>
<body style="font-family: Tahoma, Arial, sans-serif; color:#0f172a;">
  <h3>🚨 تنبيه رصد مخالفات واختلافات في التسجيل الفعلي</h3>
  <p><b>النطاق:</b> {html.escape(scope_label)} | <b>إجمالي المخالفات:</b> {len(violations_df)} | <b>الوقت:</b> {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</p>
  <table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse; width:100%; font-size:12px;">
    <thead>
      <tr style="background:#f1f5f9;">
        <th>#</th><th>الدرجة</th><th>المخالفة / الحالة</th><th>كود الطالب</th>
        <th>اسم الطالب</th><th>المرشد</th><th>المقرر</th><th>Proposed Lab</th><th>Actual Sub/Grp</th>
      </tr>
    </thead>
    <tbody>{''.join(rows_html)}</tbody>
  </table>
</body>
</html>"""

  msg = f"Subject: {subject}\r\nFrom: {sender}\r\nTo: {recipient}\r\nMIME-Version: 1.0\r\nContent-Type: text/html; charset=utf-8\r\n\r\n{html_body}"

  try:
    with smtplib.SMTP(host, port, timeout=25) as server:
      server.ehlo()
      server.starttls()
      server.ehlo()
      server.login(sender, app_pw)
      server.sendmail(sender, [recipient], msg.encode("utf-8"))
    return True, f"تم إرسال التنبيه بنجاح من ({sender}) إلى ({recipient})."
  except Exception as e:
    return False, f"تعذر إرسال الإيميل: {e}"


# ---------------- Default Bylaw Seed (Semesters 1 to 6) ----------------

BYLAW_SEED_COURSES = [
    (
        "Semester 1",
        "DPY 111",
        "General Physiology I",
        2,
        "Yes",
        "A1,B1,C1,D1,E1,F1",
    ),
    ("Semester 1", "DCM 111", "Cellular and Molecular Biology", 1, "No", ""),
    ("Semester 1", "DAN 111", "Gross Anatomy", 2, "Yes", "A1,B1,C1,D1,E1,F1"),
    (
        "Semester 1",
        "DHS 111",
        "General Histology I",
        2,
        "Yes",
        "A1,B1,C1,D1,E1,F1",
    ),
    (
        "Semester 1",
        "DOB 111",
        "Oral Biology and Histology I",
        2,
        "Yes",
        "A1,B1,C1,D1,E1,F1",
    ),
    (
        "Semester 1",
        "DDA 111",
        "Dental Anatomy and Morphology I",
        2,
        "Yes",
        "A1,B1,C1,D1,E1,F1",
    ),
    (
        "Semester 1",
        "DCG 111",
        "Craniofacial Growth and Development",
        1,
        "No",
        "",
    ),
    (
        "Semester 1",
        "DDB 111",
        "Dental Biomaterials I",
        2,
        "Yes",
        "A1,B1,C1,D1,E1,F1",
    ),
    ("Semester 1", "GEN 002", "English Language I", 2, "No", ""),
    ("Semester 2", "DPH 121", "Biophysics", 2, "Yes", "A2,B2,C2,D2,E2,F2"),
    ("Semester 2", "DPEL 121", "Professionalism, Ethics, Law", 1, "No", ""),
    (
        "Semester 2",
        "DPY 122",
        "General Physiology II",
        2,
        "Yes",
        "A2,B2,C2,D2,E2,F2",
    ),
    ("Semester 2", "DBI 121", "Biochemistry", 2, "Yes", "A2,B2,C2,D2,E2,F2"),
    (
        "Semester 2",
        "DAN 122",
        "Head and Neck Anatomy",
        2,
        "Yes",
        "A2,B2,C2,D2,E2,F2",
    ),
    (
        "Semester 2",
        "DHS 122",
        "General Histology II",
        2,
        "Yes",
        "A2,B2,C2,D2,E2,F2",
    ),
    (
        "Semester 2",
        "DOB 122",
        "Oral Biology and Histology II",
        2,
        "Yes",
        "A2,B2,C2,D2,E2,F2",
    ),
    (
        "Semester 2",
        "DDA 122",
        "Dental Anatomy and Morphology II",
        2,
        "Yes",
        "A2,B2,C2,D2,E2,F2",
    ),
    (
        "Semester 2",
        "DDB 122",
        "Dental Biomaterials II",
        2,
        "Yes",
        "A2,B2,C2,D2,E2,F2",
    ),
    ("Semester 2", "GEN 101", "English Language II", 2, "No", ""),
    (
        "Semester 3",
        "DIS 211",
        "Interdisciplinary Service Learning and Communication Skills",
        1,
        "No",
        "",
    ),
    (
        "Semester 3",
        "DGP 211",
        "General Pathology I",
        2,
        "Yes",
        "A3,B3,C3,D3,E3,F3",
    ),
    ("Semester 3", "DPC 211", "Pharmacology I", 2, "Yes", "A3,B3,C3,D3,E3,F3"),
    (
        "Semester 3",
        "DMB 211",
        "Microbiology and Immunology I",
        2,
        "Yes",
        "A3,B3,C3,D3,E3,F3",
    ),
    (
        "Semester 3",
        "DOP 211",
        "Oral Public Health and Preventive Dentistry I",
        2,
        "Yes",
        "A3,B3,C3,D3,E3,F3",
    ),
    (
        "Semester 3",
        "DOD 211",
        "Operative Dentistry (Preclinical) I",
        2,
        "Yes",
        "A3,B3,C3,D3,E3,F3",
    ),
    (
        "Semester 3",
        "DRP 211",
        "Removable Prosthodontics Preclinical I",
        2,
        "Yes",
        "A3,B3,C3,D3,E3,F3",
    ),
    (
        "Semester 3",
        "GEN 001",
        "Introduction to Information Technology",
        2,
        "No",
        "",
    ),
    (
        "Semester 3",
        "DFEL 007",
        "Research Methods (Faculty Elective 1)",
        1,
        "No",
        "",
    ),
    (
        "Semester 4",
        "DPB 221",
        "Psychological and Behavioral Issues in Dental Practice",
        1,
        "No",
        "",
    ),
    (
        "Semester 4",
        "DGP 222",
        "General Pathology II",
        2,
        "Yes",
        "A4,B4,C4,D4,E4,F4",
    ),
    ("Semester 4", "DPC 222", "Pharmacology II", 2, "Yes", "A4,B4,C4,D4,E4,F4"),
    (
        "Semester 4",
        "DOR 221",
        "Oral and Maxillofacial Radiology I",
        2,
        "Yes",
        "A4,B4,C4,D4,E4,F4",
    ),
    (
        "Semester 4",
        "DMB 222",
        "Microbiology and Immunology II",
        2,
        "Yes",
        "A4,B4,C4,D4,E4,F4",
    ),
    (
        "Semester 4",
        "DOP 222",
        "Oral Public Health and Preventive Dentistry II",
        2,
        "Yes",
        "A4,B4,C4,D4,E4,F4",
    ),
    (
        "Semester 4",
        "DOD 222",
        "Operative Dentistry (Preclinical) II",
        2,
        "Yes",
        "A4,B4,C4,D4,E4,F4",
    ),
    (
        "Semester 4",
        "DRP 222",
        "Removable Prosthodontics Preclinical II",
        2,
        "Yes",
        "A4,B4,C4,D4,E4,F4",
    ),
    (
        "Semester 4",
        "GEN 402",
        "Creativity and Critical Thinking (University Elective)",
        2,
        "No",
        "",
    ),
    (
        "Semester 4",
        "DFEL 004",
        "Infection Prevention and Control (Faculty Elective 2)",
        1,
        "No",
        "",
    ),
    ("Semester 5", "DGS 311", "General Surgery I", 2, "No", ""),
    ("Semester 5", "DIM 311", "Internal Medicine I", 2, "No", ""),
    (
        "Semester 5",
        "DCD 311",
        "Clinical Diagnosis and Treatment Planning I",
        2,
        "Yes",
        "A5,B5,C5,D5,E5,F5",
    ),
    (
        "Semester 5",
        "DOD 313",
        "Operative Dentistry (Preclinical) III",
        2,
        "Yes",
        "A5,B5,C5,D5,E5,F5",
    ),
    (
        "Semester 5",
        "DRP 313",
        "Removable Prosthodontics (Preclinical) III",
        2,
        "Yes",
        "A5,B5,C5,D5,E5,F5",
    ),
    (
        "Semester 5",
        "DFP 311",
        "Fixed Prosthodontics (Preclinical) I",
        2,
        "Yes",
        "A5,B5,C5,D5,E5,F5",
    ),
    (
        "Semester 5",
        "DEN 311",
        "Endodontics (Preclinical) I",
        2,
        "Yes",
        "A5,B5,C5,D5,E5,F5",
    ),
    ("Semester 5", "DOP 311", "Oral Pathology I", 3, "Yes", "A5,B5,C5,D5,E5,F5"),
    ("Semester 5", "GEN 201", "Medical Report Writing I", 2, "No", ""),
    (
        "Semester 6",
        "DAP 321",
        "Anxiety and Pain Control (General Anesthesia & Sedation)",
        1,
        "No",
        "",
    ),
    (
        "Semester 6",
        "DGS 322",
        "General Surgery (ENT and Ophthalmology) II",
        2,
        "No",
        "",
    ),
    (
        "Semester 6",
        "DIM 322",
        "Internal Medicine (Dermatology) II",
        2,
        "No",
        "",
    ),
    (
        "Semester 6",
        "DCD 322",
        "Clinical Diagnosis and Treatment Planning II",
        2,
        "Yes",
        "A6,B6,C6,D6,E6,F6",
    ),
    (
        "Semester 6",
        "DOD 324",
        "Operative Dentistry (Preclinical) IV",
        2,
        "Yes",
        "A6,B6,C6,D6,E6,F6",
    ),
    (
        "Semester 6",
        "DRP 324",
        "Removable Prosthodontics (Preclinical) IV",
        2,
        "Yes",
        "A6,B6,C6,D6,E6,F6",
    ),
    (
        "Semester 6",
        "DFP 322",
        "Fixed Prosthodontics (Preclinical) II",
        2,
        "Yes",
        "A6,B6,C6,D6,E6,F6",
    ),
    (
        "Semester 6",
        "DEN 322",
        "Endodontics (Preclinical) II",
        2,
        "Yes",
        "A6,B6,C6,D6,E6,F6",
    ),
    (
        "Semester 6",
        "DOP 322",
        "Oral Pathology II",
        2,
        "Yes",
        "A6,B6,C6,D6,E6,F6",
    ),
    (
        "Semester 6",
        "DOR 322",
        "Oral and Maxillofacial Radiology II",
        2,
        "Yes",
        "A6,B6,C6,D6,E6,F6",
    ),
    ("Semester 6", "GEN 310", "Medical Report Writing II", 2, "No", ""),
]

CURRICULUM_HEADERS = [
    "Semester",
    "Course_Code",
    "Course_Name",
    "Credit_Hours",
    "Has_Lab",
    "Open_Labs",
    "Closed_Labs",
]

PROPOSED_PLAN_HEADERS = [
    "Timestamp",
    "Semester_Term",
    "Advisor_Name",
    "Student_ID",
    "Student_Name",
    "Course_Code",
    "Course_Name",
    "Credit_Hours",
    "Proposed_Lab",
    "Plan_Status",
    "Notes",
]


def build_default_curriculum_df() -> pd.DataFrame:
  rows = [
      {
          "Semester": sem,
          "Course_Code": code,
          "Course_Name": name,
          "Credit_Hours": int(hrs),
          "Has_Lab": has_lab,
          "Open_Labs": open_l,
          "Closed_Labs": "",
      }
      for sem, code, name, hrs, has_lab, open_l in BYLAW_SEED_COURSES
  ]
  return pd.DataFrame(rows)


def normalize_curriculum_df(df: pd.DataFrame) -> pd.DataFrame:
  if df is None or df.empty:
    return pd.DataFrame(columns=CURRICULUM_HEADERS)
  out = df.copy()
  for col in CURRICULUM_HEADERS:
    if col not in out.columns:
      out[col] = ""
  out["Semester"] = out["Semester"].fillna("").astype(str).str.strip()
  out["Course_Code"] = out["Course_Code"].apply(format_code_spaced)
  out["Course_Name"] = out["Course_Name"].fillna("").astype(str).str.strip()
  out["Credit_Hours"] = (
      pd.to_numeric(out["Credit_Hours"], errors="coerce").fillna(2).astype(int)
  )
  out["Has_Lab"] = (
      out["Has_Lab"]
      .fillna("No")
      .astype(str)
      .str.strip()
      .apply(
          lambda x: "Yes" if x.lower() in ("yes", "true", "1", "نعم") else "No"
      )
  )
  out["Open_Labs"] = out["Open_Labs"].fillna("").astype(str).str.strip()
  out["Closed_Labs"] = out["Closed_Labs"].fillna("").astype(str).str.strip()
  out = out[out["Course_Code"] != ""][CURRICULUM_HEADERS].reset_index(drop=True)
  return out


def load_curriculum_df(force_reload: bool = False) -> pd.DataFrame:
  if not force_reload and "curr_df_state" in st.session_state:
    return st.session_state.curr_df_state.copy()

  df = load_df("Curriculum_Labs")
  if df.empty:
    df = build_default_curriculum_df()
  else:
    df = normalize_curriculum_df(df)

  st.session_state.curr_df_state = df.copy()
  return df.copy()


def save_curriculum_df(df: pd.DataFrame):
  clean_df = normalize_curriculum_df(df)
  rows = [CURRICULUM_HEADERS] + clean_df.values.tolist()
  replace_sheet("Curriculum_Labs", rows)
  st.session_state.curr_df_state = clean_df.copy()


def curriculum_to_excel_bytes(df: pd.DataFrame) -> bytes:
  clean_df = normalize_curriculum_df(df)
  buf = io.BytesIO()
  with pd.ExcelWriter(buf, engine="openpyxl") as writer:
    clean_df.to_excel(writer, index=False, sheet_name="Curriculum_Labs")
  return buf.getvalue()


def parse_uploaded_curriculum_file(
    file_bytes: bytes, file_name: str
) -> pd.DataFrame:
  name_l = file_name.lower()
  if name_l.endswith(".csv"):
    raw = pd.read_csv(io.BytesIO(file_bytes))
  else:
    raw = pd.read_excel(io.BytesIO(file_bytes))
  if raw is None or raw.empty:
    return pd.DataFrame(columns=CURRICULUM_HEADERS)

  col_map = {}
  for h in CURRICULUM_HEADERS:
    picked = _pick_col(raw, [h, h.replace("_", " ")])
    if picked:
      col_map[h] = picked

  mapped = pd.DataFrame()
  for h in CURRICULUM_HEADERS:
    if h in col_map:
      mapped[h] = raw[col_map[h]]
    else:
      mapped[h] = ""
  return normalize_curriculum_df(mapped)


def split_labs_csv(raw_str: str) -> list:
  if not raw_str or pd.isna(raw_str):
    return []
  parts = re.split(r"[,،;\n]+", str(raw_str))
  seen = set()
  out = []
  for p in parts:
    tok = " ".join(p.strip().split())
    if tok and tok.upper() not in seen:
      seen.add(tok.upper())
      out.append(tok)
  return out


# ---------------- Cached Parsers for XLS / XLSX / PDF ----------------


@st.cache_data(show_spinner=False)
def _parse_advisors_cached(file_sig: str, file_bytes: bytes) -> pd.DataFrame:
  xls = pd.ExcelFile(io.BytesIO(file_bytes))
  raw = pd.read_excel(
      io.BytesIO(file_bytes), sheet_name=xls.sheet_names[0], header=None
  )

  header_row_idx = None
  for i in range(min(10, len(raw))):
    row_vals = [
        str(v).strip().lower() for v in raw.iloc[i].tolist() if pd.notna(v)
    ]
    if "code" in row_vals and (
        "student name" in row_vals or "academic guide" in row_vals
    ):
      header_row_idx = i
      break
  if header_row_idx is None:
    header_row_idx = 1

  headers = [
      str(v).strip() if pd.notna(v) and str(v).strip() else f"Col_{j}"
      for j, v in enumerate(raw.iloc[header_row_idx].tolist())
  ]
  df = raw.iloc[header_row_idx + 1 :].copy()
  df.columns = headers

  c_col = _pick_col(df, ["Code", "Student ID", "ID"])
  n_col = _pick_col(df, ["Student Name", "Name"])
  g_col = _pick_col(df, ["Academic Guide", "Advisor_Name", "Advisor"])

  out = pd.DataFrame({
      "Student_ID": df[c_col].apply(clean_id) if c_col else "",
      "Student_Name": (
          df[n_col].fillna("").astype(str).str.strip() if n_col else ""
      ),
      "Advisor_Name": (
          df[g_col].fillna("").astype(str).str.strip() if g_col else ""
      ),
  })
  return (
      out[out["Student_ID"] != ""]
      .drop_duplicates(subset=["Student_ID"])
      .reset_index(drop=True)
  )


def parse_advisors_excel(file_bytes: bytes) -> pd.DataFrame:
  return _parse_advisors_cached(_bytes_sig(file_bytes), file_bytes)


@st.cache_data(show_spinner=False)
def _parse_reg_excel_cached(
    file_sig: str, file_bytes: bytes, file_name: str, advisor_items: tuple = ()
) -> pd.DataFrame:
  advisor_map = dict(advisor_items)
  xls = pd.ExcelFile(io.BytesIO(file_bytes))
  rows = []

  for sh in xls.sheet_names:
    s_df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sh, header=None)
    if s_df.shape[0] < 5 or s_df.shape[1] < 3:
      continue

    course_hdr = (
        str(s_df.iloc[0, 0]).strip() if pd.notna(s_df.iloc[0, 0]) else ""
    )
    grp_hdr = str(s_df.iloc[1, 0]).strip() if pd.notna(s_df.iloc[1, 0]) else ""

    if "|" in course_hdr:
      parts = course_hdr.split("|", 1)
      c_code = format_code_spaced(parts[0])
      c_name = parts[1].strip()
    else:
      m_c = re.search(r"\b([A-Z]{2,5}\s*\d{3}[A-Z]?)\b", course_hdr)
      c_code = format_code_spaced(m_c.group(1)) if m_c else course_hdr
      c_name = course_hdr

    grp_val = ""
    sub_grp_val = ""
    if "subgroup" in grp_hdr.lower() or "sub group" in grp_hdr.lower():
      m_sg = re.search(r":\s*(.+)$", grp_hdr)
      sub_grp_val = m_sg.group(1).strip() if m_sg else grp_hdr
    elif "group" in grp_hdr.lower():
      m_g = re.search(r":\s*(.+)$", grp_hdr)
      grp_val = m_g.group(1).strip() if m_g else grp_hdr
    else:
      grp_val = grp_hdr

    for _, r in s_df.iloc[4:].iterrows():
      sid = clean_id(r.iloc[1]) if s_df.shape[1] > 1 else ""
      sname = (
          str(r.iloc[2]).strip()
          if s_df.shape[1] > 2 and pd.notna(r.iloc[2])
          else ""
      )
      if not sid or not sid.isdigit():
        continue

      adv_info = advisor_map.get(sid, ("", ""))
      adv_name = adv_info[0]
      if not sname and adv_info[1]:
        sname = adv_info[1]

      rows.append({
          "Source_File": file_name,
          "Sheet": sh,
          "Advisor_Name": adv_name,
          "Student_ID": sid,
          "Student_Name": sname,
          "Course_Code": c_code,
          "Course_Name": c_name,
          "Actual_Grp": grp_val,
          "Actual_SubGrp": sub_grp_val,
          "Reg_Date": "",
      })

  df_out = pd.DataFrame(rows)
  if df_out.empty:
    return df_out

  grouped_rows = []
  for (sid, ck), gdf in df_out.groupby(
      ["Student_ID", "Course_Code"], as_index=False
  ):
    first = gdf.iloc[0]
    grps = sorted(
        {str(x).strip() for x in gdf["Actual_Grp"] if str(x).strip()}
    )
    subgrps = sorted(
        {str(x).strip() for x in gdf["Actual_SubGrp"] if str(x).strip()}
    )
    grouped_rows.append({
        "Source_File": first["Source_File"],
        "Sheet": ", ".join(gdf["Sheet"].unique()[:2]),
        "Advisor_Name": first["Advisor_Name"],
        "Student_ID": sid,
        "Student_Name": first["Student_Name"],
        "Course_Code": ck,
        "Course_Name": first["Course_Name"],
        "Actual_Grp": " | ".join(grps),
        "Actual_SubGrp": " | ".join(subgrps),
        "Reg_Date": first["Reg_Date"],
    })
  return pd.DataFrame(grouped_rows)


def parse_courses_registrations_excel(
    file_bytes: bytes, file_name: str, advisor_items: tuple = ()
) -> pd.DataFrame:
  return _parse_reg_excel_cached(
      _bytes_sig(file_bytes), file_bytes, file_name, advisor_items
  )


@st.cache_data(show_spinner=False)
def _parse_pdf_cached(
    file_sig: str, file_bytes: bytes, file_name: str, advisor_items: tuple = ()
) -> pd.DataFrame:
  advisor_map = dict(advisor_items)
  reader = PdfReader(io.BytesIO(file_bytes))
  records = []

  for page_num, page in enumerate(reader.pages, start=1):
    txt = page.extract_text() or ""
    if not txt.strip():
      continue

    m_id = re.search(r"Student\s*ID\s*:\s*(\d+)", txt, flags=re.IGNORECASE)
    student_id = clean_id(m_id.group(1)) if m_id else ""

    student_name = ""
    for line in txt.splitlines():
      if "Student Name" in line:
        cleaned_line = (
            line.replace(":Student Name", "")
            .replace("Student Name:", "")
            .replace("Student Name", "")
            .strip(" :")
        )
        if cleaned_line:
          student_name = " ".join(cleaned_line.split())
          break

    advisor_name = advisor_map.get(student_id, ("", ""))[0]
    course_pattern = re.compile(r"\b([A-Z]{2,5}\s*\d{3}[A-Z]?)\b")
    matches = list(course_pattern.finditer(txt))
    for i, m in enumerate(matches):
      c_code = format_code_spaced(m.group(1))
      start_pos = m.end()
      end_pos = matches[i + 1].start() if i + 1 < len(matches) else len(txt)
      chunk = txt[start_pos:end_pos]

      m_date = re.search(
          r"((?:Sat|Sun|Mon|Tue|Wed|Thu|Fri),?\s*\d{2}/\d{2}/\d{4})", chunk
      )
      reg_date = m_date.group(1).strip() if m_date else ""

      m_grp = re.search(
          r"\b(Dent-?G\d+-?|G\d+|Irregular)\b", chunk, flags=re.IGNORECASE
      )
      grp_val = m_grp.group(1).strip() if m_grp else ""

      sub_candidates = re.findall(r"\b([A-Z]\d)\b", chunk)
      sub_grp_val = sub_candidates[0] if sub_candidates else ""

      if student_id and c_code:
        records.append({
            "Source_File": file_name,
            "Sheet": f"Page {page_num}",
            "Advisor_Name": advisor_name,
            "Student_ID": student_id,
            "Student_Name": student_name,
            "Course_Code": c_code,
            "Course_Name": c_code,
            "Actual_Grp": grp_val,
            "Actual_SubGrp": sub_grp_val,
            "Reg_Date": reg_date,
        })

  df_out = pd.DataFrame(records)
  if not df_out.empty:
    df_out = df_out.drop_duplicates(
        subset=["Student_ID", "Course_Code"]
    ).reset_index(drop=True)
  return df_out


def parse_nvu_registered_pdf(
    file_bytes: bytes, file_name: str, advisor_items: tuple = ()
) -> pd.DataFrame:
  return _parse_pdf_cached(
      _bytes_sig(file_bytes), file_bytes, file_name, advisor_items
  )


# ---------------- Audit Engine ----------------


def run_plan_vs_actual_audit(
    proposed_df: pd.DataFrame,
    actual_df: pd.DataFrame,
    curriculum_df: pd.DataFrame,
    advisor_filter: str = "الكل",
    advisor_map: dict = None,
    passed_lookup: dict = None,
) -> pd.DataFrame:
  advisor_map = advisor_map or {}
  passed_lookup = passed_lookup or {}
  curr_map = {}
  for _, cr in curriculum_df.iterrows():
    ck = normalize_code(cr["Course_Code"])
    curr_map[ck] = {
        "code": cr["Course_Code"],
        "name": cr["Course_Name"],
        "has_lab": cr["Has_Lab"],
        "closed_labs": [
            normalize_lab_token(x) for x in split_labs_csv(cr["Closed_Labs"])
        ],
    }

  prop = proposed_df.copy() if proposed_df is not None else pd.DataFrame()
  act = actual_df.copy() if actual_df is not None else pd.DataFrame()

  if not prop.empty:
    prop["_sid"] = prop["Student_ID"].apply(clean_id)
    prop["_ck"] = prop["Course_Code"].apply(normalize_code)
    if advisor_filter != "الكل":
      prop = prop[
          prop["Advisor_Name"].apply(normalize_name)
          == normalize_name(advisor_filter)
      ].copy()

  if not act.empty:
    act["_sid"] = act["Student_ID"].apply(clean_id)
    act["_ck"] = act["Course_Code"].apply(normalize_code)
    if advisor_filter != "الكل":
      act = act[
          act["Advisor_Name"].apply(normalize_name)
          == normalize_name(advisor_filter)
      ].copy()

  prop_lookup = (
      {(r["_sid"], r["_ck"]): r.to_dict() for _, r in prop.iterrows()}
      if not prop.empty
      else {}
  )
  act_lookup = (
      {(r["_sid"], r["_ck"]): r.to_dict() for _, r in act.iterrows()}
      if not act.empty
      else {}
  )

  all_keys = sorted(set(prop_lookup.keys()) | set(act_lookup.keys()))
  audit_rows = []

  for sid, ck in all_keys:
    p_row = prop_lookup.get((sid, ck))
    a_row = act_lookup.get((sid, ck))
    c_info = curr_map.get(ck, {})
    adv_info = advisor_map.get(sid, {})
    passed_info = passed_lookup.get(sid, {}).get(ck)

    adv_name = (
        (p_row.get("Advisor_Name") if p_row else "")
        or (a_row.get("Advisor_Name") if a_row else "")
        or adv_info.get("Advisor_Name", "")
        or "غير محدد"
    )
    st_name = (
        (p_row.get("Student_Name") if p_row else "")
        or (a_row.get("Student_Name") if a_row else "")
        or adv_info.get("Student_Name", "")
    )
    c_code_disp = (
        c_info.get("code")
        or (p_row.get("Course_Code") if p_row else "")
        or (a_row.get("Course_Code") if a_row else "")
    )
    c_name_disp = (
        c_info.get("name")
        or (p_row.get("Course_Name") if p_row else "")
        or (a_row.get("Course_Name") if a_row else "")
    )

    prop_lab_raw = str(p_row.get("Proposed_Lab", "")).strip() if p_row else ""
    act_sub_raw = str(a_row.get("Actual_SubGrp", "")).strip() if a_row else ""
    act_grp_raw = str(a_row.get("Actual_Grp", "")).strip() if a_row else ""

    actual_group_or_sub = act_sub_raw or act_grp_raw
    p_norm = normalize_lab_token(prop_lab_raw)
    a_norm = normalize_lab_token(actual_group_or_sub)

    if passed_info and (a_row or p_row):
      prev_g = passed_info.get("Best_Grade", "")
      status = f"⛔ مقرر مجتاز مسبقاً بتقدير ({prev_g}) — مقفل في التسجيل"
      severity = "Critical"
    elif p_row and not a_row:
      status = "❌ في الخطة ولم يُسجل فعلياً"
      severity = "High"
    elif a_row and not p_row:
      status = "🚨 مسجل فعلياً بدون إدراج في الخطة"
      severity = "High"
    else:
      if a_norm and a_norm in c_info.get("closed_labs", []):
        status = f"⛔ مسجل في لاب/جروب مقفول ({actual_group_or_sub})"
        severity = "Critical"
      elif p_norm and a_norm and p_norm != a_norm:
        status = f"⚠️ اختلاف Lab/Group ({prop_lab_raw} ← {actual_group_or_sub})"
        severity = "Medium"
      elif p_norm and not a_norm:
        status = (
            f"⚠️ الخطة بها ({prop_lab_raw}) والتسجيل بدون Group/SubGrp"
        )
        severity = "Medium"
      elif not p_norm and a_norm and c_info.get("has_lab") == "Yes":
        status = f"⚠️ لم يُحدد لاب بالخطة وسُجل ({actual_group_or_sub})"
        severity = "Medium"
      else:
        status = "✅ مطابق تماماً"
        severity = "OK"

    audit_rows.append({
        "Severity": severity,
        "Status": status,
        "Advisor_Name": adv_name,
        "Student_ID": sid,
        "Student_Name": st_name,
        "Course_Code": c_code_disp,
        "Course_Name": c_name_disp,
        "Proposed_Lab": prop_lab_raw or "—",
        "Actual_Grp": act_grp_raw or "—",
        "Actual_SubGrp": act_sub_raw or "—",
    })

  df_res = pd.DataFrame(audit_rows)
  if not df_res.empty:
    sev_order = {"Critical": 0, "High": 1, "Medium": 2, "OK": 3}
    df_res["_ord"] = df_res["Severity"].map(sev_order).fillna(9)
    df_res = (
        df_res.sort_values(
            by=["_ord", "Advisor_Name", "Student_ID", "Course_Code"]
        )
        .drop(columns=["_ord"])
        .reset_index(drop=True)
    )
  return df_res


def build_audit_pdf_bytes(audit_df: pd.DataFrame, title_label: str) -> bytes:
  rows_html = ""
  for idx, r in audit_df.iterrows():
    bg = "#ffffff"
    if r["Severity"] in ("Critical", "High"):
      bg = "#fef2f2"
    elif r["Severity"] == "Medium":
      bg = "#fffbeb"
    rows_html += f"""
        <tr style="background-color:{bg};">
          <td>{idx + 1}</td>
          <td>{html.escape(str(r['Advisor_Name']))}</td>
          <td>{html.escape(str(r['Student_ID']))}</td>
          <td style="text-align:right;">{html.escape(str(r['Student_Name']))}</td>
          <td><b>{html.escape(str(r['Course_Code']))}</b></td>
          <td>{html.escape(str(r['Proposed_Lab']))}</td>
          <td>{html.escape(str(r['Actual_Grp']))}</td>
          <td>{html.escape(str(r['Actual_SubGrp']))}</td>
          <td style="font-weight:bold;">{html.escape(str(r['Status']))}</td>
        </tr>
        """

  full_html = f"""<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<style>
  @page {{ size: A4 landscape; margin: 10mm; }}
  body {{ font-family: 'Noto Sans Arabic', 'Tahoma', 'Arial', sans-serif; font-size: 9pt; color: #111; }}
  h2 {{ text-align: center; margin-bottom: 4px; }}
  p.sub {{ text-align: center; color: #475569; margin-top: 0; margin-bottom: 12px; }}
  table {{ width: 100%; border-collapse: collapse; }}
  th, td {{ border: 1px solid #1e293b; padding: 5px 6px; text-align: center; }}
  th {{ background-color: #e2e8f0; font-weight: bold; }}
  tr {{ page-break-inside: avoid; }}
</style>
</head>
<body>
  <h2>تقرير مطابقة الخطة المقترحة (Proposed Plan) مع التسجيل الفعلي</h2>
  <p class="sub">{html.escape(title_label)} — {datetime.now().strftime('%Y-%m-%d %H:%M')}</p>
  <table>
    <thead>
      <tr>
        <th style="width:4%;">#</th>
        <th style="width:16%;">المرشد الأكاديمي</th>
        <th style="width:9%;">كود الطالب</th>
        <th style="width:19%;">اسم الطالب</th>
        <th style="width:9%;">المقرر</th>
        <th style="width:9%;">Proposed Lab</th>
        <th style="width:8%;">Group</th>
        <th style="width:8%;">SubGroup</th>
        <th style="width:20%;">نتيجة المطابقة</th>
      </tr>
    </thead>
    <tbody>{rows_html}</tbody>
  </table>
</body>
</html>"""
  return WeasyHTML(string=full_html).write_pdf()


# ---------------- Admin Login Gate ----------------

if "admin_authed" not in st.session_state:
  st.session_state.admin_authed = False

if not st.session_state.admin_authed:
  st.title("بوابة الإدارة والكنترول (Streamlit Admin)")
  st.caption("جامعة وادي النيل — كلية طب الفم والأسنان")
  with st.form("admin_login_form", clear_on_submit=False):
    pw = st.text_input(
        "كلمة مرور الإدارة:",
        type="password",
        key="admin_login_pw_input",
    )
    submitted = st.form_submit_button("دخول الإدارة", type="primary")
  if submitted:
    if pw == get_secret("admin_password"):
      st.session_state.admin_authed = True
      st.rerun()
    else:
      st.error("كلمة المرور غير صحيحة.")
  st.stop()


# ---------------- Admin Workspace ----------------

h1, h2, h3 = st.columns([3.5, 1.2, 1])
with h1:
  st.title("بوابة الإدارة والكنترول — التدقيق واللائحة واللابات")
with h2:
  if st.button("🔄 تحديث من Sheets", key="top_refresh_btn"):
    _cached_get_all.clear()
    for k in [
        "curr_df_state",
        "history_df_state",
        "pinned_meta_state",
        "advisors_df_state",
        "actual_reg_df_state",
        "proposed_df_state",
        "alert_cfg_state",
    ]:
      st.session_state.pop(k, None)
    st.rerun()
with h3:
  if st.button("تسجيل خروج", key="top_logout_btn"):
    st.session_state.admin_authed = False
    st.rerun()

curriculum_df = load_curriculum_df(force_reload=False)
pinned_meta = load_pinned_meta(force_reload=False)

t_audit, t_history, t_settings, t_plans = st.tabs([
    "🔍 Audit: مقارنة التسجيل (XLS / PDF) مع Proposed Plan",
    "📚 السجل التاريخي والمواد المغلقة للطلاب",
    "⚙️ Settings — السجل التاريخي واللائحة والـ Labs والإيميل",
    "🔓 إدارة الخطط المعتمدة وفك القفل",
])

with t_audit:
  advisors_df = load_advisors_cached(force_reload=False)
  pinned_actual_df = load_actual_reg_cached(force_reload=False)
  history_df = load_history_df(force_reload=False)
  passed_courses_lookup = build_passed_courses_lookup(history_df)
  alert_cfg = load_alert_settings(force_reload=False)

  if "proposed_df_state" not in st.session_state:
    p_df = load_df("Proposed_Plans")
    if not p_df.empty and "Plan_Status" not in p_df.columns:
      p_df["Plan_Status"] = "Locked"
    st.session_state.proposed_df_state = p_df
  proposed_df = st.session_state.proposed_df_state

  adv_pin = pinned_meta.get("advisors_file")
  reg_pin = pinned_meta.get("actual_registrations")

  u_col1, u_col2 = st.columns([1.2, 1.8])
  with u_col1:
    if adv_pin and not advisors_df.empty:
      st.success(
          f"📌 **ملف المرشدين مثبّت:** `{adv_pin.get('File_Name', 'Advisors_Data')}` "
          f"({adv_pin.get('Students_Count', len(advisors_df))} طالب | {adv_pin.get('Uploaded_At', '—')})"
      )
      if st.button("🗑️ فك تثبيت ملف المرشدين", key="unpin_adv_btn"):
        save_advisors_df(pd.DataFrame(columns=ADVISORS_SHEET_HEADERS))
        set_pinned_meta("advisors_file", None)
        st.rerun()
    else:
      uploaded_adv_xl = st.file_uploader(
          "ملف توزيع المرشدين (all advisors.xlsx):",
          type=["xlsx", "xls"],
          key="adm_adv_xl",
      )
      if uploaded_adv_xl is not None:
        df_adv_up = parse_advisors_excel(uploaded_adv_xl.getvalue())
        if not df_adv_up.empty:
          st.caption(f"تمت قراءة {len(df_adv_up)} طالب من الملف.")
          if st.button(
              "📌 تثبيت وحفظ ملف المرشدين بين الجلسات",
              key="pin_adv_btn",
              type="primary",
          ):
            save_advisors_df(df_adv_up)
            set_pinned_meta(
                "advisors_file",
                {
                    "File_Name": uploaded_adv_xl.name,
                    "Uploaded_At": datetime.now().strftime("%Y-%m-%d %H:%M"),
                    "Rows_Count": str(len(df_adv_up)),
                    "Students_Count": str(len(df_adv_up)),
                },
            )
            st.success("✅ تم تثبيت ملف المرشدين بنجاح.")
            st.rerun()

  advisor_map = {}
  if not advisors_df.empty and "Student_ID" in advisors_df.columns:
    for _, ar in advisors_df.iterrows():
      sid_k = clean_id(ar.get("Student_ID", ""))
      if sid_k:
        advisor_map[sid_k] = {
            "Advisor_Name": str(ar.get("Advisor_Name", "")).strip(),
            "Student_Name": str(ar.get("Student_Name", "")).strip(),
        }

  adv_items_tuple = tuple(
      (k, (v.get("Advisor_Name", ""), v.get("Student_Name", "")))
      for k, v in advisor_map.items()
  )

  actual_all_df = pd.DataFrame()
  with u_col2:
    if reg_pin and not pinned_actual_df.empty:
      st.success(
          f"📌 **ملفات التسجيل الفعلي مثبّتة:** `{reg_pin.get('File_Name', 'Actual_Registrations')}` "
          f"({reg_pin.get('Rows_Count', len(pinned_actual_df))} سجل | {reg_pin.get('Uploaded_At', '—')})"
      )
      if st.button("🗑️ فك تثبيت ملفات التسجيل الفعلي", key="unpin_reg_btn"):
        save_actual_reg_df(pd.DataFrame(columns=ACTUAL_REG_HEADERS))
        set_pinned_meta("actual_registrations", None)
        st.rerun()
      actual_all_df = pinned_actual_df.copy()
      if advisor_map:
        actual_all_df["Advisor_Name"] = actual_all_df.apply(
            lambda r: (
                str(r.get("Advisor_Name", "")).strip()
                or advisor_map.get(clean_id(r.get("Student_ID", "")), {}).get(
                    "Advisor_Name", ""
                )
            ),
            axis=1,
        )
    else:
      uploaded_reg_files = st.file_uploader(
          "ملفات تسجيل المقررات الفعلية (CoursesRegisterations.xls/.xlsx أو"
          " RegisteredCourses.pdf):",
          type=["xls", "xlsx", "pdf"],
          accept_multiple_files=True,
          key="adm_reg_files",
      )
      if uploaded_reg_files:
        all_parsed = []
        for up_f in uploaded_reg_files:
          if up_f.name.lower().endswith(".pdf"):
            df_p = parse_nvu_registered_pdf(
                up_f.getvalue(), up_f.name, advisor_items=adv_items_tuple
            )
          else:
            df_p = parse_courses_registrations_excel(
                up_f.getvalue(), up_f.name, advisor_items=adv_items_tuple
            )
          if not df_p.empty:
            all_parsed.append(df_p)

        if all_parsed:
          actual_all_df = pd.concat(
              all_parsed, ignore_index=True
          ).drop_duplicates(subset=["Student_ID", "Course_Code"])
          joined_names = ", ".join([f.name for f in uploaded_reg_files])
          st.caption(f"تم استخراج {len(actual_all_df)} سجل تسجيل فعلي.")
          if st.button(
              "📌 تثبيت وحفظ ملفات التسجيل الفعلي بين الجلسات",
              key="pin_reg_btn",
              type="primary",
          ):
            save_actual_reg_df(actual_all_df)
            set_pinned_meta(
                "actual_registrations",
                {
                    "File_Name": joined_names,
                    "Uploaded_At": datetime.now().strftime("%Y-%m-%d %H:%M"),
                    "Rows_Count": str(len(actual_all_df)),
                    "Students_Count": str(
                        actual_all_df["Student_ID"].nunique()
                    ),
                },
            )
            st.success("✅ تم تثبيت ملفات التسجيل الفعلي بنجاح.")
            st.rerun()

  if not actual_all_df.empty:
    adv_options = ["الكل"] + sorted(
        {
            str(x).strip()
            for x in pd.concat([
                actual_all_df.get("Advisor_Name", pd.Series(dtype=str)),
                proposed_df.get("Advisor_Name", pd.Series(dtype=str)),
            ]).dropna()
            if str(x).strip()
        },
        key=lambda s: s.lower(),
    )
    sel_adv_audit = st.selectbox(
        "فلترة حسب المرشد:",
        options=adv_options,
        key="audit_adv_filter_sel",
    )
    audit_res_df = run_plan_vs_actual_audit(
        proposed_df=proposed_df,
        actual_df=actual_all_df,
        curriculum_df=curriculum_df,
        advisor_filter=sel_adv_audit,
        advisor_map=advisor_map,
        passed_lookup=passed_courses_lookup,
    )
    if not audit_res_df.empty:
      violations_df = audit_res_df[audit_res_df["Severity"] != "OK"].copy()

      m1, m2, m3, m4 = st.columns(4)
      m1.metric("إجمالي السجلات", len(audit_res_df))
      m2.metric("✅ مطابق", int((audit_res_df["Severity"] == "OK").sum()))
      m3.metric(
          "⚠️ اختلاف Lab/Group",
          int((audit_res_df["Severity"] == "Medium").sum()),
      )
      m4.metric(
          "🚨 مخالفات / لاب أو مقرر مقفول",
          int(audit_res_df["Severity"].isin(["High", "Critical"]).sum()),
      )

      al_col1, al_col2 = st.columns([2.2, 1.2])
      with al_col1:
        auto_email_chk = st.checkbox(
            "إرسال تنبيه إيميل تلقائياً عند وجود مخالفات/اختلافات",
            value=(
                str(alert_cfg.get("alerts_enabled", "Yes")).lower()
                in ("yes", "true", "1")
            ),
            key="audit_auto_email_chk",
        )
        st.caption(
            f"إيميل الإرسال: `{alert_cfg.get('sender_email') or 'غير محدد'}` ← المستقبل: `{alert_cfg.get('recipient_email') or 'غير محدد'}`"
        )
      with al_col2:
        if st.button(
            "📧 إرسال Alerts للمخالفات الآن",
            key="audit_send_alerts_btn",
            type="primary",
        ):
          ok_s, msg_s = send_violation_email_alert(
              violations_df, alert_cfg, scope_label=f"المرشد: {sel_adv_audit}"
          )
          if ok_s:
            st.success(msg_s)
          else:
            st.error(msg_s)

      sig_key = f"{sel_adv_audit}|{len(violations_df)}|{','.join(violations_df['Student_ID'].astype(str) + ':' + violations_df['Course_Code'].astype(str))}"
      if (
          auto_email_chk
          and not violations_df.empty
          and st.session_state.get("last_sent_alert_sig") != sig_key
      ):
        ok_a, msg_a = send_violation_email_alert(
            violations_df, alert_cfg, scope_label=f"المرشد: {sel_adv_audit}"
        )
        st.session_state.last_sent_alert_sig = sig_key
        if ok_a:
          st.info(f"🔔 {msg_a}")
        else:
          st.warning(f"⚠️ {msg_a}")

      only_diff = st.checkbox(
          "عرض الاختلافات فقط",
          value=False,
          key="audit_only_diff_chk",
      )
      shown = violations_df if only_diff else audit_res_df
      st.dataframe(shown, use_container_width=True, hide_index=True)

      dl1, dl2 = st.columns(2)
      with dl1:
        xl_buf = io.BytesIO()
        with pd.ExcelWriter(xl_buf, engine="openpyxl") as writer:
          audit_res_df.to_excel(
              writer, index=False, sheet_name="Audit_Comparison"
          )
          actual_all_df.to_excel(
              writer, index=False, sheet_name="Extracted_Registrations"
          )
        st.download_button(
            "📥 تحميل التقرير (Excel)",
            data=xl_buf.getvalue(),
            file_name="Plan_vs_Registration_Audit.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ),
            key="audit_dl_excel_btn",
        )
      with dl2:
        if st.button("📄 تجهيز تقرير PDF", key="audit_prep_pdf_btn"):
          st.session_state["cached_audit_pdf_bytes"] = build_audit_pdf_bytes(
              shown, title_label=f"المرشد: {sel_adv_audit}"
          )
        if "cached_audit_pdf_bytes" in st.session_state:
          st.download_button(
              "⬇️ تحميل ملف PDF الجاهز",
              data=st.session_state["cached_audit_pdf_bytes"],
              file_name="Plan_vs_Registration_Audit.pdf",
              mime="application/pdf",
              key="audit_dl_pdf_btn",
          )

with t_history:
  history_df = load_history_df(force_reload=False)
  passed_courses_lookup = build_passed_courses_lookup(history_df)

  st.markdown("### 📚 حالة المقررات السابقة للطلاب (المغلقة في التسجيل vs المفتوحة)")
  if history_df.empty:
    st.info(
        "لا يوجد سجل تاريخي مرفوع بعد. ارفع ملف `students_course_history.csv` من تبويب **Settings** ليتم تثبيته وقفل المواد المجتازة تلقائياً."
    )
  else:
    hm1, hm2, hm3 = st.columns(3)
    hm1.metric("إجمالي الطلاب بالسجل", int(history_df["Student_ID"].nunique()))
    hm2.metric(
        "🔒 مقررات مجتازة (مغلقة في التسجيل)",
        int((history_df["Is_Passed"] == "Yes").sum()),
    )
    hm3.metric(
        "🟢 مقررات غير مجتازة (متاحة للإعادة)",
        int((history_df["Is_Passed"] == "No").sum()),
    )

    h_search = st.text_input(
        "ابحث بكود الطالب أو اسمه لمعاينة المواد المغلقة والمفتوحة له:",
        placeholder="مثال: 5241002 أو على مصطفى",
        key="hist_student_search_input",
    ).strip()

    if h_search:
      q_low = h_search.lower()
      sub_h = history_df[
          history_df["Student_ID"].str.lower().str.contains(q_low, na=False)
          | history_df["Student_Name"].str.lower().str.contains(q_low, na=False)
      ].copy()

      if sub_h.empty:
        st.warning("لم يتم العثور على طالب مطابق.")
      else:
        st.dataframe(sub_h, use_container_width=True, hide_index=True)
        first_sid = sub_h.iloc[0]["Student_ID"]
        locked_set = set(passed_courses_lookup.get(first_sid, {}).keys())
        open_curr_df = curriculum_df[
            ~curriculum_df["Course_Code"].apply(normalize_code).isin(locked_set)
        ][["Semester", "Course_Code", "Course_Name", "Credit_Hours", "Has_Lab"]]
        st.markdown(
            f"**المقررات المتاحة للتسجيل للطالب `{first_sid}` (بعد إغلاق {len(locked_set)} مقرر مجتاز):**"
        )
        st.dataframe(open_curr_df, use_container_width=True, hide_index=True)
    else:
      st.dataframe(history_df.head(100), use_container_width=True, hide_index=True)

with t_settings:
  history_df = load_history_df(force_reload=False)
  alert_cfg = load_alert_settings(force_reload=False)
  hist_pin = pinned_meta.get("student_history")

  st.markdown("### 📚 رفع وتثبيت السجل التاريخي للطلاب (`students_course_history.csv`)")
  if (hist_pin and not history_df.empty) or (
      not hist_pin and not history_df.empty
  ):
    pin_fname = (
        hist_pin.get("File_Name", "Student_History")
        if hist_pin
        else "Student_History (محفوظ في Sheets)"
    )
    pin_date = hist_pin.get("Uploaded_At", "—") if hist_pin else "—"
    st.success(
        f"📌 **الملف مثبّت ومقفول بين الجلسات:** `{pin_fname}` "
        f"| **السجلات:** {len(history_df)} "
        f"| **الطلاب:** {history_df['Student_ID'].nunique()} "
        f"| **تاريخ التثبيت:** {pin_date}"
    )
    if st.button(
        "🗑️ فك تثبيت وحذف السجل التاريخي (لرفع ملف جديد)",
        key="unpin_hist_btn",
    ):
      save_history_df(pd.DataFrame(columns=HISTORY_HEADERS))
      set_pinned_meta("student_history", None)
      st.warning("تم فك تثبيت السجل التاريخي وحذفه. يمكنك الآن رفع ملف جديد.")
      st.rerun()
  else:
    st.caption(
        "ارفع الملف مرة واحدة وسيتم تثبيته وحفظه في Google Sheets ليبقى مفعّلاً ومقفولاً في الجلسات القادمة حتى تقوم بإزالته بنفسك."
    )
    up_hist_file = st.file_uploader(
        "ارفع ملف السجل التاريخي (students_course_history.csv أو .xlsx):",
        type=["csv", "xlsx", "xls"],
        key="up_hist_file_key",
    )
    if up_hist_file is not None:
      parsed_hist = parse_uploaded_history_file(
          up_hist_file.getvalue(), up_hist_file.name
      )
      if parsed_hist.empty:
        st.error("تعذر قراءة بيانات صالحة من الملف المرفوع.")
      else:
        st.info(
            f"تم تحليل السجل: **{parsed_hist['Student_ID'].nunique()}** طالب | "
            f"**{int((parsed_hist['Is_Passed'] == 'Yes').sum())}** مقرر مجتاز (سيُغلق) | "
            f"**{int((parsed_hist['Is_Passed'] == 'No').sum())}** مقرر غير مجتاز (سيبقى متاحاً)."
        )
        st.dataframe(
            parsed_hist.head(15), use_container_width=True, hide_index=True
        )
        if st.button(
            "📌 تثبيت وحفظ السجل التاريخي في Sheets",
            key="pin_hist_save_btn",
            type="primary",
        ):
          save_history_df(parsed_hist)
          set_pinned_meta(
              "student_history",
              {
                  "File_Name": up_hist_file.name,
                  "Uploaded_At": datetime.now().strftime("%Y-%m-%d %H:%M"),
                  "Rows_Count": str(len(parsed_hist)),
                  "Students_Count": str(parsed_hist["Student_ID"].nunique()),
              },
          )
          st.success(
              "✅ تم تثبيت السجل التاريخي في شيت `Student_History` وسيبقى محفوظاً في الجلسات القادمة."
          )
          st.rerun()

  st.divider()
  st.markdown("### 📧 إعدادات تنبيهات الإيميل (من إيميل لإيميل عند المخالفات)")
  with st.form("email_alert_settings_form"):
    ec1, ec2, ec3 = st.columns(3)
    f_alerts_en = ec1.selectbox(
        "تفعيل التنبيهات عند المخالفات:",
        options=["Yes", "No"],
        index=(
            0
            if str(alert_cfg.get("alerts_enabled", "Yes")).lower()
            in ("yes", "true", "1")
            else 1
        ),
        key="cfg_alerts_en_sel",
    )
    f_sender = ec2.text_input(
        "من إيميل (From Email):",
        value=alert_cfg.get("sender_email", ""),
        placeholder="sender@gmail.com",
        key="cfg_sender_input",
    )
    f_recipient = ec3.text_input(
        "إلى إيميل (To Email):",
        value=alert_cfg.get("recipient_email", ""),
        placeholder="admin-alerts@gmail.com",
        key="cfg_recipient_input",
    )

    ec4, ec5, ec6 = st.columns(3)
    f_app_pw = ec4.text_input(
        "كلمة مرور التطبيق (App Password):",
        value=alert_cfg.get("sender_app_password", ""),
        type="password",
        placeholder="16-char App Password",
        key="cfg_app_pw_input",
    )
    f_host = ec5.text_input(
        "SMTP Host:",
        value=alert_cfg.get("smtp_host", "smtp.gmail.com"),
        key="cfg_smtp_host_input",
    )
    f_port = ec6.text_input(
        "SMTP Port:",
        value=alert_cfg.get("smtp_port", "587"),
        key="cfg_smtp_port_input",
    )

    if st.form_submit_button("💾 حفظ إعدادات الإيميل", type="primary"):
      save_alert_settings({
          "alerts_enabled": f_alerts_en,
          "sender_email": f_sender.strip(),
          "recipient_email": f_recipient.strip(),
          "sender_app_password": f_app_pw.strip(),
          "smtp_host": f_host.strip() or "smtp.gmail.com",
          "smtp_port": f_port.strip() or "587",
      })
      st.session_state.pop("last_sent_alert_sig", None)
      st.success("✅ تم حفظ إعدادات إيميل التنبيهات في Google Sheets.")
      st.rerun()

  st.divider()
  existing_sems = sorted(
      {
          str(x).strip()
          for x in curriculum_df["Semester"].dropna()
          if str(x).strip()
      },
      key=lambda s: (
          int(re.search(r"\d+", s).group()) if re.search(r"\d+", s) else 99
      ),
  )

  st.markdown("### 📤 تصدير / استيراد اللائحة والـ Semesters عبر Excel")
  ex_col1, ex_col2 = st.columns([1.3, 2.7])
  with ex_col1:
    st.download_button(
        "📥 تصدير اللائحة الحالية (Excel)",
        data=curriculum_to_excel_bytes(curriculum_df),
        file_name="Curriculum_Semesters_Labs.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="curr_export_excel_btn",
    )
    if st.button(
        "🔄 استعادة اللائحة الافتراضية (Semester 1 → 6)",
        key="curr_reset_default_btn",
    ):
      save_curriculum_df(build_default_curriculum_df())
      st.success("تم تحميل اللائحة الافتراضية وحفظها.")
      st.rerun()

  with ex_col2:
    up_curr_file = st.file_uploader(
        "ارفع ملف اللائحة بعد التعديل أو إضافة Semesters جديدة (.xlsx / .xls / .csv):",
        type=["xlsx", "xls", "csv"],
        key="up_curr_file_key",
    )
    if up_curr_file is not None:
      parsed_curr = parse_uploaded_curriculum_file(
          up_curr_file.getvalue(), up_curr_file.name
      )
      if parsed_curr.empty:
        st.error("الملف المرفوع فارغ أو لا يحتوي على مقررات صالحة.")
      else:
        st.dataframe(
            parsed_curr.head(10), use_container_width=True, hide_index=True
        )
        imp_mode = st.radio(
            "طريقة تطبيق الملف المرفوع:",
            [
                "دمج وتحديث (إضافة الجديد وتحديث الموجود بنفس الكود)",
                "استبدال كامل (Replace All)",
            ],
            horizontal=True,
            key="curr_imp_mode_radio",
        )
        if st.button(
            "💾 تطبيق وحفظ اللائحة المرفوعة",
            key="curr_apply_upload_btn",
            type="primary",
        ):
          if imp_mode.startswith("استبدال"):
            save_curriculum_df(parsed_curr)
          else:
            base_map = {
                (
                    normalize_name(r["Semester"]),
                    normalize_code(r["Course_Code"]),
                ): r.to_dict()
                for _, r in curriculum_df.iterrows()
            }
            for _, nr in parsed_curr.iterrows():
              k = (
                  normalize_name(nr["Semester"]),
                  normalize_code(nr["Course_Code"]),
              )
              base_map[k] = nr.to_dict()
            save_curriculum_df(pd.DataFrame(list(base_map.values())))
          st.success("✅ تم حفظ اللائحة والـ Semesters المرفوعة بنجاح.")
          st.rerun()

  st.divider()
  st.markdown("### ➕ إضافة مقرر فردي إلى Semester حالي أو جديد")
  sem_choices = existing_sems + [
      "Semester 7",
      "Semester 8",
      "Summer",
      "➕ اسم Semester مخصص...",
  ]
  picked_sem_opt = st.selectbox(
      "اختر أو أضف Semester:",
      options=sem_choices,
      key="curr_add_sem_sel",
  )
  if picked_sem_opt == "➕ اسم Semester مخصص...":
    f_sem = st.text_input(
        "اكتب اسم الـ Semester الجديد:",
        placeholder="مثال: Semester 7 أو Summer 2026",
        key="curr_custom_sem_input",
    )
  else:
    f_sem = picked_sem_opt

  with st.form("adm_add_course", clear_on_submit=True):
    c1, c2, c3, c4 = st.columns([1.2, 1.2, 2.4, 1.0])
    f_code = c2.text_input(
        "Course Code", placeholder="DFP 311", key="add_c_code_input"
    )
    f_name = c3.text_input(
        "Course Name",
        placeholder="Fixed Prosthodontics I",
        key="add_c_name_input",
    )
    f_hrs = c4.number_input(
        "Credits", min_value=1, max_value=6, value=2, key="add_c_hrs_input"
    )
    c1.markdown(f"**Semester:** `{f_sem}`")

    c5, c6, c7 = st.columns([1.2, 2.2, 2.2])
    f_has_lab = c5.selectbox("Has Lab?", ["Yes", "No"], key="add_c_haslab_sel")
    f_open = c6.text_input(
        "Open Labs", placeholder="A3, A4, A5", key="add_c_open_input"
    )
    f_closed = c7.text_input(
        "Closed Labs", placeholder="A1, A2", key="add_c_closed_input"
    )

    if st.form_submit_button("إضافة مقرر وحفظ", type="primary"):
      if f_sem.strip() and f_code.strip() and f_name.strip():
        new_r = pd.DataFrame([{
            "Semester": f_sem.strip(),
            "Course_Code": format_code_spaced(f_code),
            "Course_Name": f_name.strip(),
            "Credit_Hours": int(f_hrs),
            "Has_Lab": f_has_lab,
            "Open_Labs": ", ".join(split_labs_csv(f_open)),
            "Closed_Labs": ", ".join(split_labs_csv(f_closed)),
        }])
        save_curriculum_df(pd.concat([curriculum_df, new_r], ignore_index=True))
        st.success(f"تمت إضافة المقرر في {f_sem.strip()}.")
        st.rerun()
      else:
        st.error("تأكد من إدخال Semester وكود واسم المقرر.")

  st.divider()
  st.markdown("### 🎛️ فتح / قفل سريع للابات أي مقرر")
  q_opts = [
      f"{r['Semester']} | {r['Course_Code']} — {r['Course_Name']}"
      for _, r in curriculum_df.iterrows()
  ]
  if q_opts:
    q_pick = st.selectbox(
        "اختر مقرر للتحكم في لاباته:",
        options=q_opts,
        key="curr_quick_lab_course_sel",
    )
    q_idx = q_opts.index(q_pick)
    q_row = curriculum_df.iloc[q_idx]
    cur_open = split_labs_csv(q_row["Open_Labs"])
    cur_closed = split_labs_csv(q_row["Closed_Labs"])
    all_labs = cur_open + [
        x for x in cur_closed if x.upper() not in {o.upper() for o in cur_open}
    ]

    if all_labs:
      t_open, t_closed = [], []
      cols_l = st.columns(min(6, max(1, len(all_labs))))
      for i_l, lab_nm in enumerate(all_labs):
        is_op = lab_nm.upper() in {x.upper() for x in cur_open}
        with cols_l[i_l % len(cols_l)]:
          chk = st.checkbox(
              lab_nm, value=is_op, key=f"adm_lab_{q_idx}_{lab_nm}"
          )
          (t_open if chk else t_closed).append(lab_nm)
      if st.button(
          "💾 حفظ حالة اللابات",
          key="curr_save_labs_btn",
          type="primary",
      ):
        curriculum_df.at[q_idx, "Open_Labs"] = ", ".join(t_open)
        curriculum_df.at[q_idx, "Closed_Labs"] = ", ".join(t_closed)
        save_curriculum_df(curriculum_df)
        st.success("تم التحديث.")
        st.rerun()

  st.divider()
  st.markdown("### 📑 جدول اللائحة والـ Semesters الكامل")
  edited_curr = st.data_editor(
      curriculum_df,
      num_rows="dynamic",
      use_container_width=True,
      key="curr_full_editor",
  )
  if st.button("💾 حفظ جدول اللائحة بالكامل", key="curr_save_full_btn"):
    save_curriculum_df(edited_curr)
    st.success("تم الحفظ.")
    st.rerun()

with t_plans:
  if "proposed_df_state" not in st.session_state:
    p_df = load_df("Proposed_Plans")
    if not p_df.empty and "Plan_Status" not in p_df.columns:
      p_df["Plan_Status"] = "Locked"
    st.session_state.proposed_df_state = p_df
  proposed_df = st.session_state.proposed_df_state

  if proposed_df.empty:
    st.info("لا توجد خطط مسجلة بعد.")
  else:
    st.dataframe(proposed_df, use_container_width=True, hide_index=True)
    sid_u = clean_id(
        st.text_input("كود الطالب لفك القفل:", key="plans_unlock_sid_input")
    )
    if st.button("🔓 فك القفل عن الطالب", key="plans_unlock_btn") and sid_u:
      upd_p = proposed_df.copy()
      mask = upd_p["Student_ID"].apply(clean_id) == sid_u
      if mask.any():
        upd_p.loc[mask, "Plan_Status"] = "Unlocked"
        for col in PROPOSED_PLAN_HEADERS:
          if col not in upd_p.columns:
            upd_p[col] = ""
        upd_p = upd_p[PROPOSED_PLAN_HEADERS].fillna("")
        replace_sheet(
            "Proposed_Plans", [PROPOSED_PLAN_HEADERS] + upd_p.values.tolist()
        )
        st.session_state.proposed_df_state = upd_p.copy()
        st.success(f"تم فك القفل عن {sid_u}.")
        st.rerun()
