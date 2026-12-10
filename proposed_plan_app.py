from datetime import datetime
import html
import io
import os
import re
import time
import pandas as pd
from pypdf import PdfReader
import requests
from requests.exceptions import ReadTimeout, RequestException
import streamlit as st
from weasyprint import HTML as WeasyHTML

st.set_page_config(
    page_title="نظام الخطة المقترحة والتدقيق — Proposed Plan & Audit",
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
  s = re.sub(r"^(LAB|SUB\s*GRP|SUBGRP|SECTION)\s*[:\-]?\s*", "", s)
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


# ---------------- Google Sheets API (Same Spreadsheet) ----------------


def call_sheet_api(
    action: str, sheet_name: str, rows=None, timeout: int = 35, retries: int = 1
) -> dict:
  url = get_secret("apps_script_url")
  token = get_secret("apps_script_token")
  if not url or not token:
    st.error("بيانات الربط (apps_script_url / apps_script_token) غير موجودة في Secrets.")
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
          f"استجابة Google Apps Script تأخرت لـ ({sheet_name}). اضغط (🔄 تحديث البيانات)."
      )
      st.stop()
    except RequestException as e:
      st.error(f"تعذر الاتصال بـ Google Sheets ({sheet_name}): {e}")
      st.stop()


@st.cache_data(ttl=240, show_spinner=False)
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


def append_rows_to_sheet(sheet_name: str, headers: list, new_rows: list):
  existing_df = load_df(sheet_name)
  if existing_df.empty:
    full_rows = [headers] + new_rows
  else:
    cols = list(existing_df.columns)
    for h in headers:
      if h not in cols:
        cols.append(h)
    existing_df = existing_df.reindex(columns=cols, fill_value="")
    existing_matrix = existing_df.values.tolist()
    mapped_new = []
    for nr in new_rows:
      row_map = {
          headers[i]: nr[i] if i < len(nr) else "" for i in range(len(headers))
      }
      mapped_new.append([row_map.get(c, "") for c in cols])
    full_rows = [cols] + existing_matrix + mapped_new
  replace_sheet(sheet_name, full_rows)


# ---------------- Default Bylaw Seed (Semesters 1 to 6) ----------------

BYLAW_SEED_COURSES = [
    # Semester 1 - Freshman Fall
    ("Semester 1", "DPY 111", "General Physiology I", 2, "Yes", "A1,B1,C1,D1,E1,F1"),
    ("Semester 1", "DCM 111", "Cellular and Molecular Biology", 1, "No", ""),
    ("Semester 1", "DAN 111", "Gross Anatomy", 2, "Yes", "A1,B1,C1,D1,E1,F1"),
    ("Semester 1", "DHS 111", "General Histology I", 2, "Yes", "A1,B1,C1,D1,E1,F1"),
    ("Semester 1", "DOB 111", "Oral Biology and Histology I", 2, "Yes", "A1,B1,C1,D1,E1,F1"),
    ("Semester 1", "DDA 111", "Dental Anatomy and Morphology I", 2, "Yes", "A1,B1,C1,D1,E1,F1"),
    ("Semester 1", "DCG 111", "Craniofacial Growth and Development", 1, "No", ""),
    ("Semester 1", "DDB 111", "Dental Biomaterials I", 2, "Yes", "A1,B1,C1,D1,E1,F1"),
    ("Semester 1", "GEN 002", "English Language I", 2, "No", ""),
    # Semester 2 - Freshman Spring
    ("Semester 2", "DPH 121", "Biophysics", 2, "Yes", "A2,B2,C2,D2,E2,F2"),
    ("Semester 2", "DPEL 121", "Professionalism, Ethics, Law", 1, "No", ""),
    ("Semester 2", "DPY 122", "General Physiology II", 2, "Yes", "A2,B2,C2,D2,E2,F2"),
    ("Semester 2", "DBI 121", "Biochemistry", 2, "Yes", "A2,B2,C2,D2,E2,F2"),
    ("Semester 2", "DAN 122", "Head and Neck Anatomy", 2, "Yes", "A2,B2,C2,D2,E2,F2"),
    ("Semester 2", "DHS 122", "General Histology II", 2, "Yes", "A2,B2,C2,D2,E2,F2"),
    ("Semester 2", "DOB 122", "Oral Biology and Histology II", 2, "Yes", "A2,B2,C2,D2,E2,F2"),
    ("Semester 2", "DDA 122", "Dental Anatomy and Morphology II", 2, "Yes", "A2,B2,C2,D2,E2,F2"),
    ("Semester 2", "DDB 122", "Dental Biomaterials II", 2, "Yes", "A2,B2,C2,D2,E2,F2"),
    ("Semester 2", "GEN 101", "English Language II", 2, "No", ""),
    # Semester 3 - Sophomore Fall
    ("Semester 3", "DIS 211", "Interdisciplinary Service Learning and Communication Skills", 1, "No", ""),
    ("Semester 3", "DGP 211", "General Pathology I", 2, "Yes", "A3,B3,C3,D3,E3,F3"),
    ("Semester 3", "DPC 211", "Pharmacology I", 2, "Yes", "A3,B3,C3,D3,E3,F3"),
    ("Semester 3", "DMB 211", "Microbiology and Immunology I", 2, "Yes", "A3,B3,C3,D3,E3,F3"),
    ("Semester 3", "DOP 211", "Oral Public Health and Preventive Dentistry I", 2, "Yes", "A3,B3,C3,D3,E3,F3"),
    ("Semester 3", "DOD 211", "Operative Dentistry (Preclinical) I", 2, "Yes", "A3,B3,C3,D3,E3,F3"),
    ("Semester 3", "DRP 211", "Removable Prosthodontics Preclinical I", 2, "Yes", "A3,B3,C3,D3,E3,F3"),
    ("Semester 3", "GEN 001", "Introduction to Information Technology", 2, "No", ""),
    ("Semester 3", "DFEL 007", "Research Methods (Faculty Elective 1)", 1, "No", ""),
    # Semester 4 - Sophomore Spring
    ("Semester 4", "DPB 221", "Psychological and Behavioral Issues in Dental Practice", 1, "No", ""),
    ("Semester 4", "DGP 222", "General Pathology II", 2, "Yes", "A4,B4,C4,D4,E4,F4"),
    ("Semester 4", "DPC 222", "Pharmacology II", 2, "Yes", "A4,B4,C4,D4,E4,F4"),
    ("Semester 4", "DOR 221", "Oral and Maxillofacial Radiology I", 2, "Yes", "A4,B4,C4,D4,E4,F4"),
    ("Semester 4", "DMB 222", "Microbiology and Immunology II", 2, "Yes", "A4,B4,C4,D4,E4,F4"),
    ("Semester 4", "DOP 222", "Oral Public Health and Preventive Dentistry II", 2, "Yes", "A4,B4,C4,D4,E4,F4"),
    ("Semester 4", "DOD 222", "Operative Dentistry (Preclinical) II", 2, "Yes", "A4,B4,C4,D4,E4,F4"),
    ("Semester 4", "DRP 222", "Removable Prosthodontics Preclinical II", 2, "Yes", "A4,B4,C4,D4,E4,F4"),
    ("Semester 4", "GEN 402", "Creativity and Critical Thinking (University Elective)", 2, "No", ""),
    ("Semester 4", "DFEL 004", "Infection Prevention and Control (Faculty Elective 2)", 1, "No", ""),
    # Semester 5 - Junior Fall
    ("Semester 5", "DGS 311", "General Surgery I", 2, "No", ""),
    ("Semester 5", "DIM 311", "Internal Medicine I", 2, "No", ""),
    ("Semester 5", "DCD 311", "Clinical Diagnosis and Treatment Planning I", 2, "Yes", "A5,B5,C5,D5,E5,F5"),
    ("Semester 5", "DOD 313", "Operative Dentistry (Preclinical) III", 2, "Yes", "A5,B5,C5,D5,E5,F5"),
    ("Semester 5", "DRP 313", "Removable Prosthodontics (Preclinical) III", 2, "Yes", "A5,B5,C5,D5,E5,F5"),
    ("Semester 5", "DFP 311", "Fixed Prosthodontics (Preclinical) I", 2, "Yes", "A5,B5,C5,D5,E5,F5"),
    ("Semester 5", "DEN 311", "Endodontics (Preclinical) I", 2, "Yes", "A5,B5,C5,D5,E5,F5"),
    ("Semester 5", "DOP 311", "Oral Pathology I", 3, "Yes", "A5,B5,C5,D5,E5,F5"),
    ("Semester 5", "GEN 201", "Medical Report Writing I", 2, "No", ""),
    # Semester 6 - Junior Spring
    ("Semester 6", "DAP 321", "Anxiety and Pain Control (General Anesthesia & Sedation)", 1, "No", ""),
    ("Semester 6", "DGS 322", "General Surgery (ENT and Ophthalmology) II", 2, "No", ""),
    ("Semester 6", "DIM 322", "Internal Medicine (Dermatology) II", 2, "No", ""),
    ("Semester 6", "DCD 322", "Clinical Diagnosis and Treatment Planning II", 2, "Yes", "A6,B6,C6,D6,E6,F6"),
    ("Semester 6", "DOD 324", "Operative Dentistry (Preclinical) IV", 2, "Yes", "A6,B6,C6,D6,E6,F6"),
    ("Semester 6", "DRP 324", "Removable Prosthodontics (Preclinical) IV", 2, "Yes", "A6,B6,C6,D6,E6,F6"),
    ("Semester 6", "DFP 322", "Fixed Prosthodontics (Preclinical) II", 2, "Yes", "A6,B6,C6,D6,E6,F6"),
    ("Semester 6", "DEN 322", "Endodontics (Preclinical) II", 2, "Yes", "A6,B6,C6,D6,E6,F6"),
    ("Semester 6", "DOP 322", "Oral Pathology II", 2, "Yes", "A6,B6,C6,D6,E6,F6"),
    ("Semester 6", "DOR 322", "Oral and Maxillofacial Radiology II", 2, "Yes", "A6,B6,C6,D6,E6,F6"),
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
    "Notes",
]


def build_default_curriculum_df() -> pd.DataFrame:
  rows = []
  for sem, code, name, hrs, has_lab, open_l in BYLAW_SEED_COURSES:
    rows.append({
        "Semester": sem,
        "Course_Code": code,
        "Course_Name": name,
        "Credit_Hours": int(hrs),
        "Has_Lab": has_lab,
        "Open_Labs": open_l,
        "Closed_Labs": "",
    })
  return pd.DataFrame(rows)


def load_curriculum_df() -> pd.DataFrame:
  df = load_df("Curriculum_Labs")
  if df.empty:
    return build_default_curriculum_df()
  for col in CURRICULUM_HEADERS:
    if col not in df.columns:
      df[col] = ""
  df["Semester"] = df["Semester"].fillna("").astype(str).str.strip()
  df["Course_Code"] = df["Course_Code"].apply(format_code_spaced)
  df["Course_Name"] = df["Course_Name"].fillna("").astype(str).str.strip()
  df["Credit_Hours"] = (
      pd.to_numeric(df["Credit_Hours"], errors="coerce").fillna(2).astype(int)
  )
  df["Has_Lab"] = (
      df["Has_Lab"]
      .fillna("No")
      .astype(str)
      .str.strip()
      .apply(lambda x: "Yes" if x.lower() in ("yes", "true", "1", "نعم") else "No")
  )
  df["Open_Labs"] = df["Open_Labs"].fillna("").astype(str).str.strip()
  df["Closed_Labs"] = df["Closed_Labs"].fillna("").astype(str).str.strip()
  return df[df["Course_Code"] != ""].reset_index(drop=True)


def save_curriculum_df(df: pd.DataFrame):
  clean_df = df.copy()
  for col in CURRICULUM_HEADERS:
    if col not in clean_df.columns:
      clean_df[col] = ""
  clean_df = clean_df[CURRICULUM_HEADERS].fillna("")
  clean_df = clean_df[clean_df["Course_Code"].astype(str).str.strip() != ""]
  rows = [CURRICULUM_HEADERS] + clean_df.values.tolist()
  replace_sheet("Curriculum_Labs", rows)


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


# ---------------- PDF Parser for NVU Registered Courses ----------------


def parse_nvu_registered_pdf(file_bytes: bytes, file_name: str) -> pd.DataFrame:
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
        cleaned_line = line.replace(":Student Name", "").replace(
            "Student Name:", ""
        )
        cleaned_line = cleaned_line.replace("Student Name", "").strip(" :")
        if cleaned_line:
          student_name = " ".join(cleaned_line.split())
          break

    advisor_name = ""
    lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
    for idx_l, ln in enumerate(lines):
      if "توقيع المرشد الاكاديمي" in ln or "توقيع المرشد الأكاديمي" in ln:
        for offset in (1, 2):
          if idx_l + offset < len(lines):
            cand = lines[idx_l + offset].strip()
            if (
                cand
                and "Page " not in cand
                and "NVU" not in cand
                and "رسمية" not in cand
                and cand != student_name
            ):
              advisor_name = " ".join(cand.split())
              break
        break

    m_sem = re.search(r"Semester\s*:\s*([^\n]+)", txt, flags=re.IGNORECASE)
    sem_label = m_sem.group(1).strip() if m_sem else ""

    # Extract each course entry in the page
    course_pattern = re.compile(
        r"\b([A-Z]{2,5}\s*\d{3}[A-Z]?)\b"
    )
    matches = list(course_pattern.finditer(txt))
    for i, m in enumerate(matches):
      raw_code = m.group(1)
      c_code = format_code_spaced(raw_code)
      start_pos = m.end()
      end_pos = matches[i + 1].start() if i + 1 < len(matches) else len(txt)
      chunk = txt[start_pos:end_pos]

      # Stop chunk at footer markers
      for stop_kw in ("Courses No:", "توقيع الطالب", "Page 1 Of"):
        if stop_kw in chunk:
          chunk = chunk.split(stop_kw, 1)[0]

      m_date = re.search(
          r"((?:Sat|Sun|Mon|Tue|Wed|Thu|Fri),?\s*\d{2}/\d{2}/\d{4})", chunk
      )
      reg_date = m_date.group(1).strip() if m_date else ""

      m_grp = re.search(
          r"\b(Dent-?G\d+-?|G\d+|Irregular)\b", chunk, flags=re.IGNORECASE
      )
      grp_val = m_grp.group(1).strip() if m_grp else ""

      # Sub Grp token like A5, B4, C5, D3, E5, F3, F5
      sub_candidates = re.findall(r"\b([A-Z]\d)\b", chunk)
      sub_grp_val = sub_candidates[0] if sub_candidates else ""

      # Clean course title from chunk
      title_part = chunk
      if reg_date:
        title_part = title_part.replace(reg_date, " ")
      if grp_val:
        title_part = re.sub(
            rf"\b{re.escape(grp_val)}\b", " ", title_part
        )
      if sub_grp_val:
        title_part = re.sub(rf"\b{re.escape(sub_grp_val)}\b", " ", title_part)
      title_part = re.sub(r"\b\d+\b", " ", title_part)
      title_part = re.sub(r"[|•،,]+", " ", title_part)
      course_title = " ".join(title_part.split()).strip()

      if student_id and c_code:
        records.append({
            "Source_PDF": file_name,
            "Page": page_num,
            "Semester_Term": sem_label,
            "Advisor_Name": advisor_name,
            "Student_ID": student_id,
            "Student_Name": student_name,
            "Course_Code": c_code,
            "Course_Name": course_title,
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


# ---------------- Audit Comparison Engine ----------------


def run_plan_vs_actual_audit(
    proposed_df: pd.DataFrame,
    actual_df: pd.DataFrame,
    curriculum_df: pd.DataFrame,
    advisor_filter: str = "الكل",
) -> pd.DataFrame:
  curr_map = {}
  for _, cr in curriculum_df.iterrows():
    ck = normalize_code(cr["Course_Code"])
    curr_map[ck] = {
        "code": cr["Course_Code"],
        "name": cr["Course_Name"],
        "hrs": int(cr["Credit_Hours"]),
        "has_lab": cr["Has_Lab"],
        "open_labs": [
            normalize_lab_token(x) for x in split_labs_csv(cr["Open_Labs"])
        ],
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

  prop_lookup = {}
  if not prop.empty:
    for _, r in prop.iterrows():
      key = (r["_sid"], r["_ck"])
      prop_lookup[key] = r.to_dict()

  act_lookup = {}
  if not act.empty:
    for _, r in act.iterrows():
      key = (r["_sid"], r["_ck"])
      act_lookup[key] = r.to_dict()

  all_keys = sorted(set(prop_lookup.keys()) | set(act_lookup.keys()))
  audit_rows = []

  for sid, ck in all_keys:
    p_row = prop_lookup.get((sid, ck))
    a_row = act_lookup.get((sid, ck))
    c_info = curr_map.get(ck, {})

    adv_name = (
        (p_row.get("Advisor_Name") if p_row else "")
        or (a_row.get("Advisor_Name") if a_row else "")
        or "غير محدد"
    )
    st_name = (
        (p_row.get("Student_Name") if p_row else "")
        or (a_row.get("Student_Name") if a_row else "")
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
    reg_date = str(a_row.get("Reg_Date", "")).strip() if a_row else ""
    prop_ts = str(p_row.get("Timestamp", "")).strip() if p_row else ""

    p_norm = normalize_lab_token(prop_lab_raw)
    a_norm = normalize_lab_token(act_sub_raw)

    if p_row and not a_row:
      status = "❌ في الخطة ولم يُسجل فعلياً"
      severity = "High"
    elif a_row and not p_row:
      status = "🚨 مسجل فعلياً بدون إدراج في الخطة"
      severity = "High"
    else:
      # Both exist — check lab/subgroup match and closed-lab violation
      if a_norm and a_norm in c_info.get("closed_labs", []):
        status = f"⛔ مسجل في لاب مقفول ({act_sub_raw})"
        severity = "Critical"
      elif p_norm and a_norm and p_norm != a_norm:
        status = f"⚠️ اختلاف Lab ({prop_lab_raw} ← {act_sub_raw})"
        severity = "Medium"
      elif p_norm and not a_norm:
        status = f"⚠️ الخطة بها لاب ({prop_lab_raw}) والتسجيل بدون SubGrp"
        severity = "Medium"
      elif not p_norm and a_norm and c_info.get("has_lab") == "Yes":
        status = f"⚠️ لم يُحدد لاب بالخطة وسُجل ({act_sub_raw})"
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
        "Plan_Timestamp": prop_ts or "—",
        "Actual_Reg_Date": reg_date or "—",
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
    st_txt = str(r["Status"])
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
          <td>{html.escape(str(r['Actual_SubGrp']))}</td>
          <td style="font-weight:bold;">{html.escape(st_txt)}</td>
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
  <p class="sub">{html.escape(title_label)} — تاريخ التقرير: {datetime.now().strftime('%Y-%m-%d %H:%M')}</p>
  <table>
    <thead>
      <tr>
        <th style="width:4%;">#</th>
        <th style="width:17%;">المرشد الأكاديمي</th>
        <th style="width:10%;">كود الطالب</th>
        <th style="width:20%;">اسم الطالب</th>
        <th style="width:10%;">المقرر</th>
        <th style="width:10%;">Proposed Lab</th>
        <th style="width:10%;">Actual SubGrp</th>
        <th style="width:19%;">نتيجة المطابقة</th>
      </tr>
    </thead>
    <tbody>{rows_html}</tbody>
  </table>
</body>
</html>"""
  return WeasyHTML(string=full_html).write_pdf()


# ---------------- Authentication (Shared Credentials Sheet) ----------------

if "plan_role" not in st.session_state:
  st.session_state.plan_role = None
if "plan_advisor_name" not in st.session_state:
  st.session_state.plan_advisor_name = ""

if not st.session_state.plan_role:
  st.title("بوابة الخطة الدراسية المقترحة (Proposed Plan Portal)")
  st.caption("جامعة وادي النيل — كلية طب الفم والأسنان")

  login_mode = st.radio(
      "اختر صفة الدخول:",
      ["مرشد أكاديمي (Academic Advisor)", "إدارة / كنترول (Admin)"],
      horizontal=True,
  )

  if login_mode.startswith("مرشد"):
    cred_df = load_df("Advisor_Credentials")
    adv_df = load_df("Advisors_Data")

    adv_names = []
    if not cred_df.empty:
      n_col = _pick_col(
          cred_df, ["Advisor_Name", "Academic Guide", "Advisor", "Name"]
      )
      if n_col:
        adv_names = sorted(
            {str(x).strip() for x in cred_df[n_col].dropna() if str(x).strip()},
            key=lambda s: s.lower(),
        )
    if not adv_names and not adv_df.empty and "Advisor_Name" in adv_df.columns:
      adv_names = sorted(
          {
              str(x).strip()
              for x in adv_df["Advisor_Name"].dropna()
              if str(x).strip()
          },
          key=lambda s: s.lower(),
      )

    sel_adv = st.selectbox("اسم المرشد الأكاديمي:", options=adv_names)
    adv_pass = st.text_input("كلمة المرور:", type="password")

    if st.button("دخول المرشد", type="primary"):
      if cred_df.empty:
        st.error("شيت Advisor_Credentials فارغ أو غير متصل.")
      else:
        n_col = _pick_col(
            cred_df, ["Advisor_Name", "Academic Guide", "Advisor", "Name"]
        )
        p_col = _pick_col(cred_df, ["Password", "Pass", "PIN", "Code"])
        matched = cred_df[
            cred_df[n_col].astype(str).str.strip().str.lower()
            == str(sel_adv).strip().lower()
        ]
        if not matched.empty and p_col:
          real_pw = str(matched.iloc[0][p_col]).strip()
          if adv_pass.strip() == real_pw:
            st.session_state.plan_role = "advisor"
            st.session_state.plan_advisor_name = str(
                matched.iloc[0][n_col]
            ).strip()
            st.rerun()
          else:
            st.error("كلمة المرور غير صحيحة.")
        else:
          st.error("بيانات المرشد غير مطابقة.")
  else:
    adm_pw = st.text_input("كلمة مرور الإدارة:", type="password")
    if st.button("دخول الإدارة", type="primary"):
      if adm_pw == get_secret("admin_password"):
        st.session_state.plan_role = "admin"
        st.session_state.plan_advisor_name = "Admin"
        st.rerun()
      else:
        st.error("كلمة مرور الإدارة غير صحيحة.")
  st.stop()


# ---------------- Main Logged-in Workspace ----------------

role = st.session_state.plan_role
current_user = st.session_state.plan_advisor_name

hdr1, hdr2, hdr3 = st.columns([3, 1.2, 1])
with hdr1:
  st.title("نظام الخطة المقترحة والتدقيق (Proposed Plan & Audit)")
  st.markdown(
      f"**المستخدم الحالي:** `{current_user}` ({'إدارة' if role == 'admin' else 'مرشد أكاديمي'})"
  )
with hdr2:
  if st.button("🔄 تحديث البيانات"):
    _cached_get_all.clear()
    st.rerun()
with hdr3:
  if st.button("تسجيل خروج"):
    st.session_state.plan_role = None
    st.session_state.plan_advisor_name = ""
    st.rerun()

curriculum_df = load_curriculum_df()
advisors_df = load_df("Advisors_Data")
proposed_df = load_df("Proposed_Plans")

if role == "admin":
  tabs = st.tabs([
      "📝 إدخال / استعراض Proposed Plan",
      "🔍 Audit: مقارنة PDF مع Proposed Plan",
      "⚙️ Settings — اللائحة والـ Labs (Open / Closed)",
  ])
  tab_plan, tab_audit, tab_settings = tabs[0], tabs[1], tabs[2]
else:
  tabs = st.tabs([
      "📝 إدخال Proposed Plan لطلابي",
      "📋 ملخص خطط طلابي المسجلة",
  ])
  tab_plan, tab_my_summary = tabs[0], tabs[1]


# ---------------- TAB: Advisor / Admin Proposed Plan Entry ----------------

with tab_plan:
  if role == "admin":
    all_advs = sorted(
        {
            str(x).strip()
            for x in advisors_df.get("Advisor_Name", pd.Series(dtype=str)).dropna()
            if str(x).strip()
        },
        key=lambda s: s.lower(),
    )
    active_advisor = st.selectbox(
        "اختر المرشد الأكاديمي:", options=all_advs if all_advs else ["Admin"]
    )
  else:
    active_advisor = current_user

  my_students = pd.DataFrame()
  if not advisors_df.empty and "Advisor_Name" in advisors_df.columns:
    my_students = advisors_df[
        advisors_df["Advisor_Name"].apply(normalize_name)
        == normalize_name(active_advisor)
    ].copy()

  if my_students.empty:
    st.warning("لا يوجد طلاب مسجلون تحت هذا المرشد في شيت Advisors_Data.")
  else:
    my_students["_sid"] = my_students["Student_ID"].apply(clean_id)
    my_students["_sname"] = (
        my_students["Student_Name"].fillna("").astype(str).str.strip()
    )
    my_students = my_students[my_students["_sid"] != ""].drop_duplicates(
        subset=["_sid"]
    )

    st_options = [
        f"{r['_sid']} — {r['_sname']}" for _, r in my_students.iterrows()
    ]
    picked_st_label = st.selectbox("اختر الطالب:", options=st_options)
    picked_sid = picked_st_label.split("—", 1)[0].strip()
    picked_sname = picked_st_label.split("—", 1)[1].strip()

    term_label = st.text_input(
        "الفصل الدراسي (Academic Semester):", value="2026-2027 Fall"
    )

    # Load existing saved plan for this student
    existing_st_plan = pd.DataFrame()
    if not proposed_df.empty and "Student_ID" in proposed_df.columns:
      existing_st_plan = proposed_df[
          proposed_df["Student_ID"].apply(clean_id) == picked_sid
      ].copy()

    if not existing_st_plan.empty:
      st.info(
          f"يوجد خطة محفوظة مسبقاً للطالب ({picked_sname}) بعدد {len(existing_st_plan)} مقرر. أي حفظ جديد سيحدّث خطة هذا الطالب."
      )

    semesters_avail = sorted(
        curriculum_df["Semester"].unique().tolist(),
        key=lambda s: int(re.search(r"\d+", s).group())
        if re.search(r"\d+", s)
        else 99,
    )
    filter_sem = st.multiselect(
        "تصفية المقررات حسب الـ Semester (اتركه فارغاً لعرض كل المقررات):",
        options=semesters_avail,
        default=[],
    )

    pool_courses = (
        curriculum_df[curriculum_df["Semester"].isin(filter_sem)].copy()
        if filter_sem
        else curriculum_df.copy()
    )

    course_labels = [
        f"{r['Course_Code']} | {r['Course_Name']} ({r['Credit_Hours']} Cr)"
        for _, r in pool_courses.iterrows()
    ]
    label_to_row = {
        f"{r['Course_Code']} | {r['Course_Name']} ({r['Credit_Hours']} Cr)": r
        for _, r in pool_courses.iterrows()
    }

    default_selected_labels = []
    existing_lab_by_code = {}
    if not existing_st_plan.empty:
      for _, er in existing_st_plan.iterrows():
        ec = normalize_code(er.get("Course_Code", ""))
        existing_lab_by_code[ec] = str(er.get("Proposed_Lab", "")).strip()
        for lbl, crow in label_to_row.items():
          if normalize_code(crow["Course_Code"]) == ec:
            default_selected_labels.append(lbl)

    selected_labels = st.multiselect(
        "اختر المقررات المقترحة للطالب:",
        options=course_labels,
        default=default_selected_labels,
    )

    total_hrs = sum(
        int(label_to_row[lbl]["Credit_Hours"]) for lbl in selected_labels
    )
    h_col1, h_col2 = st.columns(2)
    h_col1.metric("عدد المقررات المختارة", len(selected_labels))
    h_col2.metric("إجمالي الساعات المعتمدة", f"{total_hrs} / 21")
    if total_hrs > 21:
      st.error("⚠️ تنبيه: إجمالي الساعات المختارة يتجاوز الحد الأقصى (21 ساعة).")

    plan_entries = []
    if selected_labels:
      st.markdown("### 🧪 اختيار الـ Labs / Subgroups المفتوحة لكل مقرر")
      for idx_c, lbl in enumerate(selected_labels):
        crow = label_to_row[lbl]
        c_code = crow["Course_Code"]
        c_name = crow["Course_Name"]
        c_hrs = int(crow["Credit_Hours"])
        has_lab = crow["Has_Lab"] == "Yes"
        open_labs = split_labs_csv(crow["Open_Labs"])
        closed_labs = split_labs_csv(crow["Closed_Labs"])

        r1, r2, r3 = st.columns([2.5, 2.0, 1.5])
        with r1:
          st.markdown(f"**{c_code} — {c_name}** ({c_hrs} Cr)")
          if closed_labs:
            st.caption(f"لابات مقفولة حالياً: {', '.join(closed_labs)}")
        with r2:
          if not has_lab:
            st.info("مقرر نظري (بدون Lab)")
            chosen_lab = ""
          elif not open_labs:
            st.error("⛔ جميع اللابات مقفولة حالياً لهذا المقرر")
            chosen_lab = ""
          else:
            prev_lab = existing_lab_by_code.get(normalize_code(c_code), "")
            def_idx = open_labs.index(prev_lab) if prev_lab in open_labs else 0
            chosen_lab = st.selectbox(
                f"اختر Lab متاح ({c_code}):",
                options=open_labs,
                index=def_idx,
                key=f"lab_pick_{picked_sid}_{c_code}_{idx_c}",
            )
        with r3:
          note_txt = st.text_input(
              "ملاحظة (اختياري):",
              key=f"note_{picked_sid}_{c_code}_{idx_c}",
          )

        plan_entries.append({
            "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Semester_Term": term_label.strip(),
            "Advisor_Name": active_advisor,
            "Student_ID": picked_sid,
            "Student_Name": picked_sname,
            "Course_Code": c_code,
            "Course_Name": c_name,
            "Credit_Hours": c_hrs,
            "Proposed_Lab": chosen_lab,
            "Notes": note_txt.strip(),
        })

    if st.button("💾 حفظ واعتماد الخطة المقترحة للطالب", type="primary"):
      if not plan_entries:
        st.warning("اختر مقرراً واحداً على الأقل قبل الحفظ.")
      else:
        existing_all = load_df("Proposed_Plans")
        if not existing_all.empty and "Student_ID" in existing_all.columns:
          keep_df = existing_all[
              existing_all["Student_ID"].apply(clean_id) != picked_sid
          ].copy()
        else:
          keep_df = pd.DataFrame(columns=PROPOSED_PLAN_HEADERS)

        new_df = pd.DataFrame(plan_entries)
        merged_df = pd.concat([keep_df, new_df], ignore_index=True)
        for col in PROPOSED_PLAN_HEADERS:
          if col not in merged_df.columns:
            merged_df[col] = ""
        merged_df = merged_df[PROPOSED_PLAN_HEADERS].fillna("")
        replace_sheet(
            "Proposed_Plans",
            [PROPOSED_PLAN_HEADERS] + merged_df.values.tolist(),
        )
        st.success(
            f"✅ تم حفظ الخطة المقترحة للطالب ({picked_sname}) بنجاح في Google Sheets."
        )
        st.rerun()


# ---------------- TAB (Advisor View): My Saved Plans Summary ----------------

if role != "admin":
  with tab_my_summary:
    st.subheader(f"ملخص الخطط المقترحة المسجلة — د. {current_user}")
    if proposed_df.empty:
      st.info("لم تقم بإدخال خطط مقترحة بعد.")
    else:
      mine = proposed_df[
          proposed_df["Advisor_Name"].apply(normalize_name)
          == normalize_name(current_user)
      ].copy()
      if mine.empty:
        st.info("لا توجد خطط محفوظة باسمك حتى الآن.")
      else:
        st.dataframe(mine, use_container_width=True, hide_index=True)


# ---------------- TAB (Admin): Audit PDFs vs Proposed Plans ----------------

if role == "admin":
  with tab_audit:
    st.subheader(
        "🔍 مقارنة استمارات التسجيل الفعلية (PDFs) مع الخطة المقترحة (Proposed Plan)"
    )
    st.caption(
        "ارفع ملفات استمارات التسجيل PDF (ملف واحد أو 22 ملف دفعة واحدة) ليتم استخراج المواد والـ Sub Grp ومقارنتها بخطط المرشدين."
    )

    uploaded_pdfs = st.file_uploader(
        "ارفع ملفات RegisteredCourses PDF:",
        type=["pdf"],
        accept_multiple_files=True,
        key="audit_pdfs_up",
    )

    if uploaded_pdfs:
      all_parsed = []
      prog = st.progress(0)
      for idx_f, up_f in enumerate(uploaded_pdfs, start=1):
        df_p = parse_nvu_registered_pdf(up_f.getvalue(), up_f.name)
        if not df_p.empty:
          all_parsed.append(df_p)
        prog.progress(idx_f / len(uploaded_pdfs))

      if not all_parsed:
        st.error("لم يتم التعرف على بيانات طلاب داخل ملفات الـ PDF المرفوعة.")
      else:
        actual_all_df = pd.concat(all_parsed, ignore_index=True)
        actual_all_df = actual_all_df.drop_duplicates(
            subset=["Student_ID", "Course_Code"]
        ).reset_index(drop=True)

        st.success(
            f"تم استخراج {len(actual_all_df)} سجل تسجيل فعلي لعدد {actual_all_df['Student_ID'].nunique()} طالب من {len(uploaded_pdfs)} ملف PDF."
        )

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
            "فلترة التدقيق حسب المرشد الأكاديمي:", options=adv_options
        )

        audit_res_df = run_plan_vs_actual_audit(
            proposed_df=proposed_df,
            actual_df=actual_all_df,
            curriculum_df=curriculum_df,
            advisor_filter=sel_adv_audit,
        )

        if audit_res_df.empty:
          st.info("لا توجد سجلات للمقارنة وفق الفلتر المختار.")
        else:
          m1, m2, m3, m4 = st.columns(4)
          m1.metric("إجمالي السجلات المفحوصة", len(audit_res_df))
          m2.metric(
              "✅ مطابق تماماً",
              int((audit_res_df["Severity"] == "OK").sum()),
          )
          m3.metric(
              "⚠️ اختلاف Lab / SubGrp",
              int((audit_res_df["Severity"] == "Medium").sum()),
          )
          m4.metric(
              "🚨 مخالفات جسيمة / لاب مقفول",
              int(
                  audit_res_df["Severity"].isin(["High", "Critical"]).sum()
              ),
          )

          only_mismatches = st.checkbox(
              "عرض الاختلافات والمخالفات فقط (إخفاء المطابق)", value=False
          )
          shown_audit = (
              audit_res_df[audit_res_df["Severity"] != "OK"].copy()
              if only_mismatches
              else audit_res_df.copy()
          )

          st.dataframe(shown_audit, use_container_width=True, hide_index=True)

          dl1, dl2 = st.columns(2)
          with dl1:
            xl_buf = io.BytesIO()
            with pd.ExcelWriter(xl_buf, engine="openpyxl") as writer:
              audit_res_df.to_excel(
                  writer, index=False, sheet_name="Audit_Comparison"
              )
              actual_all_df.to_excel(
                  writer, index=False, sheet_name="Extracted_PDF_Data"
              )
            st.download_button(
                "📥 تحميل تقرير التدقيق الكامل (Excel)",
                data=xl_buf.getvalue(),
                file_name="Plan_vs_Registration_Audit.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
          with dl2:
            pdf_rep = build_audit_pdf_bytes(
                shown_audit, title_label=f"المرشد: {sel_adv_audit}"
            )
            st.download_button(
                "📄 تحميل تقرير المطابقة (PDF للطباعة)",
                data=pdf_rep,
                file_name="Plan_vs_Registration_Audit.pdf",
                mime="application/pdf",
            )


# ---------------- TAB (Admin): Settings — Curriculum & Open/Closed Labs ----------------

if role == "admin":
  with tab_settings:
    st.subheader("⚙️ إدارة اللائحة الدراسية والمقررات والـ Labs (Open / Closed)")
    st.caption(
        "أضف أي Semester أو مقرر، وحدد المعامل المفتوحة (Open_Labs) والمعامل المقفولة (Closed_Labs) مفصولة بفاصلة مثل: A3, A4, A5."
    )

    s_top1, s_top2 = st.columns([1.6, 2.4])
    with s_top1:
      if st.button(
          "📥 تحميل / استعادة اللائحة الافتراضية (Semester 1 → 6)",
          type="secondary",
      ):
        seed_df = build_default_curriculum_df()
        save_curriculum_df(seed_df)
        st.success("تم تحميل اللائحة الكاملة من Semester 1 إلى Semester 6 وحفظها.")
        st.rerun()

    st.markdown("### ➕ إضافة مقرر جديد أو Semester جديد")
    with st.form("add_course_form", clear_on_submit=True):
      fc1, fc2, fc3, fc4 = st.columns([1.2, 1.2, 2.4, 1.0])
      with fc1:
        f_sem = st.text_input("Semester:", value="Semester 5")
      with fc2:
        f_code = st.text_input("Course Code:", placeholder="DFP 311")
      with fc3:
        f_name = st.text_input(
            "Course Name:", placeholder="Fixed Prosthodontics I"
        )
      with fc4:
        f_hrs = st.number_input("Credits:", min_value=1, max_value=6, value=2)

      fc5, fc6, fc7 = st.columns([1.2, 2.2, 2.2])
      with fc5:
        f_has_lab = st.selectbox("Has Lab?", ["Yes", "No"])
      with fc6:
        f_open_labs = st.text_input(
            "Open Labs (مفتوحة):", placeholder="A3, A4, A5"
        )
      with fc7:
        f_closed_labs = st.text_input(
            "Closed Labs (مقفولة):", placeholder="A1, A2"
        )

      if st.form_submit_button("إضافة المقرر للائحة", type="primary"):
        if not f_code.strip() or not f_name.strip():
          st.error("أدخل كود واسم المقرر.")
        else:
          new_row = pd.DataFrame([{
              "Semester": f_sem.strip(),
              "Course_Code": format_code_spaced(f_code),
              "Course_Name": f_name.strip(),
              "Credit_Hours": int(f_hrs),
              "Has_Lab": f_has_lab,
              "Open_Labs": ", ".join(split_labs_csv(f_open_labs)),
              "Closed_Labs": ", ".join(split_labs_csv(f_closed_labs)),
          }])
          updated_curr = pd.concat([curriculum_df, new_row], ignore_index=True)
          save_curriculum_df(updated_curr)
          st.success(f"تمت إضافة المقرر {format_code_spaced(f_code)} بنجاح.")
          st.rerun()

    st.divider()
    st.markdown("### 🎛️ فتح / قفل سريع للابات أي مقرر (Quick Lab Toggle)")

    q_course_opts = [
        f"{r['Semester']} | {r['Course_Code']} — {r['Course_Name']}"
        for _, r in curriculum_df.iterrows()
    ]
    q_pick = st.selectbox("اختر المقرر للتحكم في لاباته:", options=q_course_opts)
    q_idx = q_course_opts.index(q_pick)
    q_row = curriculum_df.iloc[q_idx]

    cur_open = split_labs_csv(q_row["Open_Labs"])
    cur_closed = split_labs_csv(q_row["Closed_Labs"])
    all_labs_for_course = cur_open + [
        x for x in cur_closed if x.upper() not in {o.upper() for o in cur_open}
    ]

    qc1, qc2 = st.columns([2, 1])
    with qc1:
      new_lab_input = st.text_input(
          "إضافة لابات جديدة لهذا المقرر (مثال: Lab A3, Lab A4, A5):",
          key=f"quick_add_lab_{q_idx}",
      )
    with qc2:
      st.write("")
      st.write("")
      if st.button("➕ إضافة اللابات للمقرر"):
        added = split_labs_csv(new_lab_input)
        for a in added:
          if a.upper() not in {x.upper() for x in all_labs_for_course}:
            cur_open.append(a)
        curriculum_df.at[q_idx, "Has_Lab"] = "Yes"
        curriculum_df.at[q_idx, "Open_Labs"] = ", ".join(cur_open)
        save_curriculum_df(curriculum_df)
        st.success("تمت إضافة اللابات وتفعيلها (Open).")
        st.rerun()

    if all_labs_for_course:
      st.markdown("**حالة كل Lab (حدد المفتوح Open واترك المقفول غير محدد):**")
      toggled_open = []
      toggled_closed = []
      cols_l = st.columns(min(6, max(1, len(all_labs_for_course))))
      for i_l, lab_nm in enumerate(all_labs_for_course):
        is_currently_open = lab_nm.upper() in {x.upper() for x in cur_open}
        with cols_l[i_l % len(cols_l)]:
          checked = st.checkbox(
              f"{lab_nm}",
              value=is_currently_open,
              key=f"chk_lab_{q_idx}_{lab_nm}",
          )
          if checked:
            toggled_open.append(lab_nm)
          else:
            toggled_closed.append(lab_nm)

      if st.button("💾 حفظ حالة فتح/قفل اللابات لهذا المقرر", type="primary"):
        curriculum_df.at[q_idx, "Open_Labs"] = ", ".join(toggled_open)
        curriculum_df.at[q_idx, "Closed_Labs"] = ", ".join(toggled_closed)
        save_curriculum_df(curriculum_df)
        st.success("تم تحديث حالة اللابات (Open / Closed) فوراً.")
        st.rerun()

    st.divider()
    st.markdown("### 📑 جدول اللائحة الكامل (تعديل مباشر وحفظ)")
    edited_curr_df = st.data_editor(
        curriculum_df,
        num_rows="dynamic",
        use_container_width=True,
        key="curr_data_editor",
    )
    if st.button("💾 حفظ كل تعديلات جدول اللائحة", type="primary"):
      save_curriculum_df(edited_curr_df)
      st.success("تم حفظ جدول اللائحة بالكامل في Google Sheets.")
      st.rerun()
