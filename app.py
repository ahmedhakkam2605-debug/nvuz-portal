import html
import io
import os
import re
import time
import zipfile
import pandas as pd
from PIL import Image
import pypdfium2 as pdfium
import pytesseract
import requests
from requests.exceptions import ReadTimeout, RequestException
import streamlit as st
from weasyprint import HTML

st.set_page_config(page_title="إدارة الكشوفات وجدولة الامتحانات", layout="wide")


def get_secret(key: str, default: str = "") -> str:
    try:
        if key in st.secrets:
            return str(st.secrets[key]).strip()
    except Exception:
        pass
    return str(os.environ.get(key, default)).strip()


DEFAULT_ACK_NOTE = (
    "تمت مراجعة المقررات المسجلة أعلاه وتوقيع الطلاب بالعلم والموافقة على التسجيل."
)


def clean_id(val) -> str:
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    return re.sub(r"\.0$", "", s).strip()


def normalize_name(name: str) -> str:
    if name is None or pd.isna(name):
        return ""
    return " ".join(str(name).lower().split())


def normalize_course_key(text: str) -> str:
    """يستخرج ويطبع كود المادة أو اسمها للمطابقة المرنة بين الجداول."""
    if text is None or pd.isna(text):
        return ""
    s = str(text).strip()
    m = re.search(r"\(([A-Za-z]{2,6}\s*\d{2,4}[A-Za-z]?)\)", s)
    if m:
        code_only = re.sub(r"\s+", "", m.group(1).upper())
        return code_only
    if "|" in s:
        s = s.split("|", 1)[0].strip()
    return re.sub(r"\s+", "", s.upper())


def split_course_code_name(course_full: str):
    if "|" in course_full:
        parts = course_full.split("|", 1)
        return parts[0].strip(), parts[1].strip()
    return "", course_full.strip()


def _pick_col(df: pd.DataFrame, candidates: list, fallback_idx: int = None) -> str:
    lower_map = {str(c).strip().lower(): c for c in df.columns}
    for cand in candidates:
        key = cand.strip().lower()
        if key in lower_map:
            return lower_map[key]
    if fallback_idx is not None and 0 <= fallback_idx < len(df.columns):
        return df.columns[fallback_idx]
    return ""


def call_sheet_api(action: str, sheet_name: str, rows=None, timeout: int = 35, retries: int = 1) -> dict:
    url = get_secret("apps_script_url")
    token = get_secret("apps_script_token")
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
                f"استجابة Google Apps Script تأخرت لـ ({sheet_name}). اضغط (🔄 تحديث البيانات) أو جرّب مرة أخرى بعد قليل."
            )
            st.stop()
        except RequestException as e:
            st.error(f"تعذر الاتصال بـ Google Sheets ({sheet_name}): {e}")
            st.stop()


@st.cache_data(ttl=300, show_spinner=False)
def _cached_get_all(sheet_name: str) -> list:
    res = call_sheet_api("get_all", sheet_name, timeout=35, retries=1)
    return res.get("records", [])


def load_df(sheet_name: str) -> pd.DataFrame:
    records = _cached_get_all(sheet_name)
    return pd.DataFrame(records)


def replace_sheet(sheet_name: str, rows: list):
    clean_rows = []
    for r in rows:
        clean_rows.append([
            "" if pd.isna(cell) else (
                cell.strftime("%Y-%m-%d %H:%M:%S") if hasattr(cell, "strftime") else str(cell)
            )
            for cell in r
        ])
    call_sheet_api("replace_all", sheet_name, rows=clean_rows, timeout=75, retries=1)
    _cached_get_all.clear()


def get_settings() -> dict:
    defaults = {
        "event_name": "Makeup Exam - Fall 2026",
        "registration_status": "Open",
        "max_courses_per_student": "5",
        "acknowledgment_note": DEFAULT_ACK_NOTE,
    }
    try:
        df = load_df("Settings")
    except Exception:
        return defaults
    if df.empty or "Key" not in df.columns or "Value" not in df.columns:
        return defaults
    for _, row in df.iterrows():
        k = "" if pd.isna(row["Key"]) else str(row["Key"]).strip()
        v = "" if pd.isna(row["Value"]) else str(row["Value"]).strip()
        if k:
            defaults[k] = v
    return defaults


def save_settings(settings_dict: dict):
    rows = [["Key", "Value"]] + [[k, str(v)] for k, v in settings_dict.items()]
    replace_sheet("Settings", rows)


def split_cell_names(raw_text: str, reference_advisors: list = None) -> list:
    if not raw_text or pd.isna(raw_text):
        return []
    parts = [" ".join(p.strip().split()) for p in str(raw_text).split(" - ") if p.strip()]
    if not reference_advisors:
        return parts

    ref_by_norm = {normalize_name(n): n for n in reference_advisors if normalize_name(n)}
    resolved = []
    for p in parts:
        pn = normalize_name(p)
        if pn in ref_by_norm:
            resolved.append(ref_by_norm[pn])
        else:
            matched_ref = None
            for r_norm, r_disp in ref_by_norm.items():
                if pn and (pn in r_norm or r_norm in pn):
                    matched_ref = r_disp
                    break
            resolved.append(matched_ref if matched_ref else p)
    return resolved


def parse_advisors_excel(uploaded_file) -> pd.DataFrame:
    xls = pd.ExcelFile(uploaded_file)
    first_sheet = xls.sheet_names[0]
    raw_df = pd.read_excel(uploaded_file, sheet_name=first_sheet, header=None)

    header_row_idx = None
    for idx in range(min(10, len(raw_df))):
        row_vals = [str(x).strip().lower() for x in raw_df.iloc[idx].tolist() if pd.notna(x)]
        if "code" in row_vals and ("academic guide" in row_vals or "advisor" in row_vals):
            header_row_idx = idx
            break

    if header_row_idx is not None:
        headers = [
            str(x).strip() if pd.notna(x) else f"col_{i}"
            for i, x in enumerate(raw_df.iloc[header_row_idx].tolist())
        ]
        df = raw_df.iloc[header_row_idx + 1:].copy()
        df.columns = headers
        code_col = next((c for c in df.columns if c.strip().lower() == "code"), None)
        name_col = next((c for c in df.columns if c.strip().lower() in ["student name", "name"]), None)
        adv_col = next(
            (c for c in df.columns if c.strip().lower() in ["academic guide", "advisor", "advisor_name"]),
            None,
        )
        if code_col and name_col and adv_col:
            out = pd.DataFrame({
                "Student_ID": df[code_col].apply(clean_id),
                "Student_Name": df[name_col].fillna("").astype(str).str.strip(),
                "Advisor_Name": df[adv_col].fillna("").astype(str).str.strip(),
            })
        else:
            out = pd.DataFrame(columns=["Student_ID", "Student_Name", "Advisor_Name"])
    else:
        df = raw_df.dropna(how="all")
        out = pd.DataFrame({
            "Student_ID": df.iloc[:, 1].apply(clean_id),
            "Student_Name": df.iloc[:, 2].fillna("").astype(str).str.strip(),
            "Advisor_Name": df.iloc[:, 6].fillna("").astype(str).str.strip() if df.shape[1] > 6 else "",
        })

    out = out[
        (out["Student_ID"] != "")
        & (out["Advisor_Name"] != "")
        & (out["Student_ID"].str.lower() != "code")
        & (out["Advisor_Name"].str.lower() != "academic guide")
    ].drop_duplicates().fillna("")
    return out


def parse_registration_excel(uploaded_file) -> pd.DataFrame:
    xls = pd.ExcelFile(uploaded_file)
    all_records = []
    for sheet in xls.sheet_names:
        raw_df = pd.read_excel(uploaded_file, sheet_name=sheet, header=None)
        if raw_df.shape[0] < 4:
            continue
        course_val = raw_df.iloc[0, 0]
        course_title = "" if pd.isna(course_val) else str(course_val).strip()
        if not course_title:
            continue

        sec_val = raw_df.iloc[1, 0] if raw_df.shape[0] > 1 else ""
        section_label = "" if pd.isna(sec_val) else str(sec_val).strip()

        inst_val = raw_df.iloc[2, 0] if raw_df.shape[0] > 2 else ""
        instructors_raw = "" if pd.isna(inst_val) else str(inst_val).strip()

        header_idx = None
        for idx in range(min(8, len(raw_df))):
            row_vals = [str(x).strip().lower() for x in raw_df.iloc[idx].tolist() if pd.notna(x)]
            if "code" in row_vals and ("student name" in row_vals or "name" in row_vals):
                header_idx = idx
                break
        if header_idx is None or header_idx + 1 >= len(raw_df):
            continue

        headers = [
            str(x).strip() if pd.notna(x) else f"col_{i}"
            for i, x in enumerate(raw_df.iloc[header_idx].tolist())
        ]
        data_df = raw_df.iloc[header_idx + 1:].copy()
        data_df.columns = headers

        code_col = next((c for c in data_df.columns if c.strip().lower() == "code"), None)
        name_col = next((c for c in data_df.columns if c.strip().lower() in ["student name", "name"]), None)
        if code_col and name_col:
            sub = pd.DataFrame({
                "Code": data_df[code_col].apply(clean_id),
                "Student Name": data_df[name_col].fillna("").astype(str).str.strip(),
                "Course": course_title,
                "Section": section_label,
                "Instructors": instructors_raw,
            })
            sub = sub[(sub["Code"] != "") & (sub["Code"].str.lower() != "code")]
            all_records.append(sub)

    if not all_records:
        return pd.DataFrame(columns=["Code", "Student Name", "Course", "Section", "Instructors"])
    return pd.concat(all_records, ignore_index=True).drop_duplicates().fillna("")


@st.cache_data(show_spinner=False)
def parse_advisors_bytes(file_bytes: bytes, file_name: str) -> pd.DataFrame:
    return parse_advisors_excel(io.BytesIO(file_bytes))


@st.cache_data(show_spinner=False)
def parse_registration_bytes(file_bytes: bytes, file_name: str) -> pd.DataFrame:
    return parse_registration_excel(io.BytesIO(file_bytes))


def _get_logos_html():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    right_logo_path = os.path.join(base_dir, "logo_right.png")
    left_logo_path = os.path.join(base_dir, "logo_left.png")

    if os.path.exists(right_logo_path):
        right_logo_html = (
            f'<img src="file://{right_logo_path}" alt="Right Logo" '
            f'style="height: 58px; width: auto; object-fit: contain;">'
        )
    else:
        right_logo_html = (
            '<div style="display:inline-block;border:1.5px solid #222;'
            'padding:6px 12px;font-weight:bold;">NVU</div>'
        )

    if os.path.exists(left_logo_path):
        left_logo_html = (
            f'<img src="file://{left_logo_path}" alt="Left Logo" '
            f'style="height: 46px; width: auto; object-fit: contain;">'
        )
    else:
        left_logo_html = (
            '<div style="font-size:9pt;font-weight:bold;">'
            "Faculty of Oral and Dental Medicine<br>كلية طب الفم والأسنان</div>"
        )
    return base_dir, right_logo_html, left_logo_html


def build_course_pdf_bytes(
    event_title: str,
    course_full: str,
    students_df: pd.DataFrame,
    export_mode: str = "قايمة (لجنة امتحانية)",
) -> bytes:
    course_code, course_name = split_course_code_name(course_full)
    course_display = (
        f"{course_code} - {course_name}".strip(" -")
        if (course_code or course_name)
        else course_full.strip()
    )

    id_col = _pick_col(students_df, ["Student_ID", "student_id", "Code", "code", "ID", "id"])
    name_col = _pick_col(students_df, ["Student_Name", "student_name", "Student Name", "Name", "name"])

    df_work = students_df.copy()
    df_work["_sid"] = df_work[id_col].apply(clean_id) if id_col else ""
    df_work["_sname"] = df_work[name_col].fillna("").astype(str).str.strip() if name_col else ""

    df_work = df_work[df_work["_sid"] != ""].drop_duplicates(subset=["_sid", "_sname"])
    students_sorted = df_work.sort_values(by="_sid").reset_index(drop=True)
    total_count = len(students_sorted)

    base_dir, right_logo_html, left_logo_html = _get_logos_html()
    is_grievance = export_mode.strip().startswith("تظلم")

    rows_html = ""
    for idx, row in students_sorted.iterrows():
        sid_esc = html.escape(row["_sid"])
        sname_esc = html.escape(row["_sname"])
        rows_html += f"""
        <tr>
            <td>{idx + 1}</td>
            <td>{sid_esc}</td>
            <td>{sname_esc}</td>
            <td></td>
        </tr>
        """

    if is_grievance:
        grievance_heading = html.escape(f"تظلمات مادة {course_display}".strip())
        body_inner = f"""
  <div class="top-header">
    <div class="top-right">{right_logo_html}</div>
    <div class="top-center"></div>
    <div class="top-left">{left_logo_html}</div>
  </div>
  <div class="event-title">{grievance_heading}</div>
  <table class="students-table">
    <thead>
      <tr>
        <th style="width: 8%;">#</th>
        <th style="width: 17%;">ID</th>
        <th style="width: 47%;">اسم الطالب</th>
        <th style="width: 28%;">التوقيع</th>
      </tr>
    </thead>
    <tbody>
      {rows_html}
    </tbody>
  </table>
  <div class="sig-footer-single">
    <div>توقيع أستاذ المقرر</div>
    <div class="sig-line">الاسم والتوقيع</div>
  </div>
"""
    else:
        event_esc = html.escape(event_title)
        cname_esc = html.escape(course_name)
        ccode_esc = html.escape(course_code)
        body_inner = f"""
  <div class="top-header">
    <div class="top-right">{right_logo_html}</div>
    <div class="top-center"></div>
    <div class="top-left">{left_logo_html}</div>
  </div>
  <div class="event-title">{event_esc}</div>
  <table class="meta-table">
    <tr>
      <td class="label-cell">Subject</td>
      <td class="val-cell">{cname_esc}</td>
      <td class="label-cell">Date</td>
      <td class="val-cell"></td>
    </tr>
    <tr>
      <td class="label-cell">Code</td>
      <td class="val-cell">{ccode_esc}</td>
      <td class="label-cell">Time</td>
      <td class="val-cell"></td>
    </tr>
    <tr>
      <td class="label-cell"></td>
      <td class="val-cell"></td>
      <td class="label-cell">Location</td>
      <td class="val-cell"></td>
    </tr>
  </table>
  <div class="sub-bar">
    <div class="sub-bar-right">اسم المراقب : ........................................</div>
    <div class="sub-bar-left">عدد الطلاب : ({total_count})</div>
  </div>
  <table class="students-table">
    <thead>
      <tr>
        <th style="width: 7%;">#</th>
        <th style="width: 16%;">ID</th>
        <th style="width: 45%;">اسم الطالب</th>
        <th style="width: 32%;">التوقيع كتابياً</th>
      </tr>
    </thead>
    <tbody>
      {rows_html}
    </tbody>
  </table>
  <div class="counts-bar">
    <div class="counts-right">عدد الحضور : .................</div>
    <div class="counts-left">عدد الغياب : .................</div>
  </div>
  <table class="absence-table">
    <thead>
      <tr>
        <th rowspan="4" style="width: 15%; vertical-align: middle;">الغياب</th>
        <th style="width: 25%;">ID</th>
        <th style="width: 60%;">الاسم</th>
      </tr>
      <tr><td></td><td></td></tr>
      <tr><td></td><td></td></tr>
      <tr><td></td><td></td></tr>
    </thead>
  </table>
  <div class="sig-footer">
    <div class="sig-right">توقيع مراقب اللجنة</div>
    <div class="sig-left">توقيع أستاذ المقرر</div>
  </div>
"""

    html_content = f"""<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<style>
  *, *::before, *::after {{ box-sizing: border-box; }}
  @page {{
    size: A4;
    margin: 12mm 12mm;
    background-color: #ffffff;
  }}
  body {{
    margin: 0;
    padding: 0;
    font-family: 'Noto Sans Arabic', 'Noto Naskh Arabic', Arial, sans-serif;
    color: #111111;
    background-color: #ffffff;
    font-size: 10.5pt;
    line-height: 1.45;
  }}
  .top-header {{ display: table; width: 100%; margin-bottom: 6px; }}
  .top-right {{ display: table-cell; width: 25%; text-align: right; vertical-align: middle; }}
  .top-center {{ display: table-cell; width: 35%; text-align: center; vertical-align: middle; }}
  .top-left {{ display: table-cell; width: 40%; text-align: left; vertical-align: middle; }}
  .event-title {{
    text-align: center;
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif;
    font-size: 13.5pt;
    font-weight: bold;
    margin: 8px 0 12px 0;
  }}
  table.meta-table {{ width: 100%; border-collapse: collapse; margin-bottom: 10px; direction: ltr; }}
  table.meta-table td {{ border: 1px solid #1a1a1a; padding: 6px 8px; text-align: center; font-size: 10pt; }}
  table.meta-table td.label-cell {{ font-weight: bold; width: 15%; background-color: #f3f4f6; }}
  table.meta-table td.val-cell {{ width: 35%; font-weight: bold; }}
  .sub-bar {{
    display: table; width: 100%; margin: 8px 0;
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif; font-weight: bold; font-size: 9.5pt;
  }}
  .sub-bar-right {{ display: table-cell; text-align: right; width: 55%; }}
  .sub-bar-left {{ display: table-cell; text-align: left; width: 45%; }}
  table.students-table {{ width: 100%; border-collapse: collapse; margin-bottom: 14px; }}
  table.students-table th, table.students-table td {{
    border: 1px solid #1a1a1a; padding: 6px 8px; text-align: center; font-size: 10pt;
  }}
  table.students-table th {{
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif;
    background-color: #eceff1; font-weight: bold; font-size: 9.5pt;
  }}
  tr {{ page-break-inside: avoid; }}
  .counts-bar {{
    display: table; width: 100%; margin: 8px 0;
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif; font-weight: bold; font-size: 9.5pt;
  }}
  .counts-right {{ display: table-cell; text-align: right; width: 50%; }}
  .counts-left {{ display: table-cell; text-align: left; width: 50%; }}
  table.absence-table {{ width: 100%; border-collapse: collapse; margin-bottom: 16px; }}
  table.absence-table th, table.absence-table td {{
    border: 1px solid #1a1a1a; padding: 5px 6px; text-align: center; font-size: 9.5pt; height: 24px;
  }}
  table.absence-table th {{
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif;
    background-color: #eceff1; font-weight: bold;
  }}
  .sig-footer {{
    display: table; width: 100%; margin-top: 16px;
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif; font-weight: bold; font-size: 10.5pt;
  }}
  .sig-right {{ display: table-cell; text-align: center; width: 50%; }}
  .sig-left {{ display: table-cell; text-align: center; width: 50%; }}
  .sig-footer-single {{
    width: 45%;
    margin: 22px auto 0 0;
    text-align: center;
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif;
    font-weight: bold;
    font-size: 10.5pt;
    page-break-inside: avoid;
  }}
  .sig-line {{
    margin-top: 24px;
    border-top: 1px dashed #333333;
    padding-top: 6px;
    font-size: 9.5pt;
    font-weight: normal;
  }}
</style>
</head>
<body>
{body_inner}
</body>
</html>"""
    return HTML(string=html_content, base_url=base_dir).write_pdf()


def build_sections_multi_pdf_bytes(sections_list: list, report_type: str, include_date: bool = True) -> bytes:
    base_dir, right_logo_html, left_logo_html = _get_logos_html()

    if report_type == "Logbook Delivery":
        extra_headers = (
            '<th style="width: 18%;">تاريخ الاستلام</th><th style="width: 24%;">التوقيع باللغة الإنجليزية</th>'
            if include_date
            else '<th style="width: 32%;">التوقيع باللغة الإنجليزية</th>'
        )
        extra_empty_cells = "<td></td><td></td>" if include_date else "<td></td>"
        title_ar = "كشف استلام Logbook"
    elif report_type == "Final Practical Presence":
        extra_headers = '<th style="width: 18%;">التاريخ</th><th style="width: 24%;">الحضور / التوقيع</th>'
        extra_empty_cells = "<td></td><td></td>"
        title_ar = "كشف حضور العملي النهائي (Final Practical Presence)"
    else:
        extra_headers = '<th style="width: 20%;">الدرجة</th><th style="width: 22%;">التوقيع</th>'
        extra_empty_cells = "<td></td><td></td>"
        title_ar = "كشف درجات العملي النهائي (Final Practical Grades)"

    pages_html = []
    for sec_idx, item in enumerate(sections_list):
        course_code, course_name = split_course_code_name(item["course"])
        sec_label = item.get("section", "")
        inst_text = ", ".join(item.get("instructors", []))
        df_sec = item["df"].copy()

        id_col = _pick_col(df_sec, ["Code", "Student_ID", "ID"])
        name_col = _pick_col(df_sec, ["Student Name", "Student_Name", "Name"])
        df_sec["_sid"] = df_sec[id_col].apply(clean_id) if id_col else ""
        df_sec["_sname"] = df_sec[name_col].fillna("").astype(str).str.strip() if name_col else ""
        df_sec = df_sec[df_sec["_sid"] != ""].drop_duplicates(subset=["_sid"]).sort_values(by="_sid").reset_index(drop=True)

        rows_html = ""
        for idx, r in df_sec.iterrows():
            rows_html += f"""
            <tr>
                <td>{idx + 1}</td>
                <td>{html.escape(r['_sid'])}</td>
                <td>{html.escape(r['_sname'])}</td>
                {extra_empty_cells}
            </tr>
            """

        page_break_cls = 'style="page-break-before: always;"' if sec_idx > 0 else ""
        pages_html.append(f"""
        <div class="section-page" {page_break_cls}>
          <div class="top-header">
            <div class="top-right">{right_logo_html}</div>
            <div class="top-center"></div>
            <div class="top-left">{left_logo_html}</div>
          </div>
          <div class="event-title">{html.escape(title_ar)}</div>
          <table class="meta-table">
            <tr>
              <td class="label-cell">Subject</td>
              <td class="val-cell">{html.escape(course_name or item['course'])}</td>
              <td class="label-cell">Code</td>
              <td class="val-cell">{html.escape(course_code)}</td>
            </tr>
            <tr>
              <td class="label-cell">Section</td>
              <td class="val-cell">{html.escape(sec_label)}</td>
              <td class="label-cell">Students</td>
              <td class="val-cell">{len(df_sec)}</td>
            </tr>
            <tr>
              <td class="label-cell">Staff</td>
              <td class="val-cell" colspan="3">{html.escape(inst_text)}</td>
            </tr>
          </table>
          <table class="students-table">
            <thead>
              <tr>
                <th style="width: 6%;">#</th>
                <th style="width: 15%;">ID</th>
                <th style="width: 37%;">اسم الطالب</th>
                {extra_headers}
              </tr>
            </thead>
            <tbody>
              {rows_html}
            </tbody>
          </table>
          <div class="sig-footer">
            <div class="sig-right">توقيع عضو هيئة التدريس / الهيئة المعاونة</div>
          </div>
        </div>
        """)

    full_html = f"""<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<style>
  *, *::before, *::after {{ box-sizing: border-box; }}
  @page {{ size: A4; margin: 12mm 12mm; background-color: #ffffff; }}
  body {{
    margin: 0; padding: 0;
    font-family: 'Noto Sans Arabic', 'Noto Naskh Arabic', Arial, sans-serif;
    color: #111111; background-color: #ffffff; font-size: 10pt; line-height: 1.4;
  }}
  .top-header {{ display: table; width: 100%; margin-bottom: 6px; }}
  .top-right {{ display: table-cell; width: 25%; text-align: right; vertical-align: middle; }}
  .top-center {{ display: table-cell; width: 35%; text-align: center; vertical-align: middle; }}
  .top-left {{ display: table-cell; width: 40%; text-align: left; vertical-align: middle; }}
  .event-title {{
    text-align: center; font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif;
    font-size: 13pt; font-weight: bold; margin: 6px 0 10px 0;
  }}
  table.meta-table {{ width: 100%; border-collapse: collapse; margin-bottom: 10px; direction: ltr; }}
  table.meta-table td {{ border: 1px solid #1a1a1a; padding: 5px 8px; text-align: center; font-size: 9.5pt; }}
  table.meta-table td.label-cell {{ font-weight: bold; width: 14%; background-color: #f3f4f6; }}
  table.meta-table td.val-cell {{ font-weight: bold; }}
  table.students-table {{ width: 100%; border-collapse: collapse; margin-bottom: 14px; }}
  table.students-table th, table.students-table td {{
    border: 1px solid #1a1a1a; padding: 5px 7px; text-align: center; font-size: 9.5pt;
  }}
  table.students-table th {{
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif;
    background-color: #eceff1; font-weight: bold;
  }}
  tr {{ page-break-inside: avoid; }}
  .sig-footer {{
    display: table; width: 100%; margin-top: 18px;
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif; font-weight: bold; font-size: 10pt;
  }}
  .sig-right {{ display: table-cell; text-align: right; width: 100%; }}
</style>
</head>
<body>
{"".join(pages_html)}
</body>
</html>"""
    return HTML(string=full_html, base_url=base_dir).write_pdf()


# ---------------- OCR & Exam Conflict Helpers ----------------

def uploaded_files_to_images(uploaded_files: list) -> list:
    """يحول أي عدد من ملفات JPG/PNG/PDF إلى قائمة (اسم_المصدر, PIL.Image) بدقة مناسبة وخفيفة."""
    pages = []
    for up in uploaded_files:
        fname = up.name
        raw_bytes = up.getvalue()
        if fname.lower().endswith(".pdf"):
            pdf_doc = pdfium.PdfDocument(io.BytesIO(raw_bytes))
            for p_idx in range(len(pdf_doc)):
                page = pdf_doc[p_idx]
                bitmap = page.render(scale=1.3)
                pil_img = bitmap.to_pil().convert("RGB")
                pages.append((f"{fname} [ص {p_idx + 1}]", pil_img))
        else:
            img = Image.open(io.BytesIO(raw_bytes)).convert("RGB")
            if max(img.size) > 2200:
                img.thumbnail((2200, 2200))
            pages.append((fname, img))
    return pages


def extract_schedule_rows_from_images(page_items: list) -> pd.DataFrame:
    """يستخرج مبدئياً (اليوم، التاريخ، الفترة/التوقيت، المادة/الكود) عبر OCR مرة واحدة ليراجعها المستخدم."""
    days_keywords = ["Saturday", "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]
    rows = []
    seen_keys = set()

    for src_label, img in page_items:
        try:
            txt = pytesseract.image_to_string(img, lang="eng+ara")
        except Exception:
            try:
                txt = pytesseract.image_to_string(img)
            except Exception as e:
                rows.append({
                    "Source": src_label,
                    "Day": "",
                    "Date": "",
                    "Session_Time": "",
                    "Course": "",
                    "Raw_OCR_Note": f"OCR Error: {e}",
                })
                continue

        current_day = ""
        current_date = ""
        current_session = ""

        for line in [ln.strip() for ln in txt.splitlines() if ln.strip()]:
            for dk in days_keywords:
                if re.search(rf"\b{dk}\b", line, flags=re.IGNORECASE):
                    current_day = dk
                    break

            dm = re.search(r"\b(\d{1,2}/\d{1,2}/\d{2,4})\b", line)
            if dm:
                current_date = dm.group(1)

            tm = re.search(r"(\d{1,2}:\d{2}\s*[-–]\s*\d{1,2}:\d{2})", line)
            if tm:
                current_session = tm.group(1)
            elif re.search(r"\b(first|second)\s*session\b", line, flags=re.IGNORECASE):
                current_session = re.search(r"\b(first|second)\s*session\b", line, flags=re.IGNORECASE).group(0).title()

            cm = re.search(r"\(([A-Za-z]{2,6}\s*\d{2,4}[A-Za-z]?)\)", line)
            if cm or len(line) >= 12:
                dedup_k = (current_day.lower(), current_date, current_session.lower(), line.lower())
                if dedup_k in seen_keys:
                    continue
                seen_keys.add(dedup_k)
                rows.append({
                    "Source": src_label,
                    "Day": current_day,
                    "Date": current_date,
                    "Session_Time": current_session,
                    "Course": line,
                    "Raw_OCR_Note": "",
                })

    if not rows:
        return pd.DataFrame(columns=["Source", "Day", "Date", "Session_Time", "Course", "Raw_OCR_Note"])
    return pd.DataFrame(rows)


def _parse_date_for_sort(date_str: str, day_str: str):
    day_order = {
        "saturday": 0, "sunday": 1, "monday": 2, "tuesday": 3,
        "wednesday": 4, "thursday": 5, "friday": 6,
    }
    s = str(date_str or "").strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y"):
        try:
            dt = pd.to_datetime(s, format=fmt)
            return (0, dt.to_timestamp(), day_order.get(str(day_str).strip().lower(), 99))
        except Exception:
            pass
    return (1, pd.Timestamp.max, day_order.get(str(day_str).strip().lower(), 99))


def analyze_exam_conflicts(
    schedule_df: pd.DataFrame,
    reg_df: pd.DataFrame,
    adv_df: pd.DataFrame,
    selected_advisor: str = "الكل",
) -> tuple:
    """
    يربط مواعيد الامتحانات بمسجلي المواد والمرشدين ويحسب:
    1) Same Session / Time Overlap (تعارض في نفس اليوم ونفس السيشن/التوقيت)
    2) Same Day Overlap (أكثر من امتحان في نفس اليوم)
    3) Consecutive / 2-Day Exams (امتحانات في يومين متتاليين أو ضغط خلال يومين)
    """
    if schedule_df.empty or reg_df.empty:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    sch = schedule_df.copy()
    sch["Course"] = sch["Course"].fillna("").astype(str).str.strip()
    sch = sch[sch["Course"] != ""].copy()
    sch["Day"] = sch["Day"].fillna("").astype(str).str.strip()
    sch["Date"] = sch["Date"].fillna("").astype(str).str.strip()
    sch["Session_Time"] = sch["Session_Time"].fillna("").astype(str).str.strip()
    sch["Course_Key"] = sch["Course"].apply(normalize_course_key)

    course_slots = {}
    for _, r in sch.iterrows():
        ck = r["Course_Key"]
        if not ck:
            continue
        course_slots.setdefault(ck, []).append({
            "course_label": r["Course"],
            "day": r["Day"],
            "date": r["Date"],
            "session": r["Session_Time"],
            "sort_key": _parse_date_for_sort(r["Date"], r["Day"]),
        })

    reg_work = reg_df.copy()
    code_col = _pick_col(reg_work, ["Code", "Student_ID", "ID"])
    name_col = _pick_col(reg_work, ["Student Name", "Student_Name", "Name"])
    crs_col = _pick_col(reg_work, ["Course", "course"])

    reg_work["_sid"] = reg_work[code_col].apply(clean_id) if code_col else ""
    reg_work["_sname"] = reg_work[name_col].fillna("").astype(str).str.strip() if name_col else ""
    reg_work["_course"] = reg_work[crs_col].fillna("").astype(str).str.strip() if crs_col else ""
    reg_work["_ckey"] = reg_work["_course"].apply(normalize_course_key)

    student_to_advisor = {}
    if not adv_df.empty:
        a_id_col = _pick_col(adv_df, ["Student_ID", "Code", "ID"])
        a_adv_col = _pick_col(adv_df, ["Advisor_Name", "Academic Guide", "Advisor"])
        if a_id_col and a_adv_col:
            for _, ar in adv_df.iterrows():
                sid_k = clean_id(ar[a_id_col])
                adv_v = str(ar[a_adv_col]).strip()
                if sid_k and adv_v:
                    student_to_advisor[sid_k] = adv_v

    reg_work["_advisor"] = reg_work["_sid"].map(student_to_advisor).fillna("غير محدد")

    if selected_advisor != "الكل":
        reg
