import html
import io
import os
import re
import zipfile
import pandas as pd
import requests
import streamlit as st
from weasyprint import HTML

st.set_page_config(page_title="إدارة الكشوفات", layout="wide")

DEFAULT_ACK_NOTE = (
    "تمت مراجعة المقررات المسجلة أعلاه وتوقيع الطلاب بالعلم والموافقة على التسجيل."
)


def clean_id(val) -> str:
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    return re.sub(r"\.0$", "", s).strip()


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


def call_sheet_api(action: str, sheet_name: str, rows=None) -> dict:
    url = str(st.secrets["apps_script_url"]).strip()
    token = str(st.secrets["apps_script_token"]).strip()
    payload = {"token": token, "action": action, "sheet": sheet_name}
    if rows is not None:
        payload["rows"] = rows
    resp = requests.post(url, json=payload, timeout=30)
    resp.raise_for_status()
    data = resp.json()
    if data.get("status") != "ok":
        st.error(f"رد السيرفر ({sheet_name}): {data}")
        st.stop()
    return data


def load_df(sheet_name: str) -> pd.DataFrame:
    res = call_sheet_api("get_all", sheet_name)
    records = res.get("records", [])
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
    call_sheet_api("replace_all", sheet_name, rows=clean_rows)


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
            })
            sub = sub[(sub["Code"] != "") & (sub["Code"].str.lower() != "code")]
            all_records.append(sub)

    if not all_records:
        return pd.DataFrame(columns=["Code", "Student Name", "Course"])
    return pd.concat(all_records, ignore_index=True).drop_duplicates().fillna("")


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


if "authed" not in st.session_state:
    st.session_state.authed = False

if not st.session_state.authed:
    st.title("تسجيل دخول الإدارة")
    pw = st.text_input("كلمة المرور:", type="password")
    if st.button("دخول", type="primary"):
        if pw == str(st.secrets["admin_password"]):
            st.session_state.authed = True
            st.rerun()
        else:
            st.error("كلمة المرور غير صحيحة.")
    st.stop()

settings = get_settings()
st.title(f"إدارة — {settings['event_name']}")

if st.button("تسجيل خروج"):
    st.session_state.authed = False
    st.rerun()

tab1, tab2, tab3, tab4 = st.tabs([
    "⚙️ الإعدادات والتقديم",
    "📤 رفع الإكسيل",
    "📊 متابعة المرشدين",
    "🖨️ تصدير PDF و Excel",
])

with tab1:
    new_event = st.text_input("اسم الـ Event / نوع الطلب:", value=settings["event_name"])
    new_status = st.radio(
        "حالة التقديم للمرشدين:",
        ["Open", "Closed"],
        index=0 if settings["registration_status"] == "Open" else 1,
        horizontal=True,
    )
    new_max = st.number_input(
        "الحد الأقصى للمواد لكل طالب:",
        min_value=1,
        max_value=20,
        value=int(settings.get("max_courses_per_student", "5") or 5),
    )
    new_ack = st.text_area(
        "نص الإقرار / الملاحظات في تقرير المرشدين (PDF):",
        value=settings.get("acknowledgment_note", DEFAULT_ACK_NOTE),
        height=110,
    )
    if st.button("حفظ الإعدادات", type="primary"):
        updated_settings = dict(settings)
        updated_settings["event_name"] = new_event.strip()
        updated_settings["registration_status"] = new_status
        updated_settings["max_courses_per_student"] = str(new_max)
        updated_settings["acknowledgment_note"] = new_ack.strip()
        save_settings(updated_settings)
        st.success("تم حفظ الإعدادات ونص التقرير في Google Sheets.")
        st.rerun()

with tab2:
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**ملف تسجيل المواد (.xlsx)**")
        reg_file = st.file_uploader("اختر الملف", type=["xlsx"], key="reg_up")
        if reg_file and st.button("تحديث المواد"):
            df_reg = parse_registration_excel(reg_file)
            if not df_reg.empty:
                replace_sheet("Registrations_Data", [df_reg.columns.tolist()] + df_reg.values.tolist())
            st.success(f"تم تحديث {len(df_reg)} سجل.")

    with c2:
        st.markdown("**ملف المرشدين (.xlsx) — Code | Student Name | Academic Guide**")
        adv_file = st.file_uploader("اختر الملف", type=["xlsx"], key="adv_up")
        if adv_file and st.button("تحديث المرشدين"):
            df_adv = parse_advisors_excel(adv_file)
            if not df_adv.empty:
                replace_sheet("Advisors_Data", [df_adv.columns.tolist()] + df_adv.values.tolist())
            st.success(f"تم تحديث {len(df_adv)} سجل.")

with tab3:
    adv_df = load_df("Advisors_Data")
    req_df = load_df("Event_Requests")
    if not req_df.empty and "Event_Name" in req_df.columns:
        req_ev = req_df[req_df["Event_Name"].astype(str).str.strip() == settings["event_name"]].copy()
    else:
        req_ev = pd.DataFrame()

    if not adv_df.empty:
        total_per_adv = (
            adv_df.assign(SID=adv_df["Student_ID"].apply(clean_id))
            .groupby("Advisor_Name")["SID"]
            .nunique()
            .reset_index(name="إجمالي الطلاب")
        )
        if not req_ev.empty:
            req_ev["SID"] = req_ev["Student_ID"].apply(clean_id)
            done_st = req_ev.groupby("Advisor_Name")["SID"].nunique().reset_index(name="طلاب تم تسجيلهم")
            done_cr = req_ev.groupby("Advisor_Name").size().reset_index(name="إجمالي المواد المسجلة")
            summary = (
                total_per_adv.merge(done_st, on="Advisor_Name", how="left")
                .merge(done_cr, on="Advisor_Name", how="left")
                .fillna(0)
            )
            summary["طلاب تم تسجيلهم"] = summary["طلاب تم تسجيلهم"].astype(int)
            summary["إجمالي المواد المسجلة"] = summary["إجمالي المواد المسجلة"].astype(int)
        else:
            summary = total_per_adv
            summary["طلاب تم تسجيلهم"] = 0
            summary["إجمالي المواد المسجلة"] = 0
        st.dataframe(summary, use_container_width=True)
    else:
        st.info("لا توجد بيانات مرشدين بعد.")

with tab4:
    req_df = load_df("Event_Requests")
    if req_df.empty:
        st.info("لا توجد طلبات مسجلة بعد.")
    else:
        ev_col = _pick_col(req_df, ["Event_Name", "event_name", "Event"])
        crs_col = _pick_col(req_df, ["Course", "course"])

        if ev_col:
            req_ev = req_df[req_df[ev_col].astype(str).str.strip() == settings["event_name"]].copy()
        else:
            req_ev = req_df.copy()

        st.dataframe(req_ev, use_container_width=True)

        if not req_ev.empty:
            safe_ev = re.sub(r"[^\w\-]+", "_", settings["event_name"])
            ex_c1, ex_c2 = st.columns(2)
            with ex_c1:
                excel_buf = io.BytesIO()
                with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
                    req_ev.to_excel(writer, index=False, sheet_name="Requests")
                st.download_button(
                    "📥 تحميل ملف Excel كامل (شامل اسم المرشد)",
                    data=excel_buf.getvalue(),
                    file_name=f"{safe_ev}_Requests.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            with ex_c2:
                csv_bytes = req_ev.to_csv(index=False).encode("utf-8-sig")
                st.download_button(
                    "📥 تحميل ملف CSV كامل (شامل اسم المرشد)",
                    data=csv_bytes,
                    file_name=f"{safe_ev}_Requests.csv",
                    mime="text/csv",
                )

            st.divider()

        if not req_ev.empty and crs_col:
            st.markdown("### 📄 تصدير كشوفات PDF")
            pdf_mode = st.radio(
                "هل الكشف المطلوب تصديره **تظلم** أم **قايمة (لجنة امتحانية)**؟",
                ["قايمة (لجنة امتحانية)", "تظلم"],
                horizontal=True,
                key="pdf_export_mode",
            )

            courses_list = sorted(
                req_ev[crs_col].dropna().astype(str).str.strip().replace("", pd.NA).dropna().unique().tolist()
            )
            col1, col2 = st.columns(2)
            with col1:
                sel_course = st.selectbox("اختر مادة:", courses_list)
                if st.button("توليد PDF للمادة"):
                    sub_c = req_ev[req_ev[crs_col].astype(str).str.strip() == sel_course]
                    pdf_data = build_course_pdf_bytes(
                        settings["event_name"], sel_course, sub_c, export_mode=pdf_mode
                    )
                    safe_name = re.sub(r"[^\w\-]+", "_", sel_course)
                    st.download_button(
                        f"تحميل {safe_name}.pdf",
                        data=pdf_data,
                        file_name=f"{safe_name}.pdf",
                        mime="application/pdf",
                    )
            with col2:
                if st.button("توليد ZIP لكل المواد"):
                    zip_buf = io.BytesIO()
                    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                        for c in courses_list:
                            sub_c = req_ev[req_ev[crs_col].astype(str).str.strip() == c]
                            pdf_bytes = build_course_pdf_bytes(
                                settings["event_name"], c, sub_c, export_mode=pdf_mode
                            )
                            safe_c = re.sub(r"[^\w\-]+", "_", c)
                            zf.writestr(f"{safe_c}.pdf", pdf_bytes)
                    st.download_button(
                        "تحميل كل المواد (ZIP)",
                        data=zip_buf.getvalue(),
                        file_name=f"{re.sub(r'[^\w\-]+', '_', settings['event_name'])}_PDFs.zip",
                        mime="application/zip",
                    )
