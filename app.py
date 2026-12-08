import hashlib
import io
import os
import re
import zipfile
from datetime import datetime

import pandas as pd
import requests
import streamlit as st
from weasyprint import HTML

st.set_page_config(page_title="بوابة تسجيل الفعاليات الأكاديمية", layout="wide")


def clean_id(val) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    return re.sub(r"\.0$", "", s).strip()


def hash_val(val: str) -> str:
    return hashlib.sha256(val.strip().encode()).hexdigest()


def split_course_code_name(course_full: str):
    if "|" in course_full:
        parts = course_full.split("|", 1)
        return parts[0].strip(), parts[1].strip()
    return "", course_full.strip()


def call_sheet_api(action: str, sheet_name: str, rows=None) -> dict:
    url = st.secrets["apps_script_url"]
    token = st.secrets["apps_script_token"]
    payload = {"token": token, "action": action, "sheet": sheet_name}
    if rows is not None:
        payload["rows"] = rows
    resp = requests.post(url, json=payload, timeout=30)
    resp.raise_for_status()
    data = resp.json()
    if data.get("status") != "ok":
        raise RuntimeError(data.get("message", "Sheet API Error"))
    return data


def load_df(sheet_name: str) -> pd.DataFrame:
    res = call_sheet_api("get_all", sheet_name)
    records = res.get("records", [])
    return pd.DataFrame(records)


def replace_sheet(sheet_name: str, rows: list):
    call_sheet_api("replace_all", sheet_name, rows=rows)


def append_sheet(sheet_name: str, rows: list):
    call_sheet_api("append_rows", sheet_name, rows=rows)


def get_settings() -> dict:
    defaults = {
        "event_name": "Makeup Exam - Fall 2026",
        "registration_status": "Open",
        "max_courses_per_student": "5",
    }
    try:
        df = load_df("Settings")
    except Exception:
        return defaults
    if df.empty or "Key" not in df.columns or "Value" not in df.columns:
        return defaults
    for _, row in df.iterrows():
        k = str(row["Key"]).strip()
        v = str(row["Value"]).strip()
        if k:
            defaults[k] = v
    return defaults


def save_settings(settings_dict: dict):
    rows = [["Key", "Value"]] + [[k, str(v)] for k, v in settings_dict.items()]
    replace_sheet("Settings", rows)


def parse_registration_excel(uploaded_file) -> pd.DataFrame:
    xls = pd.ExcelFile(uploaded_file)
    all_records = []
    for sheet in xls.sheet_names:
        raw_df = pd.read_excel(uploaded_file, sheet_name=sheet, header=None)
        if raw_df.shape[0] < 4:
            continue
        course_title = str(raw_df.iloc[0, 0]).strip()
        headers = raw_df.iloc[2].tolist()
        data_df = raw_df.iloc[3:].copy()
        data_df.columns = headers
        if "Code" in data_df.columns and "Student Name" in data_df.columns:
            data_df = data_df.dropna(subset=["Code"])
            data_df["Code"] = data_df["Code"].apply(clean_id)
            data_df["Student Name"] = data_df["Student Name"].astype(str).str.strip()
            data_df["Course"] = course_title
            all_records.append(data_df[["Code", "Student Name", "Course"]])
    if not all_records:
        return pd.DataFrame(columns=["Code", "Student Name", "Course"])
    return pd.concat(all_records, ignore_index=True).drop_duplicates()


def build_course_pdf_bytes(event_title: str, course_full: str, students_df: pd.DataFrame) -> bytes:
    course_code, course_name = split_course_code_name(course_full)
    students_sorted = students_df.sort_values(by="Student_ID").reset_index(drop=True)
    total_count = len(students_sorted)

    base_dir = os.path.dirname(os.path.abspath(__file__))
    right_logo_path = os.path.join(base_dir, "logo_right.png")
    left_logo_path = os.path.join(base_dir, "logo_left.png")

    if os.path.exists(right_logo_path):
        right_logo_html = (
            f'<img src="file://{right_logo_path}" alt="NVU Logo" '
            f'style="height: 58px; width: auto; object-fit: contain;">'
        )
    else:
        right_logo_html = (
            '<div style="display:inline-block;border:1.5px solid #222;'
            'padding:6px 12px;font-weight:bold;">NVU</div>'
        )

    if os.path.exists(left_logo_path):
        left_logo_html = (
            f'<img src="file://{left_logo_path}" alt="Faculty Logo" '
            f'style="height: 46px; width: auto; object-fit: contain;">'
        )
    else:
        left_logo_html = (
            '<div style="font-size:9pt;font-weight:bold;">'
            "Faculty of Oral and Dental Medicine<br>كلية طب الفم والأسنان</div>"
        )

    rows_html = ""
    for idx, row in students_sorted.iterrows():
        rows_html += f"""
        <tr>
            <td>{idx + 1}</td>
            <td>{clean_id(row['Student_ID'])}</td>
            <td>{str(row['Student_Name']).strip()}</td>
            <td></td>
        </tr>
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
  .top-header {{
    display: table;
    width: 100%;
    margin-bottom: 6px;
  }}
  .top-right {{
    display: table-cell;
    width: 25%;
    text-align: right;
    vertical-align: middle;
  }}
  .top-center {{
    display: table-cell;
    width: 35%;
    text-align: center;
    vertical-align: middle;
  }}
  .top-left {{
    display: table-cell;
    width: 40%;
    text-align: left;
    vertical-align: middle;
  }}
  .event-title {{
    text-align: center;
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif;
    font-size: 13.5pt;
    font-weight: bold;
    margin: 6px 0 10px 0;
  }}
  table.meta-table {{
    width: 100%;
    border-collapse: collapse;
    margin-bottom: 10px;
    direction: ltr;
  }}
  table.meta-table td {{
    border: 1px solid #1a1a1a;
    padding: 6px 8px;
    text-align: center;
    font-size: 10pt;
  }}
  table.meta-table td.label-cell {{
    font-weight: bold;
    width: 15%;
    background-color: #f3f4f6;
  }}
  table.meta-table td.val-cell {{
    width: 35%;
    font-weight: bold;
  }}
  .sub-bar {{
    display: table;
    width: 100%;
    margin: 8px 0;
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif;
    font-weight: bold;
    font-size: 9.5pt;
  }}
  .sub-bar-right {{
    display: table-cell;
    text-align: right;
    width: 55%;
  }}
  .sub-bar-left {{
    display: table-cell;
    text-align: left;
    width: 45%;
  }}
  table.students-table {{
    width: 100%;
    border-collapse: collapse;
    margin-bottom: 10px;
  }}
  table.students-table th, table.students-table td {{
    border: 1px solid #1a1a1a;
    padding: 6px 8px;
    text-align: center;
    font-size: 10pt;
  }}
  table.students-table th {{
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif;
    background-color: #eceff1;
    font-weight: bold;
    font-size: 9.5pt;
  }}
  tr {{ page-break-inside: avoid; }}
  .counts-bar {{
    display: table;
    width: 100%;
    margin: 8px 0;
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif;
    font-weight: bold;
    font-size: 9.5pt;
  }}
  .counts-right {{
    display: table-cell;
    text-align: right;
    width: 50%;
  }}
  .counts-left {{
    display: table-cell;
    text-align: left;
    width: 50%;
  }}
  table.absence-table {{
    width: 100%;
    border-collapse: collapse;
    margin-bottom: 16px;
  }}
  table.absence-table th, table.absence-table td {{
    border: 1px solid #1a1a1a;
    padding: 5px 6px;
    text-align: center;
    font-size: 9.5pt;
    height: 24px;
  }}
  table.absence-table th {{
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif;
    background-color: #eceff1;
    font-weight: bold;
  }}
  .sig-footer {{
    display: table;
    width: 100%;
    margin-top: 16px;
    font-family: 'Noto Kufi Arabic', 'Noto Sans Arabic', sans-serif;
    font-weight: bold;
    font-size: 10.5pt;
  }}
  .sig-right {{
    display: table-cell;
    text-align: center;
    width: 50%;
  }}
  .sig-left {{
    display: table-cell;
    text-align: center;
    width: 50%;
  }}
</style>
</head>
<body>

  <div class="top-header">
    <div class="top-right">
      {right_logo_html}
    </div>
    <div class="top-center"></div>
    <div class="top-left">
      {left_logo_html}
    </div>
  </div>

  <div class="event-title">{event_title}</div>

  <table class="meta-table">
    <tr>
      <td class="label-cell">Subject</td>
      <td class="val-cell">{course_name}</td>
      <td class="label-cell">Date</td>
      <td class="val-cell"></td>
    </tr>
    <tr>
      <td class="label-cell">Code</td>
      <td class="val-cell">{course_code}</td>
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
        <th style="width: 18%;">ID</th>
        <th style="width: 40%;">اسم الطالب</th>
        <th style="width: 35%;">التوقيع كتابياً</th>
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

</body>
</html>"""
    return HTML(string=html_content, base_url=base_dir).write_pdf()


if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
    st.session_state.role = None
    st.session_state.user = None

settings = get_settings()
st.title(f"🎓 {settings['event_name']}")

if not st.session_state.logged_in:
    st.subheader("تسجيل الدخول")
    try:
        passwords_df = load_df("Passwords")
    except Exception:
        passwords_df = pd.DataFrame(columns=["Advisor_Name", "Password"])

    advisors_list = (
        passwords_df["Advisor_Name"].dropna().astype(str).str.strip().unique().tolist()
        if not passwords_df.empty and "Advisor_Name" in passwords_df.columns
        else []
    )
    users_list = ["Admin"] + advisors_list

    selected_user = st.selectbox("اختر الحساب:", users_list)
    password_input = st.text_input("كلمة المرور:", type="password")

    if st.button("دخول", type="primary"):
        if selected_user == "Admin":
            admin_secret = str(st.secrets["admin_password"])
            if password_input == admin_secret or hash_val(password_input) == admin_secret:
                st.session_state.logged_in = True
                st.session_state.role = "Admin"
                st.session_state.user = "Admin"
                st.rerun()
            else:
                st.error("كلمة مرور الأدمن غير صحيحة.")
        else:
            row = passwords_df[passwords_df["Advisor_Name"].astype(str).str.strip() == selected_user]
            if not row.empty:
                stored_pw = str(row.iloc[0]["Password"]).strip()
                if password_input == stored_pw or hash_val(password_input) == stored_pw:
                    st.session_state.logged_in = True
                    st.session_state.role = "Advisor"
                    st.session_state.user = selected_user
                    st.rerun()
                else:
                    st.error("كلمة المرور غير صحيحة.")
            else:
                st.error("الحساب غير موجود.")

elif st.session_state.role == "Advisor":
    advisor_name = st.session_state.user
    st.sidebar.info(f"المرشد الأكاديمي:\n**{advisor_name}**")
    st.sidebar.write(f"الـ Event: **{settings['event_name']}**")
    if st.sidebar.button("تسجيل خروج"):
        st.session_state.logged_in = False
        st.session_state.role = None
        st.session_state.user = None
        st.rerun()

    if settings.get("registration_status") != "Open":
        st.warning("⛔ التسجيل مغلق حالياً من قِبل الإدارة.")
        st.stop()

    adv_df = load_df("Advisors_Data")
    reg_df = load_df("Registrations_Data")
    req_df = load_df("Event_Requests")
    max_allowed = int(settings.get("max_courses_per_student", "5") or 5)

    if adv_df.empty or reg_df.empty:
        st.warning("لم يتم رفع البيانات الأساسية بعد من قِبل الأدمن.")
        st.stop()

    my_students = adv_df[adv_df["Advisor_Name"].astype(str).str.strip() == advisor_name].copy()
    if my_students.empty:
        st.info("لا يوجد طلاب مسندون إليك حالياً.")
        st.stop()

    my_students["SID"] = my_students["Student_ID"].apply(clean_id)
    my_students["Label"] = (
        my_students["SID"] + " - " + my_students["Student_Name"].astype(str).str.strip()
    )

    st.subheader(f"طلابك ({len(my_students)} طالب)")
    selected_label = st.selectbox("اختر الطالب:", my_students["Label"].tolist())
    selected_id = selected_label.split(" - ", 1)[0].strip()
    selected_name = selected_label.split(" - ", 1)[1].strip()

    student_courses = sorted(
        reg_df[reg_df["Code"].apply(clean_id) == selected_id]["Course"]
        .dropna()
        .unique()
        .tolist()
    )

    if not student_courses:
        st.error("لا توجد مواد مسجلة لهذا الطالب في ملف التسجيل.")
    else:
        existing_courses = []
        if not req_df.empty:
            sub = req_df[
                (req_df["Student_ID"].apply(clean_id) == selected_id)
                & (req_df["Event_Name"].astype(str).str.strip() == settings["event_name"])
            ]
            existing_courses = sub["Course"].astype(str).str.strip().tolist()

        if existing_courses:
            st.info(f"مواد مسجلة مسبقاً للطالب في هذا الـ Event: {', '.join(existing_courses)}")

        st.write(f"**اختر المواد للطالب ({selected_name}) — الحد الأقصى {max_allowed}:**")
        chosen_courses = []
        for idx, course in enumerate(student_courses):
            already_done = course in existing_courses
            checked = st.checkbox(
                f"{course}" + (" (مسجل مسبقاً)" if already_done else ""),
                value=already_done,
                disabled=already_done,
                key=f"chk_{advisor_name}_{selected_id}_{idx}",
            )
            if checked and not already_done:
                chosen_courses.append(course)

        notes = st.text_input("ملاحظات (اختياري):")

        if st.button("حفظ الاختيارات", type="primary"):
            if not chosen_courses:
                st.warning("اختر مادة جديدة واحدة على الأقل.")
            elif len(set(existing_courses + chosen_courses)) > max_allowed:
                st.error(f"تجاوزت الحد الأقصى المسموح ({max_allowed} مواد) لهذا الطالب.")
            else:
                ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                new_rows = [
                    [
                        ts,
                        settings["event_name"],
                        advisor_name,
                        selected_id,
                        selected_name,
                        c,
                        notes.strip(),
                    ]
                    for c in chosen_courses
                ]
                append_sheet("Event_Requests", new_rows)
                st.success(f"تم حفظ {len(new_rows)} مادة بنجاح.")
                st.rerun()

    st.divider()
    st.subheader("الطلبات المسجلة باسمك في هذا الـ Event")
    if not req_df.empty:
        mine = req_df[
            (req_df["Advisor_Name"].astype(str).str.strip() == advisor_name)
            & (req_df["Event_Name"].astype(str).str.strip() == settings["event_name"])
        ]
        st.dataframe(mine, use_container_width=True)

elif st.session_state.role == "Admin":
    st.sidebar.success("الدخول بصلاحية: Admin")
    st.sidebar.write(f"الـ Event: **{settings['event_name']}**")
    status_badge = "🟢 Open (مفتوح)" if settings["registration_status"] == "Open" else "🔴 Closed (مغلق)"
    st.sidebar.write(f"الحالة: **{status_badge}**")
    if st.sidebar.button("تسجيل خروج"):
        st.session_state.logged_in = False
        st.session_state.role = None
        st.session_state.user = None
        st.rerun()

    tab1, tab2, tab3, tab4 = st.tabs([
        "⚙️ فتح/قفل التقديم والإعدادات",
        "📤 رفع الملفات",
        "📊 متابعة المرشدين",
        "🖨️ كشوفات PDF والتصدير",
    ])

    with tab1:
        st.subheader("التحكم في التقديم وإعدادات الـ Event")
        new_event = st.text_input("اسم الـ Event (يظهر في عنوان الكشوفات):", value=settings["event_name"])
        new_status = st.radio(
            "حالة التقديم للمرشدين الأكاديميين:",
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
        if st.button("حفظ الإعدادات", type="primary"):
            save_settings({
                "event_name": new_event.strip(),
                "registration_status": new_status,
                "max_courses_per_student": str(new_max),
            })
            st.success("تم حفظ الإعدادات وتحديث حالة التقديم.")
            st.rerun()

        st.divider()
        st.subheader("إضافة / تحديث كلمة مرور مرشد")
        adv_n = st.text_input("اسم المرشد (مطابق للعمود C في ملف المرشدين):")
        adv_p = st.text_input("كلمة المرور:", type="password")
        if st.button("حفظ كلمة مرور المرشد"):
            if adv_n.strip() and adv_p.strip():
                pw_df = load_df("Passwords")
                if pw_df.empty:
                    pw_df = pd.DataFrame(columns=["Advisor_Name", "Password"])
                pw_df["Advisor_Name"] = pw_df["Advisor_Name"].astype(str).str.strip()
                mask = pw_df["Advisor_Name"] == adv_n.strip()
                if mask.any():
                    pw_df.loc[mask, "Password"] = adv_p.strip()
                else:
                    pw_df = pd.concat(
                        [
                            pw_df,
                            pd.DataFrame([{"Advisor_Name": adv_n.strip(), "Password": adv_p.strip()}]),
                        ],
                        ignore_index=True,
                    )
                replace_sheet("Passwords", [pw_df.columns.tolist()] + pw_df.values.tolist())
                st.success("تم الحفظ.")
            else:
                st.warning("أدخل اسم المرشد وكلمة المرور.")

    with tab2:
        st.subheader("رفع وتحديث ملفات الإكسيل")
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("**1. ملف تسجيل المواد (Courses Registrations)**")
            reg_file = st.file_uploader("اختر ملف (.xlsx)", type=["xlsx"], key="up_reg")
            if reg_file and st.button("رفع وتحديث المواد"):
                with st.spinner("جاري التحليل والرفع..."):
                    df_reg = parse_registration_excel(reg_file)
                    if not df_reg.empty:
                        replace_sheet("Registrations_Data", [df_reg.columns.tolist()] + df_reg.values.tolist())
                    st.success(f"تم تحديث {len(df_reg)} سجل.")

        with c2:
            st.markdown("**2. ملف المرشدين (Col A: ID, Col B: Name, Col C: Advisor)**")
            adv_file = st.file_uploader("اختر ملف (.xlsx)", type=["xlsx"], key="up_adv")
            if adv_file and st.button("رفع وتحديث المرشدين"):
                with st.spinner("جاري الرفع..."):
                    df_adv = pd.read_excel(adv_file)
                    df_adv = df_adv.iloc[:, :3].dropna(how="all")
                    df_adv.columns = ["Student_ID", "Student_Name", "Advisor_Name"]
                    df_adv["Student_ID"] = df_adv["Student_ID"].apply(clean_id)
                    df_adv["Student_Name"] = df_adv["Student_Name"].astype(str).str.strip()
                    df_adv["Advisor_Name"] = df_adv["Advisor_Name"].astype(str).str.strip()
                    df_adv = df_adv[(df_adv["Student_ID"] != "") & (df_adv["Advisor_Name"] != "")]

                    if not df_adv.empty:
                        replace_sheet("Advisors_Data", [df_adv.columns.tolist()] + df_adv.values.tolist())
                    st.success(f"تم تحديث {len(df_adv)} سجل.")

    with tab3:
        st.subheader("متابعة عدد الطلاب والطلبات لكل مرشد")
        adv_df = load_df("Advisors_Data")
        req_df = load_df("Event_Requests")
        if not req_df.empty and "Event_Name" in req_df.columns:
            req_ev = req_df[
                req_df["Event_Name"].astype(str).str.strip() == settings["event_name"]
            ].copy()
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
                done_st = (
                    req_ev.groupby("Advisor_Name")["SID"]
                    .nunique()
                    .reset_index(name="طلاب تم تسجيلهم")
                )
                done_cr = (
                    req_ev.groupby("Advisor_Name")
                    .size()
                    .reset_index(name="إجمالي المواد المسجلة")
                )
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
            st.info("ارفع ملف المرشدين أولاً.")

    with tab4:
        st.subheader("تصدير كشوفات PDF لكل مادة")
        req_df = load_df("Event_Requests")
        if req_df.empty:
            st.info("لا توجد طلبات مسجلة بعد.")
        else:
            req_ev = req_df[
                req_df["Event_Name"].astype(str).str.strip() == settings["event_name"]
            ].copy()
            st.dataframe(req_ev, use_container_width=True)

            if not req_ev.empty:
                courses_list = sorted(req_ev["Course"].dropna().astype(str).str.strip().unique().tolist())
                col_pdf1, col_pdf2 = st.columns(2)

                with col_pdf1:
                    sel_course = st.selectbox("تحميل كشف PDF لمادة محددة:", courses_list)
                    if st.button("توليد PDF للمادة المختارة"):
                        sub_c = req_ev[req_ev["Course"].astype(str).str.strip() == sel_course]
                        pdf_data = build_course_pdf_bytes(settings["event_name"], sel_course, sub_c)
                        safe_name = re.sub(r"[^\w\-]+", "_", sel_course)
                        st.download_button(
                            label=f"📥 تحميل {safe_name}.pdf",
                            data=pdf_data,
                            file_name=f"{safe_name}.pdf",
                            mime="application/pdf",
                        )

                with col_pdf2:
                    st.markdown("**تحميل كل المواد دفعة واحدة (ملف ZIP):**")
                    if st.button("توليد ملف ZIP لكل المواد"):
                        zip_buffer = io.BytesIO()
                        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                            for c in courses_list:
                                sub_c = req_ev[req_ev["Course"].astype(str).str.strip() == c]
                                pdf_bytes = build_course_pdf_bytes(settings["event_name"], c, sub_c)
                                safe_c = re.sub(r"[^\w\-]+", "_", c)
                                zf.writestr(f"{safe_c}.pdf", pdf_bytes)
                        st.download_button(
                            label="📦 تحميل جميع كشوفات المواد (ZIP)",
                            data=zip_buffer.getvalue(),
                            file_name=f"{re.sub(r'[^\\w\\-]+', '_', settings['event_name'])}_PDFs.zip",
                            mime="application/zip",
                        )