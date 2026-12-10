from datetime import datetime, timedelta
from difflib import SequenceMatcher
import email.utils
from email.message import EmailMessage
import html
import io
import os
import re
import smtplib
import ssl
import time
import zipfile
import pandas as pd
import requests
from requests.exceptions import ReadTimeout, RequestException
import streamlit as st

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


def extract_course_code_and_title(text: str) -> tuple:
    if text is None or pd.isna(text):
        return "", ""
    s = " ".join(str(text).strip().split())
    if not s:
        return "", ""

    if "|" in s:
        p0, p1 = [x.strip() for x in s.split("|", 1)]
        if re.match(r"^[A-Za-z]{2,6}\s*\d{2,4}[A-Za-z]?$", p0, flags=re.IGNORECASE):
            return " ".join(p0.upper().split()), " ".join(p1.split())
        if re.match(r"^[A-Za-z]{2,6}\s*\d{2,4}[A-Za-z]?$", p1, flags=re.IGNORECASE):
            return " ".join(p1.upper().split()), " ".join(p0.split())
        s = f"{p0} - {p1}".strip(" -")

    m_paren = re.search(r"\(([A-Za-z]{2,6}\s*\d{2,4}[A-Za-z]?)\)", s)
    if m_paren:
        code = " ".join(m_paren.group(1).upper().split())
        title = re.sub(r"\s*\([^)]*\)\s*", " ", s).strip(" -|–—")
        title = re.sub(r"\s*[-–—]+\s*$", "", title).strip()
        return code, " ".join(title.split())

    m_prefix = re.match(r"^([A-Za-z]{2,6}\s*\d{2,4}[A-Za-z]?)\s*[-–—:|]+\s*(.+)$", s)
    if m_prefix:
        code = " ".join(m_prefix.group(1).upper().split())
        title = re.sub(r"\s*[-–—]+\s*$", "", m_prefix.group(2).strip()).strip()
        return code, " ".join(title.split())

    m_suffix = re.match(r"^(.+?)\s*[-–—]+\s*([A-Za-z]{2,6}\s*\d{2,4}[A-Za-z]?)$", s)
    if m_suffix:
        title = " ".join(m_suffix.group(1).strip().split())
        code = " ".join(m_suffix.group(2).upper().split())
        return code, title

    return "", " ".join(s.split())


def format_code_dash_name(text: str) -> str:
    code, title = extract_course_code_and_title(text)
    if code and title:
        return f"{code} - {title}"
    if code:
        return code
    return title or str(text or "").strip()


def normalize_course_key(text: str) -> str:
    if text is None or pd.isna(text):
        return ""
    code, title = extract_course_code_and_title(text)
    if code:
        return re.sub(r"\s+", "", code.upper())
    return re.sub(r"\s+", "", title.upper())


def split_course_code_name(course_full: str):
    if "|" in course_full:
        parts = course_full.split("|", 1)
        return parts[0].strip(), parts[1].strip()
    code, title = extract_course_code_and_title(course_full)
    return code, title


def _pick_col(df: pd.DataFrame, candidates: list, fallback_idx: int = None) -> str:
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
            row_map = {headers[i]: nr[i] if i < len(nr) else "" for i in range(len(headers))}
            mapped_new.append([row_map.get(c, "") for c in cols])
        full_rows = [cols] + existing_matrix + mapped_new
    replace_sheet(sheet_name, full_rows)


# ---------------- Deadline & Countdown Helpers ----------------

def get_settings() -> dict:
    defaults = {
        "event_name": "Makeup Exam - Fall 2026",
        "registration_status": "Open",
        "deadline_datetime": "",
        "allow_late_submissions": "No",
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


def parse_deadline_dt(raw_str: str):
    s = str(raw_str or "").strip()
    if not s:
        return None
    for fmt in (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y/%m/%d %H:%M:%S",
        "%Y/%m/%d %H:%M",
        "%d/%m/%Y %H:%M:%S",
        "%d/%m/%Y %H:%M",
        "%Y-%m-%d",
    ):
        try:
            dt = datetime.strptime(s, fmt)
            if fmt == "%Y-%m-%d":
                dt = dt.replace(hour=23, minute=59, second=59)
            return dt
        except ValueError:
            continue
    return None


def evaluate_submission_window(settings: dict, now_dt: datetime = None) -> dict:
    now = now_dt or datetime.now()
    manual_open = str(settings.get("registration_status", "Open")).strip().lower() == "open"
    allow_late = str(settings.get("allow_late_submissions", "No")).strip().lower() in ("yes", "true", "1", "نعم")
    deadline_dt = parse_deadline_dt(settings.get("deadline_datetime", ""))

    past_deadline = bool(deadline_dt is not None and now >= deadline_dt)

    if not manual_open:
        is_open_for_submission = False
        is_late_mode = False
        status_code = "Closed"
        status_label = "Closed (مغلق يدوياً)"
    elif past_deadline and not allow_late:
        is_open_for_submission = False
        is_late_mode = False
        status_code = "Expired_Closed"
        status_label = "Closed — Deadline Ended (انتهى الموعد وأُغلق)"
    elif past_deadline and allow_late:
        is_open_for_submission = True
        is_late_mode = True
        status_code = "Late_Window"
        status_label = "Open — Late Submissions (تسجيل متأخر Late)"
    else:
        is_open_for_submission = True
        is_late_mode = False
        status_code = "Open_OnTime"
        status_label = "Open — On Time (مفتوح في الموعد)"

    return {
        "now": now,
        "deadline_dt": deadline_dt,
        "past_deadline": past_deadline,
        "allow_late": allow_late,
        "manual_open": manual_open,
        "is_open_for_submission": is_open_for_submission,
        "is_late_mode": is_late_mode,
        "status_code": status_code,
        "status_label": status_label,
        "submission_tag": "Late" if is_late_mode else "On Time",
    }


def render_live_countdown(deadline_dt: datetime, allow_late: bool, manual_open: bool):
    if deadline_dt is None:
        st.info("لم يتم تحديد موعد Deadline بعد. يمكنك ضبطه من تبويب **⚙️ الإعدادات والـ Deadline**.")
        return

    target_ms = int(deadline_dt.timestamp() * 1000)
    dl_text = html.escape(deadline_dt.strftime("%Y-%m-%d %H:%M:%S"))
    late_note = (
        "السماح بالتسجيل المتأخر (وسم Late) مفعّل بعد انتهاء العد التنازلي."
        if allow_late
        else "سيتم إغلاق التقديم تلقائياً فور وصول العد التنازلي إلى الصفر."
    )
    manual_note = "" if manual_open else " (ملاحظة: حالة التقديم الأساسية مضبوطة حالياً على Closed)"

    countdown_html = f"""
    <div style="background:#f8fafc;border:1px solid #cbd5e1;border-right:5px solid #1f4e78;padding:12px 16px;border-radius:8px;margin:8px 0 14px 0;font-family:'Segoe UI',Tahoma,Arial,sans-serif;" dir="rtl">
      <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;">
        <div>
          <div style="font-size:13px;font-weight:700;color:#0f172a;">
            ⏳ العد التنازلي للـ Deadline: <span style="color:#1f4e78;direction:ltr;display:inline-block;">{dl_text}</span>
          </div>
          <div style="font-size:12px;color:#475569;margin-top:3px;">
            {html.escape(late_note)}{html.escape(manual_note)}
          </div>
        </div>
        <div id="adab-countdown-box" style="font-size:18px;font-weight:800;color:#b91c1c;background:#fff;border:1px solid #e2e8f0;padding:6px 14px;border-radius:6px;direction:ltr;">
          --d : --h : --m : --s
        </div>
      </div>
    </div>
    <script>
      (function() {{
        const target = {target_ms};
        const box = document.getElementById("adab-countdown-box");
        function tick() {{
          if (!box) return;
          const diff = target - Date.now();
          if (diff <= 0) {{
            box.innerText = "00d : 00h : 00m : 00s (DEADLINE REACHED)";
            box.style.color = "#991b1b";
            box.style.background = "#fef2f2";
            return;
          }}
          const totalSec = Math.floor(diff / 1000);
          const days = Math.floor(totalSec / 86400);
          const hours = Math.floor((totalSec % 86400) / 3600);
          const mins = Math.floor((totalSec % 3600) / 60);
          const secs = totalSec % 60;
          const pad = (n) => String(n).padStart(2, "0");
          box.innerText = `${{pad(days)}}d : ${{pad(hours)}}h : ${{pad(mins)}}m : ${{pad(secs)}}s`;
        }}
        tick();
        setInterval(tick, 1000);
      }})();
    </script>
    """
    st.components.v1.html(countdown_html, height=82)


# ---------------- Late Advisors & Email Alert Helpers ----------------

def compute_late_advisors_df(
    adv_df: pd.DataFrame,
    req_ev_df: pd.DataFrame,
    cred_df: pd.DataFrame,
    alerts_log_df: pd.DataFrame,
) -> pd.DataFrame:
    if adv_df is None or adv_df.empty:
        return pd.DataFrame()

    adv_id_col = _pick_col(adv_df, ["Student_ID", "Code", "ID"])
    adv_name_col = _pick_col(adv_df, ["Advisor_Name", "Academic Guide", "Advisor"])
    if not adv_id_col or not adv_name_col:
        return pd.DataFrame()

    email_by_norm = {}
    if cred_df is not None and not cred_df.empty:
        c_name_col = _pick_col(cred_df, ["Advisor_Name", "Academic Guide", "Advisor", "Username", "Name"])
        c_email_col = _pick_col(cred_df, ["Email", "Advisor_Email", "E-mail", "Mail"])
        if c_name_col and c_email_col:
            for _, cr in cred_df.iterrows():
                nm = " ".join(str(cr.get(c_name_col, "") or "").strip().split())
                em = str(cr.get(c_email_col, "") or "").strip()
                if nm and em:
                    email_by_norm[normalize_name(nm)] = em

    done_students_by_adv = {}
    submitted_rows_by_adv = {}
    if req_ev_df is not None and not req_ev_df.empty:
        r_sid_col = _pick_col(req_ev_df, ["Student_ID", "Code", "ID"])
        r_adv_col = _pick_col(req_ev_df, ["Advisor_Name", "Academic Guide", "Advisor"])
        if r_sid_col and r_adv_col:
            for _, rr in req_ev_df.iterrows():
                ak = normalize_name(rr.get(r_adv_col, ""))
                sk = clean_id(rr.get(r_sid_col, ""))
                if ak:
                    submitted_rows_by_adv[ak] = submitted_rows_by_adv.get(ak, 0) + 1
                    if sk:
                        done_students_by_adv.setdefault(ak, set()).add(sk)

    last_alert_by_adv = {}
    alert_count_by_adv = {}
    if alerts_log_df is not None and not alerts_log_df.empty:
        l_adv_col = _pick_col(alerts_log_df, ["Advisor_Name", "Advisor"])
        l_lvl_col = _pick_col(alerts_log_df, ["Alert_Level", "Level"])
        l_dt_col = _pick_col(alerts_log_df, ["Sent_At", "Timestamp", "Date"])
        l_st_col = _pick_col(alerts_log_df, ["Status"])
        if l_adv_col:
            for _, lr in alerts_log_df.iterrows():
                st_val = str(lr.get(l_st_col, "Sent") or "").strip().lower() if l_st_col else "sent"
                if st_val.startswith("failed"):
                    continue
                ak = normalize_name(lr.get(l_adv_col, ""))
                if not ak:
                    continue
                alert_count_by_adv[ak] = alert_count_by_adv.get(ak, 0) + 1
                lvl = str(lr.get(l_lvl_col, "") or "").strip() if l_lvl_col else ""
                dt_v = str(lr.get(l_dt_col, "") or "").strip() if l_dt_col else ""
                last_alert_by_adv[ak] = f"{lvl} ({dt_v})".strip(" ()")

    students_per_adv = {}
    display_name_by_adv = {}
    for _, ar in adv_df.iterrows():
        raw_adv = " ".join(str(ar.get(adv_name_col, "") or "").strip().split())
        sid = clean_id(ar.get(adv_id_col, ""))
        if not raw_adv:
            continue
        ak = normalize_name(raw_adv)
        display_name_by_adv.setdefault(ak, raw_adv)
        if sid:
            students_per_adv.setdefault(ak, set()).add(sid)

    rows = []
    for ak, adv_disp in sorted(display_name_by_adv.items(), key=lambda x: x[1].lower()):
        total_st = len(students_per_adv.get(ak, set()))
        done_st = len(done_students_by_adv.get(ak, set()))
        pending_st = max(0, total_st - done_st)
        rows.append({
            "Advisor_Name": adv_disp,
            "Email": email_by_norm.get(ak, ""),
            "Total_Students": total_st,
            "Submitted_Students": done_st,
            "Pending_Students": pending_st,
            "Submitted_Entries": submitted_rows_by_adv.get(ak, 0),
            "Alerts_Sent": alert_count_by_adv.get(ak, 0),
            "Last_Alert": last_alert_by_adv.get(ak, "—"),
        })

    df_out = pd.DataFrame(rows)
    if not df_out.empty:
        df_out = df_out.sort_values(by=["Pending_Students", "Advisor_Name"], ascending=[False, True]).reset_index(drop=True)
    return df_out


def build_alert_email_body(
    advisor_name: str,
    event_name: str,
    pending_count: int,
    deadline_str: str,
    alert_level: str,
    custom_note: str = "",
) -> tuple:
    dl_line = deadline_str.strip() if str(deadline_str or "").strip() else "Not specified"
    subject = f"[{alert_level}] Action Required: Student Registration — {event_name}"

    urgency_line = {
        "1st Alert": "This is a friendly reminder to complete the registration form for your students.",
        "2nd Alert": "This is a second reminder as the deadline is approaching. Please fill out the form for your students soon.",
        "3rd / Final Alert": "This is a final urgent alert before the deadline. Please complete the form for your students immediately.",
    }.get(alert_level, "Please complete the registration form for your students.")

    lines = [
        f"Dear Dr. {advisor_name},",
        "",
        urgency_line,
        f"You have to fill the form please for your students ({pending_count} pending student(s)) for: {event_name}.",
        f"Deadline: {dl_line}",
    ]
    if str(custom_note or "").strip():
        lines.extend(["", f"Note: {custom_note.strip()}"])
    lines.extend([
        "",
        "Best regards,",
        get_secret("smtp_from_name", "Academic Announcements & Control"),
    ])
    return subject, "\n".join(lines)


def send_alert_email(to_email: str, subject: str, body_text: str) -> tuple:
    smtp_host = get_secret("smtp_host")
    smtp_port_raw = get_secret("smtp_port", "587")
    smtp_user = get_secret("smtp_user")
    smtp_password = get_secret("smtp_password")
    from_email = get_secret("smtp_from_email") or smtp_user
    from_name = get_secret("smtp_from_name", "Announcements")
    use_ssl_raw = get_secret("smtp_use_ssl", "false").lower()

    if not smtp_host or not from_email:
        return False, "Missing SMTP configuration in st.secrets (smtp_host / smtp_from_email)"

    try:
        smtp_port = int(smtp_port_raw or "587")
    except ValueError:
        smtp_port = 587

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = email.utils.formataddr((from_name, from_email))
    msg["To"] = to_email
    msg.set_content(body_text)

    try:
        if use_ssl_raw in ("1", "true", "yes") or smtp_port == 465:
            ctx = ssl.create_default_context()
            with smtplib.SMTP_SSL(smtp_host, smtp_port, timeout=20, context=ctx) as server:
                if smtp_user and smtp_password:
                    server.login(smtp_user, smtp_password)
                server.send_message(msg)
        else:
            with smtplib.SMTP(smtp_host, smtp_port, timeout=20) as server:
                server.ehlo()
                try:
                    server.starttls(context=ssl.create_default_context())
                    server.ehlo()
                except Exception:
                    pass
                if smtp_user and smtp_password:
                    server.login(smtp_user, smtp_password)
                server.send_message(msg)
        return True, "Sent"
    except Exception as e:
        return False, str(e)


# ---------------- Excel & PDF Helpers ----------------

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


@st.cache_data(show_spinner=False)
def parse_schedule_excel_bytes(file_bytes: bytes, file_name: str) -> pd.DataFrame:
    bio = io.BytesIO(file_bytes)
    xls = pd.ExcelFile(bio)
    target_sheets = []
    if "Exam_Schedule" in xls.sheet_names:
        target_sheets = ["Exam_Schedule"]
    else:
        for sh in xls.sheet_names:
            if sh.strip().lower() != "guide":
                target_sheets.append(sh)
        if not target_sheets and xls.sheet_names:
            target_sheets = [xls.sheet_names[0]]

    frames = []
    for sh in target_sheets:
        df_sh = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sh).fillna("")
        if df_sh.empty:
            continue
        day_c = _pick_col(df_sh, ["Day", "day", "Weekday"], 0)
        date_c = _pick_col(df_sh, ["Date", "date"], 1)
        sess_c = _pick_col(df_sh, ["Session_Time", "Session", "Time", "Period"], 2)
        crs_c = _pick_col(df_sh, ["Course", "course", "Subject"], 3)
        notes_c = _pick_col(df_sh, ["Notes", "Note", "Remarks"], 4)

        norm_df = pd.DataFrame({
            "Day": df_sh[day_c].astype(str).str.strip() if day_c else "",
            "Date": df_sh[date_c].astype(str).str.strip() if date_c else "",
            "Session_Time": df_sh[sess_c].astype(str).str.strip() if sess_c else "",
            "Course": df_sh[crs_c].astype(str).str.strip() if crs_c else "",
            "Notes": df_sh[notes_c].astype(str).str.strip() if notes_c else "",
            "Source": f"{file_name} [{sh}]",
        })
        norm_df = norm_df[norm_df["Course"] != ""].copy()
        frames.append(norm_df)

    if not frames:
        return pd.DataFrame(columns=["Day", "Date", "Session_Time", "Course", "Notes", "Source"])
    return pd.concat(frames, ignore_index=True).fillna("")


def find_unmatched_course_suggestions(schedule_df: pd.DataFrame, reg_df: pd.DataFrame) -> list:
    if schedule_df.empty or reg_df.empty:
        return []
    crs_col = _pick_col(reg_df, ["Course", "course"])
    if not crs_col:
        return []

    reg_courses = sorted(
        {str(x).strip() for x in reg_df[crs_col].dropna() if str(x).strip()},
        key=lambda s: format_code_dash_name(s).lower(),
    )
    if not reg_courses:
        return []

    reg_by_key = {}
    reg_entries = []
    for rc in reg_courses:
        rk = normalize_course_key(rc)
        if rk:
            reg_by_key.setdefault(rk, []).append(rc)
        rcode, rtitle = extract_course_code_and_title(rc)
        rt_norm = re.sub(r"[^a-z0-9\u0600-\u06ff\s]", " ", (rtitle or rc).lower())
        rt_norm = " ".join(rt_norm.split())
        rt_tokens = {w for w in rt_norm.split() if len(w) > 2}
        reg_entries.append((rc, rcode.upper(), rt_norm, rt_tokens))

    sched_courses = sorted(
        {str(x).strip() for x in schedule_df["Course"].dropna() if str(x).strip()},
        key=lambda s: s.lower(),
    )

    suggestions = []
    for sc in sched_courses:
        sk = normalize_course_key(sc)
        if sk and sk in reg_by_key:
            continue

        scode, stitle = extract_course_code_and_title(sc)
        st_norm = re.sub(r"[^a-z0-9\u0600-\u06ff\s]", " ", (stitle or sc).lower())
        st_norm = " ".join(st_norm.split())
        st_tokens = {w for w in st_norm.split() if len(w) > 2}

        best_rc = reg_courses[0]
        best_score = 0.0
        for rc, rcode, rt_norm, rt_tokens in reg_entries:
            seq_ratio = SequenceMatcher(None, st_norm, rt_norm).ratio()
            token_overlap = (
                len(st_tokens & rt_tokens) / max(1, len(st_tokens | rt_tokens))
                if (st_tokens or rt_tokens)
                else 0.0
            )
            code_bonus = 0.25 if (scode and rcode and scode.replace(" ", "") == rcode.replace(" ", "")) else 0.0
            score = (0.60 * seq_ratio) + (0.35 * token_overlap) + code_bonus
            if score > best_score:
                best_score = score
                best_rc = rc

        sug_code, _ = extract_course_code_and_title(best_rc)
        suggestions.append({
            "schedule_course": sc,
            "suggested_course": best_rc,
            "suggested_code": sug_code,
            "similarity_pct": min(99, int(round(best_score * 100))),
            "all_reg_courses": reg_courses,
        })

    return suggestions


def _img_to_data_uri(img_path: str) -> str:
    import base64
    with open(img_path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("ascii")
    ext = os.path.splitext(img_path)[1].lower().lstrip(".") or "png"
    return f"data:image/{ext};base64,{b64}"


def _get_logos_html():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    right_logo_path = os.path.join(base_dir, "logo_right.png")
    left_logo_path = os.path.join(base_dir, "logo_left.png")

    if os.path.exists(right_logo_path):
        right_logo_html = (
            f'<img src="{_img_to_data_uri(right_logo_path)}" alt="Right Logo" '
            f'style="height: 54px; width: auto; object-fit: contain;">'
        )
    else:
        right_logo_html = (
            '<div style="display:inline-block;border:1.5px solid #222;'
            'padding:5px 10px;font-weight:bold;">NVU</div>'
        )

    if os.path.exists(left_logo_path):
        left_logo_html = (
            f'<img src="{_img_to_data_uri(left_logo_path)}" alt="Left Logo" '
            f'style="height: 42px; width: auto; object-fit: contain;">'
        )
    else:
        left_logo_html = (
            '<div style="font-size:8.5pt;font-weight:bold;">'
            "Faculty of Oral and Dental Medicine<br>كلية طب الفم والأسنان</div>"
        )
    return base_dir, right_logo_html, left_logo_html


def _print_toolbar_html() -> str:
    return """
    <div class="no-print" style="background:#1f4e78;color:#fff;padding:10px 16px;margin-bottom:14px;border-radius:6px;display:flex;justify-content:space-between;align-items:center;font-family:Arial,sans-serif;">
      <span>اضغط <b>طباعة / حفظ كـ PDF</b> واختر <b>Save as PDF</b> لحفظ الكشف بنفس تنسيق الجامعة.</span>
      <button onclick="window.print()" style="background:#ffffff;color:#1f4e78;border:none;padding:7px 16px;font-weight:bold;border-radius:4px;cursor:pointer;font-size:10pt;">🖨️ طباعة / حفظ كـ PDF</button>
    </div>
    """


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

    _, right_logo_html, left_logo_html = _get_logos_html()
    is_grievance = export_mode.strip().startswith("تظلم")

    rows_html = ""
    for idx, row in students_sorted.iterrows():
        rows_html += f"""
        <tr>
            <td>{idx + 1}</td>
            <td>{html.escape(row["_sid"])}</td>
            <td>{html.escape(row["_sname"])}</td>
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
        body_inner = f"""
  <div class="top-header">
    <div class="top-right">{right_logo_html}</div>
    <div class="top-center"></div>
    <div class="top-left">{left_logo_html}</div>
  </div>
  <div class="event-title">{html.escape(event_title)}</div>
  <table class="meta-table">
    <tr>
      <td class="label-cell">Subject</td>
      <td class="val-cell">{html.escape(course_name)}</td>
      <td class="label-cell">Date</td>
      <td class="val-cell"></td>
    </tr>
    <tr>
      <td class="label-cell">Code</td>
      <td class="val-cell">{html.escape(course_code)}</td>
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
<title>{html.escape(course_display)}</title>
<style>
  *, *::before, *::after {{ box-sizing: border-box; }}
  @page {{ size: A4; margin: 12mm 12mm; background-color: #ffffff; }}
  @media print {{ .no-print {{ display: none !important; }} }}
  body {{
    margin: 0 auto; max-width: 210mm; padding: 10px;
    font-family: 'Segoe UI', Tahoma, Arial, sans-serif;
    color: #111111; background-color: #ffffff; font-size: 10.5pt; line-height: 1.45;
  }}
  .top-header {{ display: table; width: 100%; margin-bottom: 6px; }}
  .top-right {{ display: table-cell; width: 25%; text-align: right; vertical-align: middle; }}
  .top-center {{ display: table-cell; width: 35%; text-align: center; vertical-align: middle; }}
  .top-left {{ display: table-cell; width: 40%; text-align: left; vertical-align: middle; }}
  .event-title {{ text-align: center; font-size: 13.5pt; font-weight: bold; margin: 8px 0 12px 0; }}
  table.meta-table {{ width: 100%; border-collapse: collapse; margin-bottom: 10px; direction: ltr; }}
  table.meta-table td {{ border: 1px solid #1a1a1a; padding: 6px 8px; text-align: center; font-size: 10pt; }}
  table.meta-table td.label-cell {{ font-weight: bold; width: 15%; background-color: #f3f4f6; }}
  table.meta-table td.val-cell {{ width: 35%; font-weight: bold; }}
  .sub-bar {{ display: table; width: 100%; margin: 8px 0; font-weight: bold; font-size: 9.5pt; }}
  .sub-bar-right {{ display: table-cell; text-align: right; width: 55%; }}
  .sub-bar-left {{ display: table-cell; text-align: left; width: 45%; }}
  table.students-table {{ width: 100%; border-collapse: collapse; margin-bottom: 14px; }}
  table.students-table th, table.students-table td {{
    border: 1px solid #1a1a1a; padding: 6px 8px; text-align: center; font-size: 10pt;
  }}
  table.students-table th {{ background-color: #eceff1; font-weight: bold; font-size: 9.5pt; }}
  tr {{ page-break-inside: avoid; }}
  .counts-bar {{ display: table; width: 100%; margin: 8px 0; font-weight: bold; font-size: 9.5pt; }}
  .counts-right {{ display: table-cell; text-align: right; width: 50%; }}
  .counts-left {{ display: table-cell; text-align: left; width: 50%; }}
  table.absence-table {{ width: 100%; border-collapse: collapse; margin-bottom: 16px; }}
  table.absence-table th, table.absence-table td {{
    border: 1px solid #1a1a1a; padding: 5px 6px; text-align: center; font-size: 9.5pt; height: 24px;
  }}
  table.absence-table th {{ background-color: #eceff1; font-weight: bold; }}
  .sig-footer {{ display: table; width: 100%; margin-top: 16px; font-weight: bold; font-size: 10.5pt; }}
  .sig-right {{ display: table-cell; text-align: center; width: 50%; }}
  .sig-left {{ display: table-cell; text-align: center; width: 50%; }}
  .sig-footer-single {{
    width: 45%; margin: 22px auto 0 0; text-align: center;
    font-weight: bold; font-size: 10.5pt; page-break-inside: avoid;
  }}
  .sig-line {{
    margin-top: 24px; border-top: 1px dashed #333333;
    padding-top: 6px; font-size: 9.5pt; font-weight: normal;
  }}
</style>
</head>
<body>
{_print_toolbar_html()}
{body_inner}
</body>
</html>"""
    return html_content.encode("utf-8")


def build_sections_multi_pdf_bytes(sections_list: list, report_type: str, include_date: bool = True) -> bytes:
    _, right_logo_html, left_logo_html = _get_logos_html()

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
    elif report_type == "Practical Attendance, Signature & Grade":
        extra_headers = '<th style="width: 24%;">الحضور / التوقيع</th><th style="width: 18%;">الدرجة</th>'
        extra_empty_cells = "<td></td><td></td>"
        title_ar = "كشف حضور وتوقيع ورصد درجات العملي (Practical Attendance, Signature & Grade)"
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
<title>{html.escape(title_ar)}</title>
<style>
  *, *::before, *::after {{ box-sizing: border-box; }}
  @page {{ size: A4; margin: 12mm 12mm; background-color: #ffffff; }}
  @media print {{ .no-print {{ display: none !important; }} }}
  body {{
    margin: 0 auto; max-width: 210mm; padding: 10px;
    font-family: 'Segoe UI', Tahoma, Arial, sans-serif;
    color: #111111; background-color: #ffffff; font-size: 10pt; line-height: 1.4;
  }}
  .top-header {{ display: table; width: 100%; margin-bottom: 6px; }}
  .top-right {{ display: table-cell; width: 25%; text-align: right; vertical-align: middle; }}
  .top-center {{ display: table-cell; width: 35%; text-align: center; vertical-align: middle; }}
  .top-left {{ display: table-cell; width: 40%; text-align: left; vertical-align: middle; }}
  .event-title {{ text-align: center; font-size: 13pt; font-weight: bold; margin: 6px 0 10px 0; }}
  table.meta-table {{ width: 100%; border-collapse: collapse; margin-bottom: 10px; direction: ltr; }}
  table.meta-table td {{ border: 1px solid #1a1a1a; padding: 5px 8px; text-align: center; font-size: 9.5pt; }}
  table.meta-table td.label-cell {{ font-weight: bold; width: 14%; background-color: #f3f4f6; }}
  table.meta-table td.val-cell {{ font-weight: bold; }}
  table.students-table {{ width: 100%; border-collapse: collapse; margin-bottom: 14px; }}
  table.students-table th, table.students-table td {{
    border: 1px solid #1a1a1a; padding: 5px 7px; text-align: center; font-size: 9.5pt;
  }}
  table.students-table th {{ background-color: #eceff1; font-weight: bold; }}
  tr {{ page-break-inside: avoid; }}
  .sig-footer {{ display: table; width: 100%; margin-top: 18px; font-weight: bold; font-size: 10pt; }}
  .sig-right {{ display: table-cell; text-align: right; width: 100%; }}
</style>
</head>
<body>
{_print_toolbar_html()}
{"".join(pages_html)}
</body>
</html>"""
    return full_html.encode("utf-8")


def _format_conflict_course_list(raw_courses_str: str) -> str:
    parts = [p.strip() for p in str(raw_courses_str or "").split(" | ") if p.strip()]
    formatted = [f"<div class='crs-line'>{html.escape(format_code_dash_name(p))}</div>" for p in parts]
    return "".join(formatted)


def build_advisor_conflicts_pdf_bytes(
    event_title: str,
    sess_df: pd.DataFrame,
    day_df: pd.DataFrame,
    selected_advisor: str = "الكل",
) -> bytes:
    _, right_logo_html, left_logo_html = _get_logos_html()

    student_map = {}
    has_any_3plus = False

    if not sess_df.empty:
        for _, r in sess_df.iterrows():
            sid = clean_id(r.get("Student_ID", ""))
            sname = str(r.get("Student_Name", "")).strip()
            adv = str(r.get("Academic_Advisor", "غير محدد")).strip() or "غير محدد"
            key = (adv, sid, sname)
            student_map.setdefault(key, {"same_time": [], "same_day_3plus": []})
            slot_txt = " ".join(
                str(x).strip()
                for x in [
                    r.get("Day", ""),
                    r.get("Date", ""),
                    f"({r.get('Session_Time', '')})" if str(r.get("Session_Time", "")).strip() else "",
                ]
                if str(x).strip()
            )
            crs_html = _format_conflict_course_list(r.get("Conflicting_Courses", ""))
            entry_html = f"<div class='slot-box'><div class='slot-head'>{html.escape(slot_txt)}</div>{crs_html}</div>"
            if entry_html not in student_map[key]["same_time"]:
                student_map[key]["same_time"].append(entry_html)

    if not day_df.empty:
        for _, r in day_df.iterrows():
            cnt = int(r.get("Exams_In_Day", 0) or 0)
            if cnt >= 3:
                has_any_3plus = True
                sid = clean_id(r.get("Student_ID", ""))
                sname = str(r.get("Student_Name", "")).strip()
                adv = str(r.get("Academic_Advisor", "غير محدد")).strip() or "غير محدد"
                key = (adv, sid, sname)
                student_map.setdefault(key, {"same_time": [], "same_day_3plus": []})
                slot_txt = " ".join(
                    str(x).strip()
                    for x in [r.get("Day", ""), r.get("Date", ""), f"({cnt} مواد)"]
                    if str(x).strip()
                )
                crs_html = _format_conflict_course_list(r.get("Courses", ""))
                entry_html = f"<div class='slot-box'><div class='slot-head'>{html.escape(slot_txt)}</div>{crs_html}</div>"
                if entry_html not in student_map[key]["same_day_3plus"]:
                    student_map[key]["same_day_3plus"].append(entry_html)

    grouped_by_adv = {}
    for (adv, sid, sname), data_d in sorted(student_map.items(), key=lambda x: (x[0][0].lower(), x[0][1])):
        grouped_by_adv.setdefault(adv, []).append((sid, sname, data_d))

    if not grouped_by_adv:
        adv_label = selected_advisor if selected_advisor != "الكل" else "جميع المرشدين"
        grouped_by_adv = {adv_label: []}

    pages_html = []
    for p_idx, (adv_name, items) in enumerate(grouped_by_adv.items()):
        if has_any_3plus:
            thead_html = """
            <tr>
              <th style="width: 24%;">اسم الطالب</th>
              <th style="width: 11%;">ID</th>
              <th style="width: 37%;">امتحانين في نفس الوقت</th>
              <th style="width: 28%;">3 امتحانات في نفس اليوم</th>
            </tr>
            """
            empty_colspan = 4
        else:
            thead_html = """
            <tr>
              <th style="width: 27%;">اسم الطالب</th>
              <th style="width: 13%;">ID</th>
              <th style="width: 60%;">امتحانين في نفس الوقت</th>
            </tr>
            """
            empty_colspan = 3

        if not items:
            rows_html = f"""
            <tr>
              <td colspan="{empty_colspan}" style="padding: 10px; font-weight: bold;">
                لا توجد تعارضات في نفس الوقت لهذا المرشد الأكاديمي.
              </td>
            </tr>
            """
        else:
            rows_html = ""
            for sid, sname, data_d in items:
                same_time_cell = "<div class='slot-sep'></div>".join(
                    data_d["same_time"]
                ) if data_d["same_time"] else "—"

                if has_any_3plus:
                    day3_cell = "<div class='slot-sep'></div>".join(
                        data_d["same_day_3plus"]
                    ) if data_d["same_day_3plus"] else "—"
                    rows_html += f"""
                    <tr>
                      <td class="st-name">{html.escape(sname)}</td>
                      <td class="st-id">{html.escape(sid)}</td>
                      <td class="st-conf">{same_time_cell}</td>
                      <td class="st-conf">{day3_cell}</td>
                    </tr>
                    """
                else:
                    rows_html += f"""
                    <tr>
                      <td class="st-name">{html.escape(sname)}</td>
                      <td class="st-id">{html.escape(sid)}</td>
                      <td class="st-conf">{same_time_cell}</td>
                    </tr>
                    """

        page_break_cls = 'style="page-break-before: always;"' if p_idx > 0 else ""
        pages_html.append(f"""
        <div class="section-page" {page_break_cls}>
          <div class="top-header">
            <div class="top-right">{right_logo_html}</div>
            <div class="top-center"></div>
            <div class="top-left">{left_logo_html}</div>
          </div>
          <div class="event-title">تعارضات طلاب الامتحان — {html.escape(event_title)}</div>
          <div class="advisor-banner">المرشد الأكاديمي: {html.escape(adv_name)}</div>
          <table class="students-table">
            <thead>
              {thead_html}
            </thead>
            <tbody>
              {rows_html}
            </tbody>
          </table>
          <div class="sig-footer">
            <div class="sig-right">توقيع المرشد الأكاديمي: د. {html.escape(adv_name)} &nbsp;&nbsp;&nbsp; .............................................</div>
          </div>
        </div>
        """)

    full_html = f"""<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<title>تعارضات طلاب الامتحان</title>
<style>
  *, *::before, *::after {{ box-sizing: border-box; }}
  @page {{ size: A4; margin: 10mm 11mm; background-color: #ffffff; }}
  @media print {{ .no-print {{ display: none !important; }} }}
  body {{
    margin: 0 auto; max-width: 210mm; padding: 10px;
    font-family: 'Segoe UI', Tahoma, Arial, sans-serif;
    color: #111111; background-color: #ffffff; font-size: 8.8pt; line-height: 1.32;
  }}
  .top-header {{ display: table; width: 100%; margin-bottom: 4px; }}
  .top-right {{ display: table-cell; width: 25%; text-align: right; vertical-align: middle; }}
  .top-center {{ display: table-cell; width: 35%; text-align: center; vertical-align: middle; }}
  .top-left {{ display: table-cell; width: 40%; text-align: left; vertical-align: middle; }}
  .event-title {{ text-align: center; font-size: 12pt; font-weight: bold; margin: 4px 0 5px 0; }}
  .advisor-banner {{
    text-align: center; font-size: 10.2pt; font-weight: bold; color: #1f4e78;
    border: 1px solid #1a1a1a; background-color: #f3f4f6; padding: 4px 8px; margin-bottom: 8px;
  }}
  table.students-table {{ width: 100%; border-collapse: collapse; margin-bottom: 10px; table-layout: fixed; }}
  table.students-table th, table.students-table td {{
    border: 1px solid #1a1a1a; padding: 4px 6px; font-size: 8.4pt; vertical-align: middle; word-wrap: break-word;
  }}
  table.students-table th {{ background-color: #eceff1; font-weight: bold; text-align: center; padding: 5px 6px; }}
  td.st-name {{ text-align: right; font-weight: bold; }}
  td.st-id {{ text-align: center; font-weight: bold; }}
  td.st-conf {{ text-align: left; direction: ltr; }}
  .slot-head {{ font-weight: bold; font-size: 8pt; color: #111827; margin-bottom: 1px; }}
  .crs-line {{ font-size: 8.2pt; color: #1f2937; padding-left: 4px; }}
  .slot-sep {{ border-top: 1px dashed #cbd5e1; margin: 4px 0; }}
  tr {{ page-break-inside: avoid; }}
  .sig-footer {{ display: table; width: 100%; margin-top: 16px; font-weight: bold; font-size: 9.5pt; page-break-inside: avoid; }}
  .sig-right {{ display: table-cell; text-align: right; width: 100%; }}
</style>
</head>
<body>
{_print_toolbar_html()}
{"".join(pages_html)}
</body>
</html>"""
    return full_html.encode("utf-8")


# ---------------- Exam Conflict Helpers ----------------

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
        reg_work = reg_work[reg_work["_advisor"] == selected_advisor].copy()

    student_records = []
    same_session_rows = []
    same_day_rows = []
    two_day_rows = []

    for (sid, sname, adv_name), sdf in reg_work.groupby(["_sid", "_sname", "_advisor"], sort=False):
        if not sid:
            continue
        exams = []
        for _, er in sdf.drop_duplicates(subset=["_ckey"]).iterrows():
            ck = er["_ckey"]
            matched_slots = course_slots.get(ck, [])
            if matched_slots:
                for sl in matched_slots:
                    exams.append({
                        "course": er["_course"] or sl["course_label"],
                        "day": sl["day"],
                        "date": sl["date"],
                        "session": sl["session"],
                        "sort_key": sl["sort_key"],
                    })
            else:
                exams.append({
                    "course": er["_course"],
                    "day": "",
                    "date": "",
                    "session": "غير مجدول",
                    "sort_key": (9, pd.Timestamp.max, 99),
                })

        exams.sort(key=lambda x: (x["sort_key"][0], x["sort_key"][1], x["sort_key"][2], x["session"]))

        by_day_session = {}
        for ex in exams:
            key = (ex["date"].lower() or ex["day"].lower(), ex["session"].lower())
            if key[0] or key[1]:
                by_day_session.setdefault(key, []).append(ex)

        sess_conflicts = [grp for grp in by_day_session.values() if len(grp) > 1]
        for grp in sess_conflicts:
            same_session_rows.append({
                "Student_ID": sid,
                "Student_Name": sname,
                "Academic_Advisor": adv_name,
                "Day": grp[0]["day"],
                "Date": grp[0]["date"],
                "Session_Time": grp[0]["session"],
                "Exams_Count": len(grp),
                "Conflicting_Courses": " | ".join(format_code_dash_name(x["course"]) for x in grp),
            })

        by_day = {}
        for ex in exams:
            dkey = ex["date"].lower() or ex["day"].lower()
            if dkey:
                by_day.setdefault(dkey, []).append(ex)

        day_overlaps = [grp for grp in by_day.values() if len(grp) > 1]
        for grp in day_overlaps:
            same_day_rows.append({
                "Student_ID": sid,
                "Student_Name": sname,
                "Academic_Advisor": adv_name,
                "Day": grp[0]["day"],
                "Date": grp[0]["date"],
                "Exams_In_Day": len(grp),
                "Sessions": " | ".join(x["session"] for x in grp),
                "Courses": " | ".join(format_code_dash_name(x["course"]) for x in grp),
            })

        dated_days = sorted(
            [(ex["sort_key"][1], ex["sort_key"][2], ex["day"], ex["date"], ex["course"], ex["session"])
             for ex in exams if ex["sort_key"][1] != pd.Timestamp.max],
            key=lambda x: (x[0], x[1])
        )
        for i in range(len(dated_days)):
            for j in range(i + 1, len(dated_days)):
                diff_days = abs((dated_days[j][0] - dated_days[i][0]).days)
                if 1 <= diff_days <= 2:
                    two_day_rows.append({
                        "Student_ID": sid,
                        "Student_Name": sname,
                        "Academic_Advisor": adv_name,
                        "Day_1": f"{dated_days[i][2]} ({dated_days[i][3]})",
                        "Course_1": f"{format_code_dash_name(dated_days[i][4])} [{dated_days[i][5]}]",
                        "Day_2": f"{dated_days[j][2]} ({dated_days[j][3]})",
                        "Course_2": f"{format_code_dash_name(dated_days[j][4])} [{dated_days[j][5]}]",
                        "Gap_Days": diff_days,
                    })

        student_records.append({
            "Student_ID": sid,
            "Student_Name": sname,
            "Academic_Advisor": adv_name,
            "Total_Exams": len(exams),
            "Same_Session_Conflicts": len(sess_conflicts),
            "Same_Day_Overlaps": len(day_overlaps),
            "Two_Day_Window_Hits": sum(
                1 for x in two_day_rows if x["Student_ID"] == sid
            ),
            "Schedule_Details": " ; ".join(
                f"{e['day']} {e['date']} ({e['session']}): {format_code_dash_name(e['course'])}" for e in exams
            ),
        })

    return (
        pd.DataFrame(student_records),
        pd.DataFrame(same_session_rows),
        pd.DataFrame(same_day_rows),
        pd.DataFrame(two_day_rows),
    )


# ---------------- Auth & Header ----------------

if "authed" not in st.session_state:
    st.session_state.authed = False

if not st.session_state.authed:
    st.title("تسجيل دخول الإدارة")
    pw = st.text_input("كلمة المرور:", type="password")
    if st.button("دخول", type="primary"):
        if pw == get_secret("admin_password"):
            st.session_state.authed = True
            st.rerun()
        else:
            st.error("كلمة المرور غير صحيحة.")
    st.stop()

settings = get_settings()
win_state = evaluate_submission_window(settings)

st.title(f"إدارة — {settings['event_name']}")

top_b1, top_b2, top_b3, _ = st.columns([1, 1.4, 2.2, 2.4])
with top_b1:
    if st.button("تسجيل خروج"):
        st.session_state.authed = False
        st.rerun()
with top_b2:
    if st.button("🔄 تحديث البيانات"):
        _cached_get_all.clear()
        st.rerun()
with top_b3:
    st.markdown(f"**حالة التقديم:** `{win_state['status_label']}`")

render_live_countdown(
    deadline_dt=win_state["deadline_dt"],
    allow_late=win_state["allow_late"],
    manual_open=win_state["manual_open"],
)

tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs([
    "⚙️ الإعدادات والـ Deadline",
    "📤 رفع الإكسيل",
    "📊 متابعة المرشدين",
    "⏰ المتأخرون وإرسال Alerts",
    "🖨️ تصدير PDF و Excel",
    "📋 كشوف السكاشن والـ Subgroups",
    "🗓️ Exam Conflict",
])

with tab1:
    new_event = st.text_input("اسم الـ Event / نوع الطلب:", value=settings["event_name"])
    c_s1, c_s2 = st.columns(2)
    with c_s1:
        new_status = st.radio(
            "حالة التقديم الأساسية:",
            ["Open", "Closed"],
            index=0 if settings.get("registration_status", "Open") == "Open" else 1,
            horizontal=True,
        )
    with c_s2:
        new_allow_late = st.radio(
            "بعد انتهاء الـ Deadline:",
            ["No (قفل نهائي تلقائياً)", "Yes (السماح بتسجيل متأخر Late)"],
            index=1 if str(settings.get("allow_late_submissions", "No")).strip().lower() in ("yes", "true", "1", "نعم") else 0,
            horizontal=True,
        )

    parsed_dl = parse_deadline_dt(settings.get("deadline_datetime", ""))
    default_date = parsed_dl.date() if parsed_dl else (datetime.now() + timedelta(days=3)).date()
    default_time = parsed_dl.time().replace(microsecond=0) if parsed_dl else datetime.strptime("23:59:00", "%H:%M:%S").time()

    dl_enabled = st.checkbox(
        "تفعيل موعد Deadline محدد",
        value=parsed_dl is not None,
    )
    d_col1, d_col2 = st.columns(2)
    with d_col1:
        dl_date = st.date_input("تاريخ الـ Deadline:", value=default_date, disabled=not dl_enabled)
    with d_col2:
        dl_time = st.time_input("وقت الـ Deadline:", value=default_time, disabled=not dl_enabled)

    new_max = st.number_input(
        "الحد الأقصى للمواد لكل طالب:",
        min_value=1,
        max_value=20,
        value=int(settings.get("max_courses_per_student", "5") or 5),
    )
    new_ack = st.text_area(
        "نص الإقرار / الملاحظات في تقرير المرشدين (PDF):",
        value=settings.get("acknowledgment_note", DEFAULT_ACK_NOTE),
        height=100,
    )

    if st.button("حفظ الإعدادات", type="primary"):
        updated_settings = dict(settings)
        updated_settings["event_name"] = new_event.strip()
        updated_settings["registration_status"] = new_status
        updated_settings["allow_late_submissions"] = "Yes" if new_allow_late.startswith("Yes") else "No"
        updated_settings["deadline_datetime"] = (
            f"{dl_date.strftime('%Y-%m-%d')} {dl_time.strftime('%H:%M:%S')}" if dl_enabled else ""
        )
        updated_settings["max_courses_per_student"] = str(new_max)
        updated_settings["acknowledgment_note"] = new_ack.strip()
        save_settings(updated_settings)
        st.success("تم حفظ الإعدادات وموعد الـ Deadline في Google Sheets.")
        st.rerun()

with tab2:
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**ملف تسجيل المواد (.xls / .xlsx)**")
        reg_file = st.file_uploader("اختر الملف", type=["xls", "xlsx"], key="reg_up")
        if reg_file and st.button("تحديث المواد"):
            df_reg = parse_registration_bytes(reg_file.getvalue(), reg_file.name)
            if not df_reg.empty:
                replace_sheet("Registrations_Data", [df_reg.columns.tolist()] + df_reg.values.tolist())
            st.success(f"تم تحديث {len(df_reg)} سجل (شامل السكاشن وأسماء المشرفين).")

    with c2:
        st.markdown("**ملف المرشدين (.xls / .xlsx) — Code | Student Name | Academic Guide**")
        adv_file = st.file_uploader("اختر الملف", type=["xls", "xlsx"], key="adv_up")
        if adv_file and st.button("تحديث المرشدين"):
            df_adv = parse_advisors_bytes(adv_file.getvalue(), adv_file.name)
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
    st.subheader("متابعة المتأخرين وإرسال تنبيهات البريد (1st / 2nd / 3rd Alert)")
    st.caption(
        f"يتم جلب إيميلات المرشدين من شيت `Advisor_Credentials`، والإرسال من العنوان المحدد في `st.secrets` (`{get_secret('smtp_from_email') or 'info@announcements...'}`)."
    )

    adv_df_t4 = load_df("Advisors_Data")
    req_df_t4 = load_df("Event_Requests")
    cred_df_t4 = load_df("Advisor_Credentials")
    alerts_log_t4 = load_df("Alerts_Log")

    if not req_df_t4.empty and "Event_Name" in req_df_t4.columns:
        req_ev_t4 = req_df_t4[req_df_t4["Event_Name"].astype(str).str.strip() == settings["event_name"]].copy()
    else:
        req_ev_t4 = pd.DataFrame()

    late_df = compute_late_advisors_df(adv_df_t4, req_ev_t4, cred_df_t4, alerts_log_t4)

    if late_df.empty:
        st.info("لا توجد بيانات مرشدين في `Advisors_Data` بعد.")
    else:
        only_pending_view = st.checkbox("عرض المتأخرين / أصحاب الطلاب الناقصين فقط", value=True, key="t4_only_pend")
        disp_late = late_df[late_df["Pending_Students"] > 0].copy() if only_pending_view else late_df.copy()

        m_a, m_b, m_c = st.columns(3)
        m_a.metric("إجمالي المرشدين", len(late_df))
        m_b.metric("مرشدون لديهم طلاب متبقون", int((late_df["Pending_Students"] > 0).sum()))
        m_c.metric("إجمالي الطلاب غير المسجلين", int(late_df["Pending_Students"].sum()))

        st.dataframe(disp_late, use_container_width=True, hide_index=True)

        st.divider()
        st.markdown("### ✉️ إرسال تنبيه للمتأخرين")

        al_c1, al_c2 = st.columns(2)
        with al_c1:
            alert_level = st.selectbox(
                "مستوى التنبيه (Alert Level):",
                ["1st Alert", "2nd Alert", "3rd / Final Alert"],
                key="t4_alert_level",
            )
        with al_c2:
            target_scope = st.radio(
                "لمن يُرسل التنبيه؟",
                ["كل المتأخرين (Pending > 0)", "تحديد مرشدين معينين"],
                horizontal=True,
                key="t4_scope",
            )

        pending_candidates = late_df[late_df["Pending_Students"] > 0].copy()
        if target_scope == "كل المتأخرين (Pending > 0)":
            selected_recipients = pending_candidates
        else:
            all_adv_choices = late_df["Advisor_Name"].tolist()
            default_picks = pending_candidates["Advisor_Name"].tolist()
            picked_advs = st.multiselect(
                "اختر المرشدين:",
                options=all_adv_choices,
                default=default_picks,
                key="t4_picked_advs",
            )
            selected_recipients = late_df[late_df["Advisor_Name"].isin(picked_advs)].copy()

        custom_alert_note = st.text_area(
            "ملاحظة إضافية في الإيميل (اختياري):",
            placeholder="مثال: You have to fill the form please for your students before the deadline.",
            height=75,
            key="t4_custom_note",
        )

        if not selected_recipients.empty:
            sample_row = selected_recipients.iloc[0]
            prev_subj, prev_body = build_alert_email_body(
                advisor_name=sample_row["Advisor_Name"],
                event_name=settings["event_name"],
                pending_count=int(sample_row["Pending_Students"]),
                deadline_str=settings.get("deadline_datetime", ""),
                alert_level=alert_level,
                custom_note=custom_alert_note,
            )
            with st.expander("معاينة نص الإيميل المرسل"):
                st.text(f"Subject: {prev_subj}\n\n{prev_body}")

        if st.button("🚀 إرسال التنبيهات الآن", type="primary", key="t4_send_btn"):
            if selected_recipients.empty:
                st.warning("لا يوجد مرشدون محددون للإرسال.")
            else:
                sent_ok = 0
                sent_fail = 0
                log_rows = []
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                prog = st.progress(0)
                total_rec = len(selected_recipients)

                for idx_r, (_, r_item) in enumerate(selected_recipients.iterrows(), start=1):
                    adv_n = str(r_item["Advisor_Name"]).strip()
                    to_m = str(r_item["Email"]).strip()
                    pend_c = int(r_item["Pending_Students"])

                    if not to_m or "@" not in to_m:
                        sent_fail += 1
                        log_rows.append([
                            now_str, settings["event_name"], adv_n, to_m or "MISSING",
                            pend_c, alert_level, "Failed: No valid email in Advisor_Credentials"
                        ])
                    else:
                        subj, body_t = build_alert_email_body(
                            advisor_name=adv_n,
                            event_name=settings["event_name"],
                            pending_count=pend_c,
                            deadline_str=settings.get("deadline_datetime", ""),
                            alert_level=alert_level,
                            custom_note=custom_alert_note,
                        )
                        ok, info_msg = send_alert_email(to_m, subj, body_t)
                        if ok:
                            sent_ok += 1
                            log_rows.append([
                                now_str, settings["event_name"], adv_n, to_m,
                                pend_c, alert_level, "Sent"
                            ])
                        else:
                            sent_fail += 1
                            log_rows.append([
                                now_str, settings["event_name"], adv_n, to_m,
                                pend_c, alert_level, f"Failed: {info_msg}"
                            ])
                    prog.progress(idx_r / total_rec)

                if log_rows:
                    append_rows_to_sheet(
                        "Alerts_Log",
                        ["Sent_At", "Event_Name", "Advisor_Name", "Email", "Pending_Students", "Alert_Level", "Status"],
                        log_rows,
                    )

                if sent_ok > 0:
                    st.success(f"تم إرسال {sent_ok} تنبيه بنجاح.")
                if sent_fail > 0:
                    st.error(f"تعذر إرسال {sent_fail} رسالة — راجع عمود Status في سجل التنبيهات بالأسفل.")
                st.rerun()

        st.markdown("### 📜 سجل التنبيهات المرسلة (`Alerts_Log`)")
        alerts_log_fresh = load_df("Alerts_Log")
        if not alerts_log_fresh.empty:
            st.dataframe(alerts_log_fresh, use_container_width=True, hide_index=True)
        else:
            st.caption("لم يتم إرسال تنبيهات بعد.")

with tab5:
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
            st.markdown("### 📄 تصدير كشوفات للطباعة (Print / Save as PDF)")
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
                if st.button("توليد كشف المادة"):
                    sub_c = req_ev[req_ev[crs_col].astype(str).str.strip() == sel_course]
                    html_data = build_course_pdf_bytes(
                        settings["event_name"], sel_course, sub_c, export_mode=pdf_mode
                    )
                    safe_name = re.sub(r"[^\w\-]+", "_", sel_course)
                    st.download_button(
                        f"تحميل {safe_name}.html (افتحه واضغط طباعة PDF)",
                        data=html_data,
                        file_name=f"{safe_name}.html",
                        mime="text/html",
                    )
            with col2:
                if st.button("توليد ZIP لكل المواد"):
                    zip_buf = io.BytesIO()
                    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                        for c in courses_list:
                            sub_c = req_ev[req_ev[crs_col].astype(str).str.strip() == c]
                            html_bytes = build_course_pdf_bytes(
                                settings["event_name"], c, sub_c, export_mode=pdf_mode
                            )
                            safe_c = re.sub(r"[^\w\-]+", "_", c)
                            zf.writestr(f"{safe_c}.html", html_bytes)
                    st.download_button(
                        "تحميل كل المواد (ZIP)",
                        data=zip_buf.getvalue(),
                        file_name=f"{re.sub(r'[^\w\-]+', '_', settings['event_name'])}_Sheets.zip",
                        mime="application/zip",
                    )

with tab6:
    st.subheader("توليد كشوف السكاشن والـ Subgroups (بالمادة أو باسم الدكتور)")

    up_c1, up_c2 = st.columns(2)
    with up_c1:
        direct_reg_file = st.file_uploader(
            "ملف تسجيل المواد (.xls / .xlsx) — اختياري لو مرفوع مسبقاً في Google Sheets",
            type=["xls", "xlsx"],
            key="tab5_reg_up",
        )
    with up_c2:
        direct_adv_file = st.file_uploader(
            "ملف المرشدين الأكاديميين (all advisors.xlsx) — اختياري لو مرفوع مسبقاً",
            type=["xls", "xlsx"],
            key="tab5_adv_up",
        )

    if direct_adv_file is not None:
        adv_source_df = parse_advisors_bytes(direct_adv_file.getvalue(), direct_adv_file.name)
    else:
        adv_source_df = load_df("Advisors_Data")

    reference_advisors = []
    if not adv_source_df.empty and "Advisor_Name" in adv_source_df.columns:
        adv_map_norm = {}
        for val in adv_source_df["Advisor_Name"].dropna():
            clean_v = " ".join(str(val).strip().split())
            if clean_v:
                adv_map_norm.setdefault(normalize_name(clean_v), clean_v)
        reference_advisors = sorted(adv_map_norm.values(), key=lambda x: x.lower())

    if direct_reg_file is not None:
        reg_source_df = parse_registration_bytes(direct_reg_file.getvalue(), direct_reg_file.name)
    else:
        reg_source_df = load_df("Registrations_Data")

    if reg_source_df.empty:
        st.info("ارفع ملف تسجيل المواد (.xls / .xlsx) أعلاه أو حدّثه من تبويب (رفع الإكسيل).")
    elif "Section" not in reg_source_df.columns:
        st.warning("البيانات المحفوظة حالياً قديمة ولا تحتوي على عمود Section/Instructors. ارفع ملف التسجيل مرة واحدة لتحديثها.")
    else:
        rep_c1, rep_c2 = st.columns(2)
        with rep_c1:
            sec_report_type = st.selectbox(
                "نوع الكشف",
                [
                    "Practical Attendance, Signature & Grade",
                    "Logbook Delivery",
                    "Final Practical Presence",
                    "Final Practical Grades",
                ],
                key="tab5_rep_type",
            )
        with rep_c2:
            sec_include_date = True
            if sec_report_type == "Logbook Delivery":
                sec_include_date = st.checkbox("إضافة خانة تاريخ الاستلام", value=True, key="tab5_inc_date")

        filter_mode = st.radio(
            "طريقة التصفية والاختيار:",
            ["حسب اسم الدكتور / Advisor (من Academic Advising)", "حسب المادة والـ Subgroups"],
            horizontal=True,
            key="tab5_filter_mode",
        )

        grouped_sections = []
        for (crs, sec, inst_raw), grp_df in reg_source_df.groupby(
            ["Course", "Section", "Instructors"], dropna=False, sort=False
        ):
            crs_s = str(crs).strip()
            sec_s = str(sec).strip()
            inst_list = [x for x in str(inst_raw or "").split(" - ") if x.strip()]
            is_sub = sec_s.lower().startswith("subgroup:")
            sub_clean = sec_s.split(":", 1)[1].strip() if is_sub else sec_s
            grouped_sections.append({
                "course": crs_s,
                "section": sec_s,
                "sub_clean": sub_clean,
                "is_subgroup": is_sub,
                "instructors": inst_list,
                "df": grp_df[["Code", "Student Name"]].drop_duplicates().reset_index(drop=True),
            })

        selected_items = []

        if filter_mode.startswith("حسب اسم الدكتور"):
            if not reference_advisors:
                st.warning("ارفع ملف all advisors.xlsx (أو حدّث المرشدين في تبويب رفع الإكسيل) لاعتماد الأسماء منه.")
            else:
                sel_doc = st.selectbox("اختر اسم الدكتور / Advisor:", options=reference_advisors, key="tab5_doc_sel")
                only_subs = st.checkbox("عرض الـ Subgroups فقط (استبعاد Group العام)", value=True, key="tab5_only_subs")

                sel_doc_norm = normalize_name(sel_doc)
                doc_sections = [
                    item for item in grouped_sections
                    if any(normalize_name(n) == sel_doc_norm for n in item["instructors"])
                    and (not only_subs or item["is_subgroup"])
                ]

                if not doc_sections:
                    st.info("لا توجد سكاشن مطابقة لهذا الاسم في البيانات الحالية.")
                else:
                    labels = [
                        f"{it['course']} — {it['section']} ({len(it['df'])} طالب)"
                        for it in doc_sections
                    ]
                    chosen_idxs = st.multiselect(
                        "سكاشن الدكتور (محددة بالكامل افتراضياً):",
                        options=list(range(len(doc_sections))),
                        default=list(range(len(doc_sections))),
                        format_func=lambda i: labels[i],
                        key="tab5_doc_secs",
                    )
                    selected_items = [doc_sections[i] for i in chosen_idxs]

        else:
            all_courses = sorted(list({it["course"] for it in grouped_sections}))
            chosen_courses = st.multiselect(
                "اختر مادة أو أكثر:",
                options=all_courses,
                default=all_courses[:1] if all_courses else [],
                key="tab5_courses_sel",
            )
            for crs in chosen_courses:
                crs_secs = [it for it in grouped_sections if it["course"] == crs]
                crs_subs = [it for it in crs_secs if it["is_subgroup"]]
                target_pool = crs_subs if crs_subs else crs_secs

                st.markdown(f"**{crs}**")
                sub_mode = st.radio(
                    f"اختيار السكاشن ({crs}):",
                    ["All Subgroups", "تحديد Subgroups معينة"],
                    horizontal=True,
                    key=f"tab5_submode_{crs}",
                )
                if sub_mode == "All Subgroups":
                    selected_items.extend(target_pool)
                else:
                    sub_names = [it["sub_clean"] for it in target_pool]
                    picked_subs = st.multiselect(
                        f"اختر Subgroups ({crs}):",
                        options=sub_names,
                        default=sub_names[:2],
                        key=f"tab5_subpick_{crs}",
                    )
                    selected_items.extend([it for it in target_pool if it["sub_clean"] in picked_subs])

        if selected_items:
            st.divider()
            st.markdown(f"**عدد الكشوف المختارة للطباعة/التصدير:** `{len(selected_items)}`")

            for it in selected_items:
                with st.expander(f"{it['course']} | {it['section']} — ({len(it['df'])} طالب)", expanded=False):
                    st.caption(f"المشرفون: {', '.join(it['instructors'])}")
                    st.dataframe(it["df"], use_container_width=True, hide_index=True)

            exp_c1, exp_c2 = st.columns(2)
            with exp_c1:
                if st.button("🖨️ توليد ملف مدمج للطباعة (PDF) لكل السكاشن المختارة", type="primary", key="tab5_gen_pdf"):
                    merged_html = build_sections_multi_pdf_bytes(
                        selected_items,
                        report_type=sec_report_type,
                        include_date=sec_include_date,
                    )
                    st.download_button(
                        "📥 تحميل ملف الكشوف المدمج (.html للطباعة كـ PDF)",
                        data=merged_html,
                        file_name=f"{re.sub(r'[^\w\-]+', '_', sec_report_type)}_Sections.html",
                        mime="text/html",
                        key="tab5_dl_pdf",
                    )

            with exp_c2:
                excel_out = io.BytesIO()
                with pd.ExcelWriter(excel_out, engine="openpyxl") as writer:
                    used_names = set()
                    for idx_it, it in enumerate(selected_items):
                        c_code, _ = split_course_code_name(it["course"])
                        raw_tab = f"{c_code}_{it['sub_clean']}".strip("_") or f"Sheet_{idx_it+1}"
                        safe_tab = re.sub(r"[\[\]\:\*\?\/\\]", "_", raw_tab)[:31]
                        if safe_tab in used_names:
                            safe_tab = f"{safe_tab[:27]}_{idx_it+1}"
                        used_names.add(safe_tab)

                        df_ex = it["df"].copy()
                        df_ex.insert(0, "#", range(1, len(df_ex) + 1))
                        df_ex.rename(columns={"Code": "ID", "Student Name": "اسم الطالب"}, inplace=True)
                        if sec_report_type == "Logbook Delivery":
                            if sec_include_date:
                                df_ex["تاريخ الاستلام"] = ""
                            df_ex["التوقيع باللغة الإنجليزية"] = ""
                        elif sec_report_type == "Final Practical Presence":
                            df_ex["التاريخ"] = ""
                            df_ex["الحضور / التوقيع"] = ""
                        elif sec_report_type == "Practical Attendance, Signature & Grade":
                            df_ex["الحضور / التوقيع"] = ""
                            df_ex["الدرجة"] = ""
                        else:
                            df_ex["الدرجة"] = ""
                            df_ex["التوقيع"] = ""
                        df_ex.to_excel(writer, sheet_name=safe_tab, index=False)

                st.download_button(
                    "📥 تحميل ملف Excel (كل سكشن في شيت)",
                    data=excel_out.getvalue(),
                    file_name=f"{re.sub(r'[^\w\-]+', '_', sec_report_type)}_Sections.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="tab5_dl_excel",
                )

with tab7:
    st.subheader("تحليل تعارضات وضغط الامتحانات من ملف Excel (Exam Conflict & Advisor Filter)")

    u_col1, u_col2, u_col3 = st.columns(3)
    with u_col1:
        conflict_sched_file = st.file_uploader(
            "1) ارفع ملف جدول الامتحانات (.xlsx / .xls)",
            type=["xlsx", "xls"],
            key="tab6_sched_file",
        )
    with u_col2:
        conflict_reg_file = st.file_uploader(
            "2) ملف Course Registration (.xls / .xlsx) — اختياري لو مرفوع مسبقاً",
            type=["xls", "xlsx"],
            key="tab6_reg_file",
        )
    with u_col3:
        conflict_adv_file = st.file_uploader(
            "3) ملف Academic Advisors (.xls / .xlsx) — اختياري لو مرفوع مسبقاً",
            type=["xls", "xlsx"],
            key="tab6_adv_file",
        )

    sched_upload_sig = (
        f"{conflict_sched_file.name}:{len(conflict_sched_file.getvalue())}"
        if conflict_sched_file is not None
        else ""
    )
    if st.session_state.get("tab6_last_sched_sig") != sched_upload_sig:
        st.session_state.tab6_last_sched_sig = sched_upload_sig
        if conflict_sched_file is not None:
            st.session_state.tab6_working_sched_df = parse_schedule_excel_bytes(
                conflict_sched_file.getvalue(), conflict_sched_file.name
            )
        else:
            st.session_state.tab6_working_sched_df = pd.DataFrame(
                columns=["Day", "Date", "Session_Time", "Course", "Notes", "Source"]
            )

    if "tab6_working_sched_df" not in st.session_state:
        st.session_state.tab6_working_sched_df = pd.DataFrame(
            columns=["Day", "Date", "Session_Time", "Course", "Notes", "Source"]
        )

    reg_for_conflict = (
        parse_registration_bytes(conflict_reg_file.getvalue(), conflict_reg_file.name)
        if conflict_reg_file is not None
        else load_df("Registrations_Data")
    )
    adv_for_conflict = (
        parse_advisors_bytes(conflict_adv_file.getvalue(), conflict_adv_file.name)
        if conflict_adv_file is not None
        else load_df("Advisors_Data")
    )

    unmatched_items = find_unmatched_course_suggestions(
        st.session_state.tab6_working_sched_df, reg_for_conflict
    )
    if unmatched_items:
        st.markdown("### ❓ تأكيد الكورسات غير المطابقة مع Course Registration")
        st.caption(
            "المواد التالية مكتوبة في الجدول بطريقة مختلفة أو عامة (مثل Faculty Elective) ولم تطابق مادة مباشرة في التسجيل. راجع الاقتراح واختر المادة الصحيحة ثم أكد التعديل."
        )
        chosen_replacements = {}
        for idx_u, item_u in enumerate(unmatched_items):
            all_opts = item_u["all_reg_courses"]
            sugg = item_u["suggested_course"]
            sugg_fmt = format_code_dash_name(sugg)
            sug_code_disp = item_u["suggested_code"] or "غير محدد"
            default_ix = all_opts.index(sugg) if sugg in all_opts else 0

            rc1, rc2, rc3 = st.columns([2.3, 3.0, 0.9])
            with rc1:
                st.markdown(f"**المادة في الجدول:** `{item_u['schedule_course']}`")
                st.markdown(
                    f"هل تقصد: **`{sugg_fmt}`**؟ (كودها: `{sug_code_disp}` — تطابق {item_u['similarity_pct']}%)"
                )
            with rc2:
                picked_target = st.selectbox(
                    "اختر المادة المطابقة من Course Registration:",
                    options=all_opts,
                    index=default_ix,
                    format_func=format_code_dash_name,
                    key=f"tab6_match_pick_{idx_u}_{item_u['schedule_course']}",
                )
            with rc3:
                confirm_chk = st.checkbox(
                    "أيوه هي",
                    value=True,
                    key=f"tab6_match_chk_{idx_u}_{item_u['schedule_course']}",
                )
            if confirm_chk:
                chosen_replacements[item_u["schedule_course"]] = picked_target

        if chosen_replacements and st.button(
            "✅ تأكيد وتحديث المواد في الجدول",
            type="secondary",
            key="tab6_apply_matches",
        ):
            w_df = st.session_state.tab6_working_sched_df.copy()
            w_df["Course"] = w_df["Course"].apply(
                lambda c: chosen_replacements.get(str(c).strip(), c)
            )
            st.session_state.tab6_working_sched_df = w_df
            st.success("تم اعتماد وتعديل المواد في الجدول بنجاح.")
            st.rerun()

    st.markdown("### 📝 جدول مواعيد الامتحانات المرفوع من الإكسيل (يمكنك التعديل المباشر)")
    edited_sched_df = st.data_editor(
        st.session_state.tab6_working_sched_df,
        num_rows="dynamic",
        use_container_width=True,
        key="tab6_sched_editor",
    )
    st.session_state.tab6_working_sched_df = edited_sched_df

    if not edited_sched_df.empty:
        tmpl_buf = io.BytesIO()
        with pd.ExcelWriter(tmpl_buf, engine="openpyxl") as writer:
            edited_sched_df.to_excel(writer, index=False, sheet_name="Exam_Schedule")
        st.download_button(
            "📥 حفظ نسخة من جدول الامتحانات المعدّل (.xlsx)",
            data=tmpl_buf.getvalue(),
            file_name="Exam_Schedule_Reviewed.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="tab6_save_sched_xl",
        )

    advisor_filter_options = ["الكل"]
    if not adv_for_conflict.empty and "Advisor_Name" in adv_for_conflict.columns:
        advs = sorted(
            {str(x).strip() for x in adv_for_conflict["Advisor_Name"].dropna() if str(x).strip()},
            key=lambda s: s.lower(),
        )
        advisor_filter_options.extend(advs)

    selected_adv_filter = st.selectbox(
        "فلترة حسب Academic Advisor:",
        options=advisor_filter_options,
        key="tab6_adv_filter",
    )

    if st.button("⚡ حساب التعارضات والضغط (Same Session / Same Day / 2-Day Window)", type="primary", key="tab6_calc"):
        stud_df, sess_df, day_df, twoday_df = analyze_exam_conflicts(
            schedule_df=edited_sched_df,
            reg_df=reg_for_conflict,
            adv_df=adv_for_conflict,
            selected_advisor=selected_adv_filter,
        )
        st.session_state.conflict_results = {
            "stud_df": stud_df,
            "sess_df": sess_df,
            "day_df": day_df,
            "twoday_df": twoday_df,
            "advisor": selected_adv_filter,
        }

    if "conflict_results" in st.session_state:
        res_pack = st.session_state.conflict_results
        stud_df = res_pack["stud_df"]
        sess_df = res_pack["sess_df"]
        day_df = res_pack["day_df"]
        twoday_df = res_pack["twoday_df"]
        res_adv = res_pack["advisor"]

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("إجمالي الطلاب المفحوصين", len(stud_df))
        m2.metric("تعارض نفس الـ Session", len(sess_df))
        m3.metric("أكثر من امتحان في نفس اليوم", len(day_df))
        m4.metric("امتحانات في يومين متتاليين / نافذة يومين", len(twoday_df))

        st.markdown("#### 🔴 تعارض في نفس الـ Session / التوقيت")
        st.dataframe(sess_df if not sess_df.empty else pd.DataFrame([{"النتيجة": "لا يوجد تعارض في نفس السيشن"}]), use_container_width=True, hide_index=True)

        st.markdown("#### 🟠 أكثر من امتحان في نفس اليوم (Same Day)")
        st.dataframe(day_df if not day_df.empty else pd.DataFrame([{"النتيجة": "لا يوجد طالب لديه أكثر من امتحان في يوم واحد"}]), use_container_width=True, hide_index=True)

        st.markdown("#### 🟡 امتحانات في يومين متتاليين أو خلال يومين (Two-Day Load)")
        st.dataframe(twoday_df if not twoday_df.empty else pd.DataFrame([{"النتيجة": "لا يوجد ضغط في يومين متتاليين"}]), use_container_width=True, hide_index=True)

        st.markdown("#### 📋 جدول الطلاب وجدول مواعيدهم الكامل")
        st.dataframe(stud_df, use_container_width=True, hide_index=True)

        safe_adv = re.sub(r"[^\w\-]+", "_", res_adv)
        dl_c1, dl_c2 = st.columns(2)

        with dl_c1:
            advisor_html_bytes = build_advisor_conflicts_pdf_bytes(
                event_title=settings["event_name"],
                sess_df=sess_df,
                day_df=day_df,
                selected_advisor=res_adv,
            )
            st.download_button(
                "📄 تحميل تقرير المرشدين (فورمات الجامعة للطباعة PDF)",
                data=advisor_html_bytes,
                file_name=f"Advisor_Exam_Conflicts_{safe_adv}.html",
                mime="text/html",
                key="tab6_dl_pdf",
            )

        with dl_c2:
            if not stud_df.empty:
                rep_buf = io.BytesIO()
                with pd.ExcelWriter(rep_buf, engine="openpyxl") as writer:
                    stud_df.to_excel(writer, index=False, sheet_name="Students_Summary")
                    if not sess_df.empty:
                        sess_df.to_excel(writer, index=False, sheet_name="Same_Session_Conflict")
                    if not day_df.empty:
                        day_df.to_excel(writer, index=False, sheet_name="Same_Day_Overlaps")
                    if not twoday_df.empty:
                        twoday_df.to_excel(writer, index=False, sheet_name="Two_Day_Load")

                st.download_button(
                    "📥 تحميل تقرير التعارضات كاملاً (Excel)",
                    data=rep_buf.getvalue(),
                    file_name=f"Exam_Conflict_{safe_adv}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="tab6_dl_report",
                )
