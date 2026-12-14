import sqlite3
from io import BytesIO
from pathlib import Path
import pandas as pd
import streamlit as st

# ==========================================
# 1. CUSTOMIZE YOUR COLLEGE & ADMIN DETAILS
# ==========================================
COLLEGE_NAME = "GOVERNMENT POLYTECHNIC VALSAD"
DEPARTMENT_NAME = "MECHANICAL ENGINEERING DEPARTMENT"
ADMIN_PASSWORD = "Dhirwn071116" 

COLLEGE_LOGO_FILE = "college_logo.png"  
DEPT_LOGO_FILE = "dept_logo.png"       

APP_DIR = Path(__file__).resolve().parent
DB_FILE = str(APP_DIR / "midsem_marks.db")
MASTER_EXCEL = str(APP_DIR / "master_data.xlsx")

st.set_page_config(page_title="Exam Marks Entry Portal", layout="wide")


def clean_columns(df):
    """Removes extra spaces, replaces spaces with underscores, and lowercases headers."""
    df.columns = [str(col).strip().replace(" ", "_").lower() for col in df.columns]
    return df


def find_logo_file(base_filename):
    """Finds the logo file next to app.py regardless of extension (.png/.jpg/.jpeg/.webp) or case."""
    stem = Path(base_filename).stem.lower()
    if not APP_DIR.exists():
        return None
    for f in APP_DIR.iterdir():
        if f.is_file() and f.stem.lower() == stem and f.suffix.lower() in [".png", ".jpg", ".jpeg", ".webp"]:
            return str(f)
    return None


# --- DATABASE INITIALIZATION ---
def init_db():
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS students (
            enrollment_no TEXT PRIMARY KEY,
            student_name TEXT,
            semester TEXT
        )
    """)
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS courses (
            course_code TEXT PRIMARY KEY,
            course_name TEXT,
            semester TEXT,
            course_password TEXT DEFAULT '',
            mid_max INTEGER DEFAULT 0,
            mid_pass INTEGER DEFAULT 0,
            ese_max INTEGER DEFAULT 0,
            ese_pass INTEGER DEFAULT 0,
            pa_max INTEGER DEFAULT 0,
            pa_pass INTEGER DEFAULT 0,
            q1_max REAL,
            q2_max REAL,
            q3_max REAL,
            q4_max REAL
        )
    """)

    # Safely add course_password column if upgrading an existing database
    existing_cols = [row[1] for row in cursor.execute("PRAGMA table_info(courses)").fetchall()]
    if "course_password" not in existing_cols:
        cursor.execute("ALTER TABLE courses ADD COLUMN course_password TEXT DEFAULT ''")

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS marks (
            enrollment_no TEXT,
            course_code TEXT,
            exam_type TEXT,
            q1 REAL DEFAULT 0.0,
            q2 REAL DEFAULT 0.0,
            q3 REAL DEFAULT 0.0,
            q4 REAL DEFAULT 0.0,
            marks_obtained REAL DEFAULT 0.0,
            status TEXT DEFAULT 'Present',
            PRIMARY KEY (enrollment_no, course_code, exam_type)
        )
    """)

    cursor.execute("SELECT COUNT(*) FROM courses")
    if cursor.fetchone()[0] == 0:
        try:
            sync_from_excel(conn)
        except Exception as e:
            st.error(f"Error reading master_data.xlsx: {e}")
            st.stop()

    conn.commit()
    conn.close()


# --- HELPER FUNCTIONS ---
def get_connection():
    return sqlite3.connect(DB_FILE, check_same_thread=False)


def sync_from_excel(conn):
    """Reads Courses sheet (with per-course passwords) + per-semester student sheets without deleting old marks."""
    xl = pd.ExcelFile(MASTER_EXCEL)
    df_courses = clean_columns(xl.parse("Courses"))
    cursor = conn.cursor()

    # 1. Remove any 'Not Enrolled' placeholder rows already in the database
    cursor.execute(
        "DELETE FROM students WHERE LOWER(TRIM(enrollment_no)) IN ('not enrolled', 'na', 'n/a', 'nan', '-')"
    )
    cursor.execute(
        "DELETE FROM marks WHERE LOWER(TRIM(enrollment_no)) IN ('not enrolled', 'na', 'n/a', 'nan', '-')"
    )

    # 2. Read every sheet except 'Courses' as a Semester Student List
    for sheet_name in xl.sheet_names:
        if sheet_name.strip().lower() == "courses":
            continue

        df_stu = clean_columns(xl.parse(sheet_name))
        if "enrollment_no" not in df_stu.columns or "student_name" not in df_stu.columns:
            continue

        has_sem_col = "semester" in df_stu.columns

        for _, row in df_stu.dropna(subset=["enrollment_no"]).iterrows():
            enroll_val = str(row["enrollment_no"]).strip()
            if not enroll_val or enroll_val.lower() in ["not enrolled", "na", "n/a", "nan", "-"]:
                continue

            sem_val = (
                str(row["semester"]).strip()
                if has_sem_col and pd.notna(row["semester"])
                else str(sheet_name).strip()
            )
            cursor.execute(
                """
                INSERT INTO students (enrollment_no, student_name, semester)
                VALUES (?, ?, ?)
                ON CONFLICT(enrollment_no) DO UPDATE SET
                    student_name = excluded.student_name,
                    semester = excluded.semester
                """,
                (
                    enroll_val,
                    str(row["student_name"]).strip(),
                    sem_val,
                ),
            )

    # 3. Add/update courses including optional course_password
    for _, row in df_courses.dropna(subset=["course_code"]).iterrows():
        c_pwd = ""
        if "course_password" in df_courses.columns and pd.notna(row["course_password"]):
            raw_pwd = str(row["course_password"]).strip()
            if raw_pwd.endswith(".0") and raw_pwd[:-2].isdigit():
                raw_pwd = raw_pwd[:-2]
            c_pwd = raw_pwd

        mid_max = int(row["mid_max"]) if "mid_max" in df_courses.columns and pd.notna(row["mid_max"]) else 0
        mid_pass = int(row["mid_pass"]) if "mid_pass" in df_courses.columns and pd.notna(row["mid_pass"]) else 0
        ese_max = int(row["ese_max"]) if "ese_max" in df_courses.columns and pd.notna(row["ese_max"]) else 0
        ese_pass = int(row["ese_pass"]) if "ese_pass" in df_courses.columns and pd.notna(row["ese_pass"]) else 0
        pa_max = int(row["pa_max"]) if "pa_max" in df_courses.columns and pd.notna(row["pa_max"]) else 0
        pa_pass = int(row["pa_pass"]) if "pa_pass" in df_courses.columns and pd.notna(row["pa_pass"]) else 0

        q1_m = float(row["q1_max"]) if "q1_max" in df_courses.columns and pd.notna(row["q1_max"]) else float(mid_max)
        q2_m = float(row["q2_max"]) if "q2_max" in df_courses.columns and pd.notna(row["q2_max"]) else float(mid_max)
        q3_m = float(row["q3_max"]) if "q3_max" in df_courses.columns and pd.notna(row["q3_max"]) else float(mid_max)
        q4_m = float(row["q4_max"]) if "q4_max" in df_courses.columns and pd.notna(row["q4_max"]) else float(mid_max)

        cursor.execute(
            """
            INSERT INTO courses (
                course_code, course_name, semester, course_password,
                mid_max, mid_pass, ese_max, ese_pass, pa_max, pa_pass,
                q1_max, q2_max, q3_max, q4_max
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(course_code) DO UPDATE SET
                course_name = excluded.course_name,
                semester = excluded.semester,
                course_password = excluded.course_password,
                mid_max = excluded.mid_max,
                mid_pass = excluded.mid_pass,
                ese_max = excluded.ese_max,
                ese_pass = excluded.ese_pass,
                pa_max = excluded.pa_max,
                pa_pass = excluded.pa_pass,
                q1_max = excluded.q1_max,
                q2_max = excluded.q2_max,
                q3_max = excluded.q3_max,
                q4_max = excluded.q4_max
            """,
            (
                str(row["course_code"]).strip(),
                str(row["course_name"]).strip(),
                str(row["semester"]).strip(),
                c_pwd,
                mid_max, mid_pass, ese_max, ese_pass, pa_max, pa_pass,
                q1_m, q2_m, q3_m, q4_m,
            ),
        )

    conn.commit()


def restore_from_backup_excel(conn, uploaded_file):
    """Restores all Mid, Remedial, ESE, and PA marks from the Detailed_Audit_Log tab of a compiled backup Excel."""
    xl = pd.ExcelFile(uploaded_file)
    if "Detailed_Audit_Log" not in xl.sheet_names:
        raise ValueError("Uploaded Excel does not contain the 'Detailed_Audit_Log' sheet.")

    df_audit = xl.parse("Detailed_Audit_Log", header=3)
    required_cols = {"Enrollment No", "Course Code"}
    if not required_cols.issubset(set(df_audit.columns)):
        raise ValueError("Invalid backup structure in 'Detailed_Audit_Log'.")

    cursor = conn.cursor()
    restored_count = 0

    def safe_num(val):
        return float(val) if pd.notna(val) else 0.0

    for _, row in df_audit.dropna(subset=["Enrollment No", "Course Code"]).iterrows():
        enroll = str(row["Enrollment No"]).strip()
        code = str(row["Course Code"]).strip()
        if not enroll or enroll.lower() in ["not enrolled", "na", "n/a", "nan", "-"]:
            continue

        # 1. Restore Mid-Sem if entered
        if "Mid_Status" in df_audit.columns and pd.notna(row["Mid_Status"]):
            mid_st = str(row["Mid_Status"]).strip()
            if mid_st in ["Present", "Absent", "Detained"]:
                q1 = safe_num(row.get("Mid_Q1"))
                q2 = safe_num(row.get("Mid_Q2"))
                q3 = safe_num(row.get("Mid_Q3"))
                q4 = safe_num(row.get("Mid_Q4"))
                tot = 0.0 if mid_st in ["Absent", "Detained"] else safe_num(row.get("Mid_Total"))
                cursor.execute(
                    """
                    INSERT INTO marks (enrollment_no, course_code, exam_type, q1, q2, q3, q4, marks_obtained, status)
                    VALUES (?, ?, 'Mid', ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(enrollment_no, course_code, exam_type) DO UPDATE SET
                        q1=excluded.q1, q2=excluded.q2, q3=excluded.q3, q4=excluded.q4,
                        marks_obtained=excluded.marks_obtained, status=excluded.status
                    """,
                    (enroll, code, q1, q2, q3, q4, tot, mid_st),
                )
                restored_count += 1

        # 2. Restore Remedial if entered
        if "Rem_Status" in df_audit.columns and pd.notna(row["Rem_Status"]):
            rem_st = str(row["Rem_Status"]).strip()
            if rem_st in ["Present", "Absent", "Detained"]:
                q1 = safe_num(row.get("Rem_Q1"))
                q2 = safe_num(row.get("Rem_Q2"))
                q3 = safe_num(row.get("Rem_Q3"))
                q4 = safe_num(row.get("Rem_Q4"))
                tot = 0.0 if rem_st in ["Absent", "Detained"] else safe_num(row.get("Rem_Total"))
                cursor.execute(
                    """
                    INSERT INTO marks (enrollment_no, course_code, exam_type, q1, q2, q3, q4, marks_obtained, status)
                    VALUES (?, ?, 'Remedial', ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(enrollment_no, course_code, exam_type) DO UPDATE SET
                        q1=excluded.q1, q2=excluded.q2, q3=excluded.q3, q4=excluded.q4,
                        marks_obtained=excluded.marks_obtained, status=excluded.status
                    """,
                    (enroll, code, q1, q2, q3, q4, tot, rem_st),
                )
                restored_count += 1

        # 3. Restore ESE if entered
        if "ESE_Status" in df_audit.columns and pd.notna(row["ESE_Status"]):
            ese_st = str(row["ESE_Status"]).strip()
            if ese_st in ["Present", "Absent", "Detained"]:
                tot = 0.0 if ese_st in ["Absent", "Detained"] else safe_num(row.get("ESE_Marks"))
                cursor.execute(
                    """
                    INSERT INTO marks (enrollment_no, course_code, exam_type, q1, q2, q3, q4, marks_obtained, status)
                    VALUES (?, ?, 'ESE', 0.0, 0.0, 0.0, 0.0, ?, ?)
                    ON CONFLICT(enrollment_no, course_code, exam_type) DO UPDATE SET
                        marks_obtained=excluded.marks_obtained, status=excluded.status
                    """,
                    (enroll, code, tot, ese_st),
                )
                restored_count += 1

        # 4. Restore PA if entered
        if "PA_Status" in df_audit.columns and pd.notna(row["PA_Status"]):
            pa_st = str(row["PA_Status"]).strip()
            if pa_st in ["Present", "Absent", "Detained"]:
                tot = 0.0 if pa_st in ["Absent", "Detained"] else safe_num(row.get("PA_Marks"))
                cursor.execute(
                    """
                    INSERT INTO marks (enrollment_no, course_code, exam_type, q1, q2, q3, q4, marks_obtained, status)
                    VALUES (?, ?, 'PA', 0.0, 0.0, 0.0, 0.0, ?, ?)
                    ON CONFLICT(enrollment_no, course_code, exam_type) DO UPDATE SET
                        marks_obtained=excluded.marks_obtained, status=excluded.status
                    """,
                    (enroll, code, tot, pa_st),
                )
                restored_count += 1

    conn.commit()
    return restored_count


init_db()


def build_compiled_excel(conn):
    """Creates a multi-tab Excel workbook showing 'N/A' for inactive components and summing active ones."""
    raw_df = pd.read_sql(
        """
        SELECT 
            c.semester AS "Semester",
            s.enrollment_no AS "Enrollment No",
            s.student_name AS "Student Name",
            c.course_code AS "Course Code",
            c.course_name AS "Course Name",
            c.mid_max AS "Mid_Max",
            c.ese_max AS "ESE_Max",
            c.pa_max AS "PA_Max",
            mid.q1 AS "Mid_Q1", mid.q2 AS "Mid_Q2", mid.q3 AS "Mid_Q3", mid.q4 AS "Mid_Q4",
            mid.marks_obtained AS "Mid_Total",
            mid.status AS "Mid_Status",
            rem.q1 AS "Rem_Q1", rem.q2 AS "Rem_Q2", rem.q3 AS "Rem_Q3", rem.q4 AS "Rem_Q4",
            rem.marks_obtained AS "Rem_Total",
            rem.status AS "Rem_Status",
            ese.marks_obtained AS "ESE_Marks",
            ese.status AS "ESE_Status",
            pa.marks_obtained AS "PA_Marks",
            pa.status AS "PA_Status",
            COALESCE(rem.marks_obtained, mid.marks_obtained, 0.0) AS "Final_Mid_Num",
            COALESCE(rem.status, mid.status, 'Pending') AS "Final_Mid_Status",
            COALESCE(ese.marks_obtained, 0.0) AS "Final_ESE_Num",
            COALESCE(ese.status, 'Pending') AS "Final_ESE_Status",
            COALESCE(pa.marks_obtained, 0.0) AS "Final_PA_Num",
            COALESCE(pa.status, 'Pending') AS "Final_PA_Status"
        FROM courses c
        JOIN students s 
            ON s.semester = c.semester 
            OR EXISTS (
                SELECT 1 FROM marks m_chk 
                WHERE m_chk.enrollment_no = s.enrollment_no 
                  AND m_chk.course_code = c.course_code
            )
        LEFT JOIN marks mid 
            ON s.enrollment_no = mid.enrollment_no AND c.course_code = mid.course_code AND mid.exam_type = 'Mid'
        LEFT JOIN marks rem 
            ON s.enrollment_no = rem.enrollment_no AND c.course_code = rem.course_code AND rem.exam_type = 'Remedial'
        LEFT JOIN marks ese 
            ON s.enrollment_no = ese.enrollment_no AND c.course_code = ese.course_code AND ese.exam_type = 'ESE'
        LEFT JOIN marks pa 
            ON s.enrollment_no = pa.enrollment_no AND c.course_code = pa.course_code AND pa.exam_type = 'PA'
        ORDER BY c.semester, s.enrollment_no, c.course_code
        """,
        conn,
    )

    def fmt_cell(val, status, max_cap):
        if int(max_cap) <= 0:
            return "N/A"
        if status in ["Absent", "Detained", "Pending"]:
            return status
        return float(val)

    def num_val(val, status, max_cap):
        if int(max_cap) <= 0 or status in ["Absent", "Detained", "Pending"]:
            return 0.0
        return float(val)

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sem_name, sem_group in raw_df.groupby("Semester"):
            wide_rows = []
            for (enroll, name), stu_df in sem_group.groupby(["Enrollment No", "Student Name"]):
                row_dict = {"Enrollment No": enroll, "Student Name": name}
                grand_total = 0.0
                for _, c_row in stu_df.iterrows():
                    code = c_row["Course Code"]
                    m_max, e_max, p_max = c_row["Mid_Max"], c_row["ESE_Max"], c_row["PA_Max"]

                    if int(m_max) > 0:
                        row_dict[f"{code} (Mid/Rem)"] = fmt_cell(c_row["Final_Mid_Num"], c_row["Final_Mid_Status"], m_max)
                    if int(e_max) > 0:
                        row_dict[f"{code} (ESE)"] = fmt_cell(c_row["Final_ESE_Num"], c_row["Final_ESE_Status"], e_max)
                    if int(p_max) > 0:
                        row_dict[f"{code} (PA)"] = fmt_cell(c_row["Final_PA_Num"], c_row["Final_PA_Status"], p_max)

                    sub_tot = (
                        num_val(c_row["Final_Mid_Num"], c_row["Final_Mid_Status"], m_max)
                        + num_val(c_row["Final_ESE_Num"], c_row["Final_ESE_Status"], e_max)
                        + num_val(c_row["Final_PA_Num"], c_row["Final_PA_Status"], p_max)
                    )
                    row_dict[f"{code} Total"] = sub_tot
                    grand_total += sub_tot

                row_dict["Grand Total"] = grand_total
                wide_rows.append(row_dict)

            final_sheet = pd.DataFrame(wide_rows)
            safe_sheet_name = str(sem_name)[:31]
            final_sheet.to_excel(writer, index=False, sheet_name=safe_sheet_name, startrow=3)

            ws = writer.sheets[safe_sheet_name]
            ws["A1"] = COLLEGE_NAME
            ws["A2"] = f"{DEPARTMENT_NAME} — {sem_name} Compiled Mark Sheet (Mid / Remedial / ESE / PA)"

        audit_cols = [
            "Semester", "Enrollment No", "Student Name", "Course Code", "Course Name",
            "Mid_Max", "Mid_Q1", "Mid_Q2", "Mid_Q3", "Mid_Q4", "Mid_Total", "Mid_Status",
            "Rem_Q1", "Rem_Q2", "Rem_Q3", "Rem_Q4", "Rem_Total", "Rem_Status",
            "ESE_Max", "ESE_Marks", "ESE_Status", "PA_Max", "PA_Marks", "PA_Status"
        ]
        audit_df = raw_df[audit_cols]
        audit_df.to_excel(writer, index=False, sheet_name="Detailed_Audit_Log", startrow=3)
        ws_audit = writer.sheets["Detailed_Audit_Log"]
        ws_audit["A1"] = COLLEGE_NAME
        ws_audit["A2"] = f"{DEPARTMENT_NAME} — Question-Wise & Exam Audit Breakdown"

    return output.getvalue()


# --- COLLEGE & DEPARTMENT HEADER WITH LOGOS & CUSTOM TYPOGRAPHY ---
college_logo_path = find_logo_file(COLLEGE_LOGO_FILE)
dept_logo_path = find_logo_file(DEPT_LOGO_FILE)

col_left, col_mid, col_right = st.columns([1, 5, 1])

with col_left:
    if college_logo_path:
        st.image(college_logo_path, use_container_width=True)

with col_mid:
    st.markdown(
        f"""
<div style="background-color: #1E3A8A; padding: 16px 22px; border-radius: 10px; border-left: 6px solid #38BDF8; border-right: 6px solid #38BDF8; text-align: center;">
<h2 style="color: #FFFFFF; margin: 0; font-family: 'Georgia', 'Times New Roman', serif; font-size: 26px; font-weight: 700; letter-spacing: 0.8px; text-transform: uppercase;">{COLLEGE_NAME}</h2>
<h4 style="color: #BAE6FD; margin: 6px 0 6px 0; font-family: 'Segoe UI', 'Calibri', sans-serif; font-size: 17px; font-weight: 600; letter-spacing: 0.4px;">{DEPARTMENT_NAME}</h4>
<p style="color: #E2E8F0; margin: 0; font-family: 'Segoe UI', 'Calibri', sans-serif; font-size: 13px;">Examination Marks Entry Portal (Mid-Sem • Remedial • ESE • PA)</p>
</div>
""",
        unsafe_allow_html=True,
    )

with col_right:
    if dept_logo_path:
        st.image(dept_logo_path, use_container_width=True)

st.markdown("<div style='margin-bottom: 12px;'></div>", unsafe_allow_html=True)

conn = get_connection()
is_admin = False

# --- SIDEBAR: 4 EXAM TYPES & ADMIN CONTROLS ---
with st.sidebar:
    st.header("1. Exam Category & Selection")
    exam_choice = st.radio(
        "Select Exam Type",
        [
            "Mid-Sem (Regular)",
            "Remedial (Failed Mid-Sem Only)",
            "ESE (20 Marks)",
            "PA (30 Marks)",
        ],
    )

    exam_map = {
        "Mid-Sem (Regular)": "Mid",
        "Remedial (Failed Mid-Sem Only)": "Remedial",
        "ESE (20 Marks)": "ESE",
        "PA (30 Marks)": "PA",
    }
    db_exam_type = exam_map[exam_choice]

    if db_exam_type in ["Mid", "Remedial"]:
        comp_filter = "mid_max > 0"
    elif db_exam_type == "ESE":
        comp_filter = "ese_max > 0"
    else:
        comp_filter = "pa_max > 0"

    semesters = pd.read_sql(
        f"SELECT DISTINCT semester FROM courses WHERE {comp_filter} ORDER BY semester", conn
    )["semester"].tolist()

    def render_admin_panel():
        global is_admin
        st.divider()
        st.header("Coordinator Tools (Admin Only)")
        entered_pwd = st.text_input(
            "Enter Admin Password", type="password", placeholder="Coordinator PIN"
        )
        if entered_pwd:
            if entered_pwd == ADMIN_PASSWORD:
                is_admin = True
                st.success("Admin access verified (All courses unlocked).")

                # 1. Backup / Export
                excel_bytes = build_compiled_excel(conn)
                st.download_button(
                    label="Download Compiled Mark Sheet (Backup)",
                    data=excel_bytes,
                    file_name="Compiled_All_Exams_Marksheet.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                )

                # 2. 1-Click Restore from Backup Excel
                st.markdown("---")
                st.caption("Restore Marks from Previous Backup Excel")
                backup_file = st.file_uploader(
                    "Upload Compiled_All_Exams_Marksheet.xlsx",
                    type=["xlsx"],
                    key="backup_uploader",
                )
                if backup_file is not None:
                    if st.button("Restore All Marks Now"):
                        try:
                            count = restore_from_backup_excel(conn, backup_file)
                            st.success(f"Restored {count} exam mark entries from backup!")
                            st.rerun()
                        except Exception as e:
                            st.error(f"Restore failed: {e}")

                # 3. Sync New Semester / Master Data
                st.markdown("---")
                st.caption("Semester Promotion & Course Update")
                if st.button("Sync New Semester from master_data.xlsx"):
                    try:
                        sync_from_excel(conn)
                        st.success("Students, courses & course passwords synced!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Sync failed (close Excel if open): {e}")
            else:
                st.error("Incorrect Admin Password.")

    if not semesters:
        st.info(f"No courses have the '{exam_choice}' component configured (> 0 marks).")
        render_admin_panel()
        st.stop()

    selected_sem = st.selectbox("Select Semester", semesters)

    courses_df = pd.read_sql(
        f"""SELECT course_code, course_name, course_password,
                   mid_max, mid_pass, ese_max, ese_pass, pa_max, pa_pass,
                   q1_max, q2_max, q3_max, q4_max
            FROM courses WHERE semester = ? AND {comp_filter}
            ORDER BY course_code""",
        conn,
        params=(selected_sem,),
    )
    course_options = {
        f"{row['course_code']} - {row['course_name']}": row
        for _, row in courses_df.iterrows()
    }

    selected_course_label = st.selectbox("Select Course", list(course_options.keys()))
    c_info = course_options[selected_course_label]
    course_code = c_info["course_code"]
    course_name = c_info["course_name"]
    required_course_pwd = str(c_info["course_password"] or "").strip()

    if db_exam_type in ["Mid", "Remedial"]:
        max_marks = int(c_info["mid_max"])
        pass_marks = int(c_info["mid_pass"])
    elif db_exam_type == "ESE":
        max_marks = int(c_info["ese_max"])
        pass_marks = int(c_info["ese_pass"])
    else:
        max_marks = int(c_info["pa_max"])
        pass_marks = int(c_info["pa_pass"])

    render_admin_panel()

# --- COURSE PASSWORD GATE ---
st.subheader(f"[{exam_choice}] {course_code} — {course_name}")

if required_course_pwd and not is_admin:
    col_pwd, _ = st.columns([1.2, 2])
    with col_pwd:
        faculty_pwd = st.text_input(
            f"Enter Course Password for {course_code}",
            type="password",
            key=f"pwd_{course_code}",
            placeholder="Faculty Subject PIN",
        )
    if faculty_pwd != required_course_pwd and faculty_pwd != ADMIN_PASSWORD:
        if faculty_pwd:
            st.error("Incorrect password for this course.")
        else:
            st.info(
                f"This subject ({course_code}) is password-protected. Enter the course PIN assigned to {course_code} to view or enter marks."
            )
        conn.close()
        st.stop()

# --- MAIN PANEL: MARKS ENTRY GRID ---
if db_exam_type in ["Mid", "Remedial"]:
    st.caption(
        f"Enter question-wise marks (Q1–Q4). Maximum Total: {max_marks} | Passing Marks: {pass_marks}. Total calculates automatically on save."
    )
    q1_cap = float(c_info["q1_max"]) if pd.notna(c_info["q1_max"]) else float(max_marks)
    q2_cap = float(c_info["q2_max"]) if pd.notna(c_info["q2_max"]) else float(max_marks)
    q3_cap = float(c_info["q3_max"]) if pd.notna(c_info["q3_max"]) else float(max_marks)
    q4_cap = float(c_info["q4_max"]) if pd.notna(c_info["q4_max"]) else float(max_marks)

    if db_exam_type == "Mid":
        query = """
            SELECT 
                s.enrollment_no AS "Enrollment No",
                s.student_name AS "Student Name",
                COALESCE(m.q1, 0.0) AS "Q1",
                COALESCE(m.q2, 0.0) AS "Q2",
                COALESCE(m.q3, 0.0) AS "Q3",
                COALESCE(m.q4, 0.0) AS "Q4",
                COALESCE(m.marks_obtained, 0.0) AS "Total",
                COALESCE(m.status, 'Present') AS "Status",
                CASE 
                    WHEN m.marks_obtained IS NULL THEN 'Pending'
                    WHEN m.status IN ('Absent', 'Detained') OR m.marks_obtained < ? THEN 'FAIL'
                    ELSE 'PASS'
                END AS "Result"
            FROM students s
            LEFT JOIN marks m 
                ON s.enrollment_no = m.enrollment_no AND m.course_code = ? AND m.exam_type = 'Mid'
            WHERE s.semester = ?
            ORDER BY s.enrollment_no
        """
        df_entry = pd.read_sql(query, conn, params=(pass_marks, course_code, selected_sem))
    else:
        mid_pass_limit = int(c_info["mid_pass"])
        query = """
            SELECT 
                s.enrollment_no AS "Enrollment No",
                s.student_name AS "Student Name",
                mid.marks_obtained AS "Mid-Sem Marks",
                COALESCE(rem.q1, 0.0) AS "Q1",
                COALESCE(rem.q2, 0.0) AS "Q2",
                COALESCE(rem.q3, 0.0) AS "Q3",
                COALESCE(rem.q4, 0.0) AS "Q4",
                COALESCE(rem.marks_obtained, 0.0) AS "Total",
                COALESCE(rem.status, 'Present') AS "Status",
                CASE 
                    WHEN rem.marks_obtained IS NULL THEN 'Pending'
                    WHEN rem.status IN ('Absent', 'Detained') OR rem.marks_obtained < ? THEN 'FAIL'
                    ELSE 'PASS'
                END AS "Result"
            FROM students s
            JOIN marks mid 
                ON s.enrollment_no = mid.enrollment_no 
                AND mid.course_code = ? 
                AND mid.exam_type = 'Mid'
            LEFT JOIN marks rem 
                ON s.enrollment_no = rem.enrollment_no 
                AND rem.course_code = ? 
                AND rem.exam_type = 'Remedial'
            WHERE s.semester = ?
              AND (mid.marks_obtained < ? OR mid.status IN ('Absent', 'Detained'))
            ORDER BY s.enrollment_no
        """
        df_entry = pd.read_sql(
            query, conn, params=(pass_marks, course_code, course_code, selected_sem, mid_pass_limit)
        )

    if df_entry.empty and db_exam_type == "Remedial":
        st.success(f"No failed or absent students found for {course_code} in Mid-Sem!")
    else:
        locked_cols = (
            ["Enrollment No", "Student Name", "Mid-Sem Marks", "Total", "Result"]
            if db_exam_type == "Remedial"
            else ["Enrollment No", "Student Name", "Total", "Result"]
        )
        edited_df = st.data_editor(
            df_entry,
            use_container_width=True,
            hide_index=True,
            disabled=locked_cols,
            column_config={
                "Q1": st.column_config.NumberColumn("Q1", min_value=0.0, max_value=q1_cap, step=0.5, format="%.1f"),
                "Q2": st.column_config.NumberColumn("Q2", min_value=0.0, max_value=q2_cap, step=0.5, format="%.1f"),
                "Q3": st.column_config.NumberColumn("Q3", min_value=0.0, max_value=q3_cap, step=0.5, format="%.1f"),
                "Q4": st.column_config.NumberColumn("Q4", min_value=0.0, max_value=q4_cap, step=0.5, format="%.1f"),
                "Total": st.column_config.NumberColumn(f"Total ({max_marks})", format="%.1f"),
                "Status": st.column_config.SelectboxColumn(
                    "Attendance Status",
                    options=["Present", "Absent", "Detained"],
                    required=True,
                ),
            },
        )

        if st.button(f"Save {db_exam_type} Question-Wise Marks", type="primary"):
            errors = []
            for _, row in edited_df.iterrows():
                if row["Status"] not in ["Absent", "Detained"]:
                    row_sum = float(row["Q1"]) + float(row["Q2"]) + float(row["Q3"]) + float(row["Q4"])
                    if row_sum > float(max_marks):
                        errors.append(
                            f"{row['Enrollment No']} ({row['Student Name']}): Q1–Q4 sum is {row_sum:.1f}, which exceeds max marks ({max_marks})."
                        )

            if errors:
                for err in errors:
                    st.error(err)
            else:
                cursor = conn.cursor()
                for _, row in edited_df.iterrows():
                    if row["Status"] in ["Absent", "Detained"]:
                        q1_v = q2_v = q3_v = q4_v = tot_v = 0.0
                    else:
                        q1_v = float(row["Q1"])
                        q2_v = float(row["Q2"])
                        q3_v = float(row["Q3"])
                        q4_v = float(row["Q4"])
                        tot_v = q1_v + q2_v + q3_v + q4_v

                    cursor.execute(
                        """
                        INSERT INTO marks (enrollment_no, course_code, exam_type, q1, q2, q3, q4, marks_obtained, status)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                        ON CONFLICT(enrollment_no, course_code, exam_type) 
                        DO UPDATE SET 
                            q1=excluded.q1, q2=excluded.q2, q3=excluded.q3, q4=excluded.q4,
                            marks_obtained=excluded.marks_obtained, status=excluded.status
                        """,
                        (row["Enrollment No"], course_code, db_exam_type, q1_v, q2_v, q3_v, q4_v, tot_v, row["Status"]),
                    )
                conn.commit()
                st.success(f"{db_exam_type} question-wise marks & totals saved successfully for {course_code}!")
                st.rerun()

else:
    # ESE or PA — Single Marks Column
    st.caption(
        f"Maximum Marks: {max_marks} | Passing Marks: {pass_marks} | Double-click 'Marks' or 'Status' to edit."
    )
    query = """
        SELECT 
            s.enrollment_no AS "Enrollment No",
            s.student_name AS "Student Name",
            COALESCE(m.marks_obtained, 0.0) AS "Marks",
            COALESCE(m.status, 'Present') AS "Status",
            CASE 
                WHEN m.marks_obtained IS NULL THEN 'Pending'
                WHEN m.status IN ('Absent', 'Detained') OR m.marks_obtained < ? THEN 'FAIL'
                ELSE 'PASS'
            END AS "Result"
        FROM students s
        LEFT JOIN marks m 
            ON s.enrollment_no = m.enrollment_no 
            AND m.course_code = ? 
            AND m.exam_type = ?
        WHERE s.semester = ?
        ORDER BY s.enrollment_no
    """
    df_entry = pd.read_sql(
        query, conn, params=(pass_marks, course_code, db_exam_type, selected_sem)
    )

    edited_df = st.data_editor(
        df_entry,
        use_container_width=True,
        hide_index=True,
        disabled=["Enrollment No", "Student Name", "Result"],
        column_config={
            "Marks": st.column_config.NumberColumn(
                f"{db_exam_type} Marks (0 - {max_marks})",
                min_value=0.0,
                max_value=float(max_marks),
                step=0.5,
                format="%.1f",
            ),
            "Status": st.column_config.SelectboxColumn(
                "Attendance Status",
                options=["Present", "Absent", "Detained"],
                required=True,
            ),
        },
    )

    if st.button(f"Save {db_exam_type} Marks", type="primary"):
        cursor = conn.cursor()
        for _, row in edited_df.iterrows():
            final_marks = (
                0.0 if row["Status"] in ["Absent", "Detained"] else float(row["Marks"])
            )
            cursor.execute(
                """
                INSERT INTO marks (enrollment_no, course_code, exam_type, q1, q2, q3, q4, marks_obtained, status)
                VALUES (?, ?, ?, 0.0, 0.0, 0.0, 0.0, ?, ?)
                ON CONFLICT(enrollment_no, course_code, exam_type) 
                DO UPDATE SET marks_obtained=excluded.marks_obtained, status=excluded.status
                """,
                (row["Enrollment No"], course_code, db_exam_type, final_marks, row["Status"]),
            )
        conn.commit()
        st.success(f"{db_exam_type} marks saved successfully for {course_code}!")
        st.rerun()

conn.close()