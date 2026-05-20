from flask import Flask, render_template, request, redirect, url_for, jsonify, session, send_file
import pandas as pd
import csv
from email.message import EmailMessage
import hashlib
import io
import json
import os
import secrets
import smtplib
import sqlite3
from datetime import datetime, timedelta
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash
from functools import wraps

app = Flask(__name__)
app.secret_key = os.environ.get("STORYDATA_SECRET_KEY") or "storydata_preview_secret_key"
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.environ.get("FLASK_ENV") == "production",
    PERMANENT_SESSION_LIFETIME=timedelta(hours=12)
)

DATABASE = "storydata.db"
PASSWORD_HASH_METHOD = "scrypt"
MIN_PASSWORD_LENGTH = 10
PASSWORD_RESET_TOKEN_BYTES = 32
PASSWORD_RESET_TOKEN_MINUTES = 30
MAX_UPLOAD_BYTES = 10 * 1024 * 1024
MAX_DATASET_ROWS = 10000
MAX_DATASET_COLUMNS = 100
SUPPORTED_UPLOAD_EXTENSIONS = (".csv", ".xlsx", ".xls")


class DatasetValidationError(Exception):
    pass


def now_display():
    return datetime.now().strftime("%B %d, %Y • %I:%M %p")


def get_db_connection():
    conn = sqlite3.connect(DATABASE)
    conn.row_factory = sqlite3.Row
    return conn


def ensure_projects_schema():
    conn = get_db_connection()
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS projects (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            project_name TEXT NOT NULL,
            file_name TEXT NOT NULL,
            saved_file_name TEXT NOT NULL,
            uploaded_at TEXT NOT NULL
        )
    """)

    cursor.execute("PRAGMA table_info(projects)")
    existing_columns = [row["name"] for row in cursor.fetchall()]

    columns_to_add = {
        "user_id": "INTEGER",
        "selected_columns": "TEXT DEFAULT '[]'",
        "source_type": "TEXT DEFAULT 'Unknown'",
        "row_count": "INTEGER DEFAULT 0",
        "column_count": "INTEGER DEFAULT 0",
        "last_opened_at": "TEXT DEFAULT ''",
        "chart_type": "TEXT DEFAULT 'bar'",
        "x_axis": "TEXT DEFAULT ''",
        "y_axis": "TEXT DEFAULT ''",
        "chart_color": "TEXT DEFAULT '#6366f1'",
        "font_family": "TEXT DEFAULT \"'Inter'\"",
        "corner_radius": "INTEGER DEFAULT 12",
        "transparency": "REAL DEFAULT 0.4",
        "export_file_name": "TEXT DEFAULT ''",
        "chart_title": "TEXT DEFAULT ''",
        "export_x_title": "TEXT DEFAULT ''",
        "export_y_title": "TEXT DEFAULT ''",
        "file_blob": "BLOB",
        "mime_type": "TEXT DEFAULT 'application/octet-stream'"
    }

    for col_name, col_def in columns_to_add.items():
        if col_name not in existing_columns:
            cursor.execute(f"ALTER TABLE projects ADD COLUMN {col_name} {col_def}")

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            email TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL,
            created_at TEXT NOT NULL
        )
    """)

    cursor.execute("PRAGMA table_info(users)")
    user_columns = [row["name"] for row in cursor.fetchall()]
    if "theme_preference" not in user_columns:
        cursor.execute("ALTER TABLE users ADD COLUMN theme_preference TEXT DEFAULT 'light'")

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS password_reset_tokens (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            token_hash TEXT NOT NULL UNIQUE,
            expires_at TEXT NOT NULL,
            used_at TEXT,
            created_at TEXT NOT NULL,
            FOREIGN KEY (user_id) REFERENCES users (id)
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS pending_uploads (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            file_name TEXT NOT NULL,
            saved_file_name TEXT NOT NULL,
            source_type TEXT NOT NULL,
            mime_type TEXT DEFAULT 'application/octet-stream',
            file_blob BLOB NOT NULL,
            created_at TEXT NOT NULL
        )
    """)

    conn.commit()
    conn.close()


def infer_mime_type(file_name: str) -> str:
    lower_name = file_name.lower()
    if lower_name.endswith(".csv"):
        return "text/csv"
    if lower_name.endswith(".xlsx"):
        return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    if lower_name.endswith(".xls"):
        return "application/vnd.ms-excel"
    return "application/octet-stream"


def load_dataframe_from_bytes(file_bytes: bytes, file_name: str) -> pd.DataFrame:
    buffer = io.BytesIO(file_bytes)
    if file_name.lower().endswith(".csv"):
        return pd.read_csv(buffer)
    return pd.read_excel(buffer)


def load_dataframe_for_project(project) -> pd.DataFrame:
    file_blob = project["file_blob"] if "file_blob" in project.keys() else None

    if file_blob:
        return load_dataframe_from_bytes(file_blob, project["file_name"])

    legacy_file_path = os.path.join("uploads", project["saved_file_name"])
    if os.path.exists(legacy_file_path):
        if legacy_file_path.lower().endswith(".csv"):
            return pd.read_csv(legacy_file_path)
        return pd.read_excel(legacy_file_path)

    raise FileNotFoundError("Stored dataset file no longer exists.")


def is_numeric_like(value) -> bool:
    if pd.isna(value):
        return False

    text = str(value).strip()
    if not text:
        return False

    try:
        float(text.replace(",", "").replace("$", "").replace("%", ""))
        return True
    except ValueError:
        return False


def validate_csv_structure(file_bytes: bytes, file_name: str, is_manual: bool = False):
    try:
        text = file_bytes.decode("utf-8-sig")
    except UnicodeDecodeError:
        raise DatasetValidationError("We couldn't read this CSV text. Please save it as UTF-8 CSV and try again.")

    if not text.strip():
        raise DatasetValidationError("Your data is empty. Add a header row and at least one data row, then try again.")

    rows = [row for row in csv.reader(io.StringIO(text)) if any(str(cell).strip() for cell in row)]
    if not rows:
        raise DatasetValidationError("Your data is empty. Add a header row and at least one data row, then try again.")

    if len(rows) < 2:
        if is_manual:
            raise DatasetValidationError("Manual entry needs a header row and at least one data row, like: Label,Value then Sales,12000.")
        raise DatasetValidationError("This file only has a header row. Add at least one row of data and upload it again.")

    header = [str(cell).strip() for cell in rows[0]]
    if len(header) < 2 or any(not cell for cell in header):
        raise DatasetValidationError("Your header row is incomplete. Add clear names for at least two columns, such as Label and Value.")

    if all(is_numeric_like(cell) for cell in header):
        raise DatasetValidationError("This data looks like it is missing headers. Put column names in the first row, such as Label,Value.")

    expected_columns = len(rows[0])
    bad_rows = [
        row_number
        for row_number, row in enumerate(rows[1:], start=2)
        if len(row) != expected_columns
    ]

    if bad_rows:
        first_bad_rows = ", ".join(str(row_number) for row_number in bad_rows[:3])
        source_label = "manual entry" if is_manual else file_name
        raise DatasetValidationError(
            f"Rows in {source_label} do not all have {expected_columns} values. "
            f"Check row {first_bad_rows} and make sure every row uses the same number of commas as the header."
        )


def validate_dataset_frame(df: pd.DataFrame, source_label: str):
    if df is None or df.empty:
        raise DatasetValidationError("Your data looks empty. Please include headers and at least one row of values.")

    if len(df.columns) < 2:
        raise DatasetValidationError("Your dataset needs at least two columns: one label column and one value column.")

    if len(df.index) > MAX_DATASET_ROWS:
        raise DatasetValidationError(
            f"This dataset has {len(df.index):,} rows, which is larger than the {MAX_DATASET_ROWS:,}-row limit. "
            "Please upload a smaller file or summarize the data first."
        )

    if len(df.columns) > MAX_DATASET_COLUMNS:
        raise DatasetValidationError(
            f"This dataset has {len(df.columns):,} columns, which is larger than the {MAX_DATASET_COLUMNS}-column limit. "
            "Please keep only the columns you want to visualize and upload again."
        )

    columns = [str(col).strip() for col in df.columns.tolist()]
    unnamed_columns = [col for col in columns if not col or col.lower().startswith("unnamed")]
    if unnamed_columns:
        raise DatasetValidationError(
            "Some columns are missing headers. Add a clear name to every column in the first row, then upload again."
        )

    if all(is_numeric_like(col) for col in columns):
        raise DatasetValidationError(
            "This data appears to be missing a header row. Put column names in the first row, such as Label and Value."
        )


def validate_upload(file_bytes: bytes, file_name: str, is_manual: bool = False):
    if not file_bytes or not file_bytes.strip():
        raise DatasetValidationError("Your upload is empty. Add headers and at least one data row, then try again.")

    if len(file_bytes) > MAX_UPLOAD_BYTES:
        raise DatasetValidationError(
            f"This upload is larger than {MAX_UPLOAD_BYTES // (1024 * 1024)} MB. "
            "Please upload a smaller CSV or Excel file."
        )

    lower_name = file_name.lower()
    if not is_manual and not lower_name.endswith(SUPPORTED_UPLOAD_EXTENSIONS):
        raise DatasetValidationError("Unsupported file type. Please upload a CSV, XLSX, or XLS file.")

    if lower_name.endswith(".csv"):
        validate_csv_structure(file_bytes, file_name, is_manual=is_manual)


def get_dataset_warnings(df: pd.DataFrame, selected_columns=None):
    warnings = []
    selected_columns = selected_columns or []
    candidate_columns = selected_columns[1:] if len(selected_columns) > 1 else df.columns.tolist()

    for col in candidate_columns:
        if col not in df.columns:
            continue

        non_blank = df[col].dropna().astype(str).map(str.strip)
        non_blank = non_blank[non_blank != ""]
        if len(non_blank) < 2:
            continue

        converted = pd.to_numeric(non_blank.str.replace(",", "", regex=False), errors="coerce")
        numeric_count = int(converted.notna().sum())
        text_count = int(converted.isna().sum())

        if numeric_count and text_count:
            examples = non_blank[converted.isna()].head(3).tolist()
            sample_text = ", ".join(examples)
            warnings.append(
                f"Column '{col}' mixes numbers with text values like {sample_text}. "
                "If you use it as a value column, text entries will be treated as blanks/0."
            )

    return warnings[:3]


def create_pending_upload(file_name: str, saved_file_name: str, source_type: str, file_bytes: bytes, mime_type: str) -> int:
    conn = get_db_connection()
    cursor = conn.execute("""
        INSERT INTO pending_uploads (
            file_name,
            saved_file_name,
            source_type,
            mime_type,
            file_blob,
            created_at
        )
        VALUES (?, ?, ?, ?, ?, ?)
    """, (
        file_name,
        saved_file_name,
        source_type,
        mime_type,
        sqlite3.Binary(file_bytes),
        now_display()
    ))
    pending_upload_id = cursor.lastrowid
    conn.commit()
    conn.close()
    return pending_upload_id


def get_pending_upload(pending_upload_id: int):
    conn = get_db_connection()
    pending_upload = conn.execute("""
        SELECT *
        FROM pending_uploads
        WHERE id = ?
    """, (pending_upload_id,)).fetchone()
    conn.close()
    return pending_upload


def delete_pending_upload(pending_upload_id: int):
    conn = get_db_connection()
    conn.execute("DELETE FROM pending_uploads WHERE id = ?", (pending_upload_id,))
    conn.commit()
    conn.close()


def is_safe_next_url(next_url) -> bool:
    if not next_url:
        return False
    return next_url.startswith("/") and not next_url.startswith("//")


def get_redirect_target(default_endpoint: str = "index") -> str:
    next_url = request.args.get("next") or request.form.get("next")
    if is_safe_next_url(next_url):
        return next_url
    return url_for(default_endpoint)


def log_in_user(user_id: int):
    pending_project = session.get("pending_project")

    session.clear()
    session["user_id"] = user_id

    if pending_project:
        session["pending_project"] = pending_project

    session.permanent = True
    session.modified = True


def hash_password(password: str) -> str:
    return generate_password_hash(password, method=PASSWORD_HASH_METHOD)


def verify_password(stored_hash: str, password: str) -> bool:
    try:
        return check_password_hash(stored_hash, password)
    except Exception:
        return False


def password_needs_upgrade(stored_hash: str) -> bool:
    return not str(stored_hash or "").startswith(f"{PASSWORD_HASH_METHOD}:")


def validate_password_strength(password: str):
    password = password or ""
    password_requirements_message = "Password must be at least 10 characters, with uppercase, lowercase, number, and symbol."

    if len(password) < MIN_PASSWORD_LENGTH:
        return password_requirements_message

    checks = {
        "uppercase": any(char.isupper() for char in password),
        "lowercase": any(char.islower() for char in password),
        "digit": any(char.isdigit() for char in password),
        "symbol": any(not char.isalnum() for char in password)
    }

    if not all(checks.values()):
        return password_requirements_message

    return None


def utc_now() -> datetime:
    return datetime.utcnow()


def reset_token_hash(token: str) -> str:
    return hashlib.sha256(token.encode("utf-8")).hexdigest()


def create_password_reset_token(user_id: int) -> str:
    token = secrets.token_urlsafe(PASSWORD_RESET_TOKEN_BYTES)
    token_hash = reset_token_hash(token)
    created_at = utc_now()
    expires_at = created_at + timedelta(minutes=PASSWORD_RESET_TOKEN_MINUTES)

    conn = get_db_connection()
    conn.execute("""
        UPDATE password_reset_tokens
        SET used_at = ?
        WHERE user_id = ? AND used_at IS NULL
    """, (created_at.isoformat(timespec="seconds"), user_id))
    conn.execute("""
        INSERT INTO password_reset_tokens (user_id, token_hash, expires_at, created_at)
        VALUES (?, ?, ?, ?)
    """, (
        user_id,
        token_hash,
        expires_at.isoformat(timespec="seconds"),
        created_at.isoformat(timespec="seconds")
    ))
    conn.commit()
    conn.close()
    return token


def get_valid_password_reset(token: str):
    token = (token or "").strip()
    if not token:
        return None

    conn = get_db_connection()
    reset_request = conn.execute("""
        SELECT password_reset_tokens.*, users.email
        FROM password_reset_tokens
        JOIN users ON users.id = password_reset_tokens.user_id
        WHERE password_reset_tokens.token_hash = ?
    """, (reset_token_hash(token),)).fetchone()
    conn.close()

    if not reset_request or reset_request["used_at"]:
        return None

    try:
        expires_at = datetime.fromisoformat(reset_request["expires_at"])
    except ValueError:
        return None

    if expires_at <= utc_now():
        return None

    return reset_request


def mark_password_reset_used(reset_id: int):
    conn = get_db_connection()
    conn.execute("""
        UPDATE password_reset_tokens
        SET used_at = ?
        WHERE id = ?
    """, (utc_now().isoformat(timespec="seconds"), reset_id))
    conn.commit()
    conn.close()


def send_password_reset_email(email: str, reset_url: str):
    smtp_host = os.environ.get("STORYDATA_SMTP_HOST")
    smtp_port = int(os.environ.get("STORYDATA_SMTP_PORT") or "587")
    smtp_user = os.environ.get("STORYDATA_SMTP_USER")
    smtp_password = os.environ.get("STORYDATA_SMTP_PASSWORD")
    mail_from = os.environ.get("STORYDATA_MAIL_FROM") or smtp_user

    subject = "Reset your StoryData password"
    body = (
        "We received a request to reset your StoryData password.\n\n"
        f"Use this secure link within {PASSWORD_RESET_TOKEN_MINUTES} minutes:\n{reset_url}\n\n"
        "If you did not request this, you can ignore this message."
    )

    if not smtp_host or not mail_from:
        app.logger.info("Password reset link for %s: %s", email, reset_url)
        print(f"Password reset link for {email}: {reset_url}")
        return False

    message = EmailMessage()
    message["Subject"] = subject
    message["From"] = mail_from
    message["To"] = email
    message.set_content(body)

    with smtplib.SMTP(smtp_host, smtp_port) as smtp:
        smtp.starttls()
        if smtp_user and smtp_password:
            smtp.login(smtp_user, smtp_password)
        smtp.send_message(message)

    return True


def get_current_user():
    user_id = session.get("user_id")
    if not user_id:
        return None

    conn = get_db_connection()
    user = conn.execute("""
        SELECT id, name, email, created_at, theme_preference
        FROM users
        WHERE id = ?
    """, (user_id,)).fetchone()
    conn.close()
    return user


def get_current_theme():
    return "light"


def get_project_selected_columns(project, fallback_columns=None):
    raw_value = project["selected_columns"] if "selected_columns" in project.keys() else None

    try:
        selected_columns = json.loads(raw_value) if raw_value else []
    except Exception:
        selected_columns = []

    if isinstance(selected_columns, list) and len(selected_columns) >= 2:
        return [str(col).strip() for col in selected_columns if str(col).strip()]

    fallback_columns = fallback_columns or []
    cleaned_fallback = [str(col).strip() for col in fallback_columns if str(col).strip()]
    return cleaned_fallback[:2]


def build_saved_config(project, default_x: str, default_y: str, project_name: str = ""):
    project_name = (project_name or "").strip()
    fallback_file_name = project_name or "storydata-report"
    fallback_chart_title = project_name or f"{default_y} by {default_x}".strip()

    return {
        "chart_type": project["chart_type"] or "bar",
        "x_axis": default_x,
        "y_axis": default_y,
        "chart_color": project["chart_color"] or "#6366f1",
        "font_family": project["font_family"] or "'Inter'",
        "corner_radius": project["corner_radius"] if project["corner_radius"] is not None else 12,
        "transparency": project["transparency"] if project["transparency"] is not None else 0.4,
        "export_file_name": (project["export_file_name"] or fallback_file_name),
        "chart_title": (project["chart_title"] or fallback_chart_title),
        "export_x_title": (project["export_x_title"] or default_x),
        "export_y_title": (project["export_y_title"] or default_y)
    }


def login_required(view_func):
    @wraps(view_func)
    def wrapped_view(*args, **kwargs):
        if not get_current_user():
            return redirect(url_for("login", next=request.path))
        return view_func(*args, **kwargs)
    return wrapped_view


@app.context_processor
def inject_template_context():
    return {
        "current_user": get_current_user(),
        "current_theme": get_current_theme()
    }


def analyze_and_clean_dataframe(df, selected_columns=None):
    validate_dataset_frame(df, "dataset")
    original_columns = [str(col).strip() for col in df.columns.tolist()]
    original_column_count = len(original_columns)
    user_selected_columns = bool(selected_columns)

    df = df.replace(r'^\s*$', pd.NA, regex=True)
    df = df.dropna(how="all")

    available_columns = []
    ignored_columns = []

    for col in df.columns:
        col_name = str(col).strip()
        if col_name.lower().startswith("unnamed"):
            ignored_columns.append(col_name)
        else:
            available_columns.append(col_name)

    df.columns = [str(col).strip() for col in df.columns]
    df = df[[col for col in df.columns if col in available_columns]]

    empty_cols = [col for col in df.columns if df[col].isna().all()]
    if empty_cols:
        ignored_columns.extend(empty_cols)
        df = df.drop(columns=empty_cols)

    available_columns = [str(col).strip() for col in df.columns.tolist()]

    if len(available_columns) < 2:
        return None, {
            "error": "We couldn’t read this data as a chart. Please include at least two meaningful columns."
        }

    if df.shape[0] < 1:
        return None, {
            "error": "Your data looks empty. Please add at least one row of values and try again."
        }

    if selected_columns:
        selected_columns = [str(c).strip() for c in selected_columns if str(c).strip() in available_columns]
    else:
        label_col = None
        numeric_col = None

        for col in available_columns:
            non_null = df[col].dropna()
            if len(non_null) == 0:
                continue

            converted = pd.to_numeric(non_null, errors="coerce")
            numeric_ratio = converted.notna().mean()

            if numeric_ratio < 0.5:
                label_col = col
                break

        if label_col is None:
            label_col = available_columns[0]

        for col in available_columns:
            if col == label_col:
                continue
            converted = pd.to_numeric(df[col], errors="coerce")
            if converted.notna().sum() > 0:
                numeric_col = col
                break

        if numeric_col is None:
            return None, {
                "error": "We couldn’t find any numeric values to visualize. Please include at least one number column."
            }

        selected_columns = [label_col, numeric_col]

    if len(selected_columns) < 2:
        return None, {
            "error": "Please choose at least two columns for visualization."
        }

    cleaned_df = pd.DataFrame()

    x_col = selected_columns[0]
    cleaned_df[x_col] = df[x_col].fillna("Item").astype(str)

    numeric_columns = []
    nonnumeric_selected_columns = []
    blanks_replaced_with_zero = 0

    for col in selected_columns[1:]:
        converted = pd.to_numeric(df[col], errors="coerce")
        if converted.notna().sum() > 0:
            blanks_replaced_with_zero += int(converted.isna().sum())
            cleaned_df[col] = converted.fillna(0)
            numeric_columns.append(col)
        else:
            nonnumeric_selected_columns.append(col)

    if not numeric_columns:
        if user_selected_columns and nonnumeric_selected_columns:
            joined_columns = ", ".join(f"'{col}'" for col in nonnumeric_selected_columns)
            return None, {
                "error": f"The selected value column {joined_columns} does not contain numbers. Choose a numeric column or replace text values with numbers."
            }

        return None, {
            "error": "At least one selected column after the first one must contain numeric values."
        }

    if len(cleaned_df) > 20:
        cleaned_df = cleaned_df.groupby(x_col, as_index=False).mean(numeric_only=True)
        cleaned_df = cleaned_df.head(15)

    preview_rows = cleaned_df.head(8).astype(str).to_dict(orient="records")

    meta = {
        "error": None,
        "project_title_small": x_col,
        "original_columns": original_columns,
        "original_column_count": original_column_count,
        "available_columns": available_columns,
        "selected_columns": selected_columns,
        "ignored_columns": [col for col in available_columns if col not in selected_columns],
        "blanks_replaced_with_zero": blanks_replaced_with_zero,
        "row_count": len(cleaned_df),
        "column_count": len(cleaned_df.columns),
        "preview_rows": preview_rows,
        "default_x": cleaned_df.columns.tolist()[0],
        "default_y": cleaned_df.columns.tolist()[1] if len(cleaned_df.columns.tolist()) > 1 else "",
        "data_json": json.dumps(cleaned_df.to_dict(orient="list")),
        "columns": cleaned_df.columns.tolist(),
        "validation_warnings": get_dataset_warnings(df, selected_columns)
    }

    return cleaned_df, meta


ensure_projects_schema()


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        email = (request.form.get("email") or "").strip().lower()
        password = request.form.get("password") or ""
        next_url = get_redirect_target("index")

        conn = get_db_connection()
        user = conn.execute("""
            SELECT *
            FROM users
            WHERE LOWER(email) = ?
        """, (email,)).fetchone()
        conn.close()

        if not user or not verify_password(user["password_hash"], password):
            return render_template(
                "login.html",
                error_message="We couldn't sign you in with that email and password.",
                form_mode="login",
                next_url=next_url,
                prompt_reason=request.args.get("reason") or request.form.get("reason") or "",
                signup_form={}
            )

        if password_needs_upgrade(user["password_hash"]):
            conn = get_db_connection()
            conn.execute("""
                UPDATE users
                SET password_hash = ?
                WHERE id = ?
            """, (
                hash_password(password),
                user["id"]
            ))
            conn.commit()
            conn.close()

        log_in_user(user["id"])
        return redirect(next_url)

    return render_template(
        "login.html",
        form_mode=(request.args.get("mode") or "login").strip().lower(),
        next_url=get_redirect_target("index"),
        prompt_reason=(request.args.get("reason") or "").strip().lower(),
        signup_form={}
    )


@app.route("/signup", methods=["POST"])
def signup():
    name = (request.form.get("name") or "").strip()
    email = (request.form.get("email") or "").strip().lower()
    password = request.form.get("password") or ""
    confirm_password = request.form.get("confirm_password") or ""
    accepted_terms = request.form.get("accept_terms") == "on"
    next_url = get_redirect_target("index")
    prompt_reason = request.form.get("reason") or ""
    signup_form = {
        "name": name,
        "email": email,
        "accepted_terms": accepted_terms
    }

    if not name or not email or not password:
        return render_template(
            "login.html",
            error_message="Please complete every required field to create your account.",
            form_mode="signup",
            next_url=next_url,
            prompt_reason=prompt_reason,
            signup_form=signup_form
        )

    if password != confirm_password:
        return render_template(
            "login.html",
            error_message="Your password confirmation didn't match. Please try again.",
            form_mode="signup",
            next_url=next_url,
            prompt_reason=prompt_reason,
            signup_form=signup_form
        )

    password_error = validate_password_strength(password)
    if password_error:
        return render_template(
            "login.html",
            error_message=password_error,
            form_mode="signup",
            next_url=next_url,
            prompt_reason=prompt_reason,
            signup_form=signup_form
        )

    if not accepted_terms:
        return render_template(
            "login.html",
            error_message="Please complete every required field to create your account.",
            form_mode="signup",
            next_url=next_url,
            prompt_reason=prompt_reason,
            signup_form=signup_form
        )

    conn = get_db_connection()
    existing_user = conn.execute("""
        SELECT id
        FROM users
        WHERE LOWER(email) = ?
    """, (email,)).fetchone()

    if existing_user:
        conn.close()
        return render_template(
            "login.html",
            error_message="That email is already in use. Try logging in instead.",
            form_mode="signup",
            next_url=next_url,
            prompt_reason=prompt_reason,
            signup_form=signup_form
        )

    cursor = conn.execute("""
        INSERT INTO users (name, email, password_hash, created_at)
        VALUES (?, ?, ?, ?)
    """, (
        name,
        email,
        hash_password(password),
        now_display()
    ))
    user_id = cursor.lastrowid
    conn.commit()
    conn.close()

    log_in_user(user_id)
    return redirect(next_url)


@app.route("/forgot-password", methods=["GET", "POST"])
def forgot_password():
    if request.method == "POST":
        email = (request.form.get("email") or "").strip().lower()

        if not email:
            return render_template(
                "forgot_password.html",
                error_message="Please enter your account email."
            )

        conn = get_db_connection()
        user = conn.execute("""
            SELECT id, email
            FROM users
            WHERE LOWER(email) = ?
        """, (email,)).fetchone()
        conn.close()

        reset_url = None
        email_sent = False
        if user:
            token = create_password_reset_token(user["id"])
            reset_url = url_for("reset_password", token=token, _external=True)
            try:
                email_sent = send_password_reset_email(user["email"], reset_url)
            except Exception:
                app.logger.exception("Unable to send password reset email.")

        return render_template(
            "forgot_password.html",
            success_message=(
                "If that email is connected to an account, a password reset link has been sent. "
                f"The link expires in {PASSWORD_RESET_TOKEN_MINUTES} minutes."
            ),
            dev_reset_url=reset_url if reset_url and not email_sent and app.debug else None
        )

    return render_template("forgot_password.html")


@app.route("/reset-password/<token>", methods=["GET", "POST"])
def reset_password(token):
    reset_request = get_valid_password_reset(token)
    if not reset_request:
        return render_template(
            "forgot_password.html",
            reset_mode=True,
            invalid_token=True,
            error_message="This password reset link is invalid or has expired. Please request a new one."
        )

    if request.method == "POST":
        password = request.form.get("password") or ""
        confirm_password = request.form.get("confirm_password") or ""

        if not password:
            return render_template(
                "forgot_password.html",
                reset_mode=True,
                token=token,
                error_message="Please enter a new password."
            )

        if password != confirm_password:
            return render_template(
                "forgot_password.html",
                reset_mode=True,
                token=token,
                error_message="Your password confirmation didn't match. Please try again."
            )

        password_error = validate_password_strength(password)
        if password_error:
            return render_template(
                "forgot_password.html",
                reset_mode=True,
                token=token,
                error_message=password_error
            )

        conn = get_db_connection()
        conn.execute("""
            UPDATE users
            SET password_hash = ?
            WHERE id = ?
        """, (
            hash_password(password),
            reset_request["user_id"]
        ))
        conn.commit()
        conn.close()
        mark_password_reset_used(reset_request["id"])

        return render_template(
            "login.html",
            success_message="Your password has been updated. You can sign in now.",
            form_mode="login",
            next_url=url_for("index"),
            prompt_reason="",
            signup_form={}
        )

    return render_template("forgot_password.html", reset_mode=True, token=token)


@app.route("/account/settings")
@login_required
def account_settings():
    return render_template("settings.html")


@app.route("/account/settings/profile", methods=["POST"])
@login_required
def update_account_profile():
    current_user = get_current_user()
    name = (request.form.get("name") or "").strip()
    email = (request.form.get("email") or "").strip().lower()

    if not name or not email:
        return render_template(
            "settings.html",
            settings_error="Name and email are required."
        )

    conn = get_db_connection()
    existing_user = conn.execute("""
        SELECT id
        FROM users
        WHERE LOWER(email) = ? AND id != ?
    """, (email, current_user["id"])).fetchone()

    if existing_user:
        conn.close()
        return render_template(
            "settings.html",
            settings_error="That email is already being used by another account."
        )

    conn.execute("""
        UPDATE users
        SET name = ?, email = ?
        WHERE id = ?
    """, (name, email, current_user["id"]))
    conn.commit()
    conn.close()

    return render_template(
        "settings.html",
        settings_success="Your profile details have been updated."
    )


@app.route("/account/settings/password", methods=["POST"])
@login_required
def update_account_password():
    current_user = get_current_user()
    current_password = request.form.get("current_password") or ""
    new_password = request.form.get("new_password") or ""
    confirm_password = request.form.get("confirm_password") or ""

    conn = get_db_connection()
    user = conn.execute("""
        SELECT password_hash
        FROM users
        WHERE id = ?
    """, (current_user["id"],)).fetchone()

    if not verify_password(user["password_hash"], current_password):
        conn.close()
        return render_template(
            "settings.html",
            password_error="Your current password is incorrect."
        )

    if not new_password:
        conn.close()
        return render_template(
            "settings.html",
            password_error="Please enter a new password."
        )

    if new_password != confirm_password:
        conn.close()
        return render_template(
            "settings.html",
            password_error="Your new password confirmation didn't match."
        )

    password_error = validate_password_strength(new_password)
    if password_error:
        conn.close()
        return render_template(
            "settings.html",
            password_error=password_error
        )

    conn.execute("""
        UPDATE users
        SET password_hash = ?
        WHERE id = ?
    """, (
        hash_password(new_password),
        current_user["id"]
    ))
    conn.commit()
    conn.close()

    return render_template(
        "settings.html",
        password_success="Your password has been changed."
    )


@app.route("/logout", methods=["POST"])
def logout():
    session.clear()
    session.modified = True
    return redirect(url_for("index"))


@app.route("/visualize", methods=["POST"])
def visualize():
    file = request.files.get("file")
    manual_data = request.form.get("manual_data")

    try:
        if file and file.filename != "":
            original_file_name = secure_filename(file.filename)
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            saved_file_name = f"{timestamp}_{original_file_name}"
            file_bytes = file.read()
            validate_upload(file_bytes, original_file_name)

            if original_file_name.lower().endswith(".csv"):
                source_type = "CSV"
            else:
                source_type = "Excel"

            df = load_dataframe_from_bytes(file_bytes, original_file_name)
            validate_dataset_frame(df, original_file_name)

            project_name = original_file_name
            mime_type = infer_mime_type(original_file_name)

        elif manual_data and manual_data.strip() != "":
            manual_text = manual_data.strip()
            file_bytes = manual_text.encode("utf-8")
            validate_upload(file_bytes, "manual_entry.csv", is_manual=True)
            df = load_dataframe_from_bytes(file_bytes, "manual_entry.csv")
            validate_dataset_frame(df, "manual entry")

            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            saved_file_name = f"manual_entry_{timestamp}.csv"

            headers = [str(col).strip() for col in df.columns.tolist() if str(col).strip()]
            if len(headers) >= 2:
                project_name = f"{headers[0]} - {headers[1]}"
            elif len(headers) == 1:
                project_name = headers[0]
            else:
                project_name = "Manual Entry"

            original_file_name = "manual_entry.csv"
            source_type = "Manual"
            mime_type = "text/csv"

        else:
            return redirect(url_for("index"))

        cleaned_df, meta = analyze_and_clean_dataframe(df)

        if meta["error"]:
            return render_template("error.html", message=meta["error"])

        pending_upload_id = create_pending_upload(
            file_name=original_file_name,
            saved_file_name=saved_file_name,
            source_type=source_type,
            file_bytes=file_bytes,
            mime_type=mime_type
        )

        session["pending_project"] = {
            "project_name": project_name,
            "file_name": original_file_name,
            "saved_file_name": saved_file_name,
            "source_type": source_type,
            "pending_upload_id": pending_upload_id,
            "selected_columns": meta["selected_columns"]
        }
        session.modified = True

        return render_template(
            "preview.html",
            meta=meta,
            project_name=project_name,
            source_type=source_type
        )

    except DatasetValidationError as e:
        return render_template("error.html", message=str(e))

    except Exception as e:
        raw_error = str(e)

        if "Excel file format cannot be determined" in raw_error:
            friendly_message = "We couldn’t read this file. Please upload an .xlsx or CSV file and try again."
        elif "No columns to parse from file" in raw_error:
            friendly_message = "Your file appears to be empty. Please upload a file with headers and data."
        else:
            friendly_message = "We couldn’t process this data. Please check the format and try again."

        return render_template("error.html", message=friendly_message)


@app.route("/preview/update-columns", methods=["POST"])
def update_preview_columns():
    pending = session.get("pending_project")
    if not pending:
        return jsonify({"success": False, "message": "No pending project found."}), 400

    data = request.get_json(silent=True) or {}
    selected_columns = data.get("selected_columns", [])

    if not isinstance(selected_columns, list):
        return jsonify({"success": False, "message": "Invalid selected columns."}), 400

    pending_upload_id = pending.get("pending_upload_id")
    pending_upload = get_pending_upload(pending_upload_id) if pending_upload_id else None
    if not pending_upload:
        return jsonify({"success": False, "message": "Pending dataset file no longer exists."}), 400

    try:
        df = load_dataframe_from_bytes(pending_upload["file_blob"], pending_upload["file_name"])
        cleaned_df, meta = analyze_and_clean_dataframe(df, selected_columns=selected_columns)

        if meta["error"]:
            return jsonify({"success": False, "message": meta["error"]}), 400

        pending["selected_columns"] = meta["selected_columns"]
        session["pending_project"] = pending
        session.modified = True

        return jsonify({
            "success": True,
            "meta": {
                "original_column_count": meta["original_column_count"],
                "selected_columns": meta["selected_columns"],
                "ignored_columns": meta["ignored_columns"],
                "blanks_replaced_with_zero": meta["blanks_replaced_with_zero"],
                "validation_warnings": meta["validation_warnings"]
            }
        })

    except DatasetValidationError as e:
        return jsonify({"success": False, "message": str(e)}), 400

    except Exception:
        return jsonify({"success": False, "message": "Could not update selected columns."}), 500


@app.route("/preview/confirm", methods=["GET", "POST"])
def confirm_preview():
    pending = session.get("pending_project")
    current_user = get_current_user()

    if not pending:
        return redirect(url_for("index"))

    if not current_user:
        return redirect(url_for("login", next=url_for("confirm_preview"), reason="save"))

    pending_upload_id = pending.get("pending_upload_id")
    pending_upload = get_pending_upload(pending_upload_id) if pending_upload_id else None

    if not pending_upload:
        session.pop("pending_project", None)
        session.modified = True
        return render_template("error.html", message="The pending dataset file no longer exists.")

    df = load_dataframe_from_bytes(pending_upload["file_blob"], pending_upload["file_name"])
    cleaned_df, meta = analyze_and_clean_dataframe(
        df,
        selected_columns=pending.get("selected_columns", [])
    )

    if meta["error"]:
        delete_pending_upload(pending_upload["id"])
        session.pop("pending_project", None)
        session.modified = True
        return render_template("error.html", message=meta["error"])

    conn = get_db_connection()
    existing_project_id = pending.get("existing_project_id")

    if existing_project_id:
        existing_project = conn.execute("""
            SELECT
                chart_type,
                chart_color,
                font_family,
                corner_radius,
                transparency,
                export_file_name,
                chart_title,
                export_x_title,
                export_y_title
            FROM projects
            WHERE id = ? AND user_id = ?
        """, (existing_project_id, current_user["id"])).fetchone()

        if not existing_project:
            conn.close()
            delete_pending_upload(pending_upload["id"])
            session.pop("pending_project", None)
            session.modified = True
            return render_template("error.html", message="We couldnâ€™t find that saved dataset.")

        conn.execute("""
            UPDATE projects
            SET
                selected_columns = ?,
                project_name = ?,
                file_name = ?,
                saved_file_name = ?,
                source_type = ?,
                file_blob = ?,
                mime_type = ?,
                row_count = ?,
                column_count = ?,
                last_opened_at = ?,
                x_axis = ?,
                y_axis = ?
            WHERE id = ? AND user_id = ?
        """, (
            json.dumps(meta["selected_columns"]),
            pending["project_name"],
            pending["file_name"],
            pending["saved_file_name"],
            pending["source_type"],
            sqlite3.Binary(pending_upload["file_blob"]),
            pending_upload["mime_type"] or infer_mime_type(pending["file_name"]),
            meta["row_count"],
            meta["column_count"],
            now_display(),
            meta["default_x"],
            meta["default_y"],
            existing_project_id,
            current_user["id"]
        ))
        project_id = existing_project_id
        saved_config = build_saved_config(
            existing_project,
            meta["default_x"],
            meta["default_y"],
            pending["project_name"]
        )
    else:
        cursor = conn.execute("""
            INSERT INTO projects (
                user_id,
                selected_columns,
                project_name,
                file_name,
                saved_file_name,
                uploaded_at,
                source_type,
                file_blob,
                mime_type,
                row_count,
                column_count,
                last_opened_at,
                chart_type,
                x_axis,
                y_axis,
                chart_color,
                font_family,
                corner_radius,
                transparency,
                export_file_name,
                chart_title,
                export_x_title,
                export_y_title
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            current_user["id"],
            json.dumps(meta["selected_columns"]),
            pending["project_name"],
            pending["file_name"],
            pending["saved_file_name"],
            now_display(),
            pending["source_type"],
            sqlite3.Binary(pending_upload["file_blob"]),
            pending_upload["mime_type"] or infer_mime_type(pending["file_name"]),
            meta["row_count"],
            meta["column_count"],
            now_display(),
            "bar",
            meta["default_x"],
            meta["default_y"],
            "#6366f1",
            "'Inter'",
            12,
            0.4,
            pending["project_name"] or "storydata-report",
            pending["project_name"] or f"{meta['default_y']} by {meta['default_x']}",
            meta["default_x"],
            meta["default_y"]
        ))
        project_id = cursor.lastrowid
        saved_config = {
            "chart_type": "bar",
            "x_axis": meta["default_x"],
            "y_axis": meta["default_y"],
            "chart_color": "#6366f1",
            "font_family": "'Inter'",
            "corner_radius": 12,
            "transparency": 0.4,
            "export_file_name": pending["project_name"] or "storydata-report",
            "chart_title": pending["project_name"] or f"{meta['default_y']} by {meta['default_x']}",
            "export_x_title": meta["default_x"],
            "export_y_title": meta["default_y"]
        }

    conn.commit()
    conn.close()

    delete_pending_upload(pending_upload["id"])
    session.pop("pending_project", None)
    session.modified = True

    return render_template(
        "result.html",
        data=meta["data_json"],
        columns=meta["columns"],
        project_id=project_id,
        saved_config=saved_config,
        project_name=pending["project_name"]
    )


@app.route("/preview/cancel", methods=["POST"])
def cancel_preview():
    pending = session.get("pending_project")

    if pending:
        pending_upload_id = pending.get("pending_upload_id")
        if pending_upload_id:
            delete_pending_upload(pending_upload_id)

    session.pop("pending_project", None)
    session.modified = True
    return redirect(url_for("index"))


@app.route("/projects")
@login_required
def projects():
    current_user = get_current_user()
    search_query = (request.args.get("q") or "").strip()
    sort_by = (request.args.get("sort") or "newest").strip().lower()
    source_type = (request.args.get("source_type") or "").strip()

    sort_options = {
        "newest": "id DESC",
        "oldest": "id ASC",
        "alphabetical": "LOWER(project_name) ASC, id DESC"
    }

    order_by = sort_options.get(sort_by, "id DESC")

    where_clauses = []
    params = []

    if search_query:
        where_clauses.append("LOWER(project_name) LIKE ?")
        params.append(f"%{search_query.lower()}%")

    if source_type:
        where_clauses.append("source_type = ?")
        params.append(source_type)

    where_sql = ""
    if where_clauses:
        where_sql = "WHERE " + " AND ".join(where_clauses)

    conn = get_db_connection()

    projects = conn.execute(f"""
        SELECT
            id,
            project_name,
            file_name,
            saved_file_name,
            uploaded_at,
            source_type
        FROM projects
        WHERE user_id = ?
        {"AND " + " AND ".join(where_clauses) if where_clauses else ""}
        ORDER BY {order_by}
    """, [current_user["id"], *params]).fetchall()

    source_type_rows = conn.execute("""
        SELECT DISTINCT source_type
        FROM projects
        WHERE user_id = ? AND source_type IS NOT NULL AND TRIM(source_type) != ''
        ORDER BY LOWER(source_type) ASC
    """, (current_user["id"],)).fetchall()

    conn.close()

    available_source_types = [row["source_type"] for row in source_type_rows]

    return render_template(
        "myprojects.html",
        projects=projects,
        search_query=search_query,
        sort_by=sort_by,
        source_type=source_type,
        available_source_types=available_source_types
    )


@app.route("/projects/open/<int:project_id>")
@login_required
def open_project(project_id):
    current_user = get_current_user()
    conn = get_db_connection()
    project = conn.execute("""
        SELECT *
        FROM projects
        WHERE id = ? AND user_id = ?
    """, (project_id, current_user["id"])).fetchone()

    if not project:
        conn.close()
        return render_template("error.html", message="We couldn’t find that saved dataset.")

    try:
        df = load_dataframe_for_project(project)
        cleaned_df, meta = analyze_and_clean_dataframe(df)

        if meta["error"]:
            conn.close()
            return render_template("error.html", message=meta["error"])

        x_axis = project["x_axis"] if project["x_axis"] in meta["columns"] else meta["default_x"]
        y_axis = project["y_axis"] if project["y_axis"] in meta["columns"] else meta["default_y"]

        conn.execute("""
            UPDATE projects
            SET
                last_opened_at = ?,
                row_count = ?,
                column_count = ?,
                x_axis = ?,
                y_axis = ?
            WHERE id = ? AND user_id = ?
        """, (
            now_display(),
            meta["row_count"],
            meta["column_count"],
            x_axis,
            y_axis,
            project_id,
            current_user["id"]
        ))
        conn.commit()
        conn.close()

        saved_config = build_saved_config(project, x_axis, y_axis, project["project_name"])

        return render_template(
            "result.html",
            data=meta["data_json"],
            columns=meta["columns"],
            project_id=project_id,
            saved_config=saved_config,
            project_name=project["project_name"]
        )

    except Exception:
        conn.close()
        return render_template(
            "error.html",
            message="We couldn’t reopen this saved dataset. Please try another project."
        )


@app.route("/projects/review/<int:project_id>")
@login_required
def review_project(project_id):
    current_user = get_current_user()
    conn = get_db_connection()
    project = conn.execute("""
        SELECT *
        FROM projects
        WHERE id = ? AND user_id = ?
    """, (project_id, current_user["id"])).fetchone()
    conn.close()

    if not project:
        return render_template("error.html", message="We couldnâ€™t find that saved dataset.")

    try:
        df = load_dataframe_for_project(project)
        fallback_columns = [project["x_axis"], project["y_axis"]]
        selected_columns = get_project_selected_columns(project, fallback_columns=fallback_columns)
        cleaned_df, meta = analyze_and_clean_dataframe(df, selected_columns=selected_columns)

        if meta["error"]:
            return render_template("error.html", message=meta["error"])

        file_bytes = bytes(project["file_blob"]) if project["file_blob"] else None
        if not file_bytes:
            legacy_file_path = os.path.join("uploads", project["saved_file_name"])
            if not os.path.exists(legacy_file_path):
                return render_template("error.html", message="This saved dataset file no longer exists.")
            with open(legacy_file_path, "rb") as legacy_file:
                file_bytes = legacy_file.read()

        pending_upload_id = create_pending_upload(
            file_name=project["file_name"],
            saved_file_name=project["saved_file_name"],
            source_type=project["source_type"] or "Unknown",
            file_bytes=file_bytes,
            mime_type=project["mime_type"] or infer_mime_type(project["file_name"])
        )

        session["pending_project"] = {
            "project_name": project["project_name"],
            "file_name": project["file_name"],
            "saved_file_name": project["saved_file_name"],
            "source_type": project["source_type"],
            "pending_upload_id": pending_upload_id,
            "selected_columns": meta["selected_columns"],
            "existing_project_id": project["id"]
        }
        session.modified = True

        return render_template(
            "preview.html",
            meta=meta,
            project_name=project["project_name"],
            source_type=project["source_type"]
        )

    except Exception:
        return render_template(
            "error.html",
            message="We couldnâ€™t reopen this saved dataset for review. Please try again."
        )


@app.route("/projects/rename/<int:project_id>", methods=["POST"])
@login_required
def rename_project(project_id):
    current_user = get_current_user()
    data = request.get_json(silent=True) or {}
    new_name = str(data.get("project_name", "")).strip()

    if not new_name:
        return jsonify({"success": False, "message": "Project name cannot be empty."}), 400

    conn = get_db_connection()
    cursor = conn.execute("""
        UPDATE projects
        SET project_name = ?
        WHERE id = ? AND user_id = ?
    """, (new_name, project_id, current_user["id"]))
    conn.commit()
    conn.close()

    if cursor.rowcount == 0:
        return jsonify({"success": False, "message": "Project not found."}), 404

    return jsonify({"success": True, "project_name": new_name})


@app.route("/projects/config/<int:project_id>", methods=["POST"])
@login_required
def update_project_config(project_id):
    current_user = get_current_user()
    data = request.get_json(silent=True) or {}

    chart_type = str(data.get("chart_type", "bar")).strip()
    x_axis = str(data.get("x_axis", "")).strip()
    y_axis = str(data.get("y_axis", "")).strip()
    chart_color = str(data.get("chart_color", "#6366f1")).strip()
    font_family = str(data.get("font_family", "'Inter'")).strip()
    corner_radius = data.get("corner_radius", 12)
    transparency = data.get("transparency", 0.4)
    export_file_name = str(data.get("export_file_name", "")).strip()
    chart_title = str(data.get("chart_title", "")).strip()
    export_x_title = str(data.get("export_x_title", "")).strip()
    export_y_title = str(data.get("export_y_title", "")).strip()

    allowed_types = {"bar", "line", "doughnut", "radar", "polarArea", "scatter"}
    if chart_type not in allowed_types:
        return jsonify({"success": False, "message": "Invalid chart type."}), 400

    try:
        corner_radius = int(corner_radius)
    except Exception:
        corner_radius = 12

    try:
        transparency = float(transparency)
    except Exception:
        transparency = 0.4

    conn = get_db_connection()
    cursor = conn.execute("""
        UPDATE projects
        SET
            chart_type = ?,
            x_axis = ?,
            y_axis = ?,
            chart_color = ?,
            font_family = ?,
            corner_radius = ?,
            transparency = ?,
            export_file_name = ?,
            chart_title = ?,
            export_x_title = ?,
            export_y_title = ?,
            last_opened_at = ?
        WHERE id = ? AND user_id = ?
    """, (
        chart_type,
        x_axis,
        y_axis,
        chart_color,
        font_family,
        corner_radius,
        transparency,
        export_file_name,
        chart_title,
        export_x_title,
        export_y_title,
        now_display(),
        project_id,
        current_user["id"]
    ))
    conn.commit()
    conn.close()

    if cursor.rowcount == 0:
        return jsonify({"success": False, "message": "Project not found."}), 404

    return jsonify({"success": True})


@app.route("/projects/delete/<int:project_id>", methods=["POST"])
@login_required
def delete_project(project_id):
    current_user = get_current_user()
    conn = get_db_connection()
    project = conn.execute("""
        SELECT saved_file_name, file_blob
        FROM projects
        WHERE id = ? AND user_id = ?
    """, (project_id, current_user["id"])).fetchone()

    if project:
        file_path = os.path.join("uploads", project["saved_file_name"])
        if (not project["file_blob"]) and os.path.exists(file_path):
            os.remove(file_path)

        conn.execute("DELETE FROM projects WHERE id = ? AND user_id = ?", (project_id, current_user["id"]))
        conn.commit()

    conn.close()
    return redirect(url_for("projects"))


@app.route("/uploads/<path:filename>")
@login_required
def uploaded_file(filename):
    current_user = get_current_user()
    conn = get_db_connection()
    project = conn.execute("""
        SELECT file_blob, file_name, saved_file_name, mime_type
        FROM projects
        WHERE saved_file_name = ? AND user_id = ?
        ORDER BY id DESC
        LIMIT 1
    """, (filename, current_user["id"])).fetchone()
    conn.close()

    if project and project["file_blob"]:
        download_name = project["file_name"] or project["saved_file_name"]
        mime_type = project["mime_type"] or infer_mime_type(download_name)
        return send_file(
            io.BytesIO(project["file_blob"]),
            as_attachment=True,
            download_name=download_name,
            mimetype=mime_type
        )

    legacy_file_path = os.path.join("uploads", filename)
    if project and os.path.exists(legacy_file_path):
        return send_file(
            legacy_file_path,
            as_attachment=True,
            download_name=filename,
            mimetype=infer_mime_type(filename)
        )

    return render_template("error.html", message="This saved dataset file no longer exists."), 404


@app.route("/resources")
def resources():
    return render_template("resources.html")


if __name__ == "__main__":
    ensure_projects_schema()
    app.run(debug=True)
