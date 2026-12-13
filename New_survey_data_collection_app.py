"""Price Promotion & Impulse Buying survey.

Respondent form:       https://your-app/
Researcher dashboard:  https://your-app/?page=admin
Create a password hash: python survey_data_collection_app.py hash-password
"""

import hashlib
import hmac
import json
import logging
import os
import re
import secrets
import sqlite3
import sys
import threading
import time
from contextlib import contextmanager
from datetime import datetime, timedelta, timezone
from getpass import getpass
from io import BytesIO

import numpy as np
import pandas as pd
import streamlit as st
from PIL import Image, ImageDraw
from reportlab.graphics.barcode import qrencoder
from scipy import stats

log = logging.getLogger("survey")

# ------------------------------------------------------------
# Questionnaire (items can be edited here)
# ------------------------------------------------------------
LIKERT = [
    "Strongly disagree",
    "Disagree",
    "Neither agree nor disagree",
    "Agree",
    "Strongly agree",
]
LIKERT_CODES = {answer: number for number, answer in enumerate(LIKERT, start=1)}

QUESTIONS = {
    "Price Promotion Exposure": [
        ("PP1", "I often notice price promotions when shopping."),
        ("PP2", "Discounts and special offers attract my attention."),
        ("PP3", "I regularly check whether a product is on promotion before buying it."),
        ("PP4", "Limited-time promotions make me more interested in a product."),
    ],
    "Perceived Value of Promotions": [
        ("PV1", "A discounted product gives me a feeling that I am saving money."),
        ("PV2", "I believe promotional prices offer good value for money."),
        ("PV3", "I am more likely to buy a product when the discount is attractive."),
        ("PV4", "Buy-one-get-one-free offers encourage me to purchase products."),
    ],
    "Impulse Buying Behaviour": [
        ("IB1", "I sometimes buy products without planning to do so."),
        ("IB2", "When I see an attractive promotion, I sometimes buy immediately."),
        ("IB3", "I sometimes purchase items even when they are not on my shopping list."),
        ("IB4", "I find it difficult to resist attractive promotional offers."),
        ("IB5", "After making an unplanned purchase, I sometimes wonder why I bought it."),
    ],
    "Shopping Decision": [
        ("SD1", "Promotional offers influence which brand or product I choose."),
        ("SD2", "I am more willing to try a new product when it is discounted."),
        ("SD3", "I sometimes spend more than planned because of promotions."),
    ],
}

# (database column, question, choices)
PROFILE_FIELDS = [
    ("age_group", "1. Age group", ["Under 18", "18–20", "21–23", "24–26", "27 or above"]),
    ("gender", "2. Gender", ["Male", "Female", "Prefer not to say", "Other"]),
    ("education_level", "3. Current education level", ["Undergraduate", "Master's", "Doctoral", "Other"]),
    ("institution_type", "4. Type of institution",
     ["Public college/university", "Private college/university", "Other"]),
    ("shopping_frequency", "5. How often do you shop?",
     ["Daily", "Several times a week", "Once a week", "A few times a month", "Rarely"]),
    ("monthly_shopping_budget", "6. Approximate monthly shopping budget",
     ["Below RMB 500", "RMB 500–999", "RMB 1,000–1,999", "RMB 2,000 or above", "Prefer not to say"]),
    ("online_shopping", "7. How often do you shop online?",
     ["Very often", "Often", "Sometimes", "Rarely", "Never"]),
    ("promotion_type", "8. Which promotion do you notice most?",
     ["Percentage discount", "Buy one get one free", "Coupons/vouchers",
      "Flash sale/limited-time offer", "Bundle offer", "Other"]),
]
PROFILE_COLUMNS = [column for column, _, _ in PROFILE_FIELDS]


def mean_column(section):
    return section.replace(" ", "_") + "_Mean"


MEAN_COLUMNS = [mean_column(section) for section in QUESTIONS]
CHINA_TZ = timezone(timedelta(hours=8))
DEVICE_COOKIE = "survey_device"
MAX_LOGIN_FAILURES = 5
LOCKOUT_SECONDS = 15 * 60
SESSION_SECONDS = 60 * 60


# ------------------------------------------------------------
# Settings (Streamlit secrets first, then environment variables)
# ------------------------------------------------------------
def setting(name, default=""):
    try:
        if name in st.secrets:  # raises if there is no secrets.toml at all
            return st.secrets[name]
    except FileNotFoundError:
        pass
    return os.getenv(name, default)


def access_codes():
    raw = setting("ACCESS_CODES", "")
    if isinstance(raw, str):
        raw = re.split(r"[\s,;]+", raw)
    return {str(code).strip().upper() for code in raw if str(code).strip()}


def one_per_browser():
    return str(setting("ONE_PER_BROWSER", "true")).strip().lower() not in ("false", "0", "no")


def digest(value):
    return hashlib.sha256(value.encode("utf-8")).hexdigest()


# ------------------------------------------------------------
# Database: PostgreSQL in the cloud, SQLite for local testing
# ------------------------------------------------------------
class DuplicateSubmission(Exception):
    pass


def database_url():
    url = str(setting("DATABASE_URL", "")).strip()
    if url and not url.startswith(("postgres://", "postgresql://")):
        # Never fall back to a local file when a cloud database was intended.
        raise ValueError("DATABASE_URL must start with postgresql://")
    return url


def using_postgres():
    return bool(database_url())


@contextmanager
def connect_db():
    """One short-lived connection: commit on success, always close."""
    if using_postgres():
        import psycopg

        # prepare_threshold=None keeps connection poolers (e.g. PgBouncer) happy.
        connection = psycopg.connect(database_url(), connect_timeout=15, prepare_threshold=None)
    else:
        connection = sqlite3.connect(str(setting("SURVEY_DB_PATH", "survey_responses.db")), timeout=30)
    try:
        yield connection
        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()


def sql(query):
    return query.replace("?", "%s") if using_postgres() else query


def integrity_errors():
    if using_postgres():
        import psycopg

        return (psycopg.IntegrityError,)
    return (sqlite3.IntegrityError,)


@st.cache_resource
def init_db():
    """Create the table, and upgrade a database made by the previous version."""
    id_type = "BIGSERIAL PRIMARY KEY" if using_postgres() else "INTEGER PRIMARY KEY AUTOINCREMENT"
    extra = ["submission_id", "device_hash", "code_hash"]
    columns = ", ".join(f"{c} TEXT NOT NULL" for c in PROFILE_COLUMNS)
    with connect_db() as conn:
        conn.execute(
            f"""CREATE TABLE IF NOT EXISTS responses (
                id {id_type}, submitted_at TEXT NOT NULL, consent TEXT NOT NULL,
                {columns}, answers_json TEXT NOT NULL)"""
        )
        if using_postgres():
            for name in extra:
                conn.execute(f"ALTER TABLE responses ADD COLUMN IF NOT EXISTS {name} TEXT")
        else:
            existing = {row[1] for row in conn.execute("PRAGMA table_info(responses)")}
            for name in extra:
                if name not in existing:
                    conn.execute(f"ALTER TABLE responses ADD COLUMN {name} TEXT")
        for name in extra:  # NULLs do not collide, so old rows are unaffected
            conn.execute(f"CREATE UNIQUE INDEX IF NOT EXISTS ux_{name} ON responses ({name})")
    return True


def exists(column, value):
    assert column in ("submission_id", "device_hash", "code_hash")
    with connect_db() as conn:
        return conn.execute(sql(f"SELECT 1 FROM responses WHERE {column} = ?"), (value,)).fetchone() is not None


def save_response(profile, answers, submission_id, device_hash=None, code_hash=None):
    names = ["submitted_at", "consent", *PROFILE_COLUMNS, "answers_json",
             "submission_id", "device_hash", "code_hash"]
    values = [
        datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "Yes",
        *(profile[c] for c in PROFILE_COLUMNS),
        json.dumps(answers, ensure_ascii=False),
        submission_id,
        device_hash,
        code_hash,
    ]
    marks = ", ".join("?" for _ in names)
    try:
        with connect_db() as conn:
            conn.execute(sql(f"INSERT INTO responses ({', '.join(names)}) VALUES ({marks})"), values)
    except integrity_errors() as error:
        if exists("submission_id", submission_id):
            return  # the same form was sent twice; it is already saved
        if (device_hash and exists("device_hash", device_hash)) or (
            code_hash and exists("code_hash", code_hash)
        ):
            raise DuplicateSubmission from error
        raise


def load_responses():
    names = ["id", "submitted_at", "consent", *PROFILE_COLUMNS, "answers_json"]
    with connect_db() as conn:
        rows = conn.execute(f"SELECT {', '.join(names)} FROM responses ORDER BY id DESC").fetchall()
    frame = pd.DataFrame(rows, columns=names)
    if frame.empty:
        return frame.drop(columns=["answers_json"])

    codes = [code for items in QUESTIONS.values() for code, _ in items]
    answers = pd.DataFrame(
        [json.loads(text) for text in frame["answers_json"]], index=frame.index
    ).reindex(columns=codes)
    answers = answers.apply(lambda column: column.map(LIKERT_CODES)).astype("float")
    frame = pd.concat([frame.drop(columns=["answers_json"]), answers], axis=1)

    for section, items in QUESTIONS.items():
        frame[mean_column(section)] = frame[[code for code, _ in items]].mean(axis=1)

    china = pd.to_datetime(frame["submitted_at"], utc=True).dt.tz_convert(CHINA_TZ)
    frame.insert(2, "submitted_at_china", china.dt.strftime("%Y-%m-%d %H:%M:%S"))
    return frame


# ------------------------------------------------------------
# Statistics
# ------------------------------------------------------------
def cronbach_alpha(items):
    items = items.dropna()
    k = items.shape[1]
    if k < 2 or len(items) < 2:
        return np.nan
    total_variance = items.sum(axis=1).var(ddof=1)
    if total_variance == 0:
        return np.nan
    return k / (k - 1) * (1 - items.var(ddof=1).sum() / total_variance)


def reliability_tables(data):
    scales, item_rows = [], []
    for section, items in QUESTIONS.items():
        codes = [code for code, _ in items]
        block = data[codes].dropna()
        scales.append({"Scale": section, "Items": len(codes), "n": len(block),
                       "Cronbach's alpha": cronbach_alpha(block)})
        for code in codes:
            rest = block.drop(columns=code)
            total = rest.sum(axis=1)
            varies = len(block) > 1 and block[code].std() > 0 and total.std() > 0
            item_rows.append({
                "Scale": section, "Item": code,
                "Mean": block[code].mean(), "SD": block[code].std(),
                "Corrected item-total r": block[code].corr(total) if varies else np.nan,
                "Alpha if item deleted": cronbach_alpha(rest),
            })
    return pd.DataFrame(scales), pd.DataFrame(item_rows)


def correlation_table(data, method="pearson"):
    test = stats.pearsonr if method == "pearson" else stats.spearmanr
    rows = []
    for i, first in enumerate(MEAN_COLUMNS):
        for second in MEAN_COLUMNS[i + 1:]:
            pair = data[[first, second]].dropna()
            r = p = np.nan
            if len(pair) >= 3 and (pair.nunique() > 1).all():
                result = test(pair[first], pair[second])
                r, p = float(result[0]), float(result[1])
            rows.append({"Variable 1": first, "Variable 2": second, "n": len(pair), "r": r, "p": p})
    return pd.DataFrame(rows)


def linear_regression(data, outcome, predictors):
    """Ordinary least squares. Returns (coefficients, fit) or raises ValueError."""
    block = data[[outcome, *predictors]].dropna()
    n, k = len(block), len(predictors)
    if n < k + 2:
        raise ValueError(f"Regression needs at least {k + 2} complete responses; there are {n}.")
    y = block[outcome].to_numpy(float)
    x = block[predictors].to_numpy(float)
    design = np.column_stack([np.ones(n), x])
    total_ss = ((y - y.mean()) ** 2).sum()
    if np.isclose(total_ss, 0):
        raise ValueError("Every response has the same outcome score, so there is nothing to explain.")
    if np.linalg.matrix_rank(design) < k + 1:
        raise ValueError("A predictor is constant or duplicates another predictor.")

    b, *_ = np.linalg.lstsq(design, y, rcond=None)
    residual_ss = ((y - design @ b) ** 2).sum()
    df_residual = n - k - 1
    error_variance = residual_ss / df_residual
    se = np.sqrt(np.diag(error_variance * np.linalg.inv(design.T @ design)))
    with np.errstate(divide="ignore", invalid="ignore"):
        t = b / se
        r_squared = 1 - residual_ss / total_ss
        f = (r_squared / k) / ((1 - r_squared) / df_residual)
        vif = np.diag(np.linalg.inv(np.atleast_2d(np.corrcoef(x, rowvar=False))))
    coefficients = pd.DataFrame({
        "Term": ["(Intercept)", *predictors],
        "B": b, "SE": se,
        "Beta": [np.nan, *(b[1:] * x.std(axis=0, ddof=1) / y.std(ddof=1))],
        "t": t,
        "p": 2 * stats.t.sf(np.abs(t), df_residual),
        "VIF": [np.nan, *vif],
    })
    fit = {
        "n": n, "R²": r_squared,
        "Adjusted R²": 1 - (1 - r_squared) * (n - 1) / df_residual,
        "F": f, "df1": k, "df2": df_residual,
        "p (model)": stats.f.sf(f, k, df_residual),
    }
    return coefficients, fit


# ------------------------------------------------------------
# QR code
# ------------------------------------------------------------
def qr_png(url, box=14, border=4):
    code = qrencoder.QRCode(None, qrencoder.QRErrorCorrectLevel.M)
    code.addData(qrencoder.QR8bitByte(url))
    code.make()
    count = code.getModuleCount()
    size = (count + 2 * border) * box
    image = Image.new("1", (size, size), 1)
    draw = ImageDraw.Draw(image)
    for row in range(count):
        for column in range(count):
            if code.isDark(row, column):
                x, y = (column + border) * box, (row + border) * box
                draw.rectangle([x, y, x + box - 1, y + box - 1], fill=0)
    output = BytesIO()
    image.save(output, format="PNG")
    return output.getvalue()


# ------------------------------------------------------------
# Researcher login
# ------------------------------------------------------------
def hash_password(password, salt=None, rounds=600_000):
    salt = salt or secrets.token_hex(16)
    key = hashlib.pbkdf2_hmac("sha256", password.encode(), salt.encode(), rounds).hex()
    return f"pbkdf2_sha256${rounds}${salt}${key}"


def verify_password(password, stored):
    if stored.startswith("pbkdf2_sha256$"):
        try:
            _, rounds, salt, _ = stored.split("$")
            return hmac.compare_digest(hash_password(password, salt, int(rounds)), stored)
        except ValueError:
            return False
    return hmac.compare_digest(password.encode(), stored.encode())


def admin_accounts():
    users = setting("ADMIN_USERS", None)  # secrets table: username = "password hash"
    if users and not isinstance(users, str):
        return {str(name): str(value) for name, value in users.items()}
    password = str(setting("ADMIN_PASSWORD_HASH", "") or setting("ADMIN_PASSWORD", ""))
    return {str(setting("ADMIN_USERNAME", "admin")): password} if password else {}


@st.cache_resource
def login_failures():
    return {"lock": threading.Lock(), "times": {}}  # shared by all browser sessions


def attempt_login(username, password):
    """Returns (success, message)."""
    accounts = admin_accounts()
    key = username if username in accounts else "?"
    tracker = login_failures()
    with tracker["lock"]:
        now = time.time()
        recent = [t for t in tracker["times"].get(key, []) if now - t < LOCKOUT_SECONDS]
        tracker["times"][key] = recent
        if len(recent) >= MAX_LOGIN_FAILURES:
            return False, "Too many failed attempts. Try again in 15 minutes."
        recent.append(now)  # count first, so parallel attempts cannot slip through
    if key != "?" and verify_password(password, accounts[key]):
        with tracker["lock"]:
            tracker["times"][key] = []
        return True, ""
    return False, "Incorrect username or password."


def require_login():
    if not admin_accounts():
        st.warning("Dashboard access is not configured. Add ADMIN_PASSWORD_HASH to the app secrets.")
        return False
    user = st.session_state.get("admin_user")
    if user and time.time() - st.session_state.get("admin_seen", 0) < SESSION_SECONDS:
        st.session_state["admin_seen"] = time.time()
        return True
    st.session_state.pop("admin_user", None)
    with st.form("login"):
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        if st.form_submit_button("Sign in", type="primary"):
            ok, message = attempt_login(username.strip(), password)
            if ok:
                st.session_state["admin_user"] = username.strip()
                st.session_state["admin_seen"] = time.time()
                st.rerun()
            st.error(message)
    return False


# ------------------------------------------------------------
# Respondent page
# ------------------------------------------------------------
def device_id():
    """Random marker kept in a browser cookie. It identifies a browser, not a person."""
    value = st.context.cookies.get(DEVICE_COOKIE, "")
    if not re.fullmatch(r"[0-9a-f]{32}", value):
        value = st.session_state.setdefault("device_id", secrets.token_hex(16))
    st.html(
        f"<script>document.cookie='{DEVICE_COOKIE}={value}; max-age=31536000; path=/; SameSite=Lax';</script>",
        unsafe_allow_javascript=True,
    )
    return value


def show_survey():
    st.title("Questionnaire: Price Promotion and Impulse Buying")
    st.write(
        "**Research topic:** The Impact of Price Promotion on Impulse Buying "
        "Among College Students in China"
    )
    if st.session_state.get("submitted"):
        st.success("Thank you. Your questionnaire has been submitted successfully.")
        return

    codes_required = access_codes()
    device_hash = digest(device_id()) if one_per_browser() else None
    if device_hash and exists("device_hash", device_hash):
        st.info("A response has already been submitted from this browser. Thank you for taking part.")
        return

    st.info(
        "This questionnaire is for academic research. Participation is voluntary. "
        "Do not enter your name, student number, phone number, or other identifying details. "
        "Your answers are stored for analysis, and a random browser cookie is used only to "
        "prevent repeat submissions."
    )

    # clear_on_submit=False: a validation error must not erase the student's answers.
    with st.form("student_survey", clear_on_submit=False):
        st.subheader("A. Consent")
        consent = st.radio(
            "I have read the information above and agree to participate voluntarily.",
            ["Yes, I agree", "No, I do not agree"],
            index=None,
        )
        access_code = ""
        if codes_required:
            access_code = st.text_input("Participation code").strip().upper()

        st.subheader("B. Background information")
        profile = {}
        columns = st.columns(2)
        for number, (column, label, choices) in enumerate(PROFILE_FIELDS):
            with columns[number // 4]:
                profile[column] = st.selectbox(label, choices, index=None, placeholder="Select one")

        st.subheader("C. Your opinions")
        st.caption("Select one answer for every statement.")
        answers = {}
        for section, items in QUESTIONS.items():
            st.markdown(f"**{section}**")
            for code, question in items:
                answers[code] = st.radio(
                    f"{code}. {question}", LIKERT, horizontal=True, key=f"answer_{code}", index=None
                )
            st.divider()

        submitted = st.form_submit_button("Submit questionnaire", type="primary", width="stretch")

    if not submitted:
        return
    missing_profile = [label for column, label, _ in PROFILE_FIELDS if profile[column] is None]
    missing_answers = [code for code, value in answers.items() if value is None]
    if consent != "Yes, I agree":
        st.error("You must agree to participate before submitting the questionnaire.")
    elif codes_required and access_code not in codes_required:
        st.error("That participation code is not valid.")
    elif missing_profile:
        st.error("Please complete these background questions: " + "; ".join(missing_profile))
    elif missing_answers:
        st.error("Please answer these statements: " + ", ".join(missing_answers))
    else:
        submission_id = st.session_state.setdefault("submission_id", secrets.token_hex(16))
        try:
            save_response(
                profile, answers, submission_id, device_hash,
                digest(access_code) if codes_required else None,
            )
        except DuplicateSubmission:
            st.error("A response has already been submitted with this browser or participation code.")
        except Exception:
            log.exception("Could not save a response")
            st.error("Your response could not be saved. Your answers are still here; please try again.")
        else:
            st.session_state["submitted"] = True
            st.rerun()


# ------------------------------------------------------------
# Researcher dashboard
# ------------------------------------------------------------
@st.fragment(run_every="30s")
def live_counts():
    data = load_responses()
    today = datetime.now(CHINA_TZ).strftime("%Y-%m-%d")
    total = len(data)
    m1, m2, m3 = st.columns(3)
    m1.metric("Total responses", total)
    m2.metric("Today (China time)", int(data["submitted_at_china"].str.startswith(today).sum()) if total else 0)
    m3.metric("Latest (China time)", data["submitted_at_china"].iloc[0][5:16] if total else "–")
    try:
        target = int(setting("TARGET_RESPONSES", 0) or 0)
    except ValueError:
        target = 0
    if target > 0:
        st.progress(min(total / target, 1.0), text=f"{total} of {target} target responses")
    if total:
        for column, title in [("gender", "Respondents by gender"), ("age_group", "Respondents by age group")]:
            st.write(title)
            st.bar_chart(data[column].value_counts())
        st.write("Average score by research variable (1–5)")
        st.dataframe(data[MEAN_COLUMNS].mean().rename("Average score").round(2).to_frame())
    st.caption("Updates every 30 seconds.")


def excel_export(data):
    codebook = [
        {"Variable": "Likert response",
         "Coding": "1=Strongly disagree; 2=Disagree; 3=Neither agree nor disagree; 4=Agree; 5=Strongly agree"},
        {"Variable": "Composite mean", "Coding": "Average of the item scores belonging to that section"},
    ]
    codebook += [{"Variable": code, "Coding": q} for items in QUESTIONS.values() for code, q in items]
    scales, items = reliability_tables(data)
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        data.to_excel(writer, sheet_name="Responses", index=False)
        pd.DataFrame(codebook).to_excel(writer, sheet_name="Codebook", index=False)
        scales.to_excel(writer, sheet_name="Reliability", index=False)
        items.to_excel(writer, sheet_name="Item statistics", index=False)
        correlation_table(data).to_excel(writer, sheet_name="Correlation", index=False)
    return output.getvalue()


def show_statistics(data):
    if len(data) < 3:
        st.info("Statistical analysis appears once there are at least 3 responses.")
        return
    if len(data) < 30:
        st.warning(f"Only {len(data)} responses. Treat these results as a pilot check, not findings.")

    st.subheader("Reliability (Cronbach's alpha)")
    scales, items = reliability_tables(data)
    st.dataframe(scales.round(3), hide_index=True, width="stretch")
    st.caption("0.70 or higher is the usual rule of thumb. A negative value often means an item is worded or coded in reverse.")
    with st.expander("Item statistics"):
        st.dataframe(items.round(3), hide_index=True, width="stretch")

    st.subheader("Descriptive statistics")
    st.dataframe(data[MEAN_COLUMNS].describe().T.round(3), width="stretch")

    st.subheader("Correlation")
    method = st.radio("Method", ["pearson", "spearman"], horizontal=True, format_func=str.title)
    st.dataframe(correlation_table(data, method).round(4), hide_index=True, width="stretch")

    st.subheader("Multiple linear regression")
    outcome = st.selectbox("Dependent variable", MEAN_COLUMNS,
                           index=MEAN_COLUMNS.index(mean_column("Impulse Buying Behaviour")))
    options = [column for column in MEAN_COLUMNS if column != outcome]
    default = [c for c in (mean_column("Price Promotion Exposure"),
                           mean_column("Perceived Value of Promotions")) if c in options]
    predictors = st.multiselect("Independent variables", options, default=default)
    if not predictors:
        st.info("Choose at least one independent variable.")
        return
    try:
        coefficients, fit = linear_regression(data, outcome, predictors)
    except ValueError as error:
        st.info(str(error))
        return
    st.dataframe(coefficients.round(4), hide_index=True, width="stretch")
    st.dataframe(pd.DataFrame([fit]).round(4), hide_index=True, width="stretch")
    st.caption("A p value shown as 0 means p < 0.0001. Check residual assumptions before reporting; "
               "a cross-sectional survey shows association, not cause.")


def show_share():
    st.subheader("QR code for students")
    url = st.text_input("Public questionnaire address", value=str(setting("PUBLIC_URL", "")),
                        placeholder="https://your-survey.example.com").strip()
    if not url:
        st.info("Enter the deployed app address (or set PUBLIC_URL in secrets).")
    elif not re.match(r"https?://[^\s]+$", url) or len(url) > 500:
        st.error("Enter a full address starting with https://")
    else:
        if "localhost" in url or "127.0.0.1" in url:
            st.warning("This address only works on your own computer.")
        image = qr_png(url)
        st.image(image, width=300)
        st.download_button("Download QR code (PNG)", image, "survey_qr_code.png", "image/png")

    st.subheader("Participation codes (optional, strictest duplicate protection)")
    st.write("Generate codes, add them to ACCESS_CODES in secrets, and give each student one code.")
    count = st.number_input("How many codes?", 1, 2000, 100)
    if st.button("Generate codes"):
        alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"
        codes = ["".join(secrets.choice(alphabet) for _ in range(8)) for _ in range(int(count))]
        st.download_button("Download codes", "\n".join(codes), "participation_codes.txt")


def show_dashboard():
    st.title("Researcher Dashboard")
    if not require_login():
        return
    left, right = st.columns([4, 1])
    left.caption(f"Signed in as {st.session_state['admin_user']}")
    if right.button("Sign out"):
        st.session_state.pop("admin_user", None)
        st.rerun()

    if using_postgres():
        st.success("Storage: cloud PostgreSQL database.")
    else:
        st.error("Storage: local SQLite file. Responses can be LOST when the host restarts. "
                 "Set DATABASE_URL before collecting real data.")

    overview, responses, statistics, share = st.tabs(["Overview", "Data", "Statistics", "Share"])
    with overview:
        live_counts()
    data = load_responses()
    with responses:
        if data.empty:
            st.info("No questionnaire responses have been submitted yet.")
        else:
            st.dataframe(data, hide_index=True, width="stretch")
            st.download_button("Download cleaned data (CSV)", data.to_csv(index=False).encode("utf-8-sig"),
                               "price_promotion_impulse_buying_cleaned.csv", "text/csv", width="stretch")
            st.download_button(
                "Download Excel workbook (data, codebook, statistics)", excel_export(data),
                "price_promotion_impulse_buying_data.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch")
    with statistics:
        show_statistics(data)
    with share:
        show_share()


def main():
    admin = st.query_params.get("page") == "admin"
    st.set_page_config(page_title="Student Survey", page_icon="📊", layout="wide" if admin else "centered")
    try:
        init_db()
    except Exception:
        log.exception("Database is not available")
        st.error("The survey is temporarily unavailable. Please try again in a few minutes.")
        st.stop()
    if admin:
        show_dashboard()
    else:
        show_survey()


if __name__ == "__main__":
    if sys.argv[1:] == ["hash-password"]:
        first = getpass("New password: ")
        if len(first) < 10 or first != getpass("Repeat password: "):
            sys.exit("Passwords must match and be at least 10 characters.")
        print(f'ADMIN_PASSWORD_HASH = "{hash_password(first)}"')
    else:
        main()
