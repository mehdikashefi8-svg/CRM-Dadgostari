
import os
import re
import hashlib
import json
import sqlite3
import zipfile
import xml.etree.ElementTree as ET
import unicodedata
from datetime import datetime, date
from io import BytesIO

from flask import (
    Flask, request, jsonify, render_template_string,
    send_file
)
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.cell import WriteOnlyCell
from openpyxl.utils import get_column_letter


# =========================================================
# تنظیمات اصلی
# =========================================================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "crm_dadgostari.db")

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024

PERSIAN_DIGITS = str.maketrans(
    "۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩",
    "01234567890123456789"
)

CATEGORY_NAMES = ["اعتبار", "وام"]


# =========================================================
# توابع عمومی
# =========================================================

def normalize(value):
    if value is None:
        return ""
    text = unicodedata.normalize("NFKC", str(value))
    text = text.translate(PERSIAN_DIGITS)
    text = text.replace("ي", "ی").replace("ك", "ک")
    return text.strip()


def clean_digits(value):
    return re.sub(r"\D", "", normalize(value))


def normalize_name(value):
    text = normalize(value).lower()
    text = re.sub(r"\s+", " ", text)
    return text


def normalize_mobile(value):
    s = clean_digits(value)

    if len(s) == 10 and s.startswith("9"):
        s = "0" + s

    if len(s) == 11 and s.startswith("09"):
        return s

    return ""


def normalize_national_id(value):
    s = clean_digits(value)

    if not s:
        return ""

    if len(s) < 10:
        s = s.zfill(10)

    return s if len(s) == 10 else ""


def normalize_tracking(value):
    return clean_digits(value)


def today():
    return date.today().isoformat()


def db():
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys=ON")
    con.execute("PRAGMA synchronous=NORMAL")
    con.execute("PRAGMA busy_timeout=30000")
    con.execute("PRAGMA cache_size=-64000")
    return con


def init_db():
    with db() as con:
        con.execute("PRAGMA journal_mode=WAL")
        con.executescript("""
        CREATE TABLE IF NOT EXISTS source_batches(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            filename TEXT NOT NULL,
            file_hash TEXT NOT NULL UNIQUE,
            batch_date TEXT NOT NULL,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS source_records(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            batch_id INTEGER NOT NULL,
            category TEXT NOT NULL,
            mobile TEXT,
            full_name TEXT,
            national_id TEXT NOT NULL,
            FOREIGN KEY(batch_id) REFERENCES source_batches(id)
        );

        CREATE INDEX IF NOT EXISTS idx_source_nid
        ON source_records(national_id);

        CREATE INDEX IF NOT EXISTS idx_source_category
        ON source_records(category);
        CREATE INDEX IF NOT EXISTS idx_source_mobile
        ON source_records(mobile);
        CREATE INDEX IF NOT EXISTS idx_source_batch
        ON source_records(batch_id);

        CREATE TABLE IF NOT EXISTS judiciary_batches(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            filename TEXT NOT NULL,
            file_hash TEXT NOT NULL UNIQUE,
            batch_date TEXT NOT NULL,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS judiciary_records(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            batch_id INTEGER NOT NULL,
            report_row TEXT,
            mobile TEXT,
            full_name TEXT,
            national_id TEXT NOT NULL,
            tracking_code TEXT,
            FOREIGN KEY(batch_id) REFERENCES judiciary_batches(id)
        );

        CREATE INDEX IF NOT EXISTS idx_judiciary_nid
        ON judiciary_records(national_id);

        CREATE INDEX IF NOT EXISTS idx_judiciary_tracking
        ON judiciary_records(tracking_code);

        CREATE INDEX IF NOT EXISTS idx_judiciary_mobile
        ON judiciary_records(mobile);
        CREATE INDEX IF NOT EXISTS idx_judiciary_batch
        ON judiciary_records(batch_id);
        CREATE INDEX IF NOT EXISTS idx_judiciary_nid_id
        ON judiciary_records(national_id, id DESC);
        """)

        # افزودن ستون اطلاعات تکمیلی قالب جدید بدون حذف سوابق قبلی
        source_columns = {
            row["name"] for row in con.execute(
                "PRAGMA table_info(source_records)"
            ).fetchall()
        }
        if "extra_data" not in source_columns:
            con.execute("ALTER TABLE source_records ADD COLUMN extra_data TEXT")


# =========================================================
# توابع فایل اکسل
# =========================================================

def file_hash(data):
    return hashlib.sha256(data).hexdigest()


def read_workbook(data):
    return load_workbook(
        BytesIO(data),
        data_only=True,
        read_only=True
    )


def worksheet_last_data_row(xlsx_bytes, sheet_name):
    """آخرین ردیف دارای مقدار واقعی را از XML اکسل پیدا می‌کند؛ ردیف‌های صرفاً قالب‌بندی‌شده نادیده گرفته می‌شوند."""
    ns = {
        "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "pkg": "http://schemas.openxmlformats.org/package/2006/relationships",
    }
    with zipfile.ZipFile(BytesIO(xlsx_bytes)) as zf:
        workbook_root = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_targets = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root}
        target = None
        for sh in workbook_root.findall(".//main:sheet", ns):
            if sh.attrib.get("name") == sheet_name:
                rid = sh.attrib.get("{" + ns["rel"] + "}id")
                target = rel_targets.get(rid)
                break
        if not target:
            return 1
        if target.startswith("/"):
            sheet_path = target.lstrip("/")
        elif target.startswith("xl/"):
            sheet_path = target
        else:
            sheet_path = "xl/" + target
        sheet_path = sheet_path.replace("\\", "/")
        # فقط ردیف‌هایی را بشمار که حداقل یک سلول دارای مقدار دارند.
        last_row = 1
        with zf.open(sheet_path) as stream:
            for _event, elem in ET.iterparse(stream, events=("end",)):
                if elem.tag.endswith("}row"):
                    row_no = int(elem.attrib.get("r", "0") or 0)
                    has_value = False
                    for cell in elem:
                        if cell.tag.endswith("}c"):
                            if any(child.tag.endswith("}v") or child.tag.endswith("}is") for child in cell):
                                has_value = True
                                break
                    if has_value:
                        last_row = max(last_row, row_no)
                    elem.clear()
        return max(last_row, 1)


def safe_text(value):
    return normalize(value)


def find_latest_judiciary(con, national_id):
    return con.execute("""
        SELECT j.*, b.batch_date
        FROM judiciary_records j
        JOIN judiciary_batches b ON b.id=j.batch_id
        WHERE j.national_id=?
        ORDER BY j.id DESC
        LIMIT 1
    """, (national_id,)).fetchone()


def find_source_categories(con, national_id):
    rows = con.execute("""
        SELECT DISTINCT category
        FROM source_records
        WHERE national_id=?
        ORDER BY category
    """, (national_id,)).fetchall()

    return [r["category"] for r in rows]


# =========================================================
# بارگذاری فایل اول: اعتبار و وام
# =========================================================

@app.route("/upload/source", methods=["POST"])
def upload_source():
    uploaded = request.files.get("file")
    batch_date = normalize(request.form.get("batch_date") or today())
    if not uploaded:
        return jsonify(error="فایل انتخاب نشده است."), 400
    if not uploaded.filename.lower().endswith((".xlsx", ".xlsm")):
        return jsonify(error="فرمت فایل باید XLSX یا XLSM باشد."), 400

    try:
        raw = uploaded.read()
        digest = file_hash(raw)
        with db() as con:
            exists = con.execute("SELECT id FROM source_batches WHERE file_hash=?", (digest,)).fetchone()
            if exists:
                return jsonify(error="این فایل قبلاً بارگذاری شده است.", batch_id=exists["id"]), 409

        wb = read_workbook(raw)
        missing = [name for name in CATEGORY_NAMES if name not in wb.sheetnames]
        if missing:
            return jsonify(error="شیت‌های زیر در فایل پیدا نشدند: " + "، ".join(missing)), 400

        counts = {"اعتبار": 0, "وام": 0}
        invalid = 0
        inserted = 0
        now = datetime.now().isoformat(timespec="seconds")

        # درج مرحله‌ای: هر ۱۰۰۰ رکورد یک بسته؛ بدون نگهداری کل فایل در RAM
        with db() as con:
            cur = con.execute("""INSERT INTO source_batches(filename,file_hash,batch_date,created_at)
                VALUES(?,?,?,?)""", (uploaded.filename, digest, batch_date, now))
            batch_id = cur.lastrowid
            buffer = []

            for category in CATEGORY_NAMES:
                ws = wb[category]
                last_row = worksheet_last_data_row(raw, category)
                if last_row < 2:
                    continue

                for row in ws.iter_rows(min_row=2, max_row=last_row, min_col=1, max_col=8, values_only=True):
                    if not any(v is not None and str(v).strip() for v in row):
                        continue
                    if category == "اعتبار":
                        mobile_raw, name_raw, nid_raw = row[0], row[1], row[2]
                        extra = {
                            "introduced_date": safe_text(row[3]),
                            "micro_principal": safe_text(row[4]),
                            "micro_total": safe_text(row[5]),
                            "special_principal": safe_text(row[6]),
                            "special_total": safe_text(row[7]),
                            "loan_code": "", "max_overdue_days": "",
                            "principal_debt": "", "total_debt": ""
                        }
                    else:
                        mobile_raw, name_raw, nid_raw = row[1], row[2], row[3]
                        extra = {
                            "introduced_date": safe_text(row[7]),
                            "micro_principal": "", "micro_total": "",
                            "special_principal": "", "special_total": "",
                            "loan_code": safe_text(row[0]),
                            "max_overdue_days": safe_text(row[4]),
                            "principal_debt": safe_text(row[5]),
                            "total_debt": safe_text(row[6])
                        }
                    national_id = normalize_national_id(nid_raw)
                    mobile = normalize_mobile(mobile_raw)
                    name = safe_text(name_raw)
                    if not national_id or (not name and not mobile):
                        invalid += 1
                        continue
                    buffer.append((batch_id, category, mobile, name, national_id,
                                   json.dumps(extra, ensure_ascii=False)))
                    counts[category] += 1
                    if len(buffer) >= 1000:
                        con.executemany("""INSERT INTO source_records(
                            batch_id,category,mobile,full_name,national_id,extra_data
                            ) VALUES(?,?,?,?,?,?)""", buffer)
                        inserted += len(buffer)
                        buffer.clear()

            if buffer:
                con.executemany("""INSERT INTO source_records(
                    batch_id,category,mobile,full_name,national_id,extra_data
                    ) VALUES(?,?,?,?,?,?)""", buffer)
                inserted += len(buffer)
                buffer.clear()

            if inserted == 0:
                con.execute("DELETE FROM source_batches WHERE id=?", (batch_id,))
                return jsonify(error="هیچ رکورد معتبری در شیت‌های اعتبار و وام پیدا نشد.", invalid=invalid), 400

        wb.close()
        return jsonify(success=True, message="فایل ورودی با پردازش مرحله‌ای ثبت شد.",
                       batch_id=batch_id, count=inserted, invalid=invalid,
                       credit_count=counts["اعتبار"], loan_count=counts["وام"])
    except Exception as e:
        return jsonify(error="خطا در پردازش فایل ورودی: " + str(e)), 400


# =========================================================
# بارگذاری فایل دوم: خدمات قضایی
# =========================================================

@app.route("/upload/judiciary", methods=["POST"])
def upload_judiciary():
    uploaded = request.files.get("file")
    batch_date = normalize(request.form.get("batch_date") or today())
    if not uploaded:
        return jsonify(error="فایل انتخاب نشده است."), 400
    if not uploaded.filename.lower().endswith((".xlsx", ".xlsm")):
        return jsonify(error="فرمت فایل باید XLSX یا XLSM باشد."), 400
    try:
        raw = uploaded.read()
        digest = file_hash(raw)
        with db() as con:
            exists = con.execute("SELECT id FROM judiciary_batches WHERE file_hash=?", (digest,)).fetchone()
            if exists:
                return jsonify(error="این گزارش قبلاً بارگذاری شده است.", batch_id=exists["id"]), 409

        wb = read_workbook(raw)
        ws = wb[wb.sheetnames[0]]
        last_row = worksheet_last_data_row(raw, wb.sheetnames[0])
        inserted = invalid = duplicate_tracking = four_col = five_col = 0
        seen_file = set()
        buffer = []
        now = datetime.now().isoformat(timespec="seconds")

        with db() as con:
            cur = con.execute("""INSERT INTO judiciary_batches(filename,file_hash,batch_date,created_at)
                VALUES(?,?,?,?)""", (uploaded.filename, digest, batch_date, now))
            batch_id = cur.lastrowid
            # کدهای رهگیری قبلی در دیتابیس با ایندکس خوانده می‌شوند.
            existing_tracking = {r[0] for r in con.execute(
                "SELECT tracking_code FROM judiciary_records WHERE tracking_code IS NOT NULL AND tracking_code<>''")}

            for row in ws.iter_rows(min_row=1, max_row=last_row, min_col=1, max_col=5, values_only=True):
                vals = list(row)
                if not any(v is not None and str(v).strip() for v in vals):
                    continue
                joined = " ".join(normalize(v) for v in vals if v is not None)
                if any(h in joined for h in ("کد ملی", "کدملی", "کد رهگیری", "شماره موبایل", "نام و نام")):
                    continue

                def d(v): return clean_digits(v)
                candidates = []
                for offset in (0, 1):
                    if len(vals) < offset + 4: continue
                    mob, name, nid, track = vals[offset:offset+4]
                    md, nd, td = d(mob), d(nid), d(track)
                    mob_ok = (len(md) == 11 and md.startswith("09")) or (len(md) == 10 and md.startswith("9"))
                    nid_ok = 1 <= len(nd) <= 10
                    track_ok = 1 <= len(td) <= 16
                    name_ok = bool(safe_text(name)) and not str(name).strip().isdigit()
                    if mob_ok and nid_ok and track_ok and name_ok:
                        candidates.append((offset, mob, name, nid, track))
                if not candidates:
                    invalid += 1
                    continue
                offset, mob_raw, name_raw, nid_raw, track_raw = candidates[-1] if len(candidates)>1 else candidates[0]
                mobile_digits, nid_digits, track_digits = d(mob_raw), d(nid_raw), d(track_raw)
                mobile = ("0" + mobile_digits) if len(mobile_digits)==10 and mobile_digits.startswith("9") else mobile_digits
                national_id = nid_digits.zfill(10)
                tracking = track_digits.zfill(16)
                if len(mobile)!=11 or not mobile.startswith("09") or len(national_id)!=10 or len(tracking)!=16:
                    invalid += 1
                    continue
                if tracking in existing_tracking or tracking in seen_file:
                    duplicate_tracking += 1
                    continue
                seen_file.add(tracking)
                if offset == 1:
                    five_col += 1
                    report_row = safe_text(vals[0])
                else:
                    four_col += 1
                    report_row = ""
                buffer.append((batch_id, report_row, mobile, safe_text(name_raw), national_id, tracking))
                if len(buffer) >= 1000:
                    con.executemany("""INSERT INTO judiciary_records(
                        batch_id,report_row,mobile,full_name,national_id,tracking_code
                        ) VALUES(?,?,?,?,?,?)""", buffer)
                    inserted += len(buffer)
                    buffer.clear()
            if buffer:
                con.executemany("""INSERT INTO judiciary_records(
                    batch_id,report_row,mobile,full_name,national_id,tracking_code
                    ) VALUES(?,?,?,?,?,?)""", buffer)
                inserted += len(buffer)
            if inserted == 0:
                con.execute("DELETE FROM judiciary_batches WHERE id=?", (batch_id,))
                return jsonify(error="هیچ ردیف معتبر جدیدی پیدا نشد.", invalid=invalid,
                               duplicate_tracking=duplicate_tracking), 400
        wb.close()
        return jsonify(success=True, message="گزارش خدمات قضایی با تشخیص خودکار قالب ثبت شد.",
                       batch_id=batch_id, count=inserted, invalid=invalid,
                       duplicate_tracking=duplicate_tracking, four_column=four_col,
                       five_column=five_col, input_count=four_col+five_col+invalid+duplicate_tracking)
    except Exception as e:
        return jsonify(error="خطا در پردازش گزارش خدمات قضایی: " + str(e)), 400


# =========================================================
# موتور تطبیق
# =========================================================

def _result_select(where_sql="", params=(), limit=None, offset=0):
    """یک پرس‌وجوی واحد برای تطبیق؛ بدون استعلام جداگانه برای هر رکورد."""
    sql = """
    WITH latest_j AS (
        SELECT j.* FROM judiciary_records j
        WHERE j.id = (SELECT MAX(j2.id) FROM judiciary_records j2
                      WHERE j2.national_id=j.national_id)
    ), source_rows AS (
        SELECT
            s.id AS source_id, s.category AS category, s.mobile AS mobile,
            s.full_name AS name, s.national_id AS national_id,
            b.batch_date AS source_date, s.extra_data AS extra_data,
            j.report_row AS report_row, j.tracking_code AS tracking,
            j.mobile AS judiciary_mobile, j.full_name AS judiciary_name,
            jb.batch_date AS judiciary_date,
            CASE WHEN j.id IS NULL THEN 'در گزارش خدمات قضایی یافت نشد'
                 WHEN COALESCE(j.tracking_code,'')<>'' THEN 'دارای کد رهگیری'
                 ELSE 'ثبت‌شده بدون کد رهگیری' END AS status,
            CASE WHEN j.id IS NOT NULL AND COALESCE(s.full_name,'')<>''
                 AND COALESCE(j.full_name,'')<>'' AND s.full_name<>j.full_name
                 THEN 1 ELSE 0 END AS name_mismatch,
            CASE WHEN j.id IS NOT NULL AND COALESCE(s.mobile,'')<>''
                 AND COALESCE(j.mobile,'')<>'' AND s.mobile<>j.mobile
                 THEN 1 ELSE 0 END AS mobile_mismatch,
            'فایل ارسالی' AS source
        FROM source_records s
        JOIN source_batches b ON b.id=s.batch_id
        LEFT JOIN latest_j j ON j.national_id=s.national_id
        LEFT JOIN judiciary_batches jb ON jb.id=j.batch_id
    ), judiciary_only AS (
        SELECT
            NULL AS source_id, 'فاقد سابقه' AS category,
            j.mobile AS mobile, j.full_name AS name,
            j.national_id AS national_id, '' AS source_date,
            '{}' AS extra_data, j.report_row AS report_row,
            j.tracking_code AS tracking, j.mobile AS judiciary_mobile,
            j.full_name AS judiciary_name, b.batch_date AS judiciary_date,
            'فاقد سابقه در لیست ارسالی' AS status,
            0 AS name_mismatch, 0 AS mobile_mismatch,
            'خدمات قضایی' AS source
        FROM latest_j j
        JOIN judiciary_batches b ON b.id=j.batch_id
        WHERE NOT EXISTS (
            SELECT 1 FROM source_records s WHERE s.national_id=j.national_id
        )
    ), all_rows AS (
        SELECT * FROM source_rows
        UNION ALL
        SELECT * FROM judiciary_only
    )
    SELECT * FROM all_rows
    """
    if where_sql:
        sql += " WHERE " + where_sql
    sql += " ORDER BY COALESCE(source_id,0) DESC, national_id"
    if limit is not None:
        sql += " LIMIT ? OFFSET ?"
        params = tuple(params) + (int(limit), int(offset))
    return sql, tuple(params)


def _search_clause(search):
    q = normalize(search).strip()
    if not q:
        return "", ()
    digits = clean_digits(q)
    like = "%" + q + "%"
    clauses = ["name LIKE ?", "category LIKE ?", "status LIKE ?"]
    params = [like, like, like]
    if digits:
        clauses += ["national_id LIKE ?", "mobile LIKE ?", "COALESCE(tracking,'') LIKE ?"]
        params += ["%"+digits+"%", "%"+digits+"%", "%"+digits+"%"]
    return "(" + " OR ".join(clauses) + ")", tuple(params)


def _format_result(row):
    x = dict(row)
    try:
        extra = json.loads(x.pop("extra_data") or "{}")
    except (TypeError, ValueError):
        extra = {}
    x["extra_data"] = extra
    x["loan_code"] = extra.get("loan_code", "")
    x["max_overdue_days"] = extra.get("max_overdue_days", "")
    x["principal_debt"] = extra.get("principal_debt", "")
    x["total_debt"] = extra.get("total_debt", "")
    x["introduced_date"] = extra.get("introduced_date", "")
    x["micro_principal"] = extra.get("micro_principal", "")
    x["micro_total"] = extra.get("micro_total", "")
    x["special_principal"] = extra.get("special_principal", "")
    x["special_total"] = extra.get("special_total", "")
    x["name_mismatch"] = bool(x.get("name_mismatch"))
    x["mobile_mismatch"] = bool(x.get("mobile_mismatch"))
    x["report_row"] = x.get("report_row") or ""
    x["tracking"] = x.get("tracking") or ""
    return x


def build_results(search=""):
    """برای خروجی کامل؛ تطبیق با یک کوئری مجموعه‌ای، نه N+1 کوئری."""
    where_sql, params = _search_clause(search)
    sql, args = _result_select(where_sql, params)
    with db() as con:
        return [_format_result(r) for r in con.execute(sql, args)]


@app.route("/api/data")
def api_data():
    try:
        page = max(1, int(request.args.get("page", 1)))
        per_page = min(200, max(20, int(request.args.get("per_page", 100))))
    except (TypeError, ValueError):
        page, per_page = 1, 100
    where_sql, params = _search_clause(request.args.get("q", ""))
    sql, args = _result_select(where_sql, params, per_page, (page-1)*per_page)
    with db() as con:
        count_sql = "WITH latest_j AS (SELECT j.* FROM judiciary_records j WHERE j.id=(SELECT MAX(j2.id) FROM judiciary_records j2 WHERE j2.national_id=j.national_id)), source_rows AS (SELECT s.id AS source_id,s.category AS category,s.mobile AS mobile,s.full_name AS name,s.national_id AS national_id,b.batch_date AS source_date,s.extra_data AS extra_data,j.report_row AS report_row,j.tracking_code AS tracking,j.mobile AS judiciary_mobile,j.full_name AS judiciary_name,jb.batch_date AS judiciary_date,CASE WHEN j.id IS NULL THEN 'در گزارش خدمات قضایی یافت نشد' WHEN COALESCE(j.tracking_code,'')<>'' THEN 'دارای کد رهگیری' ELSE 'ثبت‌شده بدون کد رهگیری' END AS status,CASE WHEN j.id IS NOT NULL AND COALESCE(s.full_name,'')<>'' AND COALESCE(j.full_name,'')<>'' AND s.full_name<>j.full_name THEN 1 ELSE 0 END AS name_mismatch,CASE WHEN j.id IS NOT NULL AND COALESCE(s.mobile,'')<>'' AND COALESCE(j.mobile,'')<>'' AND s.mobile<>j.mobile THEN 1 ELSE 0 END AS mobile_mismatch,'فایل ارسالی' AS source FROM source_records s JOIN source_batches b ON b.id=s.batch_id LEFT JOIN latest_j j ON j.national_id=s.national_id LEFT JOIN judiciary_batches jb ON jb.id=j.batch_id), judiciary_only AS (SELECT NULL AS source_id,'فاقد سابقه' AS category,j.mobile AS mobile,j.full_name AS name,j.national_id AS national_id,'' AS source_date,'{}' AS extra_data,j.report_row AS report_row,j.tracking_code AS tracking,j.mobile AS judiciary_mobile,j.full_name AS judiciary_name,b.batch_date AS judiciary_date,'فاقد سابقه در لیست ارسالی' AS status,0 AS name_mismatch,0 AS mobile_mismatch,'خدمات قضایی' AS source FROM latest_j j JOIN judiciary_batches b ON b.id=j.batch_id WHERE NOT EXISTS(SELECT 1 FROM source_records s WHERE s.national_id=j.national_id)), all_rows AS (SELECT * FROM source_rows UNION ALL SELECT * FROM judiciary_only) SELECT COUNT(*) FROM all_rows"
        if where_sql:
            count_sql += " WHERE " + where_sql
        total = con.execute(count_sql, params).fetchone()[0]
        rows = [_format_result(r) for r in con.execute(sql, args)]
    return jsonify({"rows": rows, "total": total, "page": page,
                    "per_page": per_page, "pages": (total+per_page-1)//per_page})


# =========================================================
# داشبورد
# =========================================================

@app.route("/api/dashboard")
def dashboard():

    with db() as con:

        source_total = con.execute("""
            SELECT COUNT(*) FROM source_records
        """).fetchone()[0]

        credit = con.execute("""
            SELECT COUNT(*) FROM source_records
            WHERE category='اعتبار'
        """).fetchone()[0]

        loan = con.execute("""
            SELECT COUNT(*) FROM source_records
            WHERE category='وام'
        """).fetchone()[0]

        source_people = con.execute("""
            SELECT COUNT(DISTINCT national_id)
            FROM source_records
        """).fetchone()[0]

        judiciary_people = con.execute("""
            SELECT COUNT(DISTINCT national_id)
            FROM judiciary_records
        """).fetchone()[0]

        matched = con.execute("""
            SELECT COUNT(DISTINCT s.national_id)
            FROM source_records s
            WHERE EXISTS(
                SELECT 1 FROM judiciary_records j
                WHERE j.national_id=s.national_id
            )
        """).fetchone()[0]

        with_tracking = con.execute("""
            SELECT COUNT(DISTINCT s.national_id)
            FROM source_records s
            WHERE EXISTS(
                SELECT 1 FROM judiciary_records j
                WHERE j.national_id=s.national_id
                AND j.tracking_code<>''
            )
        """).fetchone()[0]

        monthly = con.execute("""
            SELECT
                b.batch_date,
                COUNT(s.id) AS total,
                SUM(CASE WHEN s.category='اعتبار'
                    THEN 1 ELSE 0 END) AS credit,
                SUM(CASE WHEN s.category='وام'
                    THEN 1 ELSE 0 END) AS loan
            FROM source_records s
            JOIN source_batches b ON b.id=s.batch_id
            GROUP BY b.batch_date
            ORDER BY b.batch_date DESC
        """).fetchall()

        judiciary_monthly = con.execute("""
            SELECT
                b.batch_date,
                COUNT(j.id) AS total
            FROM judiciary_records j
            JOIN judiciary_batches b ON b.id=j.batch_id
            GROUP BY b.batch_date
            ORDER BY b.batch_date DESC
        """).fetchall()

    return jsonify({
        "source_total": source_total,
        "credit": credit,
        "loan": loan,
        "source_people": source_people,
        "judiciary_people": judiciary_people,
        "matched": matched,
        "unmatched_source": source_people-matched,
        "unmatched_judiciary": judiciary_people-matched,
        "with_tracking": with_tracking,
        "monthly": [dict(x) for x in monthly],
        "judiciary_monthly": [dict(x) for x in judiciary_monthly]
    })


# =========================================================
# خروجی Excel
# =========================================================

@app.route("/export")
def export_excel():

    rows = build_results()

    wb = Workbook(write_only=True)
    ws = wb.create_sheet("گزارش تطبیق")

    headers = [
        "ردیف",
        "دسته‌بندی",
        "نام و نام خانوادگی",
        "شماره موبایل",
        "کد ملی",
        "تاریخ معرفی",
        "ردیف خدمات قضایی",
        "نام خدمات قضایی",
        "موبایل خدمات قضایی",
        "کد رهگیری اظهارنامه",
        "وضعیت",
        "مغایرت نام",
        "مغایرت موبایل",
        "کد وام",
        "حداکثر روز دیرکرد",
        "مبلغ اصل بدهی وام",
        "مبلغ کل بدهی وام",
        "تاریخ معرفی برای اظهارنامه",
        "اصل بدهی اعتبار خرد",
        "کل بدهی اعتبار خرد",
        "اصل بدهی اعتبار ویژه",
        "کل بدهی اعتبار ویژه"
    ]

    header_cells = []
    for value in headers:
        cell = WriteOnlyCell(ws, value=value)
        cell.font = Font(bold=True, color="FFFFFF", name="Tahoma")
        cell.fill = PatternFill("solid", fgColor="17365D")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        header_cells.append(cell)
    ws.append(header_cells)

    for i, r in enumerate(rows, 1):

        ws.append([
            i,
            r["category"],
            r["name"],
            r["mobile"],
            r["national_id"],
            r["source_date"],
            r["report_row"],
            r["judiciary_name"],
            r["judiciary_mobile"],
            r["tracking"],
            r["status"],
            "دارد" if r["name_mismatch"] else "ندارد",
            "دارد" if r["mobile_mismatch"] else "ندارد",
            r.get("loan_code", ""),
            r.get("max_overdue_days", ""),
            r.get("principal_debt", ""),
            r.get("total_debt", ""),
            r.get("introduced_date", ""),
            r.get("micro_principal", ""),
            r.get("micro_total", ""),
            r.get("special_principal", ""),
            r.get("special_total", "")
        ])

    widths = [9, 15, 25, 17, 15, 15, 17, 25, 17, 24, 30, 15, 15, 14, 17, 20, 20, 20, 20, 20, 20, 20]

    for i, width in enumerate(widths, 1):
        ws.column_dimensions[
            get_column_letter(i)
        ].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:V{len(rows)+1}"
    ws.sheet_view.rightToLeft = True

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="گزارش_تطبیق_خدمات_قضایی.xlsx",
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )


# =========================================================
# تاریخچه بارگذاری
# =========================================================

@app.route("/api/batches")
def batches():

    with db() as con:

        source = con.execute("""
            SELECT
                b.id,b.filename,b.batch_date,b.created_at,
                COUNT(s.id) AS records
            FROM source_batches b
            LEFT JOIN source_records s ON s.batch_id=b.id
            GROUP BY b.id
            ORDER BY b.id DESC
        """).fetchall()

        judiciary = con.execute("""
            SELECT
                b.id,b.filename,b.batch_date,b.created_at,
                COUNT(j.id) AS records
            FROM judiciary_batches b
            LEFT JOIN judiciary_records j ON j.batch_id=b.id
            GROUP BY b.id
            ORDER BY b.id DESC
        """).fetchall()

    return jsonify({
        "source": [dict(x) for x in source],
        "judiciary": [dict(x) for x in judiciary]
    })


# =========================================================
# پشتیبان گیری دیتابیس
# =========================================================

@app.route("/backup")
def backup():

    if not os.path.exists(DB_PATH):
        return jsonify(error="دیتابیس وجود ندارد."), 404

    return send_file(
        DB_PATH,
        as_attachment=True,
        download_name="backup_crm_dadgostari.db",
        mimetype="application/octet-stream"
    )


# =========================================================
# بارگذاری / بازیابی فایل دیتابیس قبلی
# =========================================================

@app.route("/restore-database", methods=["POST"])
def restore_database():
    uploaded = request.files.get("database")
    if not uploaded or not uploaded.filename.lower().endswith((".db", ".sqlite", ".sqlite3")):
        return jsonify(error="لطفاً فایل دیتابیس با پسوند DB یا SQLite انتخاب کنید."), 400

    temp_path = os.path.join(BASE_DIR, "restore_upload_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".tmp")
    backup_path = os.path.join(BASE_DIR, "backup_before_restore_" + datetime.now().strftime("%Y%m%d_%H%M%S") + ".db")
    try:
        uploaded.save(temp_path)
        check = sqlite3.connect(temp_path)
        try:
            integrity = check.execute("PRAGMA integrity_check").fetchone()
            if not integrity or integrity[0] != "ok":
                return jsonify(error="فایل دیتابیس سالم نیست و بازیابی انجام نشد."), 400
            tables = {r[0] for r in check.execute("SELECT name FROM sqlite_master WHERE type='table'")}
            required = {"source_batches", "source_records", "judiciary_batches", "judiciary_records"}
            if not required.issubset(tables):
                return jsonify(error="ساختار فایل انتخابی متعلق به CRM دفتر خدمات قضایی نیست."), 400
            counts = {
                "source": check.execute("SELECT COUNT(*) FROM source_records").fetchone()[0],
                "judiciary": check.execute("SELECT COUNT(*) FROM judiciary_records").fetchone()[0]
            }
        finally:
            check.close()

        # Snapshot the current live database before replacing it.
        if os.path.exists(DB_PATH):
            with sqlite3.connect(DB_PATH) as current, sqlite3.connect(backup_path) as backup_con:
                current.backup(backup_con)
        os.replace(temp_path, DB_PATH)
        # Re-apply safe connection pragmas / additive schema upgrades.
        init_db()
        return jsonify(success=True, message="آرشیو با موفقیت بازیابی شد.",
                       source_count=counts["source"], judiciary_count=counts["judiciary"],
                       backup=os.path.basename(backup_path) if os.path.exists(backup_path) else "")
    except Exception as e:
        return jsonify(error="بازیابی دیتابیس انجام نشد: " + str(e)), 400
    finally:
        if os.path.exists(temp_path):
            try: os.remove(temp_path)
            except OSError: pass


# =========================================================
# پاک‌سازی کامل آرشیو با تهیه پشتیبان خودکار
# =========================================================

@app.route("/reset", methods=["POST"])
def reset_archive():
    payload = request.get_json(silent=True) or {}
    if payload.get("confirmation") != "حذف کامل آرشیو":
        return jsonify(error="عبارت تأیید صحیح نیست؛ آرشیو پاک نشد."), 400

    backup_path = os.path.join(
        BASE_DIR,
        "backup_before_reset_" + datetime.now().strftime("%Y%m%d_%H%M%S") + ".db"
    )
    if os.path.exists(DB_PATH):
        with sqlite3.connect(DB_PATH) as source_con:
            with sqlite3.connect(backup_path) as backup_con:
                source_con.backup(backup_con)

    with db() as con:
        con.execute("DELETE FROM judiciary_records")
        con.execute("DELETE FROM judiciary_batches")
        con.execute("DELETE FROM source_records")
        con.execute("DELETE FROM source_batches")
        con.execute("DELETE FROM sqlite_sequence WHERE name IN ('source_records','source_batches','judiciary_records','judiciary_batches')")

    return jsonify(success=True, message="آرشیو پاک شد و نسخه پشتیبان قبل از پاک‌سازی ساخته شد.", backup=os.path.basename(backup_path))


# =========================================================
# رابط کاربری HTML
# =========================================================

HTML = r"""
<!DOCTYPE html>
<html lang="fa" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>CRM دفتر خدمات قضایی</title>

<style>
*{box-sizing:border-box}
body{
 margin:0;
 background:#f1f5f9;
 color:#1e293b;
 font-family:Tahoma,Arial,sans-serif;
 font-size:13px;
}
header{
 background:#172b4d;
 color:white;
 padding:22px 30px;
 display:flex;
 justify-content:space-between;
 align-items:center;
 flex-wrap:wrap;
 gap:12px;
}
header h1{margin:0 0 8px;font-size:21px}
header span{color:#cbd5e1}
.container{max-width:1550px;margin:25px auto;padding:0 18px}
.tabs{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:20px}
button{
 border:0;border-radius:8px;padding:12px 18px;
 cursor:pointer;font-family:inherit;font-size:13px;
}
button:hover{opacity:.9}
.tab{background:white;color:#334155}
.tab.active{background:#1d4ed8;color:white}
.panel{
 background:white;border:1px solid #e2e8f0;
 border-radius:12px;padding:20px;margin-bottom:18px;
}
h2{font-size:16px;margin:0 0 18px}
.cards{
 display:grid;
 grid-template-columns:repeat(auto-fit,minmax(160px,1fr));
 gap:12px;margin-bottom:18px;
}
.stat{
 background:white;border:1px solid #e2e8f0;
 border-radius:12px;padding:18px;
}
.stat small{color:#64748b}
.stat strong{display:block;font-size:25px;margin-top:12px}
.blue{color:#2563eb}
.green{color:#15803d}
.red{color:#dc2626}
.orange{color:#c2410c}
.grid{
 display:grid;
 grid-template-columns:repeat(auto-fit,minmax(270px,1fr));
 gap:16px;
}
label{display:block;margin:12px 0 7px;color:#475569}
input[type=file],input[type=date],input[type=text]{
 width:100%;padding:12px;
 border:1px solid #cbd5e1;border-radius:8px;
 font-family:inherit;background:white;
}
.primary{background:#1d4ed8;color:white}
.success{background:#15803d;color:white}
.secondary{background:#e2e8f0;color:#1e293b}
.backup{background:#7c3aed;color:white}
.table-wrap{overflow:auto;max-height:650px}
table{width:100%;border-collapse:collapse;white-space:nowrap}
th,td{
 padding:12px 10px;border-bottom:1px solid #e8edf3;
 text-align:right;
}
th{background:#f1f5f9;position:sticky;top:0;z-index:2}
tr:hover td{background:#f8fafc}
.status{padding:5px 9px;border-radius:20px;font-size:11px}
.ok{background:#dcfce7;color:#166534}
.no{background:#fee2e2;color:#991b1b}
.unknown{background:#ffedd5;color:#9a3412}
.hidden{display:none!important}
.message{margin-top:12px;padding:12px;border-radius:8px}
.notice{background:#eff6ff;color:#1e40af}
.error{background:#fee2e2;color:#991b1b}
footer{text-align:center;color:#94a3b8;padding:25px}
@media(max-width:600px){
 header{padding:18px}
 header h1{font-size:17px}
 .container{padding:0 10px}
}
</style>
</head>

<body>

<header>
 <div>
  <h1>CRM دفتر خدمات قضایی</h1>
  <span>سامانه مدیریت و تطبیق اظهارنامه‌ها</span>
 </div>
 <div id="clock"></div>
</header>

<div class="container">

<div class="tabs">
 <button class="tab active" onclick="showTab('dashboard',this)">داشبورد</button>
 <button class="tab" onclick="showTab('upload',this)">بارگذاری فایل‌ها</button>
 <button class="tab" onclick="showTab('search',this)">جستجو و تطبیق</button>
 <button class="tab" onclick="showTab('history',this)">تاریخچه</button>
</div>

<section id="dashboard">

<h2>داشبورد مدیریتی</h2>

<div class="cards">
 <div class="stat">
  <small>کل ردیف‌های ورودی</small>
  <strong id="total">۰</strong>
 </div>
 <div class="stat">
  <small>اعتبار</small>
  <strong class="blue" id="credit">۰</strong>
 </div>
 <div class="stat">
  <small>وام</small>
  <strong class="blue" id="loan">۰</strong>
 </div>
 <div class="stat">
  <small>اشخاص ورودی</small>
  <strong id="people">۰</strong>
 </div>
 <div class="stat">
  <small>دارای کد رهگیری</small>
  <strong class="green" id="matched">۰</strong>
 </div>
 <div class="stat">
  <small>فاقد کد رهگیری</small>
  <strong class="red" id="unmatched">۰</strong>
 </div>
 <div class="stat">
  <small>فاقد سابقه در لیست ارسالی</small>
  <strong class="orange" id="extra">۰</strong>
 </div>
</div>

<div class="panel">
 <h2>آمار ماهانه فایل‌های ورودی</h2>
 <div class="table-wrap">
  <table>
   <thead>
    <tr>
     <th>تاریخ بارگذاری</th>
     <th>کل</th>
     <th>اعتبار</th>
     <th>وام</th>
    </tr>
   </thead>
   <tbody id="monthly"></tbody>
  </table>
 </div>
</div>

<div class="panel">
 <h2>آمار گزارش‌های خدمات قضایی</h2>
 <div id="judiciaryMonthly"></div>
</div>

<a href="/backup">
 <button class="backup">دریافت پشتیبان دیتابیس</button>
</a>

<div class="panel" style="margin-top:18px;border:1px solid #c7d2fe;background:#f8faff">
 <h2 style="color:#3730a3">بارگذاری دیتابیس قبلی</h2>
 <p>برای بازخوانی آرشیو قبلی، فایل پشتیبان دیتابیس با پسوند DB را انتخاب کنید. قبل از جایگزینی، از دیتابیس فعلی نسخه پشتیبان خودکار تهیه می‌شود.</p>
 <label for="databaseFile">انتخاب فایل دیتابیس</label>
 <input type="file" id="databaseFile" accept=".db,.sqlite,.sqlite3">
 <br><br>
 <button class="backup" onclick="restoreDatabase()">بارگذاری و بازیابی دیتابیس</button>
 <div id="databaseMsg"></div>
</div>

<div class="panel" style="margin-top:18px;border:1px solid #fecaca;background:#fffafa">
 <h2 style="color:#b91c1c">مدیریت آرشیو</h2>
 <p>پاک‌سازی، تمام فایل‌های معرفی اعتبار و وام و گزارش‌های خدمات قضایی را حذف می‌کند. قبل از حذف، نسخه پشتیبان خودکار ساخته می‌شود.</p>
 <button style="background:#b91c1c;color:white" onclick="resetArchive()">ریست و پاک‌سازی کامل آرشیو</button>
</div>

</section>


<section id="upload" class="hidden">

<div class="grid">

<div class="panel">
 <h2>۱. بارگذاری فایل ورودی</h2>
 <p>قالب جدید تارا: شیت «اعتبار» با ۸ ستون و شیت «وام» با ۸ ستون؛ اطلاعات بدهی و تاریخ معرفی هر ردیف نیز ذخیره می‌شود.</p>

 <label>تاریخ بارگذاری فایل</label>
 <input type="date" id="sourceDate">

 <label>انتخاب فایل اکسل</label>
 <input type="file" id="sourceFile" accept=".xlsx">

 <br><br>
 <button class="primary" onclick="uploadFile('source')">
 ثبت فایل ورودی
 </button>

 <div id="sourceMsg"></div>
</div>

<div class="panel">
 <h2>۲. بارگذاری گزارش خدمات قضایی</h2>
 <p>فایل تک‌شیتی پنج‌ستونی</p>

 <label>تاریخ گزارش</label>
 <input type="date" id="judiciaryDate">

 <label>انتخاب فایل اکسل</label>
 <input type="file" id="judiciaryFile" accept=".xlsx">

 <br><br>
 <button class="success" onclick="uploadFile('judiciary')">
 ثبت گزارش خدمات قضایی
 </button>

 <div id="judiciaryMsg"></div>
</div>

</div>

<div class="panel notice">
 مبنای تطبیق کد ملی است. تفکیک اعتبار و وام از فایل اول حفظ می‌شود.
</div>

</section>


<section id="search" class="hidden">

<div class="panel">

<h2>جستجو و تطبیق پرونده</h2>

<input
 type="text"
 id="query"
 placeholder="نام، کد ملی، شماره موبایل یا کد رهگیری..."
 oninput="scheduleSearch()"
>

<br><br>

<button class="secondary" onclick="clearSearch()">پاک کردن</button>

<a href="/export">
 <button class="success">خروجی Excel</button>
</a>

</div>

<div class="panel">

<div class="table-wrap">

<table>
<thead>
<tr>
<th>ردیف</th>
<th>دسته‌بندی</th>
<th>نام</th>
<th>موبایل</th>
<th>کد ملی</th>
<th>تاریخ معرفی</th>
<th>ردیف خدمات قضایی</th>
<th>کد رهگیری</th>
<th>تاریخ معرفی برای اظهارنامه</th>
<th>کد وام</th>
<th>حداکثر روز دیرکرد</th>
<th>اصل بدهی وام</th>
<th>کل بدهی وام</th>
<th>اصل اعتبار خرد</th>
<th>کل اعتبار خرد</th>
<th>اصل اعتبار ویژه</th>
<th>کل اعتبار ویژه</th>
<th>وضعیت</th>
<th>مغایرت</th>
</tr>
</thead>

<tbody id="results"></tbody>
</table>

</div>

<p id="resultCount"></p>

</div>

</section>


<section id="history" class="hidden">

<div class="panel">
 <h2>تاریخچه فایل‌های ورودی</h2>
 <div id="sourceHistory"></div>
</div>

<div class="panel">
 <h2>تاریخچه گزارش‌های خدمات قضایی</h2>
 <div id="judiciaryHistory"></div>
</div>

</section>

</div>

<footer>
 CRM دفتر خدمات قضایی
</footer>


<script>

const fa = n => Number(n||0).toLocaleString('fa-IR');

function showTab(id,btn){

 document.querySelectorAll('section').forEach(
  x=>x.classList.add('hidden')
 );

 document.getElementById(id).classList.remove('hidden');

 document.querySelectorAll('.tab').forEach(
  x=>x.classList.remove('active')
 );

 btn.classList.add('active');

 if(id==='dashboard') loadDashboard();
 if(id==='search') loadData();
 if(id==='history') loadHistory();
}


async function uploadFile(type){
 const source=type==='source';

 const fileInput=document.getElementById(
  source?'sourceFile':'judiciaryFile'
 );

 const dateInput=document.getElementById(
  source?'sourceDate':'judiciaryDate'
 );

 const msg=document.getElementById(
  source?'sourceMsg':'judiciaryMsg'
 );

 if(!fileInput.files.length){
  alert('لطفاً فایل اکسل را انتخاب کنید.');
  return;
 }

 const fd=new FormData();

 fd.append('file',fileInput.files[0]);
 fd.append('batch_date',dateInput.value);

 msg.innerHTML='در حال پردازش فایل؛ لطفاً پنجره را نبندید...';

 try{

  const response=await fetch(
   '/upload/'+type,
   {method:'POST',body:fd}
  );

  const data=await response.json();

  if(!response.ok){
   throw new Error(data.error||'خطا در ثبت فایل');
  }

  msg.innerHTML=
   '<div class="message notice">'+
   data.message+
   ' | تعداد ردیف فایل: '+fa(data.input_count||data.count)+
   ' | ثبت جدید: '+fa(data.count)+
   (source ? ' | اعتبار: '+fa(data.credit_count||0)+' | وام: '+fa(data.loan_count||0) : '')+
   ' | کد رهگیری تکراری ردشده: '+fa(data.duplicate_tracking||0)+
   (source ? ' | ردیف نامعتبر: '+fa(data.invalid) : ' | بدون کد رهگیری/نامعتبر: '+fa(data.invalid))+
   '</div>';

  fileInput.value='';

  loadDashboard();

 }catch(e){

  msg.innerHTML=
   '<div class="message error">'+e.message+'</div>';

 }

}


async function loadDashboard(){

 const response=await fetch('/api/dashboard');
 const d=await response.json();

 document.getElementById('total').textContent=fa(d.source_total);
 document.getElementById('credit').textContent=fa(d.credit);
 document.getElementById('loan').textContent=fa(d.loan);
 document.getElementById('people').textContent=fa(d.source_people);
 document.getElementById('matched').textContent=fa(d.with_tracking);
 document.getElementById('unmatched').textContent=
  fa(d.source_people-d.with_tracking);
 document.getElementById('extra').textContent=
  fa(d.unmatched_judiciary);

 document.getElementById('monthly').innerHTML=
  d.monthly.map(x=>`
   <tr>
    <td>${x.batch_date}</td>
    <td>${fa(x.total)}</td>
    <td>${fa(x.credit)}</td>
    <td>${fa(x.loan)}</td>
   </tr>
  `).join('');

 document.getElementById('judiciaryMonthly').innerHTML=
  d.judiciary_monthly.map(x=>`
   <div style="padding:10px;border-bottom:1px solid #eee">
    ${x.batch_date} : ${fa(x.total)} رکورد
   </div>
  `).join('') || 'اطلاعاتی ثبت نشده است.';

}


let currentPage = 1;
let currentTotal = 0;
let searchTimer = null;

async function loadData(page=1){
 currentPage = page;
 const q=document.getElementById('query').value;
 const response=await fetch('/api/data?q='+encodeURIComponent(q)+'&page='+page+'&per_page=100');
 const data=await response.json();
 if(!response.ok) throw new Error(data.error||'خطا در دریافت اطلاعات');
 const rows=data.rows||[];
 currentTotal=data.total||0;
 document.getElementById('results').innerHTML=rows.map((r,i)=>{
   const cls=r.status==='دارای کد رهگیری'?'ok':r.status==='ثبت‌شده بدون کد رهگیری'?'no':'unknown';
   const mismatches=[];
   if(r.name_mismatch) mismatches.push('نام');
   if(r.mobile_mismatch) mismatches.push('موبایل');
   return `<tr>
    <td>${fa((page-1)*100+i+1)}</td><td>${r.category||''}</td><td>${r.name||''}</td>
    <td>${r.mobile||''}</td><td>${r.national_id||''}</td><td>${r.source_date||''}</td>
    <td>${r.report_row||''}</td><td>${r.tracking||''}</td><td>${r.introduced_date||''}</td>
    <td>${r.loan_code||''}</td><td>${r.max_overdue_days||''}</td><td>${r.principal_debt||''}</td>
    <td>${r.total_debt||''}</td><td>${r.micro_principal||''}</td><td>${r.micro_total||''}</td>
    <td>${r.special_principal||''}</td><td>${r.special_total||''}</td>
    <td><span class="status ${cls}">${r.status||''}</span></td>
    <td>${mismatches.join('، ')||'ندارد'}</td></tr>`;
 }).join('');
 const pages=data.pages||0;
 document.getElementById('resultCount').innerHTML=
  `تعداد کل نتایج: ${fa(currentTotal)} | صفحه ${fa(page)} از ${fa(pages)} `+
  `<button class="secondary" ${page<=1?'disabled':''} onclick="loadData(${page-1})">قبلی</button> `+
  `<button class="secondary" ${page>=pages?'disabled':''} onclick="loadData(${page+1})">بعدی</button>`;
}

function scheduleSearch(){
 clearTimeout(searchTimer);
 searchTimer=setTimeout(()=>loadData(1),350);
}


function clearSearch(){

 document.getElementById('query').value='';
 loadData(1);

}


async function loadHistory(){

 const response=await fetch('/api/batches');
 const d=await response.json();

 function makeTable(rows){

  if(!rows.length){
   return 'هنوز فایلی بارگذاری نشده است.';
  }

  return `
  <div class="table-wrap">
  <table>
  <tr>
   <th>شناسه</th>
   <th>نام فایل</th>
   <th>تاریخ</th>
   <th>زمان ثبت</th>
   <th>تعداد رکورد</th>
  </tr>

  ${rows.map(x=>`
   <tr>
    <td>${fa(x.id)}</td>
    <td>${x.filename}</td>
    <td>${x.batch_date}</td>
    <td>${x.created_at}</td>
    <td>${fa(x.records)}</td>
   </tr>
  `).join('')}

  </table>
  </div>
  `;

 }

 document.getElementById('sourceHistory').innerHTML=
  makeTable(d.source);

 document.getElementById('judiciaryHistory').innerHTML=
  makeTable(d.judiciary);

}


async function restoreDatabase(){
 const input=document.getElementById('databaseFile');
 const msg=document.getElementById('databaseMsg');
 if(!input.files.length){alert('ابتدا فایل دیتابیس را انتخاب کنید.');return;}
 if(!confirm('آرشیو فعلی با دیتابیس انتخاب‌شده جایگزین می‌شود. قبل از جایگزینی، نسخه پشتیبان خودکار ساخته خواهد شد. ادامه می‌دهید؟')) return;
 const fd=new FormData(); fd.append('database',input.files[0]);
 msg.innerHTML='در حال بررسی سلامت دیتابیس و آماده‌سازی بازیابی...';
 try{
  const response=await fetch('/restore-database',{method:'POST',body:fd});
  const data=await response.json();
  if(!response.ok) throw new Error(data.error||'بازیابی دیتابیس ناموفق بود.');
  msg.innerHTML='<div class="message notice">'+data.message+' | رکوردهای ورودی: '+fa(data.source_count)+' | خدمات قضایی: '+fa(data.judiciary_count)+(data.backup?' | پشتیبان قبلی: '+data.backup:'')+'</div>';
  input.value='';
  await loadDashboard(); await loadHistory(); await loadData(1);
 }catch(e){msg.innerHTML='<div class="message error">'+e.message+'</div>';}
}

async function resetArchive(){
 if(!confirm('تمام آرشیو پاک می‌شود و ابتدا نسخه پشتیبان ساخته خواهد شد. ادامه می‌دهید؟')) return;
 const phrase=prompt('برای تأیید نهایی دقیقاً عبارت زیر را وارد کنید:\nحذف کامل آرشیو');
 if(phrase!=='حذف کامل آرشیو'){alert('عبارت تأیید صحیح نیست؛ آرشیو پاک نشد.');return;}
 const response=await fetch('/reset',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({confirmation:phrase})});
 const data=await response.json();
 if(!response.ok){alert(data.error||'خطا در پاک‌سازی');return;}
 alert(data.message+'\nپشتیبان: '+data.backup);
 await loadDashboard(); await loadHistory(); await loadData();
}

document.getElementById('sourceDate').value=
 new Date().toISOString().slice(0,10);

document.getElementById('judiciaryDate').value=
 new Date().toISOString().slice(0,10);

document.getElementById('clock').textContent=
 new Date().toLocaleDateString('fa-IR');

loadDashboard();

</script>

</body>
</html>
"""


@app.route("/")
def home():
    return render_template_string(HTML)


# =========================================================
# اجرای برنامه
# =========================================================

if __name__ == "__main__":

    init_db()

    print("=" * 50)
    print("CRM دفتر خدمات قضایی آماده اجراست.")
    print("آدرس: http://127.0.0.1:5000")
    print("=" * 50)

    app.run(
        host="127.0.0.1",
        port=5000,
        debug=False,
        threaded=True
    )
