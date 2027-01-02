from datetime import datetime, date, timedelta, timezone
import calendar
import hashlib
import json
import os
import shutil
import subprocess
import tarfile
import sys
from io import BytesIO
from PIL import Image, ImageOps, ImageFilter
import cv2
import numpy as np
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from flask import Flask, render_template, request, redirect, url_for, flash, jsonify, session, send_file
from supabase_client import supabase
from utils import auto_generate_license, is_active, calc_tuition, format_money, build_month_codes
import re
import unicodedata
import uuid
from pathlib import Path
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash



app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "change-this-secret")
BASE_DIR = Path(__file__).resolve().parent
STUDENT_PHOTO_DIR = BASE_DIR / "static" / "student_photos"
STUDENT_PHOTO_DIR.mkdir(parents=True, exist_ok=True)

ALLOWED_PHOTO_EXTENSIONS = {"jpg", "jpeg", "png", "webp"}
SUPABASE_URL = os.environ.get(
    "SUPABASE_URL",
    "https://hbmqqvrhjnhxgrxvlthm.supabase.co"
)


STUDENT_PHOTO_BUCKET = "student-photos"
CLUB_ASSET_BUCKET = "system-assets"
BELT_IMAGE_BUCKET = "belt"
ADMIN_USER_TABLE = "admin_users"


def get_belt_image_url_web(belt_name):
    """
    Chuyển cấp đai hiện tại thành URL hình trong Supabase Storage.

    Ví dụ:
    Cấp 7  -> belt/cap-7.png
    1 Đẳng -> belt/dang-1.png
    """

    belt_name = str(belt_name or "").strip()

    if not belt_name:
        return ""

    normalized = remove_accents(belt_name).lower()
    normalized = re.sub(r"\s+", " ", normalized).strip()

    file_name = ""

    # Cấp 10 đến Cấp 1
    cap_match = re.fullmatch(r"cap\s*(\d+)", normalized)

    if cap_match:
        belt_number = int(cap_match.group(1))

        if 1 <= belt_number <= 10:
            file_name = f"cap-{belt_number}.png"

    # 1 Đẳng, 2 Đẳng...
    if not file_name:
        dang_match = re.fullmatch(r"(\d+)\s*dang", normalized)

        if dang_match:
            belt_number = int(dang_match.group(1))

            if 1 <= belt_number <= 10:
                file_name = f"dang-{belt_number}.png"

    # Dự phòng nếu dữ liệu được nhập dạng "Đẳng 1"
    if not file_name:
        dang_reverse_match = re.fullmatch(r"dang\s*(\d+)", normalized)

        if dang_reverse_match:
            belt_number = int(dang_reverse_match.group(1))

            if 1 <= belt_number <= 10:
                file_name = f"dang-{belt_number}.png"

    if not file_name:
        return ""

    return (
        f"{SUPABASE_URL}/storage/v1/object/public/"
        f"{BELT_IMAGE_BUCKET}/{file_name}"
    )

DEFAULT_APP_SETTINGS = {
    "header": {
        "club_small_title": "CÂU LẠC BỘ TAEKWONDO",
        "club_name": "HOA HƯỚNG DƯƠNG",
        "logo_url": "https://hbmqqvrhjnhxgrxvlthm.supabase.co/storage/v1/object/public/system-assets/logo.png"
    },
    "fees": {
        "tuition_fee": 500000,
        "exam_fee": 300000,
        "dan_fees": {
            "1 Đẳng": 950000,
            "2 Đẳng": 650000,
            "3 Đẳng": 800000,
            "4 Đẳng": 1250000,
            "5 Đẳng": 1500000,
            "6 Đẳng": 2000000
        }
    },
    "exam": {
        "exam_number_prefix": "{cap}_"
    },
    "class_options": {
        "classrooms": [
            "2 - 4 - 6",
            "3 - 5 - 7",
            "T7 - CN",
            "Hẹn hò"
        ],
        "timeclasses": [
            "Ca 1",
            "Ca 2"
        ],
        "clubs": [
            "CLB Hoa Hướng Dương Diên Hồng (CLB_00104)",
            "CLB Hoa Hướng Dương Bến Thành (CLB_00019)"
        ]
    },

    "club_info": {
        "intro_title": "CLB Taekwondo Sunflower - Hoa Hướng Dương Diên Hồng",
        "intro_subtitle": "Sunflower Taekwondo Club",
        "intro_content": (
            "CLB Taekwondo Sunflower, còn được biết đến với tên CLB Taekwondo Hoa Hướng Dương, "
            "là môi trường tập luyện Taekwondo dành cho võ sinh nhiều lứa tuổi. Hiện nay cơ sở Q10 "
            "hoạt động với tên CLB Hoa Hướng Dương - Diên Hồng, định hướng đào tạo võ sinh theo tinh thần "
            "kỷ luật, tự tin, lễ phép và phát triển thể chất toàn diện.\n\n"
            "CLB chú trọng nền tảng kỹ thuật căn bản, rèn luyện thể lực, tác phong võ đạo, đồng thời tạo điều kiện "
            "cho võ sinh tham gia thi nâng cấp đai, biểu diễn, giao lưu và các hoạt động phong trào phù hợp."
        ),

        "head_coach": {
            "name": "Nguyễn Thiên Phụng",
            "role": "HLV Trưởng",
            "phone": "",
            "qualification": "",
            "photo_url": "",
            "description": (
                "Nguyễn Thiên Phụng là VĐV Taekwondo Poomsae Việt Nam, nhiều năm thi đấu đỉnh cao "
                "và đạt nhiều thành tích nổi bật trong nước cũng như quốc tế. Hiện tại phụ trách định hướng "
                "chuyên môn chung, xây dựng chương trình huấn luyện, theo dõi chất lượng đào tạo và phát triển "
                "phong trào của CLB Hoa Hướng Dương - Diên Hồng."
            )
        },

        "registrar": {
            "name": "Đang cập nhật",
            "role": "Người ghi danh",
            "phone": "",
            "photo_url": "",
            "description": (
                "Phụ trách tư vấn, tiếp nhận thông tin đăng ký, hỗ trợ phụ huynh và võ sinh "
                "trong quá trình ghi danh, đóng học phí và theo dõi lịch học tại CLB."
            )
        },

        "coaches": [
            {
                "group": "246",
                "group_title": "HLV lớp 2-4-6",
                "group_subtitle": "Lớp buổi chiều",
                "name": "Nguyễn Hoàng Long",
                "role": "Phụ Trách HLV",
                "phone": "",
                "qualification": "",
                "photo_url": ""
            },
            {
                "group": "246",
                "group_title": "HLV lớp 2-4-6",
                "group_subtitle": "Lớp buổi chiều",
                "name": "Nguyễn Duy Thông",
                "role": "Trợ giảng",
                "phone": "",
                "qualification": "",
                "photo_url": ""
            },
            {
                "group": "357",
                "group_title": "HLV lớp 3-5-7",
                "group_subtitle": "Lớp chính trong tuần",
                "name": "Nông Thạch Khiêm",
                "role": "Phụ Trách HLV",
                "phone": "",
                "qualification": "",
                "photo_url": ""
            },
            {
                "group": "357",
                "group_title": "HLV lớp 3-5-7",
                "group_subtitle": "Lớp chính trong tuần",
                "name": "Nguyễn Trung Hiếu",
                "role": "Phụ Trách HLV",
                "phone": "",
                "qualification": "",
                "photo_url": ""
            },
            {
                "group": "357",
                "group_title": "HLV lớp 3-5-7",
                "group_subtitle": "Lớp chính trong tuần",
                "name": "Trần Ngọc Hà",
                "role": "Trợ giảng",
                "phone": "",
                "qualification": "",
                "photo_url": ""
            },
            {
                "group": "weekend",
                "group_title": "HLV lớp sáng & cuối tuần",
                "group_subtitle": "Thứ 7, Chủ nhật và lớp sáng",
                "name": "Nguyễn Lê Cường",
                "role": "Phụ Trách HLV",
                "phone": "",
                "qualification": "",
                "photo_url": ""
            }
        ],

        "regular_schedules": [
            {"title": "Lớp 2-4-6", "time": "18:00 - 19:30 và 19:30 - 21:00"},
            {"title": "Lớp 3-5-7", "time": "18:00 - 19:30 và 19:30 - 21:00"},
            {"title": "Lớp Thứ 7 và Chủ nhật", "time": "8:30 - 10:30"}
        ],

        "summer_schedules": [
            {"title": "Lớp hè", "time": "Từ đầu tháng 6 đến cuối tháng 8"},
            {"title": "Sáng 2-4-6 hoặc 3-5-7", "time": "8:00 - 9:30 và 9:30 - 11:00"}
        ],

        "fees_info": {
            "monthly_fee": "500.000đ",
            "three_month_discount": "Giảm 10%",
            "six_month_bonus": "Tặng 1 tháng miễn phí",
            "family_discount": "Giảm thêm 10% nếu đóng chung",
            "uniform_fee": "420.000đ / bộ",
            "exam_fee": "300.000đ / lần",
            "exam_notes": [
                "3 tháng CLB sẽ tổ chức thi nâng cấp đai 1 lần.",
                "Võ sinh cần đảm bảo thời gian tập luyện và chuyên môn, được HLV phụ trách xác nhận trước khi thi.",
                "Võ sinh mới thi lần đầu đóng thêm 20.000đ một lần duy nhất để Liên đoàn Taekwondo Việt Nam cấp mã, phục vụ hoạt động quản lý chung và đảm bảo quyền lợi trong quá trình tập luyện."
            ]
        }
    },

    "profile": {
        "owner": "Nguyễn Thiên Phụng",
        "phone_zalo": "0989 03 04 93",
        "email": "nhoctotokute93@gmail.com",
        "role": "VĐV Taekwondo Poomsae Việt Nam",
        "system_name": "Hệ thống quản lý hội viên CLB Taekwondo"
    },
}


def merge_settings(defaults, saved):
    result = {}

    for key, value in defaults.items():
        if isinstance(value, dict):
            result[key] = merge_settings(value, (saved or {}).get(key, {}))
        else:
            result[key] = (saved or {}).get(key, value)

    return result


def load_app_settings():
    """
    Đọc setup hệ thống từ Supabase.
    Nếu Supabase chưa có dữ liệu thì tự tạo từ DEFAULT_APP_SETTINGS.
    """
    try:
        rows = supabase.table(APP_SETTINGS_TABLE) \
            .select("key,value") \
            .execute().data or []

        if not rows:
            save_app_settings(DEFAULT_APP_SETTINGS)
            return DEFAULT_APP_SETTINGS.copy()

        saved = {}

        for row in rows:
            key = str(row.get("key") or "").strip()
            value = row.get("value") or {}

            if key:
                saved[key] = value

        return merge_settings(DEFAULT_APP_SETTINGS, saved)

    except Exception as e:
        print("[LOAD APP SETTINGS SUPABASE ERROR]", e)

        # Dự phòng nếu Supabase lỗi thì vẫn cho app chạy bằng mặc định
        return DEFAULT_APP_SETTINGS.copy()


def save_app_settings(settings):
    """
    Lưu setup hệ thống lên Supabase.
    Mỗi nhóm setup là 1 dòng:
    header, fees, exam, class_options, club_info, profile...
    """
    try:
        now_iso = datetime.now(timezone.utc).isoformat()

        for key, value in settings.items():
            payload = {
                "key": key,
                "value": value,
                "updated_at": now_iso,
            }

            existing = supabase.table(APP_SETTINGS_TABLE) \
                .select("key") \
                .eq("key", key) \
                .limit(1) \
                .execute().data or []

            if existing:
                supabase.table(APP_SETTINGS_TABLE) \
                    .update(payload) \
                    .eq("key", key) \
                    .execute()
            else:
                supabase.table(APP_SETTINGS_TABLE) \
                    .insert(payload) \
                    .execute()

    except Exception as e:
        print("[SAVE APP SETTINGS SUPABASE ERROR]", e)
        raise e


def money_to_int_web(v):
    return int(str(v or "0")
        .replace("đ", "")
        .replace("Đ", "")
        .replace(".", "")
        .replace(",", "")
        .replace(" ", "")
        .strip() or 0)


def get_app_setting(path, default=None):
    data = load_app_settings()
    cur = data

    for part in str(path).split("."):
        if not isinstance(cur, dict):
            return default
        cur = cur.get(part)

    return default if cur is None else cur


def get_app_setting_int(path, default=0):
    try:
        return int(get_app_setting(path, default) or default)
    except:
        return default

def clean_transfer_note_no_accent(text):
    text = str(text or "").strip()

    # Bỏ dấu tiếng Việt
    text = remove_accents(text)

    # Chỉ giữ ký tự an toàn cho nội dung chuyển khoản
    text = re.sub(r"[^A-Za-z0-9\s_\-\.]", "", text)

    # Gom khoảng trắng
    text = re.sub(r"\s+", " ", text).strip()

    return text


def build_transfer_note(template, student):
    template = str(template or "").strip()

    if not template:
        template = "{student_name}"

    student = student or {}

    note = (
        template
        .replace("{student_name}", str(student.get("name") or "").strip())
        .replace("{student_license}", str(student.get("license") or "").strip())
        .replace("{ma_hv}", str(student.get("license") or "").strip())
    ).strip()

    return clean_transfer_note_no_accent(note)


def build_vietqr_url(payment_info, student=None, amount=None):
    payment_info = payment_info or {}

    bank_code = str(payment_info.get("bank_code") or "").strip()
    account_number = str(payment_info.get("account_number") or "").strip()
    account_name = str(payment_info.get("account_name") or "").strip()
    note = build_transfer_note(payment_info.get("transfer_note"), student or {})

    if not bank_code or not account_number:
        return ""

    params = []

    if amount:
        try:
            amount_int = int(amount or 0)
            if amount_int > 0:
                params.append(f"amount={amount_int}")
        except:
            pass

    if note:
        params.append(f"addInfo={note}")

    if account_name:
        params.append(f"accountName={account_name}")

    query = "&".join(params)

    if query:
        return f"https://img.vietqr.io/image/{bank_code}-{account_number}-compact2.png?{query}"

    return f"https://img.vietqr.io/image/{bank_code}-{account_number}-compact2.png"

# =========================
# ADMIN LOGIN - BỘ QUẢN LÝ
# =========================
def normalize_admin_login_name(value):
    """
    Chuẩn hóa username hoặc email Admin.
    """
    return str(value or "").strip().lower()


def verify_admin_login_web(login_name, password):
    """
    Đăng nhập Admin bằng username hoặc email.

    Hỗ trợ:
    1. Werkzeug password hash.
    2. Plaintext cũ.

    Nếu plaintext đúng:
    tự chuyển sang Werkzeug hash.
    """

    login_name = normalize_admin_login_name(
        login_name
    )

    password = str(
        password or ""
    )

    if not login_name or not password:
        return None

    try:
        # ==========================================
        # LẤY ADMIN QUA RPC
        # Không đọc trực tiếp admin_users vì RLS
        # ==========================================
        response = (
            supabase.rpc(
                "get_admin_login_user",
                {
                    "login_name": login_name
                }
            )
            .execute()
        )

        rows = response.data or []



        if not rows:
            return None

        admin_user = rows[0]

        stored_password = str(
            admin_user.get("password_hash")
            or ""
        )

        if not stored_password:

            return None

        password_ok = False
        password_is_plaintext = False

        # ==========================================
        # CÁCH 1
        # THỬ HASH WERKZEUG
        # ==========================================
        try:
            password_ok = check_password_hash(
                stored_password,
                password
            )

        except Exception:
            password_ok = False

        # ==========================================
        # CÁCH 2
        # PASSWORD PLAINTEXT CŨ
        # ==========================================
        if not password_ok:

            if stored_password == password:
                password_ok = True
                password_is_plaintext = True



        if not password_ok:
            return None

        # ==========================================
        # PLAINTEXT ĐÚNG
        # -> TỰ CHUYỂN SANG HASH
        # ==========================================
        if password_is_plaintext:

            try:
                new_password_hash = (
                    generate_password_hash(
                        password
                    )
                )

                (
                    supabase.rpc(
                        "update_admin_password_hash",
                        {
                            "admin_user_id":
                                admin_user.get("id"),

                            "new_password_hash":
                                new_password_hash,
                        }
                    )
                    .execute()
                )

                print(
                    "[ADMIN PASSWORD MIGRATED TO HASH]",
                    admin_user.get("username")
                    or admin_user.get("email")
                )

            except Exception as migrate_error:

                # Không chặn login nếu chỉ lỗi migrate
                print(
                    "[ADMIN PASSWORD MIGRATION ERROR]",
                    repr(migrate_error)
                )

        return admin_user

    except Exception as e:

        return None


def admin_user_is_active(admin_user):
    """
    Chỉ cho đăng nhập khi active = true.
    """

    if not admin_user:
        return False

    active = admin_user.get("active")

    if isinstance(active, bool):
        return active

    active_text = remove_accents(
        str(active or "")
    ).strip().lower()

    return active_text in {
        "true",
        "1",
        "yes",
        "co",
    }


def update_admin_last_login(admin_id):
    """
    Cập nhật thời gian đăng nhập thông qua RPC,
    tránh bị RLS chặn.
    """

    admin_id = str(admin_id or "").strip()

    if not admin_id:
        return

    try:
        (
            supabase.rpc(
                "set_admin_last_login",
                {
                    "admin_user_id": admin_id
                }
            )
            .execute()
        )

    except Exception as e:
        print(
            "[UPDATE ADMIN LAST LOGIN ERROR]",
            repr(e)
        )

ADMIN_PUBLIC_ENDPOINTS = {
    "member_lookup",
    "admin_login",
    "static",
    "index",
    "favicon",

    # Các route học viên để không bị khóa bởi admin login
    "student_login",
    "student_logout",
    "student_portal_home",
    "student_portal_notifications",
    "student_portal_attendance_month",
    "student_portal_notification_detail",
    "student_portal_info",
    "student_portal_club_info",
    "student_portal_fees",
    "student_portal_exams",
    "student_portal_activities",
    "student_portal_settings",

    "coach_login",
    "coach_logout",
    "coach_exam",
    "coach_dan",
    "coach_exam_update_status",
}

ADMIN_PUBLIC_PATH_PREFIXES = (
    "/static/",
    "/student-login",
    "/student-logout",
    "/student-portal",
    "/coach-login",
    "/coach-logout",
    "/coach/",
)

def get_default_payment_settings():
    return {
        "id": "club_payment",
        "account_name": "",
        "account_number": "",
        "bank_code": "ACB",
        "bank_name": "ACB",
        "transfer_note": "{student_name}",
    }


def get_payment_settings():
    try:
        rows = supabase.table(PAYMENT_SETTINGS_TABLE) \
            .select("*") \
            .eq("id", "club_payment") \
            .limit(1) \
            .execute().data or []

        if rows:
            data = rows[0]
        else:
            data = get_default_payment_settings()

            supabase.table(PAYMENT_SETTINGS_TABLE) \
                .insert(data) \
                .execute()

        default_data = get_default_payment_settings()

        for key, value in default_data.items():
            if not data.get(key):
                data[key] = value

        return data

    except Exception as e:
        print("[GET PAYMENT SETTINGS ERROR]", e)
        return get_default_payment_settings()


def save_payment_settings(form):
    bank_code = str(form.get("bank_code") or "").strip()

    bank_map = {
        "VCB": "Vietcombank",
        "TCB": "Techcombank",
        "MB": "MB Bank",
        "ACB": "ACB",
        "BIDV": "BIDV",
        "VTB": "VietinBank",
        "VPB": "VPBank",
        "TPB": "TPBank",
        "VIB": "VIB",
        "OCB": "OCB",
        "STB": "Sacombank",
        "HDB": "HDBank",
        "SHB": "SHB",
        "EIB": "Eximbank",
        "MSB": "MSB",
        "BAB": "Bac A Bank",
        "SEAB": "SeABank",
        "LPB": "LPBank",
        "VAB": "VietABank",
        "ABB": "ABBank",
        "NAB": "Nam A Bank",
        "PGB": "PGBank",
        "PVCB": "PVcomBank",
    }

    payload = {
        "id": "club_payment",
        "account_name": str(form.get("account_name") or "").strip(),
        "account_number": str(form.get("account_number") or "").strip(),
        "bank_code": bank_code,
        "bank_name": bank_map.get(bank_code, bank_code),
        "transfer_note": str(form.get("transfer_note") or "{student_name}").strip() or "{student_name}",
        "updated_at": datetime.now(timezone.utc).isoformat(),
    }

    existing = supabase.table(PAYMENT_SETTINGS_TABLE) \
        .select("id") \
        .eq("id", "club_payment") \
        .limit(1) \
        .execute().data or []

    if existing:
        supabase.table(PAYMENT_SETTINGS_TABLE) \
            .update(payload) \
            .eq("id", "club_payment") \
            .execute()
    else:
        supabase.table(PAYMENT_SETTINGS_TABLE) \
            .insert(payload) \
            .execute()

    return payload


def is_admin_logged_in():
    return session.get("admin_logged_in") is True


def is_safe_next_url(next_url):
    next_url = str(next_url or "").strip()

    if not next_url.startswith("/"):
        return False

    if next_url.startswith("//"):
        return False

    # Không cho quay lại các đường dẫn đăng nhập Admin cũ/sai.
    invalid_admin_login_paths = {
        "/admin/login",
        "/admin_login",
        "/admin-login",
    }

    clean_path = next_url.split("?", 1)[0].rstrip("/") or "/"

    if clean_path in invalid_admin_login_paths:
        return False

    return True

def back_to_current_page(default_endpoint):
    """
    Quay lại đúng trang vừa thao tác.
    Dùng cho xóa/sửa để không bị nhảy về trang 1.
    """
    next_url = request.form.get("next") or request.referrer or url_for(default_endpoint)
    next_url = str(next_url or "").strip()

    # Chỉ cho redirect nội bộ, tránh redirect ra link ngoài
    if next_url.startswith(request.host_url):
        next_url = next_url.replace(request.host_url.rstrip("/"), "", 1)

    if not is_safe_next_url(next_url):
        next_url = url_for(default_endpoint)

    return redirect(next_url)

@app.before_request
def require_admin_login_for_management_pages():
    path = request.path or "/"

    # Tương thích với đường dẫn Admin cũ.
    # Không cho /admin/login trở thành biến next rồi gây lỗi 404.
    if path in {"/admin/login", "/admin_login"}:
        if is_admin_logged_in():
            return redirect(url_for("students"))

        return redirect(url_for("admin_login"))

    # Cho phép các endpoint public
    if request.endpoint in ADMIN_PUBLIC_ENDPOINTS:
        return None

    # Kiosk có xác thực thiết bị riêng, không cấp phiên Coach/Admin.
    if path in {"/attendance-app", "/attendance-app/activate", "/attendance-app/data", "/attendance-app/save"}:
        return None

    # Cho phép static và bộ học viên
    if any(path.startswith(prefix) for prefix in ADMIN_PUBLIC_PATH_PREFIXES):
        return None

    # Cho phép trang đăng nhập admin
    if path == "/admin-login":
        return None

    # Nếu admin đã đăng nhập thì cho qua
    if is_admin_logged_in():
        return None

    # Chưa đăng nhập thì chuyển về login admin
    return redirect(url_for("admin_login", next=path))


@app.route("/admin-login", methods=["GET", "POST"])
def admin_login():
    if is_admin_logged_in():
        next_url = (
            request.args.get("next")
            or url_for("students")
        )

        if not is_safe_next_url(next_url):
            next_url = url_for("students")

        return redirect(next_url)

    if request.method == "POST":
        login_name = normalize_admin_login_name(
            request.form.get("login_name")
            or request.form.get("email")
            or request.form.get("username")
        )

        password = str(
            request.form.get("password")
            or ""
        )

        remember = (
            request.form.get("remember") == "on"
        )

        next_url = (
            request.form.get("next")
            or url_for("students")
        )

        if not is_safe_next_url(next_url):
            next_url = url_for("students")

        if not login_name or not password:
            flash(
                "Cần nhập đầy đủ tên đăng nhập hoặc email và mật khẩu.",
                "danger"
            )

            return redirect(
                url_for(
                    "admin_login",
                    next=next_url
                )
            )

        admin_user = verify_admin_login_web(
            login_name,
            password
        )

        if not admin_user:
            flash(
                "Tên đăng nhập, email hoặc mật khẩu chưa đúng.",
                "danger"
            )

            return redirect(
                url_for(
                    "admin_login",
                    next=next_url
                )
            )

        if not admin_user_is_active(admin_user):
            flash(
                "Tài khoản này đang bị tạm khóa. "
                "Vui lòng liên hệ chủ hệ thống.",
                "danger"
            )

            return redirect(
                url_for(
                    "admin_login",
                    next=next_url
                )
            )

        session["admin_logged_in"] = True

        session["admin_id"] = str(
            admin_user.get("id")
            or ""
        )

        session["admin_login_name"] = str(
            admin_user.get("username")
            or ""
        )

        session["admin_username"] = str(
            admin_user.get("full_name")
            or admin_user.get("username")
            or admin_user.get("email")
            or "Quản trị viên"
        )

        session["admin_role"] = str(
            admin_user.get("role")
            or "admin"
        )

        session.permanent = remember

        update_admin_last_login(
            admin_user.get("id")
        )

        flash(
            "Đăng nhập quản trị thành công.",
            "success"
        )

        return redirect(next_url)

    next_url = (
        request.args.get("next")
        or url_for("students")
    )

    if not is_safe_next_url(next_url):
        next_url = url_for("students")

    return render_template(
        "admin_login.html",
        next_url=next_url
    )


@app.get("/admin-logout")
def admin_logout():
    session.pop("admin_logged_in", None)
    session.pop("admin_id", None)
    session.pop("admin_email", None)
    session.pop("admin_login_name", None)
    session.pop("admin_username", None)
    session.pop("admin_role", None)

    session.pop("restore_unlocked", None)
    session.pop("restore_unlocked_until", None)

    flash(
        "Đã đăng xuất tài khoản quản trị.",
        "success"
    )

    return redirect(
        url_for("admin_login")
    )

# =========================================================
# BACKUP & RESTORE CENTER - GIAI ĐOẠN 1
# - Mật khẩu riêng cho khu vực phục hồi
# - Khóa 15 phút sau 5 lần sai
# - Phiên xác thực có hiệu lực 10 phút
# - Hiển thị 3 bản backup mới nhất từ Google Drive
# =========================================================

BACKUP_REMOTE_DIR = os.environ.get(
    "BACKUP_REMOTE_DIR",
    "gdrive_new:VPS-Backup-PhungTKD"
)

BACKUP_FILE_PATTERN = os.environ.get(
    "BACKUP_FILE_PATTERN",
    "phungtkdsystem_full_*.tar.gz"
)

RESTORE_AUTH_MINUTES = 10
RESTORE_MAX_FAILED_ATTEMPTS = 5
RESTORE_LOCK_MINUTES = 15


def parse_iso_datetime_web(value):
    """
    Chuyển chuỗi thời gian Supabase/rclone thành datetime có timezone.
    """
    raw = str(value or "").strip()

    if not raw:
        return None

    try:
        return datetime.fromisoformat(
            raw.replace("Z", "+00:00")
        )
    except Exception:
        return None


def datetime_to_vietnam_web(value):
    """
    Chuyển datetime về giờ Việt Nam.
    """
    dt = value

    if isinstance(value, str):
        dt = parse_iso_datetime_web(value)

    if not dt:
        return None

    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)

    vietnam_tz = timezone(timedelta(hours=7))
    return dt.astimezone(vietnam_tz)


def format_file_size_web(size_bytes):
    """
    Đổi byte thành KB, MB, GB.
    """
    try:
        size = int(size_bytes or 0)
    except Exception:
        size = 0

    units = ["B", "KB", "MB", "GB", "TB"]
    value = float(size)
    unit_index = 0

    while value >= 1024 and unit_index < len(units) - 1:
        value /= 1024
        unit_index += 1

    if unit_index == 0:
        return f"{int(value)} {units[unit_index]}"

    return f"{value:.2f} {units[unit_index]}"

def sha256_file(file_path):
    """
    Tính mã SHA-256 của một file.
    Dùng để kiểm tra chính xác file backup
    có khác file hiện tại hay không.
    """
    file_path = Path(file_path)

    if not file_path.is_file():
        raise FileNotFoundError(
            f"Không tìm thấy file để tính checksum: {file_path}"
        )

    digest = hashlib.sha256()

    with file_path.open("rb") as file:
        for chunk in iter(
            lambda: file.read(1024 * 1024),
            b"",
        ):
            digest.update(chunk)

    return digest.hexdigest()

def get_restore_security_row():
    """
    Lấy dòng cấu hình bảo mật phục hồi.
    Hệ thống chỉ sử dụng dòng đầu tiên.
    """
    try:
        rows = (
            supabase.table(RESTORE_SECURITY_TABLE)
            .select("*")
            .order("id")
            .limit(1)
            .execute()
            .data
            or []
        )

        return rows[0] if rows else None

    except Exception as e:
        print("[GET RESTORE SECURITY ERROR]", repr(e))
        return None


def restore_password_has_been_created():
    row = get_restore_security_row()

    return bool(
        row
        and str(row.get("password_hash") or "").strip()
    )


def is_restore_area_unlocked():
    """
    Kiểm tra phiên xác thực khu vực phục hồi còn hiệu lực hay không.
    """
    if session.get("restore_unlocked") is not True:
        return False

    expires_raw = session.get("restore_unlocked_until")
    expires_at = parse_iso_datetime_web(expires_raw)

    if not expires_at:
        session.pop("restore_unlocked", None)
        session.pop("restore_unlocked_until", None)
        return False

    now_utc = datetime.now(timezone.utc)

    if expires_at <= now_utc:
        session.pop("restore_unlocked", None)
        session.pop("restore_unlocked_until", None)
        return False

    return True


def unlock_restore_area():
    expires_at = (
        datetime.now(timezone.utc)
        + timedelta(minutes=RESTORE_AUTH_MINUTES)
    )

    session["restore_unlocked"] = True
    session["restore_unlocked_until"] = expires_at.isoformat()


def lock_restore_area():
    session.pop("restore_unlocked", None)
    session.pop("restore_unlocked_until", None)


def get_restore_lock_status(security_row):
    """
    Trả về:
    {
        "locked": True/False,
        "locked_until": datetime hoặc None,
        "remaining_seconds": số giây
    }
    """
    locked_until = parse_iso_datetime_web(
        (security_row or {}).get("locked_until")
    )

    if not locked_until:
        return {
            "locked": False,
            "locked_until": None,
            "remaining_seconds": 0,
        }

    now_utc = datetime.now(timezone.utc)

    if locked_until <= now_utc:
        return {
            "locked": False,
            "locked_until": None,
            "remaining_seconds": 0,
        }

    remaining_seconds = int(
        (locked_until - now_utc).total_seconds()
    )

    return {
        "locked": True,
        "locked_until": locked_until,
        "remaining_seconds": max(remaining_seconds, 0),
    }


def reset_restore_failed_attempts(security_id):
    try:
        (
            supabase.table(RESTORE_SECURITY_TABLE)
            .update({
                "failed_attempts": 0,
                "locked_until": None,
                "updated_at": datetime.now(timezone.utc).isoformat(),
            })
            .eq("id", security_id)
            .execute()
        )
    except Exception as e:
        print("[RESET RESTORE ATTEMPTS ERROR]", repr(e))


def register_restore_failed_attempt(security_row):
    """
    Tăng số lần sai.
    Đủ 5 lần sẽ khóa 15 phút.
    """
    security_id = security_row.get("id")

    try:
        failed_attempts = int(
            security_row.get("failed_attempts") or 0
        )
    except Exception:
        failed_attempts = 0

    failed_attempts += 1
    locked_until = None

    if failed_attempts >= RESTORE_MAX_FAILED_ATTEMPTS:
        locked_until = (
            datetime.now(timezone.utc)
            + timedelta(minutes=RESTORE_LOCK_MINUTES)
        ).isoformat()

    payload = {
        "failed_attempts": failed_attempts,
        "locked_until": locked_until,
        "updated_at": datetime.now(timezone.utc).isoformat(),
    }

    try:
        (
            supabase.table(RESTORE_SECURITY_TABLE)
            .update(payload)
            .eq("id", security_id)
            .execute()
        )
    except Exception as e:
        print("[REGISTER RESTORE FAILURE ERROR]", repr(e))

    return {
        "failed_attempts": failed_attempts,
        "locked_until": locked_until,
    }


def log_restore_history(
    action_type,
    status,
    backup_file=None,
    selected_items=None,
    restore_mode=None,
    error_message=None,
):
    """
    Ghi lịch sử truy cập/thao tác khu vực phục hồi.
    """
    payload = {
        "backup_file": backup_file,
        "action_type": str(action_type or "").strip(),
        "selected_items": selected_items or {},
        "restore_mode": restore_mode,
        "status": str(status or "pending").strip(),
        "error_message": error_message,
        "admin_name": session.get(
            "admin_username",
            "Quản trị viên"
        ),
        "created_at": datetime.now(timezone.utc).isoformat(),
    }

    if status in ["success", "failed", "blocked"]:
        payload["completed_at"] = (
            datetime.now(timezone.utc).isoformat()
        )

    try:
        (
            supabase.table(RESTORE_HISTORY_TABLE)
            .insert(payload)
            .execute()
        )
    except Exception as e:
        print("[RESTORE HISTORY LOG ERROR]", repr(e))


def list_google_drive_backups(limit=3):
    """
    Liệt kê backup bằng rclone lsjson.

    Chỉ đọc file có tên:
    phungtkdsystem_full_*.tar.gz
    """
    command = [
        "rclone",
        "lsjson",
        BACKUP_REMOTE_DIR,
        "--files-only",
        "--include",
        BACKUP_FILE_PATTERN,
    ]

    try:
        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            timeout=60,
            check=False,
        )

        if result.returncode != 0:
            error_text = (
                result.stderr
                or result.stdout
                or "Không đọc được Google Drive."
            ).strip()

            raise RuntimeError(error_text)

        items = json.loads(result.stdout or "[]")

        backups = []

        for item in items:
            file_name = str(
                item.get("Name")
                or item.get("Path")
                or ""
            ).strip()

            if not file_name:
                continue

            mod_time_raw = str(
                item.get("ModTime") or ""
            ).strip()

            mod_time = parse_iso_datetime_web(mod_time_raw)
            mod_time_vn = datetime_to_vietnam_web(mod_time)

            size_bytes = int(item.get("Size") or 0)

            backups.append({
                "name": file_name,
                "path": str(
                    item.get("Path") or file_name
                ).strip(),
                "size_bytes": size_bytes,
                "size_text": format_file_size_web(size_bytes),
                "mod_time_raw": mod_time_raw,
                "mod_time": mod_time,
                "mod_time_vn": mod_time_vn,
                "mod_time_text": (
                    mod_time_vn.strftime("%d/%m/%Y %H:%M:%S")
                    if mod_time_vn
                    else "Không xác định"
                ),
                "mime_type": str(
                    item.get("MimeType")
                    or "application/gzip"
                ),
            })

        backups.sort(
            key=lambda x: (
                x.get("mod_time")
                or datetime.min.replace(tzinfo=timezone.utc)
            ),
            reverse=True,
        )

        return backups[:max(int(limit or 3), 1)], ""

    except subprocess.TimeoutExpired:
        return [], "Google Drive phản hồi quá lâu. Ken thử tải lại trang."

    except FileNotFoundError:
        return [], "VPS chưa tìm thấy lệnh rclone."

    except Exception as e:
        print("[LIST GOOGLE DRIVE BACKUPS ERROR]", repr(e))
        return [], str(e)


@app.route(
    "/backup-restore/security",
    methods=["GET", "POST"]
)
def backup_restore_security():
    """
    Trang tạo mật khẩu lần đầu hoặc nhập mật khẩu để mở khóa.
    """
    if not is_admin_logged_in():
        return redirect(
            url_for(
                "admin_login",
                next=url_for("backup_restore_security")
            )
        )

    security_row = get_restore_security_row()
    password_created = bool(
        security_row
        and str(security_row.get("password_hash") or "").strip()
    )

    # Nếu đã mở khóa thì đi thẳng vào trung tâm backup.
    if password_created and is_restore_area_unlocked():
        return redirect(url_for("backup_restore"))

    lock_status = get_restore_lock_status(security_row)

    if request.method == "POST":
        action = str(
            request.form.get("action") or ""
        ).strip()

        # =========================================
        # TẠO MẬT KHẨU LẦN ĐẦU
        # =========================================
        if not password_created:
            password = request.form.get("password", "")
            confirm_password = request.form.get(
                "confirm_password",
                ""
            )

            if len(password) < 8:
                flash(
                    "Mật khẩu phục hồi phải có ít nhất 8 ký tự.",
                    "danger"
                )
                return redirect(
                    url_for("backup_restore_security")
                )

            if password != confirm_password:
                flash(
                    "Hai lần nhập mật khẩu chưa giống nhau.",
                    "danger"
                )
                return redirect(
                    url_for("backup_restore_security")
                )

            payload = {
                "password_hash": generate_password_hash(
                    password
                ),
                "failed_attempts": 0,
                "locked_until": None,
                "updated_at": datetime.now(
                    timezone.utc
                ).isoformat(),
            }

            try:
                if security_row:
                    (
                        supabase.table(
                            RESTORE_SECURITY_TABLE
                        )
                        .update(payload)
                        .eq("id", security_row.get("id"))
                        .execute()
                    )
                else:
                    (
                        supabase.table(
                            RESTORE_SECURITY_TABLE
                        )
                        .insert(payload)
                        .execute()
                    )

                unlock_restore_area()

                log_restore_history(
                    action_type="create_restore_password",
                    status="success",
                )

                flash(
                    "Đã tạo mật khẩu bảo mật phục hồi.",
                    "success"
                )

                return redirect(
                    url_for("backup_restore")
                )

            except Exception as e:
                print(
                    "[CREATE RESTORE PASSWORD ERROR]",
                    repr(e)
                )

                flash(
                    f"Không tạo được mật khẩu phục hồi: {e}",
                    "danger"
                )

                return redirect(
                    url_for("backup_restore_security")
                )

        # =========================================
        # KIỂM TRA ĐANG BỊ KHÓA
        # =========================================
        if lock_status["locked"]:
            log_restore_history(
                action_type="unlock_restore_area",
                status="blocked",
                error_message="Khu vực phục hồi đang bị khóa.",
            )

            flash(
                "Khu vực phục hồi đang bị khóa tạm thời.",
                "danger"
            )

            return redirect(
                url_for("backup_restore_security")
            )

        # =========================================
        # ĐĂNG NHẬP KHU VỰC PHỤC HỒI
        # =========================================
        password = request.form.get("password", "")
        password_hash = str(
            security_row.get("password_hash") or ""
        )

        if check_password_hash(password_hash, password):
            reset_restore_failed_attempts(
                security_row.get("id")
            )

            unlock_restore_area()

            log_restore_history(
                action_type="unlock_restore_area",
                status="success",
            )

            flash(
                "Đã mở khóa khu vực sao lưu và phục hồi.",
                "success"
            )

            next_url = request.form.get("next") or url_for(
                "backup_restore"
            )

            if not is_safe_next_url(next_url):
                next_url = url_for("backup_restore")

            return redirect(next_url)

        failure_result = register_restore_failed_attempt(
            security_row
        )

        remaining = max(
            RESTORE_MAX_FAILED_ATTEMPTS
            - failure_result["failed_attempts"],
            0,
        )

        log_restore_history(
            action_type="unlock_restore_area",
            status="failed",
            error_message="Nhập sai mật khẩu phục hồi.",
        )

        if failure_result["locked_until"]:
            flash(
                "Ken đã nhập sai 5 lần. "
                "Khu vực phục hồi bị khóa 15 phút.",
                "danger"
            )
        else:
            flash(
                f"Mật khẩu chưa đúng. "
                f"Còn {remaining} lần thử.",
                "danger"
            )

        return redirect(
            url_for("backup_restore_security")
        )

    locked_until_vn = datetime_to_vietnam_web(
        lock_status.get("locked_until")
    )

    return render_template(
        "backup_restore_login.html",
        password_created=password_created,
        restore_locked=lock_status["locked"],
        remaining_seconds=lock_status["remaining_seconds"],
        locked_until_text=(
            locked_until_vn.strftime("%d/%m/%Y %H:%M:%S")
            if locked_until_vn
            else ""
        ),
        next_url=request.args.get("next")
        or url_for("backup_restore"),
    )


@app.get("/backup-restore")
def backup_restore():
    """
    Trang danh sách 3 bản backup mới nhất.
    Giai đoạn 1 chưa thực hiện phục hồi.
    """
    if not restore_password_has_been_created():
        return redirect(
            url_for("backup_restore_security")
        )

    if not is_restore_area_unlocked():
        return redirect(
            url_for(
                "backup_restore_security",
                next=request.path
            )
        )

    backups, backup_error = list_google_drive_backups(
        limit=3
    )

    unlocked_until = parse_iso_datetime_web(
        session.get("restore_unlocked_until")
    )

    unlocked_until_vn = datetime_to_vietnam_web(
        unlocked_until
    )

    try:
        history_rows = (
            supabase.table(RESTORE_HISTORY_TABLE)
            .select(
                "id,action_type,status,admin_name,"
                "created_at,error_message"
            )
            .order("created_at", desc=True)
            .limit(10)
            .execute()
            .data
            or []
        )
    except Exception as e:
        print("[GET RESTORE HISTORY ERROR]", repr(e))
        history_rows = []

    return render_template(
        "backup_restore.html",
        backups=backups,
        backup_error=backup_error,
        backup_remote_dir=BACKUP_REMOTE_DIR,
        restore_session_expires=(
            unlocked_until_vn.strftime("%H:%M:%S")
            if unlocked_until_vn
            else ""
        ),
        history_rows=history_rows,
    )


@app.post("/backup-restore/lock")
def backup_restore_lock():
    """
    Khóa khu vực phục hồi thủ công.
    """
    lock_restore_area()

    log_restore_history(
        action_type="lock_restore_area",
        status="success",
    )

    flash(
        "Đã khóa khu vực sao lưu và phục hồi.",
        "success"
    )

    return redirect(
        url_for("backup_restore_security")
    )


@app.get("/backup-restore/refresh")
def backup_restore_refresh():
    """
    Tải lại danh sách backup nhưng không kéo dài thời hạn phiên.
    """
    if not is_restore_area_unlocked():
        return redirect(
            url_for(
                "backup_restore_security",
                next=url_for("backup_restore")
            )
        )

    return redirect(url_for("backup_restore"))

# =========================================================
# BACKUP & RESTORE - GIAI ĐOẠN 3
# PHẦN 1: ĐỌC MANIFEST VÀ SO SÁNH BẢNG STUDENT
# =========================================================

BACKUP_LOCAL_TEST_DIR = Path(
    os.environ.get(
        "BACKUP_LOCAL_TEST_DIR",
        str(BASE_DIR / "backup_manifest_supabase_test")
    )
)

# =========================================================
# CẤU HÌNH SO SÁNH TỪNG BẢNG
# =========================================================

BACKUP_TABLE_COMPARE_CONFIGS = {
    "student": {
        "key_columns": ["license"],
        "display_columns": ["name", "license"],
        "ignored_fields": [
            "created_at",
            "updated_at",
        ],
    },

    "hocphi": {
        "key_columns": ["id"],
        "display_columns": [
            "ho_ten",
            "ma_hv",
            "thang_dong_phi",
        ],
        "ignored_fields": [
            "updated_at",
        ],
    },

    "ketqua": {
        "key_columns": ["id"],
        "display_columns": [
            "ho_ten",
            "ma_hv",
            "ky_thi",
            "cap_dai_thi",
        ],
        "ignored_fields": [
            "updated_at",
        ],
    },

    "hoatdong": {
        "key_columns": ["id"],
        "display_columns": [
            "ho_ten",
            "ma_hv",
            "hoat_dong",
        ],
        "ignored_fields": [
            "updated_at",
        ],
    },

    "activity_events": {
        "key_columns": ["id"],
        "display_columns": [
            "event_name",
            "name",
            "title",
            "location",
        ],
        "ignored_fields": [
            "updated_at",
        ],
    },

    "notifications": {
        "key_columns": ["id"],
        "display_columns": [
            "title",
            "target_name",
            "target_license",
        ],
        "ignored_fields": [
            "updated_at",
        ],
    },

    "notification_reads": {
        "key_columns": ["id"],
        "display_columns": [
            "student_license",
            "notification_id",
        ],
        "ignored_fields": [
            "updated_at",
        ],
    },

    "coaches": {
        "key_columns": ["id"],
        "display_columns": [
            "name",
            "license",
            "role",
        ],
        "ignored_fields": [
            "updated_at",
        ],
    },

    "exam_infos": {
        # Nếu bảng exam_infos có id thì dùng id.
        # Nếu dữ liệu cũ không có id, hàm bên dưới sẽ dự phòng bằng ky_thi.
        "key_columns": ["id"],
        "fallback_key_columns": ["ky_thi"],
        "display_columns": [
            "ky_thi",
            "venue",
            "exam_date",
        ],
        "ignored_fields": [
            "created_at",
            "updated_at",
        ],
    },

    "app_settings": {
        "key_columns": ["key"],
        "display_columns": ["key"],
        "ignored_fields": [
            "updated_at",
        ],
    },

    "payment_settings": {
        "key_columns": ["id"],
        "display_columns": [
            "bank_name",
            "account_name",
            "account_number",
        ],
        "ignored_fields": [
            "updated_at",
        ],
    },
}

def normalize_compare_value_web(value):
    """
    Chuẩn hóa dữ liệu trước khi so sánh.

    Mục tiêu:
    - None và chuỗi rỗng được xem gần giống nhau.
    - Dict/list được chuẩn hóa ổn định.
    - Chuỗi được bỏ khoảng trắng đầu cuối.
    """
    if value is None:
        return ""

    if isinstance(value, bool):
        return value

    if isinstance(value, (int, float)):
        return value

    if isinstance(value, dict):
        return {
            str(key): normalize_compare_value_web(item)
            for key, item in sorted(
                value.items(),
                key=lambda pair: str(pair[0])
            )
        }

    if isinstance(value, list):
        return [
            normalize_compare_value_web(item)
            for item in value
        ]

    return str(value).strip()


def load_json_file_web(file_path):
    """
    Đọc file JSON an toàn.
    """
    file_path = Path(file_path)

    if not file_path.exists():
        raise FileNotFoundError(
            f"Không tìm thấy file: {file_path}"
        )

    with file_path.open(
        "r",
        encoding="utf-8"
    ) as json_file:
        return json.load(json_file)


def extract_rows_from_export_json_web(raw_data):
    """
    Chấp nhận nhiều cấu trúc JSON:

    1. Danh sách trực tiếp:
       [
           {...},
           {...}
       ]

    2. Có khóa rows:
       {
           "rows": [...]
       }

    3. Có khóa data:
       {
           "data": [...]
       }

    4. Có khóa records:
       {
           "records": [...]
       }
    """
    if isinstance(raw_data, list):
        return [
            row
            for row in raw_data
            if isinstance(row, dict)
        ]

    if isinstance(raw_data, dict):
        for key in [
            "rows",
            "data",
            "records",
            "items"
        ]:
            rows = raw_data.get(key)

            if isinstance(rows, list):
                return [
                    row
                    for row in rows
                    if isinstance(row, dict)
                ]

    return []


def safe_backup_relative_path_web(
    backup_root,
    relative_path
):
    """
    Chống đường dẫn kiểu:
    ../../file

    Chỉ cho phép đọc file nằm bên trong thư mục backup.
    """
    backup_root = Path(backup_root).resolve()
    target_path = (
        backup_root
        / str(relative_path or "").lstrip("/\\")
    ).resolve()

    try:
        target_path.relative_to(backup_root)
    except ValueError:
        raise ValueError(
            "Đường dẫn file backup không an toàn."
        )

    return target_path


def get_backup_manifest_by_id_web(manifest_id):
    try:
        rows = (
            supabase.table(BACKUP_MANIFEST_TABLE)
            .select("*")
            .eq("id", manifest_id)
            .limit(1)
            .execute()
            .data
            or []
        )

        return rows[0] if rows else {}

    except Exception as e:
        print(
            "[GET BACKUP MANIFEST ERROR]",
            repr(e)
        )
        return {}


def get_backup_manifest_items_web(manifest_id):
    try:
        return (
            supabase.table(
                BACKUP_MANIFEST_ITEM_TABLE
            )
            .select("*")
            .eq("manifest_id", manifest_id)
            .order("item_type")
            .order("item_name")
            .execute()
            .data
            or []
        )

    except Exception as e:
        print(
            "[GET BACKUP MANIFEST ITEMS ERROR]",
            repr(e)
        )
        return []


def get_latest_backup_manifests_web(limit=10):
    """
    Đọc danh sách manifest từ Supabase.

    Phần này hoạt động cả local và VPS.
    """
    try:
        return (
            supabase.table(BACKUP_MANIFEST_TABLE)
            .select("*")
            .order("created_at", desc=True)
            .limit(limit)
            .execute()
            .data
            or []
        )

    except Exception as e:
        print(
            "[GET LATEST BACKUP MANIFESTS ERROR]",
            repr(e)
        )
        return []


def get_manifest_table_item_web(
    manifest_id,
    table_name
):
    try:
        rows = (
            supabase.table(
                BACKUP_MANIFEST_ITEM_TABLE
            )
            .select("*")
            .eq("manifest_id", manifest_id)
            .eq("item_type", "table")
            .eq("item_name", table_name)
            .limit(1)
            .execute()
            .data
            or []
        )

        return rows[0] if rows else {}

    except Exception as e:
        print(
            "[GET MANIFEST TABLE ITEM ERROR]",
            repr(e)
        )
        return {}


def get_backup_local_root_web(manifest):
    """
    Giai đoạn đang làm trên local:

    - Manifest thử dùng thư mục:
      backup_manifest_supabase_test

    Sau này trên VPS hàm này sẽ nhận thư mục giải nén
    của file Google Drive.
    """
    backup_name = str(
        (manifest or {}).get("backup_name") or ""
    ).strip()

    custom_root = str(
        (manifest or {}).get("local_extract_path")
        or ""
    ).strip()

    if custom_root:
        return Path(custom_root)

    # Manifest test đang dùng trên local
    if "manifest_test" in backup_name:
        return BACKUP_LOCAL_TEST_DIR

    # Tạm thời vẫn dùng thư mục test nếu file tồn tại.
    if BACKUP_LOCAL_TEST_DIR.exists():
        return BACKUP_LOCAL_TEST_DIR

    return BACKUP_LOCAL_TEST_DIR


def fetch_all_supabase_rows_web(
    table_name,
    page_size=1000
):
    """
    Đọc toàn bộ dữ liệu một bảng theo từng trang.

    Không chỉ lấy 1.000 dòng đầu tiên.
    """
    rows = []
    start = 0

    while True:
        end = start + page_size - 1

        batch = (
            supabase.table(table_name)
            .select("*")
            .range(start, end)
            .execute()
            .data
            or []
        )

        rows.extend(batch)

        if len(batch) < page_size:
            break

        start += page_size

    return rows


def build_row_map_web(
    rows,
    primary_key
):
    """
    Đưa danh sách dữ liệu thành map theo khóa chính.

    Ví dụ student:
    {
        "V23-001": {...},
        "V24-002": {...}
    }
    """
    result = {}
    duplicate_keys = []

    for row in rows:
        if not isinstance(row, dict):
            continue

        key_value = str(
            row.get(primary_key) or ""
        ).strip()

        if not key_value:
            continue

        if key_value in result:
            duplicate_keys.append(key_value)

        result[key_value] = row

    return result, duplicate_keys


def compare_record_fields_web(
    backup_row,
    current_row,
    ignored_fields=None
):
    """
    So sánh từng cột của hai bản ghi.
    """
    ignored_fields = set(
        ignored_fields or []
    )

    all_fields = sorted(
        set(backup_row.keys())
        | set(current_row.keys())
    )

    changes = []

    for field in all_fields:
        if field in ignored_fields:
            continue

        backup_value = normalize_compare_value_web(
            backup_row.get(field)
        )

        current_value = normalize_compare_value_web(
            current_row.get(field)
        )

        if backup_value != current_value:
            changes.append({
                "field": field,
                "backup_value": backup_row.get(field),
                "current_value": current_row.get(field),
                "backup_text": json.dumps(
                    backup_row.get(field),
                    ensure_ascii=False,
                    default=str
                ) if isinstance(
                    backup_row.get(field),
                    (dict, list)
                ) else str(
                    backup_row.get(field)
                    if backup_row.get(field) is not None
                    else ""
                ),
                "current_text": json.dumps(
                    current_row.get(field),
                    ensure_ascii=False,
                    default=str
                ) if isinstance(
                    current_row.get(field),
                    (dict, list)
                ) else str(
                    current_row.get(field)
                    if current_row.get(field) is not None
                    else ""
                ),
            })

    return changes


def compare_student_backup_web(
    backup_rows,
    current_rows
):
    """
    So sánh bảng student theo khóa license.

    Nhóm kết quả:
    - add: Có trong backup nhưng hiện tại không có.
    - update: Có cả hai nhưng khác dữ liệu.
    - unchanged: Có cả hai và giống nhau.
    - current_only: Hiện tại có nhưng backup không có.
    """
    primary_key = "license"

    backup_map, backup_duplicates = (
        build_row_map_web(
            backup_rows,
            primary_key
        )
    )

    current_map, current_duplicates = (
        build_row_map_web(
            current_rows,
            primary_key
        )
    )

    add_rows = []
    update_rows = []
    unchanged_rows = []
    current_only_rows = []

    # Những trường không cần dùng để quyết định dữ liệu thay đổi.
    ignored_fields = {
        "updated_at",
        "created_at",
    }

    for license_code, backup_row in backup_map.items():
        current_row = current_map.get(
            license_code
        )

        if not current_row:
            add_rows.append({
                "license": license_code,
                "name": backup_row.get("name", ""),
                "backup_row": backup_row,
            })
            continue

        changes = compare_record_fields_web(
            backup_row,
            current_row,
            ignored_fields=ignored_fields
        )

        if changes:
            update_rows.append({
                "license": license_code,
                "name": (
                    backup_row.get("name")
                    or current_row.get("name")
                    or ""
                ),
                "changes": changes,
                "change_count": len(changes),
                "backup_row": backup_row,
                "current_row": current_row,
            })
        else:
            unchanged_rows.append({
                "license": license_code,
                "name": (
                    backup_row.get("name")
                    or current_row.get("name")
                    or ""
                ),
            })

    for license_code, current_row in current_map.items():
        if license_code not in backup_map:
            current_only_rows.append({
                "license": license_code,
                "name": current_row.get("name", ""),
                "current_row": current_row,
            })

    def student_sort_key(item):
        return (
            remove_accents(
                str(item.get("name") or "")
            ).lower(),
            str(item.get("license") or "")
        )

    add_rows.sort(key=student_sort_key)
    update_rows.sort(key=student_sort_key)
    unchanged_rows.sort(key=student_sort_key)
    current_only_rows.sort(key=student_sort_key)

    return {
        "primary_key": primary_key,
        "backup_count": len(backup_map),
        "current_count": len(current_map),
        "add_count": len(add_rows),
        "update_count": len(update_rows),
        "unchanged_count": len(unchanged_rows),
        "current_only_count": len(
            current_only_rows
        ),
        "add_rows": add_rows,
        "update_rows": update_rows,
        "unchanged_rows": unchanged_rows,
        "current_only_rows": current_only_rows,
        "backup_duplicates": backup_duplicates,
        "current_duplicates": current_duplicates,
    }


# =========================================================
# BACKUP & RESTORE - CẤU HÌNH PHỤC HỒI DÙNG CHUNG
# Thay toàn bộ phần Giai đoạn 4 cũ bằng khối này.
# =========================================================

BACKUP_RESTORE_TABLE_CONFIGS = {
    "student": {
        "title": "Hội viên",
        "row_label": "học viên",
        "add_title": "Có trong backup nhưng hiện tại chưa có",
        "update_title": "Thông tin học viên khác với hiện tại",
        "allow_restore": True,
        "protected_fields": {
            "license", "id", "created_at", "updated_at",
        },
        "field_labels": {
            "name": "Họ tên",
            "birthdate": "Ngày sinh",
            "gender": "Giới tính",
            "classroom": "Lớp",
            "timeclass": "Ca học",
            "clup": "Câu lạc bộ",
            "phonenumber": "Số điện thoại",
            "address": "Địa chỉ",
            "belt": "Cấp đai",
            "family": "Gia đình",
            "active": "Trạng thái",
        },
    },
    "hocphi": {
        "title": "Học phí",
        "row_label": "phiếu học phí",
        "add_title": "Phiếu học phí có trong backup nhưng hiện tại chưa có",
        "update_title": "Dữ liệu phiếu học phí khác với hiện tại",
        "allow_restore": True,
        "protected_fields": {"id", "created_at", "updated_at"},
        "field_labels": {
            "thoi_gian": "Thời gian",
            "ma_hv": "Mã hội viên",
            "ho_ten": "Họ tên",
            "tong_tien": "Tổng tiền",
            "thang_dong_phi": "Tháng đóng phí",
            "ghi_chu": "Ghi chú",
            "ma_thang": "Mã tháng",
            "ma_quy": "Mã quý",
            "chuyen_khoan": "Phương thức thanh toán",
        },
    },
    "ketqua": {
        "title": "Kết quả thi cấp đẳng",
        "row_label": "kết quả thi",
        "add_title": "Kết quả thi có trong backup nhưng hiện tại chưa có",
        "update_title": "Kết quả thi khác với hiện tại",
        "allow_restore": True,
        "protected_fields": {"id", "created_at", "updated_at"},
        "field_labels": {
            "ky_thi": "Kỳ thi",
            "ma_hv": "Mã hội viên",
            "ho_ten": "Họ tên",
            "cap_dai_thi": "Cấp đai thi",
            "so_thi": "Số thi",
            "ket_qua": "Kết quả",
            "ghi_chu": "Ghi chú",
        },
    },
    "hoatdong": {
        "title": "Hoạt động",
        "row_label": "hoạt động",
        "add_title": "Hoạt động có trong backup nhưng hiện tại chưa có",
        "update_title": "Dữ liệu hoạt động khác với hiện tại",
        "allow_restore": True,
        "protected_fields": {"id", "created_at", "updated_at"},
        "field_labels": {
            "ma_hv": "Mã hội viên",
            "ho_ten": "Họ tên",
            "hoat_dong": "Tên hoạt động",
            "thoi_gian": "Thời gian",
            "dia_diem": "Địa điểm",
            "noi_dung": "Nội dung",
            "ket_qua": "Kết quả",
        },
    },
    "activity_events": {
        "title": "Sự kiện hoạt động",
        "row_label": "sự kiện",
        "add_title": "Sự kiện có trong backup nhưng hiện tại chưa có",
        "update_title": "Thông tin sự kiện khác với hiện tại",
        "allow_restore": True,
        "protected_fields": {"id", "created_at", "updated_at"},
        "field_labels": {},
    },
    "notifications": {
        "title": "Thông báo",
        "row_label": "thông báo",
        "add_title": "Thông báo có trong backup nhưng hiện tại chưa có",
        "update_title": "Nội dung thông báo khác với hiện tại",
        "allow_restore": True,
        "protected_fields": {"id", "created_at", "updated_at"},
        "field_labels": {},
    },
    "notification_reads": {
        "title": "Lịch sử đọc thông báo",
        "row_label": "lượt đọc",
        "add_title": "Lượt đọc có trong backup nhưng hiện tại chưa có",
        "update_title": "Dữ liệu lượt đọc khác với hiện tại",
        "allow_restore": True,
        "protected_fields": {
            "id", "notification_id", "created_at", "updated_at",
        },
        "field_labels": {},
    },
    "coaches": {
        "title": "Huấn luyện viên",
        "row_label": "huấn luyện viên",
        "add_title": "Huấn luyện viên có trong backup nhưng hiện tại chưa có",
        "update_title": "Thông tin huấn luyện viên khác với hiện tại",
        "allow_restore": True,
        "protected_fields": {"id", "created_at", "updated_at"},
        "field_labels": {},
    },
    "exam_infos": {
        "title": "Thông tin kỳ thi",
        "row_label": "kỳ thi",
        "add_title": "Kỳ thi có trong backup nhưng hiện tại chưa có",
        "update_title": "Thông tin kỳ thi khác với hiện tại",
        "allow_restore": True,
        "protected_fields": {"id", "ky_thi", "created_at", "updated_at"},
        "field_labels": {},
    },
    "app_settings": {
        "title": "Cài đặt ứng dụng",
        "row_label": "nhóm cài đặt",
        "add_title": "Nhóm cài đặt có trong backup nhưng hiện tại chưa có",
        "update_title": "Cài đặt ứng dụng khác với hiện tại",
        "allow_restore": True,
        "protected_fields": {"key", "created_at", "updated_at"},
        "field_labels": {},
    },
    "payment_settings": {
        "title": "Cài đặt thanh toán",
        "row_label": "cấu hình thanh toán",
        "add_title": "Cấu hình có trong backup nhưng hiện tại chưa có",
        "update_title": "Cài đặt thanh toán khác với hiện tại",
        "allow_restore": True,
        "protected_fields": {"id", "created_at", "updated_at"},
        "field_labels": {
            "account_name": "Tên chủ tài khoản",
            "account_number": "Số tài khoản",
            "bank_code": "Mã ngân hàng",
            "bank_name": "Tên ngân hàng",
            "transfer_note": "Nội dung chuyển khoản",
        },
    },
}

BACKUP_RESTORE_BLOCKED_TABLES = {
    "backup_manifests",
    "backup_manifest_items",
    "restore_history",
    "restore_security",
}


def get_backup_restore_table_meta_web(table_name):
    table_name = str(table_name or "").strip()
    config = BACKUP_RESTORE_TABLE_CONFIGS.get(table_name)

    if not config:
        return {
            "title": table_name,
            "row_label": "dòng",
            "add_title": "Có trong backup nhưng hiện tại chưa có",
            "update_title": "Dữ liệu khác với hiện tại",
            "allow_restore": False,
            "protected_fields": set(),
            "field_labels": {},
        }

    result = dict(config)
    result["protected_fields"] = set(
        result.get("protected_fields") or set()
    )
    result["field_labels"] = dict(
        result.get("field_labels") or {}
    )
    return result


def load_generic_backup_compare_context_web(manifest_id, table_name):
    table_name = str(table_name or "").strip()

    if table_name not in BACKUP_RESTORE_TABLE_CONFIGS:
        raise ValueError(
            f"Bảng {table_name} chưa được phép phục hồi."
        )

    manifest = get_backup_manifest_by_id_web(manifest_id)

    if not manifest:
        raise ValueError("Không tìm thấy manifest backup.")

    table_item = get_manifest_table_item_web(
        manifest_id,
        table_name,
    )

    if not table_item:
        raise ValueError(
            f"Manifest này không có bảng {table_name}."
        )

    backup_root = get_backup_local_root_web(manifest)
    backup_path = str(
        table_item.get("backup_path")
        or f"database_exports/{table_name}.json"
    ).strip()

    json_path = safe_backup_relative_path_web(
        backup_root,
        backup_path,
    )

    raw_backup_data = load_json_file_web(json_path)
    backup_rows = extract_rows_from_export_json_web(
        raw_backup_data
    )
    current_rows = fetch_all_supabase_rows_web(
        table_name
    )
    compare_result = compare_generic_table_backup_web(
        table_name,
        backup_rows,
        current_rows,
    )

    return {
        "manifest": manifest,
        "table_item": table_item,
        "backup_path": backup_path,
        "backup_rows": backup_rows,
        "current_rows": current_rows,
        "compare_result": compare_result,
    }


def get_restore_key_filter_web(table_name, backup_row):
    compare_config = get_table_compare_config_web(
        table_name
    ) or {}

    key_columns = get_row_key_columns_web(
        backup_row,
        compare_config,
    )

    filters = {}

    for column in key_columns:
        value = backup_row.get(column)

        if value in [None, ""]:
            raise ValueError(
                f"Dòng backup thiếu khóa {column}."
            )

        filters[column] = value

    if not filters:
        raise ValueError(
            "Không xác định được khóa đối chiếu."
        )

    return filters


def apply_restore_filters_web(query, filters):
    for column, value in (filters or {}).items():
        query = query.eq(column, value)

    return query

def is_empty_restore_value_web(value):
    """
    Không cho dữ liệu trống trong backup ghi đè dữ liệu hiện tại.
    """

    if value is None:
        return True

    if isinstance(value, str):
        return not value.strip()

    if isinstance(value, (list, dict, tuple, set)):
        return len(value) == 0

    return False

def build_generic_restore_payload_web(
    table_name,
    backup_row,
    for_update=False,
):
    meta = get_backup_restore_table_meta_web(
        table_name
    )

    protected = set(
        meta.get("protected_fields") or set()
    )

    payload = {}

    for field, value in (backup_row or {}).items():
        if field in {"created_at", "updated_at"}:
            continue

        if for_update and field in protected:
            continue

        payload[field] = value

    return payload


@app.post(
    "/backup-restore/manifest/"
    "<manifest_id>/restore/"
    "<table_name>/add-missing"
)
def backup_restore_table_add_missing(
    manifest_id,
    table_name,
):
    if not is_restore_area_unlocked():
        return redirect(
            url_for(
                "backup_restore_security",
                next=request.path,
            )
        )

    table_name = str(table_name or "").strip()
    meta = get_backup_restore_table_meta_web(
        table_name
    )

    if (
        table_name in BACKUP_RESTORE_BLOCKED_TABLES
        or not meta.get("allow_restore")
    ):
        flash(
            f"Bảng {table_name} không được phép phục hồi.",
            "danger",
        )
        return redirect(
            url_for(
                "backup_restore_manifest_detail",
                manifest_id=manifest_id,
            )
        )

    selected_keys = []

    for value in request.form.getlist("selected_keys"):
        row_key = str(value or "").strip()
        if row_key and row_key not in selected_keys:
            selected_keys.append(row_key)

    if not selected_keys:
        flash("Ken chưa chọn dòng cần phục hồi.", "danger")
        return redirect(
            url_for(
                "backup_restore_compare_table",
                manifest_id=manifest_id,
                table_name=table_name,
            )
        )

    try:
        context = load_generic_backup_compare_context_web(
            manifest_id,
            table_name,
        )
        manifest = context["manifest"]
        compare_result = context["compare_result"]

        if (
            compare_result.get("duplicate_backup_keys")
            or compare_result.get("duplicate_current_keys")
        ):
            raise ValueError(
                "Khóa đối chiếu bị trùng nên không thể phục hồi."
            )

        add_map = {
            str(item.get("key") or "").strip():
            item.get("backup_row") or {}
            for item in compare_result.get("add_rows") or []
        }

        inserted = []
        skipped = []
        failed = []

        for row_key in selected_keys:
            backup_row = add_map.get(row_key)

            if not backup_row:
                skipped.append({
                    "key": row_key,
                    "reason": "Dòng đã tồn tại hoặc không còn thiếu.",
                })
                continue

            try:
                filters = get_restore_key_filter_web(
                    table_name,
                    backup_row,
                )

                existing_query = (
                    supabase.table(table_name)
                    .select("*")
                )
                existing_query = apply_restore_filters_web(
                    existing_query,
                    filters,
                )
                existing = (
                    existing_query.limit(1)
                    .execute().data
                    or []
                )

                if existing:
                    skipped.append({
                        "key": row_key,
                        "reason": "Dòng đã tồn tại trên Supabase.",
                    })
                    continue

                payload = build_generic_restore_payload_web(
                    table_name,
                    backup_row,
                    for_update=False,
                )

                supabase.table(table_name).insert(
                    payload
                ).execute()

                inserted.append({
                    "key": row_key,
                    "filters": filters,
                })

            except Exception as row_error:
                failed.append({
                    "key": row_key,
                    "error": str(row_error),
                })

        log_restore_history(
            action_type=f"restore_{table_name}_add_missing",
            status="success" if not failed else "failed",
            backup_file=manifest.get("backup_name"),
            selected_items={
                "manifest_id": manifest_id,
                "table": table_name,
                "requested_keys": selected_keys,
                "inserted": inserted,
                "skipped": skipped,
                "failed": failed,
                "safety": {
                    "updates": 0,
                    "deletes": 0,
                    "mode": "add_missing_only",
                },
            },
            restore_mode="add_missing_only",
            error_message=(
                f"Có {len(failed)} dòng lỗi."
                if failed else None
            ),
        )

        if inserted:
            flash(
                f"Đã thêm {len(inserted)} "
                f"{meta['row_label']} còn thiếu. "
                f"Không sửa và không xóa dữ liệu hiện tại.",
                "success",
            )

        if skipped:
            flash(
                f"Đã bỏ qua {len(skipped)} dòng không còn thiếu.",
                "warning",
            )

        if failed:
            flash(
                f"Có {len(failed)} dòng phục hồi lỗi.",
                "danger",
            )

        if not inserted and not failed:
            flash(
                "Không còn dữ liệu cần thêm tại thời điểm thực hiện.",
                "warning",
            )

    except Exception as e:
        print(
            "[GENERIC RESTORE ADD MISSING ERROR]",
            table_name,
            repr(e),
        )
        flash(
            f"Không thể phục hồi bảng {table_name}: {e}",
            "danger",
        )

    return redirect(
        url_for(
            "backup_restore_compare_table",
            manifest_id=manifest_id,
            table_name=table_name,
        )
    )


@app.post(
    "/backup-restore/manifest/"
    "<manifest_id>/restore/"
    "<table_name>/selected-fields"
)
def backup_restore_table_selected_fields(
    manifest_id,
    table_name,
):
    if not is_restore_area_unlocked():
        return redirect(
            url_for(
                "backup_restore_security",
                next=request.path,
            )
        )

    table_name = str(table_name or "").strip()
    meta = get_backup_restore_table_meta_web(
        table_name
    )

    if (
        table_name in BACKUP_RESTORE_BLOCKED_TABLES
        or not meta.get("allow_restore")
    ):
        flash(
            f"Bảng {table_name} không được phép phục hồi.",
            "danger",
        )
        return redirect(
            url_for(
                "backup_restore_manifest_detail",
                manifest_id=manifest_id,
            )
        )

    requested_pairs = []

    for raw in request.form.getlist("selected_fields"):
        raw = str(raw or "").strip()

        if "|||" not in raw:
            continue

        row_key, field = raw.split("|||", 1)
        pair = (row_key.strip(), field.strip())

        if (
            pair[0]
            and pair[1]
            and pair not in requested_pairs
        ):
            requested_pairs.append(pair)

    if not requested_pairs:
        flash(
            "Ken chưa chọn trường cần phục hồi.",
            "danger",
        )
        return redirect(
            url_for(
                "backup_restore_compare_table",
                manifest_id=manifest_id,
                table_name=table_name,
            )
        )

    protected_fields = set(
        meta.get("protected_fields") or set()
    )

    invalid_fields = sorted({
        field
        for _, field in requested_pairs
        if field in protected_fields
    })

    if invalid_fields:
        flash(
            "Không được phục hồi trường khóa/kỹ thuật: "
            + ", ".join(invalid_fields),
            "danger",
        )
        return redirect(
            url_for(
                "backup_restore_compare_table",
                manifest_id=manifest_id,
                table_name=table_name,
            )
        )

    try:
        context = load_generic_backup_compare_context_web(
            manifest_id,
            table_name,
        )
        manifest = context["manifest"]
        compare_result = context["compare_result"]

        if (
            compare_result.get("duplicate_backup_keys")
            or compare_result.get("duplicate_current_keys")
        ):
            raise ValueError(
                "Khóa đối chiếu bị trùng nên không thể phục hồi."
            )

        update_map = {
            str(item.get("key") or "").strip(): item
            for item in compare_result.get("update_rows") or []
        }

        grouped_fields = {}

        for row_key, field in requested_pairs:
            grouped_fields.setdefault(row_key, [])
            if field not in grouped_fields[row_key]:
                grouped_fields[row_key].append(field)

        updated = []
        skipped = []
        failed = []

        for row_key, fields in grouped_fields.items():
            item = update_map.get(row_key)

            if not item:
                skipped.append({
                    "key": row_key,
                    "reason": "Dòng không còn thuộc nhóm thay đổi.",
                })
                continue

            backup_row = item.get("backup_row") or {}
            current_row = item.get("current_row") or {}
            changed_fields = {
                str(change.get("field") or "").strip()
                for change in item.get("changes") or []
            }

            payload = {}
            change_log = []

            for field in fields:
                if field not in changed_fields:
                    skipped.append({
                        "key": row_key,
                        "field": field,
                        "reason": "Trường không còn khác dữ liệu.",
                    })
                    continue

                backup_value = backup_row.get(field)

                if is_empty_restore_value_web(backup_value):
                    skipped.append({
                        "key": row_key,
                        "field": field,
                        "reason": "Backup đang trống nên không ghi đè.",
                    })
                    continue

                payload[field] = backup_value
                change_log.append({
                    "field": field,
                    "old_value": current_row.get(field),
                    "new_value": backup_value,
                })

            if not payload:
                continue

            try:
                filters = get_restore_key_filter_web(
                    table_name,
                    backup_row,
                )

                update_query = (
                    supabase.table(table_name)
                    .update(payload)
                )
                update_query = apply_restore_filters_web(
                    update_query,
                    filters,
                )
                update_query.execute()

                if (
                    table_name == "student"
                    and set(payload.keys()) & {
                        "name", "birthdate", "gender",
                        "classroom", "timeclass", "clup",
                        "phonenumber", "address",
                    }
                ):
                    sync_student_profile_to_related_tables(
                        str(backup_row.get("license") or "").strip()
                    )

                updated.append({
                    "key": row_key,
                    "filters": filters,
                    "fields": change_log,
                })

            except Exception as row_error:
                failed.append({
                    "key": row_key,
                    "fields": list(payload.keys()),
                    "error": str(row_error),
                })

        updated_field_count = sum(
            len(item.get("fields") or [])
            for item in updated
        )

        log_restore_history(
            action_type=f"restore_{table_name}_selected_fields",
            status="success" if not failed else "failed",
            backup_file=manifest.get("backup_name"),
            selected_items={
                "manifest_id": manifest_id,
                "table": table_name,
                "requested": [
                    {"key": key, "field": field}
                    for key, field in requested_pairs
                ],
                "updated": updated,
                "skipped": skipped,
                "failed": failed,
                "safety": {
                    "inserts": 0,
                    "deletes": 0,
                    "blank_overwrite": False,
                    "mode": "selected_non_empty_fields_only",
                },
            },
            restore_mode="selected_non_empty_fields_only",
            error_message=(
                f"Có {len(failed)} dòng lỗi."
                if failed else None
            ),
        )

        if updated:
            flash(
                f"Đã phục hồi {updated_field_count} trường "
                f"cho {len(updated)} {meta['row_label']}.",
                "success",
            )

        if skipped:
            flash(
                f"Đã bỏ qua {len(skipped)} mục không còn phù hợp "
                f"hoặc backup đang trống.",
                "warning",
            )

        if failed:
            flash(
                f"Có {len(failed)} dòng cập nhật lỗi.",
                "danger",
            )

        if not updated and not failed:
            flash(
                "Không có trường nào được phục hồi.",
                "warning",
            )

    except Exception as e:
        print(
            "[GENERIC RESTORE SELECTED FIELDS ERROR]",
            table_name,
            repr(e),
        )
        flash(
            f"Không thể phục hồi trường bảng {table_name}: {e}",
            "danger",
        )

    return redirect(
        url_for(
            "backup_restore_compare_table",
            manifest_id=manifest_id,
            table_name=table_name,
        )
    )

# =========================================================
# SO SÁNH DÙNG CHUNG CHO TOÀN BỘ BẢNG
# =========================================================

def get_table_compare_config_web(table_name):
    table_name = str(table_name or "").strip()

    return BACKUP_TABLE_COMPARE_CONFIGS.get(
        table_name
    )


def stringify_compare_value_web(value):
    """
    Đổi dữ liệu thành chuỗi để hiển thị trên giao diện.
    """
    if value is None:
        return ""

    if isinstance(value, (dict, list)):
        try:
            return json.dumps(
                value,
                ensure_ascii=False,
                sort_keys=True,
                default=str,
            )
        except Exception:
            return str(value)

    return str(value)


def get_row_key_columns_web(row, config):
    """
    Lấy bộ cột khóa phù hợp cho một dòng.

    Ví dụ:
    - student dùng license.
    - app_settings dùng key.
    - exam_infos ưu tiên id, nếu id trống thì dùng ky_thi.
    """
    config = config or {}

    key_columns = list(
        config.get("key_columns") or []
    )

    primary_values = [
        str(row.get(column) or "").strip()
        for column in key_columns
    ]

    if (
        key_columns
        and all(primary_values)
    ):
        return key_columns

    fallback_columns = list(
        config.get("fallback_key_columns") or []
    )

    fallback_values = [
        str(row.get(column) or "").strip()
        for column in fallback_columns
    ]

    if (
        fallback_columns
        and all(fallback_values)
    ):
        return fallback_columns

    return key_columns


def build_generic_row_key_web(row, config):
    """
    Tạo khóa đối chiếu của một bản ghi.

    Với khóa nhiều cột:
    ma_hv + ky_thi
    sẽ thành:
    ma_hv||ky_thi
    """
    if not isinstance(row, dict):
        return ""

    key_columns = get_row_key_columns_web(
        row,
        config
    )

    if not key_columns:
        return ""

    values = []

    for column in key_columns:
        value = normalize_compare_value_web(
            row.get(column)
        )

        if isinstance(value, (dict, list)):
            value = json.dumps(
                value,
                ensure_ascii=False,
                sort_keys=True,
                default=str,
            )

        value = str(value).strip()

        if not value:
            return ""

        values.append(value)

    return " || ".join(values)


def build_generic_display_name_web(
    row,
    config
):
    """
    Lấy thông tin nhận diện dễ đọc cho một dòng.

    Ví dụ student:
    Nguyễn Văn A • V23-001
    """
    if not isinstance(row, dict):
        return ""

    display_columns = list(
        (config or {}).get(
            "display_columns"
        ) or []
    )

    values = []

    for column in display_columns:
        value = row.get(column)

        if value is None:
            continue

        value = str(value).strip()

        if not value:
            continue

        if value not in values:
            values.append(value)

    return " • ".join(values[:4])


def build_generic_row_map_web(
    rows,
    config
):
    """
    Chuyển danh sách bản ghi thành dict theo khóa đối chiếu.
    Đồng thời ghi nhận các khóa bị trùng.
    """
    row_map = {}
    duplicate_keys = []
    missing_key_rows = []

    for row_index, row in enumerate(
        rows or [],
        start=1
    ):
        if not isinstance(row, dict):
            continue

        row_key = build_generic_row_key_web(
            row,
            config
        )

        if not row_key:
            missing_key_rows.append({
                "row_index": row_index,
                "row": row,
            })
            continue

        if row_key in row_map:
            if row_key not in duplicate_keys:
                duplicate_keys.append(row_key)

        row_map[row_key] = row

    return {
        "map": row_map,
        "duplicate_keys": duplicate_keys,
        "missing_key_rows": missing_key_rows,
    }


def compare_generic_table_backup_web(
    table_name,
    backup_rows,
    current_rows,
):
    """
    So sánh một bảng bất kỳ theo cấu hình.

    Kết quả:
    - add_rows:
      Có trong backup nhưng không có ở hiện tại.

    - update_rows:
      Có ở cả hai nhưng khác dữ liệu.

    - unchanged_rows:
      Có ở cả hai và giống nhau.

    - current_only_rows:
      Có ở hiện tại nhưng không có trong backup.
    """
    config = get_table_compare_config_web(
        table_name
    )

    if not config:
        raise ValueError(
            f"Bảng {table_name} chưa khai báo "
            f"khóa đối chiếu."
        )

    backup_result = build_generic_row_map_web(
        backup_rows,
        config
    )

    current_result = build_generic_row_map_web(
        current_rows,
        config
    )

    backup_map = backup_result["map"]
    current_map = current_result["map"]

    ignored_fields = set(
        config.get("ignored_fields") or []
    )

    add_rows = []
    update_rows = []
    unchanged_rows = []
    current_only_rows = []

    # =========================================
    # CÓ TRONG BACKUP
    # =========================================
    for row_key, backup_row in backup_map.items():
        current_row = current_map.get(
            row_key
        )

        display_name = (
            build_generic_display_name_web(
                backup_row,
                config
            )
        )

        if not current_row:
            add_rows.append({
                "key": row_key,
                "display_name": display_name,
                "backup_row": backup_row,
            })
            continue

        changes = compare_record_fields_web(
            backup_row,
            current_row,
            ignored_fields=ignored_fields,
        )

        if changes:
            normalized_changes = []

            for change in changes:
                normalized_changes.append({
                    "field": change.get(
                        "field",
                        ""
                    ),
                    "backup_value": change.get(
                        "backup_value"
                    ),
                    "current_value": change.get(
                        "current_value"
                    ),
                    "backup_text": (
                        change.get("backup_text")
                        or stringify_compare_value_web(
                            change.get(
                                "backup_value"
                            )
                        )
                    ),
                    "current_text": (
                        change.get("current_text")
                        or stringify_compare_value_web(
                            change.get(
                                "current_value"
                            )
                        )
                    ),
                })

            update_rows.append({
                "key": row_key,
                "display_name": (
                    display_name
                    or build_generic_display_name_web(
                        current_row,
                        config
                    )
                ),
                "change_count": len(
                    normalized_changes
                ),
                "changes": normalized_changes,
                "backup_row": backup_row,
                "current_row": current_row,
            })

        else:
            unchanged_rows.append({
                "key": row_key,
                "display_name": (
                    display_name
                    or build_generic_display_name_web(
                        current_row,
                        config
                    )
                ),
            })

    # =========================================
    # CHỈ CÓ Ở HIỆN TẠI
    # =========================================
    for row_key, current_row in current_map.items():
        if row_key in backup_map:
            continue

        current_only_rows.append({
            "key": row_key,
            "display_name": (
                build_generic_display_name_web(
                    current_row,
                    config
                )
            ),
            "current_row": current_row,
        })

    def generic_sort_key(item):
        return (
            remove_accents(
                str(
                    item.get("display_name")
                    or ""
                )
            ).lower(),
            str(item.get("key") or ""),
        )

    add_rows.sort(key=generic_sort_key)
    update_rows.sort(key=generic_sort_key)
    unchanged_rows.sort(key=generic_sort_key)
    current_only_rows.sort(
        key=generic_sort_key
    )

    effective_key_columns = list(
        config.get("key_columns") or []
    )

    primary_key_text = " + ".join(
        effective_key_columns
    )

    fallback_columns = list(
        config.get(
            "fallback_key_columns"
        ) or []
    )

    if fallback_columns:
        primary_key_text += (
            " — dự phòng: "
            + " + ".join(fallback_columns)
        )

    return {
        "table_name": table_name,
        "primary_key": primary_key_text,

        "backup_count": len(backup_map),
        "current_count": len(current_map),

        "add_count": len(add_rows),
        "update_count": len(update_rows),
        "unchanged_count": len(
            unchanged_rows
        ),
        "current_only_count": len(
            current_only_rows
        ),

        "add_rows": add_rows,
        "update_rows": update_rows,
        "unchanged_rows": unchanged_rows,
        "current_only_rows": current_only_rows,

        "duplicate_backup_keys": (
            backup_result["duplicate_keys"]
        ),
        "duplicate_current_keys": (
            current_result["duplicate_keys"]
        ),

        "missing_backup_key_count": len(
            backup_result["missing_key_rows"]
        ),
        "missing_current_key_count": len(
            current_result["missing_key_rows"]
        ),
    }

@app.get("/backup-restore/manifests")
def backup_restore_manifests():
    """
    Route tương thích với đường dẫn cũ.

    Hệ thống hiện đọc manifest.json trực tiếp từ file backup
    trên Google Drive, nên không còn dùng danh sách manifest
    lưu trong Supabase.
    """
    if not restore_password_has_been_created():
        return redirect(
            url_for("backup_restore_security")
        )

    if not is_restore_area_unlocked():
        return redirect(
            url_for(
                "backup_restore_security",
                next=url_for("backup_restore")
            )
        )

    return redirect(
        url_for("backup_restore")
    )


@app.get(
    "/backup-restore/manifest/<manifest_id>"
)
def backup_restore_manifest_detail(manifest_id):
    """
    Trang chi tiết một manifest.
    """
    if not is_restore_area_unlocked():
        return redirect(
            url_for(
                "backup_restore_security",
                next=request.path
            )
        )

    manifest = get_backup_manifest_by_id_web(
        manifest_id
    )

    if not manifest:
        flash(
            "Không tìm thấy manifest backup.",
            "danger"
        )
        return redirect(
            url_for("backup_restore")
        )

    items = get_backup_manifest_items_web(
        manifest_id
    )

    table_items = [
        item
        for item in items
        if item.get("item_type") == "table"
    ]

    bucket_items = [
        item
        for item in items
        if item.get("item_type") == "bucket"
    ]

    app_items = [
        item
        for item in items
        if item.get("item_type") == "app"
    ]

    comparable_tables = [
        item.get("item_name")
        for item in table_items
        if item.get("item_name")
        in BACKUP_TABLE_COMPARE_CONFIGS
    ]

    return render_template(
        "backup_restore_detail.html",
        manifest=manifest,
        items=items,
        table_items=table_items,
        bucket_items=bucket_items,
        app_items=app_items,

        table_compare_configs=(
            BACKUP_TABLE_COMPARE_CONFIGS
        ),
        comparable_tables=comparable_tables,
    )



@app.get(
    "/backup-restore/manifest/"
    "<manifest_id>/compare/<table_name>"
)
def backup_restore_compare_table(
    manifest_id,
    table_name
):
    """
    So sánh một bảng bất kỳ trong backup
    với bảng hiện tại trên Supabase.
    """
    if not is_restore_area_unlocked():
        return redirect(
            url_for(
                "backup_restore_security",
                next=request.path,
            )
        )

    table_name = str(
        table_name or ""
    ).strip()

    config = get_table_compare_config_web(
        table_name
    )

    # Chặn người dùng tự sửa URL để đọc bảng ngoài danh sách.
    if not config:
        flash(
            f"Bảng {table_name} chưa được phép so sánh.",
            "danger"
        )

        return redirect(
            url_for(
                "backup_restore_manifest_detail",
                manifest_id=manifest_id,
            )
        )

    manifest = get_backup_manifest_by_id_web(
        manifest_id
    )

    if not manifest:
        flash(
            "Không tìm thấy manifest backup.",
            "danger"
        )

        return redirect(
            url_for(
                "backup_restore_manifests"
            )
        )

    table_item = get_manifest_table_item_web(
        manifest_id,
        table_name,
    )

    if not table_item:
        flash(
            f"Manifest này không có bảng {table_name}.",
            "danger"
        )

        return redirect(
            url_for(
                "backup_restore_manifest_detail",
                manifest_id=manifest_id,
            )
        )

    backup_root = get_backup_local_root_web(
        manifest
    )

    backup_path = str(
        table_item.get("backup_path")
        or f"database_exports/{table_name}.json"
    ).strip()

    try:
        json_path = safe_backup_relative_path_web(
            backup_root,
            backup_path,
        )

        raw_backup_data = load_json_file_web(
            json_path
        )

        backup_rows = (
            extract_rows_from_export_json_web(
                raw_backup_data
            )
        )

        current_rows = (
            fetch_all_supabase_rows_web(
                table_name
            )
        )

        compare_result = (
            compare_generic_table_backup_web(
                table_name,
                backup_rows,
                current_rows,
            )
        )

        log_restore_history(
            action_type="compare_backup_table",
            status="success",
            backup_file=manifest.get(
                "backup_name"
            ),
            selected_items={
                "manifest_id": manifest_id,
                "table": table_name,
                "backup_path": backup_path,
            },
            restore_mode="preview_only",
        )

        table_meta = get_backup_restore_table_meta_web(
            table_name
        )

        return render_template(
            "backup_restore_compare_table.html",
            manifest=manifest,
            table_item=table_item,
            table_name=table_name,
            table_meta=table_meta,
            backup_root=str(backup_root),
            json_path=str(json_path),
            compare_result=compare_result,
        )

    except Exception as e:
        print(
            "[COMPARE GENERIC BACKUP ERROR]",
            table_name,
            repr(e),
        )

        log_restore_history(
            action_type="compare_backup_table",
            status="failed",
            backup_file=manifest.get(
                "backup_name"
            ),
            selected_items={
                "manifest_id": manifest_id,
                "table": table_name,
                "backup_path": backup_path,
            },
            restore_mode="preview_only",
            error_message=str(e),
        )

        flash(
            f"Không so sánh được bảng "
            f"{table_name}: {e}",
            "danger"
        )

        return redirect(
            url_for(
                "backup_restore_manifest_detail",
                manifest_id=manifest_id,
            )
        )

# =========================================================
# BACKUP & RESTORE - STORAGE
# Chế độ an toàn: chỉ phục hồi file còn thiếu.
# =========================================================

BACKUP_RESTORE_STORAGE_BUCKETS = {
    "student-photos",
    "system-assets",
}


def normalize_storage_object_path_web(value):
    return str(value or "").replace("\\", "/").strip("/")


def storage_item_is_folder_web(item):
    if not isinstance(item, dict):
        return False

    if item.get("id"):
        return False

    metadata = item.get("metadata")

    if isinstance(metadata, dict):
        if metadata.get("size") not in [None, ""]:
            return False

    return True


def list_storage_directory_web(
    bucket_name,
    folder_path="",
):
    folder_path = normalize_storage_object_path_web(
        folder_path
    )

    all_items = []
    offset = 0
    page_size = 1000

    while True:
        options = {
            "limit": page_size,
            "offset": offset,
            "sortBy": {
                "column": "name",
                "order": "asc",
            },
        }

        batch = (
            supabase.storage
            .from_(bucket_name)
            .list(folder_path, options)
            or []
        )

        all_items.extend(batch)

        if len(batch) < page_size:
            break

        offset += page_size

    return all_items


def list_all_storage_files_web(bucket_name):
    files = []
    folders_to_scan = [""]

    while folders_to_scan:
        current_folder = folders_to_scan.pop(0)

        for item in list_storage_directory_web(
            bucket_name,
            current_folder,
        ):
            item_name = str(
                item.get("name") or ""
            ).strip()

            if not item_name:
                continue

            object_path = normalize_storage_object_path_web(
                f"{current_folder}/{item_name}"
            )

            if storage_item_is_folder_web(item):
                folders_to_scan.append(object_path)
                continue

            metadata = item.get("metadata") or {}

            try:
                size_bytes = int(
                    metadata.get("size")
                    or item.get("size")
                    or 0
                )
            except Exception:
                size_bytes = 0

            files.append({
                "path": object_path,
                "size": size_bytes,
                "size_text": format_file_size_web(
                    size_bytes
                ),
                "mime_type": (
                    metadata.get("mimetype")
                    or metadata.get("contentType")
                    or ""
                ),
            })

    files.sort(
        key=lambda item: item["path"].lower()
    )

    return files


def get_manifest_bucket_item_web(
    manifest_id,
    bucket_name,
):
    try:
        rows = (
            supabase.table(
                BACKUP_MANIFEST_ITEM_TABLE
            )
            .select("*")
            .eq("manifest_id", manifest_id)
            .eq("item_type", "bucket")
            .eq("item_name", bucket_name)
            .limit(1)
            .execute()
            .data
            or []
        )

        return rows[0] if rows else {}

    except Exception as e:
        print(
            "[GET MANIFEST BUCKET ITEM ERROR]",
            repr(e),
        )
        return {}


def load_backup_bucket_index_web(
    manifest,
    bucket_item,
    bucket_name,
):
    backup_root = get_backup_local_root_web(
        manifest
    )

    bucket_backup_path = str(
        (bucket_item or {}).get("backup_path")
        or f"storage_exports/{bucket_name}"
    ).strip()

    bucket_directory = safe_backup_relative_path_web(
        backup_root,
        bucket_backup_path,
    )

    index_file = (
        bucket_directory
        / "_bucket_manifest.json"
    )

    raw_index = load_json_file_web(
        index_file
    )

    file_entries = []

    for item in (
        raw_index.get("files")
        if isinstance(raw_index, dict)
        else []
    ) or []:
        if not isinstance(item, dict):
            continue

        object_path = normalize_storage_object_path_web(
            item.get("path")
        )

        if not object_path:
            continue

        # File kỹ thuật của bản backup không phải object Storage.
        if object_path == "_bucket_manifest.json":
            continue

        try:
            size_bytes = int(
                item.get("size") or 0
            )
        except Exception:
            size_bytes = 0

        file_entries.append({
            "path": object_path,
            "backup_path": str(
                item.get("backup_path")
                or (
                    f"{bucket_backup_path}/"
                    f"{object_path}"
                )
            ).strip(),
            "size": size_bytes,
            "size_text": format_file_size_web(
                size_bytes
            ),
            "sha256": str(
                item.get("sha256") or ""
            ).strip(),
            "mime_type": str(
                item.get("mime_type") or ""
            ).strip(),
        })

    file_entries.sort(
        key=lambda item: item["path"].lower()
    )

    return {
        "backup_root": backup_root,
        "bucket_directory": bucket_directory,
        "index_file": index_file,
        "files": file_entries,
    }


def compare_storage_bucket_web(
    backup_files,
    current_files,
):
    backup_map = {
        item["path"]: item
        for item in backup_files or []
    }

    current_map = {
        item["path"]: item
        for item in current_files or []
    }

    missing_files = []
    existing_files = []
    current_only_files = []

    for object_path, backup_item in backup_map.items():
        if object_path in current_map:
            existing_files.append(
                backup_item
            )
        else:
            missing_files.append(
                backup_item
            )

    for object_path, current_item in current_map.items():
        if object_path not in backup_map:
            current_only_files.append(
                current_item
            )

    return {
        "backup_count": len(backup_map),
        "current_count": len(current_map),
        "missing_count": len(missing_files),
        "existing_count": len(existing_files),
        "current_only_count": len(
            current_only_files
        ),
        "missing_files": missing_files,
        "existing_files": existing_files,
        "current_only_files": current_only_files,
    }


def guess_storage_content_type_web(
    object_path,
    fallback="",
):
    fallback = str(fallback or "").strip()

    if fallback:
        return fallback

    extension = Path(
        str(object_path or "")
    ).suffix.lower()

    content_type_map = {
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".png": "image/png",
        ".webp": "image/webp",
        ".gif": "image/gif",
        ".svg": "image/svg+xml",
        ".pdf": "application/pdf",
        ".json": "application/json",
        ".txt": "text/plain",
    }

    return content_type_map.get(
        extension,
        "application/octet-stream",
    )


def storage_object_exists_web(
    bucket_name,
    object_path,
):
    object_path = normalize_storage_object_path_web(
        object_path
    )

    parent_folder = (
        object_path.rsplit("/", 1)[0]
        if "/" in object_path
        else ""
    )

    file_name = (
        object_path.rsplit("/", 1)[-1]
    )

    for item in list_storage_directory_web(
        bucket_name,
        parent_folder,
    ):
        if storage_item_is_folder_web(item):
            continue

        if str(item.get("name") or "").strip() == file_name:
            return True

    return False


@app.get(
    "/backup-restore/manifest/"
    "<manifest_id>/storage/<bucket_name>"
)
def backup_restore_compare_storage(
    manifest_id,
    bucket_name,
):
    if not is_restore_area_unlocked():
        return redirect(
            url_for(
                "backup_restore_security",
                next=request.path,
            )
        )

    bucket_name = str(
        bucket_name or ""
    ).strip()

    if bucket_name not in BACKUP_RESTORE_STORAGE_BUCKETS:
        flash(
            f"Bucket {bucket_name} chưa được phép phục hồi.",
            "danger",
        )
        return redirect(
            url_for(
                "backup_restore_manifest_detail",
                manifest_id=manifest_id,
            )
        )

    manifest = get_backup_manifest_by_id_web(
        manifest_id
    )

    bucket_item = get_manifest_bucket_item_web(
        manifest_id,
        bucket_name,
    )

    if not manifest or not bucket_item:
        flash(
            "Không tìm thấy manifest hoặc bucket backup.",
            "danger",
        )
        return redirect(
            url_for(
                "backup_restore_manifest_detail",
                manifest_id=manifest_id,
            )
        )

    try:
        backup_context = (
            load_backup_bucket_index_web(
                manifest,
                bucket_item,
                bucket_name,
            )
        )

        current_files = (
            list_all_storage_files_web(
                bucket_name
            )
        )

        compare_result = (
            compare_storage_bucket_web(
                backup_context["files"],
                current_files,
            )
        )

        log_restore_history(
            action_type="compare_backup_storage",
            status="success",
            backup_file=manifest.get(
                "backup_name"
            ),
            selected_items={
                "manifest_id": manifest_id,
                "bucket": bucket_name,
                "backup_count": (
                    compare_result[
                        "backup_count"
                    ]
                ),
                "missing_count": (
                    compare_result[
                        "missing_count"
                    ]
                ),
            },
            restore_mode="preview_only",
        )

        return render_template(
            "backup_restore_compare_storage.html",
            manifest=manifest,
            bucket_item=bucket_item,
            bucket_name=bucket_name,
            compare_result=compare_result,
        )

    except Exception as e:
        print(
            "[COMPARE STORAGE ERROR]",
            bucket_name,
            repr(e),
        )

        flash(
            f"Không so sánh được bucket "
            f"{bucket_name}: {e}",
            "danger",
        )

        return redirect(
            url_for(
                "backup_restore_manifest_detail",
                manifest_id=manifest_id,
            )
        )


@app.post(
    "/backup-restore/manifest/"
    "<manifest_id>/storage/"
    "<bucket_name>/restore-missing"
)
def backup_restore_storage_restore_missing(
    manifest_id,
    bucket_name,
):
    if not is_restore_area_unlocked():
        return redirect(
            url_for(
                "backup_restore_security",
                next=request.path,
            )
        )

    bucket_name = str(
        bucket_name or ""
    ).strip()

    if bucket_name not in BACKUP_RESTORE_STORAGE_BUCKETS:
        flash(
            f"Bucket {bucket_name} chưa được phép phục hồi.",
            "danger",
        )
        return redirect(
            url_for(
                "backup_restore_manifest_detail",
                manifest_id=manifest_id,
            )
        )

    selected_paths = []

    for raw_path in request.form.getlist(
        "selected_paths"
    ):
        object_path = normalize_storage_object_path_web(
            raw_path
        )

        if (
            object_path
            and object_path not in selected_paths
        ):
            selected_paths.append(
                object_path
            )

    if not selected_paths:
        flash(
            "Ken chưa chọn file Storage cần phục hồi.",
            "danger",
        )
        return redirect(
            url_for(
                "backup_restore_compare_storage",
                manifest_id=manifest_id,
                bucket_name=bucket_name,
            )
        )

    manifest = get_backup_manifest_by_id_web(
        manifest_id
    )

    bucket_item = get_manifest_bucket_item_web(
        manifest_id,
        bucket_name,
    )

    if not manifest or not bucket_item:
        flash(
            "Không tìm thấy manifest hoặc bucket backup.",
            "danger",
        )
        return redirect(
            url_for(
                "backup_restore_manifest_detail",
                manifest_id=manifest_id,
            )
        )

    restored = []
    skipped = []
    failed = []

    try:
        backup_context = (
            load_backup_bucket_index_web(
                manifest,
                bucket_item,
                bucket_name,
            )
        )

        backup_map = {
            item["path"]: item
            for item in backup_context["files"]
        }

        for object_path in selected_paths:
            backup_item = backup_map.get(
                object_path
            )

            if not backup_item:
                skipped.append({
                    "path": object_path,
                    "reason": (
                        "File không còn tồn tại "
                        "trong chỉ mục backup."
                    ),
                })
                continue

            try:
                # Kiểm tra lại ngay trước khi upload.
                if storage_object_exists_web(
                    bucket_name,
                    object_path,
                ):
                    skipped.append({
                        "path": object_path,
                        "reason": (
                            "File đã tồn tại trên Supabase."
                        ),
                    })
                    continue

                local_file = safe_backup_relative_path_web(
                    backup_context["backup_root"],
                    backup_item["backup_path"],
                )

                if not local_file.is_file():
                    raise FileNotFoundError(
                        f"Không tìm thấy file backup: "
                        f"{local_file}"
                    )

                expected_sha256 = str(
                    backup_item.get("sha256") or ""
                ).strip()

                if expected_sha256:
                    actual_sha256 = sha256_file(
                        local_file
                    )

                    if actual_sha256 != expected_sha256:
                        raise ValueError(
                            "Checksum file backup không khớp."
                        )

                content = local_file.read_bytes()
                content_type = (
                    guess_storage_content_type_web(
                        object_path,
                        backup_item.get(
                            "mime_type"
                        ),
                    )
                )

                (
                    supabase.storage
                    .from_(bucket_name)
                    .upload(
                        object_path,
                        content,
                        {
                            "content-type": content_type,
                            "upsert": "false",
                        },
                    )
                )

                restored.append({
                    "path": object_path,
                    "size": len(content),
                    "sha256": expected_sha256,
                })

            except Exception as file_error:
                failed.append({
                    "path": object_path,
                    "error": str(file_error),
                })

        log_restore_history(
            action_type=(
                "restore_storage_missing_files"
            ),
            status=(
                "success"
                if not failed
                else "failed"
            ),
            backup_file=manifest.get(
                "backup_name"
            ),
            selected_items={
                "manifest_id": manifest_id,
                "bucket": bucket_name,
                "requested_paths": selected_paths,
                "restored": restored,
                "skipped": skipped,
                "failed": failed,
                "safety": {
                    "overwrite": False,
                    "delete": False,
                    "mode": (
                        "restore_missing_files_only"
                    ),
                },
            },
            restore_mode=(
                "restore_missing_files_only"
            ),
            error_message=(
                f"Có {len(failed)} file lỗi."
                if failed
                else None
            ),
        )

        if restored:
            flash(
                f"Đã phục hồi {len(restored)} "
                f"file còn thiếu vào bucket "
                f"{bucket_name}.",
                "success",
            )

        if skipped:
            flash(
                f"Đã bỏ qua {len(skipped)} file "
                f"đã tồn tại hoặc không còn hợp lệ.",
                "warning",
            )

        if failed:
            flash(
                f"Có {len(failed)} file phục hồi lỗi.",
                "danger",
            )

        if not restored and not failed:
            flash(
                "Không còn file cần phục hồi.",
                "warning",
            )

    except Exception as e:
        print(
            "[RESTORE STORAGE ERROR]",
            bucket_name,
            repr(e),
        )

        flash(
            f"Không thể phục hồi Storage: {e}",
            "danger",
        )

    return redirect(
        url_for(
            "backup_restore_compare_storage",
            manifest_id=manifest_id,
            bucket_name=bucket_name,
        )
    )

# =========================================================
# BACKUP & RESTORE - MÃ NGUỒN ỨNG DỤNG
# So sánh theo đường dẫn, dung lượng và SHA-256.
# =========================================================

APP_RESTORE_BLOCKED_PATH_PARTS = {
    ".git",
    ".env",
    "venv",
    ".venv",
    "__pycache__",
    "node_modules",
    "restore_rollback",
}

APP_RESTORE_BLOCKED_FILE_NAMES = {
    ".env",
    "rclone.conf",
    "_app_manifest.json",
}


def normalize_app_relative_path_web(value):
    value = str(value or "").replace("\\", "/").strip("/")

    if not value:
        return ""

    pure_path = Path(value)

    if pure_path.is_absolute():
        raise ValueError("Đường dẫn mã nguồn tuyệt đối không hợp lệ.")

    if ".." in pure_path.parts:
        raise ValueError("Đường dẫn mã nguồn không an toàn.")

    return pure_path.as_posix()


def is_app_restore_path_allowed_web(relative_path):
    relative_path = normalize_app_relative_path_web(
        relative_path
    )

    if not relative_path:
        return False

    parts = Path(relative_path).parts

    if any(
        part in APP_RESTORE_BLOCKED_PATH_PARTS
        for part in parts
    ):
        return False

    if Path(relative_path).name in APP_RESTORE_BLOCKED_FILE_NAMES:
        return False

    return True


def get_manifest_app_item_web(
    manifest_id,
    app_name,
):
    try:
        rows = (
            supabase.table(
                BACKUP_MANIFEST_ITEM_TABLE
            )
            .select("*")
            .eq("manifest_id", manifest_id)
            .eq("item_type", "app")
            .eq("item_name", app_name)
            .limit(1)
            .execute()
            .data
            or []
        )

        return rows[0] if rows else {}

    except Exception as e:
        print("[GET MANIFEST APP ITEM ERROR]", repr(e))
        return {}


def load_backup_app_index_web(
    manifest,
    app_item,
):
    backup_root = get_backup_local_root_web(
        manifest
    )

    app_backup_path = str(
        (app_item or {}).get("backup_path")
        or "app_exports/application"
    ).strip()

    app_directory = safe_backup_relative_path_web(
        backup_root,
        app_backup_path,
    )

    index_file = app_directory / "_app_manifest.json"
    raw_index = load_json_file_web(index_file)

    file_entries = []

    for item in (
        raw_index.get("files")
        if isinstance(raw_index, dict)
        else []
    ) or []:
        if not isinstance(item, dict):
            continue

        relative_path = normalize_app_relative_path_web(
            item.get("path")
        )

        if (
            not relative_path
            or not is_app_restore_path_allowed_web(
                relative_path
            )
        ):
            continue

        try:
            file_size = int(
                item.get("size") or 0
            )
        except Exception:
            file_size = 0

        file_entries.append({
            "path": relative_path,
            "backup_path": str(
                item.get("backup_path")
                or (
                    f"{app_backup_path}/"
                    f"{relative_path}"
                )
            ).strip(),
            "size": file_size,
            "sha256": str(
                item.get("sha256") or ""
            ).strip(),
        })

    file_entries.sort(
        key=lambda item: item["path"].lower()
    )

    return {
        "backup_root": backup_root,
        "app_directory": app_directory,
        "index_file": index_file,
        "files": file_entries,
    }


def list_current_app_files_web():
    file_entries = []

    for file_path in BASE_DIR.rglob("*"):
        if not file_path.is_file():
            continue

        try:
            relative_path = file_path.relative_to(
                BASE_DIR
            ).as_posix()
        except Exception:
            continue

        if not is_app_restore_path_allowed_web(
            relative_path
        ):
            continue

        file_entries.append({
            "path": relative_path,
            "size": file_path.stat().st_size,
            "sha256": sha256_file(file_path),
        })

    file_entries.sort(
        key=lambda item: item["path"].lower()
    )

    return file_entries


def compare_app_files_web(
    backup_files,
    current_files,
):
    backup_map = {
        item["path"]: item
        for item in backup_files or []
    }

    current_map = {
        item["path"]: item
        for item in current_files or []
    }

    missing_files = []
    changed_files = []
    same_files = []
    current_only_files = []

    for relative_path, backup_item in backup_map.items():
        current_item = current_map.get(
            relative_path
        )

        base_info = {
            "path": relative_path,
            "backup_size": int(
                backup_item.get("size") or 0
            ),
            "backup_size_text": format_file_size_web(
                backup_item.get("size") or 0
            ),
            "backup_sha256": backup_item.get(
                "sha256"
            ) or "",
            "backup_path": backup_item.get(
                "backup_path"
            ) or "",
        }

        if not current_item:
            missing_files.append(base_info)
            continue

        current_size = int(
            current_item.get("size") or 0
        )
        current_sha256 = str(
            current_item.get("sha256") or ""
        )

        base_info.update({
            "current_size": current_size,
            "current_size_text": format_file_size_web(
                current_size
            ),
            "current_sha256": current_sha256,
        })

        if (
            str(base_info["backup_sha256"])
            == current_sha256
        ):
            same_files.append(base_info)
        else:
            changed_files.append(base_info)

    for relative_path, current_item in current_map.items():
        if relative_path in backup_map:
            continue

        current_size = int(
            current_item.get("size") or 0
        )

        current_only_files.append({
            "path": relative_path,
            "current_size": current_size,
            "current_size_text": format_file_size_web(
                current_size
            ),
            "current_sha256": current_item.get(
                "sha256"
            ) or "",
        })

    return {
        "backup_count": len(backup_map),
        "current_count": len(current_map),
        "missing_count": len(missing_files),
        "changed_count": len(changed_files),
        "same_count": len(same_files),
        "current_only_count": len(
            current_only_files
        ),
        "missing_files": missing_files,
        "changed_files": changed_files,
        "same_files": same_files,
        "current_only_files": current_only_files,
    }


def create_app_rollback_directory_web():
    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S_%f"
    )

    rollback_root = (
        BASE_DIR
        / "restore_rollback"
        / timestamp
    )

    rollback_root.mkdir(
        parents=True,
        exist_ok=True,
    )

    return rollback_root


def copy_file_to_rollback_web(
    current_file,
    relative_path,
    rollback_root,
):
    if not current_file.is_file():
        return None

    rollback_file = (
        rollback_root
        / relative_path
    )

    rollback_file.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    shutil.copy2(
        current_file,
        rollback_file,
    )

    return rollback_file


def validate_restored_python_file_web(file_path):
    if file_path.suffix.lower() != ".py":
        return

    result = subprocess.run(
        [
            sys.executable,
            "-m",
            "py_compile",
            str(file_path),
        ],
        capture_output=True,
        text=True,
        timeout=60,
        check=False,
    )

    if result.returncode != 0:
        error_text = (
            result.stderr
            or result.stdout
            or "Python compile failed."
        ).strip()

        raise ValueError(error_text)


def restore_one_app_file_web(
    backup_root,
    backup_item,
    rollback_root,
    allow_overwrite,
):
    relative_path = normalize_app_relative_path_web(
        backup_item.get("path")
    )

    if not is_app_restore_path_allowed_web(
        relative_path
    ):
        raise ValueError(
            f"File bị chặn phục hồi: {relative_path}"
        )

    backup_file = safe_backup_relative_path_web(
        backup_root,
        backup_item.get("backup_path"),
    )

    if not backup_file.is_file():
        raise FileNotFoundError(
            f"Không tìm thấy file backup: {backup_file}"
        )

    expected_sha256 = str(
        backup_item.get("sha256") or ""
    ).strip()

    if expected_sha256:
        actual_sha256 = sha256_file(
            backup_file
        )

        if actual_sha256 != expected_sha256:
            raise ValueError(
                "Checksum file backup không khớp."
            )

    current_file = (
        BASE_DIR
        / relative_path
    ).resolve()

    try:
        current_file.relative_to(
            BASE_DIR.resolve()
        )
    except ValueError:
        raise ValueError(
            "Đường dẫn đích nằm ngoài thư mục ứng dụng."
        )

    existed_before = current_file.exists()

    if existed_before and not allow_overwrite:
        return {
            "status": "skipped",
            "reason": "File hiện tại đã tồn tại.",
        }

    rollback_file = None

    if existed_before:
        rollback_file = copy_file_to_rollback_web(
            current_file,
            relative_path,
            rollback_root,
        )

    current_file.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    shutil.copy2(
        backup_file,
        current_file,
    )

    try:
        validate_restored_python_file_web(
            current_file
        )

    except Exception:
        if rollback_file and rollback_file.is_file():
            shutil.copy2(
                rollback_file,
                current_file,
            )
        elif current_file.exists():
            current_file.unlink()

        raise

    return {
        "status": "restored",
        "path": relative_path,
        "rollback_path": (
            str(rollback_file)
            if rollback_file
            else None
        ),
        "overwritten": existed_before,
    }


@app.get(
    "/backup-restore/manifest/"
    "<manifest_id>/app/<app_name>"
)
def backup_restore_compare_app(
    manifest_id,
    app_name,
):
    if not is_restore_area_unlocked():
        return redirect(
            url_for(
                "backup_restore_security",
                next=request.path,
            )
        )

    app_name = str(
        app_name or ""
    ).strip()

    manifest = get_backup_manifest_by_id_web(
        manifest_id
    )

    app_item = get_manifest_app_item_web(
        manifest_id,
        app_name,
    )

    if not manifest or not app_item:
        flash(
            "Không tìm thấy manifest hoặc mã nguồn backup.",
            "danger",
        )
        return redirect(
            url_for(
                "backup_restore_manifest_detail",
                manifest_id=manifest_id,
            )
        )

    try:
        backup_context = (
            load_backup_app_index_web(
                manifest,
                app_item,
            )
        )

        current_files = (
            list_current_app_files_web()
        )

        compare_result = compare_app_files_web(
            backup_context["files"],
            current_files,
        )

        log_restore_history(
            action_type="compare_backup_app",
            status="success",
            backup_file=manifest.get(
                "backup_name"
            ),
            selected_items={
                "manifest_id": manifest_id,
                "app_name": app_name,
                "missing_count": compare_result[
                    "missing_count"
                ],
                "changed_count": compare_result[
                    "changed_count"
                ],
            },
            restore_mode="preview_only",
        )

        return render_template(
            "backup_restore_compare_app.html",
            manifest=manifest,
            app_item=app_item,
            app_name=app_name,
            current_app_root=str(BASE_DIR),
            compare_result=compare_result,
        )

    except Exception as e:
        print(
            "[COMPARE APP ERROR]",
            repr(e),
        )

        flash(
            f"Không so sánh được mã nguồn: {e}",
            "danger",
        )

        return redirect(
            url_for(
                "backup_restore_manifest_detail",
                manifest_id=manifest_id,
            )
        )


def restore_selected_app_files_route_web(
    manifest_id,
    app_name,
    allow_overwrite,
):
    if not is_restore_area_unlocked():
        return redirect(
            url_for(
                "backup_restore_security",
                next=request.path,
            )
        )

    selected_paths = []

    for raw_path in request.form.getlist(
        "selected_paths"
    ):
        try:
            relative_path = normalize_app_relative_path_web(
                raw_path
            )
        except Exception:
            continue

        if (
            relative_path
            and relative_path not in selected_paths
        ):
            selected_paths.append(
                relative_path
            )

    if not selected_paths:
        flash(
            "Ken chưa chọn file mã nguồn cần phục hồi.",
            "danger",
        )
        return redirect(
            url_for(
                "backup_restore_compare_app",
                manifest_id=manifest_id,
                app_name=app_name,
            )
        )

    manifest = get_backup_manifest_by_id_web(
        manifest_id
    )

    app_item = get_manifest_app_item_web(
        manifest_id,
        app_name,
    )

    if not manifest or not app_item:
        flash(
            "Không tìm thấy manifest hoặc mã nguồn backup.",
            "danger",
        )
        return redirect(
            url_for(
                "backup_restore_manifest_detail",
                manifest_id=manifest_id,
            )
        )

    restored = []
    skipped = []
    failed = []

    try:
        backup_context = (
            load_backup_app_index_web(
                manifest,
                app_item,
            )
        )

        backup_map = {
            item["path"]: item
            for item in backup_context["files"]
        }

        rollback_root = (
            create_app_rollback_directory_web()
        )

        for relative_path in selected_paths:
            backup_item = backup_map.get(
                relative_path
            )

            if not backup_item:
                skipped.append({
                    "path": relative_path,
                    "reason": "File không còn trong backup.",
                })
                continue

            try:
                result = restore_one_app_file_web(
                    backup_context["backup_root"],
                    backup_item,
                    rollback_root,
                    allow_overwrite=allow_overwrite,
                )

                if result.get("status") == "restored":
                    restored.append(result)
                else:
                    skipped.append({
                        "path": relative_path,
                        "reason": result.get(
                            "reason"
                        ) or "Đã bỏ qua.",
                    })

            except Exception as file_error:
                failed.append({
                    "path": relative_path,
                    "error": str(file_error),
                })

        log_restore_history(
            action_type=(
                "restore_app_changed_files"
                if allow_overwrite
                else "restore_app_missing_files"
            ),
            status=(
                "success"
                if not failed
                else "failed"
            ),
            backup_file=manifest.get(
                "backup_name"
            ),
            selected_items={
                "manifest_id": manifest_id,
                "app_name": app_name,
                "requested_paths": selected_paths,
                "restored": restored,
                "skipped": skipped,
                "failed": failed,
                "rollback_root": str(
                    rollback_root
                ),
                "safety": {
                    "delete": False,
                    "overwrite": allow_overwrite,
                    "python_compile_check": True,
                },
            },
            restore_mode=(
                "restore_changed_with_rollback"
                if allow_overwrite
                else "restore_missing_only"
            ),
            error_message=(
                f"Có {len(failed)} file lỗi."
                if failed
                else None
            ),
        )

        if restored:
            flash(
                f"Đã phục hồi {len(restored)} file mã nguồn. "
                f"Bản dự phòng nằm tại {rollback_root}.",
                "success",
            )

        if skipped:
            flash(
                f"Đã bỏ qua {len(skipped)} file.",
                "warning",
            )

        if failed:
            flash(
                f"Có {len(failed)} file phục hồi lỗi.",
                "danger",
            )

        if not restored and not failed:
            flash(
                "Không có file nào được phục hồi.",
                "warning",
            )

    except Exception as e:
        print(
            "[RESTORE APP ERROR]",
            repr(e),
        )

        flash(
            f"Không thể phục hồi mã nguồn: {e}",
            "danger",
        )

    return redirect(
        url_for(
            "backup_restore_compare_app",
            manifest_id=manifest_id,
            app_name=app_name,
        )
    )


@app.post(
    "/backup-restore/manifest/"
    "<manifest_id>/app/"
    "<app_name>/restore-missing"
)
def backup_restore_app_restore_missing(
    manifest_id,
    app_name,
):
    return restore_selected_app_files_route_web(
        manifest_id,
        app_name,
        allow_overwrite=False,
    )


@app.post(
    "/backup-restore/manifest/"
    "<manifest_id>/app/"
    "<app_name>/restore-changed"
)
def backup_restore_app_restore_changed(
    manifest_id,
    app_name,
):
    return restore_selected_app_files_route_web(
        manifest_id,
        app_name,
        allow_overwrite=True,
    )

# =========================================================
# BACKUP & RESTORE - MỘT NGUỒN DUY NHẤT
# Đọc manifest.json trực tiếp trong file tar.gz trên Drive.
#
# manifest_id trong các route cũ hiện được dùng như backup_name.
# Ví dụ:
# phungtkdsystem_full_2026-07-16_12-30.tar.gz
# =========================================================

BACKUP_RESTORE_CACHE_DIR = Path(
    os.environ.get(
        "BACKUP_RESTORE_CACHE_DIR",
        "/var/cache/phungtkdsystem/backup_restore",
    )
)

BACKUP_RCLONE_BIN = os.environ.get(
    "RCLONE_BIN",
    "/usr/bin/rclone",
)

BACKUP_RCLONE_CONFIG = os.environ.get(
    "RCLONE_CONFIG",
    "/root/.config/rclone/rclone.conf",
)


def normalize_backup_archive_name_web(value):
    """
    Chỉ chấp nhận đúng tên file backup của hệ thống.
    Chặn dấu /, .. và các tên file tùy ý.
    """
    backup_name = str(value or "").strip()

    if not re.fullmatch(
        r"phungtkdsystem_full_"
        r"\d{4}-\d{2}-\d{2}_"
        r"\d{2}-\d{2}\.tar\.gz",
        backup_name,
    ):
        raise ValueError(
            "Tên file backup không hợp lệ."
        )

    return backup_name


def get_backup_cache_directory_web(backup_name):
    """
    Mỗi file backup có một thư mục cache riêng.
    Cache nằm ngoài thư mục mã nguồn để không bị backup lồng.
    """
    backup_name = normalize_backup_archive_name_web(
        backup_name
    )

    cache_key = backup_name[:-7]

    cache_directory = (
        BACKUP_RESTORE_CACHE_DIR
        / cache_key
    )

    return cache_directory


def get_backup_cache_archive_web(backup_name):
    backup_name = normalize_backup_archive_name_web(
        backup_name
    )

    cache_directory = (
        get_backup_cache_directory_web(
            backup_name
        )
    )

    return cache_directory / backup_name


def ensure_tar_member_is_safe_web(
    extract_root,
    member,
):
    """
    Chặn:
    - ../../file
    - đường dẫn tuyệt đối
    - symbolic link
    - hard link
    - file trỏ ra ngoài thư mục cache
    """
    extract_root = Path(extract_root).resolve()

    member_name = str(
        member.name or ""
    ).replace("\\", "/")

    if not member_name:
        raise ValueError(
            "File backup có thành phần không hợp lệ."
        )

    pure_path = Path(member_name)

    if pure_path.is_absolute():
        raise ValueError(
            "File backup chứa đường dẫn tuyệt đối."
        )

    if ".." in pure_path.parts:
        raise ValueError(
            "File backup chứa đường dẫn không an toàn."
        )

    if member.issym() or member.islnk():
        raise ValueError(
            "File backup chứa liên kết không được phép."
        )

    target_path = (
        extract_root
        / member_name
    ).resolve()

    try:
        target_path.relative_to(
            extract_root
        )
    except ValueError:
        raise ValueError(
            "File backup có dữ liệu nằm ngoài thư mục giải nén."
        )


def safely_extract_backup_archive_web(
    archive_path,
    extract_root,
):
    """
    Giải nén archive sau khi kiểm tra toàn bộ đường dẫn.
    """
    archive_path = Path(archive_path)
    extract_root = Path(extract_root)

    if not archive_path.is_file():
        raise FileNotFoundError(
            f"Không tìm thấy file backup: {archive_path}"
        )

    extract_root.mkdir(
        parents=True,
        exist_ok=True,
    )

    with tarfile.open(
        archive_path,
        mode="r:gz",
    ) as archive:
        members = archive.getmembers()

        if not members:
            raise ValueError(
                "File backup không có dữ liệu."
            )

        for member in members:
            ensure_tar_member_is_safe_web(
                extract_root,
                member,
            )

        archive.extractall(
            path=extract_root,
            members=members,
        )


def download_backup_from_drive_web(
    backup_name,
    destination_file,
):
    """
    Tải đúng một file backup từ Google Drive bằng rclone.
    """
    backup_name = normalize_backup_archive_name_web(
        backup_name
    )

    destination_file = Path(
        destination_file
    )

    destination_file.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    remote_file = (
        f"{BACKUP_REMOTE_DIR}/"
        f"{backup_name}"
    )

    command = [
        BACKUP_RCLONE_BIN,
        "copyto",
        remote_file,
        str(destination_file),
        "--config",
        BACKUP_RCLONE_CONFIG,
    ]

    result = subprocess.run(
        command,
        capture_output=True,
        text=True,
        timeout=300,
        check=False,
    )

    if result.returncode != 0:
        error_text = (
            result.stderr
            or result.stdout
            or "Không tải được file backup từ Google Drive."
        ).strip()

        raise RuntimeError(error_text)

    if not destination_file.is_file():
        raise FileNotFoundError(
            "rclone chạy xong nhưng không tìm thấy file đã tải."
        )

    if destination_file.stat().st_size <= 0:
        raise ValueError(
            "File backup tải về có dung lượng bằng 0."
        )


def prepare_backup_archive_web(
    backup_name,
):
    """
    Bảo đảm file đã được tải, giải nén và có manifest.json.

    Nếu cache đã hoàn chỉnh thì dùng lại, không tải lại.
    """
    backup_name = normalize_backup_archive_name_web(
        backup_name
    )

    cache_directory = (
        get_backup_cache_directory_web(
            backup_name
        )
    )

    archive_file = (
        get_backup_cache_archive_web(
            backup_name
        )
    )

    extract_root = (
        cache_directory
        / "extracted"
    )

    manifest_file = (
        extract_root
        / "manifest.json"
    )

    ready_marker = (
        cache_directory
        / ".ready"
    )

    if (
        ready_marker.is_file()
        and manifest_file.is_file()
    ):
        return {
            "backup_name": backup_name,
            "cache_directory": cache_directory,
            "archive_file": archive_file,
            "extract_root": extract_root,
            "manifest_file": manifest_file,
        }

    BACKUP_RESTORE_CACHE_DIR.mkdir(
        parents=True,
        exist_ok=True,
    )

    temporary_archive = (
        cache_directory
        / f"{backup_name}.downloading"
    )

    if cache_directory.exists():
        shutil.rmtree(
            cache_directory
        )

    cache_directory.mkdir(
        parents=True,
        exist_ok=True,
    )

    try:
        download_backup_from_drive_web(
            backup_name,
            temporary_archive,
        )

        temporary_archive.replace(
            archive_file
        )

        safely_extract_backup_archive_web(
            archive_file,
            extract_root,
        )

        if not manifest_file.is_file():
            raise FileNotFoundError(
                "File backup không có manifest.json."
            )

        required_paths = [
            extract_root / "database_exports",
            extract_root / "storage_exports",
            extract_root / "app_exports",
        ]

        missing_paths = [
            path.name
            for path in required_paths
            if not path.exists()
        ]

        if missing_paths:
            raise FileNotFoundError(
                "File backup thiếu thành phần: "
                + ", ".join(missing_paths)
            )

        ready_marker.write_text(
            datetime.now(
                timezone.utc
            ).isoformat(),
            encoding="utf-8",
        )

        return {
            "backup_name": backup_name,
            "cache_directory": cache_directory,
            "archive_file": archive_file,
            "extract_root": extract_root,
            "manifest_file": manifest_file,
        }

    except Exception:
        if cache_directory.exists():
            shutil.rmtree(
                cache_directory,
                ignore_errors=True,
            )

        raise


def load_backup_manifest_from_archive_web(
    backup_name,
):
    """
    Đọc manifest.json trong đúng file backup đã chọn.
    """
    context = prepare_backup_archive_web(
        backup_name
    )

    manifest = load_json_file_web(
        context["manifest_file"]
    )

    if not isinstance(manifest, dict):
        raise ValueError(
            "manifest.json không đúng cấu trúc."
        )

    manifest_backup_name = str(
        manifest.get("backup_name") or ""
    ).strip()

    if manifest_backup_name != context["backup_name"]:
        raise ValueError(
            "Tên trong manifest không khớp tên file backup."
        )

    result = dict(manifest)

    # Giữ tương thích với HTML và các route cũ.
    # Trước đây id là UUID Supabase.
    # Bây giờ id chính là tên file backup.
    result["id"] = context["backup_name"]
    result["local_extract_path"] = str(
        context["extract_root"]
    )
    result["local_archive_path"] = str(
        context["archive_file"]
    )

    if not result.get("file_size"):
        result["file_size"] = (
            context["archive_file"]
            .stat()
            .st_size
        )

    return result


def get_backup_manifest_by_id_web(
    manifest_id,
):
    """
    Ghi đè hàm cũ:
    Không còn đọc backup_manifests trên Supabase.

    manifest_id hiện chính là tên file tar.gz.
    """
    try:
        return load_backup_manifest_from_archive_web(
            manifest_id
        )

    except Exception as error:
        print(
            "[READ MANIFEST FROM ARCHIVE ERROR]",
            repr(error),
        )

        return {}


def get_backup_manifest_items_web(
    manifest_id,
):
    """
    Gộp ba nhóm trong manifest.json thành danh sách item.
    """
    manifest = get_backup_manifest_by_id_web(
        manifest_id
    )

    if not manifest:
        return []

    items = []

    for group_name in [
        "tables",
        "storage",
        "application",
    ]:
        group_items = manifest.get(
            group_name
        ) or []

        if not isinstance(
            group_items,
            list,
        ):
            continue

        for item in group_items:
            if isinstance(item, dict):
                items.append(
                    dict(item)
                )

    items.sort(
        key=lambda item: (
            str(
                item.get("item_type")
                or ""
            ),
            str(
                item.get("item_name")
                or ""
            ),
        )
    )

    return items


def get_manifest_table_item_web(
    manifest_id,
    table_name,
):
    table_name = str(
        table_name or ""
    ).strip()

    manifest = get_backup_manifest_by_id_web(
        manifest_id
    )

    for item in (
        manifest.get("tables")
        if manifest
        else []
    ) or []:
        if (
            isinstance(item, dict)
            and item.get("item_type") == "table"
            and str(
                item.get("item_name") or ""
            ).strip() == table_name
        ):
            return dict(item)

    return {}


def get_manifest_bucket_item_web(
    manifest_id,
    bucket_name,
):
    bucket_name = str(
        bucket_name or ""
    ).strip()

    manifest = get_backup_manifest_by_id_web(
        manifest_id
    )

    for item in (
        manifest.get("storage")
        if manifest
        else []
    ) or []:
        if (
            isinstance(item, dict)
            and item.get("item_type") == "bucket"
            and str(
                item.get("item_name") or ""
            ).strip() == bucket_name
        ):
            return dict(item)

    return {}


def get_manifest_app_item_web(
    manifest_id,
    app_name,
):
    app_name = str(
        app_name or ""
    ).strip()

    manifest = get_backup_manifest_by_id_web(
        manifest_id
    )

    for item in (
        manifest.get("application")
        if manifest
        else []
    ) or []:
        if (
            isinstance(item, dict)
            and item.get("item_type") == "app"
            and str(
                item.get("item_name") or ""
            ).strip() == app_name
        ):
            return dict(item)

    return {}


def get_backup_local_root_web(
    manifest,
):
    """
    Trả về thư mục đã giải nén của chính file backup đang chọn.
    """
    local_extract_path = str(
        (manifest or {}).get(
            "local_extract_path"
        ) or ""
    ).strip()

    if not local_extract_path:
        raise ValueError(
            "Bản backup chưa được tải và giải nén."
        )

    extract_root = Path(
        local_extract_path
    ).resolve()

    cache_root = (
        BACKUP_RESTORE_CACHE_DIR
        .resolve()
    )

    try:
        extract_root.relative_to(
            cache_root
        )
    except ValueError:
        raise ValueError(
            "Thư mục giải nén backup không an toàn."
        )

    manifest_file = (
        extract_root
        / "manifest.json"
    )

    if not manifest_file.is_file():
        raise FileNotFoundError(
            "Không tìm thấy manifest.json trong cache."
        )

    return extract_root

@app.context_processor
def inject_app_settings():
    settings = load_app_settings()

    fees = settings.get("fees", {})
    exam = settings.get("exam", {})
    class_options = settings.get("class_options", DEFAULT_APP_SETTINGS["class_options"])

    return {
        "app_settings": settings,

        "admin_logged_in": is_admin_logged_in(),

        "admin_username": session.get(
            "admin_username",
            "Quản trị viên"
        ),

        "admin_email": session.get(
            "admin_email",
            ""
        ),

        "admin_login_name": session.get(
            "admin_login_name",
            ""
        ),

        "admin_role": session.get(
            "admin_role",
            ""
        ),

        "tuition_fee": int(
            fees.get("tuition_fee", 500000)
            or 500000
        ),

        "exam_fee": int(
            fees.get("exam_fee", 300000)
            or 300000
        ),

        "dan_fees": fees.get(
            "dan_fees",
            {}
        ),

        "exam_number_prefix": exam.get(
            "exam_number_prefix",
            ""
        ),

        "class_options": class_options
    }


@app.template_filter('money')
def money_filter(v):
    return format_money(v or 0)

@app.template_filter("datetime_vn")
def datetime_vn_filter(value):
    raw = str(value or "").strip()

    if not raw:
        return "—"

    try:
        dt = datetime.fromisoformat(raw.replace("Z", "+00:00"))

        return dt.strftime("%d/%m/%Y %H:%M")

    except Exception:
        return raw

# =========================================================
# FAVICON - LOGO TRÊN TAB TRÌNH DUYỆT
# =========================================================

@app.get("/favicon.ico")
def favicon():
    favicon_path = BASE_DIR / "static" / "logo.png"

    if not favicon_path.is_file():
        return "", 404

    return send_file(
        favicon_path,
        mimetype="image/png",
        max_age=0
    )

@app.get('/')
def index():
    return redirect(url_for('student_login'))

def remove_accents(text):
    text = str(text or "").replace("đ", "d").replace("Đ", "D")
    text = unicodedata.normalize("NFKD", text)
    return "".join(c for c in text if not unicodedata.combining(c))


def normalize_birthdate_web(raw):
    s = re.sub(r"\D", "", str(raw or ""))

    if len(s) == 8:
        day, month, year = s[:2], s[2:4], s[4:]
    elif len(s) == 6:
        day, month, yy = s[:2], s[2:4], s[4:]
        year = "19" + yy if int(yy) >= 30 else "20" + yy
    else:
        return ""

    try:
        d = datetime(int(year), int(month), int(day))
        return d.strftime("%d/%m/%Y")
    except:
        return ""


def auto_hv_code_web(name, birthdate):
    name = remove_accents(name).lower().strip()
    parts = [p for p in name.split() if p]

    if not parts:
        return ""

    ten = parts[-1]
    initials = "".join(p[0] for p in parts[:-1])

    birth = normalize_birthdate_web(birthdate)
    if not birth:
        return ""

    dd, mm, yyyy = birth.split("/")
    return f"HV_{ten}{initials}_{dd}{mm}{yyyy[-2:]}"

@app.get('/students')
def students():
    q = request.args.get('q', '').strip()
    new_license = request.args.get('new', '').strip()

    try:
        query = supabase.table(STUDENT_TABLE).select('*')

        if q:
            query = query.or_(f'license.ilike.%{q}%,name.ilike.%{q}%,phonenumber.ilike.%{q}%')

        rows = query.execute().data or []

    except Exception as e:
        print("[SUPABASE ERROR /students]", e)
        flash("Không kết nối được Supabase. Ken kiểm tra lại mạng, DNS hoặc SUPABASE_URL trong file .env.")
        rows = []

    def sort_student(r):
        license_code = str(r.get('license') or '').strip()

        # Hội viên vừa thêm luôn nằm đầu danh sách
        new_rank = 0 if new_license and license_code == new_license else 1

        # Sau đó vẫn ưu tiên HV đang hoạt động
        active_rank = 0 if is_active(r.get('active')) else 1

        # Sau đó sắp xếp theo id/idx mới nhất
        new_id = r.get('id') or r.get('idx') or 0
        try:
            new_id = int(new_id)
        except:
            new_id = 0

        return (new_rank, active_rank, -new_id)

    rows.sort(key=sort_student)

    return render_template(
        'students.html',
        rows=rows,
        q=q,
        new_license=new_license
    )


# =========================================================
# KIỂM TRA HỘI VIÊN TRÙNG THÔNG TIN
# Họ tên + Ngày sinh + Giới tính
# =========================================================

def normalize_student_duplicate_text_web(value):
    """
    Chuẩn hóa để so sánh dữ liệu trùng:
    - Không phân biệt hoa/thường
    - Không phân biệt dấu tiếng Việt
    - Xóa khoảng trắng dư
    """
    text = remove_accents(str(value or ""))
    text = re.sub(r"\s+", " ", text)
    return text.strip().lower()


def find_student_identity_duplicates_web(
    name,
    birthdate,
    gender,
    exclude_license=""
):
    """
    Tìm hội viên có cùng:
    - Họ tên
    - Ngày sinh
    - Giới tính

    exclude_license:
    dùng khi sửa hội viên để không so với chính hội viên đó.
    """

    name = normalize_student_duplicate_text_web(name)
    gender = normalize_student_duplicate_text_web(gender)
    birthdate = normalize_birthdate_web(birthdate)
    exclude_license = str(exclude_license or "").strip()

    if not name or not birthdate or not gender:
        return []

    try:
        rows = (
            supabase.table(STUDENT_TABLE)
            .select("license,name,birthdate,gender")
            .eq("birthdate", birthdate)
            .execute()
            .data
            or []
        )

    except Exception as e:
        print("[CHECK STUDENT DUPLICATE ERROR]", repr(e))
        return []

    duplicated = []

    for row in rows:
        license_code = str(
            row.get("license") or ""
        ).strip()

        # Khi sửa: không so sánh với chính hội viên đang sửa
        if (
            exclude_license
            and license_code == exclude_license
        ):
            continue

        row_name = normalize_student_duplicate_text_web(
            row.get("name")
        )

        row_gender = normalize_student_duplicate_text_web(
            row.get("gender")
        )

        if (
            row_name == name
            and row_gender == gender
        ):
            duplicated.append({
                "license": license_code,
                "name": row.get("name") or "",
                "birthdate": row.get("birthdate") or "",
                "gender": row.get("gender") or "",
            })

    return duplicated


@app.post("/api/student-duplicate-check")
def student_duplicate_check():
    data = request.get_json(silent=True) or {}

    name = str(
        data.get("name") or ""
    ).strip()

    birthdate = str(
        data.get("birthdate") or ""
    ).strip()

    gender = str(
        data.get("gender") or ""
    ).strip()

    current_license = str(
        data.get("current_license") or ""
    ).strip()

    normalized_birthdate = normalize_birthdate_web(
        birthdate
    )

    if not normalized_birthdate:
        return jsonify({
            "ok": False,
            "message": "Ngày sinh không hợp lệ."
        }), 400

    rows = find_student_identity_duplicates_web(
        name=name,
        birthdate=normalized_birthdate,
        gender=gender,
        exclude_license=current_license,
    )

    return jsonify({
        "ok": True,
        "duplicated": bool(rows),
        "rows": rows,
    })


def make_unique_student_license_web(base_license):
    """
    Khi Ken vẫn chọn YES để thêm hội viên trùng thông tin,
    Mã HV cũ có thể đã tồn tại.

    Ví dụ:
    HV_phungnt_030493
    -> HV_phungnt_030493_2
    -> HV_phungnt_030493_3
    """

    base_license = str(
        base_license or ""
    ).strip()

    if not base_license:
        return ""

    existing = (
        supabase.table(STUDENT_TABLE)
        .select("license")
        .eq("license", base_license)
        .limit(1)
        .execute()
        .data
        or []
    )

    if not existing:
        return base_license

    number = 2

    while number <= 999:
        candidate = f"{base_license}_{number}"

        found = (
            supabase.table(STUDENT_TABLE)
            .select("license")
            .eq("license", candidate)
            .limit(1)
            .execute()
            .data
            or []
        )

        if not found:
            return candidate

        number += 1

    return f"{base_license}_{uuid.uuid4().hex[:6]}"

@app.post('/students/add')
def students_add():
    form = request.form

    birthdate = normalize_birthdate_web(
        form.get("birthdate", "")
    )

    if not birthdate:
        flash("Ngày sinh không hợp lệ")
        return redirect(url_for("students"))

    name = form.get(
        "name",
        ""
    ).strip()

    gender = form.get(
        "gender",
        ""
    ).strip()

    force_duplicate = (
        form.get("force_duplicate") == "1"
    )

    license_code = form.get(
        "license",
        ""
    ).strip()

    if not license_code:
        license_code = auto_hv_code_web(
            name,
            birthdate
        )

    if not license_code:
        flash(
            "Không tạo được Mã HV. "
            "Ken kiểm tra lại Họ tên và Ngày sinh."
        )
        return redirect(url_for("students"))

    # =========================================
    # KIỂM TRA TRÙNG 3 THÔNG TIN
    # =========================================
    identity_duplicates = (
        find_student_identity_duplicates_web(
            name=name,
            birthdate=birthdate,
            gender=gender,
        )
    )

    # Bình thường JS đã hỏi Ken trước.
    # Nếu vì lý do nào đó request gửi thẳng lên server,
    # vẫn không cho tự động tạo trùng.
    if identity_duplicates and not force_duplicate:
        flash(
            "Đã có hội viên trùng Họ tên, "
            "Ngày sinh và Giới tính. "
            "Vui lòng kiểm tra lại.",
            "warning"
        )

        return redirect(
            url_for("students")
        )

    # =========================================
    # KIỂM TRA MÃ HV
    # =========================================
    duplicated_license = (
        supabase.table(STUDENT_TABLE)
        .select("license,name,birthdate")
        .eq("license", license_code)
        .limit(1)
        .execute()
        .data
        or []
    )

    if duplicated_license:
        # Nếu Ken đã chọn YES tại popup,
        # cho phép thêm nhưng tạo Mã HV mới.
        if force_duplicate:
            license_code = (
                make_unique_student_license_web(
                    license_code
                )
            )

        else:
            old = duplicated_license[0]

            flash(
                f"Mã HV {license_code} đã tồn tại cho học viên "
                f"{old.get('name', '')} - "
                f"{old.get('birthdate', '')}. "
                f"Ken không thể thêm trùng mã."
            )

            return redirect(
                url_for("students")
            )

    payload = {
        'license': license_code,
        'name': name,
        'birthdate': birthdate,
        'gender': gender,

        'classroom': normalize_student_classroom_web(
            form.get('classroom', '')
        ),

        'timeclass': form.get(
            'timeclass',
            ''
        ).strip(),

        'clup': form.get(
            'clup',
            ''
        ).strip(),

        'phonenumber': form.get(
            'phonenumber',
            ''
        ).strip(),

        'address': form.get(
            'address',
            ''
        ).strip(),

        'belt': (
            form.get(
                'belt',
                'Cấp 10'
            ).strip()
            or 'Cấp 10'
        ),

        'family': form.get(
            'family',
            'Không'
        ),

        'active': form.get(
            'active',
            'Có'
        ),

        'telegram_id': form.get(
            'telegram_id',
            ''
        ).strip(),
    }

    supabase.table(STUDENT_TABLE) \
        .insert(payload) \
        .execute()

    flash(
        f'Đã thêm học viên: {license_code}',
        "success"
    )

    return redirect(
        url_for(
            'students',
            new=license_code
        )
    )

@app.post('/students/<license_code>/delete')
def students_delete(license_code):
    supabase.table(STUDENT_TABLE).delete().eq('license', license_code).execute()
    flash(f'Đã xoá học viên: {license_code}', "success")
    return back_to_current_page("students")

def student_default_password_update(student, new_phone):
    """Chỉ đồng bộ mật khẩu mặc định khi Admin thay đổi SĐT."""
    old_phone = str(student.get("phonenumber") or "").strip()
    new_phone = str(new_phone or "").strip()
    if old_phone == new_phone:
        return {}

    old_hash = str(student.get("portal_password_hash") or "").strip()
    # Phiên bản cũ tạo hash từ SĐT nguyên văn, còn Quên mật khẩu
    # tạo hash từ SĐT chỉ gồm chữ số. Nhận diện cả hai dạng cũ.
    old_candidates = {old_phone, normalize_phone_web(old_phone)} - {""}
    is_default = not old_hash or any(
        check_password_hash(old_hash, candidate)
        for candidate in old_candidates
    )
    if not is_default:
        return {}

    new_default = normalize_phone_web(new_phone)
    return {
        # Nếu xóa SĐT, vô hiệu mật khẩu mặc định cũ.
        # Học viên có mật khẩu riêng không bị ảnh hưởng.
        "portal_password_hash": generate_password_hash(new_default)
        if new_default else ""
    }


def student_account_snapshot_filter(query, student, fields):
    """Không ghi đè nếu thông tin tài khoản đã đổi trong lúc đang lưu."""
    for field in fields:
        previous = student.get(field)
        if previous is None:
            query = query.is_(field, "null")
        else:
            query = query.eq(field, previous)
    return query


def update_student_admin_profile(license_code, payload):
    if "phonenumber" not in payload:
        return supabase.table(STUDENT_TABLE).update(payload).eq(
            "license", license_code
        ).execute()

    # Lưu SĐT và hash trong cùng một lệnh cập nhật.
    # Nếu học viên vừa đổi mật khẩu riêng, đọc lại trước khi quyết định.
    for _ in range(3):
        rows = supabase.table(STUDENT_TABLE).select(
            "phonenumber,portal_password_hash"
        ).eq("license", license_code).limit(1).execute().data or []
        if not rows:
            raise ValueError("Không tìm thấy hội viên cần cập nhật.")

        student = rows[0]
        changes = dict(payload)
        changes.update(student_default_password_update(student, payload["phonenumber"]))
        query = supabase.table(STUDENT_TABLE).update(changes).eq(
            "license", license_code
        )
        result = student_account_snapshot_filter(
            query, student, ("phonenumber", "portal_password_hash")
        ).execute()
        if result.data:
            return result

    raise ValueError("Thông tin tài khoản vừa thay đổi. Vui lòng thử lưu lại.")


@app.post('/students/<license_code>/update')
def students_update(license_code):
    form = request.form

    birthdate = normalize_birthdate_web(
        form.get("birthdate", "")
    )

    if not birthdate:
        flash(
            "Ngày sinh không hợp lệ",
            "warning"
        )
        return back_to_current_page(
            "students"
        )

    name = form.get(
        'name',
        ''
    ).strip()

    gender = form.get(
        'gender',
        ''
    ).strip()

    force_duplicate = (
        form.get("force_duplicate") == "1"
    )

    # =========================================
    # KIỂM TRA TRÙNG VỚI HỘI VIÊN KHÁC
    # Không tính chính license đang sửa
    # =========================================
    identity_duplicates = (
        find_student_identity_duplicates_web(
            name=name,
            birthdate=birthdate,
            gender=gender,
            exclude_license=license_code,
        )
    )

    if (
        identity_duplicates
        and not force_duplicate
    ):
        flash(
            "Đã có hội viên khác trùng "
            "Họ tên, Ngày sinh và Giới tính.",
            "warning"
        )

        return back_to_current_page(
            "students"
        )

    payload = {
        'name': name,
        'birthdate': birthdate,
        'gender': gender,

        'classroom': normalize_student_classroom_web(
            form.get('classroom', '')
        ),

        'timeclass': form.get(
            'timeclass',
            ''
        ).strip(),

        'clup': form.get(
            'clup',
            ''
        ).strip(),

        'phonenumber': form.get(
            'phonenumber',
            ''
        ).strip(),

        'address': form.get(
            'address',
            ''
        ).strip(),

        'belt': form.get(
            'belt',
            'Cấp 10'
        ).strip(),

        'family': form.get(
            'family',
            'Không'
        ),

        'active': form.get(
            'active',
            'Có'
        ),

        'telegram_id': form.get(
            'telegram_id',
            ''
        ).strip(),
    }

    try:
        update_student_admin_profile(license_code, payload)
    except Exception:
        flash("Không thể cập nhật hội viên. Vui lòng tải lại trang và thử lại.", "danger")
        return back_to_current_page("students")

    flash(
        f"Đã cập nhật học viên: {license_code}",
        "success"
    )

    return back_to_current_page(
        "students"
    )

@app.get('/fees')
def fees():
    q = request.args.get('q', '').strip()
    selected_license = request.args.get('ma_hv', '').strip()

    fee_error_popup = session.pop(
        "fee_error_popup",
        ""
    )

    query = (
        supabase.table(HOCPHI_TABLE)
        .select('*')
        .order('thoi_gian', desc=True)
        .limit(300)
    )

    if q:
        query = query.or_(
            f'ma_hv.ilike.%{q}%,ho_ten.ilike.%{q}%'
        )

    rows = query.execute().data or []

    students = (
        supabase.table(STUDENT_TABLE)
        .select(
            'license,name,birthdate,gender,'
            'classroom,timeclass,phonenumber,belt,family'
        )
        .order('name')
        .execute()
        .data
        or []
    )

    now = datetime.now()

    return render_template(
        'fees.html',
        rows=rows,
        students=students,
        q=q,
        current_month=now.month,
        current_year=now.year,
        selected_license=selected_license,
        fee_error_popup=fee_error_popup,
    )

def extract_tuition_month_codes_web(value):
    """
    Tách mã tháng học phí từ dữ liệu ma_thang.

    Hỗ trợ:
    - 082026
    - 072026 - 082026 - 092026

    Kết quả:
    {"072026", "082026", "092026"}
    """
    raw = str(value or "").strip()

    if not raw:
        return set()

    result = set()

    # Nhận mã tháng dạng MMYYYY.
    for month_text, year_text in re.findall(
        r"(?<!\d)(0[1-9]|1[0-2])(\d{4})(?!\d)",
        raw
    ):
        result.add(f"{month_text}{year_text}")

    return result


def format_tuition_month_code_web(month_code):
    """
    082026 -> Tháng 8/2026
    """
    month_code = str(month_code or "").strip()

    if not re.fullmatch(r"\d{6}", month_code):
        return month_code

    month_number = int(month_code[:2])
    year_number = month_code[2:]

    return f"Tháng {month_number}/{year_number}"


def find_student_paid_month_conflicts_web(ma_hv, requested_codes):
    """
    Kiểm tra các tháng học viên đã đóng trước đó.

    Trả về danh sách mã tháng bị trùng.
    """
    ma_hv = str(ma_hv or "").strip()

    requested_codes = {
        str(code or "").strip()
        for code in (requested_codes or [])
        if str(code or "").strip()
    }

    if not ma_hv or not requested_codes:
        return []

    rows = (
        supabase.table(HOCPHI_TABLE)
        .select("id,ma_thang,thang_dong_phi")
        .eq("ma_hv", ma_hv)
        .execute()
        .data
        or []
    )

    paid_codes = set()

    for row in rows:
        paid_codes.update(
            extract_tuition_month_codes_web(
                row.get("ma_thang")
            )
        )

    conflicts = requested_codes & paid_codes

    return sorted(
        conflicts,
        key=lambda code: (
            int(code[2:]),
            int(code[:2]),
        )
    )

@app.post('/fees/add')
def fees_add():
    f = request.form
    ma_hv = f.get('ma_hv', '').strip()

    sv = supabase.table(STUDENT_TABLE) \
        .select('*') \
        .eq('license', ma_hv) \
        .limit(1) \
        .execute().data

    if not sv:
        flash('Không tìm thấy Mã HV')
        return redirect(url_for('fees'))

    sv = sv[0]

    def money_to_int(v):
        return int(
            str(v or '0')
            .replace('đ', '')
            .replace('Đ', '')
            .replace('.', '')
            .replace(',', '')
            .replace(' ', '')
            .strip() or 0
        )

    # =========================
    # THÁNG HỌC PHÍ
    # =========================
    months = []
    years = []
    requested_month_codes = []
    duplicated_in_form = set()

    for i in range(1, 13):
        month_raw = f.get(f"month{i}", "").strip()
        year_raw = f.get(f"year{i}", "").strip()

        if not month_raw or not year_raw:
            continue

        try:
            month_number = int(month_raw)
            year_number = int(year_raw)
        except (TypeError, ValueError):
            flash(
                "Tháng hoặc năm học phí không hợp lệ.",
                "danger"
            )
            return redirect(
                url_for("fees", ma_hv=ma_hv)
            )

        if not 1 <= month_number <= 12:
            flash(
                "Tháng học phí phải nằm trong khoảng từ tháng 1 đến tháng 12.",
                "danger"
            )
            return redirect(
                url_for("fees", ma_hv=ma_hv)
            )

        month_code = f"{month_number:02d}{year_number:04d}"

        # Chặn chọn cùng một tháng nhiều lần ngay trong phiếu đang nhập.
        if month_code in requested_month_codes:
            duplicated_in_form.add(month_code)
            continue

        months.append(month_number)
        years.append(year_number)
        requested_month_codes.append(month_code)

    # =========================
    # CHẶN TRÙNG THÁNG TRONG CÙNG PHIẾU
    # =========================
    if duplicated_in_form:
        duplicated_text = ", ".join(
            format_tuition_month_code_web(code)
            for code in sorted(
                duplicated_in_form,
                key=lambda value: (
                    int(value[2:]),
                    int(value[:2]),
                )
            )
        )

        session["fee_error_popup"] = (
            f"Không thể lưu học phí.\n\n"
            f"Học viên: {sv.get('name', ma_hv)}\n"
            f"Lỗi: Đang chọn trùng {duplicated_text} "
            f"trong cùng một phiếu.\n\n"
            f"Mỗi học viên chỉ được đóng một lần cho mỗi tháng."
        )

        return redirect(
            url_for("fees", ma_hv=ma_hv)
        )

    month_label, month_codes = build_month_codes(
        months,
        years
    )

    # =========================
    # CHẶN THÁNG ĐÃ ĐÓNG TRƯỚC ĐÓ
    # =========================
    paid_month_conflicts = (
        find_student_paid_month_conflicts_web(
            ma_hv,
            requested_month_codes,
        )
    )

    if paid_month_conflicts:
        conflict_text = ", ".join(
            format_tuition_month_code_web(code)
            for code in paid_month_conflicts
        )

        session["fee_error_popup"] = (
            f"Không thể lưu học phí.\n\n"
            f"Học viên: {sv.get('name', ma_hv)}\n"
            f"Mã hội viên: {ma_hv}\n"
            f"Tháng bị trùng: {conflict_text}\n\n"
            f"Học viên này đã đóng học phí cho tháng trên. "
            f"Vui lòng kiểm tra lại trước khi nhập."
        )

        return redirect(
            url_for("fees", ma_hv=ma_hv)
        )

    # =========================
    # THI CẤP / THI ĐẲNG
    # =========================
    current_year = str(datetime.now().year)

    exam_quarter = f.get("exam_quarter", "").strip().upper()
    exam_amount = money_to_int(f.get("exam_amount"))

    dan_quarter = f.get("dan_quarter", "").strip().upper()
    dan_level = f.get("dan_level", "").strip()
    dan_amount = money_to_int(f.get("dan_amount"))

    grand_total = money_to_int(f.get('grand_total'))

    discount_type = f.get('discount_type', '').strip()
    discount_value = money_to_int(f.get('discount_value'))

    payment_method = 'CK' if f.get('chuyen_khoan') else 'TM'

    # =========================
    # CỘT ĐÓNG PHÍ
    # =========================
    fee_parts = []

    if month_label:
        fee_parts.append(f"Học phí {month_label}")

    ma_quy = ""

    # Thi cấp: Q1/Q2/Q3/Q4 + năm
    if exam_quarter:
        ma_quy = f"{exam_quarter}{current_year}"

        quarter_number = exam_quarter.replace("Q", "")
        fee_parts.append(f"Thi cấp quý {quarter_number}-{current_year}")

    # Thi đẳng: L1/L2/MN/MT/MB/QG - năm
    # Nếu có thi đẳng thì ưu tiên ma_quy thi đẳng
    if dan_quarter and dan_level:
        ma_quy = f"{dan_quarter}-{current_year}"

        dan_label_map = {
            "L1": "Lần 1",
            "L2": "Lần 2",
            "MN": "KV miền nam",
            "MT": "KV miền trung",
            "MB": "KV miền bắc",
            "QG": "Quốc Gia",
        }

        dan_quarter_label = dan_label_map.get(dan_quarter, dan_quarter)
        fee_parts.append(f"Thi đẳng {dan_level} - {dan_quarter_label}-{current_year}")

    dong_phi_text = " - ".join(fee_parts)

    # =========================
    # CỘT GHI CHÚ
    # =========================
    main_note = f.get('note', '').strip()
    auto_fee_note = f.get('auto_fee_note', '').strip()

    # Luôn có phương thức thanh toán
    sub_notes = [payment_method]

    # =====================================================
    # CHỈ ÁP DỤNG GIẢM GIÁ KHI PHIẾU CÓ HỌC PHÍ
    #
    # Có học phí:
    #   CK - Gia đình - giảm 10% học phí
    #
    # Học phí + thi cấp:
    #   CK - Gia đình - giảm 10% học phí
    #
    # Chỉ thi cấp / thi đẳng:
    #   CK
    #   TM
    # =====================================================
    has_tuition = bool(month_label)

    if has_tuition:

        # Ưu tiên ghi chú tự động từ frontend
        if auto_fee_note:
            sub_notes.append(auto_fee_note)

        # Dự phòng nếu frontend không gửi auto_fee_note
        else:
            if discount_type == "half_month":
                sub_notes.append(
                    "Đóng nửa tháng - giảm 50% học phí"
                )

            elif (
                discount_type == "percent"
                and discount_value > 0
            ):
                sub_notes.append(
                    f"Giảm giá {discount_value}%"
                )

            elif (
                discount_type == "money"
                and discount_value > 0
            ):
                sub_notes.append(
                    f"Giảm giá {format_money(discount_value)}"
                )

            # Gia đình chỉ giảm HỌC PHÍ
            family_value = str(
                sv.get("family") or ""
            ).strip().lower()

            family_value = remove_accents(
                family_value
            )

            if family_value in [
                "co",
                "yes",
                "true",
                "1",
            ]:
                sub_notes.append(
                    "Gia đình - giảm 10% học phí"
                )

    # =========================
    # GHÉP GHI CHÚ
    # =========================
    sub_note_text = " - ".join(sub_notes)

    if main_note:
        note = f"{main_note} ({sub_note_text})"
    else:
        note = f"({sub_note_text})"

    payload = {
        'thoi_gian': datetime.now().isoformat(),
        'ma_hv': ma_hv,
        'ho_ten': sv.get('name', ''),
        'ngay_sinh': sv.get('birthdate', ''),
        'gioi_tinh': sv.get('gender', ''),
        'lop': sv.get('classroom', ''),
        'ca': sv.get('timeclass', ''),
        'tong_tien': grand_total,
        'thang_dong_phi': dong_phi_text,
        'ghi_chu': note,
        'ma_thang': month_codes,
        'ma_quy': ma_quy,
        'chuyen_khoan': payment_method,
    }

    supabase.table(HOCPHI_TABLE).insert(payload).execute()

    # Nếu HV đang tạm nghỉ đúng tháng vừa đóng, tự chuyển về bình thường
    clear_student_temp_leave_if_paid(ma_hv, month_codes)

    flash(f'Đã lưu học phí: {sv.get("name")} - {format_money(grand_total)}', "success")
    return back_to_current_page("fees")

@app.post("/fees/delete/<fee_id>")
def delete_fee(fee_id):
    try:
        supabase.table(HOCPHI_TABLE) \
            .delete() \
            .eq("id", fee_id) \
            .execute()

        flash("Đã xóa phiếu thu", "success")

    except Exception as e:
        flash(f"Lỗi xóa: {e}", "danger")

    return back_to_current_page("fees")


def get_student_paid_months_count(ma_hv):
    """
    Đếm số tháng học viên đã đóng học phí.
    Dựa theo bảng hocphi và cột ma_thang.
    VD ma_thang: 062026 hoặc 062026 - 072026 - 082026
    """
    try:
        ma_hv = str(ma_hv or "").strip()

        if not ma_hv:
            return 0

        rows = supabase.table(HOCPHI_TABLE) \
            .select("ma_hv,ma_thang") \
            .eq("ma_hv", ma_hv) \
            .execute().data or []

        paid_set = set()

        for r in rows:
            ma_thang = str(r.get("ma_thang") or "").strip()

            if not ma_thang:
                continue

            month_codes = [
                x.strip()
                for x in re.split(r"\s*-\s*", ma_thang)
                if x.strip()
            ]

            for code in month_codes:
                # Chỉ nhận mã tháng dạng 062026, 072026...
                if re.fullmatch(r"\d{6}", code):
                    paid_set.add(code)

        return len(paid_set)

    except Exception as e:
        print("[WELCOME POPUP PAID MONTHS ERROR]", e)
        return 0


@app.context_processor
def inject_student_welcome_popup():
    try:
        student_license = str(session.get("student_license") or "").strip()
        student_name = str(session.get("student_name") or "").strip()

        show_popup = session.pop("show_student_welcome_popup", False)

        months_count = 0
        if student_license:
            months_count = get_student_paid_months_count(student_license)

        return {
            "show_student_welcome_popup": show_popup,
            "student_name": student_name,
            "welcome_months_count": months_count,
        }

    except Exception as e:
        print("[INJECT STUDENT WELCOME POPUP ERROR]", e)

        return {
            "show_student_welcome_popup": False,
            "student_name": "",
            "welcome_months_count": 0,
        }

def get_paid_dan_level_web(row):
    """
    Lấy đẳng dự thi đã ghi trên hóa đơn.
    Không dựa vào cấp đai hiện tại của võ sinh.
    """

    text = remove_accents(
        str(row.get("thang_dong_phi") or "")
    ).lower()

    match = re.search(
        r"\bthi\s+dang\s+(\d+)(?:\s*dang)?\b",
        text
    )

    if match:
        return f"{int(match.group(1))} Đẳng"

    return ""


def get_paid_exam_amount_web(row, fees_settings):
    """
    Tách tiền thi cấp và thi đẳng khỏi tổng hóa đơn.
    """

    ma_quy = str(
        row.get("ma_quy") or ""
    ).strip().upper()

    text = remove_accents(
        str(row.get("thang_dong_phi") or "")
    ).lower()

    exam_amount = 0

    # =========================
    # THI CẤP
    # =========================
    if (
        re.fullmatch(r"Q[1-4]\d{4}", ma_quy)
        or "thi cap" in text
    ):
        exam_amount += money_to_int_web(
            fees_settings.get("exam_fee", 300000)
        )

    # =========================
    # THI ĐẲNG
    # =========================
    dan_level = get_paid_dan_level_web(row)

    if dan_level:
        dan_fees = fees_settings.get(
            "dan_fees", {}
        ) or {}

        if dan_level not in dan_fees:
            raise ValueError(
                f"Chưa cấu hình lệ phí {dan_level}"
            )

        exam_amount += money_to_int_web(
            dan_fees[dan_level]
        )

    elif (
        re.fullmatch(
            r"(L1|L2|MN|MT|MB|QG)-\d{4}",
            ma_quy
        )
        or "thi dang" in text
    ):
        raise ValueError(
            "Không xác định được đẳng dự thi"
        )

    return exam_amount

def build_tracking_rows_web(year, month, selected_class=""):
    """
    Dùng chung cho:
    - Trang Theo dõi học phí
    - File Excel xuất theo bộ lọc

    Bộ lọc:
    - Năm
    - Tháng
    - Lớp

    Quy tắc:
    - Phiếu đóng 1 tháng: hiện tiền ở tháng đó.
    - Phiếu đóng nhiều tháng: chỉ hiện tiền ở tháng đầu tiên.
    - Các tháng sau vẫn có dòng nhưng số tiền hiển thị là 0đ.
    - Tiền thi cấp/đẳng không tính vào học phí.
    """

    code = f"{int(month):02d}{year}"

    selected_class = str(
        selected_class or ""
    ).strip()

    rows_all = (
        supabase.table(HOCPHI_TABLE)
        .select("*")
        .execute()
        .data
        or []
    )

    rows = []
    total = 0
    cash = 0
    bank = 0

    # Chỉ tải cấu hình lệ phí một lần
    settings = load_app_settings()

    fees_settings = settings.get(
        "fees", {}
    ) or {}

    # Danh sách lớp thực sự có trong tháng đang xem
    available_classes = set()

    for source_row in rows_all:
        r = dict(source_row)

        ma_thang = str(
            r.get("ma_thang") or ""
        ).strip()

        # Chỉ lấy phiếu có tháng đang lọc
        if code not in ma_thang:
            continue

        # =========================
        # LỚP CỦA HỌC VIÊN
        # =========================
        row_class = str(
            r.get("lop") or ""
        ).strip()

        if row_class:
            available_classes.add(row_class)

        # Nếu Ken chọn lớp cụ thể
        # thì chỉ lấy dữ liệu của lớp đó
        if (
            selected_class
            and row_class != selected_class
        ):
            continue

        amount = int(
            r.get("tong_tien") or 0
        )

        month_codes = [
            x.strip()
            for x in re.split(
                r"\s*-\s*",
                ma_thang
            )
            if x.strip()
        ]

        first_month_code = (
            month_codes[0]
            if month_codes
            else ""
        )

        # =========================
        # TÁCH RIÊNG TIỀN THI CẤP/ĐẲNG
        # =========================
        try:
            exam_fee = get_paid_exam_amount_web(
                r,
                fees_settings
            )

            tuition_amount = max(
                amount - exam_fee,
                0
            )

        except ValueError as e:
            flash(
                f"Không thể tách học phí "
                f"{r.get('ma_hv', '')}: {e}",
                "warning"
            )
            continue

        # =========================
        # TIỀN HIỂN THỊ THEO THÁNG
        # =========================
        if len(month_codes) <= 1:
            display_amount = tuition_amount

        elif code == first_month_code:
            display_amount = tuition_amount

        else:
            display_amount = 0

        r["display_tong_tien"] = display_amount
        r["_month_codes"] = month_codes

        if display_amount > 0:
            total += display_amount

            payment_method = str(
                r.get("chuyen_khoan") or ""
            ).strip().upper()

            if payment_method == "TM":
                cash += display_amount

            elif payment_method == "CK":
                bank += display_amount

        rows.append(r)

    rows.sort(
        key=lambda x: str(
            x.get("thoi_gian") or ""
        ),
        reverse=True
    )

    total_count = len([
        r for r in rows
        if int(
            r.get("display_tong_tien") or 0
        ) > 0
    ])

    cash_count = len([
        r for r in rows
        if int(
            r.get("display_tong_tien") or 0
        ) > 0
        and str(
            r.get("chuyen_khoan") or ""
        ).strip().upper() == "TM"
    ])

    bank_count = len([
        r for r in rows
        if int(
            r.get("display_tong_tien") or 0
        ) > 0
        and str(
            r.get("chuyen_khoan") or ""
        ).strip().upper() == "CK"
    ])

    class_options = sorted(
        available_classes,
        key=lambda value: (
            remove_accents(
                str(value or "")
            ).lower()
        )
    )

    return {
        "rows": rows,

        "total": total,
        "cash": cash,
        "bank": bank,

        "total_count": total_count,
        "cash_count": cash_count,
        "bank_count": bank_count,

        "class_options": class_options,
    }

def build_tracking_export_note_web(row):
    """
    Tạo ghi chú rút gọn cho file Excel.

    Ví dụ:
    - Gia đình
    - Đóng nửa tháng
    - Đóng 3 tháng
    - Đóng 6 tháng
    - Đóng nửa tháng - Gia đình
    """

    raw = str(row.get("ghi_chu") or "").strip()
    normalized = remove_accents(raw).lower()

    notes = []

    if "nua thang" in normalized:
        notes.append("Đóng nửa tháng")

    if "dong 3 thang" in normalized:
        notes.append("Đóng 3 tháng")

    if (
        "dong 6 thang" in normalized
        or "tang 1" in normalized
    ):
        notes.append("Đóng 6 tháng")

    if "gia dinh" in normalized:
        notes.append("Gia đình")

    # Dự phòng: dữ liệu cũ không ghi rõ gói tháng
    month_codes = row.get("_month_codes") or []
    month_count = len(month_codes)

    has_package_note = any(
        x in notes
        for x in [
            "Đóng nửa tháng",
            "Đóng 3 tháng",
            "Đóng 6 tháng",
        ]
    )

    if not has_package_note:
        if month_count == 3:
            notes.append("Đóng 3 tháng")

        elif month_count in [6, 7]:
            notes.append("Đóng 6 tháng")

    result = []

    for item in notes:
        if item not in result:
            result.append(item)

    return " - ".join(result)


def build_tracking_discount_text_web(
    base_fee,
    final_amount,
    raw_note
):
    """
    Hiển thị giảm giá trong Excel.

    Ví dụ:
    - 50.000 đ
    - 50.000 đ (10%)
    - 250.000 đ (50%)
    """

    base_fee = int(base_fee or 0)
    final_amount = int(final_amount or 0)

    discount_amount = max(
        base_fee - final_amount,
        0
    )

    raw_note = str(raw_note or "")
    normalized = remove_accents(raw_note).lower()

    percent_values = re.findall(
        r"(?:giam(?: gia)?|gia dinh)"
        r"[^0-9]{0,30}"
        r"(\d+(?:[.,]\d+)?)\s*%",
        normalized
    )

    percent_parts = []

    for value in percent_values:
        value = value.replace(",", ".")

        try:
            number = float(value)
            label = f"{number:g}%"

            if label not in percent_parts:
                percent_parts.append(label)

        except Exception:
            pass

    # Đóng nửa tháng tương ứng giảm 50%
    if (
        "nua thang" in normalized
        and "50%" not in percent_parts
    ):
        percent_parts.insert(0, "50%")

    if discount_amount <= 0 and not percent_parts:
        return "—"

    amount_text = (
        format_money(discount_amount)
        if discount_amount > 0
        else ""
    )

    if amount_text and percent_parts:
        return (
            f"{amount_text} "
            f"({' + '.join(percent_parts)})"
        )

    return amount_text or " + ".join(percent_parts)

@app.get('/tracking')
def tracking():
    now = datetime.now()

    year = request.args.get(
        "year",
        str(now.year)
    ).strip()

    month = request.args.get(
        "month",
        str(now.month)
    ).strip()

    selected_class = request.args.get(
        "classroom",
        ""
    ).strip()

    tracking_data = build_tracking_rows_web(
        year,
        month,
        selected_class
    )

    return render_template(
        "tracking.html",

        rows=tracking_data["rows"],

        year=year,
        month=month,
        current_year=now.year,

        selected_class=selected_class,
        class_options=tracking_data[
            "class_options"
        ],

        total=tracking_data["total"],
        cash=tracking_data["cash"],
        bank=tracking_data["bank"],

        total_count=tracking_data[
            "total_count"
        ],
        cash_count=tracking_data[
            "cash_count"
        ],
        bank_count=tracking_data[
            "bank_count"
        ],
    )



@app.get("/tracking/export")
def tracking_export():
    now = datetime.now()

    year = request.args.get(
        "year",
        str(now.year)
    ).strip()

    month = request.args.get(
        "month",
        str(now.month)
    ).strip()

    selected_class = request.args.get(
        "classroom",
        ""
    ).strip()

    try:
        month_int = int(month)
        year_int = int(year)

    except Exception:
        month_int = now.month
        year_int = now.year

        month = str(month_int)
        year = str(year_int)

    tracking_data = build_tracking_rows_web(
        year,
        month,
        selected_class
    )

    # =========================
    # LOẠI DÒNG 0Đ
    # Các dòng này là tháng đã đóng trước
    # =========================
    source_rows = [
        r
        for r in tracking_data["rows"]
        if int(r.get("display_tong_tien") or 0) > 0
    ]

    # =========================
    # TRA LỚP TỪ BẢNG STUDENT
    # =========================
    student_ids = []

    for r in source_rows:
        license_code = str(
            r.get("ma_hv") or ""
        ).strip()

        if (
            license_code
            and license_code not in student_ids
        ):
            student_ids.append(license_code)

    students_map = {}

    if student_ids:
        student_rows = (
            supabase.table(STUDENT_TABLE)
            .select("license,name,classroom")
            .in_("license", student_ids)
            .execute()
            .data
            or []
        )

        students_map = {
            str(
                s.get("license") or ""
            ).strip(): s
            for s in student_rows
        }

    monthly_fee = get_app_setting_int(
        "fees.tuition_fee",
        500000
    )

    export_rows = []

    for r in source_rows:
        license_code = str(
            r.get("ma_hv") or ""
        ).strip()

        student = students_map.get(
            license_code,
            {}
        )

        final_amount = int(
            r.get("display_tong_tien") or 0
        )

        raw_note = str(
            r.get("ghi_chu") or ""
        )

        normalized_note = remove_accents(
            raw_note
        ).lower()

        month_codes = (
            r.get("_month_codes")
            or []
        )

        # =========================
        # TÍNH HỌC PHÍ GỐC
        # =========================
        if "nua thang" in normalized_note:
            billable_months = 1

        elif (
            "dong 6 thang" in normalized_note
            or "tang 1" in normalized_note
        ):
            billable_months = 6

        elif "dong 3 thang" in normalized_note:
            billable_months = 3

        elif len(month_codes) == 7:
            # Đóng 6 tháng, tặng 1 tháng
            billable_months = 6

        else:
            billable_months = max(
                len(month_codes),
                1
            )

        base_fee = (
            monthly_fee
            * billable_months
        )

        # Tránh trường hợp dữ liệu thực thu
        # lớn hơn học phí gốc
        if final_amount > base_fee:
            base_fee = final_amount

        export_rows.append({
            "name": (
                student.get("name")
                or r.get("ho_ten")
                or ""
            ),

            "classroom": (
                r.get("lop")
                or student.get("classroom")
                or ""
            ),

            "base_fee": base_fee,

            "discount": (
                build_tracking_discount_text_web(
                    base_fee,
                    final_amount,
                    raw_note
                )
            ),

            "final_amount": final_amount,

            "note": (
                build_tracking_export_note_web(r)
            ),
        })

    # =========================
    # TẠO FILE EXCEL
    # =========================
    wb = Workbook()
    ws = wb.active
    ws.title = "Theo doi hoc phi"

    headers = [
        "STT",
        "Họ và tên",
        "Lớp",
        "Học phí",
        "Giảm giá",
        "Thành tiền",
        "Ghi chú",
    ]

    thin_side = Side(
        style="thin",
        color="CBD5E1"
    )

    medium_side = Side(
        style="medium",
        color="64748B"
    )

    thin_border = Border(
        left=thin_side,
        right=thin_side,
        top=thin_side,
        bottom=thin_side
    )

    total_border = Border(
        left=medium_side,
        right=medium_side,
        top=medium_side,
        bottom=medium_side
    )

    center = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True
    )

    left = Alignment(
        horizontal="left",
        vertical="center",
        wrap_text=True
    )

    right = Alignment(
        horizontal="right",
        vertical="center"
    )

    # =========================
    # TIÊU ĐỀ CHÍNH
    # =========================
    ws.merge_cells("A1:G1")

    ws["A1"] = (
        f"DANH SÁCH HỌC PHÍ "
        f"THÁNG {month_int:02d}/{year_int}"
    )

    ws["A1"].font = Font(
        bold=True,
        size=18,
        color="FFFFFF"
    )

    ws["A1"].fill = PatternFill(
        "solid",
        fgColor="0F2A4A"
    )

    ws["A1"].alignment = center
    ws.row_dimensions[1].height = 32

    # =========================
    # THÔNG TIN BỘ LỌC
    # =========================
    ws.merge_cells("A2:G2")

    class_filter_text = (
        selected_class
        if selected_class
        else "Tất cả lớp"
    )

    ws["A2"] = (
        f"Bộ lọc: {class_filter_text}"
        f" | Tháng {month_int:02d}/{year_int}"
        f" | Số học viên: "
        f"{len(export_rows)}"
    )

    ws["A2"].font = Font(
        size=13,
        italic=True,
        color="475569"
    )

    ws["A2"].alignment = center
    ws.row_dimensions[2].height = 24

    # =========================
    # HEADER BẢNG
    # =========================
    header_row = 4

    for col_idx, header in enumerate(
        headers,
        start=1
    ):
        cell = ws.cell(
            row=header_row,
            column=col_idx,
            value=header
        )

        cell.font = Font(
            bold=True,
            size=13,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            "solid",
            fgColor="1D4ED8"
        )

        cell.alignment = center
        cell.border = thin_border

    ws.row_dimensions[header_row].height = 28

    # =========================
    # DỮ LIỆU
    # =========================
    data_start = header_row + 1

    for stt, item in enumerate(
        export_rows,
        start=1
    ):
        row_idx = data_start + stt - 1

        values = [
            stt,
            item["name"],
            item["classroom"],
            item["base_fee"],
            item["discount"],
            item["final_amount"],
            item["note"] or "—",
        ]

        for col_idx, value in enumerate(
            values,
            start=1
        ):
            cell = ws.cell(
                row=row_idx,
                column=col_idx,
                value=value
            )

            cell.font = Font(size=13)
            cell.border = thin_border

            if col_idx in [1, 3]:
                cell.alignment = center

            elif col_idx in [4, 6]:
                cell.alignment = right

            else:
                cell.alignment = left

        # Học phí
        ws.cell(
            row=row_idx,
            column=4
        ).number_format = '#,##0 "đ"'

        # Thành tiền
        ws.cell(
            row=row_idx,
            column=6
        ).number_format = '#,##0 "đ"'

        ws.row_dimensions[row_idx].height = 23

    # =========================
    # TỔNG CỘNG
    # =========================
    total_row = (
        data_start
        + len(export_rows)
    )

    ws.merge_cells(
        start_row=total_row,
        start_column=1,
        end_row=total_row,
        end_column=5
    )

    total_label = ws.cell(
        row=total_row,
        column=1,
        value="TỔNG CỘNG"
    )

    total_label.font = Font(
        bold=True,
        size=16
    )

    total_label.fill = PatternFill(
        "solid",
        fgColor="FEF3C7"
    )

    total_label.alignment = center

    total_value = ws.cell(
        row=total_row,
        column=6,
        value=sum(
            item["final_amount"]
            for item in export_rows
        )
    )

    total_value.font = Font(
        bold=True,
        size=16,
        color="B91C1C"
    )

    total_value.fill = PatternFill(
        "solid",
        fgColor="FEF3C7"
    )

    total_value.number_format = '#,##0 "đ"'
    total_value.alignment = right

    total_note = ws.cell(
        row=total_row,
        column=7,
        value=""
    )

    total_note.fill = PatternFill(
        "solid",
        fgColor="FEF3C7"
    )

    for col_idx in range(1, 8):
        ws.cell(
            row=total_row,
            column=col_idx
        ).border = total_border

    ws.row_dimensions[total_row].height = 30

    # =========================
    # ĐỘ RỘNG CỘT
    # =========================
    widths = {
        "A": 8,
        "B": 28,
        "C": 18,
        "D": 17,
        "E": 22,
        "F": 18,
        "G": 32,
    }

    for column, width in widths.items():
        ws.column_dimensions[column].width = width

    # =========================
    # THIẾT LẬP EXCEL
    # =========================
    ws.freeze_panes = "A5"

    ws.auto_filter.ref = (
        f"A4:G{max(total_row - 1, 4)}"
    )

    ws.sheet_view.showGridLines = False

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    ws.print_title_rows = "1:4"

    # =========================================================
    # SHEET 2: TỔNG KẾT TỰ CẬP NHẬT BẰNG CÔNG THỨC
    # Khi sửa Lớp hoặc Thành tiền ở sheet 1,
    # sheet Tổng kết sẽ tự tính lại.
    # =========================================================
    ws_summary = wb.create_sheet("Tổng kết")

    # Các lớp và mức Thành tiền đang có khi xuất file
    summary_classes = sorted({
        str(item.get("classroom") or "Chưa xếp lớp").strip()
        for item in export_rows
        if str(item.get("classroom") or "").strip()
    })

    summary_amounts = sorted({
        int(item.get("final_amount") or 0)
        for item in export_rows
        if int(item.get("final_amount") or 0) > 0
    })


    # =========================
    # SẮP XẾP LỚP
    # =========================
    def tracking_class_sort_key_web(value):
        normalized = remove_accents(
            str(value or "")
        ).lower()

        normalized = re.sub(
            r"\s+",
            "",
            normalized
        )

        order_map = {
            "2-4-6": 1,
            "246": 1,

            "3-5-7": 2,
            "357": 2,

            "7-cn": 3,
            "t7-cn": 3,
            "t7cn": 3,
            "thu7-chunhat": 3,
            "thu7chunhat": 3,

            "henho": 4,
            "hen-ho": 4,
        }

        return (
            order_map.get(normalized, 99),
            normalized
        )


    summary_classes = sorted(
        summary_classes,
        key=tracking_class_sort_key_web
    )


    # =========================
    # SẮP XẾP MỨC TIỀN
    # Ưu tiên giống mẫu của Ken
    # =========================
    preferred_amount_order = {
        450000: 1,
        500000: 2,
        1350000: 3,
        1200000: 4,
        225000: 5,
        250000: 6,
    }

    summary_amounts = sorted(
        summary_amounts,
        key=lambda value: (
            preferred_amount_order.get(value, 99),
            value
        )
    )


    # =========================
    # STYLE
    # =========================
    summary_thin_side = Side(
        style="thin",
        color="D9E2F3"
    )

    summary_border = Border(
        left=summary_thin_side,
        right=summary_thin_side,
        top=summary_thin_side,
        bottom=summary_thin_side
    )

    summary_center = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True
    )

    summary_left = Alignment(
        horizontal="left",
        vertical="center"
    )

    summary_right = Alignment(
        horizontal="right",
        vertical="center"
    )

    summary_class_fill = PatternFill(
        "solid",
        fgColor="D9EAF7"
    )

    summary_grand_fill = PatternFill(
        "solid",
        fgColor="BDD7EE"
    )


    # =========================
    # TIÊU ĐỀ
    # =========================
    ws_summary.merge_cells("A1:B1")

    ws_summary["A1"] = (
        f"TỔNG KẾT HỌC PHÍ "
        f"THÁNG {month_int:02d}/{year_int}"
    )

    ws_summary["A1"].font = Font(
        bold=True,
        size=18,
        color="FFFFFF"
    )

    ws_summary["A1"].fill = PatternFill(
        "solid",
        fgColor="0F2A4A"
    )

    ws_summary["A1"].alignment = summary_center
    ws_summary.row_dimensions[1].height = 32


    ws_summary.merge_cells("A2:B2")

    ws_summary["A2"] = (
        "Tự cập nhật khi chỉnh Lớp hoặc "
        "Thành tiền trong sheet Theo doi hoc phi"
    )

    ws_summary["A2"].font = Font(
        size=13,
        italic=True,
        color="475569"
    )

    ws_summary["A2"].alignment = summary_center
    ws_summary.row_dimensions[2].height = 24


    # =========================
    # HEADER
    # =========================
    ws_summary["A4"] = "Lớp / Thành tiền"
    ws_summary["B4"] = "Count of Họ và tên"

    for col_idx in range(1, 3):
        cell = ws_summary.cell(
            row=4,
            column=col_idx
        )

        cell.font = Font(
            bold=True,
            size=13
        )

        cell.fill = summary_class_fill
        cell.border = summary_border
        cell.alignment = summary_center

    ws_summary.row_dimensions[4].height = 26


    # =========================
    # PHẠM VI DỮ LIỆU SHEET 1
    # Sheet 1:
    # B = Họ và tên
    # C = Lớp
    # F = Thành tiền
    # =========================
    data_first_row = 5
    data_last_row = max(
        total_row - 1,
        data_first_row
    )


    # =========================
    # GHI CÁC NHÓM LỚP
    # =========================
    current_row = 5

    for classroom in summary_classes:
        class_row = current_row

        # Tên lớp
        ws_summary.cell(
            row=class_row,
            column=1,
            value=classroom
        )

        # Tổng số HV của lớp có Thành tiền > 0
        ws_summary.cell(
            row=class_row,
            column=2,
            value=(
                f'=COUNTIFS('
                f"'Theo doi hoc phi'!$C${data_first_row}:$C${data_last_row},"
                f'A{class_row},'
                f"'Theo doi hoc phi'!$F${data_first_row}:$F${data_last_row},"
                f'">0"'
                f')'
            )
        )

        for col_idx in range(1, 3):
            cell = ws_summary.cell(
                row=class_row,
                column=col_idx
            )

            cell.font = Font(
                bold=True,
                size=13
            )

            cell.fill = summary_class_fill
            cell.border = summary_border

        ws_summary.cell(
            row=class_row,
            column=1
        ).alignment = summary_left

        ws_summary.cell(
            row=class_row,
            column=2
        ).alignment = summary_right

        ws_summary.row_dimensions[
            class_row
        ].height = 23

        current_row += 1

        # =========================
        # CÁC MỨC THÀNH TIỀN
        # =========================
        for amount in summary_amounts:
            amount_row = current_row

            ws_summary.cell(
                row=amount_row,
                column=1,
                value=amount
            )

            ws_summary.cell(
                row=amount_row,
                column=1
            ).number_format = '#,##0 "đ"'

            # Đếm học viên theo lớp + thành tiền
            ws_summary.cell(
                row=amount_row,
                column=2,
                value=(
                    f'=COUNTIFS('
                    f"'Theo doi hoc phi'!$C${data_first_row}:$C${data_last_row},"
                    f'$A${class_row},'
                    f"'Theo doi hoc phi'!$F${data_first_row}:$F${data_last_row},"
                    f'A{amount_row}'
                    f')'
                )
            )

            for col_idx in range(1, 3):
                cell = ws_summary.cell(
                    row=amount_row,
                    column=col_idx
                )

                cell.font = Font(size=13)
                cell.border = summary_border

            ws_summary.cell(
                row=amount_row,
                column=1
            ).alignment = summary_right

            ws_summary.cell(
                row=amount_row,
                column=2
            ).alignment = summary_right

            # Tạo dấu +/- để thu gọn các mức tiền
            ws_summary.row_dimensions[
                amount_row
            ].outlineLevel = 1

            ws_summary.row_dimensions[
                amount_row
            ].height = 22

            current_row += 1


    # =========================
    # GRAND TOTAL
    # =========================
    grand_total_row = current_row

    ws_summary.cell(
        row=grand_total_row,
        column=1,
        value="Grand Total"
    )

    # Đếm tất cả các dòng có Thành tiền > 0
    ws_summary.cell(
        row=grand_total_row,
        column=2,
        value=(
            f'=COUNTIF('
            f"'Theo doi hoc phi'!$F${data_first_row}:$F${data_last_row},"
            f'">0"'
            f')'
        )
    )

    for col_idx in range(1, 3):
        cell = ws_summary.cell(
            row=grand_total_row,
            column=col_idx
        )

        cell.font = Font(
            bold=True,
            size=14
        )

        cell.fill = summary_grand_fill
        cell.border = summary_border

    ws_summary.cell(
        row=grand_total_row,
        column=1
    ).alignment = summary_left

    ws_summary.cell(
        row=grand_total_row,
        column=2
    ).alignment = summary_right

    ws_summary.row_dimensions[
        grand_total_row
    ].height = 25


    # =========================
    # KÍCH THƯỚC VÀ HIỂN THỊ
    # =========================
    ws_summary.column_dimensions["A"].width = 27
    ws_summary.column_dimensions["B"].width = 22

    ws_summary.freeze_panes = "A5"
    ws_summary.sheet_view.showGridLines = False

    ws_summary.sheet_properties.outlinePr.summaryBelow = False
    ws_summary.sheet_properties.outlinePr.showOutlineSymbols = True

    ws_summary.page_setup.orientation = "portrait"
    ws_summary.page_setup.fitToWidth = 1
    ws_summary.page_setup.fitToHeight = 0

    ws_summary.print_title_rows = "1:4"


    # =========================
    # BẮT EXCEL TỰ TÍNH LẠI
    # =========================
    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        wb.calculation.calcMode = "auto"
    except Exception:
        pass

    # =========================
    # XUẤT FILE
    # =========================
    output = BytesIO()



    wb.save(output)
    output.seek(0)

    filename = (
        f"theo_doi_hoc_phi_"
        f"{year_int}_"
        f"{month_int:02d}.xlsx"
    )

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype=(
            "application/vnd.openxmlformats-"
            "officedocument.spreadsheetml.sheet"
        )
    )

def get_exam_info_web(ky_thi):
    ky_thi = str(ky_thi or "").strip()

    if not ky_thi:
        return {}

    try:
        rows = supabase.table(EXAM_INFO_TABLE) \
            .select("*") \
            .eq("ky_thi", ky_thi) \
            .limit(1) \
            .execute().data or []

        info = rows[0] if rows else {}

        judges_raw = info.get("judges_json") if info else ""

        if isinstance(judges_raw, str):
            try:
                info["judges"] = json.loads(judges_raw or "[]")
            except:
                info["judges"] = []
        elif isinstance(judges_raw, list):
            info["judges"] = judges_raw
        else:
            info["judges"] = []

        return info

    except Exception as e:
        print("[GET EXAM INFO ERROR]", e)
        return {}

def validate_exam_info_form(form):
    exam_date = str(form.get("exam_date") or "").strip()
    exam_time = str(form.get("exam_time") or "").strip()
    venue = str(form.get("venue") or "").strip()

    supervisor_name = str(form.get("supervisor_name") or "").strip()
    supervisor_active = str(form.get("supervisor_active") or "on").strip().lower()
    supervisor_active = "on" if supervisor_active == "on" else "off"

    judges_json_raw = str(form.get("judges_json") or "[]").strip()

    errors = []

    if not exam_date:
        errors.append("Ken chưa nhập <b>Ngày thi</b>.")

    if not exam_time:
        errors.append("Ken chưa nhập <b>Giờ thi</b>.")

    if not venue:
        errors.append("Ken chưa nhập <b>Địa điểm thi</b>.")

    if not supervisor_name:
        errors.append("Ken chưa nhập <b>Giám sát</b>.")

    try:
        judges = json.loads(judges_json_raw or "[]")

        if not isinstance(judges, list):
            judges = []
    except:
        judges = []

    cleaned_judges = []

    for item in judges:
        if not isinstance(item, dict):
            continue

        name = str(item.get("name") or "").strip()
        active = str(item.get("active") or "on").strip().lower()
        active = "on" if active == "on" else "off"

        if name:
            cleaned_judges.append({
                "name": name,
                "active": active,
            })

    if not cleaned_judges:
        errors.append("Ken chưa nhập <b>Giám khảo 1</b>.")

    return {
        "ok": not errors,
        "errors": errors,
        "data": {
            "exam_date": exam_date,
            "exam_time": exam_time,
            "venue": venue,
            "supervisor_name": supervisor_name,
            "supervisor_active": supervisor_active,
            "judges": cleaned_judges,
        }
    }


def save_exam_info_web(ky_thi, year, quarter, data):
    ky_thi = str(ky_thi or "").strip()
    year = str(year or "").strip()
    quarter = str(quarter or "").strip().upper()

    if not ky_thi:
        return

    payload = {
        "ky_thi": ky_thi,
        "year": year,
        "quarter": quarter,
        "exam_date": data.get("exam_date", ""),
        "exam_time": data.get("exam_time", ""),
        "venue": data.get("venue", ""),
        "supervisor_name": data.get("supervisor_name", ""),
        "supervisor_active": data.get("supervisor_active", "on"),
        "judges_json": json.dumps(data.get("judges", []), ensure_ascii=False),
        "updated_at": datetime.now(timezone.utc).isoformat(),
    }

    existing = supabase.table(EXAM_INFO_TABLE) \
        .select("id") \
        .eq("ky_thi", ky_thi) \
        .limit(1) \
        .execute().data or []

    if existing:
        supabase.table(EXAM_INFO_TABLE) \
            .update(payload) \
            .eq("ky_thi", ky_thi) \
            .execute()
    else:
        payload["created_at"] = datetime.now(timezone.utc).isoformat()

        supabase.table(EXAM_INFO_TABLE) \
            .insert(payload) \
            .execute()


@app.post("/exam-list/save-info")
def exam_list_save_info():
    data = request.get_json(silent=True) or {}

    year = str(data.get("year") or "").strip()
    quarter = str(data.get("quarter") or "").strip().upper()

    if not year or not quarter:
        return jsonify({
            "ok": False,
            "message": "Thiếu năm hoặc quý thi."
        }), 400

    dan_quarters = ["L1", "L2", "MN", "MT", "MB", "QG"]

    if quarter in dan_quarters:
        ky_thi = f"{quarter}-{year}"
    else:
        ky_thi = f"{year}-{quarter}"

    form_like_data = {
        "exam_date": str(data.get("exam_date") or "").strip(),
        "exam_time": str(data.get("exam_time") or "").strip(),
        "venue": str(data.get("venue") or "").strip(),
        "supervisor_name": str(data.get("supervisor_name") or "").strip(),
        "supervisor_active": str(data.get("supervisor_active") or "on").strip(),
        "judges_json": json.dumps(data.get("judges") or [], ensure_ascii=False),
    }

    exam_info_check = validate_exam_info_form(form_like_data)

    if not exam_info_check["ok"]:
        return jsonify({
            "ok": False,
            "message": "Chưa đủ thông tin kỳ thi.",
            "errors": exam_info_check["errors"]
        }), 400

    try:
        save_exam_info_web(
            ky_thi,
            year,
            quarter,
            exam_info_check["data"]
        )

        return jsonify({
            "ok": True,
            "message": "Đã lưu thông tin kỳ thi lên Supabase.",
            "ky_thi": ky_thi
        })

    except Exception as e:
        print("[SAVE EXAM INFO API ERROR]", e)

        return jsonify({
            "ok": False,
            "message": f"Lỗi lưu thông tin kỳ thi: {e}"
        }), 500

def is_dan_exam_belt_web(belt):
    """
    True nếu cấp dự thi là Đẳng.
    VD: 1 Đẳng, 2 Đẳng...
    """
    belt = normalize_belt_name_web(belt)
    return "Đẳng" in belt


def build_exam_ma_quy_web(year, quarter, list_type="cap"):
    """
    Thi cấp:
        Q1, Q2, Q3, Q4  -> Q12026, Q22026...

    Thi đẳng:
        L1, L2, MN, MT, MB, QG -> L1-2026, MN-2026...
    """
    year = str(year or "").strip()
    quarter = str(quarter or "").strip().upper()
    list_type = str(list_type or "cap").strip().lower()

    dan_quarters = ["L1", "L2", "MN", "MT", "MB", "QG"]

    if list_type == "dan" or quarter in dan_quarters:
        return f"{quarter}-{year}"

    return f"{quarter}{year}"

def get_exam_list_rows_by_type_web(year, quarter, list_type="cap"):
    """
    list_type = cap  → chỉ lấy thi cấp: Cấp 9 đến Cấp 1
    list_type = dan  → chỉ lấy thi đẳng: 1 Đẳng trở lên
    """
    ma_quy = build_exam_ma_quy_web(year, quarter, list_type)

    year_str = str(year or "").strip()
    quarter_str = str(quarter or "").strip().upper()
    list_type_str = str(list_type or "cap").strip().lower()

    dan_quarters = ["L1", "L2", "MN", "MT", "MB", "QG"]

    if list_type_str == "dan" or quarter_str in dan_quarters:
        ky_thi = f"{quarter_str}-{year_str}"
    else:
        ky_thi = f"{year_str}-{quarter_str}"

    saved_result_map = {}

    try:
        saved_results = supabase.table(KETQUA_TABLE) \
            .select("ma_hv,ket_qua,so_thi,cap_dai_thi") \
            .eq("ky_thi", ky_thi) \
            .execute().data or []

        for item in saved_results:
            ma_hv_saved = str(item.get("ma_hv") or "").strip()

            if ma_hv_saved:
                saved_result_map[ma_hv_saved] = item

    except Exception as e:
        print("[GET SAVED EXAM RESULTS ERROR]", e)
        saved_result_map = {}

    fees = supabase.table(HOCPHI_TABLE) \
        .select("id,ma_hv,ma_quy,thoi_gian,coach_check_status,coach_check_note,coach_checked_by,coach_checked_by_name,coach_checked_at") \
        .eq("ma_quy", ma_quy) \
        .execute().data or []

    fee_map = {}

    for f in fees:
        ma_hv_fee = str(f.get("ma_hv") or "").strip()

        if not ma_hv_fee:
            continue

        old = fee_map.get(ma_hv_fee)

        if not old:
            fee_map[ma_hv_fee] = f
        else:
            old_time = str(old.get("thoi_gian") or "")
            new_time = str(f.get("thoi_gian") or "")

            if new_time > old_time:
                fee_map[ma_hv_fee] = f

    ids = []

    for x in fees:
        ma_hv = str(x.get("ma_hv") or "").strip()

        if ma_hv and ma_hv not in ids:
            ids.append(ma_hv)

    students = []

    if ids:
        students = supabase.table(STUDENT_TABLE) \
            .select("*") \
            .in_("license", ids) \
            .execute().data or []

    rows = []

    for s in students:
        current_belt = normalize_belt_name_web(s.get("belt"))
        license_code = str(s.get("license") or "").strip()
        saved_result = saved_result_map.get(license_code)

        # =========================
        # Nếu đã chốt kết quả rồi:
        # Lấy cấp thi đã lưu trong bảng ketqua để hiển thị lại lịch sử.
        # Không tính lại theo student.belt nữa, vì student.belt đã được nâng cấp sau khi Đạt.
        # =========================
        if saved_result:
            saved_exam_belt = normalize_belt_name_web(saved_result.get("cap_dai_thi"))

            # VD đã lưu Cấp 9 nghĩa là lúc đó học viên đang Cấp 10 và thi lên Cấp 9.
            display_current_belt = get_previous_belt_web(saved_exam_belt)

            cap_du_thi = saved_exam_belt
            current_belt_for_display = display_current_belt

        else:
            cap_du_thi = get_next_belt_web(current_belt)

            # Khóa chắc lỗi Cấp 1 -> 1 Đẳng
            if current_belt == "Cấp 1":
                cap_du_thi = "1 Đẳng"

            current_belt_for_display = current_belt

        s["belt"] = current_belt_for_display
        s["cap_du_thi"] = cap_du_thi
        s["ket_qua_mac_dinh"] = "Đạt"

        # Dữ liệu kết quả đã chốt trong bảng ketqua.
        # Bắt buộc có để exam_list/admin biết dòng nào đã lưu kết quả,
        # từ đó hiện badge "Đã lưu kết quả" thay vì còn combobox Đạt/Không đạt/Vắng.
        s["result_saved"] = bool(saved_result)
        s["saved_ket_qua"] = saved_result.get("ket_qua", "") if saved_result else ""
        s["saved_so_thi"] = saved_result.get("so_thi", "") if saved_result else ""
        s["saved_cap_thi"] = saved_result.get("cap_dai_thi", "") if saved_result else ""

        fee_check = fee_map.get(license_code, {}) or {}

        s["hocphi_id"] = fee_check.get("id", "")
        s["coach_check_status"] = fee_check.get("coach_check_status") or "Chưa KTra"
        s["coach_check_note"] = fee_check.get("coach_check_note") or ""
        s["coach_checked_by"] = fee_check.get("coach_checked_by") or ""
        s["coach_checked_by_name"] = fee_check.get("coach_checked_by_name") or ""
        s["coach_checked_at"] = fee_check.get("coach_checked_at") or ""
        is_dan = is_dan_exam_belt_web(cap_du_thi)

        if list_type == "dan" and is_dan:
            rows.append(s)

        elif list_type == "cap" and not is_dan:
            rows.append(s)

    return rows

@app.get('/exam-list')
def exam_list():
    year = request.args.get('year', str(datetime.now().year))
    quarter = request.args.get('quarter', f'Q{(datetime.now().month - 1)//3 + 1}').strip().upper()

    ky_thi = f"{year}-{quarter}"

    students = get_exam_list_rows_by_type_web(
        year=year,
        quarter=quarter,
        list_type="cap"
    )

    finalize_errors = session.pop("exam_finalize_errors", [])
    exam_info = get_exam_info_web(ky_thi)
    saved_count = len([x for x in students if x.get("result_saved")])
    all_saved = bool(students) and saved_count == len(students)

    return render_template(
        'exam_list.html',
        rows=students,
        year=year,
        quarter=quarter,
        ky_thi=ky_thi,
        finalize_errors=finalize_errors,
        exam_info=exam_info,
        list_type="cap",
        saved_count=saved_count,
        all_saved=all_saved
    )

@app.get('/dan-list')
def dan_list():
    year = request.args.get('year', str(datetime.now().year))
    quarter = request.args.get('quarter', 'L1').strip().upper()

    ky_thi = f"{quarter}-{year}"

    students = get_exam_list_rows_by_type_web(
        year=year,
        quarter=quarter,
        list_type="dan"
    )

    finalize_errors = session.pop("exam_finalize_errors", [])
    exam_info = get_exam_info_web(ky_thi)
    saved_count = len([x for x in students if x.get("result_saved")])
    all_saved = bool(students) and saved_count == len(students)

    return render_template(
        'dan_list.html',
        rows=students,
        year=year,
        quarter=quarter,
        ky_thi=ky_thi,
        finalize_errors=finalize_errors,
        exam_info=exam_info,
        saved_count=saved_count,
        all_saved=all_saved,
        list_type="dan"
    )

def normalize_excel_header_web(value):
    """
    Chuẩn hóa tên cột Excel:
    VD: "Mã HV" -> "ma hv"
    """
    value = remove_accents(str(value or "").strip()).lower()
    value = re.sub(r"[^a-z0-9]+", " ", value)
    value = re.sub(r"\s+", " ", value).strip()
    return value


def find_excel_col_index_web(headers, candidates):
    """
    Tìm vị trí cột theo nhiều tên có thể có.
    headers: list text đã chuẩn hóa
    candidates: list tên cột có thể gặp
    """
    normalized_candidates = [
        normalize_excel_header_web(x)
        for x in candidates
    ]

    for idx, header in enumerate(headers):
        if header in normalized_candidates:
            return idx

    return None


def extract_exam_number_web(raw):
    """
    Lấy số thi từ Excel.
    Nhận:
    - 12
    - 012
    - Cấp 5_12
    - Cap 5 - 12
    """
    raw = str(raw or "").strip()

    if not raw:
        return ""

    # Nếu Excel đọc số dạng 12.0 thì đưa về 12
    if re.fullmatch(r"\d+\.0", raw):
        raw = raw.split(".")[0]

    # Lấy cụm số cuối cùng trong chuỗi
    nums = re.findall(r"\d+", raw)

    if not nums:
        return ""

    return str(int(nums[-1]))


def normalize_exam_period_web(raw):
    """
    Chuẩn hóa kỳ thi từ Excel để so với trang hiện tại.

    Nhận các dạng:
    - Q12026
    - Q1-2026
    - Q1/2026
    - 2026-Q1
    - L1-2026
    - 2026-L1
    """
    raw = str(raw or "").strip().upper()

    if not raw:
        return ""

    raw = raw.replace("_", "-").replace("/", "-").replace(" ", "")

    # Thi cấp: Q12026 / Q1-2026 / Q1.2026
    m = re.search(r"Q([1-4])\D*(20\d{2})", raw)
    if m:
        return f"{m.group(2)}-Q{m.group(1)}"

    # Thi cấp: 2026-Q1 / 2026.Q1
    m = re.search(r"(20\d{2})\D*Q([1-4])", raw)
    if m:
        return f"{m.group(1)}-Q{m.group(2)}"

    # Thi đẳng: L1-2026 / MN-2026...
    dan_codes = "L1|L2|MN|MT|MB|QG"

    m = re.search(rf"({dan_codes})\D*(20\d{{2}})", raw)
    if m:
        return f"{m.group(1)}-{m.group(2)}"

    m = re.search(rf"(20\d{{2}})\D*({dan_codes})", raw)
    if m:
        return f"{m.group(2)}-{m.group(1)}"

    return raw


def current_exam_period_web(year, quarter, list_type):
    year = str(year or "").strip()
    quarter = str(quarter or "").strip().upper()
    list_type = str(list_type or "cap").strip().lower()

    dan_quarters = ["L1", "L2", "MN", "MT", "MB", "QG"]

    if list_type == "dan" or quarter in dan_quarters:
        return f"{quarter}-{year}"

    return f"{year}-{quarter}"




@app.post("/exam-list/import-numbers")
def exam_list_import_numbers():
    """
    Upload Excel để tự load Số thi vào danh sách đang lọc.

    Kiểm tra:
    1. Đúng năm/quý đang mở.
    2. Đúng Mã HV có trong danh sách hiện tại.
    3. Đúng Cấp dự thi nếu Excel có cột Cấp dự thi.
    4. Không trùng mã HV trong Excel.
    5. Không trùng số thi giữa các dòng được áp dụng.
    """
    year = request.form.get("year", str(datetime.now().year)).strip()
    quarter = request.form.get("quarter", "").strip().upper()
    list_type = request.form.get("list_type", "cap").strip().lower()

    back_period = current_exam_period_web(year, quarter, list_type)

    file = request.files.get("excel_file")

    if not file or not file.filename:
        return jsonify({
            "ok": False,
            "message": "Ken chưa chọn file Excel."
        }), 400

    filename = secure_filename(file.filename or "")
    ext = filename.rsplit(".", 1)[-1].lower() if "." in filename else ""

    if ext not in ["xlsx", "xlsm"]:
        return jsonify({
            "ok": False,
            "message": "File phải là Excel .xlsx hoặc .xlsm."
        }), 400

    try:
        current_rows = get_exam_list_rows_by_type_web(
            year=year,
            quarter=quarter,
            list_type=list_type
        )

        current_map = {}

        for r in current_rows:
            license_code = str(r.get("license") or "").strip()

            if not license_code:
                continue

            current_map[license_code] = {
                "license": license_code,
                "name": str(r.get("name") or "").strip(),
                "cap_du_thi": normalize_belt_name_web(r.get("cap_du_thi")),
            }

        if not current_map:
            return jsonify({
                "ok": False,
                "message": "Danh sách hiện tại chưa có học viên để cập nhật số thi."
            }), 400

        wb = load_workbook(file, data_only=True)
        ws = wb.active

        if ws.max_row < 2:
            return jsonify({
                "ok": False,
                "message": "File Excel chưa có dữ liệu."
            }), 400

        raw_headers = [
            ws.cell(row=1, column=col).value
            for col in range(1, ws.max_column + 1)
        ]

        headers = [
            normalize_excel_header_web(x)
            for x in raw_headers
        ]

        col_ma_hv = find_excel_col_index_web(headers, [
            "Mã HV", "Ma HV",
            "Mã hội viên", "Ma hoi vien",
            "Mã học viên", "Ma hoc vien",
            "Mã võ sinh", "Ma vo sinh",
            "Mã thi sinh", "Ma thi sinh",
            "Mã thí sinh", "Ma thi sinh",
            "Mã dự thi", "Ma du thi",
            "License",
            "Student code",
            "Student ID",
            "ID",
            "ma_hv",
            "mahv",
            "license"
        ])

        col_so_thi = find_excel_col_index_web(headers, [
            "Số thi", "So thi",
            "Số báo danh", "So bao danh",
            "Số dự thi", "So du thi",
            "Số thứ tự thi", "So thu tu thi",
            "Mã số thi", "Ma so thi",
            "Mã số dự thi", "Ma so du thi",
            "SBD",
            "Exam number",
            "Exam No",
            "Candidate number",
            "Contest number",
            "Bib number",
            "so_thi",
            "sothi",
            "so_bao_danh",
            "sbd"
        ])

        col_cap_du_thi = find_excel_col_index_web(headers, [
            "Cấp dự thi", "Cap du thi",
            "Cấp thi", "Cap thi",
            "Cấp", "Cap",
            "Đẳng dự thi", "Dang du thi",
            "Đẳng thi", "Dang thi",
            "Belt",
            "Exam belt",
            "cap_du_thi",
            "cap_thi"
        ])

        col_ky_thi = find_excel_col_index_web(headers, [
            "Quý thi", "Quy thi",
            "Kỳ thi", "Ky thi",
            "Quý", "Quy",
            "Lần thi", "Lan thi",
            "Mã quý", "Ma quy",
            "Mã kỳ thi", "Ma ky thi",
            "ma_quy",
            "ky_thi"
        ])

        if col_ky_thi is None or col_ma_hv is None or col_cap_du_thi is None or col_so_thi is None:
            return jsonify({
                "ok": False,
                "message": "Excel bắt buộc phải có đủ các cột: Quý thi, Mã HV/Mã thí sinh, Cấp dự thi, Số thi/Số báo danh.",
                "errors": [
                    "Thiếu cột Quý thi." if col_ky_thi is None else "",
                    "Thiếu cột Mã HV/Mã thí sinh." if col_ma_hv is None else "",
                    "Thiếu cột Cấp dự thi." if col_cap_du_thi is None else "",
                    "Thiếu cột Số thi/Số báo danh." if col_so_thi is None else "",
                ],
                "numbers": {}
            }), 400

        numbers = {}
        errors = []
        outside_students = []
        seen_license = set()
        seen_number = {}

        for row_idx in range(2, ws.max_row + 1):
            values = [
                ws.cell(row=row_idx, column=col).value
                for col in range(1, ws.max_column + 1)
            ]

            ma_hv = str(values[col_ma_hv] or "").strip()
            so_thi = extract_exam_number_web(values[col_so_thi])

            if not ma_hv and not so_thi:
                continue

            excel_period = normalize_exam_period_web(values[col_ky_thi])
            excel_cap = normalize_belt_name_web(values[col_cap_du_thi])

            if not excel_period:
                errors.append(f"Dòng {row_idx}: thiếu Quý thi.")
                continue

            if not ma_hv:
                errors.append(f"Dòng {row_idx}: thiếu Mã HV/Mã thí sinh.")
                continue

            if not excel_cap:
                errors.append(f"{ma_hv}: thiếu Cấp dự thi.")
                continue

            if not so_thi:
                errors.append(f"{ma_hv}: thiếu Số thi/Số báo danh.")
                continue

            if ma_hv in seen_license:
                errors.append(f"{ma_hv}: bị trùng Mã HV trong file Excel.")
                continue

            seen_license.add(ma_hv)

            # =========================
            # KIỂM TRA TRÙNG SỐ THI TRÊN TOÀN BỘ FILE EXCEL
            # Làm trước khi kiểm tra mã có trong hệ thống hay không.
            # Vì VĐV ngoài CLB vẫn có thể bị trùng số thi với học viên của mình.
            # =========================
            excel_number_key = f"{excel_cap}_{so_thi}"

            if excel_number_key in seen_number:
                errors.append(
                    f"Số thi {excel_cap}_{so_thi} bị trùng giữa {seen_number[excel_number_key]} và {ma_hv}."
                )
                continue

            seen_number[excel_number_key] = ma_hv

            current_student = current_map.get(ma_hv)

            if not current_student:
                outside_students.append(
                    f"{ma_hv}: không có trong danh sách đang lọc, có thể là VĐV/CLB khác thi chung."
                )
                continue

            if excel_period != back_period:
                errors.append(
                    f"{ma_hv}: sai Quý thi. Excel là {excel_period}, hệ thống là {back_period}."
                )
                continue

            system_cap = current_student["cap_du_thi"]

            if excel_cap != system_cap:
                errors.append(
                    f"{ma_hv}: sai Cấp dự thi. Excel là {excel_cap}, hệ thống là {system_cap}."
                )
                continue

            numbers[ma_hv] = so_thi

        if errors:
            return jsonify({
                "ok": False,
                "message": "File Excel có lỗi cần xử lý trước.",
                "errors": errors,
                "outside_students": outside_students,
                "numbers": {}
            }), 400

        if not numbers:
            return jsonify({
                "ok": False,
                "message": "Không có dòng nào thuộc danh sách hiện tại để cập nhật số thi.",
                "errors": errors,
                "outside_students": outside_students,
                "numbers": {}
            }), 400

        return jsonify({
            "ok": True,
            "message": f"Đã dò xong Excel. Có thể cập nhật {len(numbers)} số thi.",
            "applied_count": len(numbers),
            "outside_count": len(outside_students),
            "numbers": numbers,
            "outside_students": outside_students,
            "require_confirm": len(outside_students) > 0,
            "errors": []
        })

    except Exception as e:
        print("[IMPORT EXAM NUMBERS ERROR]", e)

        return jsonify({
            "ok": False,
            "message": f"Lỗi đọc Excel: {e}"
        }), 500

@app.post('/exam-list/finalize')
def exam_list_finalize():
    year = request.form.get("year", str(datetime.now().year)).strip()
    quarter = request.form.get("quarter", f'Q{(datetime.now().month - 1)//3 + 1}').strip().upper()
    list_type = request.form.get("list_type", "cap").strip()

    dan_quarters = ["L1", "L2", "MN", "MT", "MB", "QG"]

    if list_type == "dan" or quarter in dan_quarters:
        ky_thi = f"{quarter}-{year}"
    else:
        ky_thi = f"{year}-{quarter}"

    back_endpoint = "dan_list" if list_type == "dan" else "exam_list"

    # Đối với popup chờ: trả JSON sau khi máy chủ xử lý xong.
    # Không follow redirect trong fetch để không làm mất flash / lỗi xác nhận.
    wants_progress = request.headers.get("X-Exam-Finalize-Progress") == "1"

    def finalize_reply(ok, endpoint, status=200):
        destination = url_for(endpoint, year=year, quarter=quarter)
        if wants_progress:
            return jsonify(ok=ok, redirect_url=destination), status, {"Cache-Control": "no-store"}
        return redirect(destination)


    exam_info_check = validate_exam_info_form(request.form)

    if not exam_info_check["ok"]:
        session["exam_finalize_errors"] = [
            "<b>Chưa đủ thông tin kỳ thi</b><br>" + "<br>".join(exam_info_check["errors"])
        ]

        return finalize_reply(False, back_endpoint, 400)

    current_ky_value = parse_ky_thi_web(ky_thi)

    ma_hv_list = request.form.getlist("ma_hv")

    payloads = []
    pass_updates = []
    errors = []
    seen_ma_hv = set()

    for ma_hv in ma_hv_list:
        ma_hv = str(ma_hv or "").strip()

        if not ma_hv:
            continue

        if ma_hv in seen_ma_hv:
            errors.append(format_result_error_web(ma_hv, "", "Mã hội viên bị trùng trong danh sách đang chốt."))
            continue

        seen_ma_hv.add(ma_hv)

        ho_ten = request.form.get(f"name_{ma_hv}", "").strip()
        cap_du_thi = request.form.get(f"cap_du_thi_{ma_hv}", "").strip()
        so_thi_raw = request.form.get(f"so_thi_{ma_hv}", "").strip()
        ket_qua = request.form.get(f"ket_qua_{ma_hv}", "Đạt").strip()

        so_thi = ""

        if so_thi_raw:
            exam_prefix_template = str(
                get_app_setting(
                    "exam.exam_number_prefix",
                    ""
                ) or ""
            ).strip()

            exam_prefix = exam_prefix_template.replace(
                "{cap}",
                cap_du_thi
            )

            so_thi = f"{exam_prefix}{so_thi_raw}"

        # 1) Lấy thông tin học viên hiện tại
        student_rows = safe_rows(STUDENT_TABLE, "*", license=ma_hv)
        student = student_rows[0] if student_rows else {}

        if not student:
            errors.append(format_result_error_web(ma_hv, ho_ten, "Không tìm thấy học viên trong bảng student."))
            continue

        current_student_belt = str(student.get("belt") or "").strip()

        # 2) Lấy toàn bộ lịch sử thi cấp của học viên
        all_results = safe_rows(KETQUA_TABLE, "*", ma_hv=ma_hv)

        # 3) Mỗi quý chỉ được chốt 1 lần / 1 mã HV
        same_quarter_results = [
            r for r in all_results
            if str(r.get("ky_thi") or "").strip().upper() == ky_thi.upper()
        ]

        if same_quarter_results:
            errors.append(
                f"""
                <b>{ma_hv} - {ho_ten}</b><br>
                Lý do: Học viên này đã có kết quả trong kỳ <b>{ky_thi}</b>.<br>
                Cách xử lý: Nếu Ken muốn chốt lại, hãy vào tab <b>Kết quả thi cấp</b>,
                click phải dòng kết quả cũ và xóa trước. Sau đó quay lại chốt lại.
                """
            )
            continue

        # 4) Chỉ xét các kết quả trước quý hiện tại
        previous_results = [
            r for r in all_results
            if parse_ky_thi_web(r.get("ky_thi")) < current_ky_value
        ]

        future_or_invalid_results = [
            r for r in all_results
            if parse_ky_thi_web(r.get("ky_thi")) > current_ky_value
        ]

        if future_or_invalid_results:
            errors.append(
                f"""
                <b>{ma_hv} - {ho_ten}</b><br>
                Lý do: Học viên này đã có kết quả ở quý sau <b>{ky_thi}</b>.<br>
                Cách xử lý: Không thể chốt ngược lại kỳ cũ khi đã có dữ liệu kỳ sau.
                Ken cần kiểm tra lại lịch sử trong tab <b>Kết quả thi cấp</b>.
                """
            )
            continue

        # 5) Kiểm tra đúng trình tự cấp thi
        expected_belt = get_expected_exam_belt_web(current_student_belt, previous_results)

        if cap_du_thi != expected_belt:
            errors.append(
                f"""
                <b>{ma_hv} - {ho_ten}</b><br>
                Lý do: Sai trình tự cấp thi.<br>
                Cấp được phép thi hiện tại: <b>{expected_belt}</b><br>
                Cấp đang chốt: <b>{cap_du_thi}</b><br>
                Quy tắc: Nếu quý trước <b>Đạt</b> thì quý sau được thi cấp tiếp theo.
                Nếu <b>Không đạt</b> hoặc <b>Vắng</b> thì quý sau phải thi lại cấp đó.
                """
            )
            continue

        ghi_chu = ""

        if ket_qua == "Vắng":
            ghi_chu = "Vắng thi"
        elif ket_qua == "Không đạt":
            ghi_chu = "Không đạt"

        payloads.append({
            "ky_thi": ky_thi,
            "ma_hv": ma_hv,
            "ho_ten": ho_ten,
            "cap_dai_thi": cap_du_thi,
            "so_thi": so_thi,
            "ket_qua": ket_qua,
            "ghi_chu": ghi_chu,
        })

        # 6) Nếu đạt thì cập nhật cấp mới cho student sau khi insert thành công
        if ket_qua == "Đạt":
            pass_updates.append({
                "ma_hv": ma_hv,
                "new_belt": cap_du_thi,
            })

    # Nếu có lỗi thì không chốt bất kỳ ai, tránh dữ liệu nửa đúng nửa sai
    if errors:
        session["exam_finalize_errors"] = errors

        return finalize_reply(False, back_endpoint, 400)

    if not payloads:
        flash("Không có dữ liệu hợp lệ để chốt kết quả.")
        return finalize_reply(False, back_endpoint, 400)

    try:
        # Lưu thông tin kỳ thi trước khi chốt kết quả
        save_exam_info_web(ky_thi, year, quarter, exam_info_check["data"])

        # Không xóa kết quả cũ nữa.
        # Vì mỗi mã HV / mỗi quý chỉ được chốt 1 lần.
        supabase.table(KETQUA_TABLE).insert(payloads).execute()

        # Cập nhật cấp mới cho học viên đạt
        for item in pass_updates:
            supabase.table(STUDENT_TABLE) \
                .update({"belt": item["new_belt"]}) \
                .eq("license", item["ma_hv"]) \
                .execute()

        flash(
            f"Đã chốt kết quả kỳ thi {ky_thi}: "
            f"{len(payloads)} võ sinh. "
            f"Đã cập nhật cấp mới cho {len(pass_updates)} võ sinh đạt."
        )

    except Exception as e:
        print("[FINALIZE EXAM ERROR]", e)
        flash(f"Lỗi chốt kết quả: {e}. Vui lòng kiểm tra dữ liệu đã lưu trước khi chốt lại; có thể một phần đã được ghi.")

        return finalize_reply(False, back_endpoint, 500)

    return finalize_reply(True, "results")

@app.get('/api/student/<license_code>')
def api_student(license_code):
    data = supabase.table(STUDENT_TABLE).select('*').eq('license', license_code).limit(1).execute().data
    return jsonify(data[0] if data else {})

STUDENT_TABLE = "student"
COACH_TABLE = "coaches"
HOCPHI_TABLE = "hocphi"
KETQUA_TABLE = "ketqua"
HOATDONG_TABLE = "hoatdong"
STUDENT_FEEDBACK_TABLE = "student_feedback"
ADMIN_USERS_TABLE = "admin_users"
COACH_ATTENDANCE_TABLE = "coach_attendance"
CLUB_FINANCE_TABLE = "club_finance_transactions"
EXAM_FINANCE_TABLE = "exam_finance_items"

RESTORE_SECURITY_TABLE = "restore_security"
RESTORE_HISTORY_TABLE = "restore_history"

BACKUP_MANIFEST_TABLE = "backup_manifests"
BACKUP_MANIFEST_ITEM_TABLE = "backup_manifest_items"

ACTIVITY_EVENTS_TABLE = "activity_events"
NOTIFICATION_TABLE = "notifications"
PAYMENT_SETTINGS_TABLE = "payment_settings"
APP_SETTINGS_TABLE = "app_settings"
NOTIFICATION_READ_TABLE = "notification_reads"
EXAM_INFO_TABLE = "exam_infos"
BELT_FLOW_WEB = [
    "Cấp 10", "Cấp 9", "Cấp 8", "Cấp 7", "Cấp 6",
    "Cấp 5", "Cấp 4", "Cấp 3", "Cấp 2", "Cấp 1",
    "1 Đẳng", "2 Đẳng", "3 Đẳng", "4 Đẳng", "5 Đẳng",
    "6 Đẳng", "7 Đẳng", "8 Đẳng", "9 Đẳng", "10 Đẳng"
]

def normalize_belt_name_web(belt):
    raw = str(belt or "").strip()

    if not raw:
        return ""

    # Chuẩn hóa Unicode: xử lý lỗi Cấp khác Cấp
    raw = unicodedata.normalize("NFC", raw)

    # Chuẩn hóa khoảng trắng
    raw = re.sub(r"\s+", " ", raw).strip()

    # Bản bỏ dấu để nhận mọi kiểu: Cấp, Cấp, cap, CẤP
    text_no_accent = remove_accents(raw).lower()
    text_no_accent = re.sub(r"\s+", " ", text_no_accent).strip()

    # Chuẩn hóa Cấp: Cấp 1, Cấp 1, cap 1, CAP 1 -> Cấp 1
    cap_match = re.search(r"cap\s*(\d+)", text_no_accent)
    if cap_match:
        return f"Cấp {int(cap_match.group(1))}"

    # Chuẩn hóa Đẳng: 1 đẳng, 1 Đẳng, 1 dang, 1 DANG -> 1 Đẳng
    dang_match = re.search(r"(\d+)\s*dang", text_no_accent)
    if dang_match:
        return f"{int(dang_match.group(1))} Đẳng"

    return raw

def supabase_public_url(bucket, filename):
    filename = str(filename or "").strip().lstrip("/")
    return f"{SUPABASE_URL}/storage/v1/object/public/{bucket}/{filename}"


def supabase_student_photo_public_url(filename):
    filename = str(filename or "").strip().lstrip("/")
    return supabase_public_url(STUDENT_PHOTO_BUCKET, filename)


def upload_club_asset_to_supabase(file_storage, folder="club-info"):
    """
    Upload ảnh logo/HLV/thông tin CLB lên Supabase Storage.
    """
    if not file_storage or not file_storage.filename:
        return ""

    filename = secure_filename(file_storage.filename)
    ext = filename.rsplit(".", 1)[-1].lower() if "." in filename else ""

    if ext not in ALLOWED_PHOTO_EXTENSIONS:
        raise ValueError("Ảnh chỉ nhận file JPG, JPEG, PNG hoặc WEBP.")

    storage_path = f"{folder}/{datetime.now().strftime('%Y%m%d%H%M%S%f')}.{ext}"
    content = file_storage.read()

    content_type_map = {
        "jpg": "image/jpeg",
        "jpeg": "image/jpeg",
        "png": "image/png",
        "webp": "image/webp",
    }

    try:
        supabase.storage.from_(CLUB_ASSET_BUCKET).upload(
            storage_path,
            content,
            {
                "content-type": content_type_map.get(ext, "application/octet-stream"),
                "upsert": "true"
            }
        )
    except Exception:
        supabase.storage.from_(CLUB_ASSET_BUCKET).update(
            storage_path,
            content,
            {
                "content-type": content_type_map.get(ext, "application/octet-stream"),
                "upsert": "true"
            }
        )

    return supabase_public_url(CLUB_ASSET_BUCKET, storage_path)

def get_avatar_face_cascade_web():
    """
    Bộ nhận diện khuôn mặt dùng cho ảnh đại diện.
    alt2 ổn định hơn với ảnh thẻ/chân dung chính diện,
    giảm nhận nhầm tóc, mắt hoặc cổ áo thành khuôn mặt.
    """

    cascade_path = (
        cv2.data.haarcascades
        + "haarcascade_frontalface_alt2.xml"
    )

    face_cascade = cv2.CascadeClassifier(
        cascade_path
    )

    if face_cascade.empty():
        raise RuntimeError(
            "Không tải được bộ nhận diện khuôn mặt OpenCV."
        )

    return face_cascade


def validate_student_avatar_bytes_web(image_bytes):
    """
    Kiểm tra ảnh đại diện học viên.

    Quy tắc:
    - Phải đọc được ảnh.
    - Phải phát hiện ít nhất 1 khuôn mặt thật.
    - Bỏ qua các vùng nhỏ bị OpenCV nhận nhầm
      như logo, huy chương, tay, cổ áo...
    - Chỉ báo nhiều người khi có từ 2 khuôn mặt
      đủ lớn và tách biệt rõ ràng.
    """

    if not image_bytes:
        return {
            "ok": False,
            "message": "File ảnh đang trống hoặc không đọc được.",
            "face_count": 0,
        }

    try:
        pil_image = Image.open(
            BytesIO(image_bytes)
        )

        pil_image = ImageOps.exif_transpose(
            pil_image
        )

        pil_image = pil_image.convert("RGB")

        image = cv2.cvtColor(
            np.array(pil_image),
            cv2.COLOR_RGB2BGR
        )

    except Exception:
        image = None

    if image is None:
        return {
            "ok": False,
            "message": (
                "Không đọc được file ảnh. "
                "Vui lòng chọn ảnh JPG, JPEG, PNG hoặc WEBP hợp lệ."
            ),
            "face_count": 0,
        }

    image_height, image_width = image.shape[:2]

    gray = cv2.cvtColor(
        image,
        cv2.COLOR_BGR2GRAY
    )

    detection_gray = cv2.equalizeHist(
        gray
    )

    # ==========================================
    # 1. Dùng frontalface_alt trước
    #    Ít false-positive hơn default
    # ==========================================
    cascade_alt = cv2.CascadeClassifier(
        cv2.data.haarcascades
        + "haarcascade_frontalface_alt.xml"
    )

    # Khuôn mặt phải có kích thước ít nhất
    # khoảng 10% cạnh ngắn của ảnh.
    min_face_size = max(
        40,
        int(
            min(
                image_width,
                image_height
            ) * 0.10
        )
    )

    faces = cascade_alt.detectMultiScale(
        detection_gray,
        scaleFactor=1.05,
        minNeighbors=4,
        minSize=(
            min_face_size,
            min_face_size
        ),
        flags=cv2.CASCADE_SCALE_IMAGE,
    )

    valid_faces = []

    for x, y, w, h in faces:

        # Bỏ box quá nhỏ
        if w < min_face_size or h < min_face_size:
            continue

        # Tỷ lệ khuôn mặt phải tương đối vuông
        ratio = w / float(h)

        if ratio < 0.70 or ratio > 1.35:
            continue

        valid_faces.append(
            (int(x), int(y), int(w), int(h))
        )

    # ==========================================
    # 2. Nếu ALT không tìm thấy,
    #    fallback sang DEFAULT
    # ==========================================
    if not valid_faces:

        cascade_default = cv2.CascadeClassifier(
            cv2.data.haarcascades
            + "haarcascade_frontalface_default.xml"
        )

        fallback_faces = cascade_default.detectMultiScale(
            detection_gray,
            scaleFactor=1.05,
            minNeighbors=5,
            minSize=(
                min_face_size,
                min_face_size
            ),
            flags=cv2.CASCADE_SCALE_IMAGE,
        )

        for x, y, w, h in fallback_faces:

            if w < min_face_size or h < min_face_size:
                continue

            ratio = w / float(h)

            if ratio < 0.70 or ratio > 1.35:
                continue

            # Bỏ những vùng sát mép trên bất thường.
            center_y = y + h / 2

            if center_y < image_height * 0.10:
                continue

            valid_faces.append(
                (int(x), int(y), int(w), int(h))
            )

    # ==========================================
    # 3. Không phát hiện được mặt
    # ==========================================
    if not valid_faces:
        return {
            "ok": False,
            "message": (
                "Không phát hiện rõ khuôn mặt học viên. "
                "Vui lòng chọn ảnh thấy rõ khuôn mặt."
            ),
            "face_count": 0,
            "image_width": image_width,
            "image_height": image_height,
        }

    # ==========================================
    # 4. Sắp theo kích thước khuôn mặt
    # ==========================================
    valid_faces.sort(
        key=lambda f: f[2] * f[3],
        reverse=True
    )

    main_face = valid_faces[0]

    main_area = (
        main_face[2]
        * main_face[3]
    )

    real_faces = [
        main_face
    ]

    # Chỉ tính khuôn mặt thứ 2 nếu đủ lớn
    # so với khuôn mặt chính.
    for face in valid_faces[1:]:

        area = face[2] * face[3]

        if area >= main_area * 0.45:
            real_faces.append(face)

    face_count = len(real_faces)

    # ==========================================
    # 5. Có nhiều người thật sự
    # ==========================================
    if face_count > 1:
        return {
            "ok": False,
            "message": (
                "Ảnh có nhiều khuôn mặt. "
                "Vui lòng chọn ảnh chỉ có một học viên."
            ),
            "face_count": face_count,
            "image_width": image_width,
            "image_height": image_height,
        }

    return {
        "ok": True,
        "message": "Ảnh phù hợp.",
        "face_count": 1,
        "image_width": image_width,
        "image_height": image_height,
        "face_box": main_face,
    }

def prepare_student_photo_for_upload(
    file_storage,
    target_width=780,
    target_height=1040,
    min_target_kb=300,
    max_target_kb=480
):
    """
    Chuẩn hóa ảnh học viên theo tỷ lệ 3x4 và nén thích ứng.

    Quy tắc:
    - Ảnh xuất ra dưới 300 KB: giữ nguyên mức chất lượng cao, không nén thêm.
    - Ảnh từ 300 đến 480 KB: giữ nguyên.
    - Ảnh trên 480 KB: tự giảm chất lượng từng bước.
    - Không cố ép ảnh nhỏ phải tăng lên 300 KB.
    - Chỉ giảm độ phân giải thêm khi giảm chất lượng vẫn chưa đủ.
    """

    # =========================================
    # ĐỌC FILE MỘT LẦN
    # Sau đó cùng dùng cho kiểm tra và xử lý ảnh.
    # =========================================
    try:
        file_storage.stream.seek(0)
    except Exception:
        pass

    original_content = file_storage.read()

    if not original_content:
        raise ValueError(
            "File ảnh đang trống hoặc không đọc được."
        )

    # =========================================
    # KIỂM TRA ẢNH TRƯỚC KHI CROP/UPLOAD
    # Áp dụng đồng thời cho Admin và học viên.
    # =========================================
    avatar_check = (
        validate_student_avatar_bytes_web(
            original_content
        )
    )

    if not avatar_check.get("ok"):
        raise ValueError(
            avatar_check.get("message")
            or "Ảnh không phù hợp làm ảnh đại diện."
        )

    print(
        "[AVATAR VALIDATION OK]",
        {
            "face_count": avatar_check.get(
                "face_count"
            ),
            "image_width": avatar_check.get(
                "image_width"
            ),
            "image_height": avatar_check.get(
                "image_height"
            ),
        }
    )

    img = Image.open(
        BytesIO(original_content)
    )

    img = ImageOps.exif_transpose(
        img
    )

    img = img.convert("RGB")

    # =========================
    # 1. CROP ĐÚNG TỶ LỆ 3x4
    # =========================
    src_w, src_h = img.size
    target_ratio = target_width / target_height
    src_ratio = src_w / src_h

    if src_ratio > target_ratio:
        # Ảnh quá ngang: cắt hai bên
        new_w = int(src_h * target_ratio)
        left = max(0, (src_w - new_w) // 2)

        img = img.crop((
            left,
            0,
            left + new_w,
            src_h
        ))

    elif src_ratio < target_ratio:
        # Ảnh quá dọc: ưu tiên giữ phần đầu và khuôn mặt
        new_h = int(src_w / target_ratio)
        extra_h = src_h - new_h

        top = max(0, int(extra_h * 0.10))

        if top + new_h > src_h:
            top = max(0, src_h - new_h)

        img = img.crop((
            0,
            top,
            src_w,
            top + new_h
        ))

    # =========================
    # 2. CHỈ THU NHỎ, KHÔNG PHÓNG TO
    # =========================
    crop_w, crop_h = img.size

    if crop_w > target_width or crop_h > target_height:
        img = img.resize(
            (target_width, target_height),
            Image.Resampling.LANCZOS
        )

    # Không GaussianBlur vì dễ làm ảnh mặt bị mềm/mờ.

    min_target_bytes = int(min_target_kb * 1024)
    max_target_bytes = int(max_target_kb * 1024)

    def save_jpeg(image, quality):
        output = BytesIO()

        image.save(
            output,
            format="JPEG",
            quality=quality,
            optimize=True,
            progressive=True,
            subsampling="4:2:0"
        )

        return output.getvalue()

    # =========================
    # 3. THỬ CHẤT LƯỢNG CAO TRƯỚC
    # =========================
    content = save_jpeg(img, 95)

    # Ảnh dưới 300 KB hoặc nằm trong 300–480 KB:
    # giữ nguyên bản quality 95, không giảm thêm.
    if len(content) <= max_target_bytes:
        return content

    # =========================
    # 4. ẢNH TRÊN 480 KB:
    # GIẢM CHẤT LƯỢNG TỪ TỪ
    # =========================
    quality_levels = [
        93,
        91,
        89,
        87,
        85,
        83,
        81,
        79
    ]

    best_content = content

    for quality in quality_levels:
        test_content = save_jpeg(img, quality)

        # Luôn giữ bản nhỏ nhất đã thử
        if len(test_content) < len(best_content):
            best_content = test_content

        # Đạt dưới 480 KB thì dừng ngay
        if len(test_content) <= max_target_bytes:
            return test_content

    # =========================
    # 5. VẪN TRÊN 480 KB:
    # GIẢM NHẸ ĐỘ PHÂN GIẢI
    # =========================
    resize_levels = [
        (720, 960),
        (660, 880),
        (600, 800)
    ]

    original_img = img

    for width, height in resize_levels:
        smaller_img = original_img.resize(
            (width, height),
            Image.Resampling.LANCZOS
        )

        for quality in [88, 85, 82, 79]:
            test_content = save_jpeg(smaller_img, quality)

            if len(test_content) < len(best_content):
                best_content = test_content

            if len(test_content) <= max_target_bytes:
                return test_content

    # Trường hợp ảnh cực nhiều chi tiết:
    # trả về bản nhỏ nhất đã tạo được.
    return best_content

def upload_student_photo_storage_web(
    storage_path,
    content,
):
    """
    Upload hoặc ghi đè ảnh JPG vào bucket student-photos.
    """
    try:
        supabase.storage \
            .from_(STUDENT_PHOTO_BUCKET) \
            .upload(
                storage_path,
                content,
                {
                    "content-type": "image/jpeg",
                    "upsert": "true",
                }
            )

    except Exception:
        supabase.storage \
            .from_(STUDENT_PHOTO_BUCKET) \
            .update(
                storage_path,
                content,
                {
                    "content-type": "image/jpeg",
                    "upsert": "true",
                }
            )


def delete_student_storage_files_web(paths):
    """
    Xóa file Storage an toàn.
    Không làm hỏng luồng nếu file đã không còn tồn tại.
    """
    cleaned_paths = []

    for path in paths or []:
        path = str(path or "").strip().strip("/")

        if path and path not in cleaned_paths:
            cleaned_paths.append(path)

    if not cleaned_paths:
        return

    try:
        supabase.storage \
            .from_(STUDENT_PHOTO_BUCKET) \
            .remove(cleaned_paths)

    except Exception as error:
        print(
            "[DELETE STUDENT STORAGE FILE ERROR]",
            repr(error)
        )


def get_pending_avatar_feedback_web(license_code):
    """
    Lấy yêu cầu đổi ảnh đang chờ duyệt của học viên.
    """
    license_code = str(
        license_code or ""
    ).strip()

    if not license_code:
        return {}

    try:
        rows = (
            supabase.table(STUDENT_FEEDBACK_TABLE)
            .select("*")
            .eq("student_license", license_code)
            .eq("feedback_type", "avatar_change")
            .eq("status", "pending")
            .order("created_at", desc=True)
            .limit(1)
            .execute()
            .data
            or []
        )

        return rows[0] if rows else {}

    except Exception as error:
        print(
            "[GET PENDING AVATAR FEEDBACK ERROR]",
            repr(error)
        )

        return {}


def save_student_official_photo_web(
    license_code,
    content,
):
    """
    Lưu ảnh chính thức của học viên:
    - Xóa ảnh cũ khác đuôi.
    - Upload thành license.jpg.
    - Cập nhật photo_url trong bảng student.
    """
    license_code = str(
        license_code or ""
    ).strip()

    if not license_code:
        raise ValueError(
            "Thiếu mã hội viên."
        )

    official_path = f"{license_code}.jpg"

    old_paths = [
        f"{license_code}.jpg",
        f"{license_code}.jpeg",
        f"{license_code}.png",
        f"{license_code}.webp",
    ]

    delete_student_storage_files_web(
        old_paths
    )

    upload_student_photo_storage_web(
        official_path,
        content,
    )

    photo_url = (
        supabase_student_photo_public_url(
            official_path
        )
    )

    photo_url_with_version = (
        f"{photo_url}"
        f"?v={int(datetime.now().timestamp())}"
    )

    (
        supabase.table(STUDENT_TABLE)
        .update({
            "photo_url": photo_url_with_version
        })
        .eq("license", license_code)
        .execute()
    )

    return {
        "storage_path": official_path,
        "photo_url": photo_url_with_version,
    }

def get_existing_student_official_photo_web(
    license_code,
):
    """
    Kiểm tra ảnh đại diện chính thức có thật trong Storage.

    Không dựa riêng vào student.photo_url vì URL có thể còn
    nhưng file Storage đã bị xóa.

    Trả về:
    {
        "exists": True/False,
        "storage_path": "...",
        "photo_url": "..."
    }
    """

    license_code = str(
        license_code or ""
    ).strip()

    if not license_code:
        return {
            "exists": False,
            "storage_path": "",
            "photo_url": "",
        }

    possible_paths = [
        f"{license_code}.jpg",
        f"{license_code}.jpeg",
        f"{license_code}.png",
        f"{license_code}.webp",
    ]

    try:
        # Ảnh chính thức nằm ở thư mục gốc của bucket.
        storage_items = (
            supabase.storage
            .from_(STUDENT_PHOTO_BUCKET)
            .list(
                "",
                {
                    "limit": 1000,
                    "offset": 0,
                    "search": license_code,
                }
            )
            or []
        )

        existing_names = {
            str(item.get("name") or "").strip()
            for item in storage_items
            if item.get("name")
        }

        for storage_path in possible_paths:
            if storage_path not in existing_names:
                continue

            photo_url = (
                supabase_student_photo_public_url(
                    storage_path
                )
            )

            photo_url_with_version = (
                f"{photo_url}"
                f"?v={int(datetime.now().timestamp())}"
            )

            return {
                "exists": True,
                "storage_path": storage_path,
                "photo_url": photo_url_with_version,
            }

    except Exception as error:
        app.logger.exception(
            "Cannot check official student photo in Storage"
        )

        # Dự phòng: nếu không đọc được Storage,
        # kiểm tra cột photo_url trong bảng student.
        try:
            rows = (
                supabase.table(STUDENT_TABLE)
                .select("photo_url")
                .eq("license", license_code)
                .limit(1)
                .execute()
                .data
                or []
            )

            database_photo_url = str(
                rows[0].get("photo_url")
                if rows
                else ""
            ).strip()

            if database_photo_url:
                return {
                    "exists": True,
                    "storage_path": "",
                    "photo_url": database_photo_url,
                }

        except Exception:
            pass

    return {
        "exists": False,
        "storage_path": "",
        "photo_url": "",
    }

def clear_broken_student_photo_url_web(
    license_code,
):
    """
    Nếu bảng student còn photo_url nhưng file thật đã mất,
    xóa URL cũ để giao diện quay về avatar chữ cái.
    """

    license_code = str(
        license_code or ""
    ).strip()

    if not license_code:
        return

    try:
        (
            supabase.table(STUDENT_TABLE)
            .update({
                "photo_url": None
            })
            .eq("license", license_code)
            .execute()
        )

    except Exception:
        app.logger.exception(
            "Cannot clear broken student photo URL"
        )

def get_student_photo_url(license_code):
    license_code = str(license_code or "").strip()

    if not license_code:
        return ""

    try:
        rows = supabase.table(STUDENT_TABLE) \
            .select("photo_url") \
            .eq("license", license_code) \
            .limit(1) \
            .execute().data or []

        if rows and rows[0].get("photo_url"):
            return rows[0].get("photo_url")

    except Exception as e:
        print("[GET STUDENT PHOTO URL ERROR]", e)

    return ""

def rename_student_photo_file(old_license, new_license):
    old_license = str(old_license or "").strip()
    new_license = str(new_license or "").strip()

    if not old_license or not new_license or old_license == new_license:
        return

    for ext in ["jpg", "jpeg", "png", "webp"]:
        old_path = STUDENT_PHOTO_DIR / f"{old_license}.{ext}"
        new_path = STUDENT_PHOTO_DIR / f"{new_license}.{ext}"

        if old_path.exists():
            if new_path.exists():
                new_path.unlink()
            old_path.rename(new_path)
            break

@app.get("/api/student-detail/<license_code>")
def api_student_detail(license_code):
    license_code = str(license_code or "").strip()

    student_rows = safe_rows(STUDENT_TABLE, "*", license=license_code)
    student = student_rows[0] if student_rows else {}

    results = safe_rows(KETQUA_TABLE, "*", ma_hv=license_code)
    activities = safe_rows(HOATDONG_TABLE, "*", ma_hv=license_code)

    results.sort(key=lambda r: str(r.get("ky_thi") or ""), reverse=True)
    activities.sort(key=lambda r: str(r.get("thoi_gian") or ""), reverse=True)

    return jsonify({
        "student": student,
        "health": {key: health_book_decode(student.get(key)) for key in HEALTH_BOOK_FIELDS},
        "results": results,
        "activities": activities,
        "photo_url": get_student_photo_url(license_code)
    })

@app.post("/api/student-photo-upload/<license_code>")
def api_student_photo_upload(license_code):
    license_code = str(license_code or "").strip()

    if not license_code:
        return jsonify({"ok": False, "message": "Thiếu mã hội viên"}), 400

    if "photo" not in request.files:
        return jsonify({"ok": False, "message": "Chưa chọn hình"}), 400

    file = request.files["photo"]

    if not file or not file.filename:
        return jsonify({"ok": False, "message": "File hình không hợp lệ"}), 400

    filename = secure_filename(file.filename)
    ext = filename.rsplit(".", 1)[-1].lower() if "." in filename else ""

    if ext not in ALLOWED_PHOTO_EXTENSIONS:
        return jsonify({
            "ok": False,
            "message": "Chỉ cho phép ảnh JPG, JPEG, PNG hoặc WEBP"
        }), 400

    try:
        # Luôn xử lý và lưu ảnh học viên thành JPG chuẩn 3x4
        storage_path = f"{license_code}.jpg"
        content = prepare_student_photo_for_upload(file)

        # Xóa toàn bộ ảnh cũ khác đuôi để mỗi học viên chỉ còn 1 ảnh
        old_paths = [
            f"{license_code}.jpg",
            f"{license_code}.jpeg",
            f"{license_code}.png",
            f"{license_code}.webp",
        ]

        try:
            supabase.storage.from_(STUDENT_PHOTO_BUCKET).remove(old_paths)
        except Exception:
            pass

        # Upload mới / ghi đè ảnh cũ
        try:
            supabase.storage.from_(STUDENT_PHOTO_BUCKET).upload(
                storage_path,
                content,
                {
                    "content-type": "image/jpeg",
                    "upsert": "true"
                }
            )
        except Exception:
            supabase.storage.from_(STUDENT_PHOTO_BUCKET).update(
                storage_path,
                content,
                {
                    "content-type": "image/jpeg",
                    "upsert": "true"
                }
            )

        photo_url = supabase_student_photo_public_url(storage_path)

        # Thêm version chống cache để web hiện ảnh mới ngay
        photo_url_with_version = f"{photo_url}?v={int(datetime.now().timestamp())}"

        # Lưu link ảnh vào bảng student
        supabase.table(STUDENT_TABLE) \
            .update({"photo_url": photo_url_with_version}) \
            .eq("license", license_code) \
            .execute()

        return jsonify({
            "ok": True,
            "photo_url": photo_url_with_version
        })

    except ValueError as error:
        return jsonify({
            "ok": False,
            "message": str(error)
        }), 400

    except Exception as error:
        print(
            "[STUDENT PHOTO UPLOAD ERROR]",
            repr(error)
        )

        return jsonify({
            "ok": False,
            "message": (
                "Không thể cập nhật ảnh học viên. "
                f"Chi tiết: {error}"
            )
        }), 500

def sync_student_profile_to_related_tables(license_code):
    """
    Đồng bộ thông tin học viên từ bảng student sang các bảng liên quan.
    student là bảng gốc.
    """

    license_code = str(license_code or "").strip()

    if not license_code:
        return

    try:
        rows = supabase.table(STUDENT_TABLE) \
            .select("*") \
            .eq("license", license_code) \
            .limit(1) \
            .execute().data or []

        if not rows:
            return

        s = rows[0]

        name = str(s.get("name") or "").strip()
        birthdate = str(s.get("birthdate") or "").strip()
        gender = str(s.get("gender") or "").strip()
        classroom = str(s.get("classroom") or "").strip()
        timeclass = str(s.get("timeclass") or "").strip()
        clup = str(s.get("clup") or "").strip()
        phone = str(s.get("phonenumber") or "").strip()

        # =========================
        # 1. HỌC PHÍ
        # hocphi đang lưu snapshot: họ tên, ngày sinh, giới tính, lớp, ca
        # =========================
        try:
            supabase.table(HOCPHI_TABLE) \
                .update({
                    "ho_ten": name,
                    "ngay_sinh": birthdate,
                    "gioi_tinh": gender,
                    "lop": classroom,
                    "ca": timeclass,
                }) \
                .eq("ma_hv", license_code) \
                .execute()
        except Exception as e:
            print("[SYNC HOCPHI PROFILE ERROR]", e)

        # =========================
        # 2. KẾT QUẢ THI CẤP
        # ketqua đang lưu ho_ten
        # =========================
        try:
            supabase.table(KETQUA_TABLE) \
                .update({
                    "ho_ten": name,
                }) \
                .eq("ma_hv", license_code) \
                .execute()
        except Exception as e:
            print("[SYNC KETQUA PROFILE ERROR]", e)

        # =========================
        # 3. HOẠT ĐỘNG
        # hoatdong đang lưu ho_ten
        # =========================
        try:
            supabase.table(HOATDONG_TABLE) \
                .update({
                    "ho_ten": name,
                }) \
                .eq("ma_hv", license_code) \
                .execute()
        except Exception as e:
            print("[SYNC HOATDONG PROFILE ERROR]", e)

        # =========================
        # 4. THÔNG BÁO GỬI RIÊNG
        # notifications đang lưu target_name
        # =========================
        try:
            supabase.table(NOTIFICATION_TABLE) \
                .update({
                    "target_name": name,
                }) \
                .eq("target_license", license_code) \
                .execute()
        except Exception as e:
            print("[SYNC NOTIFICATION TARGET NAME ERROR]", e)

    except Exception as e:
        print("[SYNC STUDENT PROFILE ERROR]", e)

@app.post("/api/student-field-update")
def api_student_field_update():
    data = request.get_json(silent=True) or {}

    license_code = str(data.get("license") or "").strip()
    field = str(data.get("field") or "").strip()
    value = str(data.get("value") or "").strip()

    allowed_fields = {
        "name",
        "birthdate",
        "gender",
        "phonenumber",
        "address",
        "telegram_id",
        "license",
        "classroom",
        "timeclass",
        "clup",
        "belt",
        "family",
        "active",
    }

    if not license_code or not field:
        return jsonify({
            "ok": False,
            "message": "Thiếu mã hội viên hoặc trường cần sửa"
        }), 400

    if field not in allowed_fields:
        return jsonify({
            "ok": False,
            "message": "Trường này không được phép sửa"
        }), 400

    try:
        # =========================
        # ĐỔI MÃ HỘI VIÊN TOÀN HỆ THỐNG
        # =========================
        if field == "license":
            old_license = license_code.strip()
            new_license = value.strip()

            if not new_license:
                return jsonify({
                    "ok": False,
                    "message": "Mã hội viên không được trống"
                }), 400

            if new_license == old_license:
                sync_student_profile_to_related_tables(old_license)

                return jsonify({
                    "ok": True,
                    "new_license": new_license,
                    "message": "Mã hội viên không thay đổi. Đã kiểm tra đồng bộ dữ liệu liên quan."
                })

            # Kiểm tra mã mới có trùng không
            duplicated = supabase.table(STUDENT_TABLE) \
                .select("license,name,birthdate") \
                .eq("license", new_license) \
                .limit(1) \
                .execute().data or []

            if duplicated:
                old = duplicated[0]

                return jsonify({
                    "ok": False,
                    "message": (
                        f"Mã HV {new_license} đã tồn tại cho học viên "
                        f"{old.get('name', '')} - {old.get('birthdate', '')}. "
                        f"Không thể đổi sang mã bị trùng."
                    )
                }), 400

            # Lấy học viên hiện tại
            student_rows = supabase.table(STUDENT_TABLE) \
                .select("*") \
                .eq("license", old_license) \
                .limit(1) \
                .execute().data or []

            if not student_rows:
                return jsonify({
                    "ok": False,
                    "message": f"Không tìm thấy mã HV cũ: {old_license}"
                }), 404

            old_student = student_rows[0]

            student_update = {
                "license": new_license
            }

            old_username = str(old_student.get("portal_username") or "").strip()

            # Nếu username portal đang là mã cũ thì đổi sang mã mới
            if not old_username or old_username == old_license:
                student_update["portal_username"] = new_license

            # 1. Đổi mã trong student trước
            supabase.table(STUDENT_TABLE) \
                .update(student_update) \
                .eq("license", old_license) \
                .execute()

            # 2. Đổi mã trong các bảng liên quan
            supabase.table(HOCPHI_TABLE) \
                .update({"ma_hv": new_license}) \
                .eq("ma_hv", old_license) \
                .execute()

            supabase.table(KETQUA_TABLE) \
                .update({"ma_hv": new_license}) \
                .eq("ma_hv", old_license) \
                .execute()

            supabase.table(HOATDONG_TABLE) \
                .update({"ma_hv": new_license}) \
                .eq("ma_hv", old_license) \
                .execute()

            try:
                supabase.table(NOTIFICATION_TABLE) \
                    .update({"target_license": new_license}) \
                    .eq("target_license", old_license) \
                    .execute()
            except Exception as e:
                print("[UPDATE NOTIFICATION TARGET LICENSE ERROR]", e)

            try:
                supabase.table(NOTIFICATION_READ_TABLE) \
                    .update({"student_license": new_license}) \
                    .eq("student_license", old_license) \
                    .execute()
            except Exception as e:
                print("[UPDATE NOTIFICATION READ LICENSE ERROR]", e)

            # 3. Sau khi đổi mã xong, lấy student làm gốc và đồng bộ lại tên/ngày sinh/lớp/ca...
            sync_student_profile_to_related_tables(new_license)

            return jsonify({
                "ok": True,
                "new_license": new_license,
                "message": (
                    f"Đã đổi mã HV từ {old_license} sang {new_license}. "
                    f"Đã đồng bộ lại học phí, thi cấp, hoạt động và thông báo."
                )
            })

        # =========================
        # CẬP NHẬT CÁC TRƯỜNG KHÁC
        # Sau khi sửa student, quét lại các bảng liên quan.
        # =========================
        update_student_admin_profile(license_code, {field: value})

        # Nếu sửa các thông tin có thể ảnh hưởng bảng khác thì đồng bộ lại
        fields_need_sync = {
            "name",
            "birthdate",
            "gender",
            "classroom",
            "timeclass",
            "clup",
            "phonenumber",
            "address",
        }

        if field in fields_need_sync:
            sync_student_profile_to_related_tables(license_code)

        return jsonify({
            "ok": True,
            "message": "Đã cập nhật và kiểm tra đồng bộ dữ liệu liên quan."
        })

    except Exception as e:
        print("[STUDENT FIELD UPDATE ERROR]", e)

        return jsonify({
            "ok": False,
            "message": str(e)
        }), 500

def get_next_belt_web(current_belt):
    current_belt = normalize_belt_name_web(current_belt)

    # Khóa riêng các trường hợp dễ lỗi
    if current_belt == "Cấp 1":
        return "1 Đẳng"

    if current_belt == "1 Đẳng":
        return "2 Đẳng"

    if current_belt == "2 Đẳng":
        return "3 Đẳng"

    if current_belt == "3 Đẳng":
        return "4 Đẳng"

    next_map = {
        "Cấp 10": "Cấp 9",
        "Cấp 9": "Cấp 8",
        "Cấp 8": "Cấp 7",
        "Cấp 7": "Cấp 6",
        "Cấp 6": "Cấp 5",
        "Cấp 5": "Cấp 4",
        "Cấp 4": "Cấp 3",
        "Cấp 3": "Cấp 2",
        "Cấp 2": "Cấp 1",

        "Cấp 1": "1 Đẳng",
        "1 Đẳng": "2 Đẳng",
        "2 Đẳng": "3 Đẳng",
        "3 Đẳng": "4 Đẳng",
        "4 Đẳng": "5 Đẳng",
        "5 Đẳng": "6 Đẳng",
        "6 Đẳng": "7 Đẳng",
        "7 Đẳng": "8 Đẳng",
        "8 Đẳng": "9 Đẳng",
        "9 Đẳng": "10 Đẳng",
    }

    return next_map.get(current_belt, current_belt)

def belt_css_class_web(belt_name):
    s = str(belt_name or "").strip().lower()
    s = remove_accents(s)
    s = s.replace(" ", "-")
    return s

def get_previous_belt_web(current_belt):
    current_belt = normalize_belt_name_web(current_belt)

    if current_belt in BELT_FLOW_WEB:
        idx = BELT_FLOW_WEB.index(current_belt)
        if idx - 1 >= 0:
            return BELT_FLOW_WEB[idx - 1]

    return current_belt or "Cấp 10"

def get_belt_index_web(belt):
    belt = str(belt or "").strip()
    if belt in BELT_FLOW_WEB:
        return BELT_FLOW_WEB.index(belt)
    return -1


def parse_ky_thi_web(ky_thi):
    """
    Nhận dạng:
    - Thi cấp: 2026-Q1, 2026-Q2, 2026-Q3, 2026-Q4
    - Thi đẳng: L1-2026, L2-2026, MN-2026, MT-2026, MB-2026, QG-2026

    Trả về số để so sánh thứ tự kỳ thi.
    """
    s = str(ky_thi or "").strip().upper()

    if not s:
        return 0

    # Thi cấp: 2026-Q3
    m = re.match(r"^(20\d{2})-Q([1-4])$", s)
    if m:
        year = int(m.group(1))
        q = int(m.group(2))
        return year * 100 + q

    # Thi đẳng: L1-2026, MN-2026...
    dan_order = {
        "L1": 11,
        "L2": 12,
        "MN": 13,
        "MT": 14,
        "MB": 15,
        "QG": 16,
    }

    m = re.match(r"^(L1|L2|MN|MT|MB|QG)-(20\d{2})$", s)
    if m:
        code = m.group(1)
        year = int(m.group(2))
        return year * 100 + dan_order.get(code, 0)

    # Dự phòng nếu dữ liệu cũ bị đảo: 2026-L1
    m = re.match(r"^(20\d{2})-(L1|L2|MN|MT|MB|QG)$", s)
    if m:
        year = int(m.group(1))
        code = m.group(2)
        return year * 100 + dan_order.get(code, 0)

    return 0


def get_expected_exam_belt_web(student_belt, previous_results):
    """
    Tính cấp dự thi đúng theo hiện trạng mới nhất.

    Quy tắc:
    - Nếu chưa từng thi: cấp dự thi = cấp kế tiếp của cấp hiện tại trong student.
    - Nếu lần gần nhất Vắng hoặc Không đạt: thi lại đúng cấp đó.
    - Nếu lần gần nhất Đạt: cấp dự thi = cấp kế tiếp của cấp hiện tại trong student.
      Vì student.belt đã được cập nhật sau khi chốt Đạt.
    """

    student_belt = normalize_belt_name_web(student_belt)

    if not previous_results:
        return get_next_belt_web(student_belt)

    previous_results = sorted(
        previous_results,
        key=lambda r: parse_ky_thi_web(r.get("ky_thi")),
        reverse=True
    )

    last = previous_results[0]
    last_exam_belt = normalize_belt_name_web(last.get("cap_dai_thi"))
    last_result = str(last.get("ket_qua") or "").strip()

    # Nếu quý trước vắng hoặc không đạt thì quý sau thi lại cấp đó
    if last_result in ["Không đạt", "Vắng"]:
        return last_exam_belt

    # Nếu quý trước đạt thì lấy cấp hiện tại trong student để tính cấp tiếp theo
    if last_result == "Đạt":
        if student_belt in BELT_FLOW_WEB:
            return get_next_belt_web(student_belt)

        return get_next_belt_web(last_exam_belt)

    # Trường hợp dữ liệu lạ thì ưu tiên cấp hiện tại
    if student_belt in BELT_FLOW_WEB:
        return get_next_belt_web(student_belt)

    return get_next_belt_web(last_exam_belt)

def recalc_student_belt_after_delete_web(student_license, deleted_exam_belt=""):
    """
    Tính lại cấp hiện tại của học viên sau khi xóa kết quả.

    Nguyên tắc:
    - Nếu còn kết quả Đạt trước đó => cấp hiện tại = cấp Đạt gần nhất.
    - Nếu không còn kết quả Đạt nào => cấp hiện tại = cấp trước của cấp vừa xóa.
      VD: xóa kết quả Đạt Cấp 7 => học viên quay về Cấp 8.
    """

    student_rows = safe_rows(STUDENT_TABLE, "*", license=student_license)
    student = student_rows[0] if student_rows else {}

    if not student:
        return ""

    current_belt = str(student.get("belt") or "").strip() or "Cấp 10"

    results = safe_rows(KETQUA_TABLE, "*", ma_hv=student_license)

    results = sorted(
        results,
        key=lambda r: parse_ky_thi_web(r.get("ky_thi")),
        reverse=True
    )

    # Nếu còn lịch sử Đạt thì lấy cấp Đạt mới nhất
    for r in results:
        if str(r.get("ket_qua") or "").strip() == "Đạt":
            passed_belt = str(r.get("cap_dai_thi") or "").strip()
            if passed_belt:
                return passed_belt

    # Nếu không còn kết quả Đạt nào, quay về cấp trước khi thi cấp vừa xóa
    deleted_exam_belt = str(deleted_exam_belt or "").strip()

    if deleted_exam_belt:
        return get_previous_belt_web(deleted_exam_belt)

    return current_belt or "Cấp 10"

def format_result_error_web(ma_hv, ho_ten, message):
    return f"{ma_hv} - {ho_ten}: {message}"

def clear_student_temp_leave_if_paid(license_code, month_codes):
    """
    Khi học viên đóng học phí lại, nếu tháng đóng trùng với tháng đang tạm nghỉ
    thì tự hủy trạng thái tạm nghỉ.
    """
    license_code = str(license_code or "").strip()

    if not license_code:
        return

    raw = str(month_codes or "")
    codes = [
        x.strip()
        for x in re.split(r"\s*-\s*", raw)
        if x.strip()
    ]

    if not codes:
        return

    try:
        rows = supabase.table(STUDENT_TABLE) \
            .select("license,temp_leave_month,temp_leave_year") \
            .eq("license", license_code) \
            .limit(1) \
            .execute().data or []

        if not rows:
            return

        student = rows[0]

        temp_month = student.get("temp_leave_month")
        temp_year = student.get("temp_leave_year")

        if not temp_month or not temp_year:
            return

        temp_code = f"{int(temp_month):02d}{int(temp_year)}"

        if temp_code in codes:
            supabase.table(STUDENT_TABLE) \
                .update({
                    "temp_leave_month": None,
                    "temp_leave_year": None,
                    "temp_leave_note": None,
                }) \
                .eq("license", license_code) \
                .execute()

    except Exception as e:
        print("[CLEAR TEMP LEAVE IF PAID ERROR]", e)

def safe_rows(table_name, select_text="*", **filters):
    try:
        q = supabase.table(table_name).select(select_text)

        for k, v in filters.items():
            q = q.eq(k, v)

        return q.execute().data or []

    except Exception as e:
        # Không dùng tiếng Việt ở print để tránh lỗi UnicodeEncodeError trên Windows terminal
        try:
            print(f"[WARN] Cannot read table {table_name}: {repr(e)}")
        except:
            pass

        return []


def get_prev_month_year(month, year):
    month = int(month)
    year = int(year)

    if month == 1:
        return 12, year - 1

    return month - 1, year


def get_month_code_web(month, year):
    return f"{int(month):02d}{int(year)}"


def parse_fee_datetime_web(raw):
    raw = str(raw or "").strip()

    if not raw:
        return None

    try:
        return datetime.fromisoformat(raw.replace("Z", "+00:00"))
    except:
        return None


def safe_due_date_web(year, month, day):
    year = int(year)
    month = int(month)
    day = int(day)

    last_day = calendar.monthrange(year, month)[1]
    day = min(day, last_day)

    return date(year, month, day)


def get_compare_date_web(year, month):
    """
    Ngày dùng để tính số ngày còn lại trên trang chưa đóng phí.

    - Tháng hiện tại hoặc tháng tương lai:
      luôn tính từ ngày hôm nay.

    - Tháng đã qua:
      dùng ngày cuối tháng được lọc để xem trạng thái lịch sử.
    """
    today = date.today()

    year = int(year)
    month = int(month)

    selected_month = date(year, month, 1)
    current_month = date(today.year, today.month, 1)

    # Tháng hiện tại hoặc tương lai:
    # tính đúng số ngày còn lại từ hôm nay.
    if selected_month >= current_month:
        return today

    # Tháng trong quá khứ:
    # đối chiếu tại ngày cuối tháng đó.
    last_day = calendar.monthrange(year, month)[1]

    return date(year, month, last_day)


@app.get("/unpaid")
def unpaid():
    now = datetime.now()

    year = request.args.get("year", str(now.year))
    month = request.args.get("month", str(now.month))

    try:
        year_int = int(year)
        month_int = int(month)
    except:
        year_int = now.year
        month_int = now.month

    current_code = get_month_code_web(month_int, year_int)

    prev_month, prev_year = get_prev_month_year(month_int, year_int)
    prev_code = get_month_code_web(prev_month, prev_year)

    compare_date = get_compare_date_web(year_int, month_int)

    students = safe_rows(STUDENT_TABLE)
    fees = safe_rows(HOCPHI_TABLE)

    # =========================
    # 1) Ai đã đóng tháng đang lọc thì loại khỏi danh sách chưa đóng
    # =========================
    paid_current_ids = set()

    for f in fees:
        ma_thang = str(f.get("ma_thang") or "")
        ma_hv = str(f.get("ma_hv") or "").strip()

        if ma_hv and current_code in ma_thang:
            paid_current_ids.add(ma_hv)

    # =========================
    # 2) Lấy lần đóng gần nhất của tháng trước cho từng HV
    # =========================
    last_prev_fee_by_student = {}

    for f in fees:
        ma_thang = str(f.get("ma_thang") or "")
        ma_hv = str(f.get("ma_hv") or "").strip()

        if not ma_hv:
            continue

        if prev_code not in ma_thang:
            continue

        paid_dt = parse_fee_datetime_web(f.get("thoi_gian"))

        if not paid_dt:
            continue

        old = last_prev_fee_by_student.get(ma_hv)

        if not old or paid_dt > old["paid_dt"]:
            last_prev_fee_by_student[ma_hv] = {
                "paid_dt": paid_dt,
                "fee": f
            }

    rows = []

    summary = {
        "total": 0,
        "vang_lai": 0,
        "not_due": 0,
        "near_7_4": 0,
        "near_3_0": 0,
        "overdue": 0,
        "temp_leave": 0,
    }

    for s in students:
        active = str(s.get("active") or "").strip().lower()

        # Chỉ xét HV đang hoạt động
        if active not in ["có", "1", "true", "yes"]:
            continue

        license_code = str(s.get("license") or "").strip()

        if not license_code:
            continue

        # Đã đóng tháng đang lọc rồi thì không nằm trong danh sách chưa đóng
        if license_code in paid_current_ids:
            continue

        row = dict(s)

        # =========================
        # TẠM NGHỈ 1 THÁNG
        # Nếu học viên được set tạm nghỉ đúng tháng/năm đang lọc
        # thì ưu tiên hiện trạng thái này.
        # =========================
        temp_leave_month = s.get("temp_leave_month")
        temp_leave_year = s.get("temp_leave_year")

        try:
            is_temp_leave = (
                int(temp_leave_month or 0) == int(month_int)
                and int(temp_leave_year or 0) == int(year_int)
            )
        except:
            is_temp_leave = False

        if is_temp_leave:
            row["fee_status"] = "temp_leave"
            row["fee_status_label"] = "Tạm nghỉ 1 tháng"
            row["fee_due_date"] = "—"
            row["fee_days_left"] = "—"
            row["fee_row_class"] = "fee-row-temp-leave"

            summary["temp_leave"] += 1
            rows.append(row)
            continue

        prev_fee_info = last_prev_fee_by_student.get(license_code)

        # =========================
        # 3) Không có đóng tháng trước => HV vãng lai
        # =========================
        if not prev_fee_info:
            row["fee_status"] = "vang_lai"
            row["fee_status_label"] = "HV vãng lai"
            row["fee_due_date"] = "—"
            row["fee_days_left"] = "—"
            row["fee_row_class"] = "fee-row-vang-lai"

            summary["vang_lai"] += 1
            rows.append(row)
            continue

        # =========================
        # 4) Có đóng tháng trước => lấy ngày đóng tháng trước làm ngày đến hạn tháng này
        # VD đóng 15/6 -> hạn tháng 7 là 15/7
        # =========================
        last_paid_dt = prev_fee_info["paid_dt"]
        due_date = safe_due_date_web(year_int, month_int, last_paid_dt.day)

        days_left = (due_date - compare_date).days

        row["fee_due_date"] = due_date.strftime("%d/%m/%Y")
        row["fee_days_left"] = days_left

        if days_left < 0:
            row["fee_status"] = "overdue"
            row["fee_status_label"] = "Quá hạn"
            row["fee_row_class"] = "fee-row-overdue"
            summary["overdue"] += 1

        elif 0 <= days_left <= 3:
            row["fee_status"] = "near_3_0"
            row["fee_status_label"] = "Gần đến hạn 3-0 ngày"
            row["fee_row_class"] = "fee-row-near-orange"
            summary["near_3_0"] += 1

        elif 4 <= days_left <= 7:
            row["fee_status"] = "near_7_4"
            row["fee_status_label"] = "Gần đến hạn 7-4 ngày"
            row["fee_row_class"] = "fee-row-near-yellow"
            summary["near_7_4"] += 1

        else:
            row["fee_status"] = "not_due"
            row["fee_status_label"] = "Chưa đến hạn"
            row["fee_row_class"] = "fee-row-not-due"
            summary["not_due"] += 1

        rows.append(row)

    summary["total"] = len(rows)

    # Sắp xếp theo trạng thái và số ngày còn lại
    status_order = {
        "overdue": 0,
        "near_3_0": 1,
        "near_7_4": 2,
        "not_due": 3,
        "temp_leave": 4,
        "vang_lai": 5,
    }

    rows.sort(key=lambda r: (
        status_order.get(r.get("fee_status"), 9),

        r["fee_days_left"]
        if isinstance(r.get("fee_days_left"), int)
        else float("inf"),

        str(r.get("classroom") or ""),
        str(r.get("timeclass") or ""),
        str(r.get("name") or "")
    ))

    return render_template(
        "unpaid.html",
        rows=rows,
        year=str(year_int),
        month=str(month_int),
        current_year=now.year,
        summary=summary,
        compare_date=compare_date.strftime("%d/%m/%Y"),
        prev_month=prev_month,
        prev_year=prev_year
    )

@app.post("/unpaid/temp-leave")
def unpaid_temp_leave():
    license_code = request.form.get("license", "").strip()
    month = request.form.get("month", "").strip()
    year = request.form.get("year", "").strip()

    if not license_code or not month or not year:
        flash("Thiếu thông tin để set tạm nghỉ.", "danger")
        return redirect(url_for("unpaid"))

    try:
        supabase.table(STUDENT_TABLE) \
            .update({
                "temp_leave_month": int(month),
                "temp_leave_year": int(year),
                "temp_leave_note": "Tạm nghỉ 1 tháng",
            }) \
            .eq("license", license_code) \
            .execute()

        flash(f"Đã set tạm nghỉ 1 tháng cho {license_code}.", "success")

    except Exception as e:
        print("[SET TEMP LEAVE ERROR]", e)
        flash(f"Lỗi set tạm nghỉ: {e}", "danger")

    return back_to_current_page("unpaid")


@app.post("/unpaid/temp-leave-cancel")
def unpaid_temp_leave_cancel():
    license_code = request.form.get("license", "").strip()
    month = request.form.get("month", "").strip()
    year = request.form.get("year", "").strip()

    if not license_code:
        flash("Thiếu mã học viên để hủy tạm nghỉ.", "danger")
        return back_to_current_page("unpaid")

    try:
        supabase.table(STUDENT_TABLE) \
            .update({
                "temp_leave_month": None,
                "temp_leave_year": None,
                "temp_leave_note": None,
            }) \
            .eq("license", license_code) \
            .execute()

        flash(f"Đã hủy tạm nghỉ cho {license_code}.", "success")

    except Exception as e:
        print("[CANCEL TEMP LEAVE ERROR]", e)
        flash(f"Lỗi hủy tạm nghỉ: {e}", "danger")

    return back_to_current_page("unpaid")

@app.get("/exam-tracking")
def exam_tracking():
    now = datetime.now()

    year = request.args.get("year", str(now.year)).strip()
    quarter = request.args.get("quarter", f"Q{(now.month - 1)//3 + 1}").strip().upper()

    dan_quarters = ["L1", "L2", "MN", "MT", "MB", "QG"]

    if quarter in dan_quarters:
        ma_quy = f"{quarter}-{year}"
        ky_thi = f"{quarter}-{year}"
        tracking_title = "Theo dõi thi cấp đẳng"
    else:
        ma_quy = f"{quarter}{year}"
        ky_thi = f"{year}-{quarter}"
        tracking_title = "Theo dõi thi cấp đẳng"

    current_ky_value = parse_ky_thi_web(ky_thi)

    rows = safe_rows(HOCPHI_TABLE)
    rows = [
        r for r in rows
        if str(r.get("ma_quy") or "").strip().upper() == ma_quy.upper()
    ]

    rows.sort(key=lambda x: str(x.get("thoi_gian") or ""), reverse=True)

    # =========================
    # LẤY DANH SÁCH MÃ HV
    # =========================
    ids = []

    for r in rows:
        ma_hv = str(r.get("ma_hv") or "").strip()
        if ma_hv and ma_hv not in ids:
            ids.append(ma_hv)

    students_map = {}
    results_map = {}

    if ids:
        students = supabase.table(STUDENT_TABLE) \
            .select("license,name,birthdate,gender,belt") \
            .in_("license", ids) \
            .execute().data or []

        students_map = {
            str(s.get("license") or "").strip(): s
            for s in students
        }

        all_results = supabase.table(KETQUA_TABLE) \
            .select("*") \
            .in_("ma_hv", ids) \
            .execute().data or []

        for result in all_results:
            ma_hv = str(result.get("ma_hv") or "").strip()
            if ma_hv:
                results_map.setdefault(ma_hv, []).append(result)

    # =========================
    # TÍNH RIÊNG TIỀN THI CẤP / ĐẲNG
    # KHÔNG CỘNG HỌC PHÍ TRONG tong_tien
    # =========================
    total_count = len(rows)

    # Lấy mức phí đang cấu hình trong Setup
    settings = load_app_settings()
    fees_settings = settings.get("fees", {}) or {}

    exam_fee = money_to_int_web(
        fees_settings.get("exam_fee", 300000)
    )

    dan_fees = fees_settings.get("dan_fees", {}) or {}


    def get_exam_fee_tracking(row):
        # Thi cấp
        if quarter not in dan_quarters:
            return exam_fee

        # Thi đẳng: lấy đẳng dự thi từ hóa đơn
        exam_belt = get_paid_dan_level_web(row)

        if not exam_belt or exam_belt not in dan_fees:
            flash(
                f"Không xác định được lệ phí thi đẳng "
                f"{row.get('ma_hv', '')}",
                "warning"
            )
            return 0

        return money_to_int_web(
            dan_fees[exam_belt]
        )


    # Tổng tiền thi thực tế
    total_exam_fee = sum(
        get_exam_fee_tracking(r)
        for r in rows
    )


    # =========================
    # PHÂN LOẠI TIỀN MẶT / CHUYỂN KHOẢN
    # =========================
    cash_rows = [
        r for r in rows
        if str(r.get("chuyen_khoan") or "").strip().upper() == "TM"
    ]

    bank_rows = [
        r for r in rows
        if str(r.get("chuyen_khoan") or "").strip().upper() == "CK"
    ]

    cash_count = len(cash_rows)
    bank_count = len(bank_rows)


    # Chỉ cộng PHÍ THI, không cộng học phí
    cash_total = sum(
        get_exam_fee_tracking(r)
        for r in cash_rows
    )

    bank_total = sum(
        get_exam_fee_tracking(r)
        for r in bank_rows
    )

    # =========================
    # THỐNG KÊ CẤP DỰ THI
    # =========================
    belt_order = [
        "Cấp 9", "Cấp 8", "Cấp 7", "Cấp 6", "Cấp 5",
        "Cấp 4", "Cấp 3", "Cấp 2", "Cấp 1",
        "1 Đẳng", "2 Đẳng", "3 Đẳng", "4 Đẳng", "5 Đẳng",
        "6 Đẳng", "7 Đẳng", "8 Đẳng", "9 Đẳng", "10 Đẳng"
    ]

    belt_stats_map = {}

    for r in rows:
        ma_hv = str(r.get("ma_hv") or "").strip()
        student = students_map.get(ma_hv, {})

        current_belt = normalize_belt_name_web(student.get("belt"))
        exam_belt = get_next_belt_web(current_belt)

        if current_belt == "Cấp 1":
            exam_belt = "1 Đẳng"

        r["ho_ten"] = student.get("name") or r.get("ho_ten") or ""
        r["ngay_sinh"] = student.get("birthdate") or r.get("ngay_sinh") or ""
        r["gioi_tinh"] = student.get("gender") or r.get("gioi_tinh") or ""
        r["cap_hien_tai"] = current_belt
        r["cap_du_thi"] = exam_belt

        if exam_belt:
            belt_stats_map[exam_belt] = belt_stats_map.get(exam_belt, 0) + 1

    belt_stats = []

    for belt_name in belt_order:
        count = belt_stats_map.get(belt_name, 0)

        if count > 0:
            belt_stats.append({
                "name": belt_name,
                "count": count,
                "class": belt_css_class_web(belt_name)
            })

    return render_template(
        "exam_tracking.html",
        rows=rows,
        year=year,
        quarter=quarter,
        current_year=now.year,
        total_count=total_count,
        total_exam_fee=total_exam_fee,
        cash_count=cash_count,
        bank_count=bank_count,
        cash_total=cash_total,
        bank_total=bank_total,
        belt_stats=belt_stats,
        tracking_title=tracking_title
    )

@app.get("/exam-tracking/export")
def exam_tracking_export():
    now = datetime.now()

    year = request.args.get("year", str(now.year)).strip()
    quarter = request.args.get("quarter", f"Q{(now.month - 1)//3 + 1}").strip().upper()

    ma_quy = build_exam_ma_quy_web(year, quarter)

    rows = safe_rows(HOCPHI_TABLE)
    rows = [
        r for r in rows
        if str(r.get("ma_quy") or "").strip().upper() == ma_quy.upper()
    ]

    rows.sort(key=lambda x: str(x.get("thoi_gian") or ""), reverse=True)

    ids = []

    for r in rows:
        ma_hv = str(r.get("ma_hv") or "").strip()
        if ma_hv and ma_hv not in ids:
            ids.append(ma_hv)

    students_map = {}

    if ids:
        students = supabase.table(STUDENT_TABLE) \
            .select("license,name,birthdate,gender,belt") \
            .in_("license", ids) \
            .execute().data or []

        students_map = {
            str(s.get("license") or "").strip(): s
            for s in students
        }

    export_rows = []

    for r in rows:
        ma_hv = str(r.get("ma_hv") or "").strip()
        student = students_map.get(ma_hv, {})

        current_belt = normalize_belt_name_web(student.get("belt"))
        exam_belt = get_next_belt_web(current_belt)

        if current_belt == "Cấp 1":
            exam_belt = "1 Đẳng"

        export_rows.append({
            "ma_quy": r.get("ma_quy", ""),
            "ma_hv": ma_hv,
            "ho_ten": student.get("name") or r.get("ho_ten") or "",
            "ngay_sinh": student.get("birthdate") or r.get("ngay_sinh") or "",
            "gioi_tinh": student.get("gender") or r.get("gioi_tinh") or "",
            "cap_hien_tai": current_belt,
            "cap_du_thi": exam_belt,
            "ghi_chu": r.get("ghi_chu", ""),
        })

    wb = Workbook()
    ws = wb.active
    ws.title = "Theo doi thi cap dang"

    headers = [
        "Mã quý",
        "Mã HV",
        "Họ tên",
        "Ngày sinh",
        "Giới tính",
        "Cấp hiện tại",
        "Cấp dự thi",
        "Ghi chú",
    ]

    # =========================
    # STYLE
    # =========================
    title_font = Font(bold=True, size=16, color="FFFFFF")
    title_fill = PatternFill("solid", fgColor="0F2A4A")

    sub_font = Font(bold=True, size=11, color="1E293B")

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1D4ED8")

    thin_side = Side(style="thin", color="D9E2EF")
    table_border = Border(
        left=thin_side,
        right=thin_side,
        top=thin_side,
        bottom=thin_side
    )

    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")
    wrap_center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # =========================
    # TITLE
    # =========================
    ws.merge_cells("A1:H1")
    ws["A1"] = "DANH SÁCH THI CẤP ĐẲNG"
    ws["A1"].font = title_font
    ws["A1"].fill = title_fill
    ws["A1"].alignment = center

    ws.merge_cells("A2:H2")
    ws["A2"] = f"Bộ lọc: Năm {year} - Quý {quarter} | Tổng số: {len(export_rows)} võ sinh"
    ws["A2"].font = sub_font
    ws["A2"].alignment = center

    ws.merge_cells("A3:H3")
    ws["A3"] = f"Xuất lúc: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}"
    ws["A3"].font = Font(italic=True, color="475569")
    ws["A3"].alignment = center

    # =========================
    # HEADER
    # =========================
    header_row = 5

    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = table_border

    # =========================
    # DATA
    # =========================
    data_start_row = header_row + 1

    for row_idx, item in enumerate(export_rows, start=data_start_row):
        values = [
            item["ma_quy"],
            item["ma_hv"],
            item["ho_ten"],
            item["ngay_sinh"],
            item["gioi_tinh"],
            item["cap_hien_tai"],
            item["cap_du_thi"],
            item["ghi_chu"],
        ]

        for col_idx, value in enumerate(values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = table_border
            cell.alignment = center if col_idx not in [3, 8] else left

            if col_idx in [6, 7]:
                cell.font = Font(bold=True)

    # =========================
    # AUTO WIDTH THEO ĐỘ DÀI CHỮ
    # =========================
    for col_idx, header in enumerate(headers, start=1):
        col_letter = get_column_letter(col_idx)

        max_len = len(str(header))

        for row in range(1, ws.max_row + 1):
            value = ws.cell(row=row, column=col_idx).value
            if value is not None:
                max_len = max(max_len, len(str(value)))

        width = max_len + 4

        # Giới hạn để không quá nhỏ hoặc quá dài
        if width < 12:
            width = 12
        if width > 36:
            width = 36

        ws.column_dimensions[col_letter].width = width

    # =========================
    # ROW HEIGHT + FREEZE
    # =========================
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 20
    ws.row_dimensions[5].height = 24

    ws.freeze_panes = "A6"
    ws.auto_filter.ref = f"A5:H{ws.max_row}"

    # Canh giữa tiêu đề sau khi merge
    for row in [1, 2, 3]:
        for col in range(1, 9):
            ws.cell(row=row, column=col).alignment = center

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    filename = f"theo_doi_thi_cap_dang_{year}_{quarter}.xlsx"

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

RESULT_PERIOD_OPTIONS = [
    {"value": "Q1", "label": "Q1"},
    {"value": "Q2", "label": "Q2"},
    {"value": "Q3", "label": "Q3"},
    {"value": "Q4", "label": "Q4"},
    {"value": "L1", "label": "L1"},
    {"value": "L2", "label": "L2"},
    {"value": "KVMN", "label": "KVMN"},
    {"value": "KVMT", "label": "KVMT"},
    {"value": "KVMB", "label": "KVMB"},
    {"value": "QG", "label": "QG"},
]

RESULT_CAP_OPTIONS = [
    "Cấp 9", "Cấp 8", "Cấp 7", "Cấp 6", "Cấp 5",
    "Cấp 4", "Cấp 3", "Cấp 2", "Cấp 1"
]

RESULT_DAN_OPTIONS = [
    "1 Đẳng", "2 Đẳng", "3 Đẳng", "4 Đẳng", "5 Đẳng",
    "6 Đẳng", "7 Đẳng", "8 Đẳng", "9 Đẳng", "10 Đẳng"
]

RESULT_CAP_THI_OPTIONS = RESULT_CAP_OPTIONS + RESULT_DAN_OPTIONS

def normalize_result_period_code_web(value):
    """
    Chuẩn hóa mã Quý / Lần cho trang kết quả.
    Hệ thống cũ đang lưu thi đẳng: MN, MT, MB.
    Giao diện Ken muốn hiện: KVMN, KVMT, KVMB.
    """
    s = str(value or "").strip().upper()
    s = s.replace(" ", "")

    period_map = {
        "MN": "KVMN",
        "MT": "KVMT",
        "MB": "KVMB",
        "KVMN": "KVMN",
        "KVMT": "KVMT",
        "KVMB": "KVMB",
    }

    return period_map.get(s, s)


def parse_result_ky_thi_web(ky_thi):
    """
    Nhận:
    - 2026-Q1, 2026-Q2...
    - Q1-2026, Q12026
    - L1-2026, L2-2026
    - MN-2026, MT-2026, MB-2026, QG-2026
    - KVMN-2026, KVMT-2026, KVMB-2026
    Trả về: year, period
    """
    s = str(ky_thi or "").strip().upper()

    if not s:
        return "", ""

    s = s.replace("_", "-").replace("/", "-").replace(" ", "")

    # Dạng 2026-Q1
    m = re.match(r"^(20\d{2})-(Q[1-4])$", s)
    if m:
        return m.group(1), normalize_result_period_code_web(m.group(2))

    # Dạng Q1-2026 hoặc Q12026
    m = re.match(r"^(Q[1-4])\D*(20\d{2})$", s)
    if m:
        return m.group(2), normalize_result_period_code_web(m.group(1))

    # Dạng L1-2026, MN-2026, KVMN-2026...
    m = re.match(r"^(L1|L2|MN|MT|MB|KVMN|KVMT|KVMB|QG)\D*(20\d{2})$", s)
    if m:
        return m.group(2), normalize_result_period_code_web(m.group(1))

    # Dạng 2026-L1, 2026-MN...
    m = re.match(r"^(20\d{2})\D*(L1|L2|MN|MT|MB|KVMN|KVMT|KVMB|QG)$", s)
    if m:
        return m.group(1), normalize_result_period_code_web(m.group(2))

    return "", ""


def result_sort_key_web(row):
    """
    Sort kết quả theo thứ tự kỳ thi mới nhất trước.
    """
    ky_thi = str(row.get("ky_thi") or "").strip()
    year, period = parse_result_ky_thi_web(ky_thi)

    period_order = {
        "Q1": 1,
        "Q2": 2,
        "Q3": 3,
        "Q4": 4,
        "L1": 11,
        "L2": 12,
        "KVMN": 13,
        "KVMT": 14,
        "KVMB": 15,
        "QG": 16,
    }

    try:
        year_int = int(year)
    except:
        year_int = 0

    return (
        year_int,
        period_order.get(period, 0),
        str(row.get("so_thi") or "")
    )

@app.get("/results")
def results():
    now = datetime.now()

    year = request.args.get("year", "").strip()
    quarter = request.args.get("quarter", "").strip().upper()
    quarter = normalize_result_period_code_web(quarter)

    name = request.args.get("name", "").strip()
    cap_thi = request.args.get("cap_thi", "").strip()
    ket_qua = request.args.get("ket_qua", "").strip()

    rows = safe_rows(KETQUA_TABLE)

    # Sắp xếp mới nhất lên trên, hỗ trợ cả thi cấp và thi đẳng
    rows.sort(key=result_sort_key_web, reverse=True)

    # Lấy danh sách năm đúng cho cả 2026-Q2 và L1-2026 / MN-2026
    year_options = sorted(
        {
            parse_result_ky_thi_web(r.get("ky_thi"))[0]
            for r in rows
            if parse_result_ky_thi_web(r.get("ky_thi"))[0]
        },
        reverse=True
    )

    # Nếu chưa có dữ liệu năm thì vẫn cho hiện quanh năm hiện tại
    if not year_options:
        year_options = [str(y) for y in range(now.year - 2, now.year + 6)]

    # Nếu chưa chọn năm thì mặc định năm hiện tại
    if not year:
        year = str(now.year)

    if quarter in ["Q1", "Q2", "Q3", "Q4"]:
        cap_thi_options = RESULT_CAP_OPTIONS
    elif quarter in ["L1", "L2", "KVMN", "KVMT", "KVMB", "QG"]:
        cap_thi_options = RESULT_DAN_OPTIONS
    else:
        cap_thi_options = RESULT_CAP_THI_OPTIONS

    period_options = RESULT_PERIOD_OPTIONS

    filtered = []

    for r in rows:
        ky_thi = str(r.get("ky_thi") or "").strip()
        r_year, r_period = parse_result_ky_thi_web(ky_thi)

        if year and r_year != year:
            continue

        if quarter and r_period != quarter:
            continue

        if name:
            text = f"{r.get('ma_hv', '')} {r.get('ho_ten', '')}".lower()
            if name.lower() not in text:
                continue

        if cap_thi:
            row_cap = normalize_belt_name_web(r.get("cap_dai_thi"))
            filter_cap = normalize_belt_name_web(cap_thi)

            if row_cap != filter_cap:
                continue

        if ket_qua and str(r.get("ket_qua") or "") != ket_qua:
            continue

        # Thêm nhãn hiển thị cho kỳ thi nếu cần dùng sau này
        r["period_code"] = r_period
        filtered.append(r)

    delete_errors = session.pop("result_delete_errors", [])

    return render_template(
        "results.html",
        rows=filtered,
        year=year,
        quarter=quarter,
        name=name,
        cap_thi=cap_thi,
        ket_qua=ket_qua,
        current_year=now.year,
        year_options=year_options,
        cap_thi_options=cap_thi_options,
        period_options=period_options,
        delete_errors=delete_errors
    )

@app.post("/results/delete")
def results_delete():
    ky_thi = request.form.get("ky_thi", "").strip()
    ma_hv = request.form.get("ma_hv", "").strip()
    so_thi = request.form.get("so_thi", "").strip()

    back_year = request.args.get("year", "").strip()
    back_quarter = request.args.get("quarter", "").strip()

    if not ky_thi or not ma_hv:
        session["result_delete_errors"] = [
            """
            <b>Thiếu thông tin xóa kết quả</b><br>
            Lý do: Không nhận được kỳ thi hoặc mã hội viên.<br>
            Cách xử lý: Ken tải lại trang rồi click phải xóa lại.
            """
        ]
        return redirect(url_for("results", year=back_year, quarter=back_quarter))

    try:
        all_results = safe_rows(KETQUA_TABLE, "*", ma_hv=ma_hv)

        if not all_results:
            session["result_delete_errors"] = [
                f"""
                <b>{ma_hv}</b><br>
                Lý do: Không tìm thấy lịch sử thi cấp của học viên này.<br>
                Cách xử lý: Ken kiểm tra lại bảng kết quả thi cấp.
                """
            ]
            return redirect(url_for("results", year=back_year, quarter=back_quarter))

        target_result = None

        for r in all_results:
            same_ky = str(r.get("ky_thi") or "").strip() == ky_thi
            same_so_thi = True

            if so_thi:
                same_so_thi = str(r.get("so_thi") or "").strip() == so_thi

            if same_ky and same_so_thi:
                target_result = r
                break

        if not target_result:
            session["result_delete_errors"] = [
                f"""
                <b>{ma_hv}</b><br>
                Lý do: Không tìm thấy dòng kết quả cần xóa trong kỳ <b>{ky_thi}</b>.<br>
                Cách xử lý: Ken tải lại trang hoặc kiểm tra lại bảng Supabase.
                """
            ]
            return redirect(url_for("results", year=back_year, quarter=back_quarter))

        target_ky_value = parse_ky_thi_web(target_result.get("ky_thi"))

        newer_results = [
            r for r in all_results
            if parse_ky_thi_web(r.get("ky_thi")) > target_ky_value
        ]

        if newer_results:
            newer_results = sorted(
                newer_results,
                key=lambda r: parse_ky_thi_web(r.get("ky_thi")),
                reverse=True
            )

            newest = newer_results[0]

            session["result_delete_errors"] = [
                f"""
                <b>{ma_hv} - {target_result.get('ho_ten', '')}</b><br>
                Lý do: Không thể xóa kết quả kỳ <b>{target_result.get('ky_thi')}</b>
                vì học viên này đã có kết quả mới hơn.<br><br>

                Kết quả mới nhất hiện tại:<br>
                Kỳ thi: <b>{newest.get('ky_thi')}</b><br>
                Cấp thi: <b>{newest.get('cap_dai_thi')}</b><br>
                Số thi: <b>{newest.get('so_thi')}</b><br>
                Kết quả: <b>{newest.get('ket_qua')}</b><br><br>

                Cách xử lý: Ken phải xóa từ kết quả mới nhất về cũ nhất.
                Ví dụ đã thi Cấp 7 → Cấp 6 → Cấp 5 thì phải xóa <b>Cấp 5</b> trước.
                """
            ]

            return redirect(url_for("results", year=back_year, quarter=back_quarter))

        q = supabase.table(KETQUA_TABLE) \
            .delete() \
            .eq("ky_thi", ky_thi) \
            .eq("ma_hv", ma_hv)

        if so_thi:
            q = q.eq("so_thi", so_thi)

        q.execute()

        deleted_exam_belt = str(target_result.get("cap_dai_thi") or "").strip()
        new_belt = recalc_student_belt_after_delete_web(ma_hv, deleted_exam_belt)

        if new_belt:
            supabase.table(STUDENT_TABLE) \
                .update({"belt": new_belt}) \
                .eq("license", ma_hv) \
                .execute()

        flash(
            f"Đã xóa kết quả {ma_hv} - {ky_thi}. "
            f"Đã cập nhật cấp hiện tại về {new_belt}."
        )

    except Exception as e:
        print("[DELETE RESULT ERROR]", e)

        session["result_delete_errors"] = [
            f"""
            <b>Lỗi xóa kết quả</b><br>
            Lý do hệ thống: {e}<br>
            Cách xử lý: Ken kiểm tra lại kết nối Supabase hoặc dữ liệu trong bảng ketqua.
            """
        ]

    return redirect(url_for("results", year=back_year, quarter=back_quarter))

def parse_web_date(raw):
    """
    Nhận yyyy-mm-dd từ input type=date.
    Trả về datetime hoặc None.
    """
    raw = str(raw or "").strip()

    try:
        return datetime.strptime(raw, "%Y-%m-%d")
    except:
        return None


def format_activity_date_range(start_raw, end_raw):
    start = parse_web_date(start_raw)
    end = parse_web_date(end_raw)

    if not start and not end:
        return ""

    if start and not end:
        return start.strftime("%d/%m/%Y")

    if end and not start:
        return end.strftime("%d/%m/%Y")

    # Nếu cùng ngày
    if start.date() == end.date():
        return start.strftime("%d/%m/%Y")

    # Cùng tháng, cùng năm: 14 - 16/07/2026
    if start.month == end.month and start.year == end.year:
        return f"{start.strftime('%d')} - {end.strftime('%d/%m/%Y')}"

    # Khác tháng hoặc khác năm: 28/06 - 04/07/2026
    if start.year == end.year:
        return f"{start.strftime('%d/%m')} - {end.strftime('%d/%m/%Y')}"

    # Khác năm: 28/12/2025 - 04/01/2026
    return f"{start.strftime('%d/%m/%Y')} - {end.strftime('%d/%m/%Y')}"

def normalize_activity_text_web(text):
    text = str(text or "").strip().lower()
    text = remove_accents(text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def parse_activity_start_date_web(raw):
    """
    Lấy ngày bắt đầu từ chuỗi thời gian hoạt động.

    Nhận các dạng:
    - 06 - 12/07/2026
    - 12-15/07/2026
    - 13 - 15/07/2026
    - 19 - 25/06/2026
    - 14/06 - 17/07/2026
    - 27/06/2026
    """
    raw = str(raw or "").strip()

    if not raw:
        return date(9999, 12, 31)

    s = raw.replace("–", "-").replace("—", "-")
    s = re.sub(r"\s+", " ", s).strip()

    # Dạng: 06 - 12/07/2026 hoặc 12-15/07/2026
    m = re.search(r"(\d{1,2})\s*-\s*(\d{1,2})/(\d{1,2})/(\d{4})", s)
    if m:
        start_day = int(m.group(1))
        month = int(m.group(3))
        year = int(m.group(4))

        try:
            return date(year, month, start_day)
        except:
            return date(9999, 12, 31)

    # Dạng: 14/06 - 17/07/2026
    m = re.search(r"(\d{1,2})/(\d{1,2})\s*-\s*(\d{1,2})/(\d{1,2})/(\d{4})", s)
    if m:
        start_day = int(m.group(1))
        start_month = int(m.group(2))
        year = int(m.group(5))

        try:
            return date(year, start_month, start_day)
        except:
            return date(9999, 12, 31)

    # Dạng: 27/06/2026
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", s)
    if m:
        day = int(m.group(1))
        month = int(m.group(2))
        year = int(m.group(3))

        try:
            return date(year, month, day)
        except:
            return date(9999, 12, 31)

    return date(9999, 12, 31)


def activity_medal_rank_web(result_text):
    """
    Thứ tự trong cùng giải:
    HCV -> HCB -> HCĐ -> khác
    """
    text = normalize_activity_text_web(result_text)

    if (
        "huy chuong vang" in text
        or "hcv" in text
        or "hang nhat" in text
        or "giai nhat" in text
    ):
        return 0

    if (
        "huy chuong bac" in text
        or "hcb" in text
        or "hang nhi" in text
        or "giai nhi" in text
        or "a quan" in text
    ):
        return 1

    if (
        "huy chuong dong" in text
        or "hcd" in text
        or "hcđ" in str(result_text or "").lower()
        or "hang ba" in text
        or "giai ba" in text
    ):
        return 2

    return 9


def activity_group_key_web(activity_name):
    """
    Gom theo tên giải, bỏ bớt khoảng trắng và dấu để sort ổn định.
    """
    return normalize_activity_text_web(activity_name)


@app.get("/activities")
def activities():
    rows = safe_rows(HOATDONG_TABLE)

    # Chuẩn bị dữ liệu phụ cho template tô màu từng giải
    for r in rows:
        start_date = parse_activity_start_date_web(r.get("thoi_gian"))
        medal_rank = activity_medal_rank_web(r.get("ket_qua"))
        group_key = activity_group_key_web(r.get("hoat_dong"))

        r["_activity_start_date"] = start_date
        r["_activity_group_key"] = group_key
        r["_activity_medal_rank"] = medal_rank

    # Sort:
    # 1. Ngày bắt đầu sớm trước
    # 2. Tên giải
    # 3. HCV -> HCB -> HCĐ
    # 4. Họ tên
    rows.sort(key=lambda r: (
        r.get("_activity_start_date") or date(9999, 12, 31),
        r.get("_activity_group_key") or "",
        r.get("_activity_medal_rank", 9),
        normalize_activity_text_web(r.get("ho_ten"))
    ))

    # Tô màu luân phiên theo từng giải
    last_group = None
    group_index = -1

    for r in rows:
        current_group = r.get("_activity_group_key") or ""

        if current_group != last_group:
            group_index += 1
            last_group = current_group

        r["_activity_group_class"] = f"activity-group-{group_index % 6}"

        medal_rank = r.get("_activity_medal_rank", 9)

        if medal_rank == 0:
            r["_activity_medal_class"] = "activity-medal-gold"
        elif medal_rank == 1:
            r["_activity_medal_class"] = "activity-medal-silver"
        elif medal_rank == 2:
            r["_activity_medal_class"] = "activity-medal-bronze"
        else:
            r["_activity_medal_class"] = ""

    students = safe_rows(STUDENT_TABLE)
    students.sort(key=lambda s: str(s.get("name") or ""))

    events = get_activity_events_web()

    return render_template(
        "activities.html",
        rows=rows,
        students=students,
        events=events
    )

@app.post("/activities/add")
def activities_add():
    f = request.form

    ma_hv = f.get("ma_hv", "").strip()

    student_rows = safe_rows(STUDENT_TABLE, "*", license=ma_hv)
    student = student_rows[0] if student_rows else {}

    if not student:
        flash("Không tìm thấy hội viên.")
        return redirect(url_for("activities"))

    start_date = f.get("start_date", "").strip()
    end_date = f.get("end_date", "").strip()

    thoi_gian_text = format_activity_date_range(start_date, end_date)

    payload = {
        "ma_hv": ma_hv,
        "ho_ten": student.get("name", ""),
        "hoat_dong": f.get("hoat_dong", "").strip(),
        "thoi_gian": thoi_gian_text,
        "dia_diem": f.get("dia_diem", "").strip(),
        "noi_dung": f.get("noi_dung", "").strip(),
        "ket_qua": f.get("ket_qua", "").strip(),
    }

    try:
        supabase.table(HOATDONG_TABLE).insert(payload).execute()
        flash(f"Đã thêm hoạt động cho {student.get('name', '')}")
    except Exception as e:
        print("[ADD ACTIVITY ERROR]", e)
        flash(f"Lỗi thêm hoạt động: {e}")

    return back_to_current_page("activities")


@app.post("/activities/update/<activity_id>")
def activities_update(activity_id):
    f = request.form

    ma_hv = f.get("ma_hv", "").strip()

    student_rows = safe_rows(STUDENT_TABLE, "*", license=ma_hv)
    student = student_rows[0] if student_rows else {}

    if not student:
        flash("Không tìm thấy hội viên để cập nhật hoạt động.", "danger")
        return back_to_current_page("activities")

    payload = {
        "ma_hv": ma_hv,
        "ho_ten": student.get("name", ""),
        "hoat_dong": f.get("hoat_dong", "").strip(),
        "thoi_gian": f.get("thoi_gian", "").strip(),
        "dia_diem": f.get("dia_diem", "").strip(),
        "noi_dung": f.get("noi_dung", "").strip(),
        "ket_qua": f.get("ket_qua", "").strip(),
    }

    try:
        supabase.table(HOATDONG_TABLE) \
            .update(payload) \
            .eq("id", activity_id) \
            .execute()

        flash(f"Đã cập nhật hoạt động cho {student.get('name', '')}", "success")

    except Exception as e:
        print("[UPDATE ACTIVITY ERROR]", e)
        flash(f"Lỗi cập nhật hoạt động: {e}", "danger")

    return back_to_current_page("activities")


@app.post("/activities/delete/<activity_id>")
def activities_delete(activity_id):
    try:
        supabase.table(HOATDONG_TABLE) \
            .delete() \
            .eq("id", activity_id) \
            .execute()

        flash("Đã xóa hoạt động.", "success")

    except Exception as e:
        print("[DELETE ACTIVITY ERROR]", e)
        flash(f"Lỗi xóa hoạt động: {e}", "danger")

    return back_to_current_page("activities")


def format_activity_event_time_web(start_date, end_date):
    """
    Nhận YYYY-MM-DD, trả về:
    - 06 - 12/07/2026 nếu cùng tháng/năm
    - 14/06 - 17/07/2026 nếu khác tháng
    - 27/06/2026 nếu cùng ngày
    """
    start_date = str(start_date or "").strip()
    end_date = str(end_date or "").strip()

    def parse_iso_date(v):
        try:
            return datetime.strptime(v, "%Y-%m-%d").date()
        except:
            return None

    s = parse_iso_date(start_date)
    e = parse_iso_date(end_date)

    if not s and not e:
        return ""

    if s and not e:
        return s.strftime("%d/%m/%Y")

    if e and not s:
        return e.strftime("%d/%m/%Y")

    if s == e:
        return s.strftime("%d/%m/%Y")

    if s.year == e.year and s.month == e.month:
        return f"{s.day:02d} - {e.day:02d}/{e.month:02d}/{e.year}"

    return f"{s.day:02d}/{s.month:02d} - {e.day:02d}/{e.month:02d}/{e.year}"


def get_activity_events_web():
    try:
        events = supabase.table(ACTIVITY_EVENTS_TABLE) \
            .select("*") \
            .order("start_date") \
            .execute().data or []

        return events

    except Exception as e:
        print("[GET ACTIVITY EVENTS ERROR]", e)
        return []


@app.post("/activity-events/add")
def activity_events_add():
    data = request.get_json(silent=True) or {}

    event_name = str(data.get("event_name") or "").strip()
    start_date = str(data.get("start_date") or "").strip()
    end_date = str(data.get("end_date") or "").strip()
    location = str(data.get("location") or "").strip()

    if not event_name:
        return jsonify({
            "ok": False,
            "message": "Ken chưa nhập tên sự kiện."
        }), 400

    if not start_date:
        return jsonify({
            "ok": False,
            "message": "Ken chưa chọn ngày bắt đầu."
        }), 400

    if not end_date:
        end_date = start_date

    payload = {
        "event_name": event_name,
        "start_date": start_date,
        "end_date": end_date,
        "location": location,
    }

    try:
        result = supabase.table(ACTIVITY_EVENTS_TABLE) \
            .insert(payload) \
            .execute().data or []

        event = result[0] if result else payload

        return jsonify({
            "ok": True,
            "message": "Đã lưu sự kiện.",
            "event": event
        })

    except Exception as e:
        print("[ADD ACTIVITY EVENT ERROR]", e)

        return jsonify({
            "ok": False,
            "message": f"Lỗi lưu sự kiện: {e}"
        }), 500


@app.get("/activity-events/list")
def activity_events_list():
    try:
        events = supabase.table(ACTIVITY_EVENTS_TABLE) \
            .select("*") \
            .order("start_date") \
            .execute().data or []

        return jsonify({
            "ok": True,
            "events": events
        })

    except Exception as e:
        print("[LIST ACTIVITY EVENTS ERROR]", e)

        return jsonify({
            "ok": False,
            "message": str(e),
            "events": []
        }), 500


@app.post("/activities/bulk-add")
def activities_bulk_add():
    data = request.get_json(silent=True) or {}

    event_name = str(data.get("event_name") or "").strip()
    start_date = str(data.get("start_date") or "").strip()
    end_date = str(data.get("end_date") or "").strip()
    location = str(data.get("location") or "").strip()
    items = data.get("items") or []

    if not event_name:
        return jsonify({
            "ok": False,
            "message": "Thiếu tên sự kiện."
        }), 400

    if not start_date:
        return jsonify({
            "ok": False,
            "message": "Thiếu ngày bắt đầu."
        }), 400

    if not end_date:
        end_date = start_date

    if not isinstance(items, list) or not items:
        return jsonify({
            "ok": False,
            "message": "Ken chưa thêm nội dung và hội viên."
        }), 400

    all_licenses = []

    for item in items:
        students = item.get("students") or []

        for license_code in students:
            license_code = str(license_code or "").strip()

            if license_code and license_code not in all_licenses:
                all_licenses.append(license_code)

    if not all_licenses:
        return jsonify({
            "ok": False,
            "message": "Ken chưa chọn hội viên nào."
        }), 400

    try:
        student_rows = supabase.table(STUDENT_TABLE) \
            .select("license,name") \
            .in_("license", all_licenses) \
            .execute().data or []

        student_map = {
            str(s.get("license") or "").strip(): s
            for s in student_rows
        }

        thoi_gian = format_activity_event_time_web(start_date, end_date)

        payloads = []

        for item in items:
            noi_dung = str(item.get("noi_dung") or "").strip()
            ket_qua = str(item.get("ket_qua") or "").strip()
            students = item.get("students") or []

            if not noi_dung:
                continue

            if not ket_qua:
                continue

            for license_code in students:
                license_code = str(license_code or "").strip()
                student = student_map.get(license_code)

                if not student:
                    continue

                payloads.append({
                    "ma_hv": license_code,
                    "ho_ten": student.get("name") or "",
                    "hoat_dong": event_name,
                    "thoi_gian": thoi_gian,
                    "dia_diem": location,
                    "noi_dung": noi_dung,
                    "ket_qua": ket_qua,
                })

        if not payloads:
            return jsonify({
                "ok": False,
                "message": "Không có dữ liệu hợp lệ để lưu."
            }), 400

        supabase.table(HOATDONG_TABLE).insert(payloads).execute()

        return jsonify({
            "ok": True,
            "message": f"Đã lưu {len(payloads)} hoạt động.",
            "count": len(payloads)
        })

    except Exception as e:
        print("[BULK ADD ACTIVITIES ERROR]", e)

        return jsonify({
            "ok": False,
            "message": f"Lỗi lưu hoạt động: {e}"
        }), 500
        
def clean_option_list(values):
    cleaned = []
    seen = set()

    for value in values or []:
        value = str(value or "").strip()

        if not value:
            continue

        key = value.lower()

        if key in seen:
            continue

        seen.add(key)
        cleaned.append(value)

    return cleaned


def get_class_options_settings(settings=None):
    settings = settings or load_app_settings()
    defaults = DEFAULT_APP_SETTINGS["class_options"]

    class_options = settings.setdefault("class_options", {})

    for key, default_values in defaults.items():
        current_values = class_options.get(key)

        if not isinstance(current_values, list):
            current_values = default_values.copy()

        class_options[key] = clean_option_list(current_values)

        if not class_options[key]:
            class_options[key] = default_values.copy()

    return class_options


OPTION_META = {
    "classrooms": "Lớp",
    "timeclasses": "Ca",
    "clubs": "CLB",
}

def get_list_count(form, name):
    try:
        return int(form.get(name, "0") or 0)
    except:
        return 0


def read_club_info_from_form(form, files, old_club_info):
    old_club_info = old_club_info or {}

    head_old = old_club_info.get("head_coach", {}) or {}

    head_photo_url = str(form.get("head_photo_url") or head_old.get("photo_url") or "").strip()
    head_photo_file = files.get("head_photo_file")

    if head_photo_file and head_photo_file.filename:
        head_photo_url = upload_club_asset_to_supabase(head_photo_file, "club-info/coaches")

    head_coach = {
        "name": str(form.get("head_name") or "").strip(),
        "role": str(form.get("head_role") or "HLV Trưởng").strip(),
        "phone": str(form.get("head_phone") or "").strip(),
        "qualification": str(form.get("head_qualification") or "").strip(),
        "photo_url": head_photo_url,
        "description": str(form.get("head_description") or "").strip(),
    }

    registrar_old = old_club_info.get("registrar", {}) or {}

    registrar_photo_url = str(
        form.get("registrar_photo_url") or registrar_old.get("photo_url") or ""
    ).strip()

    registrar_photo_file = files.get("registrar_photo_file")

    if registrar_photo_file and registrar_photo_file.filename:
        registrar_photo_url = upload_club_asset_to_supabase(
            registrar_photo_file,
            "club-info/registrar"
        )

    registrar = {
        "name": str(form.get("registrar_name") or "").strip(),
        "role": str(form.get("registrar_role") or "Người ghi danh").strip(),
        "phone": str(form.get("registrar_phone") or "").strip(),
        "photo_url": registrar_photo_url,
        "description": str(form.get("registrar_description") or "").strip(),
    }

    coaches = []
    coach_count = get_list_count(form, "coach_count")

    group_map = {
        "246": {
            "group_title": "HLV lớp 2-4-6",
            "group_subtitle": "Lớp buổi chiều",
        },
        "357": {
            "group_title": "HLV lớp 3-5-7",
            "group_subtitle": "Lớp chính trong tuần",
        },
        "weekend": {
            "group_title": "HLV lớp sáng & cuối tuần",
            "group_subtitle": "Thứ 7, Chủ nhật và lớp sáng",
        },
    }

    for i in range(coach_count):
        if str(form.get(f"coach_delete_{i}") or "") == "1":
            continue

        name = str(form.get(f"coach_name_{i}") or "").strip()
        role = str(form.get(f"coach_role_{i}") or "").strip()
        group = str(form.get(f"coach_group_{i}") or "246").strip()
        phone = str(form.get(f"coach_phone_{i}") or "").strip()
        qualification = str(form.get(f"coach_qualification_{i}") or "").strip()

        if not name and not role and not phone and not qualification:
            continue

        photo_url = str(form.get(f"coach_photo_url_{i}") or "").strip()
        photo_file = files.get(f"coach_photo_file_{i}")

        if photo_file and photo_file.filename:
            photo_url = upload_club_asset_to_supabase(photo_file, "club-info/coaches")

        group_info = group_map.get(group, group_map["246"])

        coaches.append({
            "group": group,
            "group_title": group_info["group_title"],
            "group_subtitle": group_info["group_subtitle"],
            "name": name,
            "role": role,
            "phone": phone,
            "qualification": qualification,
            "photo_url": photo_url,
        })

    regular_schedules = []
    regular_count = get_list_count(form, "regular_schedule_count")

    for i in range(regular_count):
        if str(form.get(f"regular_schedule_delete_{i}") or "") == "1":
            continue

        title = str(form.get(f"regular_schedule_title_{i}") or "").strip()
        time_text = str(form.get(f"regular_schedule_time_{i}") or "").strip()

        if title or time_text:
            regular_schedules.append({
                "title": title,
                "time": time_text,
            })

    summer_schedules = []
    summer_count = get_list_count(form, "summer_schedule_count")

    for i in range(summer_count):
        if str(form.get(f"summer_schedule_delete_{i}") or "") == "1":
            continue

        title = str(form.get(f"summer_schedule_title_{i}") or "").strip()
        time_text = str(form.get(f"summer_schedule_time_{i}") or "").strip()

        if title or time_text:
            summer_schedules.append({
                "title": title,
                "time": time_text,
            })

    exam_notes = []
    note_count = get_list_count(form, "exam_note_count")

    for i in range(note_count):
        if str(form.get(f"exam_note_delete_{i}") or "") == "1":
            continue

        note = str(form.get(f"exam_note_{i}") or "").strip()

        if note:
            exam_notes.append(note)

    return {
        "intro_title": str(form.get("intro_title") or "").strip(),
        "intro_subtitle": str(form.get("intro_subtitle") or "").strip(),
        "intro_content": str(form.get("intro_content") or "").strip(),

        "head_coach": head_coach,
        "registrar": registrar,
        "coaches": coaches,

        "regular_schedules": regular_schedules,
        "summer_schedules": summer_schedules,

        "fees_info": {
            "monthly_fee": str(form.get("monthly_fee") or "").strip(),
            "three_month_discount": str(form.get("three_month_discount") or "").strip(),
            "six_month_bonus": str(form.get("six_month_bonus") or "").strip(),
            "family_discount": str(form.get("family_discount") or "").strip(),
            "uniform_fee": str(form.get("uniform_fee") or "").strip(),
            "exam_fee": str(form.get("club_exam_fee") or "").strip(),
            "exam_notes": exam_notes,
        }
    }


@app.post("/setup/class-options/add")
def setup_class_options_add():
    option_type = request.form.get("option_type", "").strip()
    value = request.form.get("value", "").strip()

    if option_type not in OPTION_META:
        flash("Nhóm thông tin không hợp lệ.", "danger")
        return redirect(url_for("setup", tab="classes"))

    if not value:
        flash(f"{OPTION_META[option_type]} không được để trống.", "danger")
        return redirect(url_for("setup", tab="classes"))

    settings = load_app_settings()
    class_options = get_class_options_settings(settings)

    current = clean_option_list(class_options.get(option_type, []))

    if value.lower() in [x.lower() for x in current]:
        flash(f"{OPTION_META[option_type]} này đã có trong danh sách.", "danger")
        return redirect(url_for("setup", tab="classes"))

    current.append(value)

    class_options[option_type] = current
    settings["class_options"] = class_options

    save_app_settings(settings)

    flash(f"Đã thêm {OPTION_META[option_type]}: {value}", "success")
    return redirect(url_for("setup", tab="classes"))


@app.post("/setup/class-options/delete")
def setup_class_options_delete():
    option_type = request.form.get("option_type", "").strip()
    value = request.form.get("value", "").strip()

    if option_type not in OPTION_META:
        flash("Nhóm thông tin không hợp lệ.", "danger")
        return redirect(url_for("setup", tab="classes"))

    settings = load_app_settings()
    class_options = get_class_options_settings(settings)

    current = clean_option_list(class_options.get(option_type, []))
    class_options[option_type] = [x for x in current if x != value]

    settings["class_options"] = class_options

    save_app_settings(settings)

    flash(f"Đã xóa {OPTION_META[option_type]}: {value}", "success")
    return redirect(url_for("setup", tab="classes"))

@app.get("/information")
def information():
    return render_template("information.html", settings=load_app_settings())

# =========================================================
# KIỂM TRA DỮ LIỆU LIÊN ĐOÀN VỚI SUPABASE
# - Đọc danh sách Excel do Liên đoàn xuất
# - Đối chiếu bằng Mã HV / VTF ID
# - So sánh: Họ tên, Ngày sinh, Giới tính, Cấp/Đẳng
# - Chỉ kiểm tra, không tự động sửa Supabase
# =========================================================

FEDERATION_COMPARE_ALLOWED_EXTENSIONS = {"xlsx"}

# Chỉ là giới hạn an toàn khi upload.
# File không được lưu lâu dài trên hệ thống.
FEDERATION_COMPARE_MAX_FILE_SIZE = 50 * 1024 * 1024  # 50 MB


def federation_clean_header_web(value):
    """
    Chuẩn hóa tiêu đề cột Excel để nhận diện được
    cả trường hợp viết hoa, viết thường hoặc dư khoảng trắng.
    """
    text = str(value or "").strip()
    text = re.sub(r"\s+", " ", text)
    text = remove_accents(text).lower()

    return text


def federation_normalize_text_web(value):
    """
    Chuẩn hóa chuỗi để so sánh.

    Có giữ dấu tiếng Việt để phát hiện các trường hợp:
    - Ngọc khác Ngoc
    - Nguyễn khác Nguyen

    Chỉ bỏ:
    - Khoảng trắng dư
    - Khác biệt chữ hoa/chữ thường
    """
    text = str(value or "").strip()
    text = unicodedata.normalize("NFC", text)
    text = re.sub(r"\s+", " ", text)

    return text.casefold()


def federation_display_value_web(value):
    """
    Chuyển dữ liệu Excel thành chuỗi hiển thị.
    """
    if value is None:
        return ""

    if isinstance(value, datetime):
        return value.strftime("%d/%m/%Y")

    if isinstance(value, date):
        return value.strftime("%d/%m/%Y")

    return str(value).strip()


def federation_normalize_birthdate_web(value):
    """
    Chuẩn hóa ngày sinh thành YYYY-MM-DD để so sánh.

    Chấp nhận:
    - Ô Excel dạng ngày
    - dd/mm/yyyy
    - dd-mm-yyyy
    - yyyy-mm-dd
    - ddmmyyyy
    """
    if value is None:
        return ""

    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")

    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")

    raw = str(value or "").strip()

    if not raw:
        return ""

    raw = raw.split("T")[0].strip()

    formats = [
        "%d/%m/%Y",
        "%d-%m-%Y",
        "%Y-%m-%d",
        "%Y/%m/%d",
        "%d.%m.%Y",
        "%d/%m/%y",
        "%d-%m-%y",
    ]

    for date_format in formats:
        try:
            return datetime.strptime(
                raw,
                date_format
            ).strftime("%Y-%m-%d")

        except Exception:
            pass

    digits = re.sub(r"\D", "", raw)

    if len(digits) == 8:
        try:
            day = int(digits[0:2])
            month = int(digits[2:4])
            year = int(digits[4:8])

            return date(
                year,
                month,
                day
            ).strftime("%Y-%m-%d")

        except Exception:
            pass

    return ""


def federation_format_birthdate_web(value):
    """
    Đổi ngày đã chuẩn hóa YYYY-MM-DD thành dd/mm/YYYY.
    """
    normalized = federation_normalize_birthdate_web(value)

    if not normalized:
        return federation_display_value_web(value)

    try:
        return datetime.strptime(
            normalized,
            "%Y-%m-%d"
        ).strftime("%d/%m/%Y")

    except Exception:
        return federation_display_value_web(value)


def federation_normalize_gender_web(value):
    """
    Chuẩn hóa giới tính để tránh khác nhau do cách ghi.

    Ví dụ:
    - Nam, NAM, male, M -> nam
    - Nữ, NU, female, F -> nu
    """
    raw = str(value or "").strip()

    if not raw:
        return ""

    normalized = remove_accents(raw).lower()
    normalized = re.sub(r"\s+", "", normalized)

    male_values = {
        "nam",
        "male",
        "m",
        "boy",
        "cong",
    }

    female_values = {
        "nu",
        "female",
        "f",
        "girl",
        "cai",
    }

    if normalized in male_values:
        return "nam"

    if normalized in female_values:
        return "nu"

    return normalized


def federation_format_gender_web(value):
    normalized = federation_normalize_gender_web(value)

    if normalized == "nam":
        return "Nam"

    if normalized == "nu":
        return "Nữ"

    return str(value or "").strip()


def federation_normalize_belt_web(value):
    """
    Chuẩn hóa Cấp/Đẳng để so sánh.

    Ví dụ:
    - 3 Đẳng
    - 3 đẳng
    - 3 DAN
    - Đẳng 3

    đều được xem là: 3 dang
    """
    raw = str(value or "").strip()

    if not raw:
        return ""

    normalized = remove_accents(raw).lower()
    normalized = normalized.replace("dan", "dang")
    normalized = normalized.replace("đẳng", "dang")
    normalized = normalized.replace("đai", "")
    normalized = re.sub(r"\s+", " ", normalized).strip()

    number_match = re.search(r"\d+", normalized)

    if not number_match:
        return normalized

    number = str(int(number_match.group()))

    if "dang" in normalized:
        return f"{number} dang"

    if "cap" in normalized:
        return f"cap {number}"

    return number


def federation_format_belt_web(value):
    normalized = federation_normalize_belt_web(value)

    if not normalized:
        return ""

    dang_match = re.fullmatch(
        r"(\d+)\s+dang",
        normalized
    )

    if dang_match:
        return f"{dang_match.group(1)} Đẳng"

    cap_match = re.fullmatch(
        r"cap\s+(\d+)",
        normalized
    )

    if cap_match:
        return f"Cấp {cap_match.group(1)}"

    return str(value or "").strip()


def federation_get_column_map_web(header_values):
    """
    Tìm vị trí các cột cần dùng trong file Excel.

    File mẫu của Liên đoàn đang có:
    - VTF ID
    - Họ và Tên
    - Giới tính
    - Ngày sinh
    - Cấp/Đẳng
    """
    aliases = {
        "license": {
            "vtf id",
            "ma hv",
            "ma hoi vien",
            "ma vo sinh",
            "license",
            "id",
        },

        "name": {
            "ho va ten",
            "ho ten",
            "ten vo sinh",
            "name",
        },

        "gender": {
            "gioi tinh",
            "phai",
            "gender",
        },

        "birthdate": {
            "ngay sinh",
            "nam sinh",
            "birthdate",
            "date of birth",
            "dob",
        },

        "belt": {
            "cap/dang",
            "cap / dang",
            "cap dang",
            "cap dai",
            "cap",
            "dang",
            "belt",
        },
    }

    column_map = {}

    for column_index, header_value in enumerate(
        header_values,
        start=1
    ):
        normalized_header = federation_clean_header_web(
            header_value
        )

        for field_name, field_aliases in aliases.items():
            if (
                field_name not in column_map
                and normalized_header in field_aliases
            ):
                column_map[field_name] = column_index

    return column_map


def federation_read_excel_rows_web(file_storage):
    """
    Đọc danh sách từ file Excel Liên đoàn.
    """
    filename = secure_filename(
        file_storage.filename or ""
    )

    extension = (
        filename.rsplit(".", 1)[-1].lower()
        if "." in filename
        else ""
    )

    if extension not in FEDERATION_COMPARE_ALLOWED_EXTENSIONS:
        raise ValueError(
            "Chỉ chấp nhận file Excel định dạng .xlsx."
        )

    file_storage.stream.seek(
        0,
        os.SEEK_END
    )

    file_size = file_storage.stream.tell()
    file_storage.stream.seek(0)

    if file_size <= 0:
        raise ValueError(
            "File Excel đang trống."
        )

    if file_size > FEDERATION_COMPARE_MAX_FILE_SIZE:
        raise ValueError(
            "File Excel vượt quá dung lượng cho phép 50 MB."
        )

    workbook = load_workbook(
        file_storage.stream,
        data_only=True,
        read_only=True,
    )

    try:
        worksheet = workbook.active

        header_values = [
            worksheet.cell(
                row=1,
                column=column_index
            ).value
            for column_index in range(
                1,
                worksheet.max_column + 1
            )
        ]

        column_map = federation_get_column_map_web(
            header_values
        )

        required_fields = {
            "license": "VTF ID / Mã HV",
            "name": "Họ và Tên",
            "gender": "Giới tính",
            "birthdate": "Ngày sinh",
            "belt": "Cấp/Đẳng",
        }

        missing_columns = [
            label
            for field_name, label in required_fields.items()
            if field_name not in column_map
        ]

        if missing_columns:
            raise ValueError(
                "File Excel thiếu cột: "
                + ", ".join(missing_columns)
                + "."
            )

        excel_rows = []
        duplicate_licenses = []
        seen_licenses = set()

        for row_index in range(
            2,
            worksheet.max_row + 1
        ):
            license_value = worksheet.cell(
                row=row_index,
                column=column_map["license"]
            ).value

            name_value = worksheet.cell(
                row=row_index,
                column=column_map["name"]
            ).value

            gender_value = worksheet.cell(
                row=row_index,
                column=column_map["gender"]
            ).value

            birthdate_value = worksheet.cell(
                row=row_index,
                column=column_map["birthdate"]
            ).value

            belt_value = worksheet.cell(
                row=row_index,
                column=column_map["belt"]
            ).value

            license_code = str(
                license_value or ""
            ).strip()

            # Bỏ qua những dòng hoàn toàn trống.
            if not any([
                license_code,
                str(name_value or "").strip(),
                str(gender_value or "").strip(),
                str(birthdate_value or "").strip(),
                str(belt_value or "").strip(),
            ]):
                continue

            if not license_code:
                excel_rows.append({
                    "excel_row": row_index,
                    "license": "",
                    "name": federation_display_value_web(
                        name_value
                    ),
                    "birthdate": federation_format_birthdate_web(
                        birthdate_value
                    ),
                    "gender": federation_format_gender_web(
                        gender_value
                    ),
                    "belt": federation_format_belt_web(
                        belt_value
                    ),
                    "invalid_reason": "Dòng Excel không có VTF ID.",
                })
                continue

            if license_code in seen_licenses:
                duplicate_licenses.append(
                    license_code
                )

            seen_licenses.add(
                license_code
            )

            excel_rows.append({
                "excel_row": row_index,
                "license": license_code,
                "name": federation_display_value_web(
                    name_value
                ),
                "birthdate": federation_format_birthdate_web(
                    birthdate_value
                ),
                "gender": federation_format_gender_web(
                    gender_value
                ),
                "belt": federation_format_belt_web(
                    belt_value
                ),
                "invalid_reason": "",
            })

        return {
            "filename": filename,
            "sheet_name": worksheet.title,
            "rows": excel_rows,
            "duplicate_licenses": sorted(
                set(duplicate_licenses)
            ),
        }

    finally:
        workbook.close()


def federation_compare_one_field_web(
    field_name,
    federation_value,
    supabase_value
):
    """
    So sánh đúng quy tắc của từng trường.
    """
    if field_name == "name":
        left_value = federation_normalize_text_web(
            federation_value
        )

        right_value = federation_normalize_text_web(
            supabase_value
        )

    elif field_name == "birthdate":
        left_value = federation_normalize_birthdate_web(
            federation_value
        )

        right_value = federation_normalize_birthdate_web(
            supabase_value
        )

    elif field_name == "gender":
        left_value = federation_normalize_gender_web(
            federation_value
        )

        right_value = federation_normalize_gender_web(
            supabase_value
        )

    elif field_name == "belt":
        left_value = federation_normalize_belt_web(
            federation_value
        )

        right_value = federation_normalize_belt_web(
            supabase_value
        )

    else:
        left_value = federation_normalize_text_web(
            federation_value
        )

        right_value = federation_normalize_text_web(
            supabase_value
        )

    return left_value == right_value


def federation_build_compare_result_web(
    federation_rows,
    student_rows
):
    """
    Đối chiếu dữ liệu Liên đoàn và Supabase bằng Mã HV.

    Trạng thái:
    - matched: Trùng hoàn toàn 4 trường quan trọng
    - mismatched: Có ít nhất một trường không giống
    - not_found: Không tìm thấy Mã HV trên Supabase
    - invalid: Dòng Excel thiếu Mã HV
    """
    student_map = {}

    for student in student_rows or []:
        license_code = str(
            student.get("license") or ""
        ).strip()

        if license_code:
            student_map[license_code] = student

    compared_rows = []

    summary = {
        "total": 0,
        "matched": 0,
        "mismatched": 0,
        "not_found": 0,
        "invalid": 0,
    }

    field_labels = {
        "name": "Họ tên",
        "birthdate": "Ngày sinh",
        "gender": "Giới tính",
        "belt": "Cấp/Đẳng",
    }

    for federation_row in federation_rows or []:
        summary["total"] += 1

        license_code = str(
            federation_row.get("license") or ""
        ).strip()

        invalid_reason = str(
            federation_row.get("invalid_reason") or ""
        ).strip()

        if invalid_reason:
            summary["invalid"] += 1

            compared_rows.append({
                **federation_row,
                "status": "invalid",
                "status_text": "Dòng không hợp lệ",
                "student": {},
                "differences": [],
                "difference_fields": [],
                "difference_count": 0,
            })
            continue

        student = student_map.get(
            license_code
        )

        if not student:
            summary["not_found"] += 1

            compared_rows.append({
                **federation_row,
                "status": "not_found",
                "status_text": "Không tìm thấy trên Supabase",
                "student": {},
                "differences": [],
                "difference_fields": [],
                "difference_count": 0,
            })
            continue

        comparisons = [
            {
                "field": "name",
                "federation_value": federation_row.get(
                    "name"
                ),
                "supabase_value": student.get(
                    "name"
                ),
            },
            {
                "field": "birthdate",
                "federation_value": federation_row.get(
                    "birthdate"
                ),
                "supabase_value": federation_format_birthdate_web(
                    student.get("birthdate")
                ),
            },
            {
                "field": "gender",
                "federation_value": federation_row.get(
                    "gender"
                ),
                "supabase_value": federation_format_gender_web(
                    student.get("gender")
                ),
            },
            {
                "field": "belt",
                "federation_value": federation_row.get(
                    "belt"
                ),
                "supabase_value": federation_format_belt_web(
                    student.get("belt")
                ),
            },
        ]

        differences = []

        for comparison in comparisons:
            field_name = comparison["field"]

            is_same = federation_compare_one_field_web(
                field_name,
                comparison["federation_value"],
                comparison["supabase_value"],
            )

            comparison["label"] = field_labels.get(
                field_name,
                field_name
            )

            comparison["same"] = is_same

            if not is_same:
                differences.append(
                    comparison
                )

        if differences:
            status = "mismatched"
            status_text = "Không giống"
            summary["mismatched"] += 1

        else:
            status = "matched"
            status_text = "Giống"
            summary["matched"] += 1

        compared_rows.append({
            **federation_row,
            "status": status,
            "status_text": status_text,
            "student": {
                "license": str(
                    student.get("license") or ""
                ).strip(),
                "name": str(
                    student.get("name") or ""
                ).strip(),
                "birthdate": federation_format_birthdate_web(
                    student.get("birthdate")
                ),
                "gender": federation_format_gender_web(
                    student.get("gender")
                ),
                "belt": federation_format_belt_web(
                    student.get("belt")
                ),
            },
            "comparisons": comparisons,
            "differences": differences,
            "difference_fields": [
                item["field"]
                for item in differences
            ],
            "difference_count": len(
                differences
            ),
        })

    status_order = {
        "mismatched": 1,
        "not_found": 2,
        "invalid": 3,
        "matched": 4,
    }

    compared_rows.sort(
        key=lambda item: (
            status_order.get(
                item.get("status"),
                99
            ),
            remove_accents(
                str(item.get("name") or "")
            ).lower(),
            str(item.get("license") or ""),
        )
    )

    return {
        "rows": compared_rows,
        "summary": summary,
    }

def federation_fetch_students_web(page_size=1000):
    """
    Đọc một lần toàn bộ thông tin cần đối chiếu từ bảng student.

    Nhanh hơn cách chia danh sách VTF ID thành nhiều request.
    Chỉ lấy 5 cột cần thiết, không tải dữ liệu dư thừa.
    """
    student_rows = []
    start = 0

    while True:
        end = start + page_size - 1

        batch = (
            supabase.table(STUDENT_TABLE)
            .select(
                "license,name,birthdate,gender,belt"
            )
            .range(start, end)
            .execute()
            .data
            or []
        )

        student_rows.extend(batch)

        if len(batch) < page_size:
            break

        start += page_size

    return student_rows

@app.route(
    "/federation-compare",
    methods=["GET", "POST"]
)
def federation_compare():
    """
    Trang kiểm tra danh sách Liên đoàn với bảng student.
    """
    compare_rows = []
    summary = {
        "total": 0,
        "matched": 0,
        "mismatched": 0,
        "not_found": 0,
        "invalid": 0,
    }

    uploaded_filename = ""
    sheet_name = ""
    duplicate_licenses = []

    if request.method == "POST":
        excel_file = request.files.get(
            "excel_file"
        )

        if (
            not excel_file
            or not str(excel_file.filename or "").strip()
        ):
            flash(
                "Ken chưa chọn file Excel của Liên đoàn.",
                "danger"
            )

            return redirect(
                url_for("federation_compare")
            )

        try:
            excel_result = federation_read_excel_rows_web(
                excel_file
            )

            uploaded_filename = excel_result["filename"]
            sheet_name = excel_result["sheet_name"]
            duplicate_licenses = excel_result[
                "duplicate_licenses"
            ]

            # Chỉ gọi Supabase một lần trong trường hợp dữ liệu dưới 1.000 HV.
            # Không truyền hàng trăm mã lên URL nên xử lý ổn định và nhanh hơn.
            student_rows = federation_fetch_students_web()

            compare_result = (
                federation_build_compare_result_web(
                    excel_result["rows"],
                    student_rows,
                )
            )

            compare_rows = compare_result["rows"]
            summary = compare_result["summary"]

            flash(
                f"Đã kiểm tra {summary['total']} dòng. "
                f"Giống: {summary['matched']} · "
                f"Không giống: {summary['mismatched']} · "
                f"Không tìm thấy: {summary['not_found']}.",
                "success"
            )

        except Exception as error:
            print(
                "[FEDERATION COMPARE ERROR]",
                repr(error)
            )

            flash(
                f"Không thể kiểm tra file Excel: {error}",
                "danger"
            )

    response = app.make_response(
        render_template(
            "federation_compare.html",
            compare_rows=compare_rows,
            summary=summary,
            uploaded_filename=uploaded_filename,
            sheet_name=sheet_name,
            duplicate_licenses=duplicate_licenses,
        )
    )

    # Không lưu cache kết quả kiểm tra trên trình duyệt.
    response.headers["Cache-Control"] = (
        "no-store, no-cache, must-revalidate, max-age=0"
    )
    response.headers["Pragma"] = "no-cache"
    response.headers["Expires"] = "0"

    return response

@app.route("/setup", methods=["GET", "POST"])
def setup():
    settings = load_app_settings()
    active_tab = request.args.get("tab", "header")

    if request.method == "POST":
        active_tab = request.form.get("active_tab", "header").strip() or "header"

        try:
            if active_tab == "header":
                settings["header"]["club_small_title"] = request.form.get(
                    "club_small_title",
                    settings["header"]["club_small_title"]
                ).strip() or DEFAULT_APP_SETTINGS["header"]["club_small_title"]

                settings["header"]["club_name"] = request.form.get(
                    "club_name",
                    settings["header"]["club_name"]
                ).strip() or DEFAULT_APP_SETTINGS["header"]["club_name"]

                logo_file = request.files.get("logo_file")

                if logo_file and logo_file.filename:
                    filename = secure_filename(logo_file.filename)
                    ext = filename.rsplit(".", 1)[-1].lower() if "." in filename else ""

                    if ext not in ALLOWED_PHOTO_EXTENSIONS:
                        flash("Logo chỉ nhận file jpg, jpeg, png, webp.", "danger")
                        return redirect(url_for("setup", tab="header"))

                    settings["header"]["logo_url"] = upload_club_asset_to_supabase(
                        logo_file,
                        "club-info/header"
                    )

            elif active_tab == "fees":
                settings["fees"]["tuition_fee"] = money_to_int_web(
                    request.form.get("tuition_fee", settings["fees"].get("tuition_fee", 500000))
                )

                settings["fees"]["exam_fee"] = money_to_int_web(
                    request.form.get("exam_fee", settings["fees"].get("exam_fee", 300000))
                )

                dan_fees = {}

                for dan_name in ["1 Đẳng", "2 Đẳng", "3 Đẳng", "4 Đẳng", "5 Đẳng", "6 Đẳng"]:
                    field_name = f"dan_fee_{dan_name.replace(' ', '_')}"
                    dan_fees[dan_name] = money_to_int_web(
                        request.form.get(
                            field_name,
                            settings["fees"].get("dan_fees", {}).get(dan_name, 0)
                        )
                    )

                settings["fees"]["dan_fees"] = dan_fees

            elif active_tab == "exam":
                exam_number_prefix = str(
                    request.form.get("exam_number_prefix") or ""
                ).strip()

                settings["exam"]["exam_number_prefix"] = exam_number_prefix

            elif active_tab == "club_info":
                settings["club_info"] = read_club_info_from_form(
                    request.form,
                    request.files,
                    settings.get("club_info", DEFAULT_APP_SETTINGS.get("club_info", {}))
                )

            elif active_tab == "payment":
                save_payment_settings(request.form)
                flash("Đã lưu thông tin thanh toán lên Supabase")
            save_app_settings(settings)
            flash("Đã lưu cài đặt.", "success")



        except Exception as e:
            print("[SETUP SAVE ERROR]", e)
            flash(f"Lỗi lưu cài đặt: {e}", "danger")

        return redirect(url_for("setup", tab=active_tab))

    get_class_options_settings(settings)

    return render_template(
        "setup.html",
        settings=settings,
        active_tab=active_tab,
        payment_settings=get_payment_settings()
    )

def ensure_student_portal_account(student):
    """Tạo tài khoản mặc định nếu chưa có, không ghi đè tài khoản đã đổi."""
    if not student:
        return {}

    license_code = str(student.get("license") or "").strip()
    if not license_code:
        return student

    try:
        for _ in range(3):
            phone = normalize_phone_web(student.get("phonenumber"))
            update_data = {}
            if not str(student.get("portal_username") or "").strip():
                update_data["portal_username"] = license_code
            if not str(student.get("portal_password_hash") or "").strip() and phone:
                update_data["portal_password_hash"] = generate_password_hash(phone)
            if not update_data:
                return student

            query = supabase.table(STUDENT_TABLE).update(update_data).eq(
                "license", license_code
            )
            result = student_account_snapshot_filter(
                query, student, ("phonenumber", "portal_password_hash", "portal_username")
            ).execute()
            if result.data:
                student.update(update_data)
                return student

            rows = supabase.table(STUDENT_TABLE).select("*").eq(
                "license", license_code
            ).limit(1).execute().data or []
            if not rows:
                return {}
            student = rows[0]
    except Exception as e:
        print("[PORTAL ACCOUNT INIT ERROR]", type(e).__name__)

    # Không xác nhận tài khoản từ dữ liệu cũ nếu không thể khởi tạo.
    return {}


def get_logged_student():
    license_code = str(session.get("student_license") or "").strip()

    if not license_code:
        return None

    rows = safe_rows(STUDENT_TABLE, "*", license=license_code)

    if not rows:
        session.pop("student_license", None)
        return None

    return rows[0]


def require_student_login():
    student = get_logged_student()

    if not student:
        return None

    return student


def get_student_notifications(student_license):
    student_license = str(student_license or "").strip()

    all_notifications = safe_rows(NOTIFICATION_TABLE)

    rows = []

    for n in all_notifications:
        target_type = str(n.get("target_type") or "all").strip()
        target_license = str(n.get("target_license") or "").strip()

        if target_type == "all" or target_license == student_license:
            rows.append(n)

    rows.sort(key=lambda r: str(r.get("created_at") or ""), reverse=True)

    reads = safe_rows(NOTIFICATION_READ_TABLE, "*", student_license=student_license)
    read_ids = {
        str(r.get("notification_id"))
        for r in reads
    }

    for n in rows:
        n["is_read"] = str(n.get("id")) in read_ids

    unread_count = len([n for n in rows if not n.get("is_read")])

    return rows, unread_count


def mark_notification_read(notification_id, student_license):
    notification_id = str(notification_id or "").strip()
    student_license = str(student_license or "").strip()

    if not notification_id or not student_license:
        return

    try:
        existing = supabase.table(NOTIFICATION_READ_TABLE) \
            .select("id") \
            .eq("notification_id", notification_id) \
            .eq("student_license", student_license) \
            .limit(1) \
            .execute().data or []

        if existing:
            return

        supabase.table(NOTIFICATION_READ_TABLE).insert({
            "notification_id": notification_id,
            "student_license": student_license
        }).execute()

    except Exception as e:
        print("[MARK NOTIFICATION READ ERROR]", e)

NOTIFICATION_CONTACT_FOOTER = (
    "Mọi thắc mắc xin liên hệ SĐT/Zalo: "
    "0963830315 - Tâm (Người ghi danh)."
)


def append_notification_footer(content):
    content = str(content or "").strip()

    if not content:
        return ""

    # Tránh bị chèn lặp nếu Ken đã nhập sẵn dòng này
    if "0963830315" in content and "Tâm" in content:
        return content

    return f"{content}\n\n{NOTIFICATION_CONTACT_FOOTER}"

def cleanup_old_notifications():
    """
    Tự dọn thông báo cũ để Supabase không phình dữ liệu.

    Quy tắc:
    - Thông báo đã đọc: xóa sau 15 ngày.
    - Thông báo chưa đọc: xóa sau 30 ngày.
    """

    now = datetime.now(timezone.utc)

    read_cutoff = (now - timedelta(days=15)).isoformat()
    unread_cutoff = (now - timedelta(days=30)).isoformat()

    try:
        # =========================
        # 1. Lấy các thông báo đã đọc
        # =========================
        read_rows = supabase.table(NOTIFICATION_READ_TABLE) \
            .select("notification_id") \
            .execute().data or []

        read_ids = []

        for r in read_rows:
            nid = r.get("notification_id")

            if nid is not None and nid not in read_ids:
                read_ids.append(nid)

        # =========================
        # 2. Xóa thông báo đã đọc quá 15 ngày
        # =========================
        if read_ids:
            supabase.table(NOTIFICATION_TABLE) \
                .delete() \
                .in_("id", read_ids) \
                .lt("created_at", read_cutoff) \
                .execute()

        # =========================
        # 3. Xóa thông báo chưa đọc quá 30 ngày
        # =========================
        old_notifications = supabase.table(NOTIFICATION_TABLE) \
            .select("id,created_at") \
            .lt("created_at", unread_cutoff) \
            .execute().data or []

        old_unread_ids = []

        for n in old_notifications:
            nid = n.get("id")

            if nid is None:
                continue

            # Nếu không nằm trong read_ids thì xem là chưa đọc
            if nid not in read_ids:
                old_unread_ids.append(nid)

        if old_unread_ids:
            supabase.table(NOTIFICATION_TABLE) \
                .delete() \
                .in_("id", old_unread_ids) \
                .execute()

        # =========================
        # 4. Xóa read logs mồ côi nếu notification đã mất
        # =========================
        existing_notifications = supabase.table(NOTIFICATION_TABLE) \
            .select("id") \
            .execute().data or []

        existing_ids = {
            str(n.get("id"))
            for n in existing_notifications
            if n.get("id") is not None
        }

        all_read_rows = supabase.table(NOTIFICATION_READ_TABLE) \
            .select("id,notification_id") \
            .execute().data or []

        orphan_read_ids = []

        for r in all_read_rows:
            notification_id = str(r.get("notification_id") or "")

            if notification_id and notification_id not in existing_ids:
                orphan_read_ids.append(r.get("id"))

        if orphan_read_ids:
            supabase.table(NOTIFICATION_READ_TABLE) \
                .delete() \
                .in_("id", orphan_read_ids) \
                .execute()

    except Exception as e:
        print("[CLEANUP NOTIFICATIONS ERROR]", e)

def personalize_notification_content(content, student_name="", is_all=False):
    content = str(content or "").strip()
    student_name = str(student_name or "").strip()

    if not content:
        return ""

    lines = content.splitlines()

    greeting_all = "Kính gửi quý Phụ huynh và võ sinh!"
    greeting_student = f"Kính gửi quý Phụ huynh và võ sinh: {student_name}" if student_name else "Kính gửi quý Phụ huynh và võ sinh:"

    greeting_regex = re.compile(r"^Kính gửi quý Phụ huynh và võ sinh[:!].*", re.IGNORECASE)

    if is_all:
        new_greeting = greeting_all
    else:
        new_greeting = greeting_student

    if lines:
        first_line = lines[0].strip()

        if greeting_regex.match(first_line):
            lines[0] = new_greeting
        else:
            lines.insert(0, new_greeting)
            lines.insert(1, "")
    else:
        lines = [new_greeting, ""]

    return "\n".join(lines).strip()

def build_notification_filter_ma_quy(target_mode, year, exam_quarter="", dan_round=""):
    """
    Tạo mã kỳ thi để lọc thông báo theo học phí đã đăng ký thi.
    - Thi cấp: Q12026, Q22026...
    - Thi đẳng: L1-2026, L2-2026, MN-2026...
    """
    target_mode = str(target_mode or "").strip()
    year = str(year or datetime.now().year).strip()
    exam_quarter = str(exam_quarter or "").strip().upper()
    dan_round = str(dan_round or "").strip().upper()

    if target_mode in ["exam_registered", "exam_not_registered"]:
        if not exam_quarter:
            return ""
        return f"{exam_quarter}{year}"

    if target_mode in ["dan_registered", "dan_not_registered"]:
        if not dan_round:
            return ""
        return f"{dan_round}-{year}"

    return ""


def get_students_by_notification_target(target_mode, students, year, exam_quarter="", dan_round=""):
    """
    Trả về danh sách học viên theo tùy chọn gửi thông báo:
    - exam_registered: đã đăng ký thi cấp kỳ chọn.
    - exam_not_registered: chưa đăng ký thi cấp kỳ chọn.
    - dan_registered: đã đăng ký thi đẳng kỳ/lần chọn.
    - dan_not_registered: chưa đăng ký thi đẳng kỳ/lần chọn.
    """
    target_mode = str(target_mode or "").strip()

    ma_quy = build_notification_filter_ma_quy(
        target_mode=target_mode,
        year=year,
        exam_quarter=exam_quarter,
        dan_round=dan_round
    )

    if not ma_quy:
        return [], ""

    fees = safe_rows(HOCPHI_TABLE, "ma_hv,ma_quy")

    registered_ids = {
        str(f.get("ma_hv") or "").strip()
        for f in fees
        if str(f.get("ma_quy") or "").strip().upper() == ma_quy.upper()
    }

    active_students = [
        s for s in students
        if is_active(s.get("active")) and str(s.get("license") or "").strip()
    ]

    if target_mode in ["exam_registered", "dan_registered"]:
        filtered_students = [
            s for s in active_students
            if str(s.get("license") or "").strip() in registered_ids
        ]

    elif target_mode in ["exam_not_registered", "dan_not_registered"]:
        filtered_students = [
            s for s in active_students
            if str(s.get("license") or "").strip() not in registered_ids
        ]

    else:
        filtered_students = []

    return filtered_students, ma_quy


def get_notification_target_label(target_mode, year, exam_quarter="", dan_round=""):
    target_mode = str(target_mode or "").strip()
    year = str(year or datetime.now().year).strip()
    exam_quarter = str(exam_quarter or "").strip().upper()
    dan_round = str(dan_round or "").strip().upper()

    exam_label_map = {
        "Q1": "Quý 1",
        "Q2": "Quý 2",
        "Q3": "Quý 3",
        "Q4": "Quý 4",
    }

    dan_label_map = {
        "L1": "Lần 1",
        "L2": "Lần 2",
        "MN": "KV miền Nam",
        "MT": "KV miền Trung",
        "MB": "KV miền Bắc",
        "QG": "Quốc Gia",
    }

    if target_mode == "exam_registered":
        return f"Thi cấp - Đã đăng ký - {exam_label_map.get(exam_quarter, exam_quarter)} - {year}"

    if target_mode == "exam_not_registered":
        return f"Thi cấp - Chưa đăng ký - {exam_label_map.get(exam_quarter, exam_quarter)} - {year}"

    if target_mode == "dan_registered":
        return f"Thi đẳng - Đã đăng ký - {dan_label_map.get(dan_round, dan_round)} - {year}"

    if target_mode == "dan_not_registered":
        return f"Thi đẳng - Chưa đăng ký - {dan_label_map.get(dan_round, dan_round)} - {year}"

    return "Tùy chọn"

@app.route("/notifications", methods=["GET", "POST"])
def notifications():
    cleanup_old_notifications()

    students = safe_rows(STUDENT_TABLE)
    students.sort(key=lambda s: str(s.get("name") or ""))

    now_year = datetime.now().year
    year_options = [now_year - 1, now_year, now_year + 1]

    if request.method == "POST":
        target_mode = request.form.get("target_mode", "all").strip()
        target_licenses = request.form.getlist("target_licenses")
        title = request.form.get("title", "").strip()
        content = request.form.get("content", "").strip()

        notify_year = request.form.get("notify_year", str(now_year)).strip() or str(now_year)
        exam_quarter = request.form.get("exam_quarter", "").strip().upper()
        dan_round = request.form.get("dan_round", "").strip().upper()

        target_licenses = [
            str(x or "").strip()
            for x in target_licenses
            if str(x or "").strip()
        ]

        if not title:
            flash("Ken chưa nhập tiêu đề thông báo.", "danger")
            return redirect(url_for("notifications"))

        if not content:
            flash("Ken chưa nhập nội dung thông báo.", "danger")
            return redirect(url_for("notifications"))

        try:
            # =========================
            # GỬI CHO TẤT CẢ
            # =========================
            if target_mode == "all":
                final_content = personalize_notification_content(
                    content,
                    student_name="",
                    is_all=True
                )

                payload = {
                    "target_type": "all",
                    "target_license": None,
                    "target_name": "Tất cả học viên",
                    "title": title,
                    "content": append_notification_footer(final_content),
                }

                supabase.table(NOTIFICATION_TABLE).insert(payload).execute()
                flash("Đã gửi thông báo cho tất cả học viên.", "success")
                return redirect(url_for("notifications"))

            student_map = {
                str(s.get("license") or "").strip(): s
                for s in students
            }

            payloads = []

            # =========================
            # GỬI THEO NHÓM THI CẤP / THI ĐẲNG
            # =========================
            group_target_modes = [
                "exam_registered",
                "exam_not_registered",
                "dan_registered",
                "dan_not_registered",
            ]

            if target_mode in group_target_modes:
                if target_mode in ["exam_registered", "exam_not_registered"] and not exam_quarter:
                    flash("Ken chưa chọn quý thi cấp.", "danger")
                    return redirect(url_for("notifications"))

                if target_mode in ["dan_registered", "dan_not_registered"] and not dan_round:
                    flash("Ken chưa chọn lần/khu vực thi đẳng.", "danger")
                    return redirect(url_for("notifications"))

                target_students, ma_quy = get_students_by_notification_target(
                    target_mode=target_mode,
                    students=students,
                    year=notify_year,
                    exam_quarter=exam_quarter,
                    dan_round=dan_round
                )

                target_label = get_notification_target_label(
                    target_mode=target_mode,
                    year=notify_year,
                    exam_quarter=exam_quarter,
                    dan_round=dan_round
                )

                if not target_students:
                    flash(f"Không có học viên phù hợp với nhóm: {target_label}.", "danger")
                    return redirect(url_for("notifications"))

                for student in target_students:
                    license_code = str(student.get("license") or "").strip()
                    student_name = student.get("name", "")

                    final_content = personalize_notification_content(
                        content,
                        student_name=student_name,
                        is_all=False
                    )

                    payloads.append({
                        "target_type": target_mode,
                        "target_license": license_code,
                        "target_name": student_name,
                        "title": title,
                        "content": append_notification_footer(final_content),
                    })

                supabase.table(NOTIFICATION_TABLE).insert(payloads).execute()

                flash(
                    f"Đã gửi thông báo cho {len(payloads)} học viên thuộc nhóm: {target_label}.",
                    "success"
                )
                return redirect(url_for("notifications"))

            # =========================
            # GỬI TÙY CHỌN NHIỀU HỌC VIÊN
            # =========================
            if not target_licenses:
                flash("Ken chưa chọn học viên nhận thông báo.", "danger")
                return redirect(url_for("notifications"))

            for license_code in target_licenses:
                student = student_map.get(license_code)

                if not student:
                    continue

                student_name = student.get("name", "")

                final_content = personalize_notification_content(
                    content,
                    student_name=student_name,
                    is_all=False
                )

                payloads.append({
                    "target_type": "student",
                    "target_license": license_code,
                    "target_name": student_name,
                    "title": title,
                    "content": append_notification_footer(final_content),
                })

            if not payloads:
                flash("Không tìm thấy học viên hợp lệ để gửi thông báo.", "danger")
                return redirect(url_for("notifications"))

            supabase.table(NOTIFICATION_TABLE).insert(payloads).execute()

            flash(f"Đã gửi thông báo cho {len(payloads)} học viên.", "success")
            return redirect(url_for("notifications"))

        except Exception as e:
            print("[ADD NOTIFICATION ERROR]", e)
            flash(f"Lỗi gửi thông báo: {e}", "danger")
            return redirect(url_for("notifications"))

    notifications_rows = safe_rows(NOTIFICATION_TABLE)
    notifications_rows.sort(key=lambda r: str(r.get("created_at") or ""), reverse=True)

    return render_template(
        "notifications.html",
        rows=students,
        notifications=notifications_rows,
        current_year=now_year,
        year_options=year_options
    )

@app.post("/notifications/delete/<notification_id>")
def notification_delete(notification_id):
    """
    Xóa thủ công một thông báo khỏi Supabase.

    Sau khi xóa:
    - Học viên thuộc thông báo đó không còn thấy trong danh sách.
    - Link chi tiết cũ cũng không mở được nữa.
    - Xóa luôn lịch sử đã đọc liên quan để tránh dữ liệu mồ côi.
    """
    notification_id = str(notification_id or "").strip()

    if not notification_id:
        flash("Thiếu mã thông báo cần xóa.", "danger")
        return back_to_current_page("notifications")

    try:
        rows = (
            supabase.table(NOTIFICATION_TABLE)
            .select("id,title,target_type,target_license,target_name")
            .eq("id", notification_id)
            .limit(1)
            .execute()
            .data
            or []
        )

        if not rows:
            flash(
                "Thông báo không còn tồn tại hoặc đã được xóa trước đó.",
                "warning"
            )
            return back_to_current_page("notifications")

        notification = rows[0]

        # Xóa lịch sử đã đọc trước để tránh vướng khóa ngoại,
        # đồng thời không để lại dữ liệu mồ côi.
        try:
            (
                supabase.table(NOTIFICATION_READ_TABLE)
                .delete()
                .eq("notification_id", notification_id)
                .execute()
            )
        except Exception as read_error:
            print("[DELETE NOTIFICATION READ LOG ERROR]", read_error)

        # Xóa thông báo gốc.
        # Trang học viên đọc trực tiếp từ bảng notifications,
        # nên sau khi xóa học viên sẽ không còn nhìn thấy.
        (
            supabase.table(NOTIFICATION_TABLE)
            .delete()
            .eq("id", notification_id)
            .execute()
        )

        title = str(
            notification.get("title") or "Thông báo"
        ).strip()

        target_name = str(
            notification.get("target_name")
            or notification.get("target_license")
            or "Tất cả học viên"
        ).strip()

        flash(
            f"Đã xóa thông báo “{title}” của {target_name}. "
            f"Học viên sẽ không còn nhìn thấy thông báo này.",
            "success"
        )

    except Exception as e:
        print("[DELETE NOTIFICATION ERROR]", e)
        flash(f"Lỗi xóa thông báo: {e}", "danger")

    return back_to_current_page("notifications")
    
def student_recovery_allowed(license_code):
    """Giới hạn lượt đặt lại mật khẩu chung giữa các worker trên VPS."""
    import sqlite3
    import tempfile
    import time

    instance = hashlib.sha256(str(BASE_DIR).encode("utf-8")).hexdigest()[:16]
    root = Path(tempfile.gettempdir()) / ("hhd-recovery-" + instance)
    root.mkdir(mode=0o700, exist_ok=True)
    if root.is_symlink() or not root.is_dir():
        raise RuntimeError("Invalid recovery rate directory")
    if hasattr(os, "getuid") and (root.stat().st_uid != os.getuid() or root.stat().st_mode & 0o077):
        raise RuntimeError("Unsafe recovery rate directory")

    bucket = int(time.time()) // 900
    code = hashlib.sha256(str(license_code).strip().casefold().encode()).hexdigest()
    peer = hashlib.sha256(str(request.remote_addr or "unknown").encode()).hexdigest()
    limits = (("code:" + code, 5), ("peer:" + peer, 30), ("global", 100))
    # Không lưu ngày sinh, SĐT hoặc mật khẩu trong bảng giới hạn.
    with sqlite3.connect(str(root / "rate.sqlite3"), timeout=3) as conn:
        conn.execute(
            "CREATE TABLE IF NOT EXISTS recovery_rate ("
            "bucket INTEGER NOT NULL, key TEXT NOT NULL, hits INTEGER NOT NULL, "
            "PRIMARY KEY(bucket,key))"
        )
        conn.execute("BEGIN IMMEDIATE")
        conn.execute("DELETE FROM recovery_rate WHERE bucket < ?", (bucket,))
        for key, limit in limits:
            hits = conn.execute(
                "SELECT hits FROM recovery_rate WHERE bucket=? AND key=?", (bucket, key)
            ).fetchone()
            if hits and hits[0] >= limit:
                return False
        for key, _ in limits:
            conn.execute(
                "INSERT INTO recovery_rate(bucket,key,hits) VALUES(?,?,1) "
                "ON CONFLICT(bucket,key) DO UPDATE SET hits=hits+1", (bucket, key)
            )
        return True


@app.route("/student-login", methods=["GET", "POST"])
def student_login():
    if request.method == "POST":
        action = request.form.get("action", "login").strip()

        # =========================
        # QUÊN MẬT KHẨU HỌC VIÊN
        # Reset về mặc định:
        # username = Mã HV hiện tại
        # password = SĐT mới
        # =========================
        if action == "forgot_password":
            username = request.form.get("reset_username", "").strip()
            birthdate_raw = request.form.get("reset_birthdate", "").strip()
            phone_raw = request.form.get("reset_phone", "").strip()

            birthdate = normalize_birthdate_web(birthdate_raw)
            # Đồng nhất định dạng với trang tra cứu mã hội viên.
            phone = member_lookup_phone(phone_raw)
            error_message = (
                "Thông tin không đúng. Vui lòng kiểm tra lại Mã hội viên "
                "và ngày tháng năm sinh."
            )

            def reset_error(message=error_message):
                flash(message, "student_reset_error")
                return redirect(url_for("student_login", reset=1))

            try:
                # Giới hạn kể cả khi thông tin sai, trước khi truy vấn DB.
                if not student_recovery_allowed(username[:100]):
                    return reset_error("Quá nhiều lượt thử. Vui lòng thử lại sau tối đa 15 phút hoặc liên hệ CLB.")

                if (not username or len(username) > 100 or
                        not re.fullmatch(r"[0-9]{2}/[0-9]{2}/[0-9]{4}", birthdate_raw) or
                        not birthdate):
                    return reset_error()
                if not phone:
                    return reset_error("Số điện thoại mới không hợp lệ. Vui lòng kiểm tra lại.")

                fields = "license,birthdate,phonenumber,portal_username,portal_password_hash"
                rows = (supabase.table(STUDENT_TABLE).select(fields)
                        .eq("license", username).limit(2).execute().data or [])
                if len(rows) != 1:
                    return reset_error()

                matched = rows[0]
                license_code = str(matched.get("license") or "").strip()
                student_birthdate = normalize_birthdate_web(matched.get("birthdate"))

                # Quy trình nội bộ CLB: xác nhận bằng Mã HV và ngày sinh.
                # SĐT mới KHÔNG cần trùng số cũ; đặt lại mật khẩu khi cả hai khớp.
                if not license_code or birthdate != student_birthdate:
                    return reset_error()

                query = supabase.table(STUDENT_TABLE).update({
                    "phonenumber": phone,
                    "portal_username": license_code,
                    "portal_password_hash": generate_password_hash(phone)
                }).eq("license", license_code)
                result = student_account_snapshot_filter(
                    query, matched, ("birthdate", "phonenumber", "portal_username", "portal_password_hash")
                ).execute()
                if not result.data:
                    return reset_error("Thông tin tài khoản vừa thay đổi. Vui lòng kiểm tra lại và thử lại.")

            except Exception as e:
                print("[STUDENT PASSWORD RESET ERROR]", type(e).__name__)
                return reset_error("Chưa thể cài lại mật khẩu. Vui lòng thử lại hoặc liên hệ CLB.")

            # Nhật ký cho Admin đối chiếu khi học viên cần được hỗ trợ;
            # không ghi số điện thoại, ngày sinh hoặc mật khẩu.
            app.logger.warning("Student recovery: password and phone reset for member %r", license_code)
            flash("Đã cập nhật SĐT mới và cài lại mật khẩu. Vui lòng đăng nhập bằng Mã HV và SĐT mới.", "success")
            return redirect(url_for("student_login"))

        # =========================
        # ĐĂNG NHẬP BÌNH THƯỜNG
        # =========================
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "").strip()

        if not username or not password:
            flash("Vui lòng nhập tên đăng nhập và mật khẩu.", "danger")
            return redirect(url_for("student_login"))

        students = safe_rows(STUDENT_TABLE)

        matched = None

        for s in students:
            portal_username = str(s.get("portal_username") or "").strip()
            license_code = str(s.get("license") or "").strip()
            phone = str(s.get("phonenumber") or "").strip()

            # Cho phép đăng nhập bằng username, mã HV hoặc SĐT
            if username in [portal_username, license_code, phone]:
                matched = s
                break

        if not matched:
            flash("Không tìm thấy tài khoản học viên.", "danger")
            return redirect(url_for("student_login"))

        # Chỉ khởi tạo tài khoản được chọn, không khởi tạo tất cả hội viên.
        matched = ensure_student_portal_account(matched)
        password_hash = str(matched.get("portal_password_hash") or "").strip()

        if not password_hash or not check_password_hash(password_hash, password):
            flash("Mật khẩu không đúng.", "danger")
            return redirect(url_for("student_login"))

        session["student_logged_in"] = True
        session["student_license"] = matched.get("license")
        session["student_name"] = matched.get("name")
        session["show_student_welcome_popup"] = True

        flash("Đăng nhập thành công.", "success")
        return redirect(url_for("student_portal_notifications"))

    return render_template("student_login.html")


@app.get("/student-logout")
def student_logout():
    session.pop("student_logged_in", None)
    session.pop("student_license", None)
    session.pop("student_name", None)
    session.pop("show_student_welcome_popup", None)

    flash("Đã đăng xuất.", "success")
    return redirect(url_for("student_login"))

# =========================
# COACH PORTAL - HLV
# =========================

def normalize_phone_web(value):
    return re.sub(r"\D", "", str(value or ""))


def is_active_text(value):
    text = remove_accents(str(value or "")).strip().lower()
    return text in ["co", "yes", "true", "1", "active", "dang hoat dong"]


def get_logged_coach():
    coach_code = str(session.get("coach_code") or "").strip()

    if not coach_code:
        return None

    try:
        rows = supabase.table(COACH_TABLE) \
            .select("*") \
            .eq("coach_code", coach_code) \
            .limit(1) \
            .execute().data or []

        if not rows:
            session.pop("coach_logged_in", None)
            session.pop("coach_code", None)
            return None

        coach = rows[0]

        if not is_active_text(coach.get("active")):
            session.pop("coach_logged_in", None)
            session.pop("coach_code", None)
            return None

        return coach

    except Exception as e:
        print("[GET LOGGED COACH ERROR]", e)
        return None


def require_coach_login():
    if not session.get("coach_logged_in"):
        return None

    return get_logged_coach()


@app.route("/coach-login", methods=["GET", "POST"])
def coach_login():
    if request.method == "POST":
        coach_code = request.form.get("coach_code", "").strip()
        phone = normalize_phone_web(request.form.get("phone", ""))

        if not coach_code or not phone:
            flash("Vui lòng nhập Mã HLV và SĐT.", "danger")
            return redirect(url_for("coach_login"))

        try:
            rows = supabase.table(COACH_TABLE) \
                .select("*") \
                .eq("coach_code", coach_code) \
                .limit(1) \
                .execute().data or []

            if not rows:
                flash("Không tìm thấy Mã HLV.", "danger")
                return redirect(url_for("coach_login"))

            coach = rows[0]

            if not is_active_text(coach.get("active")):
                flash("Tài khoản HLV này đang bị khóa.", "danger")
                return redirect(url_for("coach_login"))

            db_phone = normalize_phone_web(coach.get("phone"))

            if not db_phone or db_phone != phone:
                flash("SĐT đăng nhập chưa đúng.", "danger")
                return redirect(url_for("coach_login"))

            # Không dùng session.clear(), vì sẽ làm out Admin và Student
            session["coach_logged_in"] = True
            session["coach_code"] = coach.get("coach_code")
            session["coach_name"] = coach.get("name")

            flash("Đăng nhập HLV thành công.", "success")
            return redirect(url_for("coach_students"))

        except Exception as e:
            print("[COACH LOGIN ERROR]", e)
            flash(f"Lỗi đăng nhập HLV: {e}", "danger")
            return redirect(url_for("coach_login"))

    return render_template("coach_login.html")


@app.get("/coach-logout")
def coach_logout():
    session.pop("coach_logged_in", None)
    session.pop("coach_code", None)
    session.pop("coach_name", None)

    flash("Đã đăng xuất HLV.", "success")
    return redirect(url_for("coach_login"))


def normalize_student_classroom_web(value):
    """
    Chuẩn hóa lớp học về một định dạng thống nhất.

    Ví dụ:
    2-4-7
    2 -4- 7
    2 / 4 / 7

    Đều thành:
    2 - 4 - 7
    """
    raw = str(value or "").strip()

    if not raw:
        return ""

    normalized = remove_accents(raw).lower().strip()

    # Giữ nguyên lớp cuối tuần.
    compact = re.sub(r"[^a-z0-9]+", "", normalized)

    if compact in {
        "t7cn",
        "7cn",
        "thu7cn",
        "thu7chunhat",
        "weekend",
    }:
        return "T7 - CN"

    if compact in {
        "henho",
        "henlich",
    }:
        return "Hẹn hò"

    # Lấy các ngày từ 2 đến 7.
    day_values = re.findall(r"(?<!\d)([2-7])(?!\d)", normalized)

    result = []

    for value in day_values:
        day_number = int(value)

        if day_number not in result:
            result.append(day_number)

    result.sort()

    if not result:
        return raw

    return " - ".join(str(day) for day in result)


def get_classroom_day_set_web(value):
    """
    Trả về tập ngày học của một lớp.

    2 - 4 - 7 -> {2, 4, 7}
    3 - 5 - 7 -> {3, 5, 7}
    """
    normalized = normalize_student_classroom_web(value)

    if normalized == "T7 - CN":
        return {"T7", "CN"}

    return {
        int(value)
        for value in re.findall(r"(?<!\d)([2-7])(?!\d)", normalized)
    }


def coach_can_view_student_classroom_web(
    coach_classroom,
    student_classroom,
):
    """
    HLV được xem học viên khi hai lịch học có ít nhất một ngày giao nhau.

    Ví dụ:
    HLV 2-4-6 và học viên 2-4-7 -> được xem.
    HLV 3-5-7 và học viên 2-4-7 -> được xem.
    """
    coach_classroom = str(coach_classroom or "").strip()
    student_classroom = str(student_classroom or "").strip()

    if coach_classroom == "*":
        return True

    coach_days = get_classroom_day_set_web(coach_classroom)
    student_days = get_classroom_day_set_web(student_classroom)

    if not coach_days or not student_days:
        return (
            normalize_class_key_web(coach_classroom)
            == normalize_class_key_web(student_classroom)
        )

    return bool(coach_days & student_days)

# =========================================================
# COACH PORTAL - THÔNG TIN VÕ SINH
# Chèn khối này NGAY TRƯỚC route: @app.get("/coach/exam")
# =========================================================

def normalize_class_key_web(value):
    """Chuẩn hóa tên lớp để so khớp được cả '2-4-6' và '2 - 4 - 6'."""
    text = remove_accents(str(value or "")).lower().strip()
    return re.sub(r"[^a-z0-9]+", "", text)



def get_coach_classroom_web(coach):
    """
    Xác định lớp HLV từ cột role của bảng coaches.

    Ví dụ:
    - HLV 2-4-6 / HDV 2-4-6 -> 2 - 4 - 6
    - HLV 3-5-7 / HDV 3-5-7 -> 3 - 5 - 7
    - HLV 7-CN                 -> T7 - CN
    - HLV Trưởng               -> xem toàn bộ lớp
    """
    role = normalize_class_key_web((coach or {}).get("role"))

    if "246" in role:
        return "2 - 4 - 6"

    if "357" in role:
        return "3 - 5 - 7"

    if "7cn" in role or "t7cn" in role or "weekend" in role:
        return "T7 - CN"

    if "truong" in role:
        return "*"

    return ""


def get_birth_year_web(value):
    """Lấy năm sinh từ dữ liệu dd/mm/yyyy, yyyy-mm-dd hoặc chuỗi tương tự."""
    text = str(value or "").strip()

    if not text:
        return ""

    match = re.search(r"(?:19|20)\d{2}", text)
    return match.group(0) if match else ""


HEALTH_BOOK_FIELDS = {
    "endurance": "Sức bền",
    "strength": "Sức mạnh",
    "agility": "Độ linh hoạt",
    "flexibility": "Độ dẻo",
}
HEALTH_BOOK_RATINGS = (
    "Rất tốt", "Tốt", "Khá tốt", "Khá", "Trung bình khá", "Trung bình",
    "Trung bình Yếu", "Yếu", "Rất yếu",
)


def health_book_normalize_rating(value):
    text = " ".join(str(value or "").strip().split())
    if text.casefold() == "còn yếu":
        return "Yếu"
    return next((rating for rating in HEALTH_BOOK_RATINGS if rating.casefold() == text.casefold()), text)


def health_book_decode(raw):
    if not raw:
        return {"test": "", "rating": ""}
    try:
        value = json.loads(raw) if isinstance(raw, str) else raw
        if isinstance(value, dict):
            return {"test": str(value.get("test") or "")[:120],
                    "rating": health_book_normalize_rating(value.get("rating"))[:40]}
    except (ValueError, TypeError):
        pass
    # Dữ liệu text chưa theo JSON vẫn đọc được.
    value = str(raw)
    rating = health_book_normalize_rating(value)
    return {"test": "" if rating in HEALTH_BOOK_RATINGS else value[:120],
            "rating": rating if rating in HEALTH_BOOK_RATINGS else ""}


def health_book_measurement(raw, label):
    from decimal import Decimal
    if raw is None or (isinstance(raw, str) and not raw.strip()):
        return None
    if isinstance(raw, bool) or not isinstance(raw, (str, int, float)):
        raise ValueError(label + " phải là số.")
    value = str(raw).strip().replace(",", ".")
    if not re.fullmatch(r"[0-9]{1,3}(?:\.[0-9])?", value):
        raise ValueError(label + " phải là số dương, tối đa 1 chữ số thập phân.")
    number = Decimal(value)
    if not Decimal("0") < number <= Decimal("999.9"):
        raise ValueError(label + " phải lớn hơn 0.")
    return float(number)


def health_book_encode(value, label):
    if not isinstance(value, dict):
        raise ValueError(label + ": dữ liệu không hợp lệ.")
    test = value.get("test", "")
    rating = value.get("rating", "")
    if not isinstance(test, str) or not isinstance(rating, str):
        raise ValueError(label + ": dữ liệu không hợp lệ.")
    test, rating = test.strip(), health_book_normalize_rating(rating)
    if len(test) > 120 or (rating and rating not in HEALTH_BOOK_RATINGS):
        raise ValueError(label + ": nội dung hoặc đánh giá không hợp lệ.")
    if rating and not test:
        raise ValueError(label + ": vui lòng nhập bài kiểm tra trước khi đánh giá.")
    return json.dumps({"test": test, "rating": rating}, ensure_ascii=False) if test or rating else None


@app.post("/coach/students/health-book")
def coach_health_book_save():
    import hmac
    coach = require_coach_login()
    if not coach:
        return jsonify(ok=False, message="Phiên đăng nhập đã hết hạn."), 401
    token = session.get("coach_measurements_csrf", "")
    supplied = request.headers.get("X-Coach-Measurements-CSRF", "")
    if not token or not supplied or not hmac.compare_digest(token.encode(), supplied.encode()):
        return jsonify(ok=False, message="Phiên xác thực không hợp lệ. Hãy tải lại trang."), 403
    classroom = get_coach_classroom_web(coach)
    if not classroom:
        return jsonify(ok=False, message="HLV chưa được phân lớp."), 403

    payload = request.get_json(silent=True)
    changes = payload.get("changes") if isinstance(payload, dict) else None
    if not isinstance(changes, list) or not 1 <= len(changes) <= 10:
        return jsonify(ok=False, message="Mỗi lượt lưu tối đa 10 võ sinh."), 400

    allowed = {"height", "weight", *HEALTH_BOOK_FIELDS}
    prepared = {}
    try:
        for item in changes:
            if not isinstance(item, dict):
                raise ValueError("Dữ liệu không hợp lệ.")
            license_code = item.get("license")
            fields = item.get("fields")
            if not isinstance(license_code, str) or not license_code.strip() or len(license_code) > 200:
                raise ValueError("Mã hội viên không hợp lệ.")
            license_code = license_code.strip()
            if license_code in prepared or not isinstance(fields, dict) or not fields or not set(fields) <= allowed:
                raise ValueError("Trùng võ sinh hoặc trường cập nhật không hợp lệ.")
            values = {}
            for key, value in fields.items():
                if key in ("height", "weight"):
                    values[key] = health_book_measurement(value, "Chiều cao" if key == "height" else "Cân nặng")
                else:
                    values[key] = health_book_encode(value, HEALTH_BOOK_FIELDS[key])
            prepared[license_code] = values
    except ValueError as exc:
        return jsonify(ok=False, message=str(exc)), 400

    try:
        roster = (supabase.table(STUDENT_TABLE).select("id,license,classroom,active")
                  .in_("license", list(prepared)).execute().data or [])
        by_license = {r["license"]: r for r in roster}
    except Exception:
        app.logger.exception("Health book roster lookup failed")
        return jsonify(ok=False, message="Không thể kiểm tra danh sách võ sinh."), 500

    results = []
    for license_code, values in prepared.items():
        student = by_license.get(license_code)
        if not student or not is_active_text(student.get("active")) or not coach_can_view_student_classroom_web(classroom, student.get("classroom")):
            results.append({"license": license_code, "ok": False, "message": "Không có quyền cập nhật võ sinh này."})
            continue
        try:
            query = (supabase.table(STUDENT_TABLE).update(values)
                     .eq("id", student["id"]).eq("active", student["active"]))
            query = query.is_("classroom", "null") if student.get("classroom") is None else query.eq("classroom", student["classroom"])
            updated = query.execute().data or []
            if not updated:
                raise ValueError("Không cập nhật được")
            result_values = {k: (health_book_decode(updated[0].get(k, v)) if k in HEALTH_BOOK_FIELDS else updated[0].get(k, v))
                             for k, v in values.items()}
            results.append({"license": license_code, "ok": True, "fields": result_values})
        except Exception:
            app.logger.exception("Health book student update failed")
            results.append({"license": license_code, "ok": False, "message": "Không lưu được. Vui lòng thử lại."})
    return jsonify(ok=True, results=results)



@app.get("/coach/students")
def coach_students():
    coach = require_coach_login()

    if not coach:
        return redirect(url_for("coach_login"))

    import secrets
    if not session.get("coach_measurements_csrf"):
        session["coach_measurements_csrf"] = secrets.token_urlsafe(32)

    coach_classroom = get_coach_classroom_web(coach)

    if not coach_classroom:
        flash(
            "Tài khoản HLV chưa được gán lớp trong cột role. "
            "Ken kiểm tra lại HLV 2-4-6 hoặc HLV 3-5-7.",
            "warning"
        )

        return render_template(
            "coach_students.html",
            coach=coach,
            rows=[],
            health_rows=[],
            coach_class_label="Chưa gán lớp",
            selected_timeclass="all",
            active_page="coach_students"
        )

    selected_timeclass = str(
        request.args.get("timeclass") or "all"
    ).strip()

    if selected_timeclass not in ["all", "Ca 1", "Ca 2"]:
        selected_timeclass = "all"

    try:
        # Chỉ đọc các cột cần hiển thị, không lấy SĐT/địa chỉ.
        student_rows = (
            supabase.table(STUDENT_TABLE)
            .select(
                "license,name,gender,birthdate,belt,classroom,"
                "timeclass,clup,address,family,active,photo_url,height,weight,endurance,strength,agility,flexibility"
            )
            .execute()
            .data
            or []
        )

        rows = []
        health_rows = []

        for student in student_rows:
            # Chỉ hiện võ sinh đang hoạt động.
            if not is_active_text(student.get("active")):
                continue

            # HLV Trưởng xem toàn bộ.
            # HLV phụ trách được xem học viên có ít nhất một ngày học giao nhau.
            if not coach_can_view_student_classroom_web(
                coach_classroom,
                student.get("classroom"),
            ):
                continue

            student_data = {
                "license": str(student.get("license") or "").strip(),
                "name": str(student.get("name") or "").strip(),
                "gender": str(student.get("gender") or "").strip(),
                "birthdate": str(student.get("birthdate") or "").strip(),
                "birth_year": get_birth_year_web(student.get("birthdate")),
                "belt": str(student.get("belt") or "").strip(),
                "classroom": str(student.get("classroom") or "").strip(),
                "timeclass": str(student.get("timeclass") or "").strip(),
                "clup": str(student.get("clup") or "").strip(),
                "address": str(student.get("address") or "").strip(),
                "family": str(student.get("family") or "").strip(),
                "active": str(student.get("active") or "").strip(),
                "photo_url": str(student.get("photo_url") or "").strip(),
                "height": student.get("height"),
                "weight": student.get("weight"),
                **{key: health_book_decode(student.get(key)) for key in HEALTH_BOOK_FIELDS},
            }

            name_parts = student_data["name"].split()

            student_data["initial"] = (
                name_parts[-1][0].upper()
                if name_parts and name_parts[-1]
                else "V"
            )

            health_row = {key: student_data[key] for key in (
                "license", "name", "gender", "birthdate", "classroom", "timeclass",
                "height", "weight", *HEALTH_BOOK_FIELDS
            )}
            health_row["classroom"] = normalize_student_classroom_web(student_data["classroom"])
            health_rows.append(health_row)
            if (
                selected_timeclass != "all"
                and str(student.get("timeclass") or "").strip()
                != selected_timeclass
            ):
                continue

            rows.append(student_data)

        rows.sort(
            key=lambda item: remove_accents(
                item.get("name") or ""
            ).lower()
        )

        health_rows.sort(key=lambda item: remove_accents(item.get("name") or "").lower())

        coach_class_label = (
            "Tất cả lớp"
            if coach_classroom == "*"
            else coach_classroom
        )

        return render_template(
            "coach_students.html",
            coach=coach,
            rows=rows,
            health_rows=health_rows,
            coach_class_label=coach_class_label,
            selected_timeclass=selected_timeclass,
            active_page="coach_students"
        )

    except Exception as e:
        print("[COACH STUDENTS ERROR]", repr(e))
        flash(f"Không tải được danh sách võ sinh: {e}", "danger")

        return render_template(
            "coach_students.html",
            coach=coach,
            rows=[],
            health_rows=[],
            coach_class_label=(
                "Tất cả lớp"
                if coach_classroom == "*"
                else coach_classroom
            ),
            selected_timeclass=selected_timeclass,
            active_page="coach_students"
        )



# =========================================================
# SỬA ĐĂNG NHẬP HLV
# Trong hàm coach_login(), thay đúng dòng:
#     return redirect(url_for("coach_exam"))
# thành:
#     return redirect(url_for("coach_students"))
# =========================================================

@app.get("/coach/exam")
def coach_exam():
    coach = require_coach_login()

    if not coach:
        return redirect(url_for("coach_login"))

    now = datetime.now()

    year = request.args.get("year", str(now.year)).strip()
    quarter = request.args.get(
        "quarter",
        f"Q{(now.month - 1) // 3 + 1}"
    ).strip().upper()

    if quarter not in ["Q1", "Q2", "Q3", "Q4"]:
        quarter = f"Q{(now.month - 1) // 3 + 1}"

    rows = get_exam_list_rows_by_type_web(
        year=year,
        quarter=quarter,
        list_type="cap"
    )

    rows.sort(key=lambda r: (
        get_belt_index_web(r.get("cap_du_thi")),
        str(r.get("gender") or ""),
        str(r.get("name") or "")
    ))

    status_summary = {
        "total": len(rows),
        "Đúng": 0,
        "Sai": 0,
        "Ktra lại": 0,
        "Chưa KTra": 0,
    }

    for r in rows:
        status = str(r.get("coach_check_status") or "").strip()

        if not status:
            status = "Chưa KTra"

        if status not in status_summary:
            status_summary[status] = 0

        status_summary[status] += 1

    years = [str(y) for y in range(now.year - 2, now.year + 3)]
    quarters = ["Q1", "Q2", "Q3", "Q4"]

    return render_template(
        "coach_exam.html",
        coach=coach,
        rows=rows,
        year=year,
        quarter=quarter,
        years=years,
        quarters=quarters,
        status_summary=status_summary
    )

@app.get("/coach/dan")
def coach_dan():
    coach = require_coach_login()

    if not coach:
        return redirect(url_for("coach_login"))

    # Giờ Việt Nam, không phụ thuộc múi giờ VPS
    now = datetime.now(timezone(timedelta(hours=7)))

    # Tháng 1-2 vẫn thuộc Lần 2 của năm trước.
    default_year = now.year - 1 if now.month <= 2 else now.year
    default_round = "L1" if 3 <= now.month <= 8 else "L2"

    year = (request.args.get("year") or str(default_year)).strip()
    if not year.isdigit() or year not in [str(y) for y in range(now.year - 2, now.year + 3)]:
        year = str(default_year)

    dan_round = (
        request.args.get("quarter")
        or request.args.get("dan_round")
        or default_round
    ).strip().upper()

    dan_round_options = [
        {"value": "L1", "label": "Lần 1"},
        {"value": "L2", "label": "Lần 2"},
    ]

    if dan_round not in ("L1", "L2"):
        dan_round = default_round

    quarter_label = next(
        (
            item["label"]
            for item in dan_round_options
            if item["value"] == dan_round
        ),
        dan_round
    )

    rows = get_exam_list_rows_by_type_web(
        year=year,
        quarter=dan_round,
        list_type="dan"
    )

    rows.sort(key=lambda r: (
        get_belt_index_web(r.get("cap_du_thi")),
        str(r.get("gender") or ""),
        str(r.get("name") or "")
    ))

    status_summary = {
        "total": len(rows),
        "Đúng": 0,
        "Sai": 0,
        "Ktra lại": 0,
        "Chưa KTra": 0,
    }

    for r in rows:
        status = str(r.get("coach_check_status") or "").strip()

        if not status:
            status = "Chưa KTra"

        if status not in status_summary:
            status_summary[status] = 0

        status_summary[status] += 1

    years = [str(y) for y in range(now.year - 2, now.year + 3)]

    return render_template(
        "coach_dan.html",
        coach=coach,
        rows=rows,
        year=year,

        # Biến dùng cho coach_dan.html hiện tại
        quarter=dan_round,
        quarters=dan_round_options,
        quarter_label=quarter_label,

        # Biến dự phòng nếu sau này HTML dùng dan_round
        dan_round=dan_round,
        dan_round_options=dan_round_options,

        years=years,
        status_summary=status_summary
    )

@app.post("/coach/exam/update-status")
def coach_exam_update_status():
    coach = require_coach_login()

    if not coach:
        return jsonify({
            "ok": False,
            "message": "HLV chưa đăng nhập."
        }), 401

    data = request.get_json(silent=True) or {}

    hocphi_id = str(data.get("hocphi_id") or "").strip()
    status = str(data.get("status") or "").strip()
    note = str(data.get("note") or "").strip()

    allowed_status = ["Chưa KTra", "Đúng", "Sai", "Ktra lại"]

    if not hocphi_id:
        return jsonify({
            "ok": False,
            "message": "Thiếu ID học phí."
        }), 400

    if status not in allowed_status:
        return jsonify({
            "ok": False,
            "message": "Trạng thái không hợp lệ."
        }), 400

    try:
        payload = {
            "coach_check_status": status,
            "coach_check_note": note,
            "coach_checked_by": str(coach.get("coach_code") or ""),
            "coach_checked_by_name": str(coach.get("name") or ""),
            "coach_checked_at": datetime.now(timezone.utc).isoformat(),
        }

        supabase.table(HOCPHI_TABLE) \
            .update(payload) \
            .eq("id", hocphi_id) \
            .execute()

        return jsonify({
            "ok": True,
            "message": "Đã lưu kiểm tra HLV.",
            "status": status,
            "checked_by_name": payload["coach_checked_by_name"],
            "checked_at": payload["coach_checked_at"],
        })

    except Exception as e:
        print("[COACH EXAM UPDATE STATUS ERROR]", e)

        return jsonify({
            "ok": False,
            "message": str(e)
        }), 500

@app.get("/student-portal")
def student_portal_home():
    return redirect(url_for("student_portal_notifications"))


@app.get("/student-portal/notifications")
def student_portal_notifications():
    cleanup_old_notifications()

    student = require_student_login()
    if not student:
        return redirect(url_for("student_login"))

    notifications_rows, unread_count = get_student_notifications(student.get("license"))

    return render_template(
        "student_portal_notifications.html",
        student=student,
        notifications=notifications_rows,
        unread_count=unread_count
    )


@app.get("/student-portal/notifications/<notification_id>")
def student_portal_notification_detail(notification_id):
    cleanup_old_notifications()

    student = require_student_login()
    if not student:
        return redirect(url_for("student_login"))

    rows = safe_rows(NOTIFICATION_TABLE, "*", id=notification_id)
    notification = rows[0] if rows else None

    if not notification:
        flash("Không tìm thấy thông báo.", "danger")
        return redirect(url_for("student_portal_notifications"))

    notification["content"] = append_notification_footer(notification.get("content", ""))

    target_type = str(notification.get("target_type") or "all")
    target_license = str(notification.get("target_license") or "")

    if target_type != "all" and target_license != str(student.get("license")):
        flash("Thông báo này không thuộc tài khoản của bạn.", "danger")
        return redirect(url_for("student_portal_notifications"))

    mark_notification_read(notification_id, student.get("license"))

    notifications_rows, unread_count = get_student_notifications(student.get("license"))

    return render_template(
        "student_portal_notification_detail.html",
        student=student,
        notification=notification,
        unread_count=unread_count
    )


@app.get("/student-portal/info")
def student_portal_info():
    student = require_student_login()

    if not student:
        return redirect(
            url_for("student_login")
        )

    license_code = str(
        student.get("license") or ""
    ).strip()

    current_belt = str(
        student.get("belt") or ""
    ).strip()

    notifications_rows, unread_count = (
        get_student_notifications(
            license_code
        )
    )

    photo_url = get_student_photo_url(
        license_code
    )

    pending_avatar_request = (
        get_pending_avatar_feedback_web(
            license_code
        )
    )

    return render_template(
        "student_portal_info.html",

        student=student,
        health_labels=HEALTH_BOOK_FIELDS,
        health_results={key: health_book_decode(student.get(key)) for key in HEALTH_BOOK_FIELDS},
        unread_count=unread_count,

        photo_url=photo_url,
        photo_cache_v=int(
            datetime.now().timestamp()
        ),

        pending_avatar_request=(
            pending_avatar_request
        ),

        belt_image_url=get_belt_image_url_web(
            current_belt
        ),

        belt_cache_v=current_belt,
    )

@app.post("/student-portal/avatar/upload")
def student_avatar_upload():
    student = require_student_login()

    if not student:
        return redirect(
            url_for("student_login")
        )

    license_code = str(
        student.get("license") or ""
    ).strip()

    student_name = str(
        student.get("name") or ""
    ).strip()

    if not license_code:
        flash(
            "Không xác định được mã hội viên.",
            "danger"
        )

        return redirect(
            url_for("student_portal_info")
        )

    # Không cho gửi thêm khi đang chờ Admin xử lý.
    pending_request = (
        get_pending_avatar_feedback_web(
            license_code
        )
    )

    if pending_request:
        flash(
            "Ảnh mới đang chờ Admin phê duyệt. "
            "Học viên chưa thể gửi ảnh khác.",
            "warning"
        )

        return redirect(
            url_for("student_portal_info")
        )

    file = request.files.get("photo")

    if not file or not file.filename:
        flash(
            "Học viên chưa chọn ảnh.",
            "danger"
        )

        return redirect(
            url_for("student_portal_info")
        )

    filename = secure_filename(
        file.filename
    )

    extension = (
        filename.rsplit(".", 1)[-1].lower()
        if "." in filename
        else ""
    )

    if extension not in ALLOWED_PHOTO_EXTENSIONS:
        flash(
            "Chỉ cho phép ảnh JPG, JPEG, PNG hoặc WEBP.",
            "danger"
        )

        return redirect(
            url_for("student_portal_info")
        )

    try:
        # Hàm có sẵn sẽ chuẩn hóa ảnh thành JPG 3x4.
        content = prepare_student_photo_for_upload(
            file
        )

        # =========================================
        # KIỂM TRA ẢNH CHÍNH THỨC CÓ THẬT
        # Không chỉ dựa vào cột photo_url.
        # =========================================
        official_photo = (
            get_existing_student_official_photo_web(
                license_code
            )
        )

        has_official_photo = bool(
            official_photo.get("exists")
        )

        current_photo_url = str(
            official_photo.get("photo_url")
            or ""
        ).strip()

        # =========================================
        # CHƯA CÓ ẢNH THẬT TRONG STORAGE:
        # Đây là ảnh đầu tiên.
        # Cập nhật trực tiếp, không cần Admin duyệt.
        # =========================================
        if not has_official_photo:
            # Dọn URL cũ nếu bảng student còn URL hỏng.
            clear_broken_student_photo_url_web(
                license_code
            )

            save_student_official_photo_web(
                license_code,
                content,
            )

            flash(
                "Đã cập nhật ảnh đại diện lần đầu thành công.",
                "success"
            )

            return redirect(
                url_for("student_portal_info")
            )

        # =========================================
        # ĐÃ CÓ ẢNH:
        # Upload ảnh vào thư mục chờ duyệt.
        # =========================================
        request_code = uuid.uuid4().hex

        pending_path = (
            f"pending/"
            f"{license_code}/"
            f"{request_code}.jpg"
        )

        upload_student_photo_storage_web(
            pending_path,
            content,
        )

        pending_photo_url = (
            supabase_student_photo_public_url(
                pending_path
            )
        )

        pending_photo_url = (
            f"{pending_photo_url}"
            f"?v={int(datetime.now().timestamp())}"
        )

        payload = {
            "student_license": license_code,
            "student_name": student_name,

            "feedback_type": "avatar_change",

            "title": (
                f"Học viên {student_name} "
                f"yêu cầu đổi ảnh đại diện"
            ),

            "message": (
                "Học viên gửi yêu cầu "
                "cập nhật ảnh đại diện mới."
            ),

            "old_image_url": current_photo_url,
            "new_image_url": pending_photo_url,
            "new_image_path": pending_path,

            "status": "pending",

            "created_at": datetime.now(
                timezone.utc
            ).isoformat(),

            "updated_at": datetime.now(
                timezone.utc
            ).isoformat(),
        }

        try:
            (
                supabase.table(
                    STUDENT_FEEDBACK_TABLE
                )
                .insert(payload)
                .execute()
            )

        except Exception:
            # Nếu tạo phản hồi lỗi thì xóa ảnh chờ,
            # tránh tạo file rác trong Storage.
            delete_student_storage_files_web([
                pending_path
            ])

            raise

        flash(
            "Đã gửi ảnh mới. "
            "Ảnh hiện tại vẫn được giữ nguyên "
            "cho đến khi Admin phê duyệt.",
            "success"
        )

    except ValueError as error:
        # Ảnh không đạt yêu cầu, không phải lỗi máy chủ.
        safe_error = str(error).encode(
            "unicode_escape"
        ).decode("ascii")

        app.logger.warning(
            "Student avatar rejected: %s",
            safe_error
        )

        flash(
            f"Không cập nhật được ảnh: {error}",
            "danger"
        )

    except Exception:
        app.logger.exception(
            "Student avatar upload failed"
        )

        flash(
            "Không thể cập nhật ảnh lúc này. "
            "Vui lòng thử lại.",
            "danger"
        )

    return redirect(
        url_for("student_portal_info")
    )

@app.template_filter("feedback_datetime_vn")
def feedback_datetime_vn(value):
    raw = str(value or "").strip()
    if not raw:
        return "—"
    try:
        dt = datetime.fromisoformat(raw.replace("Z", "+00:00"))
        if dt.tzinfo is not None:
            dt = dt.astimezone(timezone(timedelta(hours=7)))
        return dt.strftime("%d/%m/%Y %H:%M")
    except (ValueError, TypeError):
        return raw


@app.get("/feedback/pending-count")
def admin_feedback_pending_count():
    """Count outstanding messages from both inbox sources; admin only."""
    if not is_admin_logged_in():
        return jsonify(ok=False), 403, {"Cache-Control": "no-store, private"}
    try:
        avatar_result = (supabase.table(STUDENT_FEEDBACK_TABLE)
                         .select("id", count="exact").eq("status", "pending")
                         .limit(1).execute())
        if avatar_result.count is None:
            raise RuntimeError("Missing feedback count")
        return_count = app.extensions["attendance_return_feedback_count"]()
        return jsonify(ok=True, count=int(avatar_result.count) + return_count), 200, {
            "Cache-Control": "no-store, private"
        }
    except Exception as exc:
        app.logger.warning("Cannot count pending feedback (%s)", type(exc).__name__)
        return jsonify(ok=False), 503, {"Cache-Control": "no-store, private"}


@app.get("/feedback")
def admin_feedback():
    try:
        feedback_rows = (
            supabase.table(
                STUDENT_FEEDBACK_TABLE
            )
            .select("*")
            .eq("status", "pending")
            .order("created_at", desc=True)
            .execute()
            .data
            or []
        )

    except Exception as error:
        print(
            "[ADMIN FEEDBACK LIST ERROR]",
            repr(error)
        )

        feedback_rows = []

        flash(
            f"Không đọc được phản hồi: {error}",
            "danger"
        )

    try:
        feedback_rows.extend(app.extensions["attendance_return_feedback_reader"]())
        feedback_rows.sort(key=lambda item: str(item.get("created_at") or ""), reverse=True)
    except Exception:
        app.logger.warning("Cannot load attendance return feedback")
        flash("Chưa tải được phản hồi võ sinh quay lại. Kiểm tra SQL attendance_return.sql.", "warning")

    selected_id = str(
        request.args.get("feedback_id")
        or ""
    ).strip()

    selected_feedback = None

    if selected_id:
        selected_feedback = next(
            (
                item
                for item in feedback_rows
                if str(
                    item.get("id") or ""
                ) == selected_id
            ),
            None
        )

    if (
        not selected_feedback
        and feedback_rows
    ):
        selected_feedback = feedback_rows[0]

    return render_template(
        "feedback.html",
        feedback_rows=feedback_rows,
        selected_feedback=selected_feedback,
        return_feedback_csrf=session.setdefault("return_feedback_csrf", uuid.uuid4().hex),
    )

@app.post("/feedback/<feedback_id>/approve")
def admin_feedback_approve(feedback_id):
    try:
        rows = (
            supabase.table(
                STUDENT_FEEDBACK_TABLE
            )
            .select("*")
            .eq("id", feedback_id)
            .eq("status", "pending")
            .limit(1)
            .execute()
            .data
            or []
        )

        if not rows:
            flash(
                "Phản hồi không còn tồn tại "
                "hoặc đã được xử lý.",
                "warning"
            )

            return redirect(
                url_for("admin_feedback")
            )

        feedback = rows[0]

        if (
            feedback.get("feedback_type")
            != "avatar_change"
        ):
            flash(
                "Loại phản hồi này chưa hỗ trợ phê duyệt.",
                "danger"
            )

            return redirect(
                url_for(
                    "admin_feedback",
                    feedback_id=feedback_id
                )
            )

        license_code = str(
            feedback.get("student_license")
            or ""
        ).strip()

        pending_path = str(
            feedback.get("new_image_path")
            or ""
        ).strip()

        if not license_code or not pending_path:
            raise ValueError(
                "Phản hồi thiếu mã hội viên "
                "hoặc đường dẫn ảnh chờ."
            )

        pending_content = (
            supabase.storage
            .from_(STUDENT_PHOTO_BUCKET)
            .download(pending_path)
        )

        if not pending_content:
            raise FileNotFoundError(
                "Không tìm thấy ảnh mới "
                "trong Storage."
            )

        # Đưa ảnh chờ thành ảnh chính thức.
        save_student_official_photo_web(
            license_code,
            pending_content,
        )

        # Xóa ảnh tạm.
        delete_student_storage_files_web([
            pending_path
        ])

        # Duyệt xong thì xóa phản hồi.
        (
            supabase.table(
                STUDENT_FEEDBACK_TABLE
            )
            .delete()
            .eq("id", feedback_id)
            .execute()
        )

        flash(
            "Đã phê duyệt và cập nhật "
            "ảnh đại diện mới.",
            "success"
        )

    except Exception as error:
        print(
            "[ADMIN APPROVE AVATAR ERROR]",
            repr(error)
        )

        flash(
            f"Không phê duyệt được ảnh: {error}",
            "danger"
        )

    return redirect(
        url_for("admin_feedback")
    )

@app.post("/feedback/<feedback_id>/reject")
def admin_feedback_reject(feedback_id):
    try:
        rows = (
            supabase.table(
                STUDENT_FEEDBACK_TABLE
            )
            .select("*")
            .eq("id", feedback_id)
            .eq("status", "pending")
            .limit(1)
            .execute()
            .data
            or []
        )

        if not rows:
            flash(
                "Phản hồi không còn tồn tại "
                "hoặc đã được xử lý.",
                "warning"
            )

            return redirect(
                url_for("admin_feedback")
            )

        feedback = rows[0]

        pending_path = str(
            feedback.get("new_image_path")
            or ""
        ).strip()

        if pending_path:
            delete_student_storage_files_web([
                pending_path
            ])

        (
            supabase.table(
                STUDENT_FEEDBACK_TABLE
            )
            .delete()
            .eq("id", feedback_id)
            .execute()
        )

        flash(
            "Đã không phê duyệt ảnh mới. "
            "Ảnh hiện tại của học viên được giữ nguyên.",
            "success"
        )

    except Exception as error:
        print(
            "[ADMIN REJECT AVATAR ERROR]",
            repr(error)
        )

        flash(
            f"Không xử lý được phản hồi: {error}",
            "danger"
        )

    return redirect(
        url_for("admin_feedback")
    )

@app.get("/student-portal/club-info")
def student_portal_club_info():
    student = require_student_login()
    if not student:
        return redirect(url_for("student_login"))

    license_code = student.get("license")
    notifications_rows, unread_count = get_student_notifications(license_code)

    settings = load_app_settings()
    club_info = settings.get("club_info", DEFAULT_APP_SETTINGS.get("club_info", {}))

    return render_template(
        "student_portal_club_info.html",
        student=student,
        unread_count=unread_count,
        club_info=club_info
    )

@app.get("/student-portal/fees")
def student_portal_fees():
    student = require_student_login()
    if not student:
        return redirect(url_for("student_login"))

    license_code = student.get("license")

    fees = safe_rows(HOCPHI_TABLE, "*", ma_hv=license_code)
    fees.sort(key=lambda r: str(r.get("thoi_gian") or ""), reverse=True)

    def is_exam_fee_row(f):
        title = str(f.get("thang_dong_phi") or "").lower()
        ma_quy = str(f.get("ma_quy") or "").strip()

        return bool(
            ma_quy
            or "thi cấp" in title
            or "thi đẳng" in title
        )


    def format_month_code_for_portal(raw):
        raw = str(raw or "").strip()

        if not raw:
            return "Chưa có"

        # Nếu có nhiều tháng: 062026 - 072026
        first_code = raw.split("-")[0].strip()

        if re.fullmatch(r"\d{6}", first_code):
            return f"{first_code[:2]}/{first_code[2:]}"

        return raw


    def format_exam_code_for_portal(f):
        ma_quy = str(f.get("ma_quy") or "").strip()
        title = str(f.get("thang_dong_phi") or "").strip()

        if title:
            return title.replace("Thi cấp quý ", "Q").replace("-2026", "/2026")

        if ma_quy:
            return format_ma_quy_label_web(ma_quy)

        return "Chưa có"


    # ==========================================
    # PHÂN LOẠI HỌC PHÍ
    # Hóa đơn Học phí + Thi cấp vẫn tính học phí
    # ==========================================
    def is_tuition_fee_row(f):
        title = str(
            f.get("thang_dong_phi") or ""
        ).lower()

        return "học phí" in title


    tuition_fees = [
        f for f in fees
        if is_tuition_fee_row(f)
    ]

    exam_fees = [
        f for f in fees
        if is_exam_fee_row(f)
    ]


    latest_tuition_text = "Chưa có"

    # ==========================================
    # KỲ THI GẦN NHẤT
    # LẤY TỪ BẢNG KẾT QUẢ, KHÔNG LẤY TỪ HỌC PHÍ
    # ==========================================
    latest_exam_text = "Chưa thi"

    if tuition_fees:
        latest_tuition_text = format_month_code_for_portal(
            tuition_fees[0].get("ma_thang")
            or tuition_fees[0].get("thang_dong_phi")
        )


    # ==========================================
    # LẤY TOÀN BỘ KẾT QUẢ CỦA ĐÚNG MÃ HỘI VIÊN
    # ==========================================
    student_results = safe_rows(
        KETQUA_TABLE,
        "*",
        ma_hv=license_code
    )


    # ==========================================
    # CHỈ LẤY KẾT QUẢ THI CẤP Q1-Q4
    # Không lấy thi đẳng L1/L2/MN/MT/MB/QG
    # ==========================================
    cap_results = []

    for result in student_results:

        ky_thi = str(
            result.get("ky_thi") or ""
        ).strip()

        year_result, period_result = (
            parse_result_ky_thi_web(ky_thi)
        )

        if period_result in [
            "Q1",
            "Q2",
            "Q3",
            "Q4"
        ]:
            cap_results.append(result)


    # ==========================================
    # SẮP XẾP KỲ MỚI NHẤT LÊN ĐẦU
    # ==========================================
    cap_results.sort(
        key=result_sort_key_web,
        reverse=True
    )


    # ==========================================
    # CÓ KẾT QUẢ = ĐÃ THI
    # Kể cả Đạt / Không đạt / Vắng
    # ==========================================
    if cap_results:

        latest_result = cap_results[0]

        latest_ky_thi = str(
            latest_result.get("ky_thi") or ""
        ).strip()

        latest_year, latest_period = (
            parse_result_ky_thi_web(
                latest_ky_thi
            )
        )

        if latest_year and latest_period:
            latest_exam_text = (
                f"{latest_period}/{latest_year}"
            )


    tuition_count = len(tuition_fees)

    # Số lần thi thật sự cũng lấy từ bảng kết quả
    exam_count = len(cap_results)

    
    # =========================
    # NHẮC HẠN ĐÓNG HỌC PHÍ
    # Quy tắc:
    # - Nếu đã đóng tháng hiện tại: báo đã đóng.
    # - Nếu có đóng tháng trước: lấy ngày đóng tháng trước làm hạn tháng này.
    # - Nếu không có tháng trước: xem là võ sinh vãng lai / chưa có dữ liệu liên tiếp.
    # =========================
    today = date.today()
    current_code = f"{today.month:02d}{today.year}"

    if today.month == 1:
        prev_month = 12
        prev_year = today.year - 1
    else:
        prev_month = today.month - 1
        prev_year = today.year

    prev_code = f"{prev_month:02d}{prev_year}"

    fee_due_info = {
        "status": "casual",
        "status_class": "fee-due-casual",
        "title": "Chưa có dữ liệu tháng trước",
        "main": "Võ sinh tạm ngưng tập",
        "sub": "Nhanh chóng đóng phí để tiếp tục tập luyện nhé.",
        "paid_date": "—",
        "due_date": "—",
        "days_text": "—",
    }

    current_month_fees = []
    prev_month_fees = []

    for f in fees:
        ma_thang = str(f.get("ma_thang") or "")

        if current_code in ma_thang:
            current_month_fees.append(f)

        if prev_code in ma_thang:
            prev_month_fees.append(f)

    def parse_fee_dt(raw):
        try:
            return datetime.fromisoformat(str(raw or "").replace("Z", "+00:00"))
        except:
            return None

    if current_month_fees:
        latest_current = current_month_fees[0]
        paid_dt = parse_fee_dt(latest_current.get("thoi_gian"))

        fee_due_info = {
            "status": "paid",
            "status_class": "fee-due-green",
            "title": "Đã đóng tháng này",
            "main": "Học phí tháng hiện tại đã hoàn tất",
            "sub": "Cảm ơn phụ huynh và võ sinh đã đồng hành cùng CLB.",
            "paid_date": paid_dt.strftime("%d/%m/%Y") if paid_dt else "—",
            "due_date": "Đã đóng",
            "days_text": "Đã hoàn tất",
        }

    elif prev_month_fees:
        latest_prev = prev_month_fees[0]
        paid_dt = parse_fee_dt(latest_prev.get("thoi_gian"))

        if paid_dt:
            last_day = calendar.monthrange(today.year, today.month)[1]
            due_day = min(paid_dt.day, last_day)
            due_date = date(today.year, today.month, due_day)

            days_left = (due_date - today).days

            if days_left >= 8:
                status_class = "fee-due-green"
                title = "Chưa đến hạn"
                days_text = f"Còn {days_left} ngày"
                sub = "Học phí vẫn còn hạn."

            elif 4 <= days_left <= 7:
                status_class = "fee-due-yellow"
                title = "Gần đến hạn"
                days_text = f"Còn {days_left} ngày"
                sub = "Sắp đến hạn đóng học phí, phụ huynh/võ sinh lưu ý giúp CLB."

            elif 0 <= days_left <= 3:
                status_class = "fee-due-orange"
                title = "Sắp đến hạn"
                days_text = f"Còn {days_left} ngày"
                sub = "Phụ huynh/võ sinh vui lòng chuẩn bị đóng phí để không gián đoạn tập luyện."

            else:
                status_class = "fee-due-red"
                title = "Quá hạn"
                days_text = f"Quá hạn {abs(days_left)} ngày"
                sub = "Phụ huynh/võ sinh nhanh chóng đóng phí để tiếp tục tập luyện nhé."

            fee_due_info = {
                "status": "normal",
                "status_class": status_class,
                "title": title,
                "main": days_text,
                "sub": sub,
                "paid_date": paid_dt.strftime("%d/%m/%Y"),
                "due_date": due_date.strftime("%d/%m/%Y"),
                "days_text": days_text,
            }

    notifications_rows, unread_count = get_student_notifications(license_code)

    payment_info = get_payment_settings()

    payment_transfer_note = build_transfer_note(
        payment_info.get("transfer_note", "{student_name}"),
        student
    )

    payment_qr_url = build_vietqr_url(payment_info, student)

    return render_template(
        "student_portal_fees.html",
        student=student,
        fees=fees,
        payment_info=payment_info,
        payment_qr_url=payment_qr_url,
        payment_transfer_note=payment_transfer_note,
        fee_due_info=fee_due_info,
        latest_tuition_text=latest_tuition_text,
        latest_exam_text=latest_exam_text,
        tuition_count=tuition_count,
        exam_count=exam_count
    )

def format_ma_quy_label_web(ma_quy):
    """
    Q22026 -> Quý 2 - 2026
    Q2-2026 -> Quý 2 - 2026
    2026-Q2 -> Quý 2 - 2026
    """
    s = str(ma_quy or "").strip().upper()

    if not s:
        return "Sẽ bổ sung"

    m = re.search(r"Q([1-4])\D*(20\d{2})", s)
    if m:
        return f"Quý {m.group(1)} - {m.group(2)}"

    m = re.search(r"(20\d{2})\D*Q([1-4])", s)
    if m:
        return f"Quý {m.group(2)} - {m.group(1)}"

    return s


def ma_quy_to_ky_thi_web(ma_quy):
    """
    Q22026 -> 2026-Q2
    Q2-2026 -> 2026-Q2
    2026-Q2 -> 2026-Q2
    """
    s = str(ma_quy or "").strip().upper()

    if not s:
        return ""

    m = re.search(r"Q([1-4])\D*(20\d{2})", s)
    if m:
        return f"{m.group(2)}-Q{m.group(1)}"

    m = re.search(r"(20\d{2})\D*Q([1-4])", s)
    if m:
        return f"{m.group(1)}-Q{m.group(2)}"

    return s


@app.get("/student-portal/exams")
def student_portal_exams():
    student = require_student_login()
    if not student:
        return redirect(url_for("student_login"))

    license_code = student.get("license")

    # =========================
    # KẾT QUẢ ĐÃ THI
    # =========================
    results = safe_rows(KETQUA_TABLE, "*", ma_hv=license_code)
    results.sort(key=lambda r: parse_ky_thi_web(r.get("ky_thi")), reverse=True)

    for r in results:
        ky = str(r.get("ky_thi") or "").strip()
        info = get_exam_info_web(ky)

        judges = info.get("judges", []) if info else []
        judge_names = []

        for j in judges:
            if not isinstance(j, dict):
                continue

            name = str(j.get("name") or "").strip()
            active = str(j.get("active") or "on").strip().lower()

            if name:
                status = "ON" if active == "on" else "OFF"
                judge_names.append(f"{name} ({status})")

        r["exam_date_text"] = info.get("exam_date") or "Sẽ bổ sung"
        r["exam_time_text"] = info.get("exam_time") or "Sẽ bổ sung"
        r["venue_text"] = info.get("venue") or "Sẽ bổ sung"

        supervisor_name = info.get("supervisor_name") or ""
        supervisor_active = str(info.get("supervisor_active") or "on").lower()
        supervisor_status = "ON" if supervisor_active == "on" else "OFF"

        r["supervisor_text"] = (
            f"{supervisor_name} ({supervisor_status})"
            if supervisor_name else "Sẽ bổ sung"
        )

        r["judges_text"] = " | ".join(judge_names) if judge_names else "Sẽ bổ sung"

    result_ky_set = {
        str(r.get("ky_thi") or "").strip().upper()
        for r in results
        if str(r.get("ky_thi") or "").strip()
    }

    # =========================
    # TÍNH CẤP DỰ THI TIẾP THEO CHO HỌC VIÊN
    # Logic đúng:
    # - Nếu kết quả mới nhất Đạt: cấp tiếp theo = cấp kế tiếp của cấp đã đạt
    # - Nếu Không đạt hoặc Vắng: thi lại đúng cấp đó
    # - Nếu chưa có kết quả: lấy cấp hiện tại trong student để tính cấp tiếp theo
    # =========================
    current_belt = normalize_belt_name_web(student.get("belt"))
    next_belt = get_next_belt_web(current_belt)

    latest_result = results[0] if results else None

    if latest_result:
        latest_exam_belt = normalize_belt_name_web(latest_result.get("cap_dai_thi"))
        latest_exam_result = str(latest_result.get("ket_qua") or "").strip()

        if latest_exam_result == "Đạt":
            next_belt = get_next_belt_web(latest_exam_belt)

        elif latest_exam_result in ["Không đạt", "Vắng"]:
            next_belt = latest_exam_belt

    fee_rows = safe_rows(HOCPHI_TABLE, "*", ma_hv=license_code)

    exam_fee_rows = []

    for f in fee_rows:
        ma_quy = str(f.get("ma_quy") or "").strip()

        if not ma_quy:
            continue

        ky_thi = ma_quy_to_ky_thi_web(ma_quy)

        if not ky_thi:
            continue

        exam_fee_rows.append({
            "raw": f,
            "ma_quy": ma_quy,
            "ky_thi": ky_thi,
            "label": format_ma_quy_label_web(ma_quy),
            "order": parse_ky_thi_web(ky_thi),
            "thoi_gian": str(f.get("thoi_gian") or "")
        })

    # Lấy kỳ thi đã đăng ký mới nhất
    exam_fee_rows.sort(
        key=lambda x: (
            int(x.get("order") or 0),
            str(x.get("thoi_gian") or "")
        ),
        reverse=True
    )

    selected_exam_row = exam_fee_rows[0] if exam_fee_rows else None

    not_registered_text = "Chưa đăng ký kỳ mới"

    if selected_exam_row:
        next_ky_thi = selected_exam_row["ky_thi"]
        next_quarter = selected_exam_row["label"]

        # Kiểm tra kỳ đăng ký mới nhất đã có kết quả chưa
        matched_result = None

        for r in results:
            if str(r.get("ky_thi") or "").strip().upper() == next_ky_thi.upper():
                matched_result = r
                break

        if matched_result:
            # Nếu kỳ đã có kết quả rồi thì không xem là kỳ sắp thi nữa.
            # Chuyển sang hiển thị cấp tiếp theo sau kết quả.
            next_status = "Chưa đăng ký kỳ mới"
            next_quarter = not_registered_text
            next_ky_thi = ""
            next_belt_display = next_belt
        else:
            # Nếu đã đóng phí kỳ mới nhưng chưa có kết quả thì đây là kỳ sắp thi.
            next_status = "Đã đăng ký thi"
            next_belt_display = next_belt

    else:
        next_ky_thi = ""
        next_quarter = not_registered_text
        next_status = not_registered_text
        next_belt_display = next_belt

    next_exam_info = get_exam_info_web(next_ky_thi) if next_ky_thi else {}

    next_exam_info = get_exam_info_web(next_ky_thi) if next_ky_thi else {}

    next_judges = next_exam_info.get("judges", []) if next_exam_info else []
    next_judge_names = []

    for j in next_judges:
        if not isinstance(j, dict):
            continue

        name = str(j.get("name") or "").strip()
        active = str(j.get("active") or "on").lower().strip()

        if name:
            status = "ON" if active == "on" else "OFF"
            next_judge_names.append(f"{name} ({status})")

    next_supervisor_name = next_exam_info.get("supervisor_name") or ""
    next_supervisor_active = str(next_exam_info.get("supervisor_active") or "on").lower().strip()
    next_supervisor_status = "ON" if next_supervisor_active == "on" else "OFF"

    next_exam = {
        "cap_du_thi": next_belt_display,
        "status": next_status,
        "quarter": next_quarter,
        "exam_date": next_exam_info.get("exam_date") or not_registered_text,
        "exam_time": next_exam_info.get("exam_time") or not_registered_text,
        "venue": next_exam_info.get("venue") or not_registered_text,
        "supervisor": (
            f"{next_supervisor_name} ({next_supervisor_status})"
            if next_supervisor_name else not_registered_text
        ),
        "judges": " | ".join(next_judge_names) if next_judge_names else not_registered_text,
    }

    notifications_rows, unread_count = get_student_notifications(license_code)

    return render_template(
        "student_portal_exams.html",
        student=student,
        results=results,
        next_exam=next_exam,
        unread_count=unread_count
    )

@app.get("/student-portal/activities")
def student_portal_activities():
    student = require_student_login()
    if not student:
        return redirect(url_for("student_login"))

    license_code = student.get("license")

    activities = safe_rows(HOATDONG_TABLE, "*", ma_hv=license_code)
    activities.sort(key=lambda r: str(r.get("thoi_gian") or ""), reverse=True)

    notifications_rows, unread_count = get_student_notifications(license_code)

    return render_template(
        "student_portal_activities.html",
        student=student,
        activities=activities,
        unread_count=unread_count
    )


@app.route("/student-portal/settings", methods=["GET", "POST"])
def student_portal_settings():
    student = require_student_login()

    if not student:
        return redirect(url_for("student_login"))

    license_code = str(student.get("license") or "").strip()

    if request.method == "POST":
        old_password = request.form.get(
            "old_password",
            ""
        ).strip()

        new_password = request.form.get(
            "new_password",
            ""
        ).strip()

        confirm_password = request.form.get(
            "confirm_password",
            ""
        ).strip()

        if not old_password:
            flash("Ken chưa nhập mật khẩu cũ.", "danger")
            return redirect(
                url_for("student_portal_settings")
            )

        if not new_password:
            flash("Ken chưa nhập mật khẩu mới.", "danger")
            return redirect(
                url_for("student_portal_settings")
            )

        if not confirm_password:
            flash(
                "Ken chưa xác nhận mật khẩu mới.",
                "danger"
            )
            return redirect(
                url_for("student_portal_settings")
            )

        password_hash = str(
            student.get("portal_password_hash") or ""
        ).strip()

        if (
            not password_hash
            or not check_password_hash(
                password_hash,
                old_password
            )
        ):
            flash("Mật khẩu cũ không đúng.", "danger")
            return redirect(
                url_for("student_portal_settings")
            )

        if new_password != confirm_password:
            flash(
                "Xác nhận mật khẩu mới không khớp.",
                "danger"
            )
            return redirect(
                url_for("student_portal_settings")
            )

        if new_password == old_password:
            flash(
                "Mật khẩu mới phải khác mật khẩu cũ.",
                "danger"
            )
            return redirect(
                url_for("student_portal_settings")
            )

        supabase.table(STUDENT_TABLE) \
            .update({
                "portal_password_hash": generate_password_hash(
                    new_password
                )
            }) \
            .eq("license", license_code) \
            .execute()

        flash(
            "Đã đổi mật khẩu thành công.",
            "success"
        )

        return redirect(
            url_for("student_portal_settings")
        )

    notifications_rows, unread_count = (
        get_student_notifications(license_code)
    )

    return render_template(
        "student_portal_settings.html",
        student=student,
        unread_count=unread_count
    )

# =========================================================
# BÁO CÁO - CHẤM CÔNG HLV
# THAY TOÀN BỘ KHỐI BÁO CÁO CŨ BẰNG KHỐI NÀY
# =========================================================

REPORT_CLASS_GROUPS = {
    "all": {
        "title": "Tất cả",
        "setup_group": "",
        "weekdays": {},
    },

    "246": {
        "title": "Thứ 2 - 4 - 6",
        "setup_group": "246",
        "weekdays": {
            0: "Thứ 2",
            2: "Thứ 4",
            4: "Thứ 6",
        },
    },

    "357": {
        "title": "Thứ 3 - 5 - 7",
        "setup_group": "357",
        "weekdays": {
            1: "Thứ 3",
            3: "Thứ 5",
            5: "Thứ 7",
        },
    },

    "weekend": {
        "title": "Thứ 7 & Chủ nhật",
        "setup_group": "weekend",
        "weekdays": {
            5: "Thứ 7",
            6: "Chủ nhật",
        },
    },
}


def get_report_class_group_web(raw_value):
    value = str(raw_value or "all").strip().lower()

    if value not in REPORT_CLASS_GROUPS:
        return "all"

    return value


def get_report_coaches_web(class_group):
    """
    Lấy HLV từ phần Setup.

    all:
    - Lấy đủ nhóm 246, 357 và weekend.

    Các nhóm riêng:
    - Chỉ lấy đúng nhóm đang chọn.
    """
    class_group = get_report_class_group_web(
        class_group
    )

    settings = load_app_settings()

    source_coaches = (
        settings.get("club_info", {})
        .get("coaches", [])
        or []
    )

    if class_group == "all":
        allowed_setup_groups = {
            "246",
            "357",
            "weekend",
        }
    else:
        allowed_setup_groups = {
            REPORT_CLASS_GROUPS[
                class_group
            ]["setup_group"]
        }

    coaches = []
    seen_keys = set()

    for item in source_coaches:
        setup_group = str(
            item.get("group") or ""
        ).strip()

        if setup_group not in allowed_setup_groups:
            continue

        name = str(
            item.get("name") or ""
        ).strip()

        role = str(
            item.get("role") or "HLV"
        ).strip() or "HLV"

        if not name:
            continue

        actual_class_group = (
            "weekend"
            if setup_group == "weekend"
            else setup_group
        )

        unique_key = (
            remove_accents(name).strip().lower(),
            actual_class_group,
        )

        if unique_key in seen_keys:
            continue

        seen_keys.add(unique_key)

        coaches.append({
            "name": name,
            "role": role,
            "class_group": actual_class_group,
            "class_title": (
                REPORT_CLASS_GROUPS[
                    actual_class_group
                ]["title"]
            ),
        })

    group_order = {
        "246": 1,
        "357": 2,
        "weekend": 3,
    }

    coaches.sort(
        key=lambda item: (
            group_order.get(
                item["class_group"],
                99,
            ),
            remove_accents(
                item["name"]
            ).lower(),
        )
    )

    return coaches


def get_report_teaching_days_web(
    year,
    month,
    class_group,
):
    """
    Nhóm riêng:
    - Chỉ tạo ngày thuộc lịch của nhóm.

    Tất cả:
    - Hiện toàn bộ ngày trong tháng.
    - Từng HLV chỉ có checkbox tại ngày thuộc lịch của mình.
    """
    class_group = get_report_class_group_web(
        class_group
    )

    last_day = calendar.monthrange(
        year,
        month,
    )[1]

    weekday_names = {
        0: "Thứ 2",
        1: "Thứ 3",
        2: "Thứ 4",
        3: "Thứ 5",
        4: "Thứ 6",
        5: "Thứ 7",
        6: "Chủ nhật",
    }

    result = []

    for day_number in range(
        1,
        last_day + 1,
    ):
        current_date = date(
            year,
            month,
            day_number,
        )

        weekday = current_date.weekday()

        if class_group != "all":
            allowed_weekdays = (
                REPORT_CLASS_GROUPS[
                    class_group
                ]["weekdays"]
            )

            if weekday not in allowed_weekdays:
                continue

        result.append({
            "day": day_number,
            "iso": current_date.isoformat(),
            "weekday": weekday,
            "weekday_label": (
                weekday_names[weekday]
            ),
        })

    return result


def get_valid_days_for_group_web(
    year,
    month,
    class_group,
):
    """
    Trả về tập hợp số ngày đúng lịch của một nhóm.
    """
    class_group = get_report_class_group_web(
        class_group
    )

    if class_group == "all":
        return set()

    allowed_weekdays = (
        REPORT_CLASS_GROUPS[
            class_group
        ]["weekdays"]
    )

    last_day = calendar.monthrange(
        year,
        month,
    )[1]

    result = set()

    for day_number in range(
        1,
        last_day + 1,
    ):
        current_date = date(
            year,
            month,
            day_number,
        )

        if (
            current_date.weekday()
            in allowed_weekdays
        ):
            result.add(day_number)

    return result


def normalize_attendance_days_web(value):
    if value is None:
        return []

    if isinstance(value, list):
        source = value

    elif isinstance(value, tuple):
        source = list(value)

    elif isinstance(value, str):
        text = value.strip().strip(
            "{}[]"
        )

        if not text:
            return []

        source = [
            item.strip()
            for item in text.split(",")
        ]

    else:
        source = []

    result = []

    for item in source:
        try:
            day_number = int(item)
        except Exception:
            continue

        if (
            1 <= day_number <= 31
            and day_number not in result
        ):
            result.append(day_number)

    result.sort()
    return result


def get_month_first_date_web(
    year,
    month,
):
    return date(
        year,
        month,
        1,
    ).isoformat()


def ensure_report_month_rows_web(
    year,
    month,
    coaches,
):
    """
    Tạo một dòng theo tháng cho từng HLV.

    Mặc định:
    - Toàn bộ ngày đúng lịch của HLV đều có mặt.
    """
    attendance_month = (
        get_month_first_date_web(
            year,
            month,
        )
    )

    class_groups = sorted({
        coach["class_group"]
        for coach in coaches
    })

    existing_rows = []

    for group_code in class_groups:
        rows = (
            supabase.table(
                COACH_ATTENDANCE_TABLE
            )
            .select(
                "id,coach_name,coach_role,"
                "class_group,attendance_month,"
                "attendance_days"
            )
            .eq(
                "class_group",
                group_code,
            )
            .eq(
                "attendance_month",
                attendance_month,
            )
            .execute().data
            or []
        )

        existing_rows.extend(rows)

    existing_map = {
        (
            str(
                row.get("coach_name")
                or ""
            ).strip(),
            str(
                row.get("class_group")
                or ""
            ).strip(),
        ): row
        for row in existing_rows
    }

    new_rows = []

    for coach in coaches:
        key = (
            coach["name"],
            coach["class_group"],
        )

        if key in existing_map:
            continue

        default_days = sorted(
            get_valid_days_for_group_web(
                year,
                month,
                coach["class_group"],
            )
        )

        new_rows.append({
            "coach_name": coach["name"],
            "coach_role": coach["role"],
            "class_group": (
                coach["class_group"]
            ),
            "attendance_month": (
                attendance_month
            ),
            "attendance_days": (
                default_days
            ),
            "updated_by": str(
                session.get(
                    "admin_username"
                )
                or "Admin"
            ),
            "created_at": (
                datetime.now(
                    timezone.utc
                ).isoformat()
            ),
            "updated_at": (
                datetime.now(
                    timezone.utc
                ).isoformat()
            ),
        })

    if new_rows:
        (
            supabase.table(
                COACH_ATTENDANCE_TABLE
            )
            .insert(new_rows)
            .execute()
        )

        existing_rows.extend(new_rows)

    return existing_rows


def build_report_attendance_context_web(
    year,
    month,
    class_group,
):
    class_group = get_report_class_group_web(
        class_group
    )

    coaches = get_report_coaches_web(
        class_group
    )

    display_days = (
        get_report_teaching_days_web(
            year,
            month,
            class_group,
        )
    )

    attendance_rows = (
        ensure_report_month_rows_web(
            year,
            month,
            coaches,
        )
    )

    attendance_by_key = {}

    for row in attendance_rows:
        row_key = (
            str(
                row.get("coach_name")
                or ""
            ).strip(),
            str(
                row.get("class_group")
                or ""
            ).strip(),
        )

        attendance_by_key[row_key] = set(
            normalize_attendance_days_web(
                row.get(
                    "attendance_days"
                )
            )
        )

    attendance_map = {}
    applicable_map = {}
    coach_totals = {}

    for coach in coaches:
        coach_key = (
            coach["name"],
            coach["class_group"],
        )

        checked_days = (
            attendance_by_key.get(
                coach_key,
                set(),
            )
        )

        valid_days = (
            get_valid_days_for_group_web(
                year,
                month,
                coach["class_group"],
            )
        )

        coach_totals[
            (
                f"{coach['name']}|"
                f"{coach['class_group']}"
            )
        ] = len(
            checked_days & valid_days
        )

        for day_item in display_days:
            day_number = int(
                day_item["day"]
            )

            map_key = (
                f"{coach['name']}|"
                f"{coach['class_group']}|"
                f"{day_number}"
            )

            applicable_map[
                map_key
            ] = day_number in valid_days

            attendance_map[
                map_key
            ] = (
                day_number in checked_days
            )

    if class_group == "all":
        class_title = "Tất cả lịch dạy"
    else:
        class_title = (
            REPORT_CLASS_GROUPS[
                class_group
            ]["title"]
        )

    return {
        "class_group": class_group,
        "class_title": class_title,
        "coaches": coaches,
        "teaching_days": display_days,
        "attendance_map": attendance_map,
        "applicable_map": applicable_map,
        "coach_totals": coach_totals,
        "checked_count": sum(
            coach_totals.values()
        ),
    }




@app.post(
    "/reports/attendance/save"
)
def reports_attendance_save():
    payload = request.get_json(
        silent=True
    ) or {}

    coach_name = str(
        payload.get("coach_name")
        or ""
    ).strip()

    coach_role = str(
        payload.get("coach_role")
        or "HLV"
    ).strip() or "HLV"

    class_group = (
        get_report_class_group_web(
            payload.get(
                "class_group"
            )
        )
    )

    if class_group == "all":
        return jsonify({
            "ok": False,
            "message": (
                "Không thể lưu bằng "
                "mã nhóm Tất cả."
            ),
        }), 400

    try:
        year = int(
            payload.get("year")
        )

        month = int(
            payload.get("month")
        )

        day_number = int(
            payload.get("day")
        )

    except Exception:
        return jsonify({
            "ok": False,
            "message": (
                "Tháng hoặc ngày "
                "không hợp lệ."
            ),
        }), 400

    valid_days = (
        get_valid_days_for_group_web(
            year,
            month,
            class_group,
        )
    )

    if day_number not in valid_days:
        return jsonify({
            "ok": False,
            "message": (
                "Ngày này không thuộc "
                "lịch dạy của HLV."
            ),
        }), 400

    attendance_month = (
        get_month_first_date_web(
            year,
            month,
        )
    )

    is_present = (
        payload.get(
            "is_present"
        ) is True
    )

    try:
        rows = (
            supabase.table(
                COACH_ATTENDANCE_TABLE
            )
            .select(
                "id,attendance_days"
            )
            .eq(
                "coach_name",
                coach_name,
            )
            .eq(
                "class_group",
                class_group,
            )
            .eq(
                "attendance_month",
                attendance_month,
            )
            .limit(1)
            .execute().data
            or []
        )

        if rows:
            row_id = rows[0]["id"]

            attendance_days = set(
                normalize_attendance_days_web(
                    rows[0].get(
                        "attendance_days"
                    )
                )
            )

        else:
            row_id = None
            attendance_days = set(
                valid_days
            )

        if is_present:
            attendance_days.add(
                day_number
            )
        else:
            attendance_days.discard(
                day_number
            )

        save_data = {
            "coach_name": coach_name,
            "coach_role": coach_role,
            "class_group": class_group,
            "attendance_month": (
                attendance_month
            ),
            "attendance_days": sorted(
                attendance_days
            ),
            "updated_by": str(
                session.get(
                    "admin_username"
                )
                or "Admin"
            ),
            "updated_at": (
                datetime.now(
                    timezone.utc
                ).isoformat()
            ),
        }

        if row_id:
            (
                supabase.table(
                    COACH_ATTENDANCE_TABLE
                )
                .update(save_data)
                .eq("id", row_id)
                .execute()
            )

        else:
            save_data[
                "created_at"
            ] = datetime.now(
                timezone.utc
            ).isoformat()

            (
                supabase.table(
                    COACH_ATTENDANCE_TABLE
                )
                .insert(save_data)
                .execute()
            )

        return jsonify({
            "ok": True,
            "attendance_days": sorted(
                attendance_days
            ),
        })

    except Exception as error:
        print(
            "[REPORT ATTENDANCE SAVE ERROR]",
            repr(error),
        )

        return jsonify({
            "ok": False,
            "message": (
                "Không lưu được "
                f"chấm công: {error}"
            ),
        }), 500


@app.get(
    "/reports/attendance/export"
)
def reports_attendance_export():
    now = datetime.now()

    try:
        month = int(
            request.args.get(
                "month",
                now.month,
            )
        )

        year = int(
            request.args.get(
                "year",
                now.year,
            )
        )

    except Exception:
        month = now.month
        year = now.year

    class_group = (
        get_report_class_group_web(
            request.args.get(
                "class_group",
                "all",
            )
        )
    )

    report_data = (
        build_report_attendance_context_web(
            year,
            month,
            class_group,
        )
    )

    coaches = report_data[
        "coaches"
    ]

    teaching_days = report_data[
        "teaching_days"
    ]

    attendance_map = report_data[
        "attendance_map"
    ]

    applicable_map = report_data[
        "applicable_map"
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = (
        f"Cham cong {month:02d}-{year}"
    )

    total_columns = (
        3
        + len(teaching_days)
        + 1
    )

    ws.merge_cells(
        start_row=1,
        start_column=1,
        end_row=1,
        end_column=total_columns,
    )

    ws["A1"] = (
        "BẢNG CHẤM CÔNG "
        "HUẤN LUYỆN VIÊN"
    )

    ws["A1"].font = Font(
        bold=True,
        size=17,
        color="FFFFFF",
    )

    ws["A1"].fill = PatternFill(
        "solid",
        fgColor="0F2A4A",
    )

    ws["A1"].alignment = Alignment(
        horizontal="center",
        vertical="center",
    )

    headers = [
        "STT",
        "Họ và tên HLV",
        "Lịch dạy",
    ]

    headers.extend([
        (
            f"{item['day']:02d}/"
            f"{month:02d}"
        )
        for item in teaching_days
    ])

    headers.append(
        "Tổng buổi"
    )

    thin = Side(
        style="thin",
        color="CBD5E1",
    )

    border = Border(
        left=thin,
        right=thin,
        top=thin,
        bottom=thin,
    )

    for column_index, value in enumerate(
        headers,
        start=1,
    ):
        cell = ws.cell(
            row=3,
            column=column_index,
            value=value,
        )

        cell.font = Font(
            bold=True,
            color="FFFFFF",
        )

        cell.fill = PatternFill(
            "solid",
            fgColor="1D4ED8",
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )

        cell.border = border

    for row_index, coach in enumerate(
        coaches,
        start=4,
    ):
        ws.cell(
            row=row_index,
            column=1,
            value=row_index - 3,
        )

        ws.cell(
            row=row_index,
            column=2,
            value=coach["name"],
        )

        ws.cell(
            row=row_index,
            column=3,
            value=coach["class_title"],
        )

        total = 0

        for column_index, day_item in enumerate(
            teaching_days,
            start=4,
        ):
            map_key = (
                f"{coach['name']}|"
                f"{coach['class_group']}|"
                f"{int(day_item['day'])}"
            )

            applicable = (
                applicable_map.get(
                    map_key,
                    False,
                )
            )

            present = (
                attendance_map.get(
                    map_key,
                    False,
                )
            )

            if not applicable:
                value = "—"
            else:
                value = (
                    "X"
                    if present
                    else ""
                )

                if present:
                    total += 1

            ws.cell(
                row=row_index,
                column=column_index,
                value=value,
            )

        ws.cell(
            row=row_index,
            column=total_columns,
            value=total,
        )

        for column_index in range(
            1,
            total_columns + 1,
        ):
            cell = ws.cell(
                row=row_index,
                column=column_index,
            )

            cell.border = border
            cell.alignment = Alignment(
                horizontal=(
                    "left"
                    if column_index in [2, 3]
                    else "center"
                ),
                vertical="center",
            )

    ws.column_dimensions["A"].width = 7
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 22

    for column_index in range(
        4,
        total_columns,
    ):
        ws.column_dimensions[
            get_column_letter(
                column_index
            )
        ].width = 9

    ws.column_dimensions[
        get_column_letter(
            total_columns
        )
    ].width = 12

    ws.freeze_panes = "D4"
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    filename = (
        f"cham_cong_hlv_"
        f"{class_group}_"
        f"{year}_{month:02d}.xlsx"
    )

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype=(
            "application/vnd.openxmlformats-"
            "officedocument.spreadsheetml.sheet"
        ),
    )

# =========================================================
# BÁO CÁO - THU CHI
#
# 1. Thêm hằng số này cùng nhóm các ..._TABLE:
# CLUB_FINANCE_TABLE = "club_finance_transactions"
#
# 2. Chèn toàn bộ khối bên dưới trước:
# if __name__ == "__main__":
# =========================================================

def parse_report_datetime_local_web(raw_value):
    """
    Nhận dữ liệu từ input datetime-local:
    2026-07-31T20:30
    """
    raw_value = str(raw_value or "").strip()

    if not raw_value:
        return datetime.now(timezone.utc).isoformat()

    try:
        local_dt = datetime.strptime(
            raw_value,
            "%Y-%m-%dT%H:%M",
        )

        vietnam_tz = timezone(
            timedelta(hours=7)
        )

        local_dt = local_dt.replace(
            tzinfo=vietnam_tz
        )

        return local_dt.astimezone(
            timezone.utc
        ).isoformat()

    except Exception:
        raise ValueError(
            "Ngày giờ chưa đúng định dạng."
        )


def money_number_web(value):
    raw = str(value or "0").strip()

    raw = (
        raw
        .replace("đ", "")
        .replace("Đ", "")
        .replace(" ", "")
        .replace(".", "")
        .replace(",", ".")
    )

    try:
        number = float(raw or 0)
    except Exception:
        number = 0

    return max(number, 0)




@app.post("/reports/finance/add")
def reports_finance_add():
    form = request.form

    transaction_type = str(
        form.get(
            "transaction_type"
        ) or ""
    ).strip()

    if transaction_type not in {
        "income",
        "expense",
    }:
        flash(
            "Loại giao dịch không hợp lệ.",
            "danger",
        )

        return back_to_current_page(
            "reports"
        )

    content = str(
        form.get("content")
        or ""
    ).strip()

    if not content:
        flash(
            "Ken chưa nhập nội dung.",
            "danger",
        )

        return back_to_current_page(
            "reports"
        )

    unit_price = money_number_web(
        form.get("unit_price")
    )

    quantity = money_number_web(
        form.get("quantity")
    )

    if quantity <= 0:
        flash(
            "Số lượng phải lớn hơn 0.",
            "danger",
        )

        return back_to_current_page(
            "reports"
        )

    total_amount = (
        unit_price
        * quantity
    )

    try:
        transaction_datetime = (
            parse_report_datetime_local_web(
                form.get(
                    "transaction_datetime"
                )
            )
        )

        payload = {
            "transaction_type": (
                transaction_type
            ),
            "transaction_datetime": (
                transaction_datetime
            ),
            "content": content,
            "unit_price": unit_price,
            "quantity": quantity,
            "total_amount": (
                total_amount
            ),
            "note": str(
                form.get("note")
                or ""
            ).strip(),
            "has_invoice": (
                form.get(
                    "has_invoice"
                ) == "on"
            ),
            "is_club_expense": (
                transaction_type == "expense"
                and form.get("is_club_expense") == "on"
            ),
            "created_by": str(
                session.get(
                    "admin_username"
                )
                or "Admin"
            ),
            "created_at": datetime.now(
                timezone.utc
            ).isoformat(),
            "updated_at": datetime.now(
                timezone.utc
            ).isoformat(),
        }

        (
            supabase.table(
                CLUB_FINANCE_TABLE
            )
            .insert(payload)
            .execute()
        )

        label = (
            "thu"
            if transaction_type
            == "income"
            else "chi"
        )

        flash(
            f"Đã thêm khoản {label}: "
            f"{content}.",
            "success",
        )

    except Exception as error:
        print(
            "[REPORT FINANCE ADD ERROR]",
            repr(error),
        )

        flash(
            f"Không thêm được dữ liệu: "
            f"{error}",
            "danger",
        )

    return back_to_current_page(
        "reports"
    )


@app.post(
    "/reports/finance/<transaction_id>/delete"
)
def reports_finance_delete(
    transaction_id,
):
    try:
        (
            supabase.table(
                CLUB_FINANCE_TABLE
            )
            .delete()
            .eq(
                "id",
                transaction_id,
            )
            .execute()
        )

        flash(
            "Đã xóa khoản thu/chi.",
            "success",
        )

    except Exception as error:
        print(
            "[REPORT FINANCE DELETE ERROR]",
            repr(error),
        )

        flash(
            f"Không xóa được dữ liệu: "
            f"{error}",
            "danger",
        )

    return back_to_current_page(
        "reports"
    )

# =========================================================
# BÁO CÁO THU CHI - CẬP NHẬT DÒNG
#
# Chèn route này vào app.py, gần các route:
# - reports_finance_add
# - reports_finance_delete
#
# Không xóa route thêm hoặc xóa hiện tại.
# =========================================================

@app.post(
    "/reports/finance/<transaction_id>/update"
)
def reports_finance_update(
    transaction_id,
):
    form = request.form

    transaction_type = str(
        form.get(
            "transaction_type"
        ) or ""
    ).strip()

    if transaction_type not in {
        "income",
        "expense",
    }:
        flash(
            "Loại giao dịch không hợp lệ.",
            "danger",
        )

        return back_to_current_page(
            "reports"
        )

    content = str(
        form.get("content")
        or ""
    ).strip()

    if not content:
        flash(
            "Ken chưa nhập nội dung.",
            "danger",
        )

        return back_to_current_page(
            "reports"
        )

    unit_price = money_number_web(
        form.get("unit_price")
    )

    quantity = money_number_web(
        form.get("quantity")
    )

    if quantity <= 0:
        flash(
            "Số lượng phải lớn hơn 0.",
            "danger",
        )

        return back_to_current_page(
            "reports"
        )

    total_amount = (
        unit_price
        * quantity
    )

    try:
        transaction_datetime = (
            parse_report_datetime_local_web(
                form.get(
                    "transaction_datetime"
                )
            )
        )

        payload = {
            "transaction_type": (
                transaction_type
            ),
            "transaction_datetime": (
                transaction_datetime
            ),
            "content": content,
            "unit_price": unit_price,
            "quantity": quantity,
            "total_amount": (
                total_amount
            ),
            "note": str(
                form.get("note")
                or ""
            ).strip(),
            "has_invoice": (
                form.get(
                    "has_invoice"
                ) == "on"
            ),
            "is_club_expense": (
                transaction_type == "expense"
                and form.get("is_club_expense") == "on"
            ),
            "updated_at": datetime.now(
                timezone.utc
            ).isoformat(),
        }

        (
            supabase.table(
                CLUB_FINANCE_TABLE
            )
            .update(payload)
            .eq(
                "id",
                transaction_id,
            )
            .execute()
        )

        label = (
            "thu"
            if transaction_type
            == "income"
            else "chi"
        )

        flash(
            f"Đã cập nhật khoản {label}: "
            f"{content}.",
            "success",
        )

    except Exception as error:
        print(
            "[REPORT FINANCE UPDATE ERROR]",
            repr(error),
        )

        flash(
            f"Không cập nhật được dữ liệu: "
            f"{error}",
            "danger",
        )

    return back_to_current_page(
        "reports"
    )
# =========================================================
# BÁO CÁO > TAB THI CẤP
# =========================================================
#
# A. Cùng nhóm hằng số TABLE, thêm:
#
# EXAM_FINANCE_TABLE = "exam_finance_items"
#
# B. Chèn toàn bộ KHỐI 1 bên dưới trước route:
#
# @app.get("/reports")
# def reports():
#
# C. Trong route reports(), thực hiện 3 thay đổi ở KHỐI 2.
# =========================================================


# =========================================================
# KHỐI 1
# HÀM ĐỌC, TẠO MẶC ĐỊNH VÀ LƯU THU CHI THI CẤP
# =========================================================

EXAM_FINANCE_DEFAULT_INCOME = [
    {
        "content": "Phí thi cấp đai",
        "unit_price": 300000,
        "quantity": 0,
        "note": "",
        "linked_to_income": False,
    },
]


EXAM_FINANCE_DEFAULT_EXPENSES = [
    {
        "content": "Bồi dưỡng HLV cơ sở",
        "unit_price": 90000,
        "quantity": 0,
        "note": "",
        "linked_to_income": True,
    },
    {
        "content": "Lệ phí thi cấp nộp về HTF",
        "unit_price": 30000,
        "quantity": 0,
        "note": "",
        "linked_to_income": True,
    },
    {
        "content": "Đai màu",
        "unit_price": 30000,
        "quantity": 0,
        "note": "",
        "linked_to_income": True,
    },
    {
        "content": "Standee thi cấp",
        "unit_price": 130000,
        "quantity": 1,
        "note": "",
        "linked_to_income": False,
    },
    {
        "content": "Decal số báo danh",
        "unit_price": 6500,
        "quantity": 0,
        "note": "",
        "linked_to_income": True,
    },
    {
        "content": "Decal vị trí thi",
        "unit_price": 9500,
        "quantity": 6,
        "note": "",
        "linked_to_income": False,
    },
    {
        "content": "Băng keo, giấy, bút, kim băng",
        "unit_price": 100000,
        "quantity": 1,
        "note": "",
        "linked_to_income": False,
    },
    {
        "content": "Tiền vận chuyển",
        "unit_price": 150000,
        "quantity": 2,
        "note": "",
        "linked_to_income": False,
    },
    {
        "content": "Bồi dưỡng Giám Sát",
        "unit_price": 0,
        "quantity": 1,
        "note": "",
        "linked_to_income": False,
    },
    {
        "content": "Bồi dưỡng Giám khảo",
        "unit_price": 0,
        "quantity": 1,
        "note": "",
        "linked_to_income": False,
    },
    {
        "content": "Bồi dưỡng thư ký VTF",
        "unit_price": 200000,
        "quantity": 1,
        "note": "",
        "linked_to_income": False,
    },
    {
        "content": "Bồi dưỡng BTC",
        "unit_price": 500000,
        "quantity": 1,
        "note": "",
        "linked_to_income": False,
    },
    {
        "content": (
            "Bồi dưỡng tổ điều khiển, điều phối, quay phim, "
            "hậu cần, vệ sinh"
        ),
        "unit_price": 200000,
        "quantity": 8,
        "note": "",
        "linked_to_income": False,
    },
    {
        "content": "Teabreak",
        "unit_price": 0,
        "quantity": 1,
        "note": "",
        "linked_to_income": False,
    },
]


def normalize_exam_finance_quarter_web(value):
    quarter = str(value or "").strip().upper()

    if quarter not in {
        "Q1",
        "Q2",
        "Q3",
        "Q4",
    }:
        quarter = "Q1"

    return quarter


def build_default_exam_finance_rows_web():
    income_rows = [
        dict(row)
        for row in EXAM_FINANCE_DEFAULT_INCOME
    ]

    expense_rows = [
        dict(row)
        for row in EXAM_FINANCE_DEFAULT_EXPENSES
    ]

    for index, row in enumerate(
        income_rows,
        start=1,
    ):
        row["id"] = ""
        row["transaction_type"] = "income"
        row["sort_order"] = index
        row["total_amount"] = (
            float(row.get("unit_price") or 0)
            * float(row.get("quantity") or 0)
        )

    for index, row in enumerate(
        expense_rows,
        start=1,
    ):
        row["id"] = ""
        row["transaction_type"] = "expense"
        row["sort_order"] = index
        row["total_amount"] = (
            float(row.get("unit_price") or 0)
            * float(row.get("quantity") or 0)
        )

    return income_rows, expense_rows


def get_report_exam_finance_rows_web(
    year,
    quarter,
):
    year = int(year)
    quarter = normalize_exam_finance_quarter_web(
        quarter
    )

    rows = (
        supabase.table(
            EXAM_FINANCE_TABLE
        )
        .select("*")
        .eq(
            "year",
            year,
        )
        .eq(
            "quarter",
            quarter,
        )
        .order(
            "transaction_type"
        )
        .order(
            "sort_order"
        )
        .execute().data
        or []
    )

    if rows:
        income_rows = [
            dict(row)
            for row in rows
            if row.get(
                "transaction_type"
            ) == "income"
        ]

        expense_rows = [
            dict(row)
            for row in rows
            if row.get(
                "transaction_type"
            ) == "expense"
        ]

    else:
        (
            income_rows,
            expense_rows,
        ) = build_default_exam_finance_rows_web()

    for row in (
        income_rows
        + expense_rows
    ):
        unit_price = float(
            row.get("unit_price")
            or 0
        )

        quantity = float(
            row.get("quantity")
            or 0
        )

        row["unit_price"] = unit_price
        row["quantity"] = quantity
        row["total_amount"] = (
            unit_price
            * quantity
        )

        row["linked_to_income"] = bool(
            row.get("linked_to_income")
        )

    income_rows.sort(
        key=lambda row: int(
            row.get("sort_order")
            or 0
        )
    )

    expense_rows.sort(
        key=lambda row: int(
            row.get("sort_order")
            or 0
        )
    )

    total_income = sum(
        float(
            row.get("total_amount")
            or 0
        )
        for row in income_rows
    )

    total_expense = sum(
        float(
            row.get("total_amount")
            or 0
        )
        for row in expense_rows
    )

    return {
        "income_rows": income_rows,
        "expense_rows": expense_rows,
        "total_income": total_income,
        "total_expense": total_expense,
        "remaining": (
            total_income
            - total_expense
        ),
    }


def build_exam_finance_form_rows_web(
    form,
    prefix,
):
    contents = form.getlist(
        f"{prefix}_content"
    )

    prices = form.getlist(
        f"{prefix}_unit_price"
    )

    quantities = form.getlist(
        f"{prefix}_quantity"
    )

    notes = form.getlist(
        f"{prefix}_note"
    )

    linked_values = form.getlist(
        f"{prefix}_linked"
    )

    row_count = max(
        len(contents),
        len(prices),
        len(quantities),
        len(notes),
        len(linked_values),
    )

    rows = []

    for index in range(row_count):
        content = str(
            contents[index]
            if index < len(contents)
            else ""
        ).strip()

        if not content:
            continue

        unit_price = money_number_web(
            prices[index]
            if index < len(prices)
            else 0
        )

        quantity = money_number_web(
            quantities[index]
            if index < len(quantities)
            else 0
        )

        note = str(
            notes[index]
            if index < len(notes)
            else ""
        ).strip()

        linked_to_income = (
            str(
                linked_values[index]
                if index < len(linked_values)
                else "0"
            ).strip()
            == "1"
        )

        rows.append({
            "content": content,
            "unit_price": unit_price,
            "quantity": quantity,
            "total_amount": (
                unit_price
                * quantity
            ),
            "note": note,
            "linked_to_income": (
                linked_to_income
            ),
            "sort_order": len(rows) + 1,
        })

    return rows


# =========================================================
# LIÊN KẾT THI CẤP VỚI TAB THU CHI
#
# 1. Chạy file SQL trước.
#
# 2. Trong app.py, tìm và XÓA TOÀN BỘ route cũ:
#
# @app.post("/reports/exam-finance/save")
# def reports_exam_finance_save():
#     ...
#
# 3. Chèn toàn bộ khối dưới đây vào đúng vị trí route cũ.
# Không giữ đồng thời route cũ và route mới.
# =========================================================


def build_exam_finance_month_datetime_web(
    year,
    month,
):
    """
    Lưu giao dịch liên kết vào ngày đầu tháng lúc 12:00
    theo giờ Việt Nam để bộ lọc tháng luôn nhận đúng.
    """
    vietnam_tz = timezone(
        timedelta(hours=7)
    )

    local_datetime = datetime(
        int(year),
        int(month),
        1,
        12,
        0,
        0,
        tzinfo=vietnam_tz,
    )

    return local_datetime.astimezone(
        timezone.utc
    ).isoformat()


def save_exam_finance_link_web(
    exam_year,
    quarter,
    link_year,
    link_month,
    total_income,
    total_expense,
    admin_name,
):
    """
    Mỗi kỳ thi chỉ có tối đa:
    - 1 dòng Thu liên kết
    - 1 dòng Chi liên kết

    Lưu lại cùng kỳ sẽ cập nhật, không tạo trùng.
    Chọn tháng khác sẽ chuyển hai dòng sang tháng mới.
    """
    transaction_datetime = (
        build_exam_finance_month_datetime_web(
            link_year,
            link_month,
        )
    )

    now_iso = datetime.now(
        timezone.utc
    ).isoformat()

    source_base = {
        "source_type": "exam_finance",
        "source_year": int(exam_year),
        "source_quarter": quarter,
    }

    linked_rows = [
        {
            **source_base,
            "source_record_type": "income",
            "transaction_type": "income",
            "transaction_datetime": transaction_datetime,
            "content": (
                f"Thi cấp quý {quarter}/{exam_year}"
            ),
            "unit_price": float(
                total_income
                or 0
            ),
            "quantity": 1,
            "total_amount": float(
                total_income
                or 0
            ),
            "note": (
                f"Liên kết từ tab Thi cấp "
                f"{quarter}/{exam_year}"
            ),
            "has_invoice": False,
            "is_club_expense": False,
        },
        {
            **source_base,
            "source_record_type": "expense",
            "transaction_type": "expense",
            "transaction_datetime": transaction_datetime,
            "content": (
                f"Tổ chức kỳ thi cấp quý "
                f"{quarter}/{exam_year}"
            ),
            "unit_price": float(
                total_expense
                or 0
            ),
            "quantity": 1,
            "total_amount": float(
                total_expense
                or 0
            ),
            "note": (
                f"Liên kết từ tab Thi cấp "
                f"{quarter}/{exam_year}"
            ),
            "has_invoice": False,
            # Khoản tổ chức kỳ thi là khoản CLB đã chi.
            "is_club_expense": True,
        },
    ]

    for linked_row in linked_rows:
        source_record_type = linked_row[
            "source_record_type"
        ]

        existing_rows = (
            supabase.table(
                CLUB_FINANCE_TABLE
            )
            .select("id")
            .eq(
                "source_type",
                "exam_finance",
            )
            .eq(
                "source_year",
                int(exam_year),
            )
            .eq(
                "source_quarter",
                quarter,
            )
            .eq(
                "source_record_type",
                source_record_type,
            )
            .limit(1)
            .execute().data
            or []
        )

        payload = {
            **linked_row,
            "updated_at": now_iso,
        }

        if existing_rows:
            (
                supabase.table(
                    CLUB_FINANCE_TABLE
                )
                .update(payload)
                .eq(
                    "id",
                    existing_rows[0]["id"],
                )
                .execute()
            )

        else:
            payload.update({
                "created_by": admin_name,
                "created_at": now_iso,
            })

            (
                supabase.table(
                    CLUB_FINANCE_TABLE
                )
                .insert(payload)
                .execute()
            )


@app.post(
    "/reports/exam-finance/save"
)
def reports_exam_finance_save():
    form = request.form

    try:
        year = int(
            form.get("year")
            or datetime.now().year
        )

    except Exception:
        year = datetime.now().year

    year = min(
        max(year, 2020),
        2100,
    )

    quarter = normalize_exam_finance_quarter_web(
        form.get("quarter")
    )

    link_to_finance = (
        str(
            form.get("link_to_finance")
            or "0"
        ).strip()
        == "1"
    )

    link_month = None
    link_year = None

    if link_to_finance:
        try:
            link_month = int(
                form.get("link_month")
            )

            link_year = int(
                form.get("link_year")
            )

        except Exception:
            flash(
                "Tháng hoặc năm Thu chi liên kết "
                "không hợp lệ.",
                "danger",
            )

            return redirect(
                url_for(
                    "reports",
                    tab="exam_finance",
                    year=year,
                    quarter=quarter,
                )
            )

        if not 1 <= link_month <= 12:
            flash(
                "Tháng Thu chi phải từ 1 đến 12.",
                "danger",
            )

            return redirect(
                url_for(
                    "reports",
                    tab="exam_finance",
                    year=year,
                    quarter=quarter,
                )
            )

        link_year = min(
            max(link_year, 2020),
            2100,
        )

    try:
        income_rows = (
            build_exam_finance_form_rows_web(
                form,
                "income",
            )
        )

        expense_rows = (
            build_exam_finance_form_rows_web(
                form,
                "expense",
            )
        )

        if not income_rows:
            flash(
                "Khung thu phải có ít nhất "
                "một nội dung.",
                "danger",
            )

            return redirect(
                url_for(
                    "reports",
                    tab="exam_finance",
                    year=year,
                    quarter=quarter,
                )
            )

        total_income = sum(
            float(
                row.get("total_amount")
                or 0
            )
            for row in income_rows
        )

        total_expense = sum(
            float(
                row.get("total_amount")
                or 0
            )
            for row in expense_rows
        )

        now_iso = datetime.now(
            timezone.utc
        ).isoformat()

        admin_name = str(
            session.get(
                "admin_username"
            )
            or "Admin"
        )

        payloads = []

        for transaction_type, rows in [
            ("income", income_rows),
            ("expense", expense_rows),
        ]:
            for row in rows:
                payloads.append({
                    "year": year,
                    "quarter": quarter,
                    "transaction_type": (
                        transaction_type
                    ),
                    "content": row["content"],
                    "unit_price": (
                        row["unit_price"]
                    ),
                    "quantity": (
                        row["quantity"]
                    ),
                    "total_amount": (
                        row["total_amount"]
                    ),
                    "note": row["note"],
                    "linked_to_income": (
                        row[
                            "linked_to_income"
                        ]
                    ),
                    "sort_order": (
                        row["sort_order"]
                    ),
                    "created_by": admin_name,
                    "created_at": now_iso,
                    "updated_at": now_iso,
                })

        # Chỉ xóa sau khi đã kiểm tra toàn bộ form.
        (
            supabase.table(
                EXAM_FINANCE_TABLE
            )
            .delete()
            .eq(
                "year",
                year,
            )
            .eq(
                "quarter",
                quarter,
            )
            .execute()
        )

        if payloads:
            (
                supabase.table(
                    EXAM_FINANCE_TABLE
                )
                .insert(payloads)
                .execute()
            )

        if link_to_finance:
            save_exam_finance_link_web(
                exam_year=year,
                quarter=quarter,
                link_year=link_year,
                link_month=link_month,
                total_income=total_income,
                total_expense=total_expense,
                admin_name=admin_name,
            )

            flash(
                f"Đã lưu kỳ thi {quarter}/{year} "
                f"và kết nối vào Thu chi "
                f"tháng {link_month:02d}/{link_year}.",
                "success",
            )

        else:
            flash(
                f"Đã lưu thu chi thi cấp "
                f"{quarter}/{year}.",
                "success",
            )

    except Exception as error:
        print(
            "[REPORT EXAM FINANCE SAVE ERROR]",
            repr(error),
        )

        flash(
            f"Không lưu được thu chi thi cấp: "
            f"{error}",
            "danger",
        )

    return redirect(
        url_for(
            "reports",
            tab="exam_finance",
            year=year,
            quarter=quarter,
        )
    )



# =========================================================
# 3. THAY ROUTE reports() HIỆN TẠI BẰNG ROUTE NÀY
# Không giữ đồng thời hai hàm @app.get("/reports").
# =========================================================

@app.get("/reports")
def reports():
    now = datetime.now()

    try:
        month = int(
            request.args.get(
                "month",
                now.month,
            )
        )

        year = int(
            request.args.get(
                "year",
                now.year,
            )
        )

    except Exception:
        month = now.month
        year = now.year

    month = min(
        max(month, 1),
        12,
    )

    year = min(
        max(year, 2020),
        2100,
    )

    active_tab = str(
        request.args.get(
            "tab",
            "attendance",
        )
    ).strip().lower()

    if active_tab not in {
        "attendance",
        "finance",
        "exam_finance",
    }:
        active_tab = "attendance"

    exam_quarter = normalize_exam_finance_quarter_web(
        request.args.get(
           "quarter",
            f"Q{((now.month - 1) // 3) + 1}",
        )
    )

    class_group = (
        get_report_class_group_web(
            request.args.get(
                "class_group",
                "all",
            )
        )
    )

    try:
        report_data = (
            build_report_attendance_context_web(
                year,
                month,
                class_group,
            )
        )

    except Exception as error:
        print(
            "[REPORT ATTENDANCE LOAD ERROR]",
            repr(error),
        )

        flash(
            "Không đọc được dữ liệu chấm công.",
            "danger",
        )

        report_data = {
            "class_group": class_group,
            "class_title": "",
            "coaches": [],
            "teaching_days": [],
            "attendance_map": {},
            "applicable_map": {},
            "coach_totals": {},
            "checked_count": 0,
        }

    try:
        finance_data = (
            get_report_finance_rows_web(
                year,
                month,
            )
        )

    except Exception as error:
        print(
            "[REPORT FINANCE LOAD ERROR]",
            repr(error),
        )

        finance_data = {
            "income_rows": [],
            "expense_rows": [],
            "total_income": 0,
            "total_expense": 0,
            "club_expense": 0,
            "remaining": 0,
        }

        if active_tab == "finance":
            flash(
                "Không đọc được dữ liệu thu chi. "
                "Ken hãy kiểm tra bảng "
                "club_finance_transactions.",
                "danger",
            )

    try:
        exam_finance_data = (
            get_report_exam_finance_rows_web(
                year,
                exam_quarter,
            )
        )
    
    except Exception as error:
        print(
            "[REPORT EXAM FINANCE LOAD ERROR]",
            repr(error),
        )
    
        exam_finance_data = {
            "income_rows": [],
            "expense_rows": [],
            "total_income": 0,
            "total_expense": 0,
            "remaining": 0,
        }
    
        if active_tab == "exam_finance":
            flash(
                "Không đọc được dữ liệu thu chi thi cấp. "
                "Ken hãy kiểm tra bảng exam_finance_items.",
                "danger",
            )

    return render_template(
        "reports.html",
        active_tab=active_tab,
        month=month,
        year=year,
        current_year=now.year,
        exam_quarter=exam_quarter,
        exam_finance_data=exam_finance_data,
        class_groups=REPORT_CLASS_GROUPS,
        finance_data=finance_data,
        **report_data,
    )

# =========================================================
# BÁO CÁO THU CHI - SẮP XẾP + XUẤT 1 SHEET
#
# A. Trong hàm get_report_finance_rows_web(year, month),
#    tìm đoạn tạo income_rows và expense_rows hiện tại,
#    rồi THAY BẰNG đoạn dưới đây.
# =========================================================

    income_rows = [
        row
        for row in rows
        if row.get(
            "transaction_type"
        ) == "income"
    ]

    expense_rows = [
        row
        for row in rows
        if row.get(
            "transaction_type"
        ) == "expense"
    ]

    def finance_datetime_sort_value_web(row):
        raw_value = str(
            row.get(
                "transaction_datetime"
            ) or ""
        ).strip()

        try:
            return datetime.fromisoformat(
                raw_value.replace(
                    "Z",
                    "+00:00",
                )
            )
        except Exception:
            return datetime.min.replace(
                tzinfo=timezone.utc
            )

    # THU:
    # 1. Đơn giá cao nhất trước.
    # 2. Nếu cùng đơn giá thì thời gian cũ hơn đứng trước.
    income_rows.sort(
        key=lambda row: (
            -float(
                row.get(
                    "unit_price"
                ) or 0
            ),
            finance_datetime_sort_value_web(
                row
            ),
        )
    )

    # CHI:
    # Dữ liệu cũ hơn đứng trước.
    expense_rows.sort(
        key=finance_datetime_sort_value_web
    )

# =========================================================
# BÁO CÁO THU CHI - BẢN HOÀN CHỈNH
#
# THỰC HIỆN:
#
# 1. Tìm và XÓA TOÀN BỘ hàm cũ:
#    def get_report_finance_rows_web(year, month):
#
#    Sau đó thay bằng HÀM 1 bên dưới.
#
# 2. Tìm và XÓA TOÀN BỘ route cũ:
#    @app.get("/reports/finance/export")
#    def reports_finance_export():
#
#    Sau đó thay bằng HÀM 2 bên dưới.
# =========================================================


# =========================================================
# HÀM 1
# ĐỌC DỮ LIỆU + SẮP XẾP ĐÚNG CHO WEB VÀ EXCEL
# =========================================================

def get_report_finance_rows_web(
    year,
    month,
):
    vietnam_tz = timezone(
        timedelta(hours=7)
    )

    month_start = datetime(
        year,
        month,
        1,
        tzinfo=vietnam_tz,
    )

    if month == 12:
        next_month = datetime(
            year + 1,
            1,
            1,
            tzinfo=vietnam_tz,
        )
    else:
        next_month = datetime(
            year,
            month + 1,
            1,
            tzinfo=vietnam_tz,
        )

    month_start_utc = (
        month_start.astimezone(
            timezone.utc
        ).isoformat()
    )

    next_month_utc = (
        next_month.astimezone(
            timezone.utc
        ).isoformat()
    )

    rows = (
        supabase.table(
            CLUB_FINANCE_TABLE
        )
        .select("*")
        .gte(
            "transaction_datetime",
            month_start_utc,
        )
        .lt(
            "transaction_datetime",
            next_month_utc,
        )
        .execute().data
        or []
    )

    for row in rows:
        raw_dt = str(
            row.get(
                "transaction_datetime"
            ) or ""
        ).strip()

        parsed_datetime = (
            datetime.min.replace(
                tzinfo=timezone.utc
            )
        )

        try:
            parsed_datetime = (
                datetime.fromisoformat(
                    raw_dt.replace(
                        "Z",
                        "+00:00",
                    )
                )
            )

            if (
                parsed_datetime.tzinfo
                is None
            ):
                parsed_datetime = (
                    parsed_datetime.replace(
                        tzinfo=timezone.utc
                    )
                )

            row[
                "display_datetime"
            ] = (
                parsed_datetime.astimezone(
                    vietnam_tz
                ).strftime(
                    "%d/%m/%Y %H:%M"
                )
            )

        except Exception:
            row[
                "display_datetime"
            ] = raw_dt

        row[
            "_sort_datetime"
        ] = parsed_datetime

        try:
            row["unit_price"] = float(
                row.get("unit_price")
                or 0
            )
        except Exception:
            row["unit_price"] = 0

        try:
            row["quantity"] = float(
                row.get("quantity")
                or 0
            )
        except Exception:
            row["quantity"] = 0

        try:
            row["total_amount"] = float(
                row.get("total_amount")
                or 0
            )
        except Exception:
            row["total_amount"] = 0

    income_rows = [
        row
        for row in rows
        if row.get(
            "transaction_type"
        ) == "income"
    ]

    expense_rows = [
        row
        for row in rows
        if row.get(
            "transaction_type"
        ) == "expense"
    ]

    # =========================================
    # THU:
    # Đơn giá cao nhất đứng trước.
    # Nếu trùng đơn giá:
    # thời gian cũ hơn đứng trước.
    # =========================================
    income_rows.sort(
        key=lambda row: (
            -float(
                row.get(
                    "unit_price"
                ) or 0
            ),
            row.get(
                "_sort_datetime"
            ),
        )
    )

    # =========================================
    # CHI:
    # Thời gian cũ nhất đứng trước.
    # Nếu trùng thời gian:
    # id cũ đứng trước để thứ tự ổn định.
    # =========================================
    expense_rows.sort(
        key=lambda row: (
            row.get(
                "_sort_datetime"
            ),
            str(
                row.get("id")
                or ""
            ),
        )
    )

    total_income = sum(
        float(
            row.get(
                "total_amount"
            ) or 0
        )
        for row in income_rows
    )

    total_expense = sum(
        float(
            row.get(
                "total_amount"
            ) or 0
        )
        for row in expense_rows
    )

    

    club_expense = sum(
        float(
            row.get("total_amount")
            or 0
        )
        for row in expense_rows
        if row.get("is_club_expense") is True
    )

    remaining = (
        total_income
        - club_expense
    )

    return {
        "income_rows": income_rows,
        "expense_rows": expense_rows,
        "total_income": total_income,
        "total_expense": total_expense,
        "club_expense": club_expense,
        "remaining": remaining,
    }


# =========================================================
# HÀM 2
# XUẤT EXCEL MỘT SHEET
# =========================================================

@app.get("/reports/finance/export")
def reports_finance_export():
    now = datetime.now()

    try:
        month = int(
            request.args.get(
                "month",
                now.month,
            )
        )

        year = int(
            request.args.get(
                "year",
                now.year,
            )
        )

    except Exception:
        month = now.month
        year = now.year

    month = min(
        max(month, 1),
        12,
    )

    year = min(
        max(year, 2020),
        2100,
    )

    try:
        finance_data = (
            get_report_finance_rows_web(
                year,
                month,
            )
        )

    except Exception as error:
        print(
            "[REPORT FINANCE EXPORT ERROR]",
            repr(error),
        )

        flash(
            f"Không xuất được Excel thu chi: {error}",
            "danger",
        )

        return redirect(
            url_for(
                "reports",
                tab="finance",
                month=month,
                year=year,
            )
        )

    wb = Workbook()
    ws = wb.active

    # Tên sheet theo tháng đang xem
    ws.title = (
        f"Thu chi tháng {month:02d}"
    )

    thin_side = Side(
        style="thin",
        color="CBD5E1",
    )

    medium_side = Side(
        style="medium",
        color="64748B",
    )

    thin_border = Border(
        left=thin_side,
        right=thin_side,
        top=thin_side,
        bottom=thin_side,
    )

    total_border = Border(
        left=medium_side,
        right=medium_side,
        top=medium_side,
        bottom=medium_side,
    )

    center = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True,
    )

    left = Alignment(
        horizontal="left",
        vertical="center",
        wrap_text=True,
    )

    right = Alignment(
        horizontal="right",
        vertical="center",
    )

    headers = [
        "STT",
        "Ngày giờ",
        "Nội dung",
        "Đơn giá",
        "Số lượng",
        "Thành tiền",
        "Ghi chú",
        "Có hóa đơn",
    ]

    # =========================================
    # TIÊU ĐỀ CHÍNH
    # =========================================
    ws.merge_cells("A1:H1")

    ws["A1"] = (
        f"BÁO CÁO THU CHI "
        f"THÁNG {month:02d}/{year}"
    )

    ws["A1"].font = Font(
        bold=True,
        size=18,
        color="FFFFFF",
    )

    ws["A1"].fill = PatternFill(
        "solid",
        fgColor="0F2A4A",
    )

    ws["A1"].alignment = center
    ws.row_dimensions[1].height = 32

    current_row = 3

    def write_section(
        section_title,
        rows,
        theme_color,
        total_label,
        total_value,
    ):
        nonlocal current_row

        ws.merge_cells(
            start_row=current_row,
            start_column=1,
            end_row=current_row,
            end_column=8,
        )

        section_cell = ws.cell(
            row=current_row,
            column=1,
            value=section_title,
        )

        section_cell.font = Font(
            bold=True,
            size=15,
            color="FFFFFF",
        )

        section_cell.fill = PatternFill(
            "solid",
            fgColor=theme_color,
        )

        section_cell.alignment = left

        ws.row_dimensions[
            current_row
        ].height = 27

        current_row += 1

        for column_index, header in enumerate(
            headers,
            start=1,
        ):
            cell = ws.cell(
                row=current_row,
                column=column_index,
                value=header,
            )

            cell.font = Font(
                bold=True,
                size=12,
                color="FFFFFF",
            )

            cell.fill = PatternFill(
                "solid",
                fgColor=theme_color,
            )

            cell.alignment = center
            cell.border = thin_border

        ws.row_dimensions[
            current_row
        ].height = 26

        current_row += 1

        for stt, row in enumerate(
            rows,
            start=1,
        ):
            quantity = float(
                row.get("quantity")
                or 0
            )

            if quantity.is_integer():
                quantity = int(quantity)

            values = [
                stt,
                row.get(
                    "display_datetime"
                ) or "",
                row.get("content") or "",
                float(
                    row.get(
                        "unit_price"
                    ) or 0
                ),
                quantity,
                float(
                    row.get(
                        "total_amount"
                    ) or 0
                ),
                row.get("note") or "",
                (
                    "Có"
                    if row.get(
                        "has_invoice"
                    )
                    else "Không"
                ),
            ]

            for column_index, value in enumerate(
                values,
                start=1,
            ):
                cell = ws.cell(
                    row=current_row,
                    column=column_index,
                    value=value,
                )

                cell.font = Font(size=12)
                cell.border = thin_border

                if column_index in [
                    1,
                    2,
                    5,
                    8,
                ]:
                    cell.alignment = center

                elif column_index in [
                    4,
                    6,
                ]:
                    cell.alignment = right

                else:
                    cell.alignment = left

            ws.cell(
                row=current_row,
                column=4,
            ).number_format = (
                '#,##0 "đ"'
            )

            ws.cell(
                row=current_row,
                column=6,
            ).number_format = (
                '#,##0 "đ"'
            )

            ws.row_dimensions[
                current_row
            ].height = 23

            current_row += 1

        if not rows:
            ws.merge_cells(
                start_row=current_row,
                start_column=1,
                end_row=current_row,
                end_column=8,
            )

            empty_cell = ws.cell(
                row=current_row,
                column=1,
                value="Chưa có dữ liệu.",
            )

            empty_cell.alignment = center

            empty_cell.font = Font(
                italic=True,
                color="64748B",
            )

            for column_index in range(
                1,
                9,
            ):
                ws.cell(
                    row=current_row,
                    column=column_index,
                ).border = thin_border

            current_row += 1

        ws.merge_cells(
            start_row=current_row,
            start_column=1,
            end_row=current_row,
            end_column=5,
        )

        total_label_cell = ws.cell(
            row=current_row,
            column=1,
            value=total_label,
        )

        total_label_cell.font = Font(
            bold=True,
            size=14,
        )

        total_label_cell.fill = PatternFill(
            "solid",
            fgColor="FEF3C7",
        )

        total_label_cell.alignment = center

        total_value_cell = ws.cell(
            row=current_row,
            column=6,
            value=float(
                total_value
                or 0
            ),
        )

        total_value_cell.font = Font(
            bold=True,
            size=14,
            color="B91C1C",
        )

        total_value_cell.fill = PatternFill(
            "solid",
            fgColor="FEF3C7",
        )

        total_value_cell.number_format = (
            '#,##0 "đ"'
        )

        total_value_cell.alignment = right

        for column_index in [
            7,
            8,
        ]:
            ws.cell(
                row=current_row,
                column=column_index,
            ).fill = PatternFill(
                "solid",
                fgColor="FEF3C7",
            )

        for column_index in range(
            1,
            9,
        ):
            ws.cell(
                row=current_row,
                column=column_index,
            ).border = total_border

        current_row += 2

    # =========================================
    # KHUNG THU
    # ĐÃ SẮP ĐƠN GIÁ CAO TRƯỚC
    # =========================================
    write_section(
        section_title="KHUNG THU",
        rows=finance_data[
            "income_rows"
        ],
        theme_color="15803D",
        total_label="TỔNG CỘNG THU",
        total_value=finance_data[
            "total_income"
        ],
    )

    # =========================================
    # KHUNG CHI
    # ĐÃ SẮP THỜI GIAN CŨ TRƯỚC
    # =========================================
    write_section(
        section_title="KHUNG CHI",
        rows=finance_data[
            "expense_rows"
        ],
        theme_color="DC2626",
        total_label="TỔNG CỘNG CHI",
        total_value=finance_data[
            "total_expense"
        ],
    )

    # =========================================
    # KHUNG TỔNG
    # CHỈ GIỮ 2 DÒNG:
    # - CLB đã chi
    # - Còn lại
    #
    # KHÔNG CÓ CỘT GHI CHÚ CÁCH TÍNH
    # =========================================
    ws.merge_cells(
        start_row=current_row,
        start_column=1,
        end_row=current_row,
        end_column=8,
    )

    total_title_cell = ws.cell(
        row=current_row,
        column=1,
        value="KHUNG TỔNG",
    )

    total_title_cell.font = Font(
        bold=True,
        size=15,
        color="FFFFFF",
    )

    total_title_cell.fill = PatternFill(
        "solid",
        fgColor="1D4ED8",
    )

    total_title_cell.alignment = left

    current_row += 1

    summary_rows = [
        (
            "CLB đã chi",
            float(
                finance_data[
                    "club_expense"
                ]
                or 0
            ),
        ),
        (
            "Còn lại",
            float(
                finance_data[
                    "remaining"
                ]
                or 0
            ),
        ),
    ]

    for stt, item in enumerate(
        summary_rows,
        start=1,
    ):
        # STT
        ws.cell(
            row=current_row,
            column=1,
            value=stt,
        )

        # Gộp tên nội dung
        ws.merge_cells(
            start_row=current_row,
            start_column=2,
            end_row=current_row,
            end_column=5,
        )

        ws.cell(
            row=current_row,
            column=2,
            value=item[0],
        )

        # Số tiền
        ws.cell(
            row=current_row,
            column=6,
            value=item[1],
        )

        # Cột 7, 8 để trống
        ws.cell(
            row=current_row,
            column=7,
            value="",
        )

        ws.cell(
            row=current_row,
            column=8,
            value="",
        )

        for column_index in range(
            1,
            9,
        ):
            cell = ws.cell(
                row=current_row,
                column=column_index,
            )

            cell.border = thin_border
            cell.font = Font(
                bold=True,
                size=12,
            )

            if column_index == 1:
                cell.alignment = center

            elif column_index == 6:
                cell.alignment = right
                cell.number_format = (
                    '#,##0 "đ"'
                )

            else:
                cell.alignment = left

        if item[0] == "Còn lại":
            for column_index in range(
                1,
                9,
            ):
                ws.cell(
                    row=current_row,
                    column=column_index,
                ).fill = PatternFill(
                    "solid",
                    fgColor="DBEAFE",
                )

        current_row += 1

    # =========================================
    # ĐỘ RỘNG CỘT
    # =========================================
    widths = {
        "A": 8,
        "B": 21,
        "C": 32,
        "D": 16,
        "E": 12,
        "F": 18,
        "G": 34,
        "H": 14,
    }

    for column_name, width in widths.items():
        ws.column_dimensions[
            column_name
        ].width = width

    ws.freeze_panes = "A5"
    ws.sheet_view.showGridLines = False

    ws.page_setup.orientation = (
        "landscape"
    )

    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    ws.print_title_rows = "1:4"

    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        wb.calculation.calcMode = "auto"
    except Exception:
        pass

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    filename = (
        f"bao_cao_thu_chi_"
        f"{year}_{month:02d}.xlsx"
    )

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype=(
            "application/vnd.openxmlformats-"
            "officedocument.spreadsheetml.sheet"
        ),
    )

# =========================================================
# ATTENDANCE - ĐIỂM DANH VÀ NGHỈ CÓ PHÉP (ADMIN)
# Toàn bộ chức năng tích hợp trực tiếp trong app.py.
# =========================================================
def register_attendance(app, supabase, is_active):
    import hmac
    import secrets

    TABLE = "attendance_time_off"
    VN_TZ = timezone(timedelta(hours=7))
    PAGE_SIZE = 500


    def _today():
        return datetime.now(VN_TZ).date()


    def _norm(value):
        value = str(value or "").replace("đ", "d").replace("Đ", "D")
        return "".join(c for c in unicodedata.normalize("NFKD", value)
                       if not unicodedata.combining(c)).casefold().strip()


    def _number(value, default, low, high):
        try:
            result = int(value)
        except (TypeError, ValueError):
            return default
        return result if low <= result <= high else default


    def _birth_year(value):
        match = re.search(r"\b(?:19|20)\d{2}\b", str(value or ""))
        return match.group(0) if match else ""


    def _pages(query_factory):
        result = []
        for start in range(0, 1000000, PAGE_SIZE):
            batch = query_factory().range(start, start + PAGE_SIZE - 1).execute().data or []
            result.extend(batch)
            if len(batch) < PAGE_SIZE:
                return result
        raise RuntimeError("Attendance pagination limit exceeded")


    def _parse_date(value):
        if not isinstance(value, str) or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", value):
            raise ValueError("Ngày nghỉ không hợp lệ.")
        result = date.fromisoformat(value)
        if not 1900 <= result.year <= 2199:
            raise ValueError("Năm nghỉ không hợp lệ.")
        return result

    # Chỉ dùng khóa riêng trên backend; không hiển thị giá trị khóa.
    def _env_clean(name):
        return (os.getenv(name) or "").strip().strip('"').strip("'").strip()

    def _key_kind(key):
        # Chỉ nhận dạng loại khóa để chẩn đoán, KHÔNG xác thực hoặc cấp quyền.
        if key.startswith("sb_secret_"):
            return "secret"
        if key.startswith("sb_publishable_"):
            return "publishable/anon"
        try:
            import base64
            import json
            payload = key.split(".")[1]
            role = json.loads(base64.urlsafe_b64decode(payload + "=" * (-len(payload) % 4))).get("role")
            if role in ("anon", "authenticated", "service_role"):
                return role
        except Exception:
            pass
        return "không xác định" if key else "chưa cấu hình"

    key_names = ("SUPABASE_SERVICE_ROLE_KEY", "SUPABASE_SECRET_KEY")
    source_name = next((name for name in key_names if _env_clean(name)), "SUPABASE_KEY")
    selected_key = _env_clean(source_name)
    connection_info = f"{source_name} · loại: {_key_kind(selected_key)}"
    attendance_db = supabase
    attendance_config_error = ""
    if source_name != "SUPABASE_KEY":
        try:
            from supabase import create_client
            from supabase_client import SUPABASE_URL
            attendance_db = create_client(SUPABASE_URL, selected_key)
        except Exception as exc:
            attendance_config_error = f"Không khởi tạo được client nghỉ phép ({type(exc).__name__}). {connection_info}."
            app.logger.warning("Attendance: client configuration error (%s)", type(exc).__name__)

    def _attendance_db():
        if attendance_config_error:
            raise RuntimeError("ATTENDANCE_CONFIG")
        return attendance_db

    def _attendance_error(exc):
        if attendance_config_error:
            return attendance_config_error
        code = getattr(exc, "code", None)
        if not code and exc.args and isinstance(exc.args[0], dict):
            code = exc.args[0].get("code")
        if not code:
            code = getattr(exc, "status_code", None)
        if not code and getattr(exc, "response", None) is not None:
            code = getattr(exc.response, "status_code", None)
        code = str(code or type(exc).__name__)
        # Không đưa nội dung exception, URL hoặc token ra giao diện.
        if not re.fullmatch(r"[A-Za-z0-9_]{1,64}", code):
            code = "UNKNOWN"
        explanations = {
            "42501": "Thiếu quyền truy cập bảng.",
            "PGRST205": "Data API không tìm thấy bảng attendance_time_off.",
            "42P01": "Không tìm thấy bảng attendance_time_off.",
            "PGRST204": "Data API không tìm thấy cột yêu cầu.",
            "42703": "Tên cột trong bảng không khớp.",
            "PGRST116": "Kết quả truy vấn không hợp lệ.",
            "PGRST301": "Khóa hoặc JWT không hợp lệ.",
            "PGRST303": "Khóa hoặc JWT không hợp lệ.",
            "401": "Xác thực API thất bại.",
            "403": "API từ chối quyền truy cập.",
        }
        hint = explanations.get(code, "Không tải được dữ liệu nghỉ phép.")
        if code in ("42501", "403") and _key_kind(selected_key) in ("anon", "publishable/anon", "authenticated"):
            hint += " Cần cấu hình khóa backend riêng trong .env (SUPABASE_SERVICE_ROLE_KEY)."
        return f"{hint} [Mã lỗi: {code}] — {connection_info}."

    def attendance_return_feedback_rows():
        rows = _pages(lambda: _attendance_db().table("attendance_return_feedback")
                      .select("*").eq("status", "pending").order("created_at", desc=True).order("id"))
        for row in rows:
            row["feedback_type"] = "student_return"
            row["title"] = "Võ sinh quay lại tập: " + str(row.get("student_name") or row.get("student_license") or "")
        return rows

    app.extensions["attendance_return_feedback_reader"] = attendance_return_feedback_rows

    def attendance_return_feedback_count():
        result = (_attendance_db().table("attendance_return_feedback")
                  .select("id", count="exact").eq("status", "pending")
                  .limit(1).execute())
        if result.count is None:
            raise RuntimeError("Missing attendance return feedback count")
        return int(result.count)

    app.extensions["attendance_return_feedback_count"] = attendance_return_feedback_count

    @app.post("/feedback/return/<feedback_id>/resolve")
    def admin_feedback_resolve_return(feedback_id):
        if session.get("admin_logged_in") is not True:
            return redirect(url_for("admin_login"))
        current = str(session.get("return_feedback_csrf") or "")
        sent = str(request.form.get("csrf") or "")
        if not current or not hmac.compare_digest(current.encode(), sent.encode()):
            return "Phiên không hợp lệ. Hãy tải lại trang.", 403
        try:
            feedback_id = str(uuid.UUID(feedback_id))
            _attendance_db().table("attendance_return_feedback").update({
                "status": "resolved", "resolved_at": datetime.now(timezone.utc).isoformat()
            }).eq("id", feedback_id).eq("status", "pending").execute()
            flash("Đã đánh dấu phản hồi quay lại tập là đã xử lý.", "success")
        except Exception:
            app.logger.warning("Cannot resolve attendance return feedback")
            flash("Chưa xử lý được phản hồi. Vui lòng thử lại.", "danger")
        return redirect(url_for("admin_feedback"))

    def active_students(include_inactive=False):
        rows = _pages(lambda: supabase.table("student")
                      .select("license,name,birthdate,gender,classroom,timeclass,active")
                      .order("license"))
        result = []
        for row in rows:
            active = is_active(row.get("active"))
            if (not active and not include_inactive) or not row.get("license"):
                continue
            item = {key: str(row.get(key) or "").strip() for key in
                    ("license", "name", "birthdate", "gender", "classroom", "timeclass")}
            item["birth_year"] = _birth_year(item["birthdate"])
            item["inactive"] = not active
            result.append(item)
        return sorted(result, key=lambda s: (_norm(s["name"].split()[-1] if s["name"] else ""),
                                             _norm(s["name"]), s["license"]))

    # Phân quyền HLV theo lớp được gán trong coaches.role.
    def coach_scope(coach):
        classroom = get_coach_classroom_web(coach)
        if not classroom:
            return []

        def day_set(value):
            # Quy đổi thứ Bảy / Chủ nhật của lớp cuối tuần về cùng kiểu dữ liệu.
            return {7 if d == "T7" else 8 if d == "CN" else d
                    for d in get_classroom_day_set_web(value)}

        def allowed(student):
            if coach_can_view_student_classroom_web(classroom, student["classroom"]):
                return True
            # Bổ sung giao nhau thứ Bảy giữa lớp ghép và lớp T7-CN.
            return bool(day_set(classroom) & day_set(student["classroom"]))

        return [s for s in active_students() if allowed(s)]

    def token(coach_mode=False):
        key = "coach_attendance_csrf" if coach_mode else "attendance_csrf"
        if not session.get(key):
            session[key] = secrets.token_urlsafe(32)
        return session[key]

    def csrf_guard(coach_mode=False):
        key = "coach_attendance_csrf" if coach_mode else "attendance_csrf"
        current = session.get(key, "")
        sent = request.headers.get("X-Attendance-CSRF", "")
        if not current or not hmac.compare_digest(current.encode(), sent.encode()):
            return jsonify(ok=False, message="Phiên không hợp lệ. Hãy tải lại trang."), 403
        return None

    def guard():
        if session.get("admin_logged_in") is not True:
            return jsonify(ok=False, message="Vui lòng đăng nhập Admin."), 401
        return csrf_guard()

    def coach_guard():
        coach = require_coach_login()
        if not coach:
            return None, (jsonify(ok=False, message="Vui lòng đăng nhập HLV."), 401)
        if not get_coach_classroom_web(coach):
            return None, (jsonify(ok=False, message="Tài khoản HLV chưa được gán lớp."), 403)
        return coach, csrf_guard(coach_mode=True)

    HOLIDAY_TABLE = "attendance_holidays"

    def holiday_rows(first=None, last=None):
        def query():
            q = _attendance_db().table(HOLIDAY_TABLE).select("id,title,start_date,end_date")
            if first is not None:
                q = q.gte("end_date", first.isoformat())
            if last is not None:
                q = q.lte("start_date", last.isoformat())
            return q.order("start_date").order("id")
        return _pages(query)

    def holiday_map_for(first, last):
        result = {}
        for event in holiday_rows(first, last):
            current = max(first, date.fromisoformat(event["start_date"]))
            end = min(last, date.fromisoformat(event["end_date"]))
            while current <= end:
                result[current.isoformat()] = event
                current += timedelta(days=1)
        return result

    def holiday_today(day):
        return next(iter(holiday_rows(day, day)), None)

    def holiday_message(event):
        start = date.fromisoformat(event["start_date"]).strftime("%d/%m/%Y")
        end = date.fromisoformat(event["end_date"]).strftime("%d/%m/%Y")
        return f"Đang trong thời gian nghỉ: {event['title']} ({start} – {end})."

    @app.get("/attendance/holidays")
    def attendance_holidays():
        denied = guard()
        if denied:
            return denied
        try:
            return jsonify(ok=True, holidays=holiday_rows())
        except Exception:
            app.logger.exception("Attendance holidays read failed")
            return jsonify(ok=False, message="Không tải được lịch nghỉ lễ. Kiểm tra attendance_holidays.sql."), 503

    @app.post("/attendance/holidays")
    def attendance_holiday_save():
        denied = guard()
        if denied:
            return denied
        body = request.get_json(silent=True)
        if not isinstance(body, dict):
            return jsonify(ok=False, message="Dữ liệu không hợp lệ."), 400
        try:
            title = str(body.get("title") or "").strip()
            if not title or len(title) > 150:
                raise ValueError("Nhập nội dung nghỉ lễ, tối đa 150 ký tự.")
            start = _parse_date(body.get("start_date"))
            end = _parse_date(body.get("end_date"))
            if end < start:
                raise ValueError("Ngày kết thúc không được trước ngày bắt đầu.")
            event_id = body.get("id")
            if event_id and not re.fullmatch(r"[0-9a-fA-F-]{36}", str(event_id)):
                raise ValueError("Mã kỳ nghỉ không hợp lệ.")
            if any(str(e["id"]) != str(event_id) for e in holiday_rows(start, end)):
                return jsonify(ok=False, message="Khoảng ngày trùng với một kỳ nghỉ đã có. Hãy sửa kỳ nghỉ đó."), 409
            payload = {"title": title, "start_date": start.isoformat(), "end_date": end.isoformat()}
            db = _attendance_db().table(HOLIDAY_TABLE)
            if event_id:
                result = db.update(payload).eq("id", event_id).execute()
                if not result.data:
                    return jsonify(ok=False, message="Không tìm thấy kỳ nghỉ."), 404
            else:
                db.insert(payload).execute()
            return jsonify(ok=True)
        except ValueError as exc:
            return jsonify(ok=False, message=str(exc)), 400
        except Exception as exc:
            if str(getattr(exc, "code", "")) == "23P01":
                return jsonify(ok=False, message="Khoảng ngày trùng với một kỳ nghỉ đã có."), 409
            app.logger.exception("Attendance holidays save failed")
            return jsonify(ok=False, message="Không lưu được lịch nghỉ lễ. Kiểm tra SQL và quyền backend."), 503

    @app.post("/attendance/holidays/delete")
    def attendance_holiday_delete():
        denied = guard()
        if denied:
            return denied
        body = request.get_json(silent=True)
        event_id = body.get("id") if isinstance(body, dict) else None
        if not event_id or not re.fullmatch(r"[0-9a-fA-F-]{36}", str(event_id)):
            return jsonify(ok=False, message="Mã kỳ nghỉ không hợp lệ."), 400
        try:
            _attendance_db().table(HOLIDAY_TABLE).delete().eq("id", event_id).execute()
            return jsonify(ok=True)
        except Exception:
            app.logger.exception("Attendance holidays delete failed")
            return jsonify(ok=False, message="Không xóa được kỳ nghỉ."), 503

    def leave_rows(first, last, licenses=None):
        def query():
            return (_attendance_db().table(TABLE)
                    .select("student_license,leave_date,reason")
                    .gte("leave_date", first.isoformat()).lte("leave_date", last.isoformat())
                    .order("leave_date").order("student_license"))
        if licenses is None:
            return _pages(query)
        # Chỉ truy vấn nghỉ phép của hội viên HLV được phép xem.
        # Chia nhóm để tránh URL quá dài khi lớp có nhiều võ sinh.
        codes = sorted(set(licenses))
        result = []
        for i in range(0, len(codes), 80):
            chunk = codes[i:i+80]
            result.extend(_pages(lambda: query().in_("student_license", chunk)))
        return result

    # Manual attendance: một bản ghi / võ sinh / ngày / lớp thực tế / ca thực tế.
    PRESENT_TABLE = "attendance_present"
    MANUAL_CLASSES = {"246": ("2 - 4 - 6", {2, 4, 6}),
                      "357": ("3 - 5 - 7", {3, 5, 7}),
                      "weekend": ("T7 - CN", {7, 8})}

    def manual_class_keys(coach):
        scope = get_coach_classroom_web(coach)
        return list(MANUAL_CLASSES) if scope == "*" else [
            k for k, (label, _) in MANUAL_CLASSES.items() if label == scope]

    def manual_days(value):
        return {7 if d == "T7" else 8 if d == "CN" else d
                for d in get_classroom_day_set_web(value)}

    def manual_default(keys, now):
        weekday = now.weekday() + 2
        mins = now.hour * 60 + now.minute
        available = [k for k in keys if weekday in MANUAL_CLASSES[k][1]]
        if "weekend" in available and (weekday == 8 or mins < 17 * 60):
            cls = "weekend"
        else:
            cls = next((k for k in available if k != "weekend"), available[0] if available else keys[0])
        return cls, 1 if cls == "weekend" or mins < 19 * 60 + 30 else 2

    def present_rows(first, last, licenses=None):
        def query():
            return (_attendance_db().table(PRESENT_TABLE)
                    .select("student_license,attendance_date,session_class,session_shift")
                    .gte("attendance_date", first.isoformat()).lte("attendance_date", last.isoformat())
                    .order("attendance_date").order("student_license")
                    .order("session_class").order("session_shift"))
        if licenses is None:
            return _pages(query)
        codes = sorted(set(licenses))
        return [row for i in range(0, len(codes), 80)
                for row in _pages(lambda: query().in_("student_license", codes[i:i+80]))]

    def manual_present_codes(on_date, cls, shift):
        return {r["student_license"] for r in _pages(
            lambda: _attendance_db().table(PRESENT_TABLE).select("student_license")
            .eq("attendance_date", on_date.isoformat()).eq("session_class", cls)
            .eq("session_shift", shift).order("student_license"))}

    def manual_session(coach, body, now, kiosk_manual=False):
        keys = manual_class_keys(coach)
        if not keys:
            raise ValueError("HLV chưa được gán lớp điểm danh.")
        default_class, default_shift = manual_default(keys, now)
        cls = str(body.get("classroom") or default_class)
        raw_shift = body.get("shift")
        shift = int(raw_shift) if raw_shift is not None else (1 if cls == "weekend" else default_shift)
        if cls not in keys or shift not in (1, 2) or (cls == "weekend" and shift != 1):
            raise ValueError("Lớp hoặc ca không thuộc quyền phụ trách.")
        if not kiosk_manual and now.weekday() + 2 not in MANUAL_CLASSES[cls][1]:
            raise ValueError("Lớp này không có lịch tập hôm nay.")
        return cls, shift

    @app.get("/coach/attendance/manual")
    def coach_manual_attendance():
        coach, denied = coach_guard()
        if denied:
            return denied
        return manual_data(coach, request.args)

    def manual_data(coach, args, kiosk_manual=False):
        now = datetime.now(VN_TZ)
        keys = manual_class_keys(coach)
        if not keys:
            return jsonify(ok=False, message="HLV chưa được gán lớp."), 403
        default_class, default_shift = manual_default(keys, now)
        options = [{"key": k, "label": MANUAL_CLASSES[k][0],
                    "available": now.weekday()+2 in MANUAL_CLASSES[k][1]} for k in keys]
        try:
            holiday = holiday_today(now.date())
        except Exception:
            return jsonify(ok=False, message="Không kiểm tra được lịch nghỉ lễ. Vui lòng liên hệ Admin."), 503
        if holiday:
            return jsonify(ok=True, date=now.date().isoformat(), time=now.isoformat(),
                           classes=options, classroom=default_class, shift=default_shift,
                           students=[], present_codes=[], count=0, blocked=True,
                           holiday=holiday, message=holiday_message(holiday))
        try:
            cls, shift = manual_session(coach, args, now, kiosk_manual=kiosk_manual)
        except (ValueError, TypeError) as exc:
            # Ngày không có lớp: vẫn cho UI thấy bộ chọn, không ghi điểm danh.
            return jsonify(ok=True, date=now.date().isoformat(), time=now.isoformat(),
                           classes=options, classroom=default_class, shift=default_shift,
                           students=[], count=0, blocked=True, message=str(exc))
        try:
            rows = manual_present_codes(now.date(), cls, shift)
            q = _norm(args.get("q", ""))[:100]
            if q and len(q) < 2:
                return jsonify(ok=False, message="Nhập ít nhất 2 ký tự để tìm toàn CLB."), 400
            result = []
            for s in active_students(include_inactive=bool(q)):
                scheduled = (now.weekday()+2 in manual_days(s["classroom"])
                             and (cls == "weekend" and normalize_student_classroom_web(s["classroom"]) == "T7 - CN"
                                  or cls != "weekend" and normalize_student_classroom_web(s["classroom"]) != "T7 - CN"
                                  and _norm(s["timeclass"]).replace(" ", "") == f"ca{shift}"))
                if kiosk_manual:
                    # Bộ lọc thủ công chọn theo lớp ĐĂNG KÝ, không phụ thuộc thứ hôm nay.
                    # Lớp ghép 2-4-7 được hiển thị trong cả 246 và 357.
                    is_weekend = normalize_student_classroom_web(s["classroom"]) == "T7 - CN"
                    scheduled = (is_weekend if cls == "weekend" else
                                 not is_weekend and bool(manual_days(s["classroom"]) & MANUAL_CLASSES[cls][1])
                                 and _norm(s["timeclass"]).replace(" ", "") == f"ca{shift}")
                # Ca cuối tuần sáng: học viên lớp T7-CN; học viên học bù tìm theo tên/mã.
                if q:
                    if q not in _norm(s["name"]) and q not in _norm(s["license"]):
                        continue
                elif not scheduled and s["license"] not in rows:
                    continue
                result.append({k: s[k] for k in ("license", "name", "classroom", "timeclass")} |
                              {"present": s["license"] in rows, "scheduled": scheduled, "inactive": s["inactive"]})
            return jsonify(ok=True, date=now.date().isoformat(), time=now.isoformat(),
                           classes=options, classroom=cls, shift=shift, students=result,
                           count=len(rows), present_codes=sorted(rows), blocked=False)
        except Exception as exc:
            app.logger.warning("Manual attendance read failed (%s)", type(exc).__name__)
            return jsonify(ok=False, message="Không tải được điểm danh. Kiểm tra SQL và kết nối backend."), 503

    @app.post("/coach/attendance/manual")
    def coach_manual_attendance_save():
        """Lưu danh sách thay đổi của đúng một ca, không ghi đè toàn bộ ca."""
        coach, denied = coach_guard()
        if denied:
            return denied
        return manual_write(coach, request.get_json(silent=True))

    def manual_write(coach, body, kiosk_manual=False):
        now = datetime.now(VN_TZ)
        if not isinstance(body, dict):
            return jsonify(ok=False, message="Dữ liệu điểm danh không hợp lệ."), 400
        if body.get("date") != now.date().isoformat():
            return jsonify(ok=False, message="Đã sang ngày mới. Liên hệ Admin để xử lý bản nháp chưa lưu."), 409
        # Tương thích template cũ khi cập nhật app.py trước template.
        legacy = "items" not in body
        items = [body] if legacy else body.get("items")
        if not isinstance(items, list) or not 1 <= len(items) <= 500:
            return jsonify(ok=False, message="Mỗi lần lưu từ 1 đến 500 thay đổi."), 400
        try:
            holiday = holiday_today(now.date())
            if holiday:
                return jsonify(ok=False, holiday=holiday, message=holiday_message(holiday) + " Bản nháp chưa được lưu."), 409
            if not body.get("classroom") or body.get("shift") is None:
                raise ValueError("Thiếu lớp hoặc ca.")
            cls, shift = manual_session(coach, body, now, kiosk_manual=kiosk_manual)
            changes = {}
            for item in items:
                if not isinstance(item, dict) or type(item.get("present")) is not bool:
                    raise ValueError("Trạng thái điểm danh không hợp lệ.")
                code = item.get("license")
                if not isinstance(code, str) or not code.strip() or len(code) > 200:
                    raise ValueError("Mã võ sinh không hợp lệ.")
                code = code.strip()
                if code in changes:
                    raise ValueError("Danh sách có mã võ sinh trùng.")
                changes[code] = item["present"]
            valid = {s["license"]: s for s in active_students(include_inactive=True)}
            if any(code not in valid for code in changes):
                return jsonify(ok=False, message="Có võ sinh không tồn tại. Bản nháp chưa được xác nhận."), 404
            actor = str(coach.get("coach_code") or session.get("coach_code") or "").strip()
            if not actor:
                return jsonify(ok=False, message="Không xác định được mã HLV."), 403
            db = _attendance_db()
            # Chỉ batch có võ sinh trở lại mới cần RPC mới. Điểm danh thông
            # thường vẫn hoạt động với bảng attendance_present đã có.
            has_return = any(present and valid[code]["inactive"] for code, present in changes.items())
            if has_return:
                db.rpc("attendance_save_with_return", {
                    "p_date": now.date().isoformat(), "p_class": cls, "p_shift": shift,
                    "p_actor": actor,
                    "p_changes": [{"license": code, "present": present}
                                  for code, present in changes.items()],
                }).execute()
            else:
                rows = [{"student_license": code, "attendance_date": now.date().isoformat(),
                         "session_class": cls, "session_shift": shift, "marked_by": actor,
                         "marked_at": now.isoformat()} for code, present in changes.items() if present]
                removed = [code for code, present in changes.items() if not present]
                if rows:
                    db.table(PRESENT_TABLE).upsert(rows,
                        on_conflict="student_license,attendance_date,session_class,session_shift",
                        ignore_duplicates=True).execute()
                for i in range(0, len(removed), 80):
                    db.table(PRESENT_TABLE).delete().eq("attendance_date", now.date().isoformat()).eq(
                        "session_class", cls).eq("session_shift", shift).in_("student_license", removed[i:i+80]).execute()
            codes = manual_present_codes(now.date(), cls, shift)
            result = dict(ok=True, count=len(codes), present_codes=sorted(codes), saved=len(changes))
            if legacy:
                result["present"] = body["present"]
            return jsonify(**result)
        except (ValueError, TypeError) as exc:
            return jsonify(ok=False, message=str(exc)), 400
        except Exception as exc:
            code = getattr(exc, "code", None)
            if not code and exc.args and isinstance(exc.args[0], dict):
                code = exc.args[0].get("code")
            code = str(code or type(exc).__name__)
            if not re.fullmatch(r"[A-Za-z0-9_]{1,64}", code):
                code = "UNKNOWN"
            app.logger.warning("Manual attendance batch write failed (code=%s)", code)
            if code in ("PGRST202", "42883"):
                message = "Chưa cài hàm lưu võ sinh quay lại trên Supabase. Admin cần chạy attendance_return.sql."
            elif code == "42501":
                message = "Backend thiếu quyền lưu điểm danh. Admin kiểm tra quyền Supabase và cấu hình service role."
            else:
                message = "Máy chủ chưa xác nhận lưu điểm danh."
            return jsonify(ok=False, message=f"{message} (Mã lỗi: {code}) Bản nháp vẫn được giữ."), 503

    # ---------------------------------------------------------
    # iPad kiosk: không đăng nhập tài khoản, kích hoạt thiết bị một lần.
    # Không mở API danh sách võ sinh ra Internet công cộng.
    # ---------------------------------------------------------
    KIOSK_COOKIE = "hhd_attendance_device"
    KIOSK_TTL = 180 * 24 * 60 * 60

    def kiosk_secret():
        value = _env_clean("ATTENDANCE_KIOSK_TOKEN")
        return value if len(value) >= 32 else ""

    def kiosk_device():
        # Cookie riêng ký HMAC với thời hạn rõ ràng, không phải cookie login.
        raw = request.cookies.get(KIOSK_COOKIE, "")
        if not kiosk_secret() or len(raw) > 200:
            return None
        parts = raw.split(".")
        if len(parts) != 3:
            return None
        device, expires, signature = parts
        if not re.fullmatch(r"[a-f0-9]{32}", device) or not re.fullmatch(r"[0-9]{1,12}", expires):
            return None
        if int(expires) <= int(datetime.now(VN_TZ).timestamp()):
            return None
        if not hmac.compare_digest(signature.encode(), kiosk_digest("cookie", device, expires).encode()):
            return None
        return device

    def kiosk_digest(purpose, device, *parts):
        message = "|".join((purpose, device, *map(str, parts)))
        return hmac.new(kiosk_secret().encode(), message.encode(), hashlib.sha256).hexdigest()

    def kiosk_response(result):
        response = app.make_response(result)
        response.headers["Cache-Control"] = "no-store, private"
        response.headers["X-Content-Type-Options"] = "nosniff"
        response.headers["X-Frame-Options"] = "DENY"
        response.headers["Referrer-Policy"] = "no-referrer"
        return response

    def kiosk_guard():
        device = kiosk_device()
        if not device:
            return None, kiosk_response((jsonify(ok=False, message="Thiết bị chưa kích hoạt hoặc đã hết hạn. Tải lại trang để kích hoạt."), 401))
        supplied = request.headers.get("X-Attendance-CSRF", "")
        if not supplied or not hmac.compare_digest(supplied.encode(), kiosk_digest("csrf", device).encode()):
            return None, kiosk_response((jsonify(ok=False, message="Phiên thiết bị không hợp lệ. Tải lại trang."), 403))
        return device, None

    def kiosk_coach(device):
        # Chỉ dùng nội bộ tại hai API kiosk, KHÔNG cấp quyền đăng nhập HLV.
        return {"role": "HLV Trưởng", "coach_code": "kiosk:" + device[:16]}

    def kiosk_slots(day):
        # Giờ mở điểm danh (giờ Việt Nam), khác giờ tập hiển thị.
        # Ca 1 hết phút 19:15, chuyển ca đúng 19:16; ca 2 đóng 21:20.
        # Khoảng thời gian nửa mở [start, end); ca sáng đóng đúng 11:00.
        weekday = day.weekday() + 2
        slots = []
        if weekday in (7, 8):
            slots.append(("weekend", 1, "08:00", "11:00", "08:30 – 10:30"))
        if weekday in (2, 4, 6, 3, 5, 7):
            cls = "246" if weekday in (2, 4, 6) else "357"
            slots.extend([(cls, 1, "17:00", "19:16", "Ca 1 · 18:00 – 19:30"),
                          (cls, 2, "19:16", "21:20", "Ca 2 · 19:30 – 21:00")])
        def at(value):
            hour, minute = map(int, value.split(":"))
            return datetime(day.year, day.month, day.day, hour, minute, tzinfo=VN_TZ)
        return [{"date": day.isoformat(), "classroom": cls, "shift": shift,
                 "class_label": MANUAL_CLASSES[cls][0], "shift_label": label,
                 "start": at(start), "end": at(end)}
                for cls, shift, start, end, label in slots]

    def kiosk_schedule(now):
        today = kiosk_slots(now.date())
        for slot in today:
            if slot["start"] <= now < slot["end"]:
                return slot, slot, slot["end"]
        for offset in range(8):
            for slot in kiosk_slots(now.date() + timedelta(days=offset)):
                if slot["start"] > now:
                    # Ngoài giờ: ưu tiên hiển thị ca sắp tới, không trả danh sách.
                    return None, slot, slot["start"]
        return None, None, now + timedelta(minutes=1)

    @app.get("/attendance-app")
    def attendance_app():
        device = kiosk_device()
        return kiosk_response(render_template("attendance_app.html", kiosk_ready=bool(device),
            kiosk_configured=bool(kiosk_secret()), kiosk_error="",
            kiosk_csrf=kiosk_digest("csrf", device) if device else ""))

    @app.post("/attendance-app/activate")
    def attendance_app_activate():
        secret = kiosk_secret()
        submitted = str(request.form.get("activation_code", ""))
        # Mã nhập trên iPad độc lập với khóa ký cookie và token.
        # Nếu chưa đặt mã riêng, giữ hành vi cũ để tương thích cấu hình hiện tại.
        activation_code = _env_clean("ATTENDANCE_KIOSK_ACTIVATION_CODE") or secret
        if not secret or len(submitted) > 512 or not hmac.compare_digest(submitted.encode(), activation_code.encode()):
            return kiosk_response((render_template("attendance_app.html", kiosk_ready=False,
                kiosk_configured=bool(secret), kiosk_error="Mã kích hoạt không đúng hoặc chưa được cấu hình.",
                kiosk_csrf=""), 403))
        device = secrets.token_hex(16)
        response = kiosk_response(redirect(url_for("attendance_app"), code=303))
        expires = str(int(datetime.now(VN_TZ).timestamp()) + KIOSK_TTL)
        cookie = ".".join((device, expires, kiosk_digest("cookie", device, expires)))
        response.set_cookie(KIOSK_COOKIE, cookie,
            max_age=KIOSK_TTL, httponly=True, samesite="Strict",
            secure=_env_clean("ATTENDANCE_KIOSK_ALLOW_INSECURE") != "1",
            path="/attendance-app")
        return response

    @app.get("/attendance-app/data")
    def attendance_app_data():
        device, denied = kiosk_guard()
        if denied:
            return denied
        now = datetime.now(VN_TZ)
        try:
            holiday = holiday_today(now.date())
        except Exception:
            return kiosk_response((jsonify(ok=False, message="Không kiểm tra được lịch nghỉ lễ. Vui lòng liên hệ Admin."), 503))
        if holiday:
            cls, shift = manual_default(list(MANUAL_CLASSES), now)
            midnight = (now + timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0)
            return kiosk_response(jsonify(ok=True, blocked=True, date=now.date().isoformat(),
                time=now.isoformat(), transition_at=midnight.isoformat(),
                classroom=cls, shift=shift, class_label=MANUAL_CLASSES[cls][0],
                shift_label="", students=[], present_codes=[], count=0,
                holiday=holiday, message=holiday_message(holiday)))
        slot, display, transition = kiosk_schedule(now)
        cls = request.args.get("classroom")
        raw_shift = request.args.get("shift")
        manual = cls is not None or raw_shift is not None
        if manual:
            if cls not in MANUAL_CLASSES or raw_shift not in ("1", "2") or (cls == "weekend" and raw_shift != "1"):
                return kiosk_response((jsonify(ok=False, message="Lớp hoặc ca không hợp lệ."), 400))
            shift = int(raw_shift)
            label = ("08:30 – 10:30" if cls == "weekend" else
                     "Ca 1 · 18:00 – 19:30" if shift == 1 else "Ca 2 · 19:30 – 21:00")
            slot = {"date": now.date().isoformat(), "classroom": cls, "shift": shift,
                    "class_label": MANUAL_CLASSES[cls][0], "shift_label": label}
            # Đổi thủ công chỉ cho ngày hiện tại; đến mốc lịch kế tiếp trở lại tự động.
            midnight = (now + timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0)
            transition = min(transition, midnight)
        if not slot:
            return kiosk_response(jsonify(ok=True, blocked=True, date=now.date().isoformat(),
                time=now.isoformat(), transition_at=transition.isoformat(),
                classroom=display["classroom"] if display else "",
                shift=display["shift"] if display else 1,
                class_label=display["class_label"] if display else "—",
                shift_label=display["shift_label"] if display else "—",
                next_date=display["date"] if display else "",
                students=[], present_codes=[], count=0,
                message="Chưa đến giờ chấm công. Bảng sẽ tự mở khi bắt đầu ca."))
        data_response = app.make_response(manual_data(kiosk_coach(device), {
            "classroom": slot["classroom"], "shift": slot["shift"],
            "q": request.args.get("q", ""),
        }, kiosk_manual=manual))
        if data_response.status_code != 200:
            return kiosk_response(data_response)
        data = data_response.get_json()
        if isinstance(data, dict) and data.get("holiday"):
            midnight = (now + timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0)
            data.update(class_label=MANUAL_CLASSES[data["classroom"]][0],
                        transition_at=midnight.isoformat())
            return kiosk_response(jsonify(**data))
        if not isinstance(data, dict) or data.get("blocked"):
            return kiosk_response(data_response)
        data.update(class_label=slot["class_label"], shift_label=slot["shift_label"],
            transition_at=transition.isoformat(),
            slot_token=kiosk_digest("slot", device, slot["date"], slot["classroom"], slot["shift"]),
            )
        return kiosk_response(jsonify(**data))

    @app.post("/attendance-app/save")
    def attendance_app_save():
        device, denied = kiosk_guard()
        if denied:
            return denied
        body = request.get_json(silent=True)
        if not isinstance(body, dict):
            return kiosk_response((jsonify(ok=False, message="Dữ liệu không hợp lệ."), 400))
        now = datetime.now(VN_TZ)
        cls = body.get("classroom")
        shift = body.get("shift")
        day = body.get("date")
        sent = body.get("slot_token")
        if not isinstance(cls, str) or type(shift) is not int or not isinstance(day, str) or not isinstance(sent, str):
            return kiosk_response((jsonify(ok=False, message="Thiếu thông tin ca."), 400))
        # Chỉ ca hợp lệ của ngày hiện tại và token đã được API cấp cho thiết bị này.
        # Lựa chọn thủ công có thể ngoài giờ; không cho sửa ngày cũ hoặc tự tạo token.
        valid_slot = cls in MANUAL_CLASSES and shift in (1, 2) and (cls != "weekend" or shift == 1)
        if day != now.date().isoformat() or not valid_slot or not hmac.compare_digest(
                sent.encode(), kiosk_digest("slot", device, day, cls, shift).encode()):
            return kiosk_response((jsonify(ok=False, message="Ca không hợp lệ hoặc đã sang ngày mới. Bản nháp chưa được lưu."), 409))
        return kiosk_response(manual_write(kiosk_coach(device), body, kiosk_manual=True))

    @app.get("/student-portal/attendance-month")
    def student_portal_attendance_month():
        """Lịch cá nhân: chỉ đọc dữ liệu của mã hội viên đang đăng nhập."""
        headers = {"Cache-Control": "no-store, private"}
        student = require_student_login()
        if not student:
            return jsonify(ok=False, message="Vui lòng đăng nhập lại."), 401, headers
        license_code = str(student.get("license") or "").strip()
        if not license_code:
            return jsonify(ok=False, message="Không xác định được mã hội viên."), 403, headers

        now = _today()
        year = _number(request.args.get("year"), now.year, 1900, 2199)
        month = _number(request.args.get("month"), now.month, 1, 12)
        last_day = calendar.monthrange(year, month)[1]
        first, last = date(year, month, 1), date(year, month, last_day)
        classroom = str(student.get("classroom") or "").strip()
        schedule = {7 if d == "T7" else 8 if d == "CN" else d
                    for d in get_classroom_day_set_web(classroom)}
        try:
            # Không lấy lý do nghỉ hay thông tin võ sinh khác ra trình duyệt.
            leaves = _pages(lambda: _attendance_db().table(TABLE)
                .select("student_license,leave_date")
                .eq("student_license", license_code)
                .gte("leave_date", first.isoformat()).lte("leave_date", last.isoformat())
                .order("leave_date"))
            leave_dates = {r["leave_date"] for r in leaves
                           if r.get("student_license") == license_code and r.get("leave_date")}
        except Exception as exc:
            app.logger.warning("Student attendance calendar: %s", _attendance_error(exc))
            return jsonify(ok=False, message="Chưa tải được lịch điểm danh. Vui lòng thử lại sau."), 503, headers

        try:
            present_dates = {r["attendance_date"] for r in present_rows(first, last, [license_code])}
            holidays = holiday_map_for(first, last)
        except Exception as exc:
            app.logger.warning("Student present calendar: %s", type(exc).__name__)
            return jsonify(ok=False, message="Chưa tải được lịch điểm danh. Vui lòng thử lại sau."), 503, headers
        # Mỗi ngày chỉ tính một ngày đã tập, kể cả tập nhiều ca.
        days = []
        for day in range(1, last_day + 1):
            current = date(year, month, day)
            event = holidays.get(current.isoformat())
            days.append({
                "day": day, "date": current.isoformat(),
                "holiday": event,
                "weekday": ("T2", "T3", "T4", "T5", "T6", "T7", "CN")[current.weekday()],
                "scheduled": not event and current.weekday() + 2 in schedule,
                "today": current == now,
                "status": ("holiday" if event else "present" if current.isoformat() in present_dates else "leave" if current.isoformat() in leave_dates else ""),
            })
        return jsonify(ok=True, month=month, year=year, current_year=now.year,
                       classroom=classroom, fixed_schedule=bool(schedule), days=days), 200, headers

    @app.get("/attendance")
    def attendance():
        if session.get("admin_logged_in") is not True:
            return redirect(url_for("admin_login", next="/attendance"))
        return render_attendance()

    @app.get("/coach/attendance")
    def coach_attendance():
        coach = require_coach_login()
        if not coach:
            return redirect(url_for("coach_login"))
        return render_attendance(coach)

    def render_attendance(coach=None):
        coach_mode = coach is not None
        coach_classroom = get_coach_classroom_web(coach) if coach_mode else ""
        now = _today()
        year = _number(request.args.get("year"), now.year, 1900, 2199)
        month = _number(request.args.get("month"), now.month, 1, 12)
        last_day = calendar.monthrange(year, month)[1]
        day = _number(request.args.get("day"), 0, 0, last_day)
        q = request.args.get("q", "").strip()
        birth_year = ""  # Bộ lọc năm sinh đã bỏ ở cả Admin và Coach.
        gender = "" if coach_mode else request.args.get("gender", "").strip()
        classroom = "" if coach_mode else request.args.get("classroom", "").strip()
        error = ""
        students = []
        leave_map = {}
        try:
            if coach_mode and not coach_classroom:
                error = "Tài khoản HLV chưa được gán lớp. Vui lòng liên hệ Admin."
            else:
                students = coach_scope(coach) if coach_mode else active_students()
        except Exception:
            app.logger.exception("Attendance: cannot load students")
            error = "Không tải được danh sách hội viên."
        if not error:
            try:
                first, last = date(year, month, 1), date(year, month, last_day)
                allowed_codes = {s["license"] for s in students} if coach_mode else None
                leaves = leave_rows(first, last, allowed_codes)
                for record in leaves:
                    if allowed_codes is None or record["student_license"] in allowed_codes:
                        leave_map[(record["student_license"], record["leave_date"])] = record["reason"]
            except Exception as exc:
                error = _attendance_error(exc)
                app.logger.warning("Attendance: cannot load time off — %s", error)
                if coach_mode:
                    error = "Không tải được nghỉ phép. Vui lòng liên hệ Admin."
        present_map = {}
        try:
            first, last = date(year, month, 1), date(year, month, last_day)
            # HLV xem điểm danh võ sinh thuộc lớp và các võ sinh học bù tại lớp mình.
            records = present_rows(first, last)
            if coach_mode:
                own_codes = {s["license"] for s in students}
                keys = set(manual_class_keys(coach))
                extra_codes = {r["student_license"] for r in records if r["session_class"] in keys} - own_codes
                if extra_codes:
                    students.extend(s for s in active_students() if s["license"] in extra_codes)
                records = [r for r in records if r["student_license"] in own_codes or r["session_class"] in keys]
            for r in records:
                key = (r["student_license"], r["attendance_date"])
                label = MANUAL_CLASSES.get(r["session_class"], (r["session_class"], set()))[0]
                present_map.setdefault(key, []).append(f"{label} · Ca {r['session_shift']}")
        except Exception as exc:
            app.logger.warning("Attendance present read: %s", type(exc).__name__)
            error = (error + " " if error else "") + "Không tải được điểm danh. Kiểm tra bảng attendance_present."
        needle = _norm(q)
        visible = [s for s in students if
                   (not needle or needle in _norm(s["name"]) or needle in _norm(s["license"]))
                   and (not birth_year or s["birth_year"] == birth_year)
                   and (not gender or s["gender"] == gender)
                   and (not classroom or s["classroom"] == classroom)]
        try:
            holidays = holiday_map_for(date(year, month, 1), date(year, month, last_day))
        except Exception:
            holidays = {}
            error = (error + " " if error else "") + "Không tải được lịch nghỉ lễ. Kiểm tra attendance_holidays.sql."
        days = [day] if day else range(1, last_day + 1)
        columns = [{"day": d, "key": date(year, month, d).isoformat(),
                    "weekday": ("T2", "T3", "T4", "T5", "T6", "T7", "CN")[date(year, month, d).weekday()],
                    "today": date(year, month, d) == now,
                    "holiday": holidays.get(date(year, month, d).isoformat())} for d in days]
        column_groups = []
        for c in columns:
            event = c["holiday"]
            if event and column_groups and column_groups[-1]["holiday"] == event:
                column_groups[-1]["columns"].append(c)
            else:
                column_groups.append({"holiday": event, "columns": [c]})
        return render_template("coach_attendance.html" if coach_mode else "attendance.html",
            coach=coach, active_page="coach_attendance" if coach_mode else "attendance",
            coach_class_label=("Tất cả lớp" if coach_classroom == "*" else coach_classroom or "Chưa gán lớp"),
            students=visible, all_students=students,
            columns=columns, column_groups=column_groups, leave_map=leave_map, present_map=present_map, error=error, csrf=token(coach_mode),
            today=now.isoformat(), year=year, month=month, day=day, last_day=last_day,
            q=q, birth_year=birth_year, gender=gender, classroom=classroom,
            years=sorted(set(range(now.year - 5, now.year + 6)) | {year}, reverse=True),
            birth_years=sorted({s["birth_year"] for s in students if s["birth_year"]}, reverse=True),
            genders=sorted({s["gender"] for s in students if s["gender"]}),
            classrooms=sorted({s["classroom"] for s in students if s["classroom"]}),
            leave_count=sum(not c["holiday"] and (s["license"], c["key"]) in leave_map for s in visible for c in columns))

    @app.post("/attendance/time-off")
    def attendance_time_off():
        denied = guard()
        if denied:
            return denied
        return save_time_off()

    @app.post("/coach/attendance/time-off")
    def coach_attendance_time_off():
        coach, denied = coach_guard()
        if denied:
            return denied
        return jsonify(ok=False, message="HLV chỉ xem nghỉ phép. Vui lòng liên hệ Admin."), 403

    def save_time_off(coach=None):
        coach_mode = coach is not None
        body = request.get_json(silent=True)
        items = body.get("items") if isinstance(body, dict) else None
        if not isinstance(items, list) or not 1 <= len(items) <= 100:
            return jsonify(ok=False, message="Chọn từ 1 đến 100 lượt nghỉ."), 400
        try:
            valid_students = {s["license"] for s in (coach_scope(coach) if coach_mode else active_students())}
            payload, seen = [], set()
            for item in items:
                if not isinstance(item, dict):
                    raise ValueError("Dữ liệu nghỉ không hợp lệ.")
                license_code = str(item.get("license") or "").strip()
                if license_code not in valid_students:
                    if coach_mode:
                        return jsonify(ok=False, message="Hội viên không thuộc lớp HLV phụ trách hoặc đã ngừng hoạt động."), 403
                    raise ValueError("Có hội viên không tồn tại hoặc đã ngừng hoạt động.")
                leave_date = _parse_date(item.get("date"))
                if holiday_today(leave_date):
                    raise ValueError("Ngày này CLB nghỉ lễ, không cần đăng ký nghỉ phép.")
                reason = item.get("reason")
                if not isinstance(reason, str) or not 1 <= len(reason.strip()) <= 500:
                    raise ValueError("Lý do nghỉ phải từ 1 đến 500 ký tự.")
                key = (license_code, leave_date)
                if key in seen:
                    raise ValueError("Trùng hội viên và ngày nghỉ trong danh sách.")
                seen.add(key)
                payload.append(dict(student_license=license_code, leave_date=leave_date.isoformat(),
                                    reason=reason.strip(), updated_at=datetime.now(timezone.utc).isoformat(),
                                    updated_by=("coach:" + str(coach.get("coach_code") or session.get("coach_code") or "")
                                                if coach_mode else str(session.get("admin_id") or session.get("admin_username") or "admin"))))
            # Một batch, khóa duy nhất trong DB bảo đảm mỗi HV/ngày chỉ có một ô P.
            _attendance_db().table(TABLE).upsert(payload, on_conflict="student_license,leave_date").execute()
            flash(f"Đã lưu {len(payload)} lượt nghỉ có phép.", "success")
            return jsonify(ok=True, message="Đã lưu nghỉ phép.")
        except ValueError as exc:
            return jsonify(ok=False, message=str(exc)), 400
        except Exception as exc:
            error = _attendance_error(exc)
            app.logger.warning("Attendance: save failed — %s", error)
            return jsonify(ok=False, message="Không lưu được nghỉ phép. Vui lòng liên hệ Admin." if coach_mode else error), 500

    @app.post("/attendance/time-off/delete")
    def attendance_time_off_delete():
        denied = guard()
        if denied:
            return denied
        return delete_time_off()

    @app.post("/coach/attendance/time-off/delete")
    def coach_attendance_time_off_delete():
        coach, denied = coach_guard()
        if denied:
            return denied
        return jsonify(ok=False, message="HLV chỉ xem nghỉ phép. Vui lòng liên hệ Admin."), 403

    def delete_time_off(coach=None):
        coach_mode = coach is not None
        body = request.get_json(silent=True)
        try:
            if not isinstance(body, dict):
                raise ValueError("Dữ liệu không hợp lệ.")
            license_code = str(body.get("license") or "").strip()
            if not license_code:
                raise ValueError("Thiếu mã hội viên.")
            if coach_mode and license_code not in {s["license"] for s in coach_scope(coach)}:
                return jsonify(ok=False, message="Hội viên không thuộc lớp HLV phụ trách hoặc đã ngừng hoạt động."), 403
            leave_date = _parse_date(body.get("date"))
            _attendance_db().table(TABLE).delete().eq("student_license", license_code).eq(
                "leave_date", leave_date.isoformat()).execute()
            flash("Đã hủy nghỉ phép.", "success")
            return jsonify(ok=True)
        except ValueError as exc:
            return jsonify(ok=False, message=str(exc)), 400
        except Exception as exc:
            error = _attendance_error(exc)
            app.logger.warning("Attendance: delete failed — %s", error)
            return jsonify(ok=False, message="Không hủy được nghỉ phép. Vui lòng liên hệ Admin." if coach_mode else error), 500

    # =========================================================
    # COACH NOTIFICATIONS - thông báo nghỉ phép của Admin
    # =========================================================
    NOTICE_READS = "coach_attendance_notice_reads"
    NOTICE_COLUMNS = "id,student_license,leave_date,reason,admin_notice_at,admin_notice_version"

    def notice_expiry(leave_date):
        return _parse_date(leave_date) + timedelta(days=3)

    def notice_datetime(value):
        try:
            parsed = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
            if parsed.tzinfo is None:
                parsed = parsed.replace(tzinfo=timezone.utc)
            return parsed.astimezone(VN_TZ).strftime("%H:%M · %d/%m/%Y")
        except (TypeError, ValueError):
            return ""

    def visible_notice_rows(coach, notice_id=None):
        # Scope remains server-side, including popup/detail requests.
        students_by_code = {s["license"]: s for s in coach_scope(coach)}
        codes = sorted(students_by_code)
        cutoff = (_today() - timedelta(days=3)).isoformat()
        result = []
        for i in range(0, len(codes), 80):
            group = codes[i:i+80]
            def query():
                q = (_attendance_db().table(TABLE).select(NOTICE_COLUMNS)
                    .in_("student_license", group).gte("leave_date", cutoff)
                    .order("leave_date").order("id"))
                if notice_id:
                    q = q.eq("id", notice_id)
                return q
            for row in _pages(query):
                if (row.get("student_license") in students_by_code
                    and row.get("admin_notice_version") and row.get("admin_notice_at")
                    and row.get("leave_date") and notice_expiry(row["leave_date"]) >= _today()):
                    result.append(row)
        return result, students_by_code

    def read_versions(coach_code, notice_ids):
        result = {}
        codes = sorted(set(notice_ids))
        for i in range(0, len(codes), 80):
            group = codes[i:i+80]
            rows = _pages(lambda: _attendance_db().table(NOTICE_READS)
                .select("attendance_id,read_version")
                .eq("coach_code", coach_code).in_("attendance_id", group)
                .order("attendance_id"))
            for row in rows:
                result[str(row["attendance_id"])] = str(row["read_version"])
        return result

    def notice_summary(row, student, read, detail=False):
        leave_date = _parse_date(row["leave_date"])
        data = {
            "id": str(row["id"]),
            "name": student["name"],
            "leave_date": leave_date.strftime("%d/%m/%Y"),
            "expires_on": notice_expiry(row["leave_date"]).isoformat(),
            "notice_time": notice_datetime(row.get("admin_notice_at")),
            "notice_sort": str(row.get("admin_notice_at") or ""),
            "read": bool(read),
        }
        if detail:
            data.update(
                license=student["license"],
                classroom=student["classroom"],
                timeclass=student["timeclass"],
                reason=str(row.get("reason") or ""),
            )
        return data

    @app.get("/coach/notifications/unread-count")
    def coach_notification_unread_count():
        """Only count notices the logged-in coach is entitled to see."""
        headers = {"Cache-Control": "no-store, private"}
        coach = require_coach_login()
        if not coach:
            return jsonify(ok=False), 401, headers
        if not get_coach_classroom_web(coach):
            return jsonify(ok=True, unread=0), 200, headers
        try:
            coach_code = str(coach.get("coach_code") or session.get("coach_code") or "")
            if not coach_code:
                return jsonify(ok=False), 403, headers
            rows, _ = visible_notice_rows(coach)
            versions = read_versions(coach_code, [str(r["id"]) for r in rows])
            unread = sum(versions.get(str(r["id"])) != str(r["admin_notice_version"]) for r in rows)
            return jsonify(ok=True, unread=unread), 200, headers
        except Exception as exc:
            app.logger.warning("Coach notification count: %s", _attendance_error(exc))
            return jsonify(ok=False), 500, headers

    @app.get("/coach/notifications")
    def coach_notifications():
        coach = require_coach_login()
        if not coach:
            return redirect(url_for("coach_login"))
        notices = []
        error = ""
        classroom = get_coach_classroom_web(coach)
        if not classroom:
            error = "Tài khoản HLV chưa được gán lớp. Vui lòng liên hệ Admin."
        else:
            try:
                rows, students = visible_notice_rows(coach)
                versions = read_versions(str(coach.get("coach_code") or session.get("coach_code") or ""),
                                         [str(r["id"]) for r in rows])
                for row in rows:
                    seen = versions.get(str(row["id"])) == str(row["admin_notice_version"])
                    notices.append(notice_summary(row, students[row["student_license"]], seen))
                # Mới nhất trong từng nhóm, chưa đọc luôn nằm trên đã đọc.
                notices.sort(key=lambda n: n["notice_sort"], reverse=True)
                notices.sort(key=lambda n: n["read"])
            except Exception as exc:
                app.logger.warning("Coach notifications: %s", _attendance_error(exc))
                error = "Không tải được thông báo nghỉ phép. Kiểm tra migration coach_notifications.sql hoặc liên hệ Admin."
        return render_template("coach_notifications.html", coach=coach,
                active_page="coach_notifications", notices=notices, error=error, csrf=token(coach_mode=True))

    @app.post("/coach/notifications/<notice_id>/read")
    def coach_notification_read(notice_id):
        coach, denied = coach_guard()
        if denied:
            return denied
        try:
            notice_id = str(uuid.UUID(notice_id))
        except (ValueError, TypeError, AttributeError):
            return jsonify(ok=False, message="Thông báo không hợp lệ."), 404
        try:
            rows, students = visible_notice_rows(coach, notice_id)
            if not rows:
                return jsonify(ok=False, message="Thông báo đã hết hạn, đã hủy hoặc không thuộc lớp phụ trách."), 404
            row = rows[0]
            coach_code = str(coach.get("coach_code") or session.get("coach_code") or "")
            if not coach_code:
                return jsonify(ok=False, message="Không xác định được mã HLV."), 403
            _attendance_db().table(NOTICE_READS).upsert({
                "coach_code": coach_code,
                "attendance_id": notice_id,
                "read_version": str(row["admin_notice_version"]),
                "read_at": datetime.now(timezone.utc).isoformat(),
            }, on_conflict="coach_code,attendance_id").execute()
            detail = notice_summary(row, students[row["student_license"]], True, detail=True)
            return jsonify(ok=True, notice=detail)
        except Exception as exc:
            app.logger.warning("Coach notification read: %s", _attendance_error(exc))
            return jsonify(ok=False, message="Không mở được thông báo. Vui lòng tải lại hoặc liên hệ Admin."), 500


register_attendance(app, supabase, is_active)


# ======================== TRA CỨU MÃ HỘI VIÊN ========================
# Public, không đăng nhập. Chỉ trả duy nhất một hồ sơ khi khớp
# họ tên đầy đủ và SĐT đăng ký; không trả danh sách/gợi ý.
def member_lookup_phone(raw):
    raw = str(raw or "").strip()
    if not re.fullmatch(r"[+0-9 ().-]{8,32}", raw):
        return ""
    digits = re.sub(r"\D", "", raw)
    if digits.startswith("0084"):
        digits = "0" + digits[4:]
    elif digits.startswith("84") and len(digits) >= 11:
        digits = "0" + digits[2:]
    return digits if 8 <= len(digits) <= 15 else ""


def member_lookup_allowed():
    """Giới hạn chung giữa các Gunicorn worker cùng máy; không tin header IP từ khách."""
    import sqlite3
    import tempfile
    import time
    key = hashlib.sha256(str(BASE_DIR).encode("utf-8")).hexdigest()[:16]
    root = Path(tempfile.gettempdir()) / ("hhd-lookup-" + key)
    root.mkdir(mode=0o700, exist_ok=True)
    if root.is_symlink() or not root.is_dir():
        raise RuntimeError("Invalid lookup rate directory")
    if hasattr(os, "getuid") and (root.stat().st_uid != os.getuid() or root.stat().st_mode & 0o077):
        raise RuntimeError("Unsafe lookup rate directory")
    peer = hashlib.sha256(str(request.remote_addr or "unknown").encode()).hexdigest()
    bucket = int(time.time()) // 60
    with sqlite3.connect(str(root / "rate.sqlite3"), timeout=3) as conn:
        conn.execute("CREATE TABLE IF NOT EXISTS rate (bucket INTEGER NOT NULL, peer TEXT NOT NULL, hits INTEGER NOT NULL, PRIMARY KEY(bucket,peer))")
        conn.execute("BEGIN IMMEDIATE")
        conn.execute("DELETE FROM rate WHERE bucket < ?", (bucket - 1,))
        hits = conn.execute("SELECT COALESCE(SUM(hits),0) FROM rate WHERE bucket = ? AND peer = ?", (bucket, peer)).fetchone()[0]
        total = conn.execute("SELECT COALESCE(SUM(hits),0) FROM rate WHERE bucket = ?", (bucket,)).fetchone()[0]
        if hits >= 30 or total >= 90:
            return False
        conn.execute("INSERT INTO rate(bucket,peer,hits) VALUES(?,?,1) ON CONFLICT(bucket,peer) DO UPDATE SET hits=hits+1", (bucket, peer))
        return True


def member_lookup_match(name, phone):
    normalized_name = normalize_student_duplicate_text_web(name)
    matches = []
    # Chỉ đọc các cột cần thiết, xử lý phân trang trên server.
    # Không trả dữ liệu liên hệ hoặc danh sách xuống trình duyệt.
    page_size = 500
    offset = 0
    while True:
        rows = (supabase.table(STUDENT_TABLE)
                .select("id,license,name,birthdate,gender,phonenumber")
                .order("id").range(offset, offset + page_size - 1).execute().data or [])
        for row in rows:
            if (normalize_student_duplicate_text_web(row.get("name")) == normalized_name
                    and member_lookup_phone(row.get("phonenumber")) == phone
                    and str(row.get("license") or "").strip()):
                matches.append(row)
                if len(matches) > 1:
                    return None
        if len(rows) < page_size:
            break
        offset += page_size
    if len(matches) != 1:
        return None
    row = matches[0]
    return {key: str(row.get(key) or "").strip() for key in ("license", "name", "birthdate", "gender")}


@app.route("/tracuu", methods=["GET", "POST"])
def member_lookup():
    from flask import make_response
    result = None
    message = ""
    name = ""
    status = 200
    if request.method == "POST":
        name = str(request.form.get("name", "")).strip()
        phone = member_lookup_phone(request.form.get("phone", ""))
        try:
            allowed = member_lookup_allowed()
            if not allowed:
                message = "Có quá nhiều lượt tra cứu. Vui lòng thử lại sau ít phút."
                status = 429
            elif (len(name) > 150 or len(normalize_student_duplicate_text_web(name).split()) < 2
                  or not phone):
                message = "Vui lòng nhập đầy đủ họ tên và số điện thoại đã đăng ký tại CLB."
                status = 400
            else:
                result = member_lookup_match(name, phone)
                if result is None:
                    message = "Không tìm thấy một hồ sơ khớp duy nhất. Vui lòng kiểm tra thông tin hoặc liên hệ CLB."
        except Exception:
            # Không ghi tên, SĐT, dữ liệu hội viên vào log.
            app.logger.warning("Member lookup unavailable")
            message = "Tra cứu tạm thời chưa khả dụng. Vui lòng thử lại sau."
            status = 503
    response = make_response(render_template("tracuu.html", result=result, query_name=name[:150], message=message), status)
    response.headers["Cache-Control"] = "private, no-store, max-age=0"
    response.headers["Pragma"] = "no-cache"
    response.headers["X-Robots-Tag"] = "noindex, nofollow, noarchive"
    response.headers["Referrer-Policy"] = "no-referrer"
    response.headers["X-Frame-Options"] = "DENY"
    return response


if __name__ == '__main__':
    app.run(
        host='0.0.0.0',
        port=5050,
        debug=False,
        use_reloader=False
    )
