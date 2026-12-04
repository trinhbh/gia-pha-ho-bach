# -*- coding: utf-8 -*-
"""
Dịch vụ xác thực Facebook Login (Graph API Access Token) & phân quyền theo sheet 'nguoi_dung'.
"""
import os
import hmac
import json
import time
import base64
import hashlib
import secrets
import requests
from dotenv import load_dotenv
from google.oauth2 import id_token
from google.auth.transport import requests as google_requests

import genealogy_service as svc

load_dotenv(os.path.join(svc.BASE_DIR, ".env"))

SESSION_COOKIE_NAME = "gia_pha_session"
SESSION_TTL_SECONDS = 30 * 24 * 3600  # 30 ngày
_SECRET_FILE_PATH = os.path.join(svc.BASE_DIR, ".session_secret")


def _get_session_secret() -> bytes:
    """Lấy secret ổn định giữa các lần restart/sleep trên Render hoặc local."""
    secret = os.environ.get("SESSION_SECRET", "").strip()
    if secret:
        return secret.encode("utf-8")

    # Trên Render (nếu chưa đặt SESSION_SECRET), dẫn xuất ổn định từ cấu hình dự án
    client_id = os.environ.get("GOOGLE_CLIENT_ID", "").strip()
    sheet_id = os.environ.get("GOOGLE_SHEET_ID", "").strip()
    if client_id or sheet_id:
        seed = f"gia-pha-ho-bach|{client_id}|{sheet_id}"
        return hashlib.sha256(seed.encode("utf-8")).digest()

    # Chạy local không có env: lưu secret cố định vào .session_secret
    if os.path.exists(_SECRET_FILE_PATH):
        try:
            with open(_SECRET_FILE_PATH, "r", encoding="utf-8") as f:
                saved = f.read().strip()
            if saved:
                return saved.encode("utf-8")
        except OSError as exc:
            print(f"[auth_service] Không đọc được {_SECRET_FILE_PATH}: {exc}")
    generated = secrets.token_hex(32)
    try:
        with open(_SECRET_FILE_PATH, "w", encoding="utf-8") as f:
            f.write(generated)
    except OSError as exc:
        print(f"[auth_service] Không ghi được {_SECRET_FILE_PATH}: {exc}")
    return generated.encode("utf-8")


def should_refresh_session(payload: dict) -> bool:
    """Gia hạn trượt cookie khi thời gian còn lại dưới một nửa TTL."""
    if not payload:
        return False
    remaining = int(payload.get("exp", 0)) - int(time.time())
    return 0 < remaining < (SESSION_TTL_SECONDS // 2)


def get_facebook_app_id() -> str:
    return os.environ.get("FACEBOOK_APP_ID", "").strip()


def get_facebook_app_secret() -> str:
    return os.environ.get("FACEBOOK_APP_SECRET", "").strip()


def verify_facebook_access_token(access_token: str) -> dict:
    """Xác thực Facebook User Access Token qua Graph API và kiểm tra đúng App ID."""
    app_id = get_facebook_app_id()
    if not app_id:
        raise ValueError("Hệ thống chưa cấu hình biến môi trường FACEBOOK_APP_ID.")
    token = str(access_token or "").strip()
    if not token:
        raise ValueError("Thiếu Facebook access token.")

    # 1. Xác minh token thuộc đúng Facebook App của hệ thống (chống giả mạo token từ app khác)
    app_secret = get_facebook_app_secret()
    if app_secret:
        dbg_resp = requests.get(
            "https://graph.facebook.com/debug_token",
            params={"input_token": token, "access_token": f"{app_id}|{app_secret}"},
            timeout=10,
        )
        dbg_data = dbg_resp.json().get("data") if dbg_resp.ok else None
        if not dbg_data or not dbg_data.get("is_valid") or str(dbg_data.get("app_id") or "") != app_id:
            raise ValueError("Facebook token không hợp lệ hoặc không thuộc ứng dụng này.")
    else:
        app_resp = requests.get(
            "https://graph.facebook.com/app",
            params={"access_token": token},
            timeout=10,
        )
        if not app_resp.ok or str(app_resp.json().get("id") or "") != app_id:
            raise ValueError("Facebook token không hợp lệ hoặc sai FACEBOOK_APP_ID.")

    # 2. Lấy thông tin định danh người dùng
    me_resp = requests.get(
        "https://graph.facebook.com/me",
        params={"fields": "id,name,email,picture.type(large)", "access_token": token},
        timeout=10,
    )
    if not me_resp.ok:
        raise ValueError("Không lấy được thông tin tài khoản từ Facebook.")
    me = me_resp.json()
    fb_id = str(me.get("id") or "").strip()
    if not fb_id:
        raise ValueError("Không lấy được Facebook ID của người dùng.")

    email = str(me.get("email") or "").strip().lower()
    pic_url = ""
    pic_data = me.get("picture")
    if isinstance(pic_data, dict):
        pic_url = str((pic_data.get("data") or {}).get("url") or "").strip()

    return {
        "fb_id": fb_id,
        "email": email,
        "identity": email or f"fb:{fb_id}",
        "name": str(me.get("name") or email or f"Facebook #{fb_id}").strip(),
        "picture": pic_url,
    }


def is_viewer_role(role_str: str) -> bool:
    """Kiểm tra vai trò có phải chỉ xem (không được phép chỉnh sửa) hay không."""
    s = str(role_str or "").strip().lower()
    return s in ("", "viewer", "chỉ xem", "chi xem", "xem", "khách", "khach", "read-only", "readonly")


def find_user_record(email: str = "", fb_id: str = "", excel_path: str = svc.EXCEL_PATH) -> dict | None:
    """Tìm hồ sơ tài khoản (kể cả Chờ duyệt / Tạm khóa) trong sheet 'nguoi_dung'."""
    records = svc.load_all_user_records(excel_path=excel_path)
    by_email = {r["email"]: r for r in records}
    if email:
        found = by_email.get(email.strip().lower())
        if found:
            return found
    if fb_id:
        fb_norm = fb_id.strip().lower()
        return by_email.get(f"fb:{fb_norm}") or by_email.get(fb_norm)
    return None


def check_authorized_identity(email: str = "", fb_id: str = "", excel_path: str = svc.EXCEL_PATH) -> dict | None:
    """Kiểm tra email hoặc mã fb:<id> có nằm trong sheet 'nguoi_dung' và đang hoạt động không."""
    users = svc.load_authorized_users(excel_path=excel_path)
    if email:
        found = users.get(email.strip().lower())
        if found:
            return found
    if fb_id:
        fb_key = f"fb:{fb_id.strip().lower()}"
        if fb_key in users:
            return users[fb_key]
        if fb_id.strip().lower() in users:
            return users[fb_id.strip().lower()]
    return None


def get_google_client_id() -> str:
    return os.environ.get("GOOGLE_CLIENT_ID", "").strip()


def verify_google_credential(credential: str) -> dict:
    """Xác thực Google ID Token từ Google Identity Services."""
    client_id = get_google_client_id()
    if not client_id:
        raise ValueError("Hệ thống chưa cấu hình biến môi trường GOOGLE_CLIENT_ID.")
    if not credential or not credential.strip():
        raise ValueError("Thiếu Google credential token.")

    idinfo = id_token.verify_oauth2_token(
        credential.strip(),
        google_requests.Request(),
        client_id,
    )
    if not idinfo.get("email_verified"):
        raise ValueError("Email Google chưa được xác minh.")

    email = str(idinfo.get("email") or "").strip().lower()
    if not email:
        raise ValueError("Không lấy được địa chỉ Email từ tài khoản Google.")

    return {
        "email": email,
        "name": str(idinfo.get("name") or email).strip(),
        "picture": str(idinfo.get("picture") or "").strip(),
    }


def check_authorized_email(email: str, excel_path: str = svc.EXCEL_PATH) -> dict | None:
    """Kiểm tra email có nằm trong sheet 'nguoi_dung' và đang hoạt động không."""
    if not email:
        return None
    users = svc.load_authorized_users(excel_path=excel_path)
    return users.get(email.strip().lower())


def create_session_token(user_info: dict) -> str:
    """Tạo session token ký bằng HMAC-SHA256."""
    payload = {
        "email": user_info["email"],
        "name": user_info.get("name", ""),
        "role": user_info.get("role", "Biên tập"),
        "picture": user_info.get("picture", ""),
        "exp": int(time.time()) + SESSION_TTL_SECONDS,
    }
    raw = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    b64 = base64.urlsafe_b64encode(raw).decode("ascii").rstrip("=")
    sig = hmac.new(_get_session_secret(), b64.encode("ascii"), hashlib.sha256).hexdigest()
    return f"{b64}.{sig}"


def verify_session_token(token: str) -> dict | None:
    """Giải mã và xác thực chữ ký session token."""
    if not token or "." not in token:
        return None
    try:
        b64, sig = token.rsplit(".", 1)
        expected_sig = hmac.new(_get_session_secret(), b64.encode("ascii"), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(sig, expected_sig):
            return None
        padded = b64 + "=" * (-len(b64) % 4)
        payload = json.loads(base64.urlsafe_b64decode(padded).decode("utf-8"))
        if int(payload.get("exp", 0)) < int(time.time()):
            return None
        return payload
    except Exception:
        return None
