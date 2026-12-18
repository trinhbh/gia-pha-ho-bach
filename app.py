# -*- coding: utf-8 -*-
"""
Web Quản Trị Gia Phả Họ Bạch (FastAPI)
- Thừa kế dữ liệu từ Google Sheets (trên Cloud/Render) hoặc Excel (trên máy cá nhân)
- Xác thực qua Google Sign-In & phân quyền theo sheet 'nguoi_dung'
- Hỗ trợ Thêm / Sửa / Xóa nhân đinh & Lịch Kỵ Giỗ
- Xuất bản file HTML tĩnh độc lập (index.html) để public lên Internet
"""
import os
from typing import Optional, Union
from fastapi import BackgroundTasks, FastAPI, HTTPException, Query, Request, Response, Depends
from fastapi.responses import HTMLResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

import genealogy_service as svc
import auth_service as auth

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ADMIN_TEMPLATE_PATH = os.path.join(BASE_DIR, "templates", "admin.html")

app = FastAPI(title="Quản Trị Gia Phả Họ Bạch", version="3.0.0")
BAN_GOC_DIR = os.path.join(BASE_DIR, "ban_goc")
if os.path.isdir(BAN_GOC_DIR):
    app.mount("/ban_goc", StaticFiles(directory=BAN_GOC_DIR), name="ban_goc")


class PersonPayload(BaseModel):
    ho_ten: str
    ma: Optional[str] = ""
    can: Optional[str] = "Can 2"
    doi: Optional[str] = "Đời 8"
    huy: Optional[str] = ""
    gioi_tinh: Optional[str] = "Nam"
    nam_sinh: Optional[str] = ""
    nam_mat: Optional[str] = ""
    ngay_mat: Optional[str] = ""
    ngay_gio: Optional[str] = ""
    cha: Optional[str] = ""
    me: Optional[str] = ""
    phoi_ngau: Optional[str] = ""
    mo_phan: Optional[str] = ""
    mo_phan_gps: Optional[str] = ""
    anh_url: Optional[str] = ""
    ghi_chu: Optional[str] = ""
    id_cha: Optional[Union[int, str]] = 0
    sdt: Optional[str] = ""
    facebook: Optional[str] = ""
    dia_chi: Optional[str] = ""
    nghe_nghiep: Optional[str] = ""
    thu_tu: Optional[Union[int, str]] = ""


class DeathPayload(BaseModel):
    ngay_str: str
    ten: str
    can: Optional[str] = ""
    mo: Optional[str] = ""
    ghi: Optional[str] = ""


class ExportPayload(BaseModel):
    hide_private: bool = False


class GoogleLoginPayload(BaseModel):
    credential: str
    note: Optional[str] = ""


class FacebookLoginPayload(BaseModel):
    access_token: str
    note: Optional[str] = ""


class UserAccessPayload(BaseModel):
    email: str
    role: str = "Viewer"
    status: str = "Hoạt động"
    name: Optional[str] = None
    note: Optional[str] = None
    row_idx: Optional[int] = None
    person_stt: Optional[int] = None


def _set_session_cookie(response: Response, request: Request, user_info: dict):
    session_token = auth.create_session_token(user_info)
    is_https = request.url.scheme == "https" or request.headers.get("x-forwarded-proto") == "https"
    response.set_cookie(
        key=auth.SESSION_COOKIE_NAME,
        value=session_token,
        httponly=True,
        samesite="lax",
        secure=is_https,
        max_age=auth.SESSION_TTL_SECONDS,
    )


def _get_current_user(request: Request, response: Response | None = None) -> Optional[dict]:
    token = request.cookies.get(auth.SESSION_COOKIE_NAME)
    if not token:
        return None
    session_data = auth.verify_session_token(token)
    if not session_data:
        return None
    # Đối chiếu lại với sheet nguoi_dung để đảm bảo quyền vẫn còn hiệu lực
    # Nếu Google Sheets lỗi tạm thời (429 / timeout), giữ phiên từ token đã ký HMAC hợp lệ thay vì đăng xuất nhầm
    try:
        authorized = auth.check_authorized_email(session_data.get("email", ""))
    except Exception as exc:
        print(f"[auth] Lỗi tạm thời kiểm tra nguoi_dung, giữ phiên từ token đã ký: {exc}")
        role_val = session_data.get("role") or "Viewer"
        authorized = {
            "email": session_data.get("email", ""),
            "name": session_data.get("name", ""),
            "role": role_val,
            "allowed_cans": svc.parse_allowed_cans(role_val),
            "allowed_nodes": svc.parse_allowed_nodes(role_val),
        }
    if not authorized:
        return None
    user_info = {
        "email": authorized["email"],
        "name": session_data.get("name") or authorized["name"],
        "role": authorized["role"],
        "is_viewer": auth.is_viewer_role(authorized["role"]),
        "is_super_admin": (not auth.is_viewer_role(authorized["role"])) and (not _is_scoped_user(authorized)),
        "allowed_cans": authorized.get("allowed_cans"),
        "allowed_nodes": authorized.get("allowed_nodes") or [],
        "picture": session_data.get("picture", ""),
    }
    if response is not None and auth.should_refresh_session(session_data):
        _set_session_cookie(response, request, user_info)
    return user_info


def require_viewer(request: Request) -> dict:
    """Bắt buộc đã đăng nhập (Google hoặc Facebook) và được Admin duyệt (Hoạt động) mới được xem dữ liệu."""
    token = request.cookies.get(auth.SESSION_COOKIE_NAME)
    if not token or not auth.verify_session_token(token):
        raise HTTPException(status_code=401, detail="Vui lòng đăng nhập và được Admin xét duyệt để truy cập dữ liệu gia phả.")
    user = _get_current_user(request)
    if not user:
        raise HTTPException(status_code=403, detail="Tài khoản của bạn đang chờ Admin xét duyệt hoặc đã bị tạm khóa.")
    return user


def require_editor(request: Request) -> dict:
    user = require_viewer(request)
    if auth.is_viewer_role(user.get("role", "")):
        raise HTTPException(status_code=403, detail="Tài khoản của bạn chỉ có quyền Xem (Viewer), không được phép thêm/sửa/xóa.")
    return user


def require_super_admin(request: Request) -> dict:
    user = require_editor(request)
    if _is_scoped_user(user):
        raise HTTPException(
            status_code=403,
            detail="Chỉ tài khoản Admin toàn quyền mới được chỉnh sửa Bảng Kỵ Giỗ gốc.",
        )
    return user


def _is_scoped_user(user: dict) -> bool:
    return bool(user.get("allowed_cans") or user.get("allowed_nodes"))


def _require_can_permission(user: dict, can_name: str):
    allowed = user.get("allowed_cans")
    if allowed is not None and str(can_name or "").strip() not in allowed:
        raise HTTPException(
            status_code=403,
            detail=f"Tài khoản của bạn chỉ được phép chỉnh sửa nhánh: {', '.join(allowed)}.",
        )


def _require_node_permission(user: dict, target_stt: int | None = None, parent_id=None, can_name: str = ""):
    if not _is_scoped_user(user):
        return
    people = svc.load_all_data()["people"]
    allowed_set = svc.get_authorized_stt_set(user, people)
    if allowed_set is None:
        return

    if target_stt is not None:
        if not any(p["stt"] == target_stt for p in people):
            raise HTTPException(status_code=404, detail=f"Không tìm thấy nhân đinh có STT {target_stt}.")
        if target_stt not in allowed_set:
            raise HTTPException(status_code=403, detail=f"Bạn không có quyền chỉnh sửa node #{target_stt} (nằm ngoài phạm vi được cấp).")

    if parent_id is not None:
        pid_int = svc._parse_id_cha(parent_id)
        if user.get("allowed_nodes"):
            if not isinstance(pid_int, int) or pid_int <= 0 or pid_int not in allowed_set:
                raise HTTPException(
                    status_code=403,
                    detail="Tài khoản phân quyền theo Node chỉ được thêm/gắn con dưới các node thuộc phạm vi được cấp.",
                )
        elif user.get("allowed_cans"):
            if isinstance(pid_int, int) and pid_int > 0 and pid_int not in allowed_set:
                raise HTTPException(status_code=403, detail="Thân phụ được chọn nằm ngoài nhánh Can bạn quản lý.")
            if can_name:
                _require_can_permission(user, can_name)


def _sync_viewer():
    """Tự động cập nhật Gia_Pha_Viewer.html ngay sau khi sửa dữ liệu (khi chạy local)."""
    if not svc.is_gsheets_enabled():
        svc.export_public_html(output_path=svc.HTML_TEMPLATE_PATH, hide_private=False, write_to_disk=True)


@app.get("/", response_class=HTMLResponse)
def serve_home(request: Request):
    if _get_current_user(request):
        return RedirectResponse(url="/viewer", status_code=302)
    if not os.path.exists(ADMIN_TEMPLATE_PATH):
        raise HTTPException(status_code=404, detail="Không tìm thấy giao diện đăng nhập templates/admin.html")
    with open(ADMIN_TEMPLATE_PATH, "r", encoding="utf-8") as f:
        return HTMLResponse(content=f.read())


@app.get("/admin", response_class=HTMLResponse)
def serve_admin(request: Request):
    user = _get_current_user(request)
    if not user:
        return RedirectResponse(url="/", status_code=302)
    if user.get("is_viewer"):
        return RedirectResponse(url="/viewer", status_code=302)
    if not os.path.exists(ADMIN_TEMPLATE_PATH):
        raise HTTPException(status_code=404, detail="Không tìm thấy giao diện quản trị templates/admin.html")
    with open(ADMIN_TEMPLATE_PATH, "r", encoding="utf-8") as f:
        return HTMLResponse(content=f.read())


def _unauthorized_viewer_page() -> HTMLResponse:
    html = """<!DOCTYPE html><html lang="vi"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">
    <title>Yêu cầu xác thực - Gia Phả Họ Bạch</title></head>
    <body style="font-family:Segoe UI,Arial,sans-serif;background:#f6f4f0;display:flex;align-items:center;justify-content:center;min-height:100vh;margin:0;padding:16px;">
    <div style="background:#fff;border:1px solid #e2ddd5;border-radius:12px;padding:28px;max-width:440px;text-align:center;box-shadow:0 8px 24px rgba(0,0,0,0.08);">
      <h2 style="color:#7b1e1e;margin:0 0 10px 0;">🔐 Yêu cầu đăng nhập &amp; xét duyệt</h2>
      <p style="color:#555;font-size:0.94rem;line-height:1.6;">Trang Cây Phả Hệ chỉ dành cho con cháu, người thân họ Bạch đã được Admin xét duyệt.</p>
      <a href="/" style="display:inline-block;margin-top:14px;background:#7b1e1e;color:#fff;text-decoration:none;padding:10px 20px;border-radius:8px;font-weight:600;">← Về trang Đăng nhập</a>
    </div></body></html>"""
    return HTMLResponse(content=html, status_code=401)


@app.get("/viewer", response_class=HTMLResponse)
def serve_viewer(request: Request):
    if not _get_current_user(request):
        return _unauthorized_viewer_page()
    result = svc.export_public_html(output_path=svc.HTML_TEMPLATE_PATH, hide_private=False, write_to_disk=not svc.is_gsheets_enabled())
    return HTMLResponse(
        content=result["html_content"],
        headers={"Cache-Control": "no-store, no-cache, must-revalidate", "Pragma": "no-cache"},
    )


@app.get("/public-preview", response_class=HTMLResponse)
def serve_public_preview(request: Request, hide_private: bool = Query(False)):
    if not _get_current_user(request):
        return _unauthorized_viewer_page()
    result = svc.export_public_html(output_path=svc.PUBLIC_HTML_PATH, hide_private=hide_private, write_to_disk=False)
    return HTMLResponse(content=result["html_content"])


@app.get("/ban-goc", response_class=HTMLResponse)
def serve_ban_goc(request: Request):
    if not _get_current_user(request):
        return _unauthorized_viewer_page()
    ban_goc_html = os.path.join(BASE_DIR, "Gia_Pha_Ban_Goc.html")
    if not os.path.isfile(ban_goc_html):
        raise HTTPException(status_code=404, detail="Không tìm thấy Gia_Pha_Ban_Goc.html")
    with open(ban_goc_html, "r", encoding="utf-8") as f:
        return HTMLResponse(content=f.read(), headers={"Cache-Control": "no-store"})


def _legal_page_html(title: str, body_html: str) -> HTMLResponse:
    html = f"""<!DOCTYPE html><html lang="vi"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">
    <title>{title} — Gia Phả Họ Bạch</title>
    <style>
      body{{font-family:'Segoe UI',Arial,sans-serif;background:#f6f4f0;color:#1f2937;margin:0;padding:24px;line-height:1.65;}}
      .box{{max-width:760px;margin:0 auto;background:#fff;border:1px solid #e5e7eb;border-radius:12px;padding:28px 32px;box-shadow:0 6px 20px rgba(0,0,0,0.06);}}
      h1{{color:#7b1e1e;margin-top:0;font-size:1.5rem;}}
      h2{{color:#7b1e1e;font-size:1.1rem;margin-top:20px;}}
      a{{color:#7b1e1e;}}
    </style></head><body><div class="box">
    <h1>{title}</h1>
    {body_html}
    <p style="margin-top:24px;padding-top:14px;border-top:1px solid #e5e7eb;"><a href="/">← Quay lại Hệ thống Gia Phả Họ Bạch</a></p>
    </div></body></html>"""
    return HTMLResponse(content=html)


@app.api_route("/privacy-policy", methods=["GET", "HEAD"], response_class=HTMLResponse)
def serve_privacy_policy():
    body = """
    <p><strong>Hệ thống Gia Phả Họ Bạch</strong> (<code>https://gia-pha-ho-bach.onrender.com/</code>) là cổng thông tin nội bộ dành cho con cháu và người thân dòng họ Bạch.</p>
    <h2>1. Thông tin chúng tôi thu thập</h2>
    <p>Khi bạn đăng nhập bằng Google hoặc Facebook, hệ thống chỉ tiếp nhận thông tin định danh cơ bản gồm: <strong>Họ tên</strong>, <strong>Mã định danh/Email</strong> và <strong>Ảnh đại diện</strong> (nếu có) để Admin dòng họ xác minh và cấp quyền truy cập.</p>
    <h2>2. Mục đích sử dụng</h2>
    <ul>
      <li>Xác thực thành viên thuộc dòng họ Bạch trước khi cho phép xem cây phả hệ và lịch kỵ giỗ.</li>
      <li>Phân quyền đọc hoặc biên tập theo đúng vai trò (Viewer, Editor, Admin).</li>
      <li>Ghi nhận nhật ký chỉnh sửa nội bộ nhằm bảo vệ tính toàn vẹn của dữ liệu gia phả.</li>
    </ul>
    <h2>3. Cam kết bảo mật</h2>
    <p>Chúng tôi <strong>không bán, không trao đổi và không chia sẻ</strong> thông tin tài khoản của người dùng cho bất kỳ bên thứ ba nào phục vụ mục đích thương mại hoặc quảng cáo.</p>
    <h2>4. Liên hệ</h2>
    <p>Mọi thắc mắc về quyền riêng tư xin liên hệ quản trị viên qua email: <a href="mailto:trinhbh@gmail.com">trinhbh@gmail.com</a>.</p>
    """
    return _legal_page_html("Chính Sách Quyền Riêng Tư", body)


@app.api_route("/data-deletion", methods=["GET", "HEAD"], response_class=HTMLResponse)
def serve_data_deletion():
    body = """
    <p>Nếu bạn đã đăng nhập vào <strong>Hệ thống Gia Phả Họ Bạch</strong> bằng tài khoản Facebook hoặc Google và muốn xóa dữ liệu tài khoản của mình khỏi hệ thống, vui lòng thực hiện theo một trong hai cách sau:</p>
    <h2>Cách 1: Gửi yêu cầu xóa trực tiếp tới Quản trị viên</h2>
    <ul>
      <li>Gửi email tới <a href="mailto:trinhbh@gmail.com">trinhbh@gmail.com</a> với tiêu đề <em>"Yêu cầu xóa dữ liệu tài khoản Gia Phả Họ Bạch"</em>, kèm họ tên hoặc email/Facebook ID đã dùng để đăng nhập.</li>
      <li>Quản trị viên sẽ xóa bản ghi tài khoản của bạn khỏi danh sách truy cập trong vòng 48 giờ.</li>
    </ul>
    <h2>Cách 2: Gỡ quyền ứng dụng trên Facebook</h2>
    <ol>
      <li>Mở <strong>Cài đặt &amp; quyền riêng tư → Cài đặt → Ứng dụng và trang web</strong> trên Facebook.</li>
      <li>Chọn ứng dụng <strong>gia_pha_ho_bach</strong> và bấm <strong>Gỡ (Remove)</strong>.</li>
    </ol>
    """
    return _legal_page_html("Hướng Dẫn Xóa Dữ Liệu Người Dùng", body)


@app.api_route("/terms", methods=["GET", "HEAD"], response_class=HTMLResponse)
def serve_terms():
    body = """
    <p>Trang web <strong>Gia Phả Họ Bạch</strong> phục vụ mục đích lưu giữ, tra cứu gia phả và lịch kỵ giỗ trong nội bộ dòng họ.</p>
    <ul>
      <li>Thành viên cam kết sử dụng thông tin đúng mục đích dòng tộc, tôn trọng quyền riêng tư của người thân.</li>
      <li>Không tự ý phát tán dữ liệu cá nhân (số điện thoại, địa chỉ) ra ngoài khi chưa có sự đồng ý.</li>
    </ul>
    """
    return _legal_page_html("Điều Khoản Dịch Vụ", body)


@app.get("/api/auth/config")
def get_auth_config():
    return {
        "auth_provider": "facebook",
        "facebook_app_id": auth.get_facebook_app_id(),
        "google_client_id": auth.get_google_client_id(),
        "storage_mode": "gsheets" if svc.is_gsheets_enabled() else "excel",
    }


@app.get("/api/auth/me")
def get_auth_me(request: Request, response: Response):
    user = _get_current_user(request, response=response)
    return {"authenticated": bool(user), "user": user}


def _complete_oauth_login(
    identity: str,
    email: str,
    fb_id: str,
    name: str,
    picture: str,
    note: str,
    request: Request,
    response: Response,
) -> dict:
    authorized = auth.check_authorized_identity(email=email, fb_id=fb_id)
    if authorized:
        user_info = {
            "email": authorized["email"],
            "name": name or authorized["name"],
            "role": authorized["role"],
            "is_viewer": auth.is_viewer_role(authorized["role"]),
            "is_super_admin": (not auth.is_viewer_role(authorized["role"])) and (not _is_scoped_user(authorized)),
            "allowed_cans": authorized.get("allowed_cans"),
            "allowed_nodes": authorized.get("allowed_nodes") or [],
            "person_stt": authorized.get("person_stt", 0),
            "picture": picture,
        }
        _set_session_cookie(response, request, user_info)
        return {"status": "ok", "user": user_info}

    rec = auth.find_user_record(email=email, fb_id=fb_id)
    if not rec:
        rec = svc.register_pending_user(identity, name, note=note)
        try:
            svc.append_audit_log(identity, "Đăng ký chờ duyệt", name, note or "Tự động ghi nhận khi đăng nhập")
        except Exception as exc:
            print(f"[auth] Khong ghi duoc audit_log: {exc}")
        raise HTTPException(
            status_code=403,
            detail=f"PENDING|⏳ Tài khoản '{name}' ({rec['email']}) đang chờ được phê duyệt, chờ trong giây lát hoặc vui lòng liên hệ quản trị để được hỗ trợ.",
        )

    st_low = str(rec.get("status") or "").strip().lower()
    if any(k in st_low for k in ("chờ", "cho duyet", "pending")):
        raise HTTPException(
            status_code=403,
            detail=f"PENDING|⏳ Tài khoản '{rec['name']}' ({rec['email']}) đang chờ được phê duyệt, chờ trong giây lát hoặc vui lòng liên hệ quản trị để được hỗ trợ.",
        )
    raise HTTPException(
        status_code=403,
        detail=f"LOCKED|🚫 Tài khoản '{rec['name']}' ({rec['email']}) hiện đang ở trạng thái '{rec['status']}'. Vui lòng liên hệ Admin.",
    )


@app.post("/api/auth/facebook")
def login_with_facebook(payload: FacebookLoginPayload, request: Request, response: Response):
    try:
        fb_user = auth.verify_facebook_access_token(payload.access_token)
    except ValueError as exc:
        raise HTTPException(status_code=401, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=401, detail=f"Token Facebook không hợp lệ: {exc}") from exc

    return _complete_oauth_login(
        identity=fb_user["identity"],
        email=fb_user.get("email", ""),
        fb_id=fb_user.get("fb_id", ""),
        name=fb_user["name"],
        picture=fb_user.get("picture", ""),
        note=payload.note or "",
        request=request,
        response=response,
    )


@app.post("/api/auth/google")
def login_with_google(payload: GoogleLoginPayload, request: Request, response: Response):
    try:
        g_user = auth.verify_google_credential(payload.credential)
    except ValueError as exc:
        raise HTTPException(status_code=401, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=401, detail=f"Token Google không hợp lệ: {exc}") from exc

    return _complete_oauth_login(
        identity=g_user["email"],
        email=g_user["email"],
        fb_id="",
        name=g_user["name"],
        picture=g_user.get("picture", ""),
        note=payload.note or "",
        request=request,
        response=response,
    )


@app.post("/api/auth/logout")
def logout(response: Response):
    response.delete_cookie(key=auth.SESSION_COOKIE_NAME)
    return {"status": "ok"}


@app.get("/api/data")
def get_all_data(user: dict = Depends(require_viewer)):
    try:
        return svc.load_all_data()
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"{type(exc).__name__}: {exc}") from exc


@app.post("/api/people")
def create_person(payload: PersonPayload, background_tasks: BackgroundTasks, user: dict = Depends(require_editor)):
    _require_node_permission(user, parent_id=payload.id_cha, can_name=payload.can or "Can 2")
    try:
        new_stt = svc.add_person(payload.model_dump())
        background_tasks.add_task(svc.append_audit_log, user["email"], "Thêm nhân đinh", f"#{new_stt} {payload.ho_ten}", f"{payload.can} • {payload.doi}")
        _sync_viewer()
        return {"status": "ok", "stt": new_stt, "message": f"Đã thêm nhân đinh '{payload.ho_ten}' (STT {new_stt})."}
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.put("/api/people/{stt}")
def edit_person(stt: int, payload: PersonPayload, background_tasks: BackgroundTasks, user: dict = Depends(require_editor)):
    _require_node_permission(user, target_stt=stt, parent_id=payload.id_cha, can_name=payload.can or "")
    try:
        svc.update_person(stt, payload.model_dump())
        background_tasks.add_task(svc.append_audit_log, user["email"], "Cập nhật nhân đinh", f"#{stt} {payload.ho_ten}", f"{payload.can} • {payload.doi}")
        _sync_viewer()
        return {"status": "ok", "stt": stt, "message": f"Đã cập nhật thông tin '{payload.ho_ten}'."}
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.delete("/api/people/{stt}")
def remove_person(stt: int, background_tasks: BackgroundTasks, force: bool = Query(False), user: dict = Depends(require_editor)):
    _require_node_permission(user, target_stt=stt)
    try:
        svc.delete_person(stt, force=force)
        background_tasks.add_task(svc.append_audit_log, user["email"], "Xóa nhân đinh", f"STT {stt}", f"force={force}")
        _sync_viewer()
        return {"status": "ok", "message": f"Đã xóa nhân đinh STT {stt}."}
    except ValueError as exc:
        msg = str(exc)
        status = 409 if "đang là Cha" in msg else 404
        raise HTTPException(status_code=status, detail=msg) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


class SpouseBranchPayload(BaseModel):
    stt_lien_ket: int
    ten_phoi_ngau: Optional[str] = ""
    quan_he: Optional[str] = ""
    ghi_chu_lien_ket: Optional[str] = ""
    update_link_only: Optional[bool] = False
    ho_ten: str
    gioi_tinh: Optional[str] = "Nam"
    id_cha_ngoai: Optional[int] = 0
    id_me_ngoai: Optional[int] = 0
    id_vo_chong_ngoai: Optional[int] = 0
    thu_tu: Optional[Union[int, str]] = ""
    nam_sinh: Optional[str] = ""
    nam_mat: Optional[str] = ""
    ngay_gio: Optional[str] = ""
    mo_phan: Optional[str] = ""
    sdt: Optional[str] = ""
    dia_chi: Optional[str] = ""
    ghi_chu: Optional[str] = ""
    mo_phan_gps: Optional[str] = ""


class SpouseLinkPayload(BaseModel):
    id_ngoai: int
    stt_lien_ket: int
    ten_phoi_ngau: Optional[str] = ""
    quan_he: Optional[str] = ""
    ghi_chu_lien_ket: Optional[str] = ""


@app.get("/api/spouse-branches")
def get_spouse_branches(stt_lien_ket: Optional[int] = Query(None), user: dict = Depends(require_viewer)):
    try:
        items = svc.load_spouse_branches(stt_lien_ket=stt_lien_ket)
        return {"items": items}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.post("/api/spouse-branches")
def create_spouse_branch_member(payload: SpouseBranchPayload, background_tasks: BackgroundTasks, user: dict = Depends(require_editor)):
    _require_node_permission(user, target_stt=payload.stt_lien_ket)
    try:
        item = svc.add_spouse_branch_member(payload.model_dump())
        background_tasks.add_task(svc.append_audit_log, user["email"], "Thêm nhánh vợ/chồng", f"#{payload.stt_lien_ket} · {payload.ho_ten}", f"{payload.ten_phoi_ngau} ({payload.quan_he})")
        _sync_viewer()
        return {"status": "ok", "item": item, "message": f"Đã thêm '{payload.ho_ten}' vào nhánh vợ/chồng."}
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.post("/api/spouse-branches/link")
def link_spouse_branch_member(payload: SpouseLinkPayload, background_tasks: BackgroundTasks, user: dict = Depends(require_editor)):
    _require_node_permission(user, target_stt=payload.stt_lien_ket)
    try:
        item = svc.link_existing_spouse_member(
            id_ngoai=payload.id_ngoai,
            stt_lien_ket=payload.stt_lien_ket,
            ten_phoi_ngau=payload.ten_phoi_ngau or "",
            quan_he=payload.quan_he or "",
            ghi_chu_lien_ket=payload.ghi_chu_lien_ket or "",
        )
        background_tasks.add_task(svc.append_audit_log, user["email"], "Liên kết nhánh vợ/chồng", f"ID {payload.id_ngoai} ↔ #{payload.stt_lien_ket}", f"{payload.ten_phoi_ngau} ({payload.quan_he})")
        _sync_viewer()
        return {"status": "ok", "item": item, "message": f"Đã liên kết '{item['ho_ten']}' vào nhánh #{payload.stt_lien_ket}."}
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.put("/api/spouse-branches/{member_id}")
def edit_spouse_branch_member(member_id: int, payload: SpouseBranchPayload, background_tasks: BackgroundTasks, user: dict = Depends(require_editor)):
    existing = next((x for x in svc.load_spouse_branches() if x["id"] == member_id), None)
    if not existing:
        raise HTTPException(status_code=404, detail=f"Không tìm thấy thành viên nhánh vợ/chồng ID={member_id}.")

    scope_stt = payload.stt_lien_ket or existing["stt_lien_ket"]
    _require_node_permission(user, target_stt=scope_stt)

    update_link_only = bool(payload.update_link_only)
    if not update_link_only and _is_scoped_user(user):
        people = svc.load_all_data()["people"]
        allowed_set = svc.get_authorized_stt_set(user, people)
        linked_stts = [lk["stt_lien_ket"] for lk in (existing.get("links") or [])] or [existing["stt_lien_ket"]]
        if allowed_set is not None and any(s not in allowed_set for s in linked_stts):
            personal_keys = ("ho_ten", "gioi_tinh", "id_cha_ngoai", "id_me_ngoai", "id_vo_chong_ngoai", "thu_tu", "nam_sinh", "nam_mat", "ngay_gio", "mo_phan", "sdt", "dia_chi", "ghi_chu", "mo_phan_gps")
            p_data = payload.model_dump()
            changed_personal = any(str(p_data.get(k) or "").strip() != str(existing.get(k) or "").strip() for k in personal_keys)
            if changed_personal:
                raise HTTPException(
                    status_code=403,
                    detail="Hồ sơ này đang dùng chung với nhánh khác ngoài phạm vi quyền của bạn; chỉ được sửa Quan hệ / Vợ/chồng cầu nối tại nhánh của bạn.",
                )
            update_link_only = True

    try:
        item = svc.update_spouse_branch_member(member_id, payload.model_dump(), update_link_only=update_link_only)
        background_tasks.add_task(svc.append_audit_log, user["email"], "Sửa nhánh vợ/chồng", f"ID {member_id} · {payload.ho_ten}", f"#{scope_stt}")
        _sync_viewer()
        return {"status": "ok", "item": item, "message": f"Đã cập nhật '{payload.ho_ten}'."}
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.delete("/api/spouse-branches/{member_id}")
def remove_spouse_branch_member(member_id: int, background_tasks: BackgroundTasks, stt_lien_ket: Optional[int] = Query(None), user: dict = Depends(require_editor)):
    existing = next((x for x in svc.load_spouse_branches() if x["id"] == member_id), None)
    if not existing:
        raise HTTPException(status_code=404, detail=f"Không tìm thấy thành viên nhánh vợ/chồng ID={member_id}.")
    target_stt = stt_lien_ket or existing["stt_lien_ket"]
    _require_node_permission(user, target_stt=target_stt)
    try:
        res = svc.delete_spouse_branch_member(member_id, stt_lien_ket=target_stt)
        action_lbl = "Gỡ liên kết nhánh vợ/chồng" if res.get("action") == "unlinked" else "Xóa nhánh vợ/chồng"
        background_tasks.add_task(svc.append_audit_log, user["email"], action_lbl, f"ID {member_id} · {existing['ho_ten']}", f"#{target_stt}")
        _sync_viewer()
        msg = (
            f"Đã gỡ liên kết '{existing['ho_ten']}' khỏi nhánh #{target_stt} (hồ sơ vẫn giữ cho {res['remaining_links']} nhánh khác)."
            if res.get("action") == "unlinked"
            else f"Đã xóa '{existing['ho_ten']}' khỏi nhánh vợ/chồng."
        )
        return {"status": "ok", **res, "message": msg}
    except ValueError as exc:
        msg = str(exc)
        status = 409 if "vẫn còn" in msg else 404
        raise HTTPException(status_code=status, detail=msg) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.post("/api/deaths")
def create_death(payload: DeathPayload, background_tasks: BackgroundTasks, user: dict = Depends(require_super_admin)):
    try:
        row_idx = svc.add_death(payload.model_dump())
        background_tasks.add_task(svc.append_audit_log, user["email"], "Thêm ngày giỗ", f"{payload.ten}", f"{payload.ngay_str}")
        _sync_viewer()
        return {"status": "ok", "row_idx": row_idx, "message": f"Đã thêm ngày giỗ '{payload.ten}'."}
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.put("/api/deaths/{row_idx}")
def edit_death(row_idx: int, payload: DeathPayload, background_tasks: BackgroundTasks, user: dict = Depends(require_super_admin)):
    try:
        svc.update_death(row_idx, payload.model_dump())
        background_tasks.add_task(svc.append_audit_log, user["email"], "Sửa ngày giỗ", f"Dòng {row_idx} · {payload.ten}", f"{payload.ngay_str}")
        _sync_viewer()
        return {"status": "ok", "message": f"Đã cập nhật ngày giỗ '{payload.ten}'."}
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.delete("/api/deaths/{row_idx}")
def remove_death(row_idx: int, background_tasks: BackgroundTasks, user: dict = Depends(require_super_admin)):
    try:
        svc.delete_death(row_idx)
        background_tasks.add_task(svc.append_audit_log, user["email"], "Xóa ngày giỗ", f"Dòng {row_idx}", "")
        _sync_viewer()
        return {"status": "ok", "message": "Đã xóa ngày giỗ."}
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.get("/api/tools/health-check")
def health_check_tool(user: dict = Depends(require_editor)):
    try:
        return svc.check_data_health()
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.get("/api/tools/audit-logs")
def audit_logs_tool(limit: int = Query(100), user: dict = Depends(require_editor)):
    try:
        return {"logs": svc.load_audit_logs(limit=limit)}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.post("/api/tools/extract-addresses")
def extract_addresses_tool(user: dict = Depends(require_editor)):
    raise HTTPException(
        status_code=410,
        detail="Chức năng Đồng bộ từ Tiểu sử đã được tắt để bảo vệ dữ liệu đã chuẩn hóa.",
    )


@app.post("/api/export-html")
def export_html(payload: ExportPayload, user: dict = Depends(require_editor)):
    raise HTTPException(
        status_code=410,
        detail="Chức năng Xuất HTML Public đã được tắt để bảo mật dữ liệu dòng họ.",
    )


@app.get("/api/download-html")
def download_public_html(hide_private: bool = Query(False), user: dict = Depends(require_viewer)):
    raise HTTPException(
        status_code=410,
        detail="Chức năng Tải HTML Public đã được tắt để bảo mật dữ liệu dòng họ.",
    )


@app.get("/api/admin/users")
def list_users_for_admin(user: dict = Depends(require_super_admin)):
    try:
        return {"users": svc.load_all_user_records()}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.put("/api/admin/users")
def update_user_for_admin(payload: UserAccessPayload, background_tasks: BackgroundTasks, user: dict = Depends(require_super_admin)):
    try:
        updated = svc.update_user_access(
            email=payload.email,
            role=payload.role,
            status=payload.status,
            name=payload.name,
            note=payload.note,
            row_idx=payload.row_idx,
            person_stt=payload.person_stt,
        )
        pstt_txt = f" • #{updated['person_stt']}" if updated.get("person_stt") else ""
        background_tasks.add_task(svc.append_audit_log, user["email"], "Xét duyệt thành viên", updated["email"], f"{updated['role']} • {updated['status']}{pstt_txt}")
        return {"status": "ok", "user": updated, "message": f"Đã cập nhật '{updated['name']}' ({updated['role']} - {updated['status']})."}
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.delete("/api/admin/users")
def delete_user_for_admin(background_tasks: BackgroundTasks, email: str = Query(...), row_idx: Optional[int] = Query(None), user: dict = Depends(require_super_admin)):
    if email.strip().lower() == user["email"].strip().lower():
        raise HTTPException(status_code=400, detail="Không thể tự xóa tài khoản Admin đang đăng nhập.")
    try:
        svc.delete_user_record(email, row_idx=row_idx)
        background_tasks.add_task(svc.append_audit_log, user["email"], "Xóa tài khoản truy cập", email, "")
        return {"status": "ok", "message": f"Đã xóa tài khoản '{email}'."}
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc
