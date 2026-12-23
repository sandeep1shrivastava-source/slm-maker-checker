import base64
import hashlib
import hmac
import json
import re
import secrets as py_secrets
import smtplib
import time
from email.mime.text import MIMEText
import streamlit as st

SESSION_TTL_SECONDS = 12 * 3600  # 12-hour workplace session


def parse_approved_emails(layer5=False):
    raw5=st.secrets.get("LAYER5_APPROVED_EMAILS") or ""
    s5={str(e).strip().strip("\x27\x22").lower() for e in (raw5 if isinstance(raw5,(list,tuple,set)) else str(raw5).strip("[]").split(",")) if str(e).strip()}
    return (_parse_l4_emails() | s5) if layer5 else _parse_l4_emails()
def _parse_l4_emails():
    raw = (
        st.secrets.get("APPROVED_EMAILS")
        or st.secrets.get("ALLOWED_EMAILS")
        or st.secrets.get("AUTHORIZED_EMAILS")
        or ""
    )
    if isinstance(raw, (list, tuple, set)):
        return {str(e).strip().strip("'\"").lower() for e in raw if str(e).strip()}
    cleaned = str(raw).strip().strip("[]")
    return {
        e.strip().strip("'\"").lower()
        for e in re.split(r"[,;\n\r]+", cleaned)
        if e.strip().strip("'\"")
    }


def _signing_key() -> bytes:
    seed = (
        str(st.secrets.get("TEAM_PASSCODE", "")).strip()
        + "|"
        + str(st.secrets.get("SMTP_PASS", "")).strip()
        + "|"
        + ",".join(sorted(parse_approved_emails()))
    )
    return hashlib.sha256(seed.encode("utf-8")).digest()


def create_signed_auth_token(user_email: str) -> str:
    payload = json.dumps(
        {"u": user_email, "exp": int(time.time()) + SESSION_TTL_SECONDS},
        separators=(",", ":"),
    ).encode("utf-8")
    b64 = base64.urlsafe_b64encode(payload).decode("ascii").rstrip("=")
    sig = hmac.new(_signing_key(), b64.encode("ascii"), hashlib.sha256).hexdigest()[:24]
    return f"{b64}.{sig}"


def verify_signed_auth_token(token: str) -> str | None:
    if not token or "." not in token:
        return None
    try:
        b64, sig = token.split(".", 1)
        expected = hmac.new(_signing_key(), b64.encode("ascii"), hashlib.sha256).hexdigest()[:24]
        if not hmac.compare_digest(sig, expected):
            return None
        padded = b64 + "=" * (-len(b64) % 4)
        data = json.loads(base64.urlsafe_b64decode(padded).decode("utf-8"))
        if int(data.get("exp", 0)) < int(time.time()):
            return None
        return str(data.get("u", "")).strip() or "Team Member"
    except Exception:
        return None


def get_current_auth_token() -> str:
    tok = st.session_state.get("layer3_auth_token", "")
    if tok and verify_signed_auth_token(tok):
        return tok
    user = st.session_state.get("layer3_auth_user", "Team Member")
    tok = create_signed_auth_token(user)
    st.session_state["layer3_auth_token"] = tok
    # [LOG USER LOGIN TO INDEX]
    try:
        if not st.session_state.get('_idx_login_logged'):
            from layer5_telemetry import _append_activity_index
            _append_activity_index(event_type='Login', user_email=str(st.session_state.get('layer3_auth_user', '') or 'unknown'))
            st.session_state['_idx_login_logged'] = True
    except Exception:
        pass
    return tok


def send_otp_email(to_email: str, code: str) -> tuple[bool, str]:
    smtp_block = st.secrets.get("smtp", {}) if hasattr(st, "secrets") else {}
    host = str(
        st.secrets.get("SMTP_HOST")
        or (smtp_block.get("server") if isinstance(smtp_block, dict) else "")
        or (smtp_block.get("host") if isinstance(smtp_block, dict) else "")
        or "smtp.gmail.com"
    ).strip()
    port_raw = str(
        st.secrets.get("SMTP_PORT")
        or (smtp_block.get("port") if isinstance(smtp_block, dict) else "")
        or 465
    ).strip()
    port = int(port_raw) if port_raw.isdigit() else 465
    user = str(
        st.secrets.get("SMTP_USER")
        or st.secrets.get("SENDER_EMAIL")
        or (smtp_block.get("user") if isinstance(smtp_block, dict) else "")
        or (smtp_block.get("sender") if isinstance(smtp_block, dict) else "")
        or ""
    ).strip()
    raw_pwd = str(
        st.secrets.get("SMTP_PASS")
        or st.secrets.get("APP_PASSWORD")
        or st.secrets.get("SMTP_PASSWORD")
        or (smtp_block.get("password") if isinstance(smtp_block, dict) else "")
        or ""
    ).strip()
    # Strip internal spaces from 16-char Google App Passwords (e.g. "abcd efgh ijkl mnop")
    pwd = re.sub(r"\s+", "", raw_pwd) if "gmail" in host.lower() else raw_pwd

    if not user or not pwd:
        return False, "SMTP_USER or SMTP_PASS is missing in Streamlit Secrets."

    msg = MIMEText(
        f"Academic QA Platform (Layer-4 / Layer-5)\n\n"
        f"Your one-time sign-in verification code is: {code}\n\n"
        "This code expires in 15 minutes.",
        "plain",
        "utf-8",
    )
    msg["Subject"] = f"QA Verification Code: {code}"
    msg["From"] = f"Academic QA Platform <{user}>"
    msg["To"] = to_email

    ports_to_try = [port] + ([587] if port == 465 else [465] if port == 587 else [])
    last_err = None
    for try_port in ports_to_try:
        try:
            if try_port == 465:
                with smtplib.SMTP_SSL(host, try_port, timeout=20) as server:
                    server.ehlo()
                    server.login(user, pwd)
                    server.sendmail(user, [to_email], msg.as_string())
            else:
                with smtplib.SMTP(host, try_port, timeout=20) as server:
                    server.ehlo()
                    server.starttls()
                    server.ehlo()
                    server.login(user, pwd)
                    server.sendmail(user, [to_email], msg.as_string())
            return True, "Sent"
        except smtplib.SMTPAuthenticationError:
            return (
                False,
                "SMTP login rejected. Ensure SMTP_USER is your full email and SMTP_PASS is a 16-character Google App Password.",
            )
        except Exception as exc:
            last_err = exc

    return (
        False,
        f"SMTP error ({type(last_err).__name__}): {last_err}. Check that SMTP_PASS is a valid 16-char App Password (not your regular login password) and SMTP_HOST/SMTP_PORT match your provider.",
    )


def _l5_sso():
    sec=str(st.secrets.get("SSO_SECRET","")).strip(); u=str(st.query_params.get("sso_user","")).strip().lower(); exp=str(st.query_params.get("exp","")).strip(); sig=str(st.query_params.get("sig","")).strip()
    if not(sec and u and exp and sig) or int(exp)<int(time.time()): return None
    exp_sig=hmac.new(sec.encode(),f"{u}:{exp}".encode(),hashlib.sha256).hexdigest()
    return u if hmac.compare_digest(sig,exp_sig) else None
def require_team_auth() -> bool:
    _mode=str(st.session_state.get("_app_layer_mode","l4")).lower()
    is_l5=_mode=="l5"
    if is_l5 and not st.session_state.get("layer3_auth_ok",False) and _l5_sso():
        u=_l5_sso(); tok=create_signed_auth_token(u); st.session_state.update({"layer3_auth_ok":True,"layer3_auth_user":u,"layer3_auth_token":tok}); st.query_params.clear()
    approved = parse_approved_emails(layer5=is_l5)
    passcode = str(st.secrets.get("LAYER5_PASSCODE" if is_l5 else "TEAM_PASSCODE") or st.secrets.get("TEAM_PASSCODE", "")).strip()

    if not approved and not passcode:
        st.error("Access locked: Configure APPROVED_EMAILS or TEAM_PASSCODE in Streamlit Secrets.")
        return False

    # Restore session automatically from URL token (_auth) or Google OAuth callback (state)
    if not st.session_state.get("layer3_auth_ok", False):
        url_tok = str(st.query_params.get("_auth") or st.query_params.get("state") or "").strip()
        verified_user = verify_signed_auth_token(url_tok)
        if verified_user:
            st.session_state["layer3_auth_ok"] = True
            st.session_state["layer3_auth_user"] = verified_user
            st.session_state["layer3_auth_token"] = url_tok
            st.query_params.pop("_auth", None)

    # If already signed in, keep _auth in URL and exit BEFORE rendering any login form
    if st.session_state.get("layer3_auth_ok", False):
        if "_auth" in st.query_params:
            st.query_params.pop("_auth", None)
        usr = st.session_state.get("layer3_auth_user", "Team Member")
        st.sidebar.success(f"👤 Workplace Login: **{usr}**")
        if st.sidebar.button("🔒 Sign Out", use_container_width=True):
            for k in (
                "layer3_auth_ok",
                "layer3_auth_user",
                "layer3_auth_token",
                "layer3_otp_code",
                "layer3_otp_email",
                "layer3_otp_ts",
                "gcp_oauth_creds_json",
            ):
                st.session_state.pop(k, None)
            st.query_params.clear()
            st.rerun()
        return True

    _, col_mid, _ = st.columns([0.05, 3, 0.05])
    with col_mid:
        _hdr={"l1":"## 🔐 Step 1: Layer-1 Content & Script Maker Sign-In","l5":"## 🔐 Step 1: Layer-5 Content Enhancement Studio Sign-In"}.get(_mode,"## 🔐 Step 1: Layer-4 Workplace Sign-In")
        st.markdown(_hdr)
        st.caption("Verify your approved email ID via 6-digit OTP once to enter the QA workspace.")

        tab_labels = (["📧 Email ID + OTP Login"] if approved else []) + (
            [("🔑 Layer-5 Passcode" if is_l5 else "🔑 Team Passcode")] if passcode else []
        )
        tabs = st.tabs(tab_labels)
        idx = 0

        if approved:
            with tabs[idx]:
                with st.form("layer3_send_otp_form", clear_on_submit=False):
                    email_in = st.text_input(
                        "Approved Work Email ID:",
                        value=st.session_state.get("layer3_otp_email", ""),
                        placeholder="sandeep1.shrivastava@upgrad.com",
                    ).strip().lower()
                    if st.form_submit_button("📨 Send 6-Digit OTP", type="primary", use_container_width=True):
                        if not email_in or "@" not in email_in:
                            st.error("Please enter a valid email address.")
                        elif email_in not in approved:
                            st.error("Access denied: This email ID is not in APPROVED_EMAILS.")
                        else:
                            code = f"{py_secrets.randbelow(900000) + 100000}"
                            with st.spinner("Sending 6-digit verification code..."):
                                ok, status = send_otp_email(email_in, code)
                            if ok:
                                st.session_state.update(
                                    {
                                        "layer3_otp_code": code,
                                        "layer3_otp_email": email_in,
                                        "layer3_otp_ts": time.time(),
                                    }
                                )
                                st.success(f"6-digit OTP sent to **{email_in}** (valid for 15 minutes).")
                            else:
                                st.error(status)

                if st.session_state.get("layer3_otp_email"):
                    target = st.session_state["layer3_otp_email"]
                    with st.form("layer3_verify_otp_form", clear_on_submit=False):
                        entered = st.text_input(
                            f"Enter 6-Digit OTP sent to {target}:",
                            max_chars=6,
                            placeholder="123456",
                        ).strip()
                        if st.form_submit_button("✅ Verify OTP & Enter Workspace", type="primary", use_container_width=True):
                            if time.time() - st.session_state.get("layer3_otp_ts", 0) > 900:
                                st.error("OTP expired (15-minute limit). Please request a new code.")
                            elif hmac.compare_digest(entered, str(st.session_state.get("layer3_otp_code", ""))):
                                tok = create_signed_auth_token(target)
                                st.session_state["layer3_auth_ok"] = True
                                st.session_state["layer3_auth_user"] = target
                                st.session_state["layer3_auth_token"] = tok
                                st.query_params.pop("_auth", None)
                                st.rerun()
                            else:
                                st.error("Invalid verification code.")
            idx += 1

        if passcode:
            with tabs[idx]:
                with st.form("layer3_passcode_form", clear_on_submit=False):
                    pw = st.text_input("Team Passcode:", type="password", placeholder="Enter team passcode")
                    if st.form_submit_button("Unlock with Passcode", type="primary", use_container_width=True):
                        if hmac.compare_digest(pw.strip(), passcode):
                            tok = create_signed_auth_token("Passcode Session")
                            st.session_state["layer3_auth_ok"] = True
                            st.session_state["layer3_auth_user"] = "Passcode Session"
                            st.session_state["layer3_auth_token"] = tok
                            st.query_params.pop("_auth", None)
                            st.rerun()
                        else:
                            st.error("Incorrect passcode.")

    return False


