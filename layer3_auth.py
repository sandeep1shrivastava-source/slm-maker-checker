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
    return tok


def send_otp_email(to_email: str, code: str) -> tuple[bool, str]:
    host = str(st.secrets.get("SMTP_HOST", "smtp.gmail.com")).strip()
    port = int(str(st.secrets.get("SMTP_PORT", 587)).strip())
    user = str(st.secrets.get("SMTP_USER") or st.secrets.get("SENDER_EMAIL") or "").strip()
    pwd = str(st.secrets.get("SMTP_PASS") or st.secrets.get("APP_PASSWORD") or "").strip()

    if not user or not pwd:
        return False, "SMTP_USER or SMTP_PASS is missing in Streamlit Secrets."

    msg = MIMEText(
        f"Academic QA Platform (Layer-4 Document Auditor)\n\n"
        f"Your one-time sign-in verification code is: {code}\n\n"
        "This code expires in 15 minutes.",
        "plain",
        "utf-8",
    )
    msg["Subject"] = f"QA Verification Code: {code}"
    msg["From"] = f"Academic QA Platform <{user}>"
    msg["To"] = to_email

    try:
        if port == 465:
            with smtplib.SMTP_SSL(host, port, timeout=20) as server:
                server.login(user, pwd)
                server.sendmail(user, [to_email], msg.as_string())
        else:
            with smtplib.SMTP(host, port, timeout=20) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                server.login(user, pwd)
                server.sendmail(user, [to_email], msg.as_string())
        return True, "Sent"
    except smtplib.SMTPAuthenticationError:
        return (
            False,
            "SMTP login rejected. Ensure SMTP_USER is your full email and SMTP_PASS is a 16-character App Password.",
        )
    except Exception as exc:
        return False, f"SMTP error ({type(exc).__name__}): {exc}"


def _l5_sso():
    sec=str(st.secrets.get("SSO_SECRET","")).strip(); u=str(st.query_params.get("sso_user","")).strip().lower(); exp=str(st.query_params.get("exp","")).strip(); sig=str(st.query_params.get("sig","")).strip()
    if not(sec and u and exp and sig) or int(exp)<int(time.time()): return None
    exp_sig=hmac.new(sec.encode(),f"{u}:{exp}".encode(),hashlib.sha256).hexdigest()
    return u if hmac.compare_digest(sig,exp_sig) else None
def require_team_auth() -> bool:
    _mode=str(st.session_state.get("_app_layer_mode","l4")).lower()
    is_l5=_mode=="l5"
    if is_l5 and not st.session_state.get("layer3_auth_ok",False) and _l5_sso():
        u=_l5_sso(); tok=create_signed_auth_token(u); st.session_state.update({"layer3_auth_ok":True,"layer3_auth_user":u,"layer3_auth_token":tok}); st.query_params.clear(); st.query_params["_auth"]=tok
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

    # If already signed in, keep _auth in URL and exit BEFORE rendering any login form
    if st.session_state.get("layer3_auth_ok", False):
        tok = get_current_auth_token()
        if st.query_params.get("_auth") != tok:
            st.query_params["_auth"] = tok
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

    _, col_mid, _ = st.columns([1, 1.5, 1])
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
                                st.query_params["_auth"] = tok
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
                            st.query_params["_auth"] = tok
                            st.rerun()
                        else:
                            st.error("Incorrect passcode.")

    return False

# ==============================================================================
# STAGE 0 (TOP OF PIPELINE): SYLLABUS VS. SUBJECT STRUCTURE VERIFICATION GATE
# ==============================================================================
def _render_layer0_stage0_gate():
    try:
        import layer0_structure_verifier as _l0_ver
    except Exception as _imp_err:
        st.warning(f"Layer 0 module load notice: {_imp_err}")
        return

    def _extract_pdf_text(uploaded_pdf) -> str:
        raw = uploaded_pdf.getvalue()
        for mod_name in ("pypdf", "PyPDF2"):
            try:
                import io
                mod = __import__(mod_name)
                rdr = mod.PdfReader(io.BytesIO(raw))
                return "\n".join((pg.extract_text() or "") for pg in rdr.pages)
            except Exception:
                pass
        try:
            import io, pdfplumber
            with pdfplumber.open(io.BytesIO(raw)) as pdf:
                return "\n".join((pg.extract_text() or "") for pg in pdf.pages)
        except Exception:
            raise RuntimeError("No PDF reader library (pypdf / PyPDF2 / pdfplumber) installed.")

    with st.expander("Stage 0: Structure vs. Syllabus Review Gate (Run Before Manuscript Audit)", expanded=True):
        st.info(
            "Pipeline Sequence: **Stage 0 (Structure Review)** → **Stage 1 (Layer 4 Audit 1)** → "
            "**Stage 2 (Layer 5 Remediation)** → **Stage 3 (Layer 4 Audit 2)**"
        )
        c_l0_1, c_l0_2 = st.columns(2)
        with c_l0_1:
            l0_syl_file = st.file_uploader(
                "1. Upload Official University Syllabus (.pdf)", type=["pdf"], key="l0_top_syllabus_pdf"
            )
        with c_l0_2:
            l0_struct_file = st.file_uploader(
                "2. Upload Content Team Structure (.docx)", type=["docx"], key="l0_top_structure_docx"
            )

        l0_subj_input = st.text_input(
            "Subject Name (optional — auto-detected from Structure filename if left blank)",
            value="",
            key="l0_top_subject_name",
        )

        if l0_syl_file is not None and l0_struct_file is not None:
            if st.button("Verify Structure Against Syllabus (Stage 0)", key="l0_top_run_btn", type="primary"):
                with st.spinner("Verifying Subject Structure against Syllabus rules..."):
                    syl_text = _extract_pdf_text(l0_syl_file)
                    subj_name = l0_subj_input.strip()
                    if not subj_name:
                        subj_name = (
                            l0_struct_file.name.rsplit(".", 1)[0]
                            .replace("Units & Structure", "")
                            .replace("Units and Structure", "")
                            .strip(" -_")
                        )
                    struct_bytes = l0_struct_file.getvalue()
                    syl_meta = _l0_ver.extract_course_from_syllabus_text(syl_text, subj_name)
                    audit_res = _l0_ver.verify_structure_against_syllabus(syl_meta, struct_bytes)
                    st.session_state["l0_last_audit"] = audit_res
                    st.session_state["l0_last_struct_bytes"] = struct_bytes
                    st.session_state["l0_last_struct_name"] = l0_struct_file.name

        if "l0_last_audit" in st.session_state:
            res = st.session_state["l0_last_audit"]
            if res["status"].startswith("APPROVED"):
                st.success(f"Stage 0 Gate Passed: {res['status']} — {res['subject']} (Ready for SLM Authoring & Layer 4 Audit)")
            else:
                st.warning(f"Stage 0 Gate Flagged: {res['status']} — {res['subject']}")

            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Assigned Credits", res["credits"])
            m2.metric("Unit Count", f"{res['actual_units']} / {res['expected_units']}")
            m3.metric("Syllabus Topic Coverage", f"{res['topic_coverage_pct']}%")
            m4.metric("Emoji Hits", res["emoji_count"])

            if res["missing_topics"]:
                st.error(f"Omitted Syllabus Topics ({len(res['missing_topics'])}):")
                for t in res["missing_topics"]:
                    st.write(f"- {t}")

            if res["missing_self_study"]:
                st.error(f"Omitted Self-Study Topics ({len(res['missing_self_study'])}):")
                for s in res["missing_self_study"]:
                    st.write(f"- {s}")

            if res["leaked_self_study_labels"]:
                st.warning(
                    f"Explicit 'Self-Study / Self-Learning Topic' labels detected ({len(res['leaked_self_study_labels'])}) — "
                    "must be included as regular topics without the label:"
                )
                for lbl in res["leaked_self_study_labels"]:
                    st.write(f"- {lbl}")

            if res["sequence_violations"]:
                st.warning(f"Sequence Order Mismatches ({len(res['sequence_violations'])}):")
                for sv in res["sequence_violations"]:
                    st.write(f"- {sv}")

            if res["schema_gaps"]:
                st.info(f"Unit Schema / 5-LO Checks ({len(res['schema_gaps'])}):")
                for sg in res["schema_gaps"][:15]:
                    st.write(f"- {sg}")

            reconciled_bytes = _l0_ver.build_reconciled_structure_bytes(
                st.session_state["l0_last_struct_bytes"], res
            )
            st.download_button(
                label="Download Reconciled / Cleaned Structure (.docx)",
                data=reconciled_bytes,
                file_name=f"Verified_{st.session_state['l0_last_struct_name']}",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key="l0_top_dl_btn",
            )
    st.markdown("---")

_render_layer0_stage0_gate()
