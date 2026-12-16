#!/usr/bin/env python3
"""
Cloud Sync Runner for GitHub Actions + GitHub Pages (AES-256-GCM Encrypted):
1. Authenticates to Google Drive (readonly) via Service Account JWT (pure cryptography + urllib).
2. Exports every enabled sheet in sheets_config.json to temp .xlsx files.
3. Decrypts previous data/state.enc (AES-256-GCM) so zero plaintext student data sits in Git.
4. Parses all sheets (specialized 5-sheet analytics + generic auto-analytics for any new sheet),
   computes diffs, and builds AES-256-GCM encrypted dist/index.html (+ dist/.nojekyll).
5. Saves encrypted data/state.enc for the next daily run.
6. Optionally sends a private Email notification (Gmail SMTP) if new submissions are detected
   and SMTP_USER / SMTP_APP_PASSWORD / NOTIFY_EMAIL secrets are configured.
7. Never prints plaintext student details to stdout or GitHub Actions public logs!
"""

import argparse
import base64
import json
import os
import smtplib
import sys
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
REPO_ROOT = os.path.dirname(SCRIPT_DIR)
sys.path.insert(0, SCRIPT_DIR)

import dashboard_engine as eng

from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import padding
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

CONFIG_PATH = os.path.join(REPO_ROOT, "sheets_config.json")
STATE_ENC_PATH = os.path.join(REPO_ROOT, "data", "state.enc")
DIST_DIR = os.path.join(REPO_ROOT, "dist")
DIST_HTML_PATH = os.path.join(DIST_DIR, "index.html")
TZ_MACAU = timezone(timedelta(hours=8))

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def b64url(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode("ascii")


def get_google_access_token(sa_info: dict) -> str:
    """Exchange Google Service Account JSON for an OAuth2 access token (drive.readonly)."""
    now = int(time.time())
    header = {"alg": "RS256", "typ": "JWT"}
    claim = {
        "iss": sa_info["client_email"],
        "scope": "https://www.googleapis.com/auth/drive.readonly",
        "aud": sa_info.get("token_uri", "https://oauth2.googleapis.com/token"),
        "exp": now + 3600,
        "iat": now,
    }
    signing_input = f"{b64url(json.dumps(header).encode())}.{b64url(json.dumps(claim).encode())}".encode("ascii")
    private_key = serialization.load_pem_private_key(
        sa_info["private_key"].encode("utf-8"),
        password=None,
    )
    signature = private_key.sign(signing_input, padding.PKCS1v15(), hashes.SHA256())
    assertion = signing_input.decode("ascii") + "." + b64url(signature)

    body = urllib.parse.urlencode(
        {
            "grant_type": "urn:ietf:params:oauth:grant-type:jwt-bearer",
            "assertion": assertion,
        }
    ).encode("utf-8")

    req = urllib.request.Request(
        claim["aud"],
        data=body,
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=30) as resp:
        token_data = json.loads(resp.read().decode("utf-8"))
    return token_data["access_token"]


def download_sheet_xlsx(access_token: str, file_id: str, out_path: str):
    """Export native Google Sheet to .xlsx; fallback to direct download for uploaded .xlsx files."""
    headers = {"Authorization": f"Bearer {access_token}"}
    export_url = (
        f"https://www.googleapis.com/drive/v3/files/{urllib.parse.quote(file_id)}/export"
        f"?mimeType={urllib.parse.quote(XLSX_MIME)}"
    )
    req = urllib.request.Request(export_url, headers=headers)
    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            data = resp.read()
    except urllib.error.HTTPError as e:
        if e.code in (400, 403):
            # Fallback if it is a binary .xlsx already stored in Drive
            dl_url = f"https://www.googleapis.com/drive/v3/files/{urllib.parse.quote(file_id)}?alt=media"
            req2 = urllib.request.Request(dl_url, headers=headers)
            with urllib.request.urlopen(req2, timeout=60) as resp2:
                data = resp2.read()
        else:
            raise
    with open(out_path, "wb") as f:
        f.write(data)


def encrypt_json(obj: dict, password: str) -> dict:
    iterations = 200000
    salt = os.urandom(16)
    iv = os.urandom(12)
    kdf = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iterations)
    key = kdf.derive(password.encode("utf-8"))
    plaintext = json.dumps(obj, ensure_ascii=False).encode("utf-8")
    ct = AESGCM(key).encrypt(iv, plaintext, None)
    return {
        "v": 1,
        "alg": "AES-256-GCM",
        "iterations": iterations,
        "salt": base64.b64encode(salt).decode("ascii"),
        "iv": base64.b64encode(iv).decode("ascii"),
        "ct": base64.b64encode(ct).decode("ascii"),
    }


def decrypt_json(bundle: dict, password: str) -> dict:
    salt = base64.b64decode(bundle["salt"])
    iv = base64.b64decode(bundle["iv"])
    ct = base64.b64decode(bundle["ct"])
    iterations = int(bundle.get("iterations", 200000))
    kdf = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=iterations)
    key = kdf.derive(password.encode("utf-8"))
    plain = AESGCM(key).decrypt(iv, ct, None)
    return json.loads(plain.decode("utf-8"))


def load_encrypted_state(password: str):
    if not os.path.exists(STATE_ENC_PATH):
        return None
    try:
        with open(STATE_ENC_PATH, "r", encoding="utf-8") as f:
            bundle = json.load(f)
        return decrypt_json(bundle, password)
    except Exception:
        # Password rotated or corrupt state -> treat as fresh baseline cleanly
        return None


def save_encrypted_state(state_obj: dict, password: str):
    os.makedirs(os.path.dirname(STATE_ENC_PATH), exist_ok=True)
    bundle = encrypt_json(state_obj, password)
    with open(STATE_ENC_PATH, "w", encoding="utf-8") as f:
        json.dump(bundle, f, ensure_ascii=False, indent=2)
        f.write("\n")


def format_email_html(run_time_str, is_first_run, sheets_cfg, parsed, new_items, dashboard_url):
    total_new = sum(len(v) for v in new_items.values())
    sections = []
    for s in sheets_cfg:
        key = s["key"]
        items = new_items.get(key, [])
        if not items:
            continue
        ptype = parsed[key]["type"]
        rows_html = []
        for it in items[:25]:
            if ptype == "typing_cn":
                rows_html.append(f"<li><code>{it['timestamp']}</code> | <b>{it['class']} #{it['student_id']}</b> | {it['mode']} | 字速 {it['speed']} 字/分 | 準確率 {it['accuracy']}%</li>")
            elif ptype == "timss":
                rows_html.append(f"<li><code>{it['timestamp']}</code> | <b>{it['class']} #{it['student_id']}</b> | {it['level']} | ⭐ {it['stars']} | 用時 {it['elapsed_sec']} 秒</li>")
            elif ptype == "bonus_2627":
                rows_html.append(f"<li><b>{it['class']} #{it['student_id']}</b> | {it['lesson']}：{it['old_val']} → <b>{it['new_val']}</b>（{it['delta']:+g}）</li>")
            elif ptype == "game_scores":
                rows_html.append(f"<li><code>{it['timestamp']}</code> | <b>{it['class']} #{it['student_id']}</b> | 總積分 {it['total_pts']} | 準確率 {it['accuracy']}% | 大魔王：{it['boss_text']}</li>")
            elif ptype == "p3_wind":
                rows_html.append(f"<li><code>{it['timestamp']}</code> | <b>{it['class']} #{it['student_id']}</b> | 總分 {it['score']} | 答對 {it['correct_text']}</li>")
            else:
                summ = eng.summarize_generic_record(it, parsed[key]["numeric_cols"])
                rows_html.append(f"<li><code>{it['timestamp']}</code> | <b>{it['class']} #{it['student_id']}</b> | {summ}</li>")
        more = f"<li>（其餘 {len(items) - 25} 筆請於線上儀表板查看）</li>" if len(items) > 25 else ""
        sections.append(f"<h3 style='color:#1e1b4b;margin:16px 0 6px;'>{s['name']}（新增 {len(items)} 筆）</h3><ul style='margin:0;padding-left:20px;line-height:1.7;'>{''.join(rows_html)}{more}</ul>")

    if not sections:
        body_detail = "<p style='color:#475569;'>本次測試執行已順利完成，目前無新增提交紀錄。</p>"
    else:
        body_detail = "".join(sections)

    link_btn = (
        f"<p style='margin-top:20px;'><a href='{dashboard_url}' style='display:inline-block;padding:10px 18px;background:#4f46e5;color:#fff;text-decoration:none;border-radius:8px;font-weight:bold;'>開啟線上互動儀表板 ↗</a></p>"
        if dashboard_url
        else ""
    )

    subject = (
        f"🔔 學生網上資料新提交通知：偵測到 {total_new} 筆新資料（{run_time_str[:10]}）"
        if total_new > 0
        else f"✅ 學生網上資料儀表板同步完成（{run_time_str[:10]}）"
    )
    html_body = f"""
    <div style="font-family:-apple-system,BlinkMacSystemFont,'PingFang TC',sans-serif;max-width:680px;color:#0f172a;">
      <h2 style="margin:0 0 8px;">學生網上資料統整與分析通知</h2>
      <p style="margin:0 0 14px;color:#64748b;font-size:13px;">同步時間：{run_time_str}（Asia/Macau）｜追蹤試算表：{len(sheets_cfg)} 份</p>
      {body_detail}
      {link_btn}
      <hr style="border:none;border-top:1px solid #e2e8f0;margin:22px 0 12px;"/>
      <p style="font-size:12px;color:#94a3b8;">本通知由 GitHub Actions 雲端排程自動發送。線上儀表板受 AES-256 密碼保護。</p>
    </div>
    """
    return subject, html_body


def send_email_if_configured(subject: str, html_body: str) -> bool:
    smtp_user = os.environ.get("SMTP_USER", "").strip()
    smtp_pass = os.environ.get("SMTP_APP_PASSWORD", "").strip()
    notify_to = os.environ.get("NOTIFY_EMAIL", "").strip() or smtp_user
    if not (smtp_user and smtp_pass and notify_to):
        return False

    msg = MIMEMultipart("alternative")
    msg["Subject"] = subject
    msg["From"] = smtp_user
    msg["To"] = notify_to
    msg.attach(MIMEText(html_body, "html", "utf-8"))

    smtp_host = os.environ.get("SMTP_HOST", "smtp.gmail.com").strip()
    smtp_port = int(os.environ.get("SMTP_PORT", "465"))
    with smtplib.SMTP_SSL(smtp_host, smtp_port, timeout=30) as server:
        server.login(smtp_user, smtp_pass)
        server.sendmail(smtp_user, [e.strip() for e in notify_to.split(",") if e.strip()], msg.as_string())
    return True


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--local-exports", help="Use local .xlsx directory instead of calling Google Drive API (for offline testing)")
    parser.add_argument("--password", help="Override DASHBOARD_PASSWORD env var (for local testing)")
    args = parser.parse_args()

    password = (args.password or os.environ.get("DASHBOARD_PASSWORD", "")).strip()
    if not password:
        print("ERROR: Missing DASHBOARD_PASSWORD secret.", file=sys.stderr)
        sys.exit(1)

    with open(CONFIG_PATH, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    sheets_cfg = [s for s in cfg.get("sheets", []) if s.get("enabled", True)]
    if not sheets_cfg:
        print("ERROR: No enabled sheets found in sheets_config.json.", file=sys.stderr)
        sys.exit(1)

    run_time_str = datetime.now(TZ_MACAU).strftime("%Y-%m-%d %H:%M:%S")

    with tempfile.TemporaryDirectory() as tmpdir:
        export_dir = args.local_exports or tmpdir
        if not args.local_exports:
            sa_raw = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
            if not sa_raw:
                print("ERROR: Missing GOOGLE_SERVICE_ACCOUNT_JSON secret.", file=sys.stderr)
                sys.exit(1)
            sa_info = json.loads(sa_raw)
            token = get_google_access_token(sa_info)
            for s in sheets_cfg:
                out_path = os.path.join(export_dir, f"{s['key']}.xlsx")
                download_sheet_xlsx(token, s["file_id"], out_path)

        parsed = {}
        for s in sheets_cfg:
            key = s["key"]
            xlsx_path = os.path.join(export_dir, f"{key}.xlsx")
            raw_sheets = eng.read_xlsx(xlsx_path)
            fn = eng.PARSERS.get(s.get("parser", "generic"), eng.parse_generic)
            parsed[key] = fn(key, raw_sheets)

    prev_state = load_encrypted_state(password)
    is_first_run, new_items = eng.compute_diffs(prev_state, sheets_cfg, parsed)
    profiles = eng.build_consolidated_students(sheets_cfg, parsed)
    feed = eng.build_latest_feed(sheets_cfg, parsed, new_items)

    payload = {
        "run_time": run_time_str,
        "is_first_run": is_first_run,
        "sheets_meta": sheets_cfg,
        "new_items": new_items,
        "profiles": profiles,
        "feed": feed[:80],
        "data": parsed,
    }

    os.makedirs(DIST_DIR, exist_ok=True)
    bundle = encrypt_json(payload, password)
    with open(DIST_HTML_PATH, "w", encoding="utf-8") as f:
        f.write(eng.build_html_document(payload, encrypted_bundle=bundle))
    with open(os.path.join(DIST_DIR, ".nojekyll"), "w", encoding="utf-8") as f:
        f.write("")

    new_state = eng.build_state(sheets_cfg, parsed, run_time_str)
    save_encrypted_state(new_state, password)

    total_new = sum(len(v) for v in new_items.values())
    force_notify = os.environ.get("FORCE_NOTIFY", "").lower() in ("1", "true", "yes")
    dashboard_url = os.environ.get("DASHBOARD_URL", "").strip()

    email_sent = False
    if (not is_first_run and total_new > 0) or force_notify:
        subject, html_body = format_email_html(run_time_str, is_first_run, sheets_cfg, parsed, new_items, dashboard_url)
        try:
            email_sent = send_email_if_configured(subject, html_body)
        except Exception as e:
            print(f"WARNING: Email notification failed: {type(e).__name__}", file=sys.stderr)

    # Privacy-safe log output (zero student PII in public Actions logs!)
    summary_line = (
        f"Sync OK | time={run_time_str} Asia/Macau | sheets={len(sheets_cfg)} | "
        f"first_run={is_first_run} | new_items={total_new} | email_sent={email_sent}"
    )
    print(summary_line)

    step_summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if step_summary:
        with open(step_summary, "a", encoding="utf-8") as sf:
            sf.write(f"### ✅ 學生試算表雲端同步完成\n\n")
            sf.write(f"- **同步時間**：`{run_time_str}`（Asia/Macau）\n")
            sf.write(f"- **啟用試算表數量**：{len(sheets_cfg)} 份\n")
            sf.write(f"- **本次偵測新增**：{total_new} 筆\n")
            sf.write(f"- **Email 通知**：{'已寄出' if email_sent else '未觸發或未設定 SMTP'}\n")
            if dashboard_url:
                sf.write(f"- **線上加密儀表板**：{dashboard_url}\n")


if __name__ == "__main__":
    main()
