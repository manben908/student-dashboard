#!/usr/bin/env python3
"""
Config-Driven Student Google Sheets Monitor & Dashboard Builder:
- Reads tracked sheets dynamically from sheets_config.json (add/remove/disable anytime!)
- Supports specialized parsers (typing_cn, timss, bonus_2627, game_scores, p3_wind)
  AND an automatic 'generic' parser + interactive chart renderer for ANY newly added sheet.
- Detects new submissions & bonus point changes against state.json.
- Generates:
  1. dashboard.html (local offline interactive HTML dashboard)
  2. site/index.html (AES-256-GCM password-protected online version for GitHub Pages,
     generated automatically when publish_password.txt is present)
  3. consolidated_students.csv (UTF-8 BOM, dynamic columns matching active sheets)
  4. latest_report.md (structured Markdown summary)
  5. state.json (persistent diff state)
"""

import argparse
import base64
import csv
import hashlib
import json
import os
import re
import subprocess
import sys
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta, timezone

BASE_DIR = "/Users/man/.gemini/antigravity/scratch/student-sheets-monitor"
CONFIG_PATH = os.path.join(BASE_DIR, "sheets_config.json")
EXPORTS_DIR = os.path.join(BASE_DIR, "exports")
STATE_PATH = os.path.join(BASE_DIR, "state.json")
DASHBOARD_PATH = os.path.join(BASE_DIR, "dashboard.html")
SITE_DIR = os.path.join(BASE_DIR, "site")
SITE_HTML_PATH = os.path.join(SITE_DIR, "index.html")
PASSWORD_PATH = os.path.join(BASE_DIR, "publish_password.txt")
CSV_PATH = os.path.join(BASE_DIR, "consolidated_students.csv")
REPORT_PATH = os.path.join(BASE_DIR, "latest_report.md")

TZ_MACAU = timezone(timedelta(hours=8))

NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pkg": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def load_sheets_config():
    with open(CONFIG_PATH, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    enabled = [s for s in cfg.get("sheets", []) if s.get("enabled", True)]
    return enabled


def col_to_idx(col_str):
    idx = 0
    for ch in col_str:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def read_xlsx(path):
    """Pure-stdlib .xlsx reader returning dict[sheet_name -> list[list[str]]]."""
    sheets = {}
    if not os.path.exists(path):
        return sheets
    with zipfile.ZipFile(path, "r") as z:
        shared_strings = []
        if "xl/sharedStrings.xml" in z.namelist():
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall("main:si", NS):
                texts = [
                    t.text or ""
                    for t in si.iter(
                        "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t"
                    )
                ]
                shared_strings.append("".join(texts))

        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rel_map = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in rels.findall("pkg:Relationship", NS)
        }

        for sheet_el in wb.findall(".//main:sheet", NS):
            name = sheet_el.attrib["name"]
            rid = sheet_el.attrib[
                "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
            ]
            target = rel_map.get(rid, "")
            if not target.startswith("xl/"):
                target = "xl/" + target.lstrip("/")
            if target not in z.namelist():
                continue
            sroot = ET.fromstring(z.read(target))
            rows = []
            for row_el in sroot.findall(".//main:sheetData/main:row", NS):
                row_dict = {}
                max_c = -1
                for c in row_el.findall("main:c", NS):
                    ref = c.attrib.get("r", "")
                    m = re.match(r"^([A-Z]+)", ref)
                    c_idx = col_to_idx(m.group(1)) if m else (max_c + 1)
                    max_c = max(max_c, c_idx)
                    ctype = c.attrib.get("t", "")
                    val = ""
                    if ctype == "s":
                        v = c.find("main:v", NS)
                        if v is not None and v.text is not None:
                            val = shared_strings[int(v.text)]
                    elif ctype == "inlineStr":
                        texts = [
                            t.text or ""
                            for t in c.iter(
                                "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t"
                            )
                        ]
                        val = "".join(texts)
                    else:
                        v = c.find("main:v", NS)
                        if v is not None and v.text is not None:
                            val = v.text
                    row_dict[c_idx] = val
                if max_c >= 0:
                    row_list = [row_dict.get(i, "") for i in range(max_c + 1)]
                    if any(str(x).strip() != "" for x in row_list):
                        rows.append(row_list)
            sheets[name] = rows
    return sheets


def parse_excel_datetime(val):
    s = str(val).strip()
    if not s:
        return ""
    if "T" in s and ("Z" in s or "+" in s or "-" in s[10:]):
        try:
            iso = s.replace("Z", "+00:00")
            dt = datetime.fromisoformat(iso)
            if dt.tzinfo is not None:
                dt = dt.astimezone(TZ_MACAU)
            return dt.strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            return s
    try:
        num = float(s)
        if 35000 < num < 70000:
            epoch = datetime(1899, 12, 30)
            dt = epoch + timedelta(days=num)
            return dt.strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        pass
    return s


def parse_typing_duration(val):
    s = str(val).strip()
    if not s:
        return ""
    try:
        f = float(s)
        total_seconds = round(f * 24 * 60)
        mins, secs = divmod(total_seconds, 60)
        return f"{mins:02d}:{secs:02d}"
    except Exception:
        return s


def clean_num(val, default=0.0):
    try:
        return float(str(val).strip().replace("%", ""))
    except Exception:
        return default


def try_float(val):
    s = str(val).strip().replace("%", "")
    if not s:
        return None
    try:
        return float(s)
    except Exception:
        return None


def clean_int_str(val):
    s = str(val).strip()
    if not s:
        return ""
    try:
        f = float(s)
        if f.is_integer():
            return str(int(f))
        return str(f)
    except Exception:
        return s


def norm_class(val):
    s = str(val).strip()
    if not s:
        return "未填寫"
    if re.match(r"^[0-9]+[a-zA-Z]+$", s):
        return s.upper()
    return s


def row_sig(items):
    raw = "|".join(str(x).strip() for x in items)
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()[:16]


# ---------- Specialized Parsers ----------

def parse_typing_cn(key, sheets):
    records = []
    for tab, rows in sheets.items():
        if len(rows) < 2:
            continue
        for r in rows[1:]:
            r = r + [""] * max(0, 10 - len(r))
            ts = parse_excel_datetime(r[0])
            cls = norm_class(r[1])
            sid = clean_int_str(r[2])
            mode = str(r[3]).strip() or "未分類"
            limit = str(r[4]).strip()
            duration = parse_typing_duration(r[5])
            correct = int(round(clean_num(r[6])))
            total = int(round(clean_num(r[7])))
            acc_raw = clean_num(r[8])
            acc_pct = round(acc_raw * 100 if acc_raw <= 1.0001 else acc_raw, 1)
            speed = round(clean_num(r[9]), 1)
            is_test = "測試" in tab or "測試" in cls or "測試" in mode or sid == "0"
            sig = row_sig([key, tab, ts, cls, sid, mode, correct, total, speed])
            records.append(
                {
                    "sig": sig,
                    "tab": tab,
                    "timestamp": ts,
                    "class": cls,
                    "student_id": sid,
                    "mode": mode,
                    "time_limit": limit,
                    "duration": duration,
                    "correct_chars": correct,
                    "total_chars": total,
                    "accuracy": acc_pct,
                    "speed": speed,
                    "is_test": is_test,
                }
            )
    records.sort(key=lambda x: x["timestamp"], reverse=True)
    return {"type": "typing_cn", "records": records}


def parse_timss(key, sheets):
    records = []
    for tab, rows in sheets.items():
        if len(rows) < 2:
            continue
        for r in rows[1:]:
            r = r + [""] * max(0, 7 - len(r))
            ts = parse_excel_datetime(r[0])
            cls = norm_class(r[1])
            sid = clean_int_str(r[2])
            level = str(r[3]).strip() or "未分類"
            stars = int(round(clean_num(r[4])))
            q_raw = str(r[5]).strip()
            q_list = [q.strip() for q in q_raw.split(",") if q.strip()]
            elapsed_sec = int(round(clean_num(r[6])))
            sig = row_sig([key, tab, ts, cls, sid, level, stars, elapsed_sec])
            records.append(
                {
                    "sig": sig,
                    "tab": tab,
                    "timestamp": ts,
                    "class": cls,
                    "student_id": sid,
                    "level": level,
                    "stars": stars,
                    "questions": q_list,
                    "question_count": len(q_list),
                    "elapsed_sec": elapsed_sec,
                }
            )
    records.sort(key=lambda x: x["timestamp"], reverse=True)
    return {"type": "timss", "records": records}


def parse_bonus_2627(key, sheets):
    classes = {}
    cell_state = {}
    for tab, rows in sheets.items():
        if len(rows) < 2:
            continue
        headers = [str(h).strip() for h in rows[0]]
        lessons = headers[1:]
        students = []
        for r in rows[1:]:
            if not r or not str(r[0]).strip():
                continue
            sid = clean_int_str(r[0])
            scores = {}
            total = 0.0
            for i, lesson in enumerate(lessons):
                val = clean_num(r[i + 1] if i + 1 < len(r) else 0)
                val_clean = int(val) if float(val).is_integer() else round(val, 2)
                scores[lesson] = val_clean
                total += val
                cell_key = f"{tab}|{sid}|{lesson}"
                cell_state[cell_key] = val_clean
            total_clean = int(total) if float(total).is_integer() else round(total, 2)
            students.append(
                {
                    "class": norm_class(tab),
                    "student_id": sid,
                    "scores": scores,
                    "total": total_clean,
                }
            )
        classes[norm_class(tab)] = {
            "tab": tab,
            "lessons": lessons,
            "students": students,
        }
    return {"type": "bonus_2627", "classes": classes, "cell_state": cell_state}


def parse_game_scores(key, sheets):
    records = []
    for tab, rows in sheets.items():
        if len(rows) < 2:
            continue
        for r in rows[1:]:
            r = r + [""] * max(0, 13 - len(r))
            ts = parse_excel_datetime(r[0])
            cls = norm_class(r[1])
            sid = clean_int_str(r[2])
            total_pts = int(round(clean_num(r[3])))
            optics = int(round(clean_num(r[4])))
            air = int(round(clean_num(r[5])))
            wind = int(round(clean_num(r[6])))
            boss = str(r[7]).strip()
            fastest_ms = int(round(clean_num(r[8])))
            fastest_str = str(r[9]).strip() or "未通關"
            correct = int(round(clean_num(r[10])))
            total_q = int(round(clean_num(r[11])))
            acc = round(clean_num(r[12]), 1)
            sig = row_sig([key, tab, ts, cls, sid, total_pts, fastest_ms])
            records.append(
                {
                    "sig": sig,
                    "tab": tab,
                    "timestamp": ts,
                    "class": cls,
                    "student_id": sid,
                    "total_pts": total_pts,
                    "optics": optics,
                    "air": air,
                    "wind": wind,
                    "boss_defeated": boss == "是",
                    "boss_text": boss or "否",
                    "fastest_ms": fastest_ms,
                    "fastest_str": fastest_str,
                    "correct": correct,
                    "total_q": total_q,
                    "accuracy": acc,
                }
            )
    records.sort(key=lambda x: x["timestamp"], reverse=True)
    return {"type": "game_scores", "records": records}


def parse_p3_wind(key, sheets):
    records = []
    for tab, rows in sheets.items():
        if len(rows) < 2:
            continue
        headers = [str(h).strip() for h in rows[0]]
        q_cols = [h for h in headers[5:] if h] or [f"Q{i}" for i in range(1, 11)]
        for r in rows[1:]:
            r = r + [""] * max(0, 5 + len(q_cols) - len(r))
            ts = parse_excel_datetime(r[0])
            cls = norm_class(r[1])
            sid = clean_int_str(r[2])
            score = round(clean_num(r[3]), 1)
            score_val = int(score) if float(score).is_integer() else score
            correct_text = str(r[4]).strip()
            answers = {}
            correct_cnt = 0
            for i, qn in enumerate(q_cols):
                ans = str(r[5 + i]).strip()
                answers[qn] = ans
                if "(O)" in ans.upper() or ans.upper() == "O":
                    correct_cnt += 1
            sig = row_sig([key, tab, ts, cls, sid, score_val, correct_text])
            records.append(
                {
                    "sig": sig,
                    "tab": tab,
                    "timestamp": ts,
                    "class": cls,
                    "student_id": sid,
                    "score": score_val,
                    "correct_text": correct_text,
                    "correct_cnt": correct_cnt,
                    "total_q": len(q_cols),
                    "answers": answers,
                }
            )
    records.sort(key=lambda x: x["timestamp"], reverse=True)
    return {"type": "p3_wind", "records": records}


# ---------- Automatic Generic Parser for ANY New Sheet ----------

def detect_col(headers, patterns):
    for i, h in enumerate(headers):
        hl = h.lower()
        for pat in patterns:
            if pat in hl:
                return i
    return None


def parse_generic(key, sheets):
    """Automatically parses any arbitrary Google Sheet for independent analytics & diffing."""
    all_headers = []
    records = []
    for tab, rows in sheets.items():
        if len(rows) < 2:
            continue
        raw_headers = [str(h).strip() or f"欄位{i+1}" for i, h in enumerate(rows[0])]
        for h in raw_headers:
            if h not in all_headers:
                all_headers.append(h)

        ts_idx = detect_col(raw_headers, ["時間", "timestamp", "date", "日期", "提交"])
        cls_idx = detect_col(raw_headers, ["班級", "班別", "class"])
        sid_idx = detect_col(raw_headers, ["學號", "座號", "編號", "student", "姓名", "name"])

        for r in rows[1:]:
            r = r + [""] * max(0, len(raw_headers) - len(r))
            row_obj = {}
            for i, h in enumerate(raw_headers):
                val = str(r[i]).strip()
                if i == ts_idx:
                    val = parse_excel_datetime(val)
                elif i == cls_idx:
                    val = norm_class(val)
                elif i == sid_idx:
                    val = clean_int_str(val)
                else:
                    # Convert Excel serial dates if header looks like time/date
                    if any(k in h.lower() for k in ["時間", "日期", "time", "date"]):
                        val = parse_excel_datetime(val)
                    else:
                        f = try_float(val)
                        if f is not None and f.is_integer() and "." in val:
                            val = str(int(f))
                row_obj[h] = val

            ts = row_obj[raw_headers[ts_idx]] if ts_idx is not None else ""
            cls = row_obj[raw_headers[cls_idx]] if cls_idx is not None else norm_class(tab)
            sid = row_obj[raw_headers[sid_idx]] if sid_idx is not None else ""
            sig = row_sig([key, tab] + [row_obj[h] for h in raw_headers])
            records.append(
                {
                    "sig": sig,
                    "tab": tab,
                    "timestamp": ts,
                    "class": cls,
                    "student_id": sid,
                    "fields": row_obj,
                }
            )

    # Identify numeric & categorical columns across records
    numeric_cols = []
    category_cols = []
    skip_lower = {"時間", "提交時間", "timestamp", "學號", "座號", "班級", "班別", "class"}
    for h in all_headers:
        if h.lower() in skip_lower or "時間" in h or "timestamp" in h.lower():
            continue
        vals = [rec["fields"].get(h, "") for rec in records if rec["fields"].get(h, "") != ""]
        if not vals:
            continue
        nums = [try_float(v) for v in vals]
        num_ratio = sum(1 for x in nums if x is not None) / len(vals)
        if num_ratio >= 0.7:
            numeric_cols.append(h)
        elif 1 <= len(set(vals)) <= 20:
            category_cols.append(h)

    records.sort(key=lambda x: x["timestamp"], reverse=True)
    return {
        "type": "generic",
        "headers": all_headers,
        "numeric_cols": numeric_cols,
        "category_cols": category_cols,
        "records": records,
    }


PARSERS = {
    "typing_cn": parse_typing_cn,
    "timss": parse_timss,
    "bonus_2627": parse_bonus_2627,
    "game_scores": parse_game_scores,
    "p3_wind": parse_p3_wind,
    "generic": parse_generic,
}


def load_state():
    if os.path.exists(STATE_PATH):
        try:
            with open(STATE_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return None


def compute_diffs(prev_state, sheets_cfg, parsed):
    is_first_run = prev_state is None
    new_items = {s["key"]: [] for s in sheets_cfg}
    if is_first_run:
        return is_first_run, new_items

    prev_sigs = prev_state.get("signatures", {})
    prev_bonus_map = prev_state.get("bonus_cells_by_key", {})
    # Backwards compatibility with v1 state.json
    if not prev_bonus_map and "bonus_cells" in prev_state:
        prev_bonus_map = {"2627加分": prev_state["bonus_cells"]}

    for s in sheets_cfg:
        key = s["key"]
        pdata = parsed[key]
        ptype = pdata["type"]
        if ptype == "bonus_2627":
            old_cells = prev_bonus_map.get(key)
            if old_cells is None:
                continue  # newly added sheet baseline
            cur_cells = pdata["cell_state"]
            for cell_key, val in cur_cells.items():
                old_val = old_cells.get(cell_key, 0)
                if val != old_val and (val != 0 or cell_key in old_cells):
                    tab, sid, lesson = cell_key.split("|", 2)
                    new_items[key].append(
                        {
                            "class": norm_class(tab),
                            "student_id": sid,
                            "lesson": lesson,
                            "old_val": old_val,
                            "new_val": val,
                            "delta": val - old_val,
                        }
                    )
        else:
            if key not in prev_sigs:
                continue  # newly added sheet baseline on its first appearance
            old_set = set(prev_sigs.get(key, []))
            for rec in pdata["records"]:
                if ptype == "typing_cn" and rec.get("is_test"):
                    continue
                if rec["sig"] not in old_set:
                    new_items[key].append(rec)

    return is_first_run, new_items


def build_state(sheets_cfg, parsed, run_time_str):
    counts = {}
    signatures = {}
    bonus_cells_by_key = {}
    for s in sheets_cfg:
        key = s["key"]
        pdata = parsed[key]
        ptype = pdata["type"]
        if ptype == "bonus_2627":
            counts[f"{key}_total_points"] = sum(
                st["total"]
                for c in pdata["classes"].values()
                for st in c["students"]
            )
            bonus_cells_by_key[key] = pdata["cell_state"]
        elif ptype == "typing_cn":
            counts[key] = len([r for r in pdata["records"] if not r["is_test"]])
            counts[f"{key}_all"] = len(pdata["records"])
            signatures[key] = [r["sig"] for r in pdata["records"]]
        else:
            counts[key] = len(pdata["records"])
            signatures[key] = [r["sig"] for r in pdata["records"]]

    return {
        "last_run": run_time_str,
        "active_keys": [s["key"] for s in sheets_cfg],
        "counts": counts,
        "signatures": signatures,
        "bonus_cells_by_key": bonus_cells_by_key,
    }


def summarize_generic_record(rec, numeric_cols):
    parts = []
    for col in numeric_cols[:3]:
        v = rec["fields"].get(col, "")
        if v != "":
            parts.append(f"{col}: {v}")
    if not parts:
        for k, v in list(rec["fields"].items())[:4]:
            if v != "" and k not in ("提交時間", "時間", "班級", "班別", "學號"):
                parts.append(f"{k}: {v}")
    return "｜".join(parts) or "已提交"


def build_consolidated_students(sheets_cfg, parsed):
    """Dynamically aggregates student profiles across ALL enabled sheets by (class, student_id)."""
    profiles = {}

    def get_p(cls, sid):
        k = (cls, sid)
        if k not in profiles:
            profiles[k] = {
                "class": cls,
                "student_id": sid,
                "per_sheet": {},
                "last_activity": "",
            }
        return profiles[k]

    for s in sheets_cfg:
        key = s["key"]
        pdata = parsed[key]
        ptype = pdata["type"]

        if ptype == "typing_cn":
            agg = {}
            for r in pdata["records"]:
                if r["is_test"] or not r["student_id"]:
                    continue
                k = (r["class"], r["student_id"])
                a = agg.setdefault(k, {"cnt": 0, "max_spd": 0, "accs": [], "ts": ""})
                a["cnt"] += 1
                a["max_spd"] = max(a["max_spd"], r["speed"])
                a["accs"].append(r["accuracy"])
                a["ts"] = max(a["ts"], r["timestamp"])
            for (cls, sid), a in agg.items():
                p = get_p(cls, sid)
                avg_acc = round(sum(a["accs"]) / len(a["accs"]), 1)
                p["per_sheet"][key] = f"{a['cnt']}次｜最高{a['max_spd']}字/分｜均{avg_acc}%"
                p["last_activity"] = max(p["last_activity"], a["ts"])

        elif ptype == "timss":
            agg = {}
            for r in pdata["records"]:
                if not r["student_id"]:
                    continue
                k = (r["class"], r["student_id"])
                a = agg.setdefault(k, {"cnt": 0, "max_star": 0, "lvls": set(), "ts": ""})
                a["cnt"] += 1
                a["max_star"] = max(a["max_star"], r["stars"])
                a["lvls"].add(r["level"])
                a["ts"] = max(a["ts"], r["timestamp"])
            for (cls, sid), a in agg.items():
                p = get_p(cls, sid)
                p["per_sheet"][key] = f"{'/'.join(sorted(a['lvls']))}｜⭐{a['max_star']}"
                p["last_activity"] = max(p["last_activity"], a["ts"])

        elif ptype == "bonus_2627":
            for cls, cdata in pdata["classes"].items():
                for st in cdata["students"]:
                    if st["total"] > 0:
                        p = get_p(cls, st["student_id"])
                        p["per_sheet"][key] = f"+{st['total']}分"

        elif ptype == "game_scores":
            agg = {}
            for r in pdata["records"]:
                if not r["student_id"]:
                    continue
                k = (r["class"], r["student_id"])
                a = agg.setdefault(k, {"max_pts": 0, "max_acc": 0, "boss": False, "ts": ""})
                a["max_pts"] = max(a["max_pts"], r["total_pts"])
                a["max_acc"] = max(a["max_acc"], r["accuracy"])
                a["boss"] = a["boss"] or r["boss_defeated"]
                a["ts"] = max(a["ts"], r["timestamp"])
            for (cls, sid), a in agg.items():
                p = get_p(cls, sid)
                p["per_sheet"][key] = f"{a['max_pts']}分｜{a['max_acc']}%｜{'✅' if a['boss'] else '❌'}"
                p["last_activity"] = max(p["last_activity"], a["ts"])

        elif ptype == "p3_wind":
            agg = {}
            for r in pdata["records"]:
                if not r["student_id"]:
                    continue
                k = (r["class"], r["student_id"])
                a = agg.setdefault(k, {"cnt": 0, "max_score": 0, "ts": ""})
                a["cnt"] += 1
                a["max_score"] = max(a["max_score"], r["score"])
                a["ts"] = max(a["ts"], r["timestamp"])
            for (cls, sid), a in agg.items():
                p = get_p(cls, sid)
                p["per_sheet"][key] = f"{a['max_score']}分"
                p["last_activity"] = max(p["last_activity"], a["ts"])

        else:  # generic
            primary_num = pdata["numeric_cols"][0] if pdata["numeric_cols"] else None
            agg = {}
            for r in pdata["records"]:
                if not r["student_id"]:
                    continue
                k = (r["class"], r["student_id"])
                a = agg.setdefault(k, {"cnt": 0, "vals": [], "ts": ""})
                a["cnt"] += 1
                if primary_num:
                    fv = try_float(r["fields"].get(primary_num, ""))
                    if fv is not None:
                        a["vals"].append(fv)
                a["ts"] = max(a["ts"], r["timestamp"])
            for (cls, sid), a in agg.items():
                p = get_p(cls, sid)
                if a["vals"]:
                    mx = max(a["vals"])
                    mx_s = int(mx) if mx.is_integer() else round(mx, 1)
                    p["per_sheet"][key] = f"{a['cnt']}次｜{primary_num}:{mx_s}"
                else:
                    p["per_sheet"][key] = f"{a['cnt']}次提交"
                p["last_activity"] = max(p["last_activity"], a["ts"])

    result = []
    for p in profiles.values():
        p["active_sheets"] = len(p["per_sheet"])
        result.append(p)

    def sort_key(p):
        try:
            sid_num = int(p["student_id"])
        except Exception:
            sid_num = 99999
        return (p["class"], sid_num, p["student_id"])

    result.sort(key=sort_key)
    return result


def write_consolidated_csv(sheets_cfg, profiles):
    headers = ["班級", "學號", "參與項目數"] + [s["name"] for s in sheets_cfg] + ["最近活動時間"]
    with open(CSV_PATH, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(headers)
        for p in profiles:
            row = [p["class"], p["student_id"], p["active_sheets"]]
            for s in sheets_cfg:
                row.append(p["per_sheet"].get(s["key"], ""))
            row.append(p["last_activity"])
            w.writerow(row)


def build_latest_feed(sheets_cfg, parsed, new_items):
    feed = []
    for s in sheets_cfg:
        key = s["key"]
        color = s.get("color", "#4f46e5")
        pdata = parsed[key]
        ptype = pdata["type"]
        new_sigs = {it.get("sig") for it in new_items.get(key, []) if isinstance(it, dict) and "sig" in it}

        if ptype == "typing_cn":
            for r in pdata["records"]:
                if r["is_test"]:
                    continue
                feed.append(
                    {
                        "sheet": s["name"],
                        "color": color,
                        "timestamp": r["timestamp"],
                        "class": r["class"],
                        "student_id": r["student_id"],
                        "summary": f"{r['mode']}｜字速 {r['speed']} 字/分｜準確率 {r['accuracy']}%｜正確 {r['correct_chars']}/{r['total_chars']} 字",
                        "is_new": r["sig"] in new_sigs,
                    }
                )
        elif ptype == "timss":
            for r in pdata["records"]:
                feed.append(
                    {
                        "sheet": s["name"],
                        "color": color,
                        "timestamp": r["timestamp"],
                        "class": r["class"],
                        "student_id": r["student_id"],
                        "summary": f"級別 {r['level']}｜星星 {r['stars']}｜題目紀錄 {r['question_count']} 題｜用時 {r['elapsed_sec']} 秒",
                        "is_new": r["sig"] in new_sigs,
                    }
                )
        elif ptype == "game_scores":
            for r in pdata["records"]:
                feed.append(
                    {
                        "sheet": s["name"],
                        "color": color,
                        "timestamp": r["timestamp"],
                        "class": r["class"],
                        "student_id": r["student_id"],
                        "summary": f"總積分 {r['total_pts']}（光{r['optics']}/氣{r['air']}/風{r['wind']}）｜準確率 {r['accuracy']}%｜大魔王：{r['boss_text']}",
                        "is_new": r["sig"] in new_sigs,
                    }
                )
        elif ptype == "p3_wind":
            for r in pdata["records"]:
                feed.append(
                    {
                        "sheet": s["name"],
                        "color": color,
                        "timestamp": r["timestamp"],
                        "class": r["class"],
                        "student_id": r["student_id"],
                        "summary": f"總分 {r['score']} 分｜答對 {r['correct_text']}",
                        "is_new": r["sig"] in new_sigs,
                    }
                )
        elif ptype == "generic":
            for r in pdata["records"]:
                feed.append(
                    {
                        "sheet": s["name"],
                        "color": color,
                        "timestamp": r["timestamp"],
                        "class": r["class"],
                        "student_id": r["student_id"] or "-",
                        "summary": summarize_generic_record(r, pdata["numeric_cols"]),
                        "is_new": r["sig"] in new_sigs,
                    }
                )
        elif ptype == "bonus_2627":
            for it in new_items.get(key, []):
                feed.append(
                    {
                        "sheet": s["name"],
                        "color": color,
                        "timestamp": datetime.now(TZ_MACAU).strftime("%Y-%m-%d %H:%M:%S"),
                        "class": it["class"],
                        "student_id": it["student_id"],
                        "summary": f"課堂加分異動（{it['lesson']}）：{it['old_val']} → {it['new_val']}（{it['delta']:+g}）",
                        "is_new": True,
                    }
                )

    feed.sort(key=lambda x: x["timestamp"], reverse=True)
    return feed


def write_markdown_report(run_time_str, is_first_run, sheets_cfg, parsed, new_items, feed):
    total_new = sum(len(v) for v in new_items.values())
    lines = [
        "# 學生網上資料統整與分析報告",
        "",
        f"- **更新時間**：`{run_time_str}`（Asia/Macau）",
        f"- **追蹤試算表數量**：{len(sheets_cfg)} 份（可隨時透過 `sheets_config.json` 或 `manage_sheets.py` 增減）",
        f"- **本次偵測結果**：{'首次建立基準狀態' if is_first_run else (f'偵測到 **{total_new}** 筆新提交／異動！' if total_new > 0 else '暫無新提交資料')}",
        f"- **互動式 HTML 儀表板**：`{DASHBOARD_PATH}`",
        f"- **統整 CSV 報表**：`{CSV_PATH}`",
        "",
    ]

    if not is_first_run and total_new > 0:
        lines.append("## 新提交與異動通知摘要")
        lines.append("")
        for s in sheets_cfg:
            key = s["key"]
            items = new_items.get(key, [])
            if not items:
                continue
            ptype = parsed[key]["type"]
            lines.append(f"### {s['name']}（新增 {len(items)} 筆）")
            for it in items[:20]:
                if ptype == "typing_cn":
                    lines.append(
                        f"- `{it['timestamp']}` | **{it['class']} 學號 {it['student_id']}** | {it['mode']} | 字速 {it['speed']} 字/分 | 準確率 {it['accuracy']}%"
                    )
                elif ptype == "timss":
                    lines.append(
                        f"- `{it['timestamp']}` | **{it['class']} 學號 {it['student_id']}** | {it['level']} | 星星 {it['stars']} | 用時 {it['elapsed_sec']} 秒"
                    )
                elif ptype == "bonus_2627":
                    lines.append(
                        f"- **{it['class']} 學號 {it['student_id']}** | {it['lesson']}：{it['old_val']} → **{it['new_val']}**（{it['delta']:+g}）"
                    )
                elif ptype == "game_scores":
                    lines.append(
                        f"- `{it['timestamp']}` | **{it['class']} 學號 {it['student_id']}** | 總積分 {it['total_pts']} | 準確率 {it['accuracy']}% | 擊敗大魔王：{it['boss_text']}"
                    )
                elif ptype == "p3_wind":
                    lines.append(
                        f"- `{it['timestamp']}` | **{it['class']} 學號 {it['student_id']}** | 總分 {it['score']} | 答對 {it['correct_text']}"
                    )
                else:
                    lines.append(
                        f"- `{it['timestamp']}` | **{it['class']} 學號 {it['student_id']}** | {summarize_generic_record(it, parsed[key]['numeric_cols'])}"
                    )
            if len(items) > 20:
                lines.append(f"- （其餘 {len(items) - 20} 筆請於 HTML 儀表板查看）")
            lines.append("")

    lines.extend(
        [
            "## 各份試算表現況總覽",
            "",
            "| 試算表名稱 | 有效紀錄數 | 參與學生數 | 關鍵指標摘要 | 最新時間 |",
            "| :--- | ---: | ---: | :--- | :--- |",
        ]
    )

    for s in sheets_cfg:
        key = s["key"]
        pdata = parsed[key]
        ptype = pdata["type"]
        if ptype == "typing_cn":
            recs = [r for r in pdata["records"] if not r["is_test"]]
            stu = len({(r["class"], r["student_id"]) for r in recs})
            avg_spd = round(sum(r["speed"] for r in recs) / len(recs), 1) if recs else 0
            avg_acc = round(sum(r["accuracy"] for r in recs) / len(recs), 1) if recs else 0
            latest = recs[0]["timestamp"] if recs else "-"
            lines.append(f"| `{s['name']}` | {len(recs)} | {stu} | 平均字速 {avg_spd} 字/分、平均準確率 {avg_acc}% | {latest} |")
        elif ptype == "timss":
            recs = pdata["records"]
            stu = len({(r["class"], r["student_id"]) for r in recs})
            avg_st = round(sum(r["stars"] for r in recs) / len(recs), 1) if recs else 0
            latest = recs[0]["timestamp"] if recs else "-"
            lines.append(f"| `{s['name']}` | {len(recs)} | {stu} | 平均星星 {avg_st} 顆 | {latest} |")
        elif ptype == "bonus_2627":
            b_cls = len(pdata["classes"])
            b_les = sorted({l for c in pdata["classes"].values() for l in c["lessons"]})
            pts = sum(st["total"] for c in pdata["classes"].values() for st in c["students"])
            awd = sum(1 for c in pdata["classes"].values() for st in c["students"] if st["total"] > 0)
            latest = b_les[-1] if b_les else "-"
            lines.append(f"| `{s['name']}` | {b_cls} 班 / {len(b_les)} 節 | {awd} 人獲獎 | 累計總加分 {pts} 分 | {latest} |")
        elif ptype == "game_scores":
            recs = pdata["records"]
            stu = len({(r["class"], r["student_id"]) for r in recs})
            avg_pts = round(sum(r["total_pts"] for r in recs) / len(recs), 1) if recs else 0
            boss = round(sum(1 for r in recs if r["boss_defeated"]) * 100 / len(recs), 1) if recs else 0
            latest = recs[0]["timestamp"] if recs else "-"
            lines.append(f"| `{s['name']}` | {len(recs)} | {stu} | 平均總積分 {avg_pts}、擊敗大魔王率 {boss}% | {latest} |")
        elif ptype == "p3_wind":
            recs = pdata["records"]
            stu = len({(r["class"], r["student_id"]) for r in recs})
            avg_sc = round(sum(r["score"] for r in recs) / len(recs), 1) if recs else 0
            latest = recs[0]["timestamp"] if recs else "-"
            lines.append(f"| `{s['name']}` | {len(recs)} | {stu} | 平均總分 {avg_sc} 分 | {latest} |")
        else:
            recs = pdata["records"]
            stu = len({(r["class"], r["student_id"]) for r in recs if r["student_id"]})
            num_info = "通用模式自動統計"
            if pdata["numeric_cols"] and recs:
                col0 = pdata["numeric_cols"][0]
                vals = [try_float(r["fields"].get(col0, "")) for r in recs]
                vals = [v for v in vals if v is not None]
                if vals:
                    num_info = f"{col0} 平均 {round(sum(vals)/len(vals), 1)}"
            latest = recs[0]["timestamp"] if recs and recs[0]["timestamp"] else "-"
            lines.append(f"| `{s['name']}` | {len(recs)} | {stu} | {num_info} | {latest} |")

    lines.extend(["", "## 最新 10 筆全平台提交基本資料", ""])
    for item in feed[:10]:
        badge = "🆕 " if item["is_new"] else ""
        lines.append(
            f"- {badge}`{item['timestamp']}` | **{item['sheet']}** | {item['class']} 學號 {item['student_id']} | {item['summary']}"
        )

    with open(REPORT_PATH, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


# ---------- HTML Dashboard Template (supports Local + AES-256 Encrypted Online Mode) ----------

DASHBOARD_BODY_JS = r"""
let APP = null;

const tooltip = document.getElementById('tooltip');
function showTip(evt, htmlText) {
  tooltip.innerHTML = htmlText;
  tooltip.style.display = 'block';
  const x = Math.min(evt.clientX + 14, window.innerWidth - 290);
  const y = Math.min(evt.clientY + 14, window.innerHeight - 90);
  tooltip.style.left = x + 'px';
  tooltip.style.top = y + 'px';
}
function hideTip() { tooltip.style.display = 'none'; }

function esc(s) {
  return String(s ?? '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');
}

function avg(arr) {
  if (!arr.length) return 0;
  return +(arr.reduce((a,b)=>a+b,0) / arr.length).toFixed(1);
}

function renderBarChart(items, opts = {}) {
  if (!items.length) return '<div class="empty-state">暫無資料可繪製圖表</div>';
  const color = opts.color || '#4f46e5';
  const unit = opts.unit || '';
  const maxVal = opts.maxVal || Math.max(...items.map(d => d.value), 1);
  const height = opts.height || 235;
  const barW = Math.min(48, Math.max(24, Math.floor(460 / items.length) - 14));
  const gap = Math.max(14, Math.min(28, Math.floor(180 / items.length)));
  const padL = 44, padR = 18, padT = 26, padB = 52;
  const chartW = Math.max(420, padL + padR + items.length * (barW + gap));
  const plotH = height - padT - padB;

  let grid = '';
  for (let i = 0; i <= 4; i++) {
    const y = padT + (plotH * i / 4);
    const val = Math.round(maxVal * (4 - i) / 4);
    grid += `<line x1="${padL}" y1="${y}" x2="${chartW - padR}" y2="${y}" stroke="#e2e8f0" stroke-dasharray="3,3"/>`;
    grid += `<text x="${padL - 8}" y="${y + 4}" text-anchor="end" font-size="11" fill="#64748b">${val}</text>`;
  }

  let bars = '';
  items.forEach((d, idx) => {
    const x = padL + idx * (barW + gap) + gap / 2;
    const h = Math.max(2, (d.value / maxVal) * plotH);
    const y = padT + plotH - h;
    const fill = d.color || color;
    const tip = esc(`${d.label}：${d.value}${unit}${d.sub ? '（' + d.sub + '）' : ''}`);
    bars += `
      <rect class="bar-rect" x="${x}" y="${y}" width="${barW}" height="${h}" rx="6" fill="${fill}"
        onmousemove="showTip(event, '${tip}')" onmouseleave="hideTip()"/>
      <text x="${x + barW/2}" y="${y - 6}" text-anchor="middle" font-size="11" font-weight="700" fill="#1e293b">${d.value}${unit}</text>
      <text x="${x + barW/2}" y="${padT + plotH + 18}" text-anchor="middle" font-size="11" fill="#475569">${esc(d.label.length > 9 ? d.label.slice(0,9)+'…' : d.label)}</text>
      ${d.subLabel ? `<text x="${x + barW/2}" y="${padT + plotH + 34}" text-anchor="middle" font-size="10" fill="#94a3b8">${esc(d.subLabel)}</text>` : ''}
    `;
  });

  return `<div class="chart-box"><svg width="100%" viewBox="0 0 ${chartW} ${height}" style="min-width:${Math.min(chartW, 560)}px">${grid}${bars}</svg></div>`;
}

function renderHorizBarChart(items, opts = {}) {
  if (!items.length) return '<div class="empty-state">暫無資料可繪製圖表</div>';
  const color = opts.color || '#0891b2';
  const unit = opts.unit || '';
  const maxVal = opts.maxVal || Math.max(...items.map(d => d.value), 1);
  const rowH = 30;
  const padL = 118, padR = 64, padT = 10, padB = 12;
  const chartW = 540;
  const plotW = chartW - padL - padR;
  const height = padT + padB + items.length * rowH;

  let rows = '';
  items.forEach((d, idx) => {
    const y = padT + idx * rowH;
    const w = Math.max(4, (d.value / maxVal) * plotW);
    const fill = d.color || color;
    const tip = esc(`${d.label}：${d.value}${unit}${d.sub ? '（' + d.sub + '）' : ''}`);
    rows += `
      <text x="${padL - 10}" y="${y + 17}" text-anchor="end" font-size="12" font-weight="600" fill="#334155">${esc(d.label.length > 13 ? d.label.slice(0,13)+'…' : d.label)}</text>
      <rect x="${padL}" y="${y + 5}" width="${plotW}" height="16" rx="5" fill="#f1f5f9"/>
      <rect class="bar-rect" x="${padL}" y="${y + 5}" width="${w}" height="16" rx="5" fill="${fill}"
        onmousemove="showTip(event, '${tip}')" onmouseleave="hideTip()"/>
      <text x="${padL + w + 8}" y="${y + 17}" font-size="12" font-weight="700" fill="#1e293b">${d.value}${unit}</text>
    `;
  });
  return `<div class="chart-box"><svg width="100%" viewBox="0 0 ${chartW} ${height}">${rows}</svg></div>`;
}

function renderDonutChart(items, opts = {}) {
  const total = items.reduce((a,b) => a + b.value, 0);
  if (!total) return '<div class="empty-state">暫無資料可繪製圖表</div>';
  const palette = ['#4f46e5','#059669','#d97706','#e11d48','#0891b2','#7c3aed','#64748b'];
  const cx = 95, cy = 95, r = 64, strokeW = 24;
  const circ = 2 * Math.PI * r;
  let offset = 0, segs = '', legend = '';

  items.forEach((d, i) => {
    const frac = d.value / total;
    const len = frac * circ;
    const c = d.color || palette[i % palette.length];
    const pct = (frac * 100).toFixed(1);
    const tip = esc(`${d.label}：${d.value}（${pct}%）`);
    segs += `<circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="${c}" stroke-width="${strokeW}"
      stroke-dasharray="${len} ${circ - len}" stroke-dashoffset="${-offset}"
      transform="rotate(-90 ${cx} ${cy})" style="cursor:pointer"
      onmousemove="showTip(event, '${tip}')" onmouseleave="hideTip()"/>`;
    offset += len;
    legend += `<div style="display:flex;align-items:center;gap:8px;font-size:13px;margin-bottom:8px;">
      <span style="width:11px;height:11px;border-radius:3px;background:${c};display:inline-block;flex-shrink:0;"></span>
      <span style="flex:1;color:#334155;font-weight:600;">${esc(d.label)}</span>
      <span style="color:#0f172a;font-weight:700;">${d.value}</span>
      <span style="color:#64748b;font-size:12px;">(${pct}%)</span>
    </div>`;
  });

  return `<div style="display:flex;flex-wrap:wrap;align-items:center;gap:22px;padding:6px 4px;">
    <svg width="190" height="190" viewBox="0 0 190 190">
      ${segs}
      <text x="${cx}" y="${cy - 4}" text-anchor="middle" font-size="22" font-weight="800" fill="#0f172a">${total}</text>
      <text x="${cx}" y="${cy + 16}" text-anchor="middle" font-size="11" fill="#64748b">${esc(opts.centerLabel || '總計')}</text>
    </svg>
    <div style="flex:1;min-width:170px;">${legend}</div>
  </div>`;
}

function sheetDomId(key) {
  return 'panel-' + encodeURIComponent(key).replace(/%/g, '_');
}

function switchTab(domId) {
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.toggle('active', b.dataset.tab === domId));
  document.querySelectorAll('.panel').forEach(p => p.classList.toggle('active', p.id === domId));
}

function bootDashboard(appData) {
  APP = appData;
  document.getElementById('appShell').style.display = 'block';
  document.getElementById('runTime').textContent = APP.run_time;
  document.getElementById('sheetCountHeader').textContent = APP.sheets_meta.length;

  const totalNew = Object.values(APP.new_items).reduce((s, a) => s + a.length, 0);
  const newPill = document.getElementById('newPill');
  newPill.classList.remove('alert');
  if (APP.is_first_run) {
    newPill.textContent = '初次建立基準完成';
  } else if (totalNew > 0) {
    newPill.textContent = `本次新增 ${totalNew} 筆資料`;
    newPill.classList.add('alert');
  } else {
    newPill.textContent = '本次檢查無新提交';
  }

  const tabBar = document.getElementById('tabBar');
  const panelsRoot = document.getElementById('panelsRoot');
  tabBar.innerHTML = '';
  panelsRoot.innerHTML = '';

  const tabConfigs = [
    { domId: 'panel-overview', key: '__overview__', label: '總覽與跨表統整', color: '#1e1b4b', count: APP.profiles.length, newCnt: totalNew },
    ...APP.sheets_meta.map(m => {
      const pdata = APP.data[m.key];
      let cnt = 0;
      if (pdata.type === 'typing_cn') cnt = pdata.records.filter(r => !r.is_test).length;
      else if (pdata.type === 'bonus_2627') cnt = Object.keys(pdata.classes).length + '班';
      else cnt = (pdata.records || []).length;
      return {
        domId: sheetDomId(m.key),
        key: m.key,
        meta: m,
        label: m.name,
        color: m.color || '#4f46e5',
        count: cnt,
        newCnt: (APP.new_items[m.key] || []).length,
      };
    })
  ];

  tabConfigs.forEach((t, idx) => {
    const btn = document.createElement('button');
    btn.className = 'tab-btn' + (idx === 0 ? ' active' : '');
    btn.dataset.tab = t.domId;
    btn.innerHTML = `<span class="tab-dot" style="background:${t.color}"></span>${esc(t.label)}
      <span class="tab-badge ${t.newCnt > 0 ? 'new' : ''}">${t.newCnt > 0 ? '+' + t.newCnt : t.count}</span>`;
    btn.onclick = () => switchTab(t.domId);
    tabBar.appendChild(btn);

    const sec = document.createElement('section');
    sec.id = t.domId;
    sec.className = 'panel' + (idx === 0 ? ' active' : '');
    panelsRoot.appendChild(sec);
  });

  renderOverview(totalNew);
  APP.sheets_meta.forEach(m => {
    const pdata = APP.data[m.key];
    const el = document.getElementById(sheetDomId(m.key));
    if (pdata.type === 'typing_cn') renderTypingPanel(el, m, pdata);
    else if (pdata.type === 'timss') renderTimssPanel(el, m, pdata);
    else if (pdata.type === 'bonus_2627') renderBonusPanel(el, m, pdata);
    else if (pdata.type === 'game_scores') renderGamePanel(el, m, pdata);
    else if (pdata.type === 'p3_wind') renderWindPanel(el, m, pdata);
    else renderGenericPanel(el, m, pdata);
  });
}

function renderOverview(totalNew) {
  let totalRecords = 0;
  let bonusPts = 0;
  const sheetCounts = [];
  APP.sheets_meta.forEach(m => {
    const pdata = APP.data[m.key];
    if (pdata.type === 'typing_cn') {
      const c = pdata.records.filter(r => !r.is_test).length;
      totalRecords += c;
      sheetCounts.push({ label: m.name, value: c, color: m.color });
    } else if (pdata.type === 'bonus_2627') {
      const pts = Object.values(pdata.classes).reduce((s,c) => s + c.students.reduce((a,b)=>a+b.total,0), 0);
      bonusPts += pts;
      sheetCounts.push({ label: m.name + '(分)', value: pts, color: m.color });
    } else {
      const c = (pdata.records || []).length;
      totalRecords += c;
      sheetCounts.push({ label: m.name, value: c, color: m.color });
    }
  });

  const classMap = {};
  APP.profiles.forEach(p => { classMap[p.class] = (classMap[p.class] || 0) + 1; });
  const classItems = Object.entries(classMap).sort((a,b)=>a[0].localeCompare(b[0])).map(([k,v]) => ({ label: k, value: v, color: '#3b82f6' }));
  const classesList = ['全部', ...Object.keys(classMap).sort()];

  const feedHtml = APP.feed.length ? APP.feed.slice(0, 25).map(f => `
    <div class="feed-item ${f.is_new ? 'is-new' : ''}">
      <div class="feed-bar" style="background:${f.color}"></div>
      <div style="flex:1">
        <div class="feed-meta">
          ${f.is_new ? '<span class="badge badge-red">NEW</span>' : ''}
          <strong style="color:${f.color}">${esc(f.sheet)}</strong>
          <span class="badge badge-gray">${esc(f.class)} 學號 ${esc(f.student_id)}</span>
          <span>${esc(f.timestamp)}</span>
        </div>
        <div class="feed-text">${esc(f.summary)}</div>
      </div>
    </div>
  `).join('') : '<div class="empty-state">暫無提交紀錄</div>';

  document.getElementById('panel-overview').innerHTML = `
    <div class="kpi-grid">
      <div class="kpi-card">
        <div class="kpi-label">追蹤 Google Sheets</div>
        <div class="kpi-value">${APP.sheets_meta.length} 份</div>
        <div class="kpi-sub">可隨時動態增減追蹤清單</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">有效表單提交總筆數</div>
        <div class="kpi-value">${totalRecords}</div>
        <div class="kpi-sub">${bonusPts ? `另含課堂加分累計 ${bonusPts} 分` : '跨所有啟用試算表彙整'}</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">跨平台獨立學生人數</div>
        <div class="kpi-value">${APP.profiles.length}</div>
        <div class="kpi-sub">涵蓋 ${Object.keys(classMap).length} 個班級</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">本次新增偵測</div>
        <div class="kpi-value" style="color:${totalNew > 0 ? '#e11d48' : '#059669'}">${totalNew} 筆</div>
        <div class="kpi-sub">${APP.is_first_run ? '首次執行建立基準快照' : '與上次檢查比對結果'}</div>
      </div>
    </div>
    <div class="grid-2">
      <div class="card"><div class="card-header"><h3 class="card-title">各試算表收集量總覽</h3><span class="card-sub">不含系統測試紀錄</span></div>${renderBarChart(sheetCounts)}</div>
      <div class="card"><div class="card-header"><h3 class="card-title">各班級參與學生人數分布</h3><span class="card-sub">跨試算表去重統計</span></div>${renderBarChart(classItems, { unit: '人', color: '#0ea5e9' })}</div>
    </div>
    <div class="card">
      <div class="card-header"><h3 class="card-title">最新提交基本資料快訊（最近 25 筆）</h3><span class="card-sub">依提交時間由新到舊排序</span></div>
      <div class="feed-list">${feedHtml}</div>
    </div>
    <div class="card">
      <div class="card-header">
        <h3 class="card-title">跨試算表學生表現統整總表</h3>
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
          <select id="ovClassFilter" onchange="renderOverviewTable()">${classesList.map(c=>`<option value="${esc(c)}">${esc(c)}</option>`).join('')}</select>
          <input id="ovSearch" type="text" placeholder="搜尋班級或學號..." oninput="renderOverviewTable()"/>
          <button class="btn btn-soft" onclick="exportConsolidatedCSV()">匯出 CSV</button>
        </div>
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>班級</th><th>學號</th><th>參與項目</th>
              ${APP.sheets_meta.map(m => `<th>${esc(m.name)}</th>`).join('')}
              <th>最近活動</th>
            </tr>
          </thead>
          <tbody id="ovTableBody"></tbody>
        </table>
      </div>
    </div>
  `;
  renderOverviewTable();
}

function renderOverviewTable() {
  const cls = document.getElementById('ovClassFilter').value;
  const q = document.getElementById('ovSearch').value.trim().toUpperCase();
  const rows = APP.profiles.filter(p => {
    if (cls !== '全部' && p.class !== cls) return false;
    if (q && !(p.class + ' ' + p.student_id).toUpperCase().includes(q)) return false;
    return true;
  });
  const tbody = document.getElementById('ovTableBody');
  const colSpan = APP.sheets_meta.length + 4;
  if (!rows.length) {
    tbody.innerHTML = `<tr><td colspan="${colSpan}" class="empty-state">找不到符合條件的學生資料</td></tr>`;
    return;
  }
  tbody.innerHTML = rows.map(p => `
    <tr>
      <td><strong>${esc(p.class)}</strong></td>
      <td>${esc(p.student_id)}</td>
      <td><span class="badge badge-blue">${p.active_sheets} / ${APP.sheets_meta.length}</span></td>
      ${APP.sheets_meta.map(m => `<td>${esc(p.per_sheet[m.key] || '-')}</td>`).join('')}
      <td style="color:#64748b;font-size:12px;">${esc(p.last_activity || '-')}</td>
    </tr>
  `).join('');
}

function renderTypingPanel(el, meta, pdata) {
  const all = pdata.records;
  const classes = ['全部', ...Array.from(new Set(all.filter(r => !r.is_test).map(r => r.class))).sort()];
  const modes = ['全部', ...Array.from(new Set(all.filter(r => !r.is_test).map(r => r.mode))).sort()];
  const sheetUrl = `https://docs.google.com/spreadsheets/d/${meta.file_id}/edit`;
  const uid = sheetDomId(meta.key);

  el.innerHTML = `
    <div class="controls">
      <label>班級：<select id="${uid}-cls">${classes.map(c=>`<option value="${esc(c)}">${esc(c)}</option>`).join('')}</select></label>
      <label>練習模式：<select id="${uid}-mode">${modes.map(m=>`<option value="${esc(m)}">${esc(m)}</option>`).join('')}</select></label>
      <label><input type="checkbox" id="${uid}-test"/> 顯示系統測試紀錄</label>
      <input type="text" id="${uid}-q" placeholder="搜尋學號/分頁..."/>
      <a class="link-sheet" style="margin-left:auto" href="${sheetUrl}" target="_blank">開啟原始 Google Sheet ↗</a>
    </div>
    <div id="${uid}-body"></div>
  `;

  function update() {
    const cls = document.getElementById(uid+'-cls').value;
    const mode = document.getElementById(uid+'-mode').value;
    const incTest = document.getElementById(uid+'-test').checked;
    const q = document.getElementById(uid+'-q').value.trim().toUpperCase();
    const rows = all.filter(r => {
      if (!incTest && r.is_test) return false;
      if (cls !== '全部' && r.class !== cls) return false;
      if (mode !== '全部' && r.mode !== mode) return false;
      if (q && !(r.class + ' ' + r.student_id + ' ' + r.tab + ' ' + r.mode).toUpperCase().includes(q)) return false;
      return true;
    });
    const uniq = new Set(rows.map(r => r.class + '#' + r.student_id)).size;
    const byCls = {};
    rows.forEach(r => {
      if (!byCls[r.class]) byCls[r.class] = { spds: [], accs: [] };
      byCls[r.class].spds.push(r.speed);
      byCls[r.class].accs.push(r.accuracy);
    });
    const clsItems = Object.entries(byCls).sort((a,b)=>a[0].localeCompare(b[0])).map(([k,v]) => ({
      label: k, value: avg(v.spds), sub: `共${v.spds.length}次｜均準確率${avg(v.accs)}%`, subLabel: `${v.spds.length}次`, color: meta.color
    }));
    const modeCnt = {};
    rows.forEach(r => modeCnt[r.mode] = (modeCnt[r.mode] || 0) + 1);
    const modeItems = Object.entries(modeCnt).map(([k,v]) => ({ label: k, value: v }));
    const bins = [
      { label: '0-5字/分', min: 0, max: 5, value: 0, color: '#94a3b8' },
      { label: '6-10字/分', min: 5.01, max: 10, value: 0, color: '#38bdf8' },
      { label: '11-20字/分', min: 10.01, max: 20, value: 0, color: '#6366f1' },
      { label: '21-30字/分', min: 20.01, max: 30, value: 0, color: '#8b5cf6' },
      { label: '31+字/分', min: 30.01, max: 9999, value: 0, color: '#059669' },
    ];
    rows.forEach(r => { const b = bins.find(x => r.speed >= x.min && r.speed <= x.max); if (b) b.value++; });
    const bestMap = {};
    rows.forEach(r => { const k = `${r.class} #${r.student_id}`; if (!bestMap[k] || r.speed > bestMap[k].speed) bestMap[k] = r; });
    const top10 = Object.entries(bestMap).sort((a,b)=>b[1].speed-a[1].speed).slice(0,10).map(([k,r]) => ({ label: k, value: r.speed, sub: `準確率 ${r.accuracy}%｜${r.mode}`, color: meta.color }));

    document.getElementById(uid+'-body').innerHTML = `
      <div class="kpi-grid">
        <div class="kpi-card"><div class="kpi-label">符合紀錄筆數</div><div class="kpi-value">${rows.length}</div><div class="kpi-sub">獨立學生 ${uniq} 人</div></div>
        <div class="kpi-card"><div class="kpi-label">平均字速</div><div class="kpi-value">${avg(rows.map(r=>r.speed))} <span style="font-size:14px">字/分</span></div><div class="kpi-sub">最高 ${rows.length ? Math.max(...rows.map(r=>r.speed)) : 0} 字/分</div></div>
        <div class="kpi-card"><div class="kpi-label">平均準確率</div><div class="kpi-value">${avg(rows.map(r=>r.accuracy))}%</div><div class="kpi-sub">滿分 100%：${rows.filter(r=>r.accuracy>=100).length} 次</div></div>
        <div class="kpi-card"><div class="kpi-label">涵蓋分頁數</div><div class="kpi-value">${new Set(rows.map(r=>r.tab)).size}</div><div class="kpi-sub">多班級分頁自動彙整</div></div>
      </div>
      <div class="grid-2">
        <div class="card"><div class="card-header"><h3 class="card-title">各班級平均字速對比</h3><span class="card-sub">單位：字/分</span></div>${renderBarChart(clsItems, { color: meta.color })}</div>
        <div class="card"><div class="card-header"><h3 class="card-title">練習模式分布</h3></div>${renderDonutChart(modeItems, { centerLabel: '總次數' })}</div>
      </div>
      <div class="grid-2">
        <div class="card"><div class="card-header"><h3 class="card-title">字速區間分布</h3></div>${renderBarChart(bins, { unit: '次' })}</div>
        <div class="card"><div class="card-header"><h3 class="card-title">學生最高字速排行榜（Top 10）</h3></div>${renderHorizBarChart(top10, { unit: ' 字/分', color: meta.color })}</div>
      </div>
      <div class="card">
        <div class="card-header"><h3 class="card-title">詳細紀錄明細（共 ${rows.length} 筆）</h3></div>
        <div class="table-wrap"><table>
          <thead><tr><th>提交時間</th><th>分頁</th><th>班級</th><th>學號</th><th>模式</th><th>限時</th><th>實際用時</th><th>正確/總字</th><th>準確率</th><th>字速</th></tr></thead>
          <tbody>${rows.map(r => `<tr>
            <td>${esc(r.timestamp)}</td><td><span class="badge badge-gray">${esc(r.tab)}</span></td>
            <td><strong>${esc(r.class)}</strong></td><td>${esc(r.student_id)}</td><td>${esc(r.mode)}</td>
            <td>${esc(r.time_limit)}</td><td>${esc(r.duration)}</td><td>${r.correct_chars}/${r.total_chars}</td>
            <td><span class="badge ${r.accuracy>=90?'badge-green':r.accuracy>=75?'badge-amber':'badge-red'}">${r.accuracy}%</span></td>
            <td><strong>${r.speed}</strong></td>
          </tr>`).join('') || '<tr><td colspan="10" class="empty-state">無資料</td></tr>'}</tbody>
        </table></div>
      </div>
    `;
  }
  ['cls','mode','test'].forEach(s => document.getElementById(uid+'-'+s).onchange = update);
  document.getElementById(uid+'-q').oninput = update;
  update();
}

function renderTimssPanel(el, meta, pdata) {
  const rows = pdata.records;
  const sheetUrl = `https://docs.google.com/spreadsheets/d/${meta.file_id}/edit`;
  const uniq = new Set(rows.map(r => r.class + '#' + r.student_id)).size;
  const avgSec = avg(rows.map(r => r.elapsed_sec));
  const lvlMap = {};
  rows.forEach(r => { (lvlMap[r.level] = lvlMap[r.level] || []).push(r.stars); });
  const lvlItems = Object.entries(lvlMap).map(([k,v]) => ({ label: k, value: avg(v), sub: `${v.length}筆`, subLabel: `${v.length}筆`, color: meta.color }));
  const domCnt = { '生物 (BIO)': 0, '物質科學 (PS)': 0, '地球科學 (ES)': 0, '其他': 0 };
  rows.forEach(r => r.questions.forEach(q => {
    const u = q.toUpperCase();
    if (u.includes('BIO')) domCnt['生物 (BIO)']++;
    else if (u.includes('PS')) domCnt['物質科學 (PS)']++;
    else if (u.includes('ES')) domCnt['地球科學 (ES)']++;
    else domCnt['其他']++;
  }));
  const domItems = Object.entries(domCnt).filter(([,v])=>v>0).map(([k,v],i)=>({ label: k, value: v, color: ['#059669','#0891b2','#d97706','#64748b'][i] }));
  const starItems = rows.map(r => ({ label: `${r.class} #${r.student_id} (${r.level})`, value: r.stars, sub: `用時 ${r.elapsed_sec} 秒｜題數 ${r.question_count}`, color: meta.color }));

  el.innerHTML = `
    <div class="controls">
      <span style="font-size:13px;font-weight:600">${esc(meta.label)} 獨立分析</span>
      <a class="link-sheet" style="margin-left:auto" href="${sheetUrl}" target="_blank">開啟原始 Google Sheet ↗</a>
    </div>
    <div class="kpi-grid">
      <div class="kpi-card"><div class="kpi-label">總提交次數</div><div class="kpi-value">${rows.length}</div><div class="kpi-sub">獨立學生 ${uniq} 人</div></div>
      <div class="kpi-card"><div class="kpi-label">平均獲得星星</div><div class="kpi-value">⭐ ${avg(rows.map(r=>r.stars))}</div><div class="kpi-sub">最高 ${rows.length ? Math.max(...rows.map(r=>r.stars)) : 0} 顆</div></div>
      <div class="kpi-card"><div class="kpi-label">平均答題時間</div><div class="kpi-value">${Math.round(avgSec)} 秒</div><div class="kpi-sub">約 ${(avgSec/60).toFixed(1)} 分鐘</div></div>
      <div class="kpi-card"><div class="kpi-label">累計題目紀錄</div><div class="kpi-value">${rows.reduce((s,r)=>s+r.question_count,0)}</div><div class="kpi-sub">BIO / PS / ES 領域分析</div></div>
    </div>
    <div class="grid-2">
      <div class="card"><div class="card-header"><h3 class="card-title">各學生星星數表現</h3></div>${renderHorizBarChart(starItems, { unit: ' 顆', color: meta.color })}</div>
      <div class="card"><div class="card-header"><h3 class="card-title">題目科學領域分布</h3></div>${renderDonutChart(domItems, { centerLabel: '總題次' })}</div>
    </div>
    <div class="card"><div class="card-header"><h3 class="card-title">各級別 (Level) 平均星星對比</h3></div>${renderBarChart(lvlItems, { unit: '星', color: meta.color })}</div>
    <div class="card"><div class="card-header"><h3 class="card-title">詳細提交明細</h3></div>
      <div class="table-wrap"><table>
        <thead><tr><th>時間</th><th>班級</th><th>學號</th><th>Level</th><th>星星</th><th>答題時間(秒)</th><th>題數</th><th>題目清單</th></tr></thead>
        <tbody>${rows.map(r => `<tr>
          <td>${esc(r.timestamp)}</td><td><strong>${esc(r.class)}</strong></td><td>${esc(r.student_id)}</td>
          <td><span class="badge badge-blue">${esc(r.level)}</span></td><td><strong>⭐ ${r.stars}</strong></td>
          <td>${r.elapsed_sec}</td><td>${r.question_count}</td>
          <td style="white-space:normal;min-width:260px;font-size:12px;color:#475569">${esc(r.questions.join(', '))}</td>
        </tr>`).join('') || '<tr><td colspan="8" class="empty-state">無資料</td></tr>'}</tbody>
      </table></div>
    </div>
  `;
}

function renderBonusPanel(el, meta, pdata) {
  const classesObj = pdata.classes;
  const clsNames = Object.keys(classesObj).sort();
  const sheetUrl = `https://docs.google.com/spreadsheets/d/${meta.file_id}/edit`;
  const uid = sheetDomId(meta.key);

  el.innerHTML = `
    <div class="controls">
      <label>檢視班級：<select id="${uid}-cls"><option value="全部">全部班級總覽</option>${clsNames.map(c=>`<option value="${esc(c)}">${esc(c)} 班</option>`).join('')}</select></label>
      <a class="link-sheet" style="margin-left:auto" href="${sheetUrl}" target="_blank">開啟原始 Google Sheet ↗</a>
    </div>
    <div id="${uid}-body"></div>
  `;

  function update() {
    const sel = document.getElementById(uid+'-cls').value;
    const targetNames = sel === '全部' ? clsNames : [sel];
    let totalStu = 0, awarded = 0, totalPts = 0, maxPt = 0;
    const classSummary = [], lessonItems = [], topStudents = [];
    targetNames.forEach(cn => {
      const c = classesObj[cn];
      if (!c) return;
      const cPts = c.students.reduce((s,st)=>s+st.total, 0);
      const cAward = c.students.filter(st=>st.total>0).length;
      totalStu += c.students.length; awarded += cAward; totalPts += cPts;
      c.students.forEach(st => {
        if (st.total > maxPt) maxPt = st.total;
        if (st.total > 0) topStudents.push({ label: `${cn} #${st.student_id}`, value: st.total, color: meta.color });
      });
      classSummary.push({ label: cn+'班', value: cPts, sub: `獲加分 ${cAward}/${c.students.length} 人`, subLabel: `${cAward}人獲獎`, color: meta.color });
      c.lessons.forEach(l => {
        const lSum = c.students.reduce((s,st)=>s+(st.scores[l]||0), 0);
        lessonItems.push({ label: `${cn} ${l.replace(/2026-/,'')}`, value: lSum, sub: `${cn} ${l}`, color: '#10b981' });
      });
    });
    topStudents.sort((a,b)=>b.value-a.value);
    const rate = totalStu ? ((awarded/totalStu)*100).toFixed(1) : 0;

    const matrixHtml = targetNames.map(cn => {
      const c = classesObj[cn];
      return `<div class="card"><div class="card-header"><h3 class="card-title">${esc(cn)} 班各節加分明細</h3><span class="card-sub">${c.students.length} 人｜${c.lessons.length} 節</span></div>
        <div class="table-wrap"><table>
          <thead><tr><th>學號</th>${c.lessons.map(l=>`<th>${esc(l)}</th>`).join('')}<th>累計</th></tr></thead>
          <tbody>${c.students.map(st => `<tr>
            <td><strong>#${esc(st.student_id)}</strong></td>
            ${c.lessons.map(l => {
              const v = st.scores[l] || 0;
              return `<td><span class="heatmap-cell" style="background:${v===0?'#f8fafc':v===1?'#dcfce7':'#86efac'};color:${v===0?'#94a3b8':'#166534'}">${v}</span></td>`;
            }).join('')}
            <td><strong>${st.total > 0 ? `<span class="badge badge-green">+${st.total}</span>` : '0'}</strong></td>
          </tr>`).join('')}</tbody>
        </table></div>
      </div>`;
    }).join('');

    document.getElementById(uid+'-body').innerHTML = `
      <div class="kpi-grid">
        <div class="kpi-card"><div class="kpi-label">累計總加分</div><div class="kpi-value">${totalPts} 分</div><div class="kpi-sub">${targetNames.join('、')}</div></div>
        <div class="kpi-card"><div class="kpi-label">曾獲加分學生</div><div class="kpi-value">${awarded} / ${totalStu}</div><div class="kpi-sub">覆蓋率 ${rate}%</div></div>
        <div class="kpi-card"><div class="kpi-label">最高個人累計</div><div class="kpi-value">+${maxPt} 分</div><div class="kpi-sub">最活躍學生</div></div>
        <div class="kpi-card"><div class="kpi-label">紀錄課節總數</div><div class="kpi-value">${lessonItems.length} 節</div><div class="kpi-sub">自動偵測分數異動</div></div>
      </div>
      <div class="grid-2">
        <div class="card"><div class="card-header"><h3 class="card-title">各班總加分對比</h3></div>${renderBarChart(classSummary, { unit: '分', color: meta.color })}</div>
        <div class="card"><div class="card-header"><h3 class="card-title">各課節加分分布</h3></div>${renderBarChart(lessonItems, { unit: '分', color: '#10b981' })}</div>
      </div>
      <div class="card"><div class="card-header"><h3 class="card-title">累計加分排行榜</h3></div>${renderHorizBarChart(topStudents.slice(0,15), { unit: ' 分', color: meta.color })}</div>
      ${matrixHtml}
    `;
  }
  document.getElementById(uid+'-cls').onchange = update;
  update();
}

function renderGamePanel(el, meta, pdata) {
  const rows = pdata.records;
  const sheetUrl = `https://docs.google.com/spreadsheets/d/${meta.file_id}/edit`;
  const uniqMap = {};
  rows.forEach(r => {
    const k = `${r.class}#${r.student_id}`;
    if (!uniqMap[k] || r.total_pts > uniqMap[k].total_pts) uniqMap[k] = r;
  });
  const uniqRows = Object.values(uniqMap);
  const bossCnt = uniqRows.filter(r => r.boss_defeated).length;
  const bossRate = uniqRows.length ? ((bossCnt/uniqRows.length)*100).toFixed(1) : 0;
  const cleared = uniqRows.filter(r => r.fastest_ms > 0).sort((a,b)=>a.fastest_ms-b.fastest_ms);
  const fastest = cleared.length ? `${cleared[0].fastest_str} (${cleared[0].class} #${cleared[0].student_id})` : '暫無';
  const zoneItems = [
    { label: '光學區平均', value: avg(uniqRows.map(r=>r.optics)), color: '#f59e0b' },
    { label: '空氣區平均', value: avg(uniqRows.map(r=>r.air)), color: '#0ea5e9' },
    { label: '風力區平均', value: avg(uniqRows.map(r=>r.wind)), color: '#10b981' },
  ];
  const bossItems = [
    { label: '擊敗大魔王', value: bossCnt, color: '#059669' },
    { label: '未擊敗', value: uniqRows.length - bossCnt, color: '#e11d48' },
  ];
  const rankItems = uniqRows.sort((a,b)=>b.total_pts-a.total_pts).map(r => ({ label: `${r.class} #${r.student_id}`, value: r.total_pts, sub: `準確率 ${r.accuracy}%｜大魔王：${r.boss_text}`, color: meta.color }));

  el.innerHTML = `
    <div class="controls">
      <span style="font-size:13px;font-weight:600">${esc(meta.label)}（自動以學生最佳成績繪製統計圖表）</span>
      <a class="link-sheet" style="margin-left:auto" href="${sheetUrl}" target="_blank">開啟原始 Google Sheet ↗</a>
    </div>
    <div class="kpi-grid">
      <div class="kpi-card"><div class="kpi-label">獨立學生 / 原始提交</div><div class="kpi-value">${uniqRows.length} 人</div><div class="kpi-sub">原始紀錄 ${rows.length} 筆</div></div>
      <div class="kpi-card"><div class="kpi-label">平均最佳總積分</div><div class="kpi-value">${avg(uniqRows.map(r=>r.total_pts))}</div><div class="kpi-sub">平均準確率 ${avg(uniqRows.map(r=>r.accuracy))}%</div></div>
      <div class="kpi-card"><div class="kpi-label">擊敗大魔王比率</div><div class="kpi-value">${bossRate}%</div><div class="kpi-sub">${bossCnt} / ${uniqRows.length} 人</div></div>
      <div class="kpi-card"><div class="kpi-label">最快通關紀錄</div><div class="kpi-value" style="font-size:20px">${esc(fastest)}</div><div class="kpi-sub">已通關 ${cleared.length} 人</div></div>
    </div>
    <div class="grid-2">
      <div class="card"><div class="card-header"><h3 class="card-title">三大關卡平均得分對比</h3></div>${renderBarChart(zoneItems, { unit: '分' })}</div>
      <div class="card"><div class="card-header"><h3 class="card-title">大魔王通關比例</h3></div>${renderDonutChart(bossItems, { centerLabel: '參與學生' })}</div>
    </div>
    <div class="card"><div class="card-header"><h3 class="card-title">學生最佳總積分排行榜</h3></div>${renderHorizBarChart(rankItems, { unit: ' 分', color: meta.color })}</div>
    <div class="card"><div class="card-header"><h3 class="card-title">全部原始提交明細（共 ${rows.length} 筆）</h3></div>
      <div class="table-wrap"><table>
        <thead><tr><th>時間</th><th>班級</th><th>學號</th><th>總積分</th><th>光學</th><th>空氣</th><th>風力</th><th>大魔王</th><th>最快通關</th><th>答對/總題</th><th>準確率</th></tr></thead>
        <tbody>${rows.map(r => `<tr>
          <td>${esc(r.timestamp)}</td><td><strong>${esc(r.class)}</strong></td><td>${esc(r.student_id)}</td>
          <td><strong>${r.total_pts}</strong></td><td>${r.optics}</td><td>${r.air}</td><td>${r.wind}</td>
          <td><span class="badge ${r.boss_defeated?'badge-green':'badge-red'}">${esc(r.boss_text)}</span></td>
          <td>${esc(r.fastest_str)}</td><td>${r.correct}/${r.total_q}</td>
          <td><span class="badge ${r.accuracy>=80?'badge-green':r.accuracy>=60?'badge-amber':'badge-red'}">${r.accuracy}%</span></td>
        </tr>`).join('') || '<tr><td colspan="11" class="empty-state">無資料</td></tr>'}</tbody>
      </table></div>
    </div>
  `;
}

function renderWindPanel(el, meta, pdata) {
  const rows = pdata.records;
  const sheetUrl = `https://docs.google.com/spreadsheets/d/${meta.file_id}/edit`;
  const passCnt = rows.filter(r => r.score >= 60).length;
  const passRate = rows.length ? ((passCnt/rows.length)*100).toFixed(1) : 0;
  const qKeys = rows.length ? Object.keys(rows[0].answers) : ['Q1','Q2','Q3','Q4','Q5','Q6','Q7','Q8','Q9','Q10'];
  const qStats = qKeys.map(qk => {
    const ok = rows.filter(r => (r.answers[qk] || '').toUpperCase().includes('(O)')).length;
    const rate = rows.length ? Math.round((ok / rows.length) * 100) : 0;
    return { label: qk, value: rate, sub: `答對 ${ok}/${rows.length} 人`, color: rate >= 70 ? '#059669' : rate >= 40 ? '#d97706' : '#e11d48' };
  });
  const scoreBins = [
    { label: '0-39分', value: rows.filter(r=>r.score<40).length, color: '#e11d48' },
    { label: '40-59分', value: rows.filter(r=>r.score>=40&&r.score<60).length, color: '#f97316' },
    { label: '60-79分', value: rows.filter(r=>r.score>=60&&r.score<80).length, color: '#3b82f6' },
    { label: '80-100分', value: rows.filter(r=>r.score>=80).length, color: '#059669' },
  ];
  const hardest = qStats.length ? [...qStats].sort((a,b)=>a.value-b.value)[0] : null;

  el.innerHTML = `
    <div class="controls">
      <span style="font-size:13px;font-weight:600">${esc(meta.label)} — 逐題答對率診斷</span>
      <a class="link-sheet" style="margin-left:auto" href="${sheetUrl}" target="_blank">開啟原始 Google Sheet ↗</a>
    </div>
    <div class="kpi-grid">
      <div class="kpi-card"><div class="kpi-label">總提交人次</div><div class="kpi-value">${rows.length}</div><div class="kpi-sub">自動同步更新</div></div>
      <div class="kpi-card"><div class="kpi-label">平均總分</div><div class="kpi-value">${avg(rows.map(r=>r.score))} 分</div><div class="kpi-sub">最高 ${rows.length ? Math.max(...rows.map(r=>r.score)) : 0} 分</div></div>
      <div class="kpi-card"><div class="kpi-label">及格率（≥60分）</div><div class="kpi-value">${passRate}%</div><div class="kpi-sub">${passCnt}/${rows.length} 人</div></div>
      <div class="kpi-card"><div class="kpi-label">最需加強題目</div><div class="kpi-value">${hardest ? hardest.label : '-'}</div><div class="kpi-sub">${hardest ? '答對率 ' + hardest.value + '%' : ''}</div></div>
    </div>
    <div class="grid-2">
      <div class="card"><div class="card-header"><h3 class="card-title">逐題答對率分析</h3><span class="card-sub">紅&lt;40%｜橙40-69%｜綠≥70%</span></div>${renderBarChart(qStats, { unit: '%', maxVal: 100 })}</div>
      <div class="card"><div class="card-header"><h3 class="card-title">分數區間分布</h3></div>${renderBarChart(scoreBins, { unit: '人' })}</div>
    </div>
    <div class="card"><div class="card-header"><h3 class="card-title">學生逐題作答明細</h3></div>
      <div class="table-wrap"><table>
        <thead><tr><th>時間</th><th>班級</th><th>學號</th><th>總分</th><th>答對</th>${qKeys.map(q=>`<th>${esc(q)}</th>`).join('')}</tr></thead>
        <tbody>${rows.map(r => `<tr>
          <td>${esc(r.timestamp)}</td><td><strong>${esc(r.class)}</strong></td><td>${esc(r.student_id)}</td>
          <td><strong>${r.score}</strong></td><td>${esc(r.correct_text)}</td>
          ${qKeys.map(q => {
            const a = r.answers[q] || '-';
            const cls = a.toUpperCase().includes('(O)') ? 'badge-green' : a.toUpperCase().includes('(X)') ? 'badge-red' : 'badge-gray';
            return `<td><span class="badge ${cls}">${esc(a)}</span></td>`;
          }).join('')}
        </tr>`).join('') || '<tr><td colspan="15" class="empty-state">無資料</td></tr>'}</tbody>
      </table></div>
    </div>
  `;
}

// ---------- Dynamic Generic Panel for ANY Newly Added Google Sheet ----------
function renderGenericPanel(el, meta, pdata) {
  const rows = pdata.records || [];
  const headers = pdata.headers || [];
  const numCols = pdata.numeric_cols || [];
  const catCols = pdata.category_cols || [];
  const classes = ['全部', ...Array.from(new Set(rows.map(r => r.class))).sort()];
  const sheetUrl = `https://docs.google.com/spreadsheets/d/${meta.file_id}/edit`;
  const uid = sheetDomId(meta.key);

  el.innerHTML = `
    <div class="controls">
      <label>班級／分頁：<select id="${uid}-cls">${classes.map(c=>`<option value="${esc(c)}">${esc(c)}</option>`).join('')}</select></label>
      ${numCols.length ? `<label>分析數值欄位：<select id="${uid}-num">${numCols.map(c=>`<option value="${esc(c)}">${esc(c)}</option>`).join('')}</select></label>` : ''}
      ${catCols.length ? `<label>分類圖表欄位：<select id="${uid}-cat">${catCols.map(c=>`<option value="${esc(c)}">${esc(c)}</option>`).join('')}</select></label>` : ''}
      <input type="text" id="${uid}-q" placeholder="搜尋關鍵字..."/>
      <a class="link-sheet" style="margin-left:auto" href="${sheetUrl}" target="_blank">開啟原始 Google Sheet ↗</a>
    </div>
    <div id="${uid}-body"></div>
  `;

  function update() {
    const cls = document.getElementById(uid+'-cls').value;
    const numCol = numCols.length ? document.getElementById(uid+'-num').value : null;
    const catCol = catCols.length ? document.getElementById(uid+'-cat').value : null;
    const q = document.getElementById(uid+'-q').value.trim().toUpperCase();

    const filtered = rows.filter(r => {
      if (cls !== '全部' && r.class !== cls) return false;
      if (q) {
        const hay = Object.values(r.fields).join(' ').toUpperCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    const uniqStu = new Set(filtered.filter(r=>r.student_id).map(r=>r.class+'#'+r.student_id)).size;
    const nums = numCol ? filtered.map(r => parseFloat(String(r.fields[numCol] || '').replace('%',''))).filter(n => !isNaN(n)) : [];

    // Class count chart
    const clsCnt = {};
    filtered.forEach(r => clsCnt[r.class] = (clsCnt[r.class] || 0) + 1);
    const clsItems = Object.entries(clsCnt).sort((a,b)=>a[0].localeCompare(b[0])).map(([k,v]) => ({ label: k, value: v, color: meta.color }));

    // Numeric by class chart
    let numChartHtml = '';
    if (numCol && nums.length) {
      const byCls = {};
      filtered.forEach(r => {
        const n = parseFloat(String(r.fields[numCol] || '').replace('%',''));
        if (!isNaN(n)) (byCls[r.class] = byCls[r.class] || []).push(n);
      });
      const avgItems = Object.entries(byCls).sort((a,b)=>a[0].localeCompare(b[0])).map(([k,v]) => ({ label: k, value: avg(v), sub: `${v.length}筆`, color: meta.color }));
      numChartHtml = `<div class="card"><div class="card-header"><h3 class="card-title">各班級「${esc(numCol)}」平均值對比</h3></div>${renderBarChart(avgItems, { color: meta.color })}</div>`;
    } else if (catCol) {
      const catCnt = {};
      filtered.forEach(r => { const v = r.fields[catCol] || '未填寫'; catCnt[v] = (catCnt[v] || 0) + 1; });
      const catItems = Object.entries(catCnt).map(([k,v]) => ({ label: k, value: v }));
      numChartHtml = `<div class="card"><div class="card-header"><h3 class="card-title">「${esc(catCol)}」分布比例</h3></div>${renderDonutChart(catItems, { centerLabel: '總筆數' })}</div>`;
    }

    document.getElementById(uid+'-body').innerHTML = `
      <div class="kpi-grid">
        <div class="kpi-card"><div class="kpi-label">紀錄筆數</div><div class="kpi-value">${filtered.length}</div><div class="kpi-sub">獨立學生 ${uniqStu} 人</div></div>
        <div class="kpi-card"><div class="kpi-label">涵蓋班級／分頁</div><div class="kpi-value">${Object.keys(clsCnt).length}</div><div class="kpi-sub">通用智能分析模式</div></div>
        ${numCol ? `<div class="kpi-card"><div class="kpi-label">${esc(numCol)} 平均</div><div class="kpi-value">${avg(nums)}</div><div class="kpi-sub">最高 ${nums.length ? Math.max(...nums) : '-'} / 最低 ${nums.length ? Math.min(...nums) : '-'}</div></div>` : ''}
      </div>
      <div class="grid-2">
        <div class="card"><div class="card-header"><h3 class="card-title">各班級提交次數分布</h3></div>${renderBarChart(clsItems, { unit: '筆', color: meta.color })}</div>
        ${numChartHtml}
      </div>
      <div class="card"><div class="card-header"><h3 class="card-title">詳細紀錄明細（共 ${filtered.length} 筆）</h3></div>
        <div class="table-wrap"><table>
          <thead><tr><th>分頁</th>${headers.map(h=>`<th>${esc(h)}</th>`).join('')}</tr></thead>
          <tbody>${filtered.map(r => `<tr>
            <td><span class="badge badge-gray">${esc(r.tab)}</span></td>
            ${headers.map(h=>`<td>${esc(r.fields[h] || '')}</td>`).join('')}
          </tr>`).join('') || `<tr><td colspan="${headers.length+1}" class="empty-state">無資料</td></tr>`}</tbody>
        </table></div>
      </div>
    `;
  }
  ['cls','num','cat'].forEach(s => { const x = document.getElementById(uid+'-'+s); if (x) x.onchange = update; });
  document.getElementById(uid+'-q').oninput = update;
  update();
}

function exportConsolidatedCSV() {
  const headers = ['班級','學號','參與項目數', ...APP.sheets_meta.map(m => m.name), '最近活動時間'];
  const lines = [headers.map(v => `"${String(v).replace(/"/g, '""')}"`).join(',')];
  APP.profiles.forEach(p => {
    const row = [
      p.class, p.student_id, p.active_sheets,
      ...APP.sheets_meta.map(m => p.per_sheet[m.key] || ''),
      p.last_activity || ''
    ].map(v => `"${String(v).replace(/"/g, '""')}"`);
    lines.push(row.join(','));
  });
  const blob = new Blob(['\uFEFF' + lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'consolidated_students.csv';
  a.click();
}
"""

SHARED_CSS = """
  :root {
    --bg: #f8fafc; --card: #ffffff; --text: #0f172a; --muted: #64748b;
    --border: #e2e8f0; --primary: #4f46e5; --primary-soft: #eef2ff;
    --radius: 14px; --shadow: 0 1px 3px rgba(15,23,42,.06), 0 4px 12px rgba(15,23,42,.04);
  }
  * { box-sizing: border-box; }
  body { margin: 0; font-family: -apple-system, BlinkMacSystemFont, "PingFang TC", "Microsoft JhengHei", "Noto Sans TC", sans-serif; background: var(--bg); color: var(--text); line-height: 1.55; }
  header { background: linear-gradient(135deg, #1e1b4b 0%, #312e81 55%, #0f766e 100%); color: #fff; padding: 24px 28px 18px; }
  .header-inner { max-width: 1360px; margin: 0 auto; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 16px; }
  .header-title h1 { margin: 0 0 4px; font-size: 22px; font-weight: 700; }
  .header-title p { margin: 0; font-size: 13px; opacity: 0.85; }
  .header-actions { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }
  .pill { display: inline-flex; align-items: center; gap: 6px; padding: 6px 12px; border-radius: 999px; font-size: 12px; font-weight: 600; background: rgba(255,255,255,.15); color: #fff; }
  .pill.alert { background: #ef4444; }
  .btn { cursor: pointer; border: none; border-radius: 9px; padding: 8px 14px; font-size: 13px; font-weight: 600; background: #fff; color: #1e1b4b; transition: transform .12s, opacity .12s; }
  .btn:hover { opacity: 0.92; transform: translateY(-1px); }
  .btn-soft { background: var(--primary-soft); color: var(--primary); border: 1px solid #c7d2fe; }
  .btn-outline { background: rgba(255,255,255,.14); color: #fff; border: 1px solid rgba(255,255,255,.35); }
  nav.tabs { background: #fff; border-bottom: 1px solid var(--border); position: sticky; top: 0; z-index: 20; box-shadow: 0 2px 6px rgba(15,23,42,.03); }
  .tabs-inner { max-width: 1360px; margin: 0 auto; padding: 0 20px; display: flex; gap: 6px; overflow-x: auto; }
  .tab-btn { border: none; background: transparent; padding: 13px 16px; font-size: 14px; font-weight: 600; color: var(--muted); cursor: pointer; border-bottom: 3px solid transparent; white-space: nowrap; display: inline-flex; align-items: center; gap: 8px; }
  .tab-btn:hover { color: var(--text); }
  .tab-btn.active { color: var(--primary); border-bottom-color: var(--primary); }
  .tab-dot { width: 9px; height: 9px; border-radius: 50%; display: inline-block; }
  .tab-badge { font-size: 11px; padding: 1px 7px; border-radius: 999px; background: #f1f5f9; color: #334155; }
  .tab-badge.new { background: #fee2e2; color: #b91c1c; }
  main { max-width: 1360px; margin: 22px auto 48px; padding: 0 20px; }
  .panel { display: none; }
  .panel.active { display: block; }
  .kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 14px; margin-bottom: 20px; }
  .kpi-card { background: var(--card); border: 1px solid var(--border); border-radius: var(--radius); padding: 16px 18px; box-shadow: var(--shadow); }
  .kpi-label { font-size: 12px; font-weight: 600; color: var(--muted); margin-bottom: 6px; }
  .kpi-value { font-size: 26px; font-weight: 800; color: var(--text); line-height: 1.2; }
  .kpi-sub { font-size: 12px; color: var(--muted); margin-top: 4px; }
  .grid-2 { display: grid; grid-template-columns: repeat(auto-fit, minmax(420px, 1fr)); gap: 16px; margin-bottom: 20px; }
  @media (max-width: 520px) { .grid-2 { grid-template-columns: 1fr; } }
  .card { background: var(--card); border: 1px solid var(--border); border-radius: var(--radius); padding: 18px 20px; box-shadow: var(--shadow); margin-bottom: 18px; }
  .card-header { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; margin-bottom: 14px; }
  .card-title { margin: 0; font-size: 16px; font-weight: 700; }
  .card-sub { font-size: 12px; color: var(--muted); }
  .controls { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; margin-bottom: 16px; background: var(--card); border: 1px solid var(--border); border-radius: var(--radius); padding: 12px 16px; }
  .controls label { font-size: 13px; color: var(--muted); font-weight: 600; display: inline-flex; align-items: center; gap: 6px; }
  select, input[type="text"], input[type="password"] { padding: 7px 11px; border: 1px solid #cbd5e1; border-radius: 8px; font-size: 13px; background: #fff; color: var(--text); }
  .table-wrap { overflow-x: auto; max-height: 520px; overflow-y: auto; border: 1px solid var(--border); border-radius: 10px; }
  table { width: 100%; border-collapse: collapse; font-size: 13px; }
  th { position: sticky; top: 0; background: #f1f5f9; color: #334155; font-weight: 700; text-align: left; padding: 10px 12px; border-bottom: 1px solid var(--border); white-space: nowrap; }
  td { padding: 9px 12px; border-bottom: 1px solid #f1f5f9; white-space: nowrap; }
  tr:hover td { background: #f8fafc; }
  .badge { display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 11px; font-weight: 700; }
  .badge-green { background: #dcfce7; color: #166534; }
  .badge-red { background: #fee2e2; color: #991b1b; }
  .badge-blue { background: #dbeafe; color: #1e40af; }
  .badge-amber { background: #fef3c7; color: #92400e; }
  .badge-gray { background: #f1f5f9; color: #475569; }
  .feed-list { display: flex; flex-direction: column; gap: 8px; max-height: 390px; overflow-y: auto; }
  .feed-item { display: flex; align-items: flex-start; gap: 10px; padding: 10px 12px; border: 1px solid var(--border); border-radius: 10px; background: #fcfcfd; }
  .feed-item.is-new { border-color: #fca5a5; background: #fef2f2; }
  .feed-bar { width: 4px; align-self: stretch; border-radius: 4px; flex-shrink: 0; }
  .feed-meta { font-size: 12px; color: var(--muted); display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin-bottom: 2px; }
  .feed-text { font-size: 13px; font-weight: 500; color: var(--text); }
  .chart-box { width: 100%; overflow-x: auto; }
  svg text { font-family: -apple-system, BlinkMacSystemFont, "PingFang TC", sans-serif; }
  .bar-rect { transition: opacity .15s; cursor: pointer; }
  .bar-rect:hover { opacity: 0.8; }
  .heatmap-cell { display: inline-flex; align-items: center; justify-content: center; min-width: 34px; height: 24px; border-radius: 6px; font-weight: 700; font-size: 12px; }
  .empty-state { text-align: center; color: var(--muted); padding: 28px 16px; font-size: 14px; }
  .link-sheet { font-size: 12px; color: var(--primary); text-decoration: none; font-weight: 600; }
  .link-sheet:hover { text-decoration: underline; }
  #tooltip { position: fixed; pointer-events: none; background: rgba(15,23,42,.92); color: #fff; padding: 7px 11px; border-radius: 8px; font-size: 12px; z-index: 999; display: none; box-shadow: 0 4px 14px rgba(0,0,0,.22); max-width: 280px; }
  /* Login Gate for Encrypted Online Version */
  #loginGate { min-height: 100vh; display: flex; align-items: center; justify-content: center; padding: 20px; background: linear-gradient(135deg, #1e1b4b 0%, #312e81 55%, #0f766e 100%); }
  .login-card { width: 100%; max-width: 400px; background: #fff; border-radius: 18px; padding: 32px 28px; box-shadow: 0 20px 50px rgba(0,0,0,.28); }
  .login-card h2 { margin: 0 0 6px; font-size: 20px; color: #0f172a; }
  .login-card p { margin: 0 0 20px; font-size: 13px; color: #64748b; }
  .login-input { width: 100%; padding: 11px 14px; font-size: 15px; border: 1.5px solid #cbd5e1; border-radius: 10px; margin-bottom: 12px; }
  .login-btn { width: 100%; padding: 11px; font-size: 15px; font-weight: 700; border: none; border-radius: 10px; background: #4f46e5; color: #fff; cursor: pointer; }
  .login-btn:hover { background: #4338ca; }
  .login-err { color: #dc2626; font-size: 13px; margin-top: 10px; min-height: 18px; font-weight: 600; }
  /* Live Sync Banner & Management Modal */
  .btn-sync { background: #10b981; color: #fff; }
  .btn-sync:disabled { opacity: 0.65; cursor: not-allowed; }
  #syncBanner { display: none; background: #eef2ff; border-bottom: 1px solid #c7d2fe; padding: 10px 24px; }
  .sync-banner-inner { max-width: 1360px; margin: 0 auto; display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 12px; font-size: 13px; color: #1e1b4b; }
  .sync-progress-wrap { flex: 1; min-width: 180px; max-width: 320px; height: 8px; background: #cbd5e1; border-radius: 999px; overflow: hidden; }
  .sync-progress-bar { height: 100%; width: 15%; background: linear-gradient(90deg, #4f46e5, #10b981); border-radius: 999px; transition: width .4s ease; }
  .modal-backdrop { display: none; position: fixed; inset: 0; background: rgba(15,23,42,.55); z-index: 100; align-items: center; justify-content: center; padding: 16px; }
  .modal-backdrop.open { display: flex; }
  .modal-box { width: 100%; max-width: 680px; max-height: 88vh; overflow-y: auto; background: #fff; border-radius: 16px; padding: 22px 24px; box-shadow: 0 24px 60px rgba(0,0,0,.28); }
  .modal-head { display: flex; justify-content: space-between; align-items: center; gap: 10px; padding-bottom: 12px; border-bottom: 1px solid var(--border); margin-bottom: 16px; }
  .modal-head h3 { margin: 0; font-size: 17px; }
  .mgr-item { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 10px; padding: 11px 13px; border: 1px solid var(--border); border-radius: 10px; margin-bottom: 8px; background: #fcfcfd; }
  .mgr-item.paused { opacity: 0.62; background: #f8fafc; }
  .mgr-form { background: #f8fafc; border: 1px solid var(--border); border-radius: 12px; padding: 14px; margin-top: 12px; }
  .mgr-row { display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 10px; margin-bottom: 10px; }
  .mgr-field label { display: block; font-size: 12px; font-weight: 600; color: #475569; margin-bottom: 4px; }
  .mgr-field input, .mgr-field select { width: 100%; }
  .btn-danger { background: #fee2e2; color: #991b1b; }
  .btn-primary { background: #4f46e5; color: #fff; }
  .btn-sm { padding: 5px 10px; font-size: 12px; border-radius: 7px; }
  .hint-box { font-size: 12px; color: #475569; background: #f1f5f9; border-radius: 9px; padding: 10px 12px; line-height: 1.6; }
"""


def build_html_document(payload, encrypted_bundle=None):
    is_enc = encrypted_bundle is not None
    cloud_btns = (
        '<button id="syncNowBtn" class="btn btn-sync" onclick="handleInstantSync()">🔄 即時更新</button>'
        '<button class="btn btn-outline" onclick="openManagerModal()">⚙️ 管理資料源</button>'
        '<button class="btn btn-outline" onclick="lockDashboard()">鎖定／登出</button>'
    ) if is_enc else ''

    cloud_modals_html = """
<div id="syncBanner">
  <div class="sync-banner-inner">
    <strong id="syncBannerTitle">🔄 正在進行雲端即時同步...</strong>
    <span id="syncBannerStatus" style="color:#475569;">準備觸發 GitHub Actions</span>
    <div class="sync-progress-wrap"><div id="syncProgressBar" class="sync-progress-bar"></div></div>
    <button class="btn btn-soft btn-sm" onclick="reloadLatestPage()">立即重新整理</button>
  </div>
</div>

<!-- Instant Sync & Token Setup Modal -->
<div id="syncModal" class="modal-backdrop" onclick="if(event.target===this) closeSyncModal()">
  <div class="modal-box" style="max-width:540px;">
    <div class="modal-head">
      <h3>🔄 雲端即時更新設定</h3>
      <button class="btn btn-soft btn-sm" onclick="closeSyncModal()">關閉 ✕</button>
    </div>
    <div class="hint-box" style="margin-bottom:14px;">
      <b>選項 A（推薦，設定一次即永久一鍵即時更新）：</b><br/>
      填入專屬此 Repo 的 GitHub Fine-Grained Token（僅儲存在你這台裝置的瀏覽器本機，絕不上傳），之後按「🔄 即時更新」就能直接在網頁內觸發同步並自動刷新最新圖表！<br/>
      <a class="link-sheet" href="https://github.com/settings/personal-access-tokens/new" target="_blank" rel="noopener">👉 點此產生 Token ↗</a>（選 <code>Only select repositories → student-dashboard</code>，權限開 <code>Actions: Read and write</code> 與 <code>Contents: Read and write</code>）
    </div>
    <div class="mgr-field" style="margin-bottom:12px;">
      <label>GitHub Fine-Grained Token（僅存於本機瀏覽器）</label>
      <input id="ghTokenInput" type="password" placeholder="貼上 github_pat_... 或 ghp_..." />
    </div>
    <div style="display:flex;flex-wrap:wrap;gap:8px;justify-content:space-between;align-items:center;margin-bottom:16px;">
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <button class="btn btn-primary" onclick="saveTokenAndSync()">儲存 Token 並立即同步</button>
        <button class="btn btn-danger btn-sm" onclick="clearSavedToken()">清除本機 Token</button>
      </div>
    </div>
    <div style="border-top:1px solid #e2e8f0;padding-top:12px;display:flex;flex-wrap:wrap;gap:8px;align-items:center;justify-content:space-between;">
      <span style="font-size:12px;color:#64748b;">選項 B（免設 Token）：</span>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <button class="btn btn-soft btn-sm" onclick="reloadLatestPage()">僅重新載入最新網頁</button>
        <a class="btn btn-soft btn-sm" style="text-decoration:none;" href="https://github.com/manben908/student-dashboard/actions/workflows/daily-sync.yml" target="_blank" rel="noopener">開啟 GitHub 手動更新 ↗</a>
      </div>
    </div>
  </div>
</div>

<!-- Live Data Source Manager Modal -->
<div id="mgrModal" class="modal-backdrop" onclick="if(event.target===this) closeManagerModal()">
  <div class="modal-box">
    <div class="modal-head">
      <h3>⚙️ 資料源管理（新增／暫停／刪除 Google Sheet）</h3>
      <button class="btn btn-soft btn-sm" onclick="closeManagerModal()">關閉 ✕</button>
    </div>
    <div class="hint-box" style="margin-bottom:12px;display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;">
      <span>新增試算表前，請先將該 Sheet 設為「檢視者」共用給：<code style="font-weight:700;color:#1e1b4b;">sheets-reader@scenic-genre-423412-b0.iam.gserviceaccount.com</code></span>
      <button class="btn btn-soft btn-sm" onclick="copyBotEmail()">複製電郵</button>
    </div>
    <div id="mgrStatusMsg" style="font-size:12px;font-weight:600;margin-bottom:10px;color:#4f46e5;"></div>
    <div id="mgrList"></div>
    <div class="mgr-form">
      <div style="font-size:13px;font-weight:700;margin-bottom:10px;">＋ 新增 Google Sheet 資料源</div>
      <div class="mgr-field" style="margin-bottom:10px;">
        <label>Google Sheet 連結或 File ID *</label>
        <input id="mgrNewUrl" type="text" placeholder="貼上 https://docs.google.com/spreadsheets/d/... 或 File ID" />
      </div>
      <div class="mgr-row">
        <div class="mgr-field">
          <label>顯示名稱 *</label>
          <input id="mgrNewName" type="text" placeholder="例如：P4_太陽能評估" />
        </div>
        <div class="mgr-field">
          <label>說明標題</label>
          <input id="mgrNewLabel" type="text" placeholder="例如：P4 太陽能網上評估" />
        </div>
        <div class="mgr-field">
          <label>分析模式</label>
          <select id="mgrNewParser">
            <option value="generic">generic（通用智能分析，推薦）</option>
            <option value="typing_cn">typing_cn（打字多班級）</option>
            <option value="timss">timss（TIMSS 科學）</option>
            <option value="bonus_2627">bonus_2627（課堂加分矩陣）</option>
            <option value="game_scores">game_scores（遊戲關卡）</option>
            <option value="p3_wind">p3_wind（Q1–Q10 逐題）</option>
          </select>
        </div>
      </div>
      <button class="btn btn-soft btn-sm" onclick="addSheetToDraft()">加入清單</button>
    </div>
    <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:10px;margin-top:16px;padding-top:12px;border-top:1px solid #e2e8f0;">
      <button class="btn btn-soft btn-sm" onclick="openSyncModal()">🔑 設定／管理 GitHub Token</button>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <button class="btn btn-soft btn-sm" onclick="copyDraftConfig()">複製設定 JSON</button>
        <button id="mgrSaveBtn" class="btn btn-primary" onclick="saveConfigAndSync()">💾 儲存並即時更新儀表板</button>
      </div>
    </div>
  </div>
</div>
""" if is_enc else ""

    login_html = ""
    boot_js = ""
    if is_enc:
        bundle_json = json.dumps(encrypted_bundle)
        login_html = """
<div id="loginGate">
  <div class="login-card">
    <h2>🔒 學生資料儀表板（同事專區）</h2>
    <p>本頁面資料已以 AES-256-GCM 加密保護，請輸入同事存取密碼以於本地瀏覽器解密檢視。</p>
    <form id="loginForm" onsubmit="return handleUnlock(event)">
      <input id="pwdInput" class="login-input" type="password" placeholder="請輸入存取密碼" autocomplete="current-password" required />
      <label style="display:flex;align-items:center;gap:8px;font-size:12px;color:#475569;margin-bottom:14px;cursor:pointer;">
        <input type="checkbox" id="rememberTab" checked /> 本分頁暫存登入狀態（關閉分頁自動登出）
      </label>
      <button id="unlockBtn" class="login-btn" type="submit">解密並進入儀表板</button>
      <div id="loginErr" class="login-err"></div>
    </form>
  </div>
</div>
"""
        boot_js = f"""
const ENC_BUNDLE = {bundle_json};
const GH_OWNER = 'manben908';
const GH_REPO = 'student-dashboard';
const GH_WORKFLOW = 'daily-sync.yml';
const GH_TOKEN_KEY = 'student_dash_gh_token';
const MGR_COLORS = ['#4f46e5','#0891b2','#059669','#d97706','#e11d48','#7c3aed','#2563eb','#db2777'];
let mgrDraftSheets = [];
let mgrConfigSha = null;
let syncPollTimer = null;

function b64ToBytes(b64) {{
  const bin = atob(b64);
  const arr = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
  return arr;
}}

function utf8ToBase64(str) {{
  const bytes = new TextEncoder().encode(str);
  let bin = '';
  for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
  return btoa(bin);
}}

function base64ToUtf8(b64) {{
  return new TextDecoder().decode(b64ToBytes(b64.replace(/\\n/g, '')));
}}

async function decryptPayload(password) {{
  if (!window.crypto || !window.crypto.subtle) {{
    throw new Error('此瀏覽器環境不支援 Web Crypto，請透過 HTTPS 網址開啟（例如 GitHub Pages）。');
  }}
  const enc = new TextEncoder();
  const baseKey = await crypto.subtle.importKey('raw', enc.encode(password), 'PBKDF2', false, ['deriveKey']);
  const aesKey = await crypto.subtle.deriveKey(
    {{ name: 'PBKDF2', salt: b64ToBytes(ENC_BUNDLE.salt), iterations: ENC_BUNDLE.iterations, hash: 'SHA-256' }},
    baseKey,
    {{ name: 'AES-GCM', length: 256 }},
    false,
    ['decrypt']
  );
  const plainBuf = await crypto.subtle.decrypt(
    {{ name: 'AES-GCM', iv: b64ToBytes(ENC_BUNDLE.iv) }},
    aesKey,
    b64ToBytes(ENC_BUNDLE.ct)
  );
  return JSON.parse(new TextDecoder().decode(plainBuf));
}}

async function tryUnlock(password, saveSession) {{
  const errEl = document.getElementById('loginErr');
  const btn = document.getElementById('unlockBtn');
  errEl.textContent = '';
  btn.disabled = true;
  btn.textContent = '解密中...';
  try {{
    const data = await decryptPayload(password);
    if (saveSession) sessionStorage.setItem('student_dash_pwd', password);
    document.getElementById('loginGate').style.display = 'none';
    bootDashboard(data);
  }} catch (e) {{
    errEl.textContent = e.message && e.message.includes('HTTPS') ? e.message : '密碼不正確，請重新輸入。';
    sessionStorage.removeItem('student_dash_pwd');
  }} finally {{
    btn.disabled = false;
    btn.textContent = '解密並進入儀表板';
  }}
}}

function handleUnlock(evt) {{
  evt.preventDefault();
  const pwd = document.getElementById('pwdInput').value;
  const save = document.getElementById('rememberTab').checked;
  tryUnlock(pwd, save);
  return false;
}}

function lockDashboard() {{
  sessionStorage.removeItem('student_dash_pwd');
  location.reload();
}}

function reloadLatestPage() {{
  const base = location.origin + location.pathname;
  location.replace(base + '?v=' + Date.now());
}}

function getSavedToken() {{
  return (localStorage.getItem(GH_TOKEN_KEY) || '').trim();
}}

function openSyncModal() {{
  document.getElementById('ghTokenInput').value = getSavedToken();
  document.getElementById('syncModal').classList.add('open');
}}

function closeSyncModal() {{
  document.getElementById('syncModal').classList.remove('open');
}}

function clearSavedToken() {{
  localStorage.removeItem(GH_TOKEN_KEY);
  document.getElementById('ghTokenInput').value = '';
  alert('已清除此瀏覽器儲存的 GitHub Token。');
}}

function saveTokenAndSync() {{
  const tok = document.getElementById('ghTokenInput').value.trim();
  if (!tok) {{ alert('請先貼上 GitHub Fine-Grained Token。'); return; }}
  localStorage.setItem(GH_TOKEN_KEY, tok);
  closeSyncModal();
  triggerCloudWorkflowSync();
}}

function handleInstantSync() {{
  if (!getSavedToken()) {{
    openSyncModal();
    return;
  }}
  triggerCloudWorkflowSync();
}}

function setSyncBanner(title, status, pct) {{
  const banner = document.getElementById('syncBanner');
  banner.style.display = 'block';
  document.getElementById('syncBannerTitle').textContent = title;
  document.getElementById('syncBannerStatus').textContent = status;
  document.getElementById('syncProgressBar').style.width = pct + '%';
}}

async function ghApiFetch(path, opts = {{}}) {{
  const tok = getSavedToken();
  const headers = Object.assign({{
    'Accept': 'application/vnd.github+json',
    'X-GitHub-Api-Version': '2022-11-28'
  }}, opts.headers || {{}});
  if (tok) headers['Authorization'] = 'Bearer ' + tok;
  const resp = await fetch('https://api.github.com' + path, Object.assign({{}}, opts, {{ headers }}));
  if (!resp.ok) {{
    let detail = '';
    try {{ const j = await resp.json(); detail = j.message || ''; }} catch(e) {{}}
    throw new Error(`GitHub API ${{resp.status}}${{detail ? '：' + detail : ''}}`);
  }}
  if (resp.status === 204) return null;
  return resp.json();
}}

async function triggerCloudWorkflowSync() {{
  const btn = document.getElementById('syncNowBtn');
  if (syncPollTimer) clearInterval(syncPollTimer);
  btn.disabled = true;
  btn.textContent = '⏳ 同步中...';
  const startedAt = Date.now();
  setSyncBanner('🔄 正在觸發雲端即時更新...', '送出同步請求至 GitHub Actions', 15);
  try {{
    await ghApiFetch(`/repos/${{GH_OWNER}}/${{GH_REPO}}/actions/workflows/${{GH_WORKFLOW}}/dispatches`, {{
      method: 'POST',
      headers: {{ 'Content-Type': 'application/json' }},
      body: JSON.stringify({{ ref: 'main' }})
    }});
    setSyncBanner('🔄 雲端同步已啟動', '排隊等待雲端伺服器執行（約需 50–70 秒）...', 30);

    let polls = 0;
    syncPollTimer = setInterval(async () => {{
      polls++;
      const elapsed = Math.round((Date.now() - startedAt) / 1000);
      try {{
        const data = await ghApiFetch(`/repos/${{GH_OWNER}}/${{GH_REPO}}/actions/workflows/${{GH_WORKFLOW}}/runs?per_page=3&t=${{Date.now()}}`);
        const run = (data.workflow_runs || []).find(r => new Date(r.created_at).getTime() >= startedAt - 15000);
        if (!run) {{
          setSyncBanner('🔄 雲端同步排隊中...', `已等待 ${{elapsed}} 秒，正在建立執行工作...`, Math.min(45, 30 + polls * 2));
          return;
        }}
        if (run.status === 'queued') {{
          setSyncBanner('🔄 雲端同步排隊中...', `Run #${{run.run_number}} 排隊中（${{elapsed}} 秒）`, 40);
        }} else if (run.status === 'in_progress') {{
          setSyncBanner('⚙️ 正在抓取最新 Google Sheets 並加密部署...', `Run #${{run.run_number}} 執行中（${{elapsed}} 秒）`, Math.min(88, 50 + polls * 3));
        }} else if (run.status === 'completed') {{
          clearInterval(syncPollTimer);
          syncPollTimer = null;
          if (run.conclusion === 'success') {{
            setSyncBanner('✅ 雲端同步與部署完成！', `耗時 ${{elapsed}} 秒，5 秒後自動載入最新數據...`, 100);
            setTimeout(() => reloadLatestPage(), 5000);
          }} else {{
            setSyncBanner('⚠️ 同步執行失敗', `Run #${{run.run_number}} 狀態：${{run.conclusion}}，請到 GitHub Actions 查看日誌`, 100);
            btn.disabled = false;
            btn.textContent = '🔄 即時更新';
          }}
        }}
      }} catch (pollErr) {{
        if (polls > 30) {{
          clearInterval(syncPollTimer);
          setSyncBanner('⚠️ 輪詢逾時', '同步可能仍在背景執行，請稍後按「立即重新整理」。', 90);
          btn.disabled = false;
          btn.textContent = '🔄 即時更新';
        }}
      }}
    }}, 4500);
  }} catch (e) {{
    setSyncBanner('❌ 無法觸發即時更新', e.message + '（請檢查 Token 是否已授權 Actions: Read and write）', 0);
    btn.disabled = false;
    btn.textContent = '🔄 即時更新';
    openSyncModal();
  }}
}}

// ---------- Live Data Source Manager ----------
function extractSheetId(raw) {{
  const s = String(raw || '').trim();
  const m1 = s.match(/\\/d\\/([a-zA-Z0-9_-]+)/);
  if (m1) return m1[1];
  const m2 = s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (m2) return m2[1];
  return s;
}}

function copyBotEmail() {{
  const email = 'sheets-reader@scenic-genre-423412-b0.iam.gserviceaccount.com';
  if (navigator.clipboard) navigator.clipboard.writeText(email).then(() => alert('已複製機器人電郵：' + email));
}}

async function openManagerModal() {{
  document.getElementById('mgrModal').classList.add('open');
  const statusEl = document.getElementById('mgrStatusMsg');
  statusEl.textContent = '正在讀取 GitHub 最新 sheets_config.json...';
  try {{
    const res = await ghApiFetch(`/repos/${{GH_OWNER}}/${{GH_REPO}}/contents/sheets_config.json?ref=main&t=${{Date.now()}}`);
    mgrConfigSha = res.sha;
    const parsed = JSON.parse(base64ToUtf8(res.content));
    mgrDraftSheets = parsed.sheets || [];
    statusEl.textContent = `已載入雲端最新設定（共 ${{mgrDraftSheets.length}} 份資料源）`;
  }} catch (e) {{
    mgrConfigSha = null;
    mgrDraftSheets = JSON.parse(JSON.stringify(APP.sheets_meta || []));
    statusEl.textContent = '已載入目前儀表板清單（如需直接儲存回 GitHub，請先設定 Token）';
  }}
  renderMgrList();
}}

function closeManagerModal() {{
  document.getElementById('mgrModal').classList.remove('open');
}}

function renderMgrList() {{
  const el = document.getElementById('mgrList');
  if (!mgrDraftSheets.length) {{
    el.innerHTML = '<div class="empty-state">目前沒有資料源，請在下方新增。</div>';
    return;
  }}
  el.innerHTML = mgrDraftSheets.map((s, idx) => `
    <div class="mgr-item ${{s.enabled === false ? 'paused' : ''}}">
      <div style="display:flex;align-items:center;gap:10px;min-width:0;">
        <span style="width:11px;height:11px;border-radius:50%;background:${{esc(s.color || '#4f46e5')}};flex-shrink:0;"></span>
        <div style="min-width:0;">
          <div style="font-weight:700;font-size:13px;">${{esc(s.name)}} <span class="badge badge-gray">${{esc(s.parser || 'generic')}}</span> ${{s.enabled === false ? '<span class="badge badge-amber">已暫停</span>' : '<span class="badge badge-green">啟用中</span>'}}</div>
          <div style="font-size:11px;color:#64748b;word-break:break-all;">ID: ${{esc(s.file_id)}}</div>
        </div>
      </div>
      <div style="display:flex;gap:6px;flex-shrink:0;">
        <button class="btn btn-soft btn-sm" onclick="toggleDraftSheet(${{idx}})">${{s.enabled === false ? '啟用' : '暫停'}}</button>
        <button class="btn btn-danger btn-sm" onclick="removeDraftSheet(${{idx}})">刪除</button>
      </div>
    </div>
  `).join('');
}}

function toggleDraftSheet(idx) {{
  mgrDraftSheets[idx].enabled = mgrDraftSheets[idx].enabled === false ? true : false;
  renderMgrList();
}}

function removeDraftSheet(idx) {{
  if (!confirm(`確定要移除「${{mgrDraftSheets[idx].name}}」嗎？（不影響 Google Drive 原檔）`)) return;
  mgrDraftSheets.splice(idx, 1);
  renderMgrList();
}}

function addSheetToDraft() {{
  const rawUrl = document.getElementById('mgrNewUrl').value.trim();
  const name = document.getElementById('mgrNewName').value.trim();
  const label = document.getElementById('mgrNewLabel').value.trim() || name;
  const parser = document.getElementById('mgrNewParser').value;
  const fid = extractSheetId(rawUrl);
  if (!fid || !name) {{ alert('請填入 Google Sheet 連結（或 File ID）以及顯示名稱。'); return; }}
  if (mgrDraftSheets.some(s => s.file_id === fid)) {{ alert('此試算表 ID 已在清單中！'); return; }}
  const key = name.replace(/[\\\\/:*?"<>|\\s]+/g, '_').replace(/^_+|_+$/g, '') || ('sheet_' + Date.now());
  const used = new Set(mgrDraftSheets.map(s => s.color));
  const color = MGR_COLORS.find(c => !used.has(c)) || MGR_COLORS[mgrDraftSheets.length % MGR_COLORS.length];
  mgrDraftSheets.push({{ key, name, label, file_id: fid, parser, color, enabled: true }});
  document.getElementById('mgrNewUrl').value = '';
  document.getElementById('mgrNewName').value = '';
  document.getElementById('mgrNewLabel').value = '';
  renderMgrList();
  document.getElementById('mgrStatusMsg').textContent = `已加入「${{name}}」，請按右下角「儲存並即時更新儀表板」套用！`;
}}

function buildDraftConfigJson() {{
  return JSON.stringify({{
    dashboard_title: '學生網上資料統整與獨立分析儀表板',
    sheets: mgrDraftSheets
  }}, null, 2) + '\\n';
}}

function copyDraftConfig() {{
  const txt = buildDraftConfigJson();
  if (navigator.clipboard) navigator.clipboard.writeText(txt).then(() => alert('已複製最新 sheets_config.json！'));
}}

async function saveConfigAndSync() {{
  if (!getSavedToken()) {{
    alert('需要設定一次 GitHub Token 才能從網頁直接儲存並同步（若不設 Token，可點「複製設定 JSON」手動貼到 GitHub）。');
    closeManagerModal();
    openSyncModal();
    return;
  }}
  const btn = document.getElementById('mgrSaveBtn');
  btn.disabled = true;
  btn.textContent = '儲存中...';
  try {{
    // Always fetch freshest sha right before writing
    const meta = await ghApiFetch(`/repos/${{GH_OWNER}}/${{GH_REPO}}/contents/sheets_config.json?ref=main&t=${{Date.now()}}`);
    const contentB64 = utf8ToBase64(buildDraftConfigJson());
    await ghApiFetch(`/repos/${{GH_OWNER}}/${{GH_REPO}}/contents/sheets_config.json`, {{
      method: 'PUT',
      headers: {{ 'Content-Type': 'application/json' }},
      body: JSON.stringify({{
        message: 'chore: update sheets_config.json from dashboard UI',
        content: contentB64,
        sha: meta.sha,
        branch: 'main'
      }})
    }});
    closeManagerModal();
    triggerCloudWorkflowSync();
  }} catch (e) {{
    alert('儲存失敗：' + e.message + '\\n請確認 Token 具備 Contents: Read and write 權限。');
  }} finally {{
    btn.disabled = false;
    btn.textContent = '💾 儲存並即時更新儀表板';
  }}
}}

(function autoResume() {{
  const saved = sessionStorage.getItem('student_dash_pwd');
  if (saved) tryUnlock(saved, true);
}})();
"""
    else:
        json_blob = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
        boot_js = f"bootDashboard({json_blob});"

    return f"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>學生網上資料統整與獨立分析儀表板</title>
<style>{SHARED_CSS}</style>
</head>
<body>
<div id="tooltip"></div>
{login_html}
<div id="appShell" style="display:none;">
  <header>
    <div class="header-inner">
      <div class="header-title">
        <h1>學生網上資料統整與獨立分析儀表板</h1>
        <p>自動追蹤 Google Drive <span id="sheetCountHeader"></span> 份學生試算表｜最後更新：<span id="runTime"></span>（Asia/Macau）</p>
      </div>
      <div class="header-actions">
        <span id="newPill" class="pill"></span>
        <button class="btn" onclick="exportConsolidatedCSV()">下載統整 CSV</button>
        {cloud_btns}
      </div>
    </div>
  </header>
  {cloud_modals_html}
  <nav class="tabs"><div class="tabs-inner" id="tabBar"></div></nav>
  <main id="panelsRoot"></main>
</div>
<script>
{DASHBOARD_BODY_JS}
{boot_js}
</script>
</body>
</html>
"""


def encrypt_payload_aes256(payload, password):
    from cryptography.hazmat.primitives import hashes
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

    iterations = 200000
    salt = os.urandom(16)
    iv = os.urandom(12)
    kdf = PBKDF2HMAC(
        algorithm=hashes.SHA256(),
        length=32,
        salt=salt,
        iterations=iterations,
    )
    key = kdf.derive(password.encode("utf-8"))
    plaintext = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    ct = AESGCM(key).encrypt(iv, plaintext, None)
    return {
        "v": 1,
        "alg": "AES-256-GCM",
        "iterations": iterations,
        "salt": base64.b64encode(salt).decode("ascii"),
        "iv": base64.b64encode(iv).decode("ascii"),
        "ct": base64.b64encode(ct).decode("ascii"),
    }


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--list-exports", action="store_true", help="Print JSON list of enabled sheets to export")
    parser.add_argument("--password-file", default=PASSWORD_PATH, help="Optional password file to build encrypted site/index.html")
    args = parser.parse_args()

    sheets_cfg = load_sheets_config()
    if args.list_exports:
        out = [
            {
                "key": s["key"],
                "name": s["name"],
                "file_id": s["file_id"],
                "export_path": os.path.join(EXPORTS_DIR, f"{s['key']}.xlsx"),
            }
            for s in sheets_cfg
        ]
        print(json.dumps(out, ensure_ascii=False, indent=2))
        return

    os.makedirs(BASE_DIR, exist_ok=True)
    run_time_str = datetime.now(TZ_MACAU).strftime("%Y-%m-%d %H:%M:%S")

    parsed = {}
    for s in sheets_cfg:
        key = s["key"]
        xlsx_path = os.path.join(EXPORTS_DIR, f"{key}.xlsx")
        raw_sheets = read_xlsx(xlsx_path)
        fn = PARSERS.get(s.get("parser", "generic"), parse_generic)
        parsed[key] = fn(key, raw_sheets)

    prev_state = load_state()
    is_first_run, new_items = compute_diffs(prev_state, sheets_cfg, parsed)
    profiles = build_consolidated_students(sheets_cfg, parsed)
    feed = build_latest_feed(sheets_cfg, parsed, new_items)

    write_consolidated_csv(sheets_cfg, profiles)
    write_markdown_report(run_time_str, is_first_run, sheets_cfg, parsed, new_items, feed)

    payload = {
        "run_time": run_time_str,
        "is_first_run": is_first_run,
        "sheets_meta": sheets_cfg,
        "new_items": new_items,
        "profiles": profiles,
        "feed": feed[:80],
        "data": parsed,
    }

    # 1. Local unencrypted dashboard.html
    with open(DASHBOARD_PATH, "w", encoding="utf-8") as f:
        f.write(build_html_document(payload, encrypted_bundle=None))

    # 2. Encrypted online site/index.html (if publish_password.txt exists)
    site_built = False
    if args.password_file and os.path.exists(args.password_file):
        with open(args.password_file, "r", encoding="utf-8") as pf:
            pwd = pf.read().strip()
        if pwd:
            os.makedirs(SITE_DIR, exist_ok=True)
            bundle = encrypt_payload_aes256(payload, pwd)
            with open(SITE_HTML_PATH, "w", encoding="utf-8") as f:
                f.write(build_html_document(payload, encrypted_bundle=bundle))
            nojekyll = os.path.join(SITE_DIR, ".nojekyll")
            if not os.path.exists(nojekyll):
                open(nojekyll, "w").close()
            site_built = True

    new_state = build_state(sheets_cfg, parsed, run_time_str)
    with open(STATE_PATH, "w", encoding="utf-8") as f:
        json.dump(new_state, f, ensure_ascii=False, indent=2)

    total_new = sum(len(v) for v in new_items.values())
    summary = {
        "run_time": run_time_str,
        "active_sheets": [s["name"] for s in sheets_cfg],
        "is_first_run": is_first_run,
        "total_new": total_new,
        "new_counts": {k: len(v) for k, v in new_items.items()},
        "new_items": new_items,
        "total_profiles": len(profiles),
        "counts": new_state["counts"],
        "outputs": {
            "dashboard": DASHBOARD_PATH,
            "encrypted_site": SITE_HTML_PATH if site_built else None,
            "csv": CSV_PATH,
            "report": REPORT_PATH,
            "state": STATE_PATH,
        },
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
