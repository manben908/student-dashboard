#!/usr/bin/env python3
"""
Manage tracked Google Sheets in sheets_config.json:
  python3 manage_sheets.py list
  python3 manage_sheets.py add --id <DRIVE_ID_OR_URL> --name "<名稱>" [--label "<說明>"] [--color "#7c3aed"]
  python3 manage_sheets.py remove <KEY_OR_NAME>          # permanently remove from config
  python3 manage_sheets.py disable <KEY_OR_NAME>         # temporarily pause tracking
  python3 manage_sheets.py enable <KEY_OR_NAME>          # resume tracking
"""

import argparse
import json
import os
import re
import sys

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CONFIG_PATH = os.path.join(BASE_DIR, "sheets_config.json")
EXPORTS_DIR = os.path.join(BASE_DIR, "exports")

PALETTE = [
    "#7c3aed",
    "#2563eb",
    "#db2777",
    "#0d9488",
    "#ea580c",
    "#4338ca",
    "#16a34a",
    "#ca8a04",
]


def load_config():
    if not os.path.exists(CONFIG_PATH):
        return {"sheets": []}
    with open(CONFIG_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


def save_config(cfg):
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
        f.write("\n")


def extract_file_id(raw):
    s = raw.strip()
    m = re.search(r"/d/([a-zA-Z0-9_-]+)", s)
    if m:
        return m.group(1)
    m2 = re.search(r"[?&]id=([a-zA-Z0-9_-]+)", s)
    if m2:
        return m2.group(1)
    return s


def sanitize_key(name):
    k = re.sub(r'[\\/:*?"<>|\s]+', "_", name.strip())
    return k.strip("_") or "sheet"


def find_sheet(cfg, query):
    q = query.strip()
    for idx, s in enumerate(cfg["sheets"]):
        if s["key"] == q or s["name"] == q or s["file_id"] == q:
            return idx, s
    return None, None


def cmd_list(args):
    cfg = load_config()
    if not cfg["sheets"]:
        print("目前沒有追蹤任何試算表。")
        return
    print(f"{'狀態':<6} {'Key':<22} {'名稱':<22} {'分析模式':<12} {'File ID'}")
    print("-" * 105)
    for s in cfg["sheets"]:
        st = "啟用" if s.get("enabled", True) else "停用"
        print(f"{st:<6} {s['key']:<22} {s['name']:<22} {s.get('parser','generic'):<12} {s['file_id']}")


def cmd_add(args):
    cfg = load_config()
    fid = extract_file_id(args.id)
    name = args.name.strip()
    key = sanitize_key(args.key or name)

    for s in cfg["sheets"]:
        if s["file_id"] == fid:
            print(f"此 File ID 已存在（{s['name']} / key={s['key']}）。如需重新啟用請使用 enable。", file=sys.stderr)
            sys.exit(1)
        if s["key"] == key:
            print(f"Key '{key}' 已存在，請使用 --key 指定不同識別名稱。", file=sys.stderr)
            sys.exit(1)

    used_colors = {s.get("color") for s in cfg["sheets"]}
    color = args.color or next((c for c in PALETTE if c not in used_colors), PALETTE[len(cfg["sheets"]) % len(PALETTE)])

    entry = {
        "key": key,
        "name": name,
        "label": (args.label or name).strip(),
        "file_id": fid,
        "parser": args.parser or "generic",
        "color": color,
        "enabled": True,
    }
    cfg["sheets"].append(entry)
    save_config(cfg)
    print(f"已新增追蹤試算表：{entry['name']} (key={entry['key']}, id={entry['file_id']}, parser={entry['parser']})")


def cmd_remove(args):
    cfg = load_config()
    idx, s = find_sheet(cfg, args.target)
    if s is None:
        print(f"找不到試算表：{args.target}", file=sys.stderr)
        sys.exit(1)
    cfg["sheets"].pop(idx)
    save_config(cfg)
    xlsx_path = os.path.join(EXPORTS_DIR, f"{s['key']}.xlsx")
    if args.delete_export and os.path.exists(xlsx_path):
        os.remove(xlsx_path)
    print(f"已從追蹤清單刪除：{s['name']} (key={s['key']})")


def cmd_toggle(args, enabled):
    cfg = load_config()
    idx, s = find_sheet(cfg, args.target)
    if s is None:
        print(f"找不到試算表：{args.target}", file=sys.stderr)
        sys.exit(1)
    cfg["sheets"][idx]["enabled"] = enabled
    save_config(cfg)
    action = "啟用" if enabled else "停用"
    print(f"已{action}追蹤：{s['name']} (key={s['key']})")


def main():
    p = argparse.ArgumentParser(description="管理追蹤的學生 Google Sheets 清單")
    sub = p.add_subparsers(dest="cmd", required=True)

    sub.add_parser("list", help="列出目前所有追蹤的試算表")

    p_add = sub.add_parser("add", help="新增要追蹤的 Google Sheet")
    p_add.add_argument("--id", required=True, help="Google Sheet 網址或 File ID")
    p_add.add_argument("--name", required=True, help="試算表顯示名稱")
    p_add.add_argument("--key", help="唯一識別鍵（預設自動由名稱產生）")
    p_add.add_argument("--label", help="說明標題（預設同名稱）")
    p_add.add_argument("--color", help="主題色 HEX（例如 #7c3aed）")
    p_add.add_argument("--parser", default="generic", choices=["generic", "typing_cn", "timss", "bonus_2627", "game_scores", "p3_wind"], help="解析模式（新增一般表格用 generic 即可）")

    p_rm = sub.add_parser("remove", help="永久移除某份試算表")
    p_rm.add_argument("target", help="試算表 key、名稱或 File ID")
    p_rm.add_argument("--delete-export", action="store_true", help="同時刪除本地匯出快取 .xlsx")

    p_dis = sub.add_parser("disable", help="暫時停用追蹤（保留設定）")
    p_dis.add_argument("target", help="試算表 key、名稱或 File ID")

    p_en = sub.add_parser("enable", help="重新啟用追蹤")
    p_en.add_argument("target", help="試算表 key、名稱或 File ID")

    args = p.parse_args()
    if args.cmd == "list":
        cmd_list(args)
    elif args.cmd == "add":
        cmd_add(args)
    elif args.cmd == "remove":
        cmd_remove(args)
    elif args.cmd == "disable":
        cmd_toggle(args, False)
    elif args.cmd == "enable":
        cmd_toggle(args, True)


if __name__ == "__main__":
    main()
