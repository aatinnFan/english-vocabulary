# -*- coding: utf-8 -*-
"""
英文單字朗讀學習系統 - 後端伺服器
Flask API Server for Vocabulary Learning App
支援：公司 Proxy 環境 / 家用直連環境（自動偵測）
"""

import os
import sys
import json
import urllib.request
import urllib.parse
import time
import threading
import webbrowser
from flask import Flask, request, jsonify, send_from_directory
import openpyxl
from openpyxl import load_workbook, Workbook
from datetime import datetime

# ─────────────────────────────────────────
# 路徑自適應（支援 PyInstaller EXE）
# ─────────────────────────────────────────

def get_base_dir():
    """
    EXE 模式：資料放在 EXE 同目錄（使用者可存取、可讀寫）
    開發模式：資料放在 server.py 所在目錄
    """
    if getattr(sys, 'frozen', False):
        # PyInstaller EXE 執行時，sys.executable 是 EXE 路徑
        return os.path.dirname(sys.executable)
    else:
        return os.path.dirname(os.path.abspath(__file__))

def get_static_dir():
    """
    靜態檔案目錄（index.html）：
    EXE 模式：從 PyInstaller 的暫存解壓目錄讀取
    開發模式：同 server.py 目錄
    """
    if getattr(sys, 'frozen', False):
        return sys._MEIPASS
    else:
        return os.path.dirname(os.path.abspath(__file__))

BASE_DIR   = get_base_dir()
STATIC_DIR = get_static_dir()
EXCEL_PATH   = os.path.join(BASE_DIR, 'Vocabulary.xlsx')
HISTORY_PATH = os.path.join(BASE_DIR, 'history.json')

app = Flask(__name__, static_folder=STATIC_DIR)

# ─────────────────────────────────────────
# 翻譯工具（自動偵測 Proxy）
# ─────────────────────────────────────────

COMPANY_PROXY = 'http://t1wsg.wneweb.com.tw:8080'

def translate_word(word):
    """
    翻譯英文 -> 繁體中文
    策略：先嘗試公司 Proxy，失敗則直連，再失敗回傳空字串
    """
    encoded = urllib.parse.quote(word)
    url = (
        "https://translate.googleapis.com/translate_a/single"
        f"?client=gtx&sl=en&tl=zh-TW&dt=t&q={encoded}"
    )
    headers = {"User-Agent": "Mozilla/5.0"}

    def _try(opener):
        req = urllib.request.Request(url, headers=headers)
        with opener.open(req, timeout=8) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            return data[0][0][0]

    # 1. 嘗試 Proxy
    try:
        proxy_opener = urllib.request.build_opener(
            urllib.request.ProxyHandler({'http': COMPANY_PROXY, 'https': COMPANY_PROXY})
        )
        return _try(proxy_opener)
    except Exception:
        pass

    # 2. 直連
    try:
        direct_opener = urllib.request.build_opener(
            urllib.request.ProxyHandler({})   # 強制無 Proxy
        )
        return _try(direct_opener)
    except Exception as e:
        print(f"[翻譯失敗] {word}: {e}")
        return ""

# ─────────────────────────────────────────
# Excel 工具
# ─────────────────────────────────────────

def detect_excel_format(ws):
    """自動偵測欄位格式：舊格式(日期|英文|中文) 或 新格式(英文|中文|發音|日期)"""
    import datetime as dt
    for row in ws.iter_rows(min_row=2, max_row=3, values_only=True):
        if not row or not any(row):
            continue
        if isinstance(row[0], (dt.datetime, dt.date)):
            return {"col_word": 1, "col_chinese": 2, "col_accent": -1, "col_date": 0, "fmt": "old"}
        if isinstance(row[0], str) and row[0].strip():
            return {"col_word": 0, "col_chinese": 1, "col_accent": 2, "col_date": 3, "fmt": "new"}
    return {"col_word": 0, "col_chinese": 1, "col_accent": 2, "col_date": 3, "fmt": "new"}

def ensure_excel():
    if not os.path.exists(EXCEL_PATH):
        wb = Workbook()
        ws = wb.active
        ws.title = "Vocabulary"
        ws.append(["英文單字", "中文意思", "發音類型", "加入日期"])
        wb.save(EXCEL_PATH)
    return True

def load_all_words():
    ensure_excel()
    wb = load_workbook(EXCEL_PATH)
    ws = wb.active
    fmt = detect_excel_format(ws)
    words = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row:
            continue
        cw, cc, ca, cd = fmt["col_word"], fmt["col_chinese"], fmt["col_accent"], fmt["col_date"]
        word_val = row[cw] if len(row) > cw else None
        if not word_val:
            continue
        word_str = str(word_val).strip()
        if not word_str:
            continue
        chinese_val = row[cc] if len(row) > cc else None
        accent_val  = row[ca] if ca >= 0 and len(row) > ca else None
        date_val    = row[cd] if cd >= 0 and len(row) > cd else None
        if hasattr(date_val, 'strftime'):
            date_str = date_val.strftime("%Y-%m-%d")
        else:
            date_str = str(date_val).strip() if date_val else ""
        words.append({
            "word":    word_str,
            "chinese": str(chinese_val).strip() if chinese_val else "",
            "accent":  str(accent_val).strip()  if accent_val  else "en-US",
            "date":    date_str
        })
    return words

def word_exists(word):
    return any(w["word"].lower() == word.lower() for w in load_all_words())

def save_word_to_excel(word, chinese, accent="en-US"):
    ensure_excel()
    if word_exists(word):
        return False, "already_exists"
    wb = load_workbook(EXCEL_PATH)
    ws = wb.active
    fmt = detect_excel_format(ws)
    today = datetime.now().strftime("%Y-%m-%d")
    if fmt["fmt"] == "old":
        ws.append([today, word, chinese])
    else:
        ws.append([word, chinese, accent, today])
    wb.save(EXCEL_PATH)
    return True, "ok"

def update_chinese_in_excel(word, chinese):
    ensure_excel()
    wb = load_workbook(EXCEL_PATH)
    ws = wb.active
    fmt = detect_excel_format(ws)
    cw, cc = fmt["col_word"], fmt["col_chinese"]
    for row in ws.iter_rows(min_row=2):
        wv = row[cw].value if len(row) > cw else None
        if wv and str(wv).strip().lower() == word.lower():
            row[cc].value = chinese
            wb.save(EXCEL_PATH)
            return True
    return False

# ─────────────────────────────────────────
# API Routes
# ─────────────────────────────────────────

@app.route("/")
def index():
    return send_from_directory(STATIC_DIR, 'index.html')

@app.route("/api/words", methods=["GET"])
def get_words():
    return jsonify({"ok": True, "words": load_all_words()})

@app.route("/api/translate", methods=["POST"])
def api_translate():
    data   = request.json or {}
    word   = (data.get("word") or "").strip()
    accent = data.get("accent", "en-US")
    if not word:
        return jsonify({"ok": False, "error": "no_word"})
    for w in load_all_words():
        if w["word"].lower() == word.lower():
            return jsonify({"ok": True, "word": w["word"], "chinese": w["chinese"], "new": False})
    chinese = translate_word(word)
    save_word_to_excel(word, chinese, accent)
    return jsonify({"ok": True, "word": word, "chinese": chinese, "new": True})

@app.route("/api/import_excel", methods=["POST"])
def import_excel():
    if "file" not in request.files:
        return jsonify({"ok": False, "error": "no_file"})
    f = request.files["file"]
    tmp_path = os.path.join(BASE_DIR, '_tmp_import.xlsx')
    f.save(tmp_path)
    try:
        wb_src = load_workbook(tmp_path)
        ws_src = wb_src.active
        added, skipped = [], []
        today = datetime.now().strftime("%Y-%m-%d")
        for row in ws_src.iter_rows(min_row=2, values_only=True):
            if not row[0]:
                continue
            word    = str(row[0]).strip()
            chinese = str(row[1]).strip() if len(row) > 1 and row[1] else ""
            accent  = str(row[2]).strip() if len(row) > 2 and row[2] else "en-US"
            if word_exists(word):
                skipped.append(word)
                continue
            if not chinese:
                chinese = translate_word(word)
                time.sleep(0.3)
            ok, _ = save_word_to_excel(word, chinese, accent)
            if ok:
                added.append({"word": word, "chinese": chinese, "accent": accent})
        os.remove(tmp_path)
        return jsonify({"ok": True, "added": len(added), "skipped": len(skipped), "words": added})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)})

@app.route("/api/update_chinese", methods=["POST"])
def api_update_chinese():
    data    = request.json or {}
    word    = (data.get("word") or "").strip()
    chinese = (data.get("chinese") or "").strip()
    if not word:
        return jsonify({"ok": False, "error": "no_word"})
    return jsonify({"ok": update_chinese_in_excel(word, chinese)})

@app.route("/api/history", methods=["GET"])
def api_history():
    """從 Vocabulary.xlsx 按加入日期分組，降冪排列"""
    words = load_all_words()
    date_map = {}
    for w in words:
        d = w["date"] or "未知日期"
        date_map.setdefault(d, []).append(w)
    sorted_dates = sorted(date_map.keys(), reverse=True)
    history = [{"date": d, "words": date_map[d]} for d in sorted_dates]
    return jsonify({"ok": True, "history": history})

@app.route("/api/delete_word", methods=["POST"])
def api_delete_word():
    data = request.json or {}
    word = (data.get("word") or "").strip()
    if not word:
        return jsonify({"ok": False})
    ensure_excel()
    wb = load_workbook(EXCEL_PATH)
    ws = wb.active
    fmt = detect_excel_format(ws)
    cw = fmt["col_word"]
    for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
        wv = row[cw].value if len(row) > cw else None
        if wv and str(wv).strip().lower() == word.lower():
            ws.delete_rows(i)
            wb.save(EXCEL_PATH)
            return jsonify({"ok": True})
    return jsonify({"ok": False, "error": "not_found"})

@app.route("/api/fill_translations", methods=["POST"])
def api_fill_translations():
    words   = load_all_words()
    missing = [w for w in words if not w["chinese"]]
    filled  = []
    for w in missing:
        chinese = translate_word(w["word"])
        if chinese:
            update_chinese_in_excel(w["word"], chinese)
            filled.append({"word": w["word"], "chinese": chinese})
            time.sleep(0.3)
    all_words = load_all_words()
    return jsonify({"ok": True, "filled": len(filled), "words": filled, "all_words": all_words})

@app.route("/api/delete_history_date", methods=["POST"])
def api_delete_history_date():
    data     = request.json or {}
    date_str = (data.get("date") or "").strip()
    if not date_str:
        return jsonify({"ok": False, "error": "no_date"})
    ensure_excel()
    wb  = load_workbook(EXCEL_PATH)
    ws  = wb.active
    fmt = detect_excel_format(ws)
    cd  = fmt["col_date"]
    rows_to_delete = []
    for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
        date_val = row[cd].value if cd >= 0 and len(row) > cd else None
        if hasattr(date_val, 'strftime'):
            row_date = date_val.strftime("%Y-%m-%d")
        else:
            row_date = str(date_val).strip() if date_val else ""
        if row_date == date_str:
            rows_to_delete.append(i)
    if not rows_to_delete:
        return jsonify({"ok": False, "error": "not_found"})
    for i in reversed(rows_to_delete):
        ws.delete_rows(i)
    wb.save(EXCEL_PATH)
    return jsonify({"ok": True, "deleted": date_str, "count": len(rows_to_delete)})

# ─────────────────────────────────────────
# 啟動
# ─────────────────────────────────────────

PORT = 5678

def open_browser():
    time.sleep(1.5)
    webbrowser.open(f"http://localhost:{PORT}")

if __name__ == "__main__":
    ensure_excel()
    print("=" * 50)
    print("  英文單字朗讀學習系統")
    print(f"  資料目錄: {BASE_DIR}")
    print(f"  請用瀏覽器開啟: http://localhost:{PORT}")
    print("=" * 50)
    # 自動開瀏覽器（背景執行）
    t = threading.Thread(target=open_browser, daemon=True)
    t.start()
    app.run(host="0.0.0.0", port=PORT, debug=False, use_reloader=False)
