# -*- coding: utf-8 -*-
"""
本地数据脱敏工具 —— 服务端

只监听 127.0.0.1（本机回环），数据不出机器、不联网上传、不经过大模型。
"""
import uuid
from pathlib import Path

from flask import Flask, jsonify, request, send_file, render_template

from masker import AUTO_RULE_MAP, guess_type, is_sensitive_sheet, read_workbook, write_workbook

BASE_DIR = Path(__file__).resolve().parent
TMP_DIR = BASE_DIR / "tmp"
TMP_DIR.mkdir(exist_ok=True)

# 内存里存 file_id -> 原始文件路径 / sheet 数据（只在本机内存与磁盘，不外传）
SESSIONS = {}

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024  # 最大 100MB
app.config["TEMPLATES_AUTO_RELOAD"] = True  # 改前端模板后无需重启服务
app.jinja_env.auto_reload = True

ALLOWED_SUFFIX = {".xlsx", ".xls", ".csv"}


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload():
    file = request.files.get("file")
    if file is None or file.filename == "":
        return jsonify({"error": "请先选择文件"}), 400

    suffix = Path(file.filename).suffix.lower()
    if suffix not in ALLOWED_SUFFIX:
        return jsonify({"error": f"不支持的格式 {suffix}，仅支持 xlsx / xls / csv"}), 400

    file_id = uuid.uuid4().hex[:12]
    saved_path = TMP_DIR / f"{file_id}_origin{suffix}"
    file.save(saved_path)

    try:
        sheets = read_workbook(saved_path)
    except Exception as e:
        saved_path.unlink(missing_ok=True)
        return jsonify({"error": f"读取文件失败：{e}"}), 400

    SESSIONS[file_id] = {"path": saved_path, "sheets": sheets, "orig_name": file.filename}

    columns = []
    sensitive_sheets = []
    for sheet_name, header, rows in sheets:
        # 工作表名含密码/账号等字眼 -> 标记为敏感工作表，前端弹提醒
        if is_sensitive_sheet(sheet_name):
            nonempty = sum(1 for r in rows for v in r.values()
                           if v is not None and str(v).strip() != "")
            sensitive_sheets.append({"name": sheet_name, "nonempty_cells": nonempty})
        for col in header:
            col_str = str(col)
            # 无表头工作表用的占位列名不展示给用户
            if col_str == "" or (col_str.startswith("__col") and col_str.endswith("__")):
                continue
            # 每列取前 3 个非空样本值做预览
            samples = []
            for row in rows[:30]:
                v = row.get(col)
                if v is not None and str(v).strip() != "":
                    samples.append(str(v)[:20])
                if len(samples) >= 3:
                    break
            columns.append({
                "sheet": sheet_name,
                "column": col_str,
                "type": guess_type(col_str),
                "samples": samples,
            })

    return jsonify({"file_id": file_id, "filename": file.filename, "columns": columns,
                    "row_counts": {s[0]: len(s[2]) for s in sheets},
                    "sensitive_sheets": sensitive_sheets})


@app.route("/process", methods=["POST"])
def process():
    data = request.get_json(force=True)
    file_id = data.get("file_id", "")
    if file_id not in SESSIONS:
        return jsonify({"error": "会话过期，请重新上传文件"}), 400

    session = SESSIONS[file_id]
    origin_path = session["path"]

    # {sheet名|列名: rule}，auto 按列名类型展开成实际规则
    column_rules = {}
    for item in data.get("columns", []):
        rule = item.get("rule")
        if rule == "auto":
            rule = AUTO_RULE_MAP.get(guess_type(item["column"]), "xxx")
        if rule and rule != "keep":
            column_rules[(item["sheet"], item["column"])] = rule

    if not column_rules and not data.get("whole_sheets"):
        return jsonify({"error": "没有选择任何要脱敏的列或工作表"}), 400

    out_suffix = origin_path.suffix.lower()
    out_path = TMP_DIR / f"{file_id}_masked{out_suffix}"
    try:
        write_workbook(out_path, session["sheets"], column_rules,
                       whole_sheets=data.get("whole_sheets", []))
    except Exception as e:
        return jsonify({"error": f"生成文件失败：{e}"}), 500

    out_name = Path(data.get("filename") or origin_path.name).stem + "_脱敏" + out_suffix
    return jsonify({"download_url": f"/download/{file_id}", "filename": out_name})


@app.route("/download/<file_id>")
def download(file_id):
    session = SESSIONS.get(file_id)
    if session is None:
        return jsonify({"error": "文件不存在或会话过期"}), 404
    masked = TMP_DIR / f"{file_id}_masked{session['path'].suffix.lower()}"
    if not masked.exists():
        return jsonify({"error": "请先生成脱敏文件"}), 404
    # 文件名 = 上传时的原文件名 + 脱敏后缀
    name = Path(session["orig_name"]).stem + "_脱敏" + masked.suffix
    return send_file(masked, as_attachment=True, download_name=name)


if __name__ == "__main__":
    # 127.0.0.1 = 仅本机可访问，局域网其他设备连不上，保证数据不出机器
    print("\n  本地数据脱敏工具已启动：浏览器打开 http://127.0.0.1:5678\n  按 Ctrl+C 停止\n")
    app.run(host="127.0.0.1", port=5678, debug=False)
