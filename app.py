#!/usr/bin/env python3
"""
Santa 小遊戲抽獎前端介面 (Flask)。
啟動後開啟瀏覽器 http://127.0.0.1:5000 即可操作抽獎、錄影並匯出 .xlsx 中獎名單。
"""

from datetime import datetime
from io import BytesIO
import os
from flask import Flask, jsonify, render_template, send_file
from lottery_core import draw_winners, export_winners_xlsx, load_participants

app = Flask(__name__)

WINNER_COUNT = 30
PRIMARY_DATA_FILE = "merged_participants.xlsx"
FALLBACK_DATA_FILE = "sample_participants.xlsx"

# 儲存最近一次開獎結果供匯出使用
LAST_DRAW = None


def resolve_data_file():
    if os.path.exists(PRIMARY_DATA_FILE):
        return PRIMARY_DATA_FILE
    if os.path.exists(FALLBACK_DATA_FILE):
        return FALLBACK_DATA_FILE
    raise FileNotFoundError(
        f"找不到 {PRIMARY_DATA_FILE} 或 {FALLBACK_DATA_FILE}，請先執行 merge_tables.py"
    )


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/participants", methods=["GET"])
def api_participants():
    data_file = resolve_data_file()
    participants = load_participants(data_file)
    total_weight = round(sum(p["weight"] for p in participants), 1)
    total_games = sum(p["games_completed"] for p in participants)

    return jsonify({
        "data_source": data_file,
        "total_participants": len(participants),
        "winner_count": min(WINNER_COUNT, len(participants)),
        "total_weight": total_weight,
        "total_games": total_games,
        "participants": participants,
    })


@app.route("/api/draw", methods=["POST"])
def api_draw():
    global LAST_DRAW
    data_file = resolve_data_file()
    participants = load_participants(data_file)

    seed, winners = draw_winners(participants, count=WINNER_COUNT)
    drawn_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    LAST_DRAW = {
        "seed": seed,
        "drawn_at": drawn_at,
        "total_participants": len(participants),
        "winners": winners,
    }

    return jsonify({
        "seed": str(seed),
        "drawn_at": drawn_at,
        "total_participants": len(participants),
        "winner_count": len(winners),
        "winners": winners,
    })


@app.route("/api/reset", methods=["POST"])
def api_reset():
    global LAST_DRAW
    LAST_DRAW = None
    return jsonify({"status": "ok"})


@app.route("/api/export", methods=["GET"])
def api_export():
    if not LAST_DRAW:
        return jsonify({"error": "尚未進行抽獎，無法匯出名單"}), 400

    buf = BytesIO()
    export_winners_xlsx(
        winners=LAST_DRAW["winners"],
        output_target=buf,
        seed=LAST_DRAW["seed"],
        drawn_at=LAST_DRAW["drawn_at"],
        total_participants=LAST_DRAW["total_participants"],
    )
    buf.seek(0)

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"winners_{ts}.xlsx"
    try:
        return send_file(
            buf,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=filename,
        )
    except TypeError:
        return send_file(
            buf,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            attachment_filename=filename,
        )


if __name__ == "__main__":
    print("啟動 Santa 抽獎系統：請於瀏覽器開啟 http://127.0.0.1:5000")
    app.run(host="127.0.0.1", port=5000, debug=False)
