# -*- coding: utf-8 -*-
"""Lưu text OCR từ PowerToys/AutoHotkey vào current_record.json.

Script này có 3 lệnh:
    save    Lưu clipboard OCR vào một field trong JSON
    clear   Xóa bộ nhớ đệm JSON
    commit  Gọi ocr_commit_daily.py để nhập file hàng ngày qua rule engine cũ
"""

from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
from datetime import datetime
from pathlib import Path
from typing import Dict

for stream in (sys.stdout, sys.stderr):
    if hasattr(stream, "reconfigure"):
        stream.reconfigure(encoding="utf-8", errors="replace")

WORK_DIR = Path(__file__).resolve().parent
DATA_FILE = WORK_DIR / "current_record.json"
COMMIT_SCRIPT = WORK_DIR / "ocr_commit_daily.py"
RESULT_FILE = WORK_DIR / "last_commit_result.txt"

FIELD_LABELS: Dict[str, str] = {
    # Nhóm dùng chung / phiếu cân
    "ngay_can": "Ngày cân / Ngày đóng",
    "ngay_dong": "Ngày đóng",
    "so_container": "Số container",
    "so_tan": "Số tấn",
    "loai_hang": "Loại hàng",
    "noi_dong": "Nơi đóng",
    "ben_ban": "Bên bán",
    # Nhóm Bill / bảng vận chuyển
    "so_bill": "Số Bill",
    "so_chi": "Số chì/Seal",
    "ten_tau": "Tên tàu",
    "so_chuyen": "Số chuyến",
    "ngay_chay": "Ngày chạy",
    "vt_bien": "VT biển",
    # Nhóm khoản chi
    "ngay_thang": "Ngày tháng khoản chi",
    "so_hd": "Số HĐ",
    "gia_vat_lieu": "Giá vật liệu",
    "don_gia": "Đơn giá",
    "thanh_tien": "Thành tiền",
    "vat": "VAT",
    "tong_tien": "Tổng tiền",
    # Tùy chọn
    "sqt_pm": "SQT PM",
    "loai_chung_tu": "Loại chứng từ",
}


def load_json() -> dict:
    if not DATA_FILE.exists():
        return {"fields": {}, "updated_at": None}
    try:
        data = json.loads(DATA_FILE.read_text(encoding="utf-8-sig"))
        if not isinstance(data, dict):
            return {"fields": {}, "updated_at": None}
        data.setdefault("fields", {})
        return data
    except json.JSONDecodeError:
        return {"fields": {}, "updated_at": None}


def save_json(data: dict) -> None:
    WORK_DIR.mkdir(parents=True, exist_ok=True)
    data["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    DATA_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def clean_text(field: str, text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n").strip()
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    text = " ".join(lines)
    text = re.sub(r"\s+", " ", text).strip()

    if field == "so_container":
        match = re.search(r"[A-Za-z]{4}\s*\d{7}", text)
        text = match.group(0) if match else text
        text = re.sub(r"[^A-Za-z0-9]", "", text).upper()

    return text


def action_save(field: str, text_file: str) -> int:
    if field not in FIELD_LABELS:
        print(f"Field không hợp lệ: {field}")
        return 1

    input_path = Path(text_file)
    if not input_path.exists():
        print(f"Không thấy file text OCR: {input_path}")
        return 1

    raw_text = input_path.read_text(encoding="utf-8-sig")
    value = clean_text(field, raw_text)
    if not value:
        print("Text OCR rỗng, không lưu.")
        return 1

    data = load_json()
    fields = data.setdefault("fields", {})
    fields[field] = value
    save_json(data)
    print(f"Đã lưu {FIELD_LABELS[field]} = {value}")
    return 0


def action_clear() -> int:
    empty_data = {
        "fields": {},
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    DATA_FILE.write_text(json.dumps(empty_data, ensure_ascii=False, indent=2), encoding="utf-8")
    print("Đã xóa bộ nhớ đệm JSON.")
    return 0


def action_commit() -> int:
    data = load_json()
    fields = data.get("fields", {})
    if not fields:
        RESULT_FILE.write_text("JSON đang trống, chưa có dữ liệu để nhập.\n", encoding="utf-8")
        print("JSON đang trống, chưa có dữ liệu để nhập.")
        return 1
    if not COMMIT_SCRIPT.exists():
        message = f"Chưa thấy script nhập file hàng ngày: {COMMIT_SCRIPT}"
        RESULT_FILE.write_text(message + "\n", encoding="utf-8")
        print(message)
        return 1

    result = subprocess.run(
        [sys.executable, str(COMMIT_SCRIPT), str(DATA_FILE)],
        cwd=str(WORK_DIR),
    )

    # Chỉ xóa JSON khi adapter báo thành công/an toàn. Nếu lỗi hoặc thiếu dữ
    # liệu bắt buộc, giữ nguyên JSON để người dùng OCR bổ sung rồi nhập lại.
    if result.returncode == 0:
        action_clear()
        return 0

    print("Nhập file hàng ngày chưa thành công hoàn toàn, giữ nguyên JSON để kiểm tra/bổ sung.")
    return result.returncode


def main() -> None:
    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="action", required=True)

    p_save = sub.add_parser("save")
    p_save.add_argument("--field", required=True)
    p_save.add_argument("--text-file", required=True)

    sub.add_parser("clear")
    sub.add_parser("commit")

    args = parser.parse_args()
    if args.action == "save":
        raise SystemExit(action_save(args.field, args.text_file))
    if args.action == "clear":
        raise SystemExit(action_clear())
    if args.action == "commit":
        raise SystemExit(action_commit())


if __name__ == "__main__":
    main()
