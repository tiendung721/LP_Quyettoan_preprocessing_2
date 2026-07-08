# -*- coding: utf-8 -*-
"""Nhập dữ liệu OCR JSON vào file quyết toán hàng ngày qua rule engine cũ.

Luồng đúng:
    current_record.json -> workbook output tạm (sheet Du_Lieu_Boc_Tach)
    -> DailyImportService.analyze() -> DailyImportService.commit()

Script này KHÔNG ghi thẳng vào file hàng ngày. Nó chỉ đóng vai trò adapter
chuyển dữ liệu từ PowerToys/AutoHotkey sang format output cũ để kế thừa toàn bộ
logic match/chờ/xung đột/chống trùng trong app.daily_import.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

for stream in (sys.stdout, sys.stderr):
    if hasattr(stream, "reconfigure"):
        stream.reconfigure(encoding="utf-8", errors="replace")

from openpyxl import Workbook

# Cho phép chạy script trực tiếp từ thư mục scripts.
PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from app.config import AppConfig, DEFAULT_CONFIG_PATH, get_default_settings  # noqa: E402
from app.daily_import import (  # noqa: E402
    DailyImportError,
    DailyImportService,
    OUTPUT_HEADERS,
    STATE_COMPLETED,
    STATE_CONFLICT,
    STATE_IGNORED,
    STATE_MISSING,
    STATE_NEEDS_BILL,
    STATE_READY,
    STATE_WAITING_BILL,
    STATE_WAITING_SCALE,
    normalize_container,
)
from app.database import Database  # noqa: E402
from app.logger_setup import setup_logger  # noqa: E402

SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_JSON_FILE = SCRIPT_DIR / "current_record.json"
DEFAULT_SETTINGS_FILE = SCRIPT_DIR / "ocr_settings.json"
DEFAULT_RESULT_FILE = SCRIPT_DIR / "last_commit_result.txt"
TEMP_DIR = SCRIPT_DIR / "temp"

SAFE_PENDING_STATES = {
    STATE_WAITING_BILL,
    STATE_WAITING_SCALE,
    STATE_NEEDS_BILL,
    STATE_CONFLICT,
}

# Các field AutoHotkey có thể lưu. Cho phép nhiều tên khác nhau để sau này
# đổi nhãn trong menu AHK không phải sửa rule engine.
FIELD_ALIASES: Dict[str, List[str]] = {
    "container": ["so_container", "container", "cont", "so_cont"],
    "close_date": ["ngay_dong", "ngay_can", "ngay", "ngay_thang"],
    "scale_date": ["ngay_can", "ngay_dong", "ngay"],
    "expense_date": ["ngay_chi", "ngay_thang", "ngay", "ngay_hd"],
    "tons": ["so_tan", "trong_luong", "khoi_luong"],
    "cargo": ["loai_hang", "hang_hoa", "mat_hang"],
    "place": ["noi_dong", "ben_ban", "dia_diem_dong", "nha_may"],
    "seller": ["ben_ban"],
    "vessel": ["ten_tau", "tau", "vessel"],
    "voyage": ["so_chuyen", "chuyen", "voyage", "voy", "voy_no", "so_voy"],
    "sail_date": ["ngay_chay", "ngay_tau_chay", "ngay_etd", "etd"],
    "carrier": ["vt_bien", "van_chuyen_bien", "hang_tau", "carrier"],
    "bill_no": ["so_bill", "bill_no", "bill", "so_bl", "bl_no"],
    "seal": ["so_chi", "so_chi_seal", "seal", "so_seal", "chi_seal"],
    "invoice_no": ["so_hd", "so_hoa_don", "hoa_don", "invoice_no"],
    "material_price": ["gia_vat_lieu", "gia_vl", "gia"],
    "unit_price": ["don_gia", "unit_price"],
    "amount": ["thanh_tien", "amount", "tien_hang"],
    "vat": ["vat", "tien_vat", "thue"],
    "total": ["tong_tien", "total", "cong_tien", "tong_cong"],
    "preferred_sqt": ["sqt_pm", "sqt", "so_qt"],
    "doc_type": ["loai_chung_tu", "document_type", "doc_type"],
}

LABEL_PREFIX_PATTERNS = [
    r"^\s*ng[aà]y\s*(c[aâ]n|[dđ][oó]ng|ch[aạ]y|th[aá]ng|h[oó]a\s*[dđ][oơ]n)?\s*[:\-]?\s*",
    r"^\s*s[oố]\s*(container|cont|bill|b/l|bl|seal|ch[iì]|h[dđ]|h[oó]a\s*[dđ][oơ]n)\s*[:\-]?\s*",
    r"^\s*(container|cont|bill|b/l|bl|seal|invoice|vessel|voyage|voy|carrier)\s*[:\-]\s*",
    r"^\s*(lo[aạ]i\s*h[aà]ng|h[aà]ng\s*h[oó]a|m[aặ]t\s*h[aà]ng)\s*[:\-]?\s*",
    r"^\s*(s[oố]\s*t[aấ]n|tr[oọ]ng\s*l[uư][oợ]ng|kh[oố]i\s*l[uư][oợ]ng)\s*[:\-]?\s*",
    r"^\s*(n[oơ]i\s*[dđ][oó]ng|b[eê]n\s*b[aá]n|t[eê]n\s*t[aà]u|s[oố]\s*chuy[eế]n|chuy[eế]n|vt\s*bi[eể]n)\s*[:\-]?\s*",
    r"^\s*(gi[aá]\s*v[aậ]t\s*li[eệ]u|[dđ][oơ]n\s*gi[aá]|th[aà]nh\s*ti[eề]n|vat|t[oổ]ng\s*ti[eề]n)\s*[:\-]?\s*",
]


def _read_json(path: Path) -> Dict[str, Any]:
    if not path.exists():
        raise DailyImportError(f"Không tìm thấy file JSON OCR: {path}")
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as exc:
        raise DailyImportError(f"File JSON OCR bị lỗi định dạng: {exc}") from exc


def _load_script_settings(path: Path) -> Dict[str, Any]:
    if not path.exists():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
        return data if isinstance(data, dict) else {}
    except json.JSONDecodeError:
        return {}


def _write_result(text: str, path: Path = DEFAULT_RESULT_FILE) -> None:
    path.write_text(text.strip() + "\n", encoding="utf-8")


def _collapse_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\r\n", "\n").replace("\r", "\n")
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    text = " ".join(lines)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def _strip_label(value: Any) -> str:
    text = _collapse_text(value)
    for pattern in LABEL_PREFIX_PATTERNS:
        text = re.sub(pattern, "", text, flags=re.IGNORECASE)
    return text.strip(" :;-\t")


def _pick(fields: Dict[str, Any], logical_name: str) -> str:
    for key in FIELD_ALIASES.get(logical_name, [logical_name]):
        if key in fields and fields.get(key) not in (None, ""):
            return _strip_label(fields.get(key))
    return ""


def _first_date_text(value: Any) -> str:
    text = _strip_label(value)
    match = re.search(r"\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b", text)
    if match:
        return match.group(0)
    match = re.search(r"\b\d{4}[/-]\d{1,2}[/-]\d{1,2}\b", text)
    if match:
        return match.group(0)
    return text


def _first_container(value: Any) -> str:
    text = _strip_label(value).upper()
    match = re.search(r"[A-Z]{4}\s*\d{7}", text)
    if match:
        return normalize_container(match.group(0))
    return normalize_container(text)


def _number_text(value: Any) -> str:
    text = _strip_label(value)
    # Giữ nguyên định dạng Việt/Anh để daily_import.parse_number xử lý tiếp.
    match = re.search(r"[-+]?\d[\d\s.,]*", text)
    return match.group(0).strip() if match else text


def _field_presence(fields: Dict[str, Any], logical_names: Iterable[str]) -> bool:
    for name in logical_names:
        if _pick(fields, name):
            return True
    return False


def _merge_vessel_voyage(vessel: Any, voyage: Any) -> str:
    vessel_text = _strip_label(vessel)
    voyage_text = _strip_label(voyage)
    if not vessel_text:
        return voyage_text
    if not voyage_text:
        return vessel_text

    compact_vessel = re.sub(r"[\s\-_/]+", "", vessel_text).upper()
    compact_voyage = re.sub(r"[\s\-_/]+", "", voyage_text).upper()
    if compact_voyage and compact_voyage in compact_vessel:
        return vessel_text
    return f"{vessel_text} {voyage_text}".strip()


def _normalize_record_items(data: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Hỗ trợ cả JSON flat hiện tại và JSON nhiều record trong tương lai."""
    if isinstance(data.get("records"), list):
        result = []
        for item in data["records"]:
            if isinstance(item, dict):
                fields = item.get("fields") if isinstance(item.get("fields"), dict) else item
                result.append({"fields": fields, "source": item})
        return result
    fields = data.get("fields") if isinstance(data.get("fields"), dict) else data
    return [{"fields": fields or {}, "source": data}]


def _hash_row(row: Dict[str, Any]) -> str:
    identity = {
        key: row.get(key, "")
        for key in (
            "Loại chứng từ",
            "Ngày Đóng",
            "Số Container",
            "Số tấn",
            "Loại hàng",
            "Nơi đóng",
            "Tên tàu",
            "Ngày chạy",
            "VT biển",
            "Số HĐ",
            "Số Bill",
            "Số chì/Seal",
            "Đơn giá",
            "Thành tiền",
            "VAT",
            "Tổng tiền",
        )
    }
    raw = json.dumps(identity, ensure_ascii=False, sort_keys=True)
    return "ocr-" + hashlib.sha1(raw.encode("utf-8")).hexdigest()


def _base_row(source_name: str, warning: str = "") -> Dict[str, Any]:
    row = {header: "" for header in OUTPUT_HEADERS}
    row.update(
        {
            "File nguồn": source_name,
            "Trạng thái": "OK" if not warning else "Có cảnh báo",
            "Độ tin cậy": "Trung bình",
            "Cảnh báo": warning,
        }
    )
    return row


def _make_scale_row(fields: Dict[str, Any], source_name: str) -> Optional[Dict[str, Any]]:
    container = _first_container(_pick(fields, "container"))
    if not container:
        return None

    row = _base_row(source_name)
    row.update(
        {
            "Loại chứng từ": "Phiếu cân",
            "Ngày Đóng": _first_date_text(_pick(fields, "scale_date") or _pick(fields, "close_date")),
            "Số Container": container,
            "Số tấn": _number_text(_pick(fields, "tons")),
            "Loại hàng": _pick(fields, "cargo"),
            "Nơi đóng": _pick(fields, "place") or _pick(fields, "seller"),
            # Cho phép người dùng OCR thêm thông tin tàu ngay trên cùng JSON;
            # rule cũ sẽ dùng nếu chưa có Bill.
            "Tên tàu": _merge_vessel_voyage(_pick(fields, "vessel"), _pick(fields, "voyage")),
            "Ngày chạy": _first_date_text(_pick(fields, "sail_date")),
            "VT biển": _pick(fields, "carrier"),
            "Số Bill": _pick(fields, "bill_no"),
            "Số chì/Seal": _pick(fields, "seal"),
        }
    )
    return row


def _make_bill_row(fields: Dict[str, Any], source_name: str) -> Optional[Dict[str, Any]]:
    container = _first_container(_pick(fields, "container"))
    if not container:
        return None
    if not _field_presence(fields, ["bill_no", "seal", "vessel", "voyage", "sail_date", "carrier"]):
        return None

    row = _base_row(source_name)
    row.update(
        {
            "Loại chứng từ": "Bill",
            "Số Container": container,
            "Tên tàu": _merge_vessel_voyage(_pick(fields, "vessel"), _pick(fields, "voyage")),
            "Ngày chạy": _first_date_text(_pick(fields, "sail_date")),
            "VT biển": _pick(fields, "carrier"),
            "Số Bill": _pick(fields, "bill_no"),
            "Số chì/Seal": _pick(fields, "seal"),
        }
    )
    return row


def _make_expense_row(fields: Dict[str, Any], source_name: str) -> Optional[Dict[str, Any]]:
    container = _first_container(_pick(fields, "container"))
    if not container:
        return None
    if not _field_presence(
        fields,
        ["expense_date", "invoice_no", "material_price", "unit_price", "amount", "vat", "total"],
    ):
        return None

    missing = []
    required = {
        "Ngày tháng": _first_date_text(_pick(fields, "expense_date")),
        "Số HĐ": _pick(fields, "invoice_no"),
        "Đơn giá": _number_text(_pick(fields, "unit_price")),
        "Thành tiền": _number_text(_pick(fields, "amount")),
        "VAT": _number_text(_pick(fields, "vat")),
        "Tổng tiền": _number_text(_pick(fields, "total")),
    }
    for label, value in required.items():
        if not value:
            missing.append(label)
    if missing:
        # Không tạo dòng khoản chi nếu chưa đủ trường bắt buộc, để tránh sinh
        # hàng chờ rác trong database. JSON sẽ được giữ lại do caller báo lỗi.
        raise DailyImportError("Khoản chi còn thiếu: " + ", ".join(missing))

    row = _base_row(source_name)
    row.update(
        {
            "Loại chứng từ": "Khoản chi",
            "Ngày Đóng": required["Ngày tháng"],
            # _read_output dùng Ngày chạy ưu tiên cho Khoản chi; điền cả 2 cột
            # để tương thích rule cũ.
            "Ngày chạy": required["Ngày tháng"],
            "Số Container": container,
            "Giá vật liệu": _number_text(_pick(fields, "material_price")),
            "Số HĐ": required["Số HĐ"],
            "Đơn giá": required["Đơn giá"],
            "Thành tiền": required["Thành tiền"],
            "VAT": required["VAT"],
            "Tổng tiền": required["Tổng tiền"],
        }
    )
    return row


def build_output_rows(data: Dict[str, Any]) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    for idx, item in enumerate(_normalize_record_items(data), start=1):
        raw_fields = item.get("fields") or {}
        if not isinstance(raw_fields, dict):
            continue
        fields = {str(k): v for k, v in raw_fields.items() if v not in (None, "")}
        if not fields:
            continue

        source_name = str(
            item.get("source", {}).get("source_name")
            or item.get("source", {}).get("file_name")
            or f"OCR_AHK_{timestamp}_{idx}"
        )
        doc_hint = (_pick(fields, "doc_type") or "").upper()

        candidate_builders = []
        if "PHIEU" in doc_hint or "CAN" in doc_hint or "SCALE" in doc_hint:
            candidate_builders = [_make_scale_row]
        elif "BILL" in doc_hint or "VAN CHUYEN" in doc_hint:
            candidate_builders = [_make_bill_row]
        elif "KHOAN" in doc_hint or "CHI" in doc_hint or "EXPENSE" in doc_hint:
            candidate_builders = [_make_expense_row]
        else:
            # Một JSON có thể chứa cả phiếu cân + bill + khoản chi; tạo tất cả
            # các dòng đủ dấu hiệu, rule engine cũ sẽ tự ghép/chờ.
            candidate_builders = [_make_scale_row, _make_bill_row, _make_expense_row]

        for builder in candidate_builders:
            row = builder(fields, source_name)
            if row is None:
                continue
            row["STT hiển thị"] = len(rows) + 1
            row["Mã MD5 file"] = _hash_row(row)
            rows.append(row)

    # Tránh trùng dòng nếu cùng JSON thỏa cả hint và auto.
    unique: Dict[str, Dict[str, Any]] = {}
    for row in rows:
        unique[str(row["Mã MD5 file"])] = row
    return list(unique.values())


def create_temp_output(rows: List[Dict[str, Any]]) -> Path:
    TEMP_DIR.mkdir(parents=True, exist_ok=True)
    path = TEMP_DIR / f"ocr_output_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Du_Lieu_Boc_Tach"
    ws.append(OUTPUT_HEADERS)
    for row in rows:
        ws.append([row.get(header, "") for header in OUTPUT_HEADERS])
    wb.save(path)
    wb.close()
    return path


def resolve_config(settings_file: Path) -> Tuple[AppConfig, Dict[str, Any]]:
    script_settings = _load_script_settings(settings_file)
    env_config_path = os.environ.get("QT_SETTINGS_PATH")
    configured_path = str(script_settings.get("settings_path") or "").strip()
    configured_root = str(script_settings.get("app_root") or "").strip()

    if env_config_path or configured_path:
        config_path = Path(env_config_path or configured_path)
        config = AppConfig.load(str(config_path))
    elif configured_root:
        config = AppConfig(get_default_settings(configured_root), str(settings_file))
    else:
        config = AppConfig.load(DEFAULT_CONFIG_PATH)

    # Cho phép ocr_settings.json ghi đè riêng file hàng ngày/app_root khi triển khai
    # nhanh trên máy khách.
    if script_settings.get("app_root"):
        config.set("app_root", script_settings["app_root"])
    if script_settings.get("daily_tracking_file"):
        config.set("daily_tracking_file", script_settings["daily_tracking_file"])
    if script_settings.get("database_path"):
        # AppConfig không có setter property riêng, lưu vào data và dùng thủ công.
        config.set("database_path_override", script_settings["database_path"])
    return config, script_settings


def run_commit(json_file: Path, settings_file: Path, keep_temp: bool = False) -> int:
    data = _read_json(json_file)
    rows = build_output_rows(data)
    if not rows:
        raise DailyImportError(
            "JSON chưa đủ dữ liệu để nhận diện Phiếu cân/Bill/Khoản chi. "
            "Cần tối thiểu có Số container và một nhóm trường nghiệp vụ tương ứng."
        )

    config, _script_settings = resolve_config(settings_file)
    config.ensure_folders()
    daily_path = config.daily_tracking_file
    if not daily_path:
        raise DailyImportError("Chưa cấu hình daily_tracking_file trong settings.json.")

    db_path = config.get("database_path_override") or config.database_path
    database = Database(db_path)
    database.init_db()
    logger = setup_logger(config.logs_dir)
    service = DailyImportService(database, logger, config.cargo_name_mappings)

    temp_output = create_temp_output(rows)
    try:
        analysis = service.analyze(str(temp_output), daily_path, processed_file_id=None)
        summary = service.commit(analysis)

        generated_md5 = {str(row.get("Mã MD5 file") or "") for row in rows}
        generated_states: List[Tuple[str, str, str]] = []
        for staged in database.list_staged_rows(include_completed=True):
            md5 = staged.get("document_md5") or ""
            if md5 in generated_md5:
                generated_states.append(
                    (
                        md5,
                        staged.get("state") or "",
                        staged.get("note") or "",
                    )
                )

        lines = [
            "Đã chạy nhập file hàng ngày từ OCR JSON.",
            f"File JSON: {json_file}",
            f"File hàng ngày: {daily_path}",
            f"Số dòng OCR tạo ra: {len(rows)}",
            f"Tạo mới quyết toán: {summary.new_info}",
            f"Cập nhật quyết toán: {summary.updated_info}",
            f"Tạo mới khoản chi: {summary.new_expenses}",
            f"Cập nhật khoản chi: {summary.updated_expenses}",
            f"Chứng từ trùng/đã xử lý: {summary.duplicate_documents}",
            f"Dòng còn chờ trong database: {summary.pending_count}",
        ]
        if analysis.bill_choices:
            lines.append(f"Cần chọn Bill thủ công: {len(analysis.bill_choices)} nhóm.")
        if analysis.conflicts:
            lines.append(f"Có xung đột dữ liệu cần kiểm tra: {len(analysis.conflicts)} trường.")
        if generated_states:
            lines.append("Trạng thái các dòng OCR vừa nhập:")
            for md5, state, note in generated_states:
                lines.append(f"- {md5}: {state}" + (f" - {note}" if note else ""))
        _write_result("\n".join(lines))

        fatal_states = {
            state for _md5, state, _note in generated_states if state == STATE_MISSING
        }
        if fatal_states:
            # Giữ JSON để người dùng bổ sung OCR tiếp, tránh mất dữ liệu khi dòng
            # thiếu dữ liệu bắt buộc.
            return 3
        return 0
    finally:
        if not keep_temp:
            try:
                temp_output.unlink(missing_ok=True)
            except OSError:
                pass


def main() -> int:
    parser = argparse.ArgumentParser(description="Nhập OCR JSON vào file hàng ngày.")
    parser.add_argument("json_file", nargs="?", default=str(DEFAULT_JSON_FILE))
    parser.add_argument("--settings", default=str(DEFAULT_SETTINGS_FILE))
    parser.add_argument("--keep-temp", action="store_true")
    args = parser.parse_args()

    try:
        return run_commit(Path(args.json_file), Path(args.settings), args.keep_temp)
    except DailyImportError as exc:
        message = f"Lỗi nhập OCR JSON: {exc}"
        _write_result(message)
        print(message)
        return 1
    except Exception as exc:  # noqa: BLE001 - command line tool cần báo lỗi rõ
        details = traceback.format_exc()
        message = f"Lỗi không xác định khi nhập OCR JSON: {exc}\n{details}"
        _write_result(message)
        print(message)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
