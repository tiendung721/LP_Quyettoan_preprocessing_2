#Requires AutoHotkey v2.0
#SingleInstance Force

; Tool OCR nhập file hàng ngày
; F1: gọi PowerToys Text Extractor, sau đó hiện menu lưu field.
; Shift + chuột phải: mở lại menu với text đang nằm trong clipboard.

global WORK_DIR := A_ScriptDir
global PROJECT_ROOT := RegExReplace(WORK_DIR, "\\scripts\\?$")
global PYTHON_EXE := PROJECT_ROOT "\.venv\Scripts\python.exe"
global PYTHON_CMD := FileExist(PYTHON_EXE) ? '"' PYTHON_EXE '"' : "py -3"
global STORE_SCRIPT := WORK_DIR "\ocr_json_store.py"
global JSON_FILE := WORK_DIR "\current_record.json"
global RESULT_FILE := WORK_DIR "\last_commit_result.txt"

DirCreate(WORK_DIR)

F1::{
    A_Clipboard := ""
    Send("#+t")

    if ClipWait(30) {
        ShowOCRMenu()
    } else {
        MsgBox("Chưa nhận được text OCR. Hãy thử lại hoặc kiểm tra PowerToys Text Extractor.")
    }
}

+RButton::{
    ShowOCRMenu()
}

ShowOCRMenu() {
    if (Trim(A_Clipboard) = "") {
        MsgBox("Clipboard đang trống. Hãy OCR một vùng ảnh trước.")
        return
    }

    menuOCR := Menu()

    menuOCR.Add("Lưu Số container", (*) => SaveField("so_container"))

    menuOCR.Add()
    menuOCR.Add("Lưu Ngày đóng", (*) => SaveField("ngay_dong"))
    menuOCR.Add("Lưu Số tấn", (*) => SaveField("so_tan"))
    menuOCR.Add("Lưu Loại hàng", (*) => SaveField("loai_hang"))
    menuOCR.Add("Lưu Nơi đóng", (*) => SaveField("noi_dong"))

    menuOCR.Add()
    menuOCR.Add("Lưu Tên tàu", (*) => SaveField("ten_tau"))
    menuOCR.Add("Lưu Số chuyến", (*) => SaveField("so_chuyen"))
    menuOCR.Add("Lưu Ngày chạy", (*) => SaveField("ngay_chay"))
    menuOCR.Add("Lưu VT biển", (*) => SaveField("vt_bien"))

    menuOCR.Add()
    menuOCR.Add("Lưu Ngày tháng khoản chi", (*) => SaveField("ngay_thang"))
    menuOCR.Add("Lưu Số HĐ", (*) => SaveField("so_hd"))
    menuOCR.Add("Lưu Giá vật liệu", (*) => SaveField("gia_vat_lieu"))
    menuOCR.Add("Lưu Đơn giá", (*) => SaveField("don_gia"))
    menuOCR.Add("Lưu Thành tiền", (*) => SaveField("thanh_tien"))
    menuOCR.Add("Lưu VAT", (*) => SaveField("vat"))
    menuOCR.Add("Lưu Tổng tiền", (*) => SaveField("tong_tien"))

    menuOCR.Add()
    menuOCR.Add("Xem bộ nhớ tạm JSON", ShowCache)
    menuOCR.Add("Nhập vào file hàng ngày", CommitData)
    menuOCR.Add("Xem kết quả nhập gần nhất", ShowLastResult)
    menuOCR.Add("Xóa bộ nhớ đệm", ClearCache)

    menuOCR.Show()
}

SaveField(field) {
    global WORK_DIR, PYTHON_CMD, STORE_SCRIPT

    textFile := WORK_DIR "\clipboard_ocr.txt"

    try FileDelete(textFile)
    FileAppend(A_Clipboard, textFile, "UTF-8")

    cmd := PYTHON_CMD ' "' STORE_SCRIPT '" save --field "' field '" --text-file "' textFile '"'
    exitCode := RunWait(cmd, WORK_DIR)

    if (exitCode = 0) {
        ToolTip("Đã lưu: " field)
        SetTimer(() => ToolTip(), -1200)
    } else {
        MsgBox("Lỗi khi lưu field: " field)
    }
}

ShowCache(*) {
    global JSON_FILE

    if FileExist(JSON_FILE) {
        Run('notepad.exe "' JSON_FILE '"')
    } else {
        MsgBox("Chưa có file JSON bộ nhớ tạm.")
    }
}

ShowLastResult(*) {
    global RESULT_FILE

    if FileExist(RESULT_FILE) {
        Run('notepad.exe "' RESULT_FILE '"')
    } else {
        MsgBox("Chưa có kết quả nhập gần nhất.")
    }
}

CommitData(*) {
    global WORK_DIR, PYTHON_CMD, STORE_SCRIPT, RESULT_FILE

    cmd := PYTHON_CMD ' "' STORE_SCRIPT '" commit'
    exitCode := RunWait(cmd, WORK_DIR)

    if (exitCode = 0) {
        MsgBox("Đã nhập file hàng ngày qua logic cũ và đã xóa bộ nhớ đệm JSON.")
    } else {
        msg := "Có lỗi hoặc còn thiếu dữ liệu khi nhập file hàng ngày. JSON chưa bị xóa để bạn kiểm tra/bổ sung."
        if FileExist(RESULT_FILE) {
            msg .= "`n`nBấm OK để mở file kết quả chi tiết."
            MsgBox(msg)
            Run('notepad.exe "' RESULT_FILE '"')
            return
        }
        MsgBox(msg)
    }
}

ClearCache(*) {
    global WORK_DIR, PYTHON_CMD, STORE_SCRIPT

    cmd := PYTHON_CMD ' "' STORE_SCRIPT '" clear'
    exitCode := RunWait(cmd, WORK_DIR)

    if (exitCode = 0) {
        MsgBox("Đã xóa bộ nhớ đệm.")
    } else {
        MsgBox("Không xóa được bộ nhớ đệm.")
    }
}
