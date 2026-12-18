from datetime import datetime
import os
import queue
import re
import threading
import time
import tkinter as tk
from tkinter import messagebox, ttk
from typing import Callable

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import serial
from serial.tools import list_ports

PREFERRED_PORT = "COM3"
AUTO_DETECT_PORT = True
BAUD_RATE = 9600
SERIAL_TIMEOUT = 1.0
ECHO_SUPPRESS_SECONDS = 0.5
RECONNECT_DELAY_SECONDS = 2.0
MAX_LINE_BUFFER_BYTES = 256
INVALID_HINT_THRESHOLD = 3
UI_POLL_INTERVAL_MS = 50

EXCEL_FILENAME = "RFID_Logs.xlsx"
HEADERS = ["Date", "Time", "Name", "ID", "Card UID", "UID Size"]
ATTENDANCE_HEADERS = ["Date", "Time", "ID", "Name", "Status", "Card UID"]
REGISTRY_COL_WIDTHS = {"A": 14, "B": 12, "C": 24, "D": 18, "E": 22, "F": 12}
ATTENDANCE_COL_WIDTHS = {"A": 14, "B": 12, "C": 18, "D": 24, "E": 14, "F": 22}
UID_PATTERN = re.compile(r"^UID=([0-9A-F]+),SIZE=(4|7|10),CRC=([0-9A-F]{4})$")
SAFE_HEX = "2367BCFGJKNORSVW"
SAFE_HEX_MAP = {ch: f"{idx:X}" for idx, ch in enumerate(SAFE_HEX)}
SAFE_FRAME_PATTERN = re.compile(rf"^RF:([{SAFE_HEX}]+):([{SAFE_HEX}]{{4}})$")
ARDUINO_PORT_KEYWORDS = ("arduino", "ch340", "cp210", "ftdi", "usb-serial", "usb serial")


def compute_crc16(data: bytes) -> int:
    """Compute CRC-16/CCITT-FALSE (poly 0x1021, init 0xFFFF)."""
    crc = 0xFFFF
    for byte in data:
        crc ^= byte << 8
        for _ in range(8):
            if crc & 0x8000:
                crc = ((crc << 1) ^ 0x1021) & 0xFFFF
            else:
                crc = (crc << 1) & 0xFFFF
    return crc


def is_valid_uid(uid: str, uid_size: int) -> bool:
    """Verify UID hex length matches byte size and is not all-00 or all-FF."""
    if len(uid) != uid_size * 2:
        return False
    if set(uid) <= {"0"} or set(uid) <= {"F"}:
        return False
    return True


def style_sheet(
    sheet: openpyxl.worksheet.worksheet.Worksheet,
    widths: dict[str, int] | None = None,
    header_row_idx: int = 1,
) -> None:
    """Apply clean header styling, column widths, and freeze panes."""
    header_font = Font(bold=True)
    for col_idx in range(1, sheet.max_column + 1):
        cell = sheet.cell(row=header_row_idx, column=col_idx)
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    sheet.freeze_panes = f"A{header_row_idx + 1}"
    for col_letter, width in (widths or REGISTRY_COL_WIDTHS).items():
        sheet.column_dimensions[col_letter].width = width


def find_attendance_header_row(
    sheet: openpyxl.worksheet.worksheet.Worksheet, max_scan_rows: int = 10
) -> int:
    """Locate the 1-based row index of the attendance column headers."""
    for row_idx in range(1, min(sheet.max_row, max_scan_rows) + 1):
        row_vals = tuple(sheet.cell(row=row_idx, column=c).value for c in range(1, 7))
        col_map = get_header_map(row_vals)
        if "card uid" in col_map and "status" in col_map:
            return row_idx
    return 1


def get_header_map(header_row: tuple[object, ...] | None) -> dict[str, int]:
    """Map normalized header names to 0-based column indices."""
    col_map: dict[str, int] = {}
    if not header_row:
        return col_map
    for idx, value in enumerate(header_row):
        if isinstance(value, str):
            key = value.strip().lower()
            if key:
                col_map[key] = idx
    return col_map


def ensure_workbook_exists(file_path: str) -> None:
    """Create the Excel log workbook with headers if it does not exist yet."""
    if os.path.exists(file_path):
        return

    workbook = None
    try:
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.append(HEADERS)
        style_sheet(sheet)
        workbook.save(file_path)
    except PermissionError:
        pass
    finally:
        if workbook is not None:
            workbook.close()


def scan_excel_rows(
    file_path: str,
) -> list[tuple[str, str, str, str, str, str]] | None:
    """Read rows as (Date, Time, Name, ID, UID, Size), or None if file is locked."""
    if not os.path.exists(file_path):
        return []

    workbook = None
    try:
        workbook = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        sheet = workbook.active

        rows_iter = sheet.iter_rows(values_only=True)
        header_row = next(rows_iter, None)
        col_map = get_header_map(header_row)

        date_idx = col_map.get("date", 0)
        time_idx = col_map.get("time", 1)
        name_idx = col_map.get("name")
        id_idx = col_map.get("id")
        default_uid_idx = 2 + (1 if name_idx is not None else 0) + (1 if id_idx is not None else 0)
        uid_idx = col_map.get("card uid", default_uid_idx)
        size_idx = col_map.get("uid size", default_uid_idx + 1)

        def cell_str(row: tuple[object, ...], idx: int | None) -> str:
            if idx is None or idx >= len(row) or row[idx] is None:
                return ""
            return str(row[idx]).strip()

        results: list[tuple[str, str, str, str, str, str]] = []
        for row in rows_iter:
            uid_val = cell_str(row, uid_idx).upper()
            if not uid_val:
                continue
            results.append(
                (
                    cell_str(row, date_idx),
                    cell_str(row, time_idx),
                    cell_str(row, name_idx),
                    cell_str(row, id_idx),
                    uid_val,
                    cell_str(row, size_idx),
                )
            )
        return results
    except PermissionError:
        return None
    finally:
        if workbook is not None:
            workbook.close()


def scan_excel_records(file_path: str) -> dict[str, tuple[str, str]] | None:
    """Scan Excel and return {UID: (Name, ID)} for recorded cards, or None if locked."""
    rows = scan_excel_rows(file_path)
    if rows is None:
        return None
    return {uid: (name, member_id) for _, _, name, member_id, uid, _ in rows}


def find_registered_record(
    file_path: str,
    uid: str,
    pending_rows: list[tuple[str, str, str, str, str, int]],
    cached_records: dict[str, tuple[str, str]],
) -> tuple[str, str] | None:
    """Return (Name, ID) if UID exists in Excel or pending queue, else None."""
    normalized_uid = uid.strip().upper()
    excel_records = scan_excel_records(file_path)
    if excel_records is not None:
        cached_records.clear()
        cached_records.update(excel_records)

    if normalized_uid in cached_records:
        name, member_id = cached_records[normalized_uid]
        return (name or "Registered User", member_id or "N/A")

    for _, _, row_name, row_id, row_uid, _ in pending_rows:
        if row_uid.strip().upper() == normalized_uid:
            return (row_name or "Registered User", row_id or "N/A")

    return None


def flush_pending_rows(
    file_path: str, pending_rows: list[tuple[str, str, str, str, str, int]]
) -> bool:
    """Write all pending RFID log rows to Excel; retain them if file is locked."""
    if not pending_rows:
        return True

    workbook = None
    try:
        if os.path.exists(file_path):
            workbook = openpyxl.load_workbook(file_path)
            sheet = workbook.active
            header_values = tuple(cell.value for cell in sheet[1])
            existing_map = get_header_map(header_values)

            if sheet.max_row == 1 and (
                all(v is None for v in header_values)
                or "name" not in existing_map
                or "id" not in existing_map
            ):
                for col_idx, header in enumerate(HEADERS, start=1):
                    sheet.cell(row=1, column=col_idx, value=header)
            else:
                next_col = len(header_values) + 1
                for required_header in ("Name", "ID"):
                    if required_header.lower() not in existing_map:
                        sheet.cell(row=1, column=next_col, value=required_header)
                        next_col += 1
        else:
            workbook = openpyxl.Workbook()
            sheet = workbook.active
            sheet.append(HEADERS)

        style_sheet(sheet)
        col_map = get_header_map(tuple(cell.value for cell in sheet[1]))

        for date_str, time_str, name, member_id, uid, uid_size in pending_rows:
            row_idx = sheet.max_row + 1
            values_by_header = {
                "date": date_str,
                "time": time_str,
                "name": name,
                "id": member_id,
                "card uid": uid,
                "uid size": uid_size,
            }
            for header_key, value in values_by_header.items():
                col_idx = col_map[header_key] + 1
                cell = sheet.cell(row=row_idx, column=col_idx, value=value)
                cell.alignment = Alignment(horizontal="center")
                if header_key in ("card uid", "id"):
                    cell.number_format = "@"

        workbook.save(file_path)
        pending_rows.clear()
        return True
    except PermissionError:
        return False
    finally:
        if workbook is not None:
            workbook.close()


def sanitize_filename_part(text: str, fallback: str) -> str:
    """Sanitize text for safe use in Windows Excel filenames."""
    cleaned = re.sub(r'[\\/:*?"<>|\s]+', "-", text.strip())
    cleaned = re.sub(r"-{2,}", "-", cleaned).strip("-._")
    return cleaned or fallback


def build_attendance_filename(
    course_name: str,
    section: str,
    now: datetime | None = None,
    include_seconds: bool = False,
) -> str:
    """Build a Windows-safe attendance filename with course, section, and creation time."""
    dt = now or datetime.now()
    safe_course = sanitize_filename_part(course_name, "Course")
    safe_section = sanitize_filename_part(section, "Section")
    time_fmt = "%I-%M-%S%p" if include_seconds else "%I-%M%p"
    return f"{safe_course}_{safe_section}_{dt.strftime(time_fmt)}_{dt.strftime('%Y-%m-%d')}.xlsx"


def create_attendance_workbook(
    folder: str,
    course_name: str,
    section: str,
    teacher_name: str = "",
    now: datetime | None = None,
) -> str:
    """Create a timestamped attendance workbook with course/section header and return its path."""
    dt = now or datetime.now()
    candidate = os.path.join(
        folder,
        build_attendance_filename(course_name, section, dt, include_seconds=False),
    )
    if os.path.exists(candidate):
        candidate = os.path.join(
            folder,
            build_attendance_filename(course_name, section, dt, include_seconds=True),
        )

    workbook = None
    try:
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "Attendance"

        # Top Course & Section Banner
        sheet.merge_cells("A1:F1")
        title_cell = sheet["A1"]
        title_cell.value = f"Course: {course_name.strip()}   |   Section: {section.strip()}"
        title_cell.font = Font(bold=True, size=13, color="FFFFFF")
        title_cell.fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        sheet.row_dimensions[1].height = 26

        sheet.merge_cells("A2:F2")
        meta_parts = [
            f"Date: {dt.strftime('%Y-%m-%d')}",
            f"Session Time: {dt.strftime('%I:%M %p')}",
        ]
        if teacher_name.strip():
            meta_parts.append(f"Teacher: {teacher_name.strip()}")
        meta_cell = sheet["A2"]
        meta_cell.value = "   |   ".join(meta_parts)
        meta_cell.font = Font(bold=True, size=10, color="1E293B")
        meta_cell.fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
        meta_cell.alignment = Alignment(horizontal="center", vertical="center")
        sheet.row_dimensions[2].height = 20

        sheet.append([])
        sheet.append(ATTENDANCE_HEADERS)
        style_sheet(sheet, ATTENDANCE_COL_WIDTHS, header_row_idx=4)
        workbook.save(candidate)
    finally:
        if workbook is not None:
            workbook.close()

    return candidate


def scan_attendance_rows(
    file_path: str,
) -> list[tuple[str, str, str, str, str, str]] | None:
    """Read rows as (Date, Time, ID, Name, Status, UID), or None if locked."""
    if not file_path or not os.path.exists(file_path):
        return []

    workbook = None
    try:
        workbook = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        sheet = workbook.active

        rows_iter = sheet.iter_rows(values_only=True)
        col_map: dict[str, int] = {}
        for idx, row in enumerate(rows_iter):
            candidate_map = get_header_map(row)
            if "card uid" in candidate_map and "status" in candidate_map:
                col_map = candidate_map
                break
            if idx >= 10:
                break

        date_idx = col_map.get("date", 0)
        time_idx = col_map.get("time", 1)
        id_idx = col_map.get("id", 2)
        name_idx = col_map.get("name", 3)
        status_idx = col_map.get("status", 4)
        uid_idx = col_map.get("card uid", 5)

        def cell_str(row: tuple[object, ...], idx: int) -> str:
            if idx >= len(row) or row[idx] is None:
                return ""
            return str(row[idx]).strip()

        results: list[tuple[str, str, str, str, str, str]] = []
        for row in rows_iter:
            uid_val = cell_str(row, uid_idx).upper()
            if not uid_val:
                continue
            results.append(
                (
                    cell_str(row, date_idx),
                    cell_str(row, time_idx),
                    cell_str(row, id_idx),
                    cell_str(row, name_idx),
                    cell_str(row, status_idx),
                    uid_val,
                )
            )
        return results
    except PermissionError:
        return None
    finally:
        if workbook is not None:
            workbook.close()


def find_attendance_mark(
    file_path: str,
    uid: str,
    pending_attendance: list[tuple[str, str, str, str, str, str]],
    cached_attendance: dict[str, tuple[str, str, str]],
) -> tuple[str, str, str] | None:
    """Return (Name, ID, Time) if UID is already marked Present in this session."""
    normalized_uid = uid.strip().upper()
    rows = scan_attendance_rows(file_path)
    if rows is not None:
        cached_attendance.clear()
        for _, time_str, member_id, name, _, row_uid in rows:
            cached_attendance[row_uid] = (name, member_id, time_str)

    if normalized_uid in cached_attendance:
        return cached_attendance[normalized_uid]

    for _, time_str, member_id, name, _, row_uid in pending_attendance:
        if row_uid.strip().upper() == normalized_uid:
            return (name, member_id, time_str)

    return None


def flush_attendance_rows(
    file_path: str, pending_attendance: list[tuple[str, str, str, str, str, str]]
) -> bool:
    """Write pending Present rows to the active attendance workbook."""
    if not pending_attendance:
        return True

    workbook = None
    try:
        if os.path.exists(file_path):
            workbook = openpyxl.load_workbook(file_path)
            sheet = workbook.active
            header_row_idx = find_attendance_header_row(sheet)
        else:
            workbook = openpyxl.Workbook()
            sheet = workbook.active
            sheet.title = "Attendance"
            sheet.append(ATTENDANCE_HEADERS)
            header_row_idx = 1

        style_sheet(sheet, ATTENDANCE_COL_WIDTHS, header_row_idx=header_row_idx)
        present_font = Font(bold=True, color="166534")
        present_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")

        for date_str, time_str, member_id, name, status, uid in pending_attendance:
            sheet.append([date_str, time_str, member_id, name, status, uid])
            row_idx = sheet.max_row
            for col_idx in range(1, 7):
                cell = sheet.cell(row=row_idx, column=col_idx)
                cell.alignment = Alignment(horizontal="center")
                if col_idx in (3, 6):
                    cell.number_format = "@"
                elif col_idx == 5:
                    cell.font = present_font
                    cell.fill = present_fill

        workbook.save(file_path)
        pending_attendance.clear()
        return True
    except PermissionError:
        return False
    finally:
        if workbook is not None:
            workbook.close()


def list_available_port_names() -> list[str]:
    """Return sorted list of available COM port device names."""
    return [port.device for port in list_ports.comports()]


def resolve_serial_port() -> str:
    """Return PREFERRED_PORT if available, or auto-detect a matching USB serial port."""
    ports = list(list_ports.comports())
    port_names = {port.device.upper(): port.device for port in ports}

    if PREFERRED_PORT.upper() in port_names:
        return port_names[PREFERRED_PORT.upper()]

    if AUTO_DETECT_PORT and ports:
        matching = [
            port.device
            for port in ports
            if any(
                kw in f"{port.description} {port.manufacturer or ''}".lower()
                for kw in ARDUINO_PORT_KEYWORDS
            )
        ]
        if len(matching) == 1:
            return matching[0]
        if len(ports) == 1:
            return ports[0].device

    return PREFERRED_PORT


def format_available_ports() -> str:
    """Format currently connected serial ports for troubleshooting messages."""
    ports = list(list_ports.comports())
    if not ports:
        return "No serial ports detected."
    return ", ".join(f"{port.device} ({port.description})" for port in ports)


def open_serial_connection(port_name: str | None = None) -> tuple[serial.Serial, str]:
    """Open the specified or auto-resolved serial port and clear stale input bytes."""
    selected_port = port_name or resolve_serial_port()
    arduino = serial.Serial(selected_port, BAUD_RATE, timeout=SERIAL_TIMEOUT)
    arduino.reset_input_buffer()
    return arduino, selected_port


def parse_safe_frame(
    line: str, on_error: Callable[[str], None] | None = None
) -> tuple[str, int] | None:
    """Decode and CRC-verify a bit-1-safe RF:<size+uid>:<crc> frame."""
    log_err = on_error or print
    match = SAFE_FRAME_PATTERN.fullmatch(line)
    if not match:
        return None

    encoded_body = match.group(1)
    encoded_crc = match.group(2)

    if len(encoded_body) < 4 or len(encoded_body) % 2 != 0:
        log_err(f"Corrupted/Invalid safe frame length ignored: {line!r}")
        return None

    payload = f"RF:{encoded_body}".encode("ascii")
    expected_crc = compute_crc16(payload)
    received_crc = int("".join(SAFE_HEX_MAP[ch] for ch in encoded_crc), 16)
    if expected_crc != received_crc:
        log_err(f"CRC mismatch ignored: {line!r} (expected {expected_crc:04X})")
        return None

    hex_body = "".join(SAFE_HEX_MAP[ch] for ch in encoded_body)
    uid_size = int(hex_body[:2], 16)
    uid = hex_body[2:]

    if uid_size not in (4, 7, 10) or not is_valid_uid(uid, uid_size):
        log_err(f"Invalid UID ignored: {line!r}")
        return None

    return uid, uid_size


def parse_uid_line(
    line: str, on_error: Callable[[str], None] | None = None
) -> tuple[str, int] | None:
    """Validate either bit-1-safe RF frame or standard UID frame."""
    log_err = on_error or print
    if line.startswith("RF:"):
        result = parse_safe_frame(line, on_error=log_err)
        if result is not None:
            return result
        if not SAFE_FRAME_PATTERN.fullmatch(line):
            log_err(f"Corrupted/Invalid message ignored: {line!r}")
        return None

    match = UID_PATTERN.fullmatch(line)
    if not match:
        log_err(f"Corrupted/Invalid message ignored: {line!r}")
        return None

    uid = match.group(1)
    uid_size = int(match.group(2))
    received_crc = int(match.group(3), 16)

    if not is_valid_uid(uid, uid_size):
        log_err(f"Invalid UID ignored: {line!r}")
        return None

    payload = f"UID={uid},SIZE={uid_size}".encode("ascii")
    expected_crc = compute_crc16(payload)
    if expected_crc != received_crc:
        log_err(f"CRC mismatch ignored: {line!r} (expected {expected_crc:04X})")
        return None

    return uid, uid_size


class RegistrationDialog(tk.Toplevel):
    """Modern modal dialog collecting Full Name and ID for a new RFID card."""

    def __init__(self, parent: tk.Tk, uid: str, uid_size: int) -> None:
        super().__init__(parent)
        self.result: tuple[str, str] | None = None

        self.title("Register New RFID Card")
        self.configure(bg="#131C31")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        container = tk.Frame(
            self,
            bg="#131C31",
            padx=26,
            pady=22,
            highlightthickness=1,
            highlightbackground="#26334D",
        )
        container.pack(fill="both", expand=True)

        tk.Label(
            container,
            text="NEW RFID REGISTRATION",
            font=("Segoe UI", 9, "bold"),
            fg="#38BDF8",
            bg="#131C31",
        ).pack(anchor="w")

        tk.Label(
            container,
            text="Assign Owner Details",
            font=("Segoe UI", 15, "bold"),
            fg="#F8FAFC",
            bg="#131C31",
        ).pack(anchor="w", pady=(2, 10))

        uid_box = tk.Frame(
            container,
            bg="#0B1120",
            padx=12,
            pady=9,
            highlightthickness=1,
            highlightbackground="#26334D",
        )
        uid_box.pack(fill="x", pady=(0, 14))

        tk.Label(
            uid_box,
            text="CARD UID",
            font=("Segoe UI", 8, "bold"),
            fg="#64748B",
            bg="#0B1120",
        ).pack(anchor="w")

        tk.Label(
            uid_box,
            text=f"{uid}   ({uid_size} bytes)",
            font=("Consolas", 11, "bold"),
            fg="#38BDF8",
            bg="#0B1120",
        ).pack(anchor="w")

        tk.Label(
            container,
            text="Full Name",
            font=("Segoe UI", 10, "bold"),
            fg="#CBD5E1",
            bg="#131C31",
        ).pack(anchor="w")

        self.name_var = tk.StringVar()
        self.name_entry = tk.Entry(
            container,
            textvariable=self.name_var,
            font=("Segoe UI", 11),
            bg="#0B1120",
            fg="#F8FAFC",
            insertbackground="#F8FAFC",
            relief="flat",
            highlightthickness=1,
            highlightbackground="#334155",
            highlightcolor="#38BDF8",
            width=36,
        )
        self.name_entry.pack(fill="x", pady=(5, 12), ipady=7)

        tk.Label(
            container,
            text="ID (Student / Member ID)",
            font=("Segoe UI", 10, "bold"),
            fg="#CBD5E1",
            bg="#131C31",
        ).pack(anchor="w")

        self.id_var = tk.StringVar()
        self.id_entry = tk.Entry(
            container,
            textvariable=self.id_var,
            font=("Segoe UI", 11),
            bg="#0B1120",
            fg="#F8FAFC",
            insertbackground="#F8FAFC",
            relief="flat",
            highlightthickness=1,
            highlightbackground="#334155",
            highlightcolor="#38BDF8",
            width=36,
        )
        self.id_entry.pack(fill="x", pady=(5, 6), ipady=7)

        self.error_label = tk.Label(
            container,
            text="",
            font=("Segoe UI", 9),
            fg="#FB7185",
            bg="#131C31",
        )
        self.error_label.pack(anchor="w", pady=(2, 10))

        btn_row = tk.Frame(container, bg="#131C31")
        btn_row.pack(fill="x")

        tk.Button(
            btn_row,
            text="Cancel",
            command=self._on_cancel,
            font=("Segoe UI", 10, "bold"),
            bg="#1E293B",
            fg="#CBD5E1",
            activebackground="#334155",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=16,
            pady=8,
            cursor="hand2",
        ).pack(side="right")

        tk.Button(
            btn_row,
            text="Save Record",
            command=self._on_save,
            font=("Segoe UI", 10, "bold"),
            bg="#10B981",
            fg="#022C22",
            activebackground="#059669",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=18,
            pady=8,
            cursor="hand2",
        ).pack(side="right", padx=(0, 10))

        self.name_entry.bind("<Return>", self._on_name_enter)
        self.id_entry.bind("<Return>", lambda _e: self._on_save())
        self.bind("<Escape>", lambda _e: self._on_cancel())
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)

        self.update_idletasks()
        px = parent.winfo_rootx() + (parent.winfo_width() - self.winfo_width()) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{max(px, 0)}+{max(py, 0)}")
        self.name_entry.focus_set()

    def _on_name_enter(self, _event: tk.Event) -> None:
        if not self.id_var.get().strip():
            self.id_entry.focus_set()
        else:
            self._on_save()

    def _on_save(self) -> None:
        entered_name = self.name_var.get().strip()
        entered_id = self.id_var.get().strip()
        if not entered_name:
            self.error_label.configure(text="Please enter the full name.")
            self.name_entry.focus_set()
            return
        if not entered_id:
            self.error_label.configure(text="Please enter the ID.")
            self.id_entry.focus_set()
            return
        self.result = (entered_name, entered_id)
        self.destroy()

    def _on_cancel(self) -> None:
        self.result = None
        self.destroy()


class AttendanceSessionDialog(tk.Toplevel):
    """Modal dialog asking the teacher for Course Name, Section, and optional Teacher Name."""

    def __init__(self, parent: tk.Tk) -> None:
        super().__init__(parent)
        self.result: tuple[str, str, str] | None = None

        self.title("Start Attendance Session")
        self.configure(bg="#131C31")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        container = tk.Frame(
            self,
            bg="#131C31",
            padx=26,
            pady=22,
            highlightthickness=1,
            highlightbackground="#26334D",
        )
        container.pack(fill="both", expand=True)

        tk.Label(
            container,
            text="NEW ATTENDANCE SESSION",
            font=("Segoe UI", 9, "bold"),
            fg="#10B981",
            bg="#131C31",
        ).pack(anchor="w")

        tk.Label(
            container,
            text="Enter Course & Section Details",
            font=("Segoe UI", 15, "bold"),
            fg="#F8FAFC",
            bg="#131C31",
        ).pack(anchor="w", pady=(2, 14))

        tk.Label(
            container,
            text="Course Name",
            font=("Segoe UI", 10, "bold"),
            fg="#CBD5E1",
            bg="#131C31",
        ).pack(anchor="w")

        self.course_var = tk.StringVar()
        self.course_entry = tk.Entry(
            container,
            textvariable=self.course_var,
            font=("Segoe UI", 11),
            bg="#0B1120",
            fg="#F8FAFC",
            insertbackground="#F8FAFC",
            relief="flat",
            highlightthickness=1,
            highlightbackground="#334155",
            highlightcolor="#10B981",
            width=38,
        )
        self.course_entry.pack(fill="x", pady=(5, 12), ipady=7)

        tk.Label(
            container,
            text="Section",
            font=("Segoe UI", 10, "bold"),
            fg="#CBD5E1",
            bg="#131C31",
        ).pack(anchor="w")

        self.section_var = tk.StringVar()
        self.section_entry = tk.Entry(
            container,
            textvariable=self.section_var,
            font=("Segoe UI", 11),
            bg="#0B1120",
            fg="#F8FAFC",
            insertbackground="#F8FAFC",
            relief="flat",
            highlightthickness=1,
            highlightbackground="#334155",
            highlightcolor="#10B981",
            width=38,
        )
        self.section_entry.pack(fill="x", pady=(5, 12), ipady=7)

        tk.Label(
            container,
            text="Teacher Name (Optional)",
            font=("Segoe UI", 10, "bold"),
            fg="#CBD5E1",
            bg="#131C31",
        ).pack(anchor="w")

        self.teacher_var = tk.StringVar()
        self.teacher_entry = tk.Entry(
            container,
            textvariable=self.teacher_var,
            font=("Segoe UI", 11),
            bg="#0B1120",
            fg="#F8FAFC",
            insertbackground="#F8FAFC",
            relief="flat",
            highlightthickness=1,
            highlightbackground="#334155",
            highlightcolor="#10B981",
            width=38,
        )
        self.teacher_entry.pack(fill="x", pady=(5, 6), ipady=7)

        self.error_label = tk.Label(
            container,
            text="",
            font=("Segoe UI", 9),
            fg="#FB7185",
            bg="#131C31",
        )
        self.error_label.pack(anchor="w", pady=(2, 10))

        btn_row = tk.Frame(container, bg="#131C31")
        btn_row.pack(fill="x")

        tk.Button(
            btn_row,
            text="Cancel",
            command=self._on_cancel,
            font=("Segoe UI", 10, "bold"),
            bg="#1E293B",
            fg="#CBD5E1",
            activebackground="#334155",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=16,
            pady=8,
            cursor="hand2",
        ).pack(side="right")

        tk.Button(
            btn_row,
            text="Create Session",
            command=self._on_create,
            font=("Segoe UI", 10, "bold"),
            bg="#10B981",
            fg="#022C22",
            activebackground="#059669",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=18,
            pady=8,
            cursor="hand2",
        ).pack(side="right", padx=(0, 10))

        self.course_entry.bind(
            "<Return>",
            lambda _e: self.section_entry.focus_set()
            if not self.section_var.get().strip()
            else self._on_create(),
        )
        self.section_entry.bind("<Return>", lambda _e: self._on_create())
        self.teacher_entry.bind("<Return>", lambda _e: self._on_create())
        self.bind("<Escape>", lambda _e: self._on_cancel())
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)

        self.update_idletasks()
        px = parent.winfo_rootx() + (parent.winfo_width() - self.winfo_width()) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{max(px, 0)}+{max(py, 0)}")
        self.course_entry.focus_set()

    def _on_create(self) -> None:
        course = self.course_var.get().strip()
        section = self.section_var.get().strip()
        teacher = self.teacher_var.get().strip()
        if not course:
            self.error_label.configure(text="Please enter the Course Name.")
            self.course_entry.focus_set()
            return
        if not section:
            self.error_label.configure(text="Please enter the Section.")
            self.section_entry.focus_set()
            return
        self.result = (course, section, teacher)
        self.destroy()

    def _on_cancel(self) -> None:
        self.result = None
        self.destroy()


class RFIDScannerApp:
    """Modern Tkinter desktop UI for scanning, registering, and checking RFID cards."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("MICROPROCESSOR AND EMBEDDED SYSTEMS | Section L, Group 3 - Project")
        self.root.geometry("1080x700")
        self.root.minsize(880, 580)
        self.root.configure(bg="#0B1120")

        self.folder = os.path.dirname(os.path.abspath(__file__))
        self.file_path = os.path.join(self.folder, EXCEL_FILENAME)
        ensure_workbook_exists(self.file_path)

        self.mode = "entry"  # "entry" (Registration) or "attendance" (Present)
        self.attendance_file_path: str | None = None
        self.attendance_meta: tuple[str, str, str] | None = None
        self.pending_rows: list[tuple[str, str, str, str, str, int]] = []
        self.pending_attendance: list[tuple[str, str, str, str, str, str]] = []
        self.cached_records: dict[str, tuple[str, str]] = (
            scan_excel_records(self.file_path) or {}
        )
        self.cached_attendance: dict[str, tuple[str, str, str]] = {}
        self.all_rows: list[tuple[str, str, str, str, str, str]] = []
        self.event_queue: queue.Queue[tuple] = queue.Queue()
        self.stop_event = threading.Event()
        self.pause_scan_event = threading.Event()
        self.serial_lock = threading.Lock()
        self.active_serial: serial.Serial | None = None
        self.worker_thread: threading.Thread | None = None
        self.is_running = False
        self.prompt_open = False
        self.last_uid = ""
        self.last_scan_time = 0.0
        self.last_flush_attempt = time.monotonic()

        self._configure_styles()
        self._build_ui()
        self._refresh_ports()
        self._reload_table()

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(UI_POLL_INTERVAL_MS, self._poll_events)

    def _configure_styles(self) -> None:
        style = ttk.Style()
        style.theme_use("clam")

        style.configure(
            "Modern.Treeview",
            background="#0B1120",
            foreground="#E2E8F0",
            fieldbackground="#0B1120",
            rowheight=30,
            borderwidth=0,
            font=("Segoe UI", 10),
        )
        style.map(
            "Modern.Treeview",
            background=[("selected", "#0284C7")],
            foreground=[("selected", "#FFFFFF")],
        )
        style.configure(
            "Modern.Treeview.Heading",
            background="#162036",
            foreground="#94A3B8",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padding=(8, 8),
        )
        style.map("Modern.Treeview.Heading", background=[("active", "#1E293B")])

        style.configure(
            "Modern.TCombobox",
            fieldbackground="#0B1120",
            background="#1E293B",
            foreground="#F8FAFC",
            arrowcolor="#38BDF8",
            borderwidth=0,
        )

    def _build_ui(self) -> None:
        # Top Project Banner
        header = tk.Frame(
            self.root,
            bg="#131C31",
            padx=24,
            pady=16,
            highlightthickness=1,
            highlightbackground="#1E293B",
        )
        header.pack(fill="x")

        title_block = tk.Frame(header, bg="#131C31")
        title_block.pack(side="left")

        tk.Label(
            title_block,
            text="MICROPROCESSOR AND EMBEDDED SYSTEMS",
            font=("Segoe UI", 10, "bold"),
            fg="#38BDF8",
            bg="#131C31",
        ).pack(anchor="w")

        tk.Label(
            title_block,
            text="Section L, Group 3 - Project",
            font=("Segoe UI", 18, "bold"),
            fg="#F8FAFC",
            bg="#131C31",
        ).pack(anchor="w", pady=(1, 0))

        tk.Label(
            title_block,
            text="RFID Registry System",
            font=("Segoe UI", 11, "bold"),
            fg="#94A3B8",
            bg="#131C31",
        ).pack(anchor="w", pady=(1, 0))

        right_hdr = tk.Frame(header, bg="#131C31")
        right_hdr.pack(side="right")

        self.status_badge = tk.Label(
            right_hdr,
            text="●  Stopped",
            font=("Segoe UI", 10, "bold"),
            bg="#1E293B",
            fg="#CBD5E1",
            padx=14,
            pady=7,
        )
        self.status_badge.pack(anchor="e")

        self.active_file_label = tk.Label(
            right_hdr,
            text=f"{BAUD_RATE} baud  •  {EXCEL_FILENAME}",
            font=("Segoe UI", 8),
            fg="#64748B",
            bg="#131C31",
        )
        self.active_file_label.pack(anchor="e", pady=(4, 0))

        # Action Toolbar
        toolbar_wrap = tk.Frame(self.root, bg="#0B1120", padx=22, pady=12)
        toolbar_wrap.pack(fill="x")

        toolbar = tk.Frame(
            toolbar_wrap,
            bg="#131C31",
            padx=14,
            pady=10,
            highlightthickness=1,
            highlightbackground="#26334D",
        )
        toolbar.pack(fill="x")

        tk.Label(
            toolbar,
            text="PORT",
            font=("Segoe UI", 8, "bold"),
            fg="#64748B",
            bg="#131C31",
        ).pack(side="left")

        self.port_var = tk.StringVar()
        self.port_combo = ttk.Combobox(
            toolbar,
            textvariable=self.port_var,
            state="readonly",
            width=11,
            style="Modern.TCombobox",
            font=("Segoe UI", 10, "bold"),
        )
        self.port_combo.pack(side="left", padx=(8, 6))

        self.refresh_ports_btn = tk.Button(
            toolbar,
            text="↻ Refresh",
            command=self._refresh_ports,
            font=("Segoe UI", 9, "bold"),
            bg="#1E293B",
            fg="#CBD5E1",
            activebackground="#334155",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=10,
            pady=5,
            cursor="hand2",
        )
        self.refresh_ports_btn.pack(side="left", padx=(0, 16))

        self.run_btn = tk.Button(
            toolbar,
            text="▶  Run",
            command=self.start_scanning,
            font=("Segoe UI", 10, "bold"),
            bg="#10B981",
            fg="#022C22",
            activebackground="#059669",
            activeforeground="#FFFFFF",
            disabledforeground="#475569",
            relief="flat",
            padx=20,
            pady=6,
            cursor="hand2",
        )
        self.run_btn.pack(side="left", padx=(0, 8))

        self.stop_btn = tk.Button(
            toolbar,
            text="■  Stop",
            command=self.stop_scanning,
            state="disabled",
            font=("Segoe UI", 10, "bold"),
            bg="#F43F5E",
            fg="#FFFFFF",
            activebackground="#E11D48",
            activeforeground="#FFFFFF",
            disabledforeground="#64748B",
            relief="flat",
            padx=20,
            pady=6,
            cursor="hand2",
        )
        self.stop_btn.pack(side="left", padx=(0, 14))

        tk.Label(
            toolbar,
            text="MODE",
            font=("Segoe UI", 8, "bold"),
            fg="#64748B",
            bg="#131C31",
        ).pack(side="left", padx=(0, 6))

        self.entry_mode_btn = tk.Button(
            toolbar,
            text="Entry (Register)",
            command=lambda: self.set_mode("entry"),
            font=("Segoe UI", 9, "bold"),
            bg="#0284C7",
            fg="#FFFFFF",
            activebackground="#0369A1",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2",
        )
        self.entry_mode_btn.pack(side="left", padx=(0, 4))

        self.attendance_mode_btn = tk.Button(
            toolbar,
            text="Attendance (Present)",
            command=lambda: self.set_mode("attendance"),
            font=("Segoe UI", 9, "bold"),
            bg="#1E293B",
            fg="#CBD5E1",
            activebackground="#334155",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2",
        )
        self.attendance_mode_btn.pack(side="left", padx=(0, 8))

        self.new_session_btn = tk.Button(
            toolbar,
            text="+ New Session",
            command=self._start_new_attendance_session,
            state="disabled",
            font=("Segoe UI", 9, "bold"),
            bg="#1E293B",
            fg="#34D399",
            activebackground="#334155",
            activeforeground="#FFFFFF",
            disabledforeground="#475569",
            relief="flat",
            padx=10,
            pady=6,
            cursor="hand2",
        )
        self.new_session_btn.pack(side="left")

        tk.Button(
            toolbar,
            text="Open Excel",
            command=self._open_excel_file,
            font=("Segoe UI", 9, "bold"),
            bg="#0284C7",
            fg="#FFFFFF",
            activebackground="#0369A1",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=14,
            pady=6,
            cursor="hand2",
        ).pack(side="right")

        tk.Button(
            toolbar,
            text="Reload Table",
            command=self._reload_table,
            font=("Segoe UI", 9, "bold"),
            bg="#1E293B",
            fg="#CBD5E1",
            activebackground="#334155",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2",
        ).pack(side="right", padx=(0, 8))

        # Live Scan Spotlight Card + Metric Cards
        spotlight_row = tk.Frame(self.root, bg="#0B1120", padx=22)
        spotlight_row.pack(fill="x", pady=(0, 12))
        spotlight_row.columnconfigure(0, weight=4)
        spotlight_row.columnconfigure(1, weight=1)

        self.banner_card = tk.Frame(
            spotlight_row,
            bg="#131C31",
            highlightthickness=1,
            highlightbackground="#26334D",
        )
        self.banner_card.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        self.banner_accent = tk.Frame(self.banner_card, bg="#64748B", width=6)
        self.banner_accent.pack(side="left", fill="y")

        banner_body = tk.Frame(self.banner_card, bg="#131C31", padx=18, pady=14)
        banner_body.pack(side="left", fill="both", expand=True)

        self.banner_tag = tk.Label(
            banner_body,
            text="IDLE",
            font=("Segoe UI", 9, "bold"),
            fg="#94A3B8",
            bg="#131C31",
        )
        self.banner_tag.pack(anchor="w")

        self.banner_title = tk.Label(
            banner_body,
            text="Click Run and hold an RFID card near the reader",
            font=("Segoe UI", 16, "bold"),
            fg="#F8FAFC",
            bg="#131C31",
        )
        self.banner_title.pack(anchor="w", pady=(3, 4))

        self.banner_detail = tk.Label(
            banner_body,
            text="New cards ask for Name & ID  •  Registered cards show both Name & ID",
            font=("Consolas", 10),
            fg="#94A3B8",
            bg="#131C31",
        )
        self.banner_detail.pack(anchor="w")

        # Stat Card
        stat_card = tk.Frame(
            spotlight_row,
            bg="#131C31",
            padx=18,
            pady=14,
            highlightthickness=1,
            highlightbackground="#26334D",
        )
        stat_card.grid(row=0, column=1, sticky="nsew")

        self.stat_title_label = tk.Label(
            stat_card,
            text="REGISTERED CARDS",
            font=("Segoe UI", 8, "bold"),
            fg="#64748B",
            bg="#131C31",
        )
        self.stat_title_label.pack(anchor="w")

        self.stat_count_label = tk.Label(
            stat_card,
            text="0",
            font=("Segoe UI", 24, "bold"),
            fg="#38BDF8",
            bg="#131C31",
        )
        self.stat_count_label.pack(anchor="w", pady=(2, 0))

        self.stat_sub_label = tk.Label(
            stat_card,
            text="Saved in Excel",
            font=("Segoe UI", 9),
            fg="#94A3B8",
            bg="#131C31",
        )
        self.stat_sub_label.pack(anchor="w")

        # Main Split Area: Registered Cards Table + Live Activity Log
        content = tk.Frame(self.root, bg="#0B1120")
        content.pack(fill="both", expand=True, padx=22, pady=(0, 18))
        content.columnconfigure(0, weight=3)
        content.columnconfigure(1, weight=2)
        content.rowconfigure(0, weight=1)

        # Left Panel: Registered Cards Table
        left_panel = tk.Frame(
            content,
            bg="#131C31",
            highlightthickness=1,
            highlightbackground="#26334D",
        )
        left_panel.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

        left_hdr = tk.Frame(left_panel, bg="#131C31", padx=14, pady=10)
        left_hdr.pack(fill="x")

        self.table_title_label = tk.Label(
            left_hdr,
            text="Registered Records",
            font=("Segoe UI", 11, "bold"),
            fg="#F8FAFC",
            bg="#131C31",
        )
        self.table_title_label.pack(side="left")

        search_frame = tk.Frame(left_hdr, bg="#0B1120", highlightthickness=1, highlightbackground="#26334D")
        search_frame.pack(side="right")

        tk.Label(
            search_frame,
            text="Search:",
            font=("Segoe UI", 8, "bold"),
            fg="#64748B",
            bg="#0B1120",
            padx=6,
        ).pack(side="left")

        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *_args: self._apply_table_filter())
        search_entry = tk.Entry(
            search_frame,
            textvariable=self.search_var,
            font=("Segoe UI", 9),
            bg="#0B1120",
            fg="#F8FAFC",
            insertbackground="#F8FAFC",
            relief="flat",
            width=20,
        )
        search_entry.pack(side="left", ipady=3, padx=(0, 6))

        tree_frame = tk.Frame(left_panel, bg="#0B1120")
        tree_frame.pack(fill="both", expand=True, padx=1, pady=(0, 1))

        columns = ("Date", "Time", "Name", "ID", "Card UID", "Size")
        self.tree = ttk.Treeview(
            tree_frame,
            columns=columns,
            show="headings",
            style="Modern.Treeview",
            selectmode="browse",
        )
        col_specs = [
            ("Date", 90, "center"),
            ("Time", 74, "center"),
            ("Name", 140, "w"),
            ("ID", 115, "center"),
            ("Card UID", 145, "center"),
            ("Size", 50, "center"),
        ]
        for col_name, width, anchor in col_specs:
            self.tree.heading(col_name, text=col_name)
            self.tree.column(col_name, width=width, anchor=anchor, minwidth=45)

        self.tree.tag_configure("even", background="#0B1120")
        self.tree.tag_configure("odd", background="#10182B")

        tree_scroll = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=tree_scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        tree_scroll.pack(side="right", fill="y")

        # Right Panel: Live Activity Log
        right_panel = tk.Frame(
            content,
            bg="#131C31",
            highlightthickness=1,
            highlightbackground="#26334D",
        )
        right_panel.grid(row=0, column=1, sticky="nsew")

        right_hdr = tk.Frame(right_panel, bg="#131C31", padx=14, pady=10)
        right_hdr.pack(fill="x")

        tk.Label(
            right_hdr,
            text="Live Activity Log",
            font=("Segoe UI", 11, "bold"),
            fg="#F8FAFC",
            bg="#131C31",
        ).pack(side="left")

        tk.Button(
            right_hdr,
            text="Clear",
            command=self._clear_log,
            font=("Segoe UI", 8, "bold"),
            bg="#1E293B",
            fg="#CBD5E1",
            activebackground="#334155",
            activeforeground="#FFFFFF",
            relief="flat",
            padx=10,
            pady=3,
            cursor="hand2",
        ).pack(side="right")

        log_frame = tk.Frame(right_panel, bg="#0B1120")
        log_frame.pack(fill="both", expand=True, padx=1, pady=(0, 1))

        self.log_text = tk.Text(
            log_frame,
            wrap="word",
            state="disabled",
            bg="#0B1120",
            fg="#CBD5E1",
            font=("Consolas", 9),
            relief="flat",
            padx=12,
            pady=10,
        )
        log_scroll = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scroll.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        log_scroll.pack(side="right", fill="y")

        self.log_text.tag_configure("info", foreground="#94A3B8")
        self.log_text.tag_configure("ready", foreground="#38BDF8")
        self.log_text.tag_configure("success", foreground="#34D399")
        self.log_text.tag_configure("found", foreground="#FBBF24")
        self.log_text.tag_configure("warn", foreground="#FB923C")
        self.log_text.tag_configure("error", foreground="#FB7185")

    def _set_status(self, text: str, bg: str, fg: str) -> None:
        self.status_badge.configure(text=f"●  {text}", bg=bg, fg=fg)

    def _set_banner(self, tag: str, title: str, detail: str, accent: str) -> None:
        self.banner_accent.configure(bg=accent)
        self.banner_tag.configure(text=tag, fg=accent)
        self.banner_title.configure(text=title)
        self.banner_detail.configure(text=detail)

    def _append_log(self, level: str, message: str) -> None:
        stamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"[{stamp}] {message}\n", level)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _clear_log(self) -> None:
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def _refresh_ports(self) -> None:
        ports = list_available_port_names()
        preferred = resolve_serial_port()
        values = ports + [preferred] if preferred and preferred not in ports else ports
        self.port_combo["values"] = values
        if preferred in values:
            self.port_var.set(preferred)
        elif values:
            self.port_var.set(values[0])
        else:
            self.port_var.set(PREFERRED_PORT)

    def _configure_tree_columns(self) -> None:
        if self.mode == "attendance":
            specs = [
                ("Date", 90, "center"),
                ("Time", 78, "center"),
                ("ID", 115, "center"),
                ("Name", 150, "w"),
                ("Status", 85, "center"),
                ("Card UID", 145, "center"),
            ]
        else:
            specs = [
                ("Date", 90, "center"),
                ("Time", 74, "center"),
                ("Name", 140, "w"),
                ("ID", 115, "center"),
                ("Card UID", 145, "center"),
                ("Size", 50, "center"),
            ]
        cols = tuple(name for name, _, _ in specs)
        self.tree.configure(columns=cols)
        for col_name, width, anchor in specs:
            self.tree.heading(col_name, text=col_name)
            self.tree.column(col_name, width=width, anchor=anchor, minwidth=45)

    def _prompt_and_create_attendance_session(self) -> bool:
        """Ask for Course & Section, create the Excel workbook, and return True if created."""
        was_running = self.is_running
        if was_running:
            self.prompt_open = True
            self.pause_scan_event.set()

        dialog = AttendanceSessionDialog(self.root)
        self.root.wait_window(dialog)
        session_info = dialog.result

        if was_running:
            self._clear_buffered_scans()
            self.pause_scan_event.clear()
            self.prompt_open = False

        if session_info is None:
            return False

        course_name, section, teacher_name = session_info
        if self.pending_attendance and self.attendance_file_path:
            flush_attendance_rows(self.attendance_file_path, self.pending_attendance)

        self.attendance_meta = session_info
        self.attendance_file_path = create_attendance_workbook(
            self.folder, course_name, section, teacher_name
        )
        self.cached_attendance.clear()
        self.pending_attendance.clear()
        filename = os.path.basename(self.attendance_file_path)
        self._append_log(
            "ready",
            f"Created attendance file: {filename} (Course: {course_name}, Section: {section})",
        )
        return True

    def _start_new_attendance_session(self) -> None:
        """Prompt for Course/Section and create a fresh timestamped Excel session file."""
        if not self._prompt_and_create_attendance_session():
            return

        if self.mode == "attendance" and self.attendance_file_path:
            filename = os.path.basename(self.attendance_file_path)
            course_name, section, _ = self.attendance_meta or ("", "", "")
            self.active_file_label.configure(text=f"{BAUD_RATE} baud  •  {filename}")
            self.table_title_label.configure(
                text=f"Attendance: {course_name} ({section})"
            )
            self._set_banner(
                "ATTENDANCE SESSION READY",
                "Scan registered cards to mark Present",
                f"Course: {course_name}  •  Section: {section}  •  File: {filename}",
                "#10B981" if self.is_running else "#38BDF8",
            )
            self._reload_table()

    def set_mode(self, mode: str) -> None:
        """Switch between Entry (Registration) and Attendance (Present) modes."""
        if mode not in ("entry", "attendance"):
            return

        if mode == "attendance" and not self.attendance_file_path:
            if not self._prompt_and_create_attendance_session():
                return

        self.mode = mode

        if mode == "entry":
            self.entry_mode_btn.configure(bg="#0284C7", fg="#FFFFFF")
            self.attendance_mode_btn.configure(bg="#1E293B", fg="#CBD5E1")
            self.new_session_btn.configure(state="disabled")
            self.stat_title_label.configure(text="REGISTERED CARDS")
            self.stat_sub_label.configure(text="Saved in Registry")
            self.table_title_label.configure(text="Registered Records")
            self.active_file_label.configure(text=f"{BAUD_RATE} baud  •  {EXCEL_FILENAME}")
            self._configure_tree_columns()
            self._reload_table()
            self._set_banner(
                "ENTRY MODE (REGISTER)",
                "Scan a card to register Name & ID",
                f"Registry file: {EXCEL_FILENAME}",
                "#38BDF8",
            )
            self._append_log("info", "Switched to Entry (Register) mode.")
        else:
            self.entry_mode_btn.configure(bg="#1E293B", fg="#CBD5E1")
            self.attendance_mode_btn.configure(bg="#10B981", fg="#022C22")
            self.new_session_btn.configure(state="normal")
            self.stat_title_label.configure(text="PRESENT IN SESSION")
            self.stat_sub_label.configure(text="Marked Present")
            self._configure_tree_columns()
            filename = os.path.basename(self.attendance_file_path)
            course_name, section, _ = self.attendance_meta or ("", "", "")
            self.active_file_label.configure(text=f"{BAUD_RATE} baud  •  {filename}")
            self.table_title_label.configure(
                text=f"Attendance: {course_name} ({section})" if course_name else f"Attendance: {filename}"
            )
            self._reload_table()
            self._set_banner(
                "ATTENDANCE MODE (PRESENT)",
                "Scan registered cards to mark Present",
                f"Course: {course_name}  •  Section: {section}  •  File: {filename}",
                "#10B981",
            )
            self._append_log("info", "Switched to Attendance (Present) mode.")

    def _apply_table_filter(self, highlight_uid: str | None = None) -> None:
        query = self.search_var.get().strip().lower()
        for item in self.tree.get_children():
            self.tree.delete(item)

        uid_col = 5 if self.mode == "attendance" else 4
        filtered = [
            row
            for row in self.all_rows
            if not query
            or query in row[2].lower()
            or query in row[3].lower()
            or query in row[4].lower()
            or query in row[5].lower()
        ]

        target_item = None
        for idx, row in enumerate(filtered):
            row_tag = "even" if idx % 2 == 0 else "odd"
            item_id = self.tree.insert("", "end", values=row, tags=(row_tag,))
            if highlight_uid and row[uid_col] == highlight_uid.strip().upper():
                target_item = item_id
            elif highlight_uid is None and idx == len(filtered) - 1:
                target_item = item_id

        if target_item:
            self.tree.selection_set(target_item)
            self.tree.see(target_item)

    def _reload_table(self, highlight_uid: str | None = None) -> None:
        if self.mode == "attendance":
            if not self.attendance_file_path:
                self.all_rows = []
                self.stat_count_label.configure(text="0")
                self._apply_table_filter()
                return
            rows = scan_attendance_rows(self.attendance_file_path)
            if rows is None:
                fname = os.path.basename(self.attendance_file_path)
                self._append_log("warn", f"Could not reload {fname} (file is open/locked).")
                return
            self.all_rows = rows
            self.cached_attendance = {
                uid: (name, member_id, time_str)
                for _, time_str, member_id, name, _, uid in rows
            }
            self.stat_count_label.configure(text=str(len(rows)))
            self._apply_table_filter(highlight_uid=highlight_uid)
            return

        rows = scan_excel_rows(self.file_path)
        if rows is None:
            self._append_log("warn", f"Could not reload {EXCEL_FILENAME} (file is open/locked).")
            return

        self.all_rows = rows
        self.cached_records = {uid: (name, member_id) for _, _, name, member_id, uid, _ in rows}
        self.stat_count_label.configure(text=str(len(rows)))
        self._apply_table_filter(highlight_uid=highlight_uid)

    def _open_excel_file(self) -> None:
        if self.mode == "attendance":
            if not self.attendance_file_path:
                self._start_new_attendance_session()
            target_path = self.attendance_file_path
        else:
            ensure_workbook_exists(self.file_path)
            target_path = self.file_path

        try:
            os.startfile(target_path)
        except OSError as exc:
            messagebox.showerror("Open Excel Error", f"Could not open file:\n{exc}")

    def start_scanning(self) -> None:
        """Start the background serial reader thread."""
        if self.is_running:
            return

        if self.mode == "attendance" and not self.attendance_file_path:
            if not self._prompt_and_create_attendance_session():
                return

        selected_port = self.port_var.get().strip() or resolve_serial_port()
        self.stop_event.clear()
        self.pause_scan_event.clear()
        self.is_running = True

        self.run_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.port_combo.configure(state="disabled")
        self.refresh_ports_btn.configure(state="disabled")

        self._set_status(f"Connecting ({selected_port})...", "#1E3A8A", "#93C5FD")
        self._set_banner(
            "CONNECTING",
            f"Connecting to Arduino on {selected_port}...",
            f"Baud rate: {BAUD_RATE} • Waiting for RFID Reader Ready",
            "#38BDF8",
        )
        self._append_log("info", f"Starting scanner on {selected_port} at {BAUD_RATE} baud...")

        self.worker_thread = threading.Thread(
            target=self._serial_worker,
            args=(selected_port,),
            daemon=True,
        )
        self.worker_thread.start()

    def stop_scanning(self) -> None:
        """Stop the background serial reader thread and flush pending Excel rows."""
        if not self.is_running:
            return

        self.stop_event.set()
        self.pause_scan_event.clear()
        with self.serial_lock:
            if self.active_serial is not None:
                try:
                    self.active_serial.close()
                except OSError:
                    pass
                self.active_serial = None

        self._append_log("info", "Stopping scanner...")

    def _finish_stopped_ui(self) -> None:
        self.is_running = False
        self.run_btn.configure(state="normal")
        self.stop_btn.configure(state="disabled")
        self.port_combo.configure(state="readonly")
        self.refresh_ports_btn.configure(state="normal")
        self._set_status("Stopped", "#1E293B", "#CBD5E1")
        self._set_banner(
            "STOPPED",
            "Scanner stopped",
            "Click Run to start reading RFID cards again.",
            "#64748B",
        )
        if self.pending_rows and flush_pending_rows(self.file_path, self.pending_rows):
            self._append_log("success", f"Flushed remaining scans to {EXCEL_FILENAME}.")
        if (
            self.pending_attendance
            and self.attendance_file_path
            and flush_attendance_rows(self.attendance_file_path, self.pending_attendance)
        ):
            self._append_log(
                "success",
                f"Flushed attendance to {os.path.basename(self.attendance_file_path)}.",
            )
        self._reload_table()

    def _serial_worker(self, initial_port: str) -> None:
        arduino: serial.Serial | None = None
        rx_buffer = bytearray()
        consecutive_invalid = 0

        try:
            try:
                arduino, active_port = open_serial_connection(initial_port)
            except serial.SerialException as exc:
                self.event_queue.put(
                    (
                        "log",
                        "error",
                        f"Connection failed on {initial_port}: {exc} "
                        f"(Available: {format_available_ports()})",
                    )
                )
                self.event_queue.put(("status", "Connection Error", "#7F1D1D", "#FCA5A5"))
                return

            with self.serial_lock:
                self.active_serial = arduino

            self.event_queue.put(("status", f"Connected ({active_port})", "#064E3B", "#6EE7B7"))
            self.event_queue.put(
                ("log", "ready", f"Arduino connected on {active_port} at {BAUD_RATE} baud.")
            )
            self.event_queue.put(
                (
                    "banner",
                    "LISTENING",
                    "Hold an RFID card near the reader",
                    f"Connected on {active_port} • Waiting for card...",
                    "#38BDF8",
                )
            )

            while not self.stop_event.is_set():
                if arduino is None:
                    try:
                        arduino, active_port = open_serial_connection(initial_port)
                        with self.serial_lock:
                            self.active_serial = arduino
                        self.event_queue.put(
                            ("status", f"Connected ({active_port})", "#064E3B", "#6EE7B7")
                        )
                        self.event_queue.put(("log", "ready", f"Reconnected to {active_port}!"))
                    except serial.SerialException:
                        time.sleep(RECONNECT_DELAY_SECONDS)
                        continue

                try:
                    raw_chunk = arduino.readline()
                except (serial.SerialException, OSError) as exc:
                    if self.stop_event.is_set():
                        break
                    self.event_queue.put(
                        ("log", "warn", f"Serial connection lost ({exc}). Reconnecting...")
                    )
                    self.event_queue.put(("status", "Reconnecting...", "#78350F", "#FCD34D"))
                    with self.serial_lock:
                        try:
                            arduino.close()
                        except OSError:
                            pass
                        self.active_serial = None
                    arduino = None
                    rx_buffer.clear()
                    time.sleep(RECONNECT_DELAY_SECONDS)
                    continue

                if self.pause_scan_event.is_set():
                    rx_buffer.clear()
                    continue

                if not raw_chunk:
                    continue

                rx_buffer.extend(raw_chunk)
                if len(rx_buffer) > MAX_LINE_BUFFER_BYTES and b"\n" not in rx_buffer:
                    self.event_queue.put(("log", "warn", "Corrupted oversized serial stream discarded."))
                    rx_buffer.clear()
                    consecutive_invalid += 1
                    continue

                while b"\n" in rx_buffer:
                    raw_line, _, remainder = rx_buffer.partition(b"\n")
                    rx_buffer = bytearray(remainder)

                    try:
                        line = raw_line.rstrip(b"\r").decode("ascii", errors="strict")
                    except UnicodeDecodeError:
                        self.event_queue.put(
                            ("log", "warn", f"Non-ASCII message ignored: {bytes(raw_line)!r}")
                        )
                        consecutive_invalid += 1
                        if consecutive_invalid == INVALID_HINT_THRESHOLD:
                            self.event_queue.put(
                                (
                                    "log",
                                    "warn",
                                    f"Hint: Check {BAUD_RATE} baud upload, USB cable, and pins 0/1.",
                                )
                            )
                        continue

                    if not line:
                        continue

                    if line in ("RFID_READY", "RF_OK"):
                        consecutive_invalid = 0
                        self.event_queue.put(("status", f"Ready ({active_port})", "#064E3B", "#6EE7B7"))
                        self.event_queue.put(("log", "ready", "RFID Reader Ready!"))
                        continue

                    if line == "RF_RCV":
                        consecutive_invalid = 0
                        self.event_queue.put(("log", "ready", "RFID reader recovered."))
                        continue

                    if line == "RF_NO":
                        self.event_queue.put(
                            ("log", "error", "Arduino Error: RFID reader not found or disconnected.")
                        )
                        self.event_queue.put(("status", "Reader Error", "#7F1D1D", "#FCA5A5"))
                        continue

                    if line.startswith("RFID_INFO="):
                        consecutive_invalid = 0
                        self.event_queue.put(("log", "info", f"Arduino Info: {line.split('=', 1)[1]}"))
                        continue

                    if line.startswith("RFID_ERROR="):
                        self.event_queue.put(("log", "error", f"Arduino Error: {line.split('=', 1)[1]}"))
                        continue

                    errors: list[str] = []
                    parsed = parse_uid_line(line, on_error=errors.append)
                    if parsed is None:
                        for err_msg in errors:
                            self.event_queue.put(("log", "warn", err_msg))
                        consecutive_invalid += 1
                        if consecutive_invalid == INVALID_HINT_THRESHOLD:
                            self.event_queue.put(
                                (
                                    "log",
                                    "warn",
                                    f"Hint: Check {BAUD_RATE} baud upload, USB cable, and pins 0/1.",
                                )
                            )
                        continue

                    consecutive_invalid = 0
                    uid, uid_size = parsed
                    self.event_queue.put(("scan", uid, uid_size))
        finally:
            with self.serial_lock:
                if self.active_serial is not None:
                    try:
                        self.active_serial.close()
                    except OSError:
                        pass
                    self.active_serial = None
            self.event_queue.put(("stopped",))

    def _clear_buffered_scans(self) -> None:
        with self.serial_lock:
            if self.active_serial is not None and self.active_serial.is_open:
                try:
                    self.active_serial.reset_input_buffer()
                except (serial.SerialException, OSError):
                    pass

        drained: list[tuple] = []
        while True:
            try:
                item = self.event_queue.get_nowait()
            except queue.Empty:
                break
            if item[0] != "scan":
                drained.append(item)
        for item in drained:
            self.event_queue.put(item)

    def _handle_attendance_scan(self, uid: str, uid_size: int) -> None:
        if not self.attendance_file_path:
            self._start_new_attendance_session()

        existing = find_registered_record(
            self.file_path, uid, self.pending_rows, self.cached_records
        )
        if existing is None:
            self._set_banner(
                "UNREGISTERED CARD",
                "Card not found in Registry!",
                f"UID: {uid} ({uid_size} bytes) • Register in Entry mode first",
                "#FB7185",
            )
            self._append_log(
                "error",
                f"UNREGISTERED: UID {uid} is not registered in {EXCEL_FILENAME}.",
            )
            return

        name, member_id = existing
        att_file = self.attendance_file_path
        att_filename = os.path.basename(att_file)

        already_marked = find_attendance_mark(
            att_file, uid, self.pending_attendance, self.cached_attendance
        )
        if already_marked is not None:
            _, _, marked_time = already_marked
            self._set_banner(
                "ALREADY PRESENT",
                f"{name} — Already Present!",
                f"ID: {member_id}  •  Marked at {marked_time}  •  UID: {uid}",
                "#F59E0B",
            )
            self._append_log(
                "found",
                f"ALREADY PRESENT: ID {member_id} | {name} (marked at {marked_time})",
            )
            self._reload_table(highlight_uid=uid)
            return

        now = datetime.now()
        date_str = now.strftime("%Y-%m-%d")
        time_str = now.strftime("%H:%M:%S")
        self.cached_attendance[uid.strip().upper()] = (name, member_id, time_str)
        self.pending_attendance.append(
            (date_str, time_str, member_id, name, "Present", uid)
        )
        self.last_flush_attempt = time.monotonic()

        if flush_attendance_rows(att_file, self.pending_attendance):
            self._set_banner(
                "PRESENT MARKED",
                f"{name} present!",
                f"ID: {member_id}  •  {name} - Present  •  {time_str}  •  {att_filename}",
                "#10B981",
            )
            self._append_log(
                "success",
                f"PRESENT: ID {member_id} | {name} - Present -> {att_filename}",
            )
            self._reload_table(highlight_uid=uid)
        else:
            self._set_banner(
                "QUEUED IN MEMORY",
                f"{name} present! (Close Excel to save)",
                f"ID: {member_id}  •  Close {att_filename} so it can save",
                "#FB923C",
            )
            self._append_log(
                "warn",
                f"Please close {att_filename}! Queued: {member_id} | {name} - Present.",
            )

    def _handle_scan(self, uid: str, uid_size: int) -> None:
        if self.prompt_open or not self.is_running:
            return

        now_mono = time.monotonic()
        if uid == self.last_uid and (now_mono - self.last_scan_time) < ECHO_SUPPRESS_SECONDS:
            return

        self.last_uid = uid
        self.last_scan_time = now_mono

        if self.mode == "attendance":
            self._handle_attendance_scan(uid, uid_size)
            return

        existing = find_registered_record(
            self.file_path, uid, self.pending_rows, self.cached_records
        )
        if existing is not None:
            existing_name, existing_id = existing
            self._set_banner(
                "FOUND — ALREADY EXISTS",
                f"Name: {existing_name}   |   ID: {existing_id}",
                f"Card UID: {uid} ({uid_size} bytes) • Duplicate scan blocked",
                "#F59E0B",
            )
            self._append_log(
                "found",
                f"FOUND: {existing_name} (ID: {existing_id}) already exists — UID: {uid}",
            )
            self._reload_table(highlight_uid=uid)
            return

        self.prompt_open = True
        self.pause_scan_event.set()
        self._set_banner(
            "NEW CARD DETECTED",
            "Waiting for Name & ID...",
            f"Card UID: {uid} ({uid_size} bytes)",
            "#38BDF8",
        )
        self._append_log("ready", f"New card detected: {uid} ({uid_size} bytes). Waiting for Name & ID...")

        dialog = RegistrationDialog(self.root, uid, uid_size)
        self.root.wait_window(dialog)
        registration = dialog.result

        self._clear_buffered_scans()
        self.pause_scan_event.clear()
        self.prompt_open = False
        self.last_uid = uid
        self.last_scan_time = time.monotonic()

        if registration is None:
            self._set_banner(
                "SKIPPED",
                "Registration cancelled",
                f"UID {uid} was not saved.",
                "#64748B",
            )
            self._append_log("info", f"Cancelled registration for UID: {uid}.")
            return

        full_name, member_id = registration
        now = datetime.now()
        self.cached_records[uid.strip().upper()] = (full_name, member_id)
        self.pending_rows.append(
            (
                now.strftime("%Y-%m-%d"),
                now.strftime("%H:%M:%S"),
                full_name,
                member_id,
                uid,
                uid_size,
            )
        )
        self.last_flush_attempt = time.monotonic()

        if flush_pending_rows(self.file_path, self.pending_rows):
            self._set_banner(
                "REGISTERED & SAVED",
                f"Name: {full_name}   |   ID: {member_id}",
                f"Card UID: {uid} ({uid_size} bytes) • {now.strftime('%Y-%m-%d %H:%M:%S')}",
                "#10B981",
            )
            self._append_log(
                "success",
                f"SAVED: {full_name} (ID: {member_id}) | UID: {uid} -> {EXCEL_FILENAME}",
            )
            self._reload_table(highlight_uid=uid)
        else:
            self._set_banner(
                "QUEUED IN MEMORY",
                f"Name: {full_name}   |   ID: {member_id}",
                f"Close {EXCEL_FILENAME} to save • Card UID: {uid}",
                "#FB923C",
            )
            self._append_log(
                "warn",
                f"Please close {EXCEL_FILENAME}! Queued: {full_name} (ID: {member_id}, UID: {uid}).",
            )

    def _poll_events(self) -> None:
        now_mono = time.monotonic()
        if (self.pending_rows or self.pending_attendance) and (
            now_mono - self.last_flush_attempt
        ) >= 5.0:
            self.last_flush_attempt = now_mono
            flushed = False
            if self.pending_rows and flush_pending_rows(self.file_path, self.pending_rows):
                self._append_log("success", f"Saved queued scans to {EXCEL_FILENAME}.")
                flushed = True
            if (
                self.pending_attendance
                and self.attendance_file_path
                and flush_attendance_rows(self.attendance_file_path, self.pending_attendance)
            ):
                self._append_log(
                    "success",
                    f"Saved queued attendance to {os.path.basename(self.attendance_file_path)}.",
                )
                flushed = True
            if flushed:
                self._reload_table()

        while True:
            try:
                event = self.event_queue.get_nowait()
            except queue.Empty:
                break

            kind = event[0]
            if kind == "status":
                self._set_status(event[1], event[2], event[3])
            elif kind == "banner":
                self._set_banner(event[1], event[2], event[3], event[4])
            elif kind == "log":
                self._append_log(event[1], event[2])
            elif kind == "scan":
                self._handle_scan(event[1], event[2])
            elif kind == "stopped":
                self._finish_stopped_ui()

        self.root.after(UI_POLL_INTERVAL_MS, self._poll_events)

    def _on_close(self) -> None:
        self.stop_event.set()
        self.pause_scan_event.clear()
        with self.serial_lock:
            if self.active_serial is not None:
                try:
                    self.active_serial.close()
                except OSError:
                    pass
                self.active_serial = None

        if self.pending_rows and not flush_pending_rows(self.file_path, self.pending_rows):
            messagebox.showwarning(
                "Excel Locked",
                f"Could not save {len(self.pending_rows)} queued registry scan(s) because "
                f"{EXCEL_FILENAME} is open in another program.",
            )
        if (
            self.pending_attendance
            and self.attendance_file_path
            and not flush_attendance_rows(self.attendance_file_path, self.pending_attendance)
        ):
            messagebox.showwarning(
                "Excel Locked",
                f"Could not save {len(self.pending_attendance)} queued attendance row(s) because "
                f"{os.path.basename(self.attendance_file_path)} is open in another program.",
            )

        self.root.destroy()


def main() -> None:
    root = tk.Tk()
    RFIDScannerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
