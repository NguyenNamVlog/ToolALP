"""Lớp dữ liệu Google Sheets: kết nối, CRUD đơn hàng/khách/sổ quỹ/hợp đồng, nhật ký.

Giữ nguyên cấu trúc sheet và dữ liệu hiện có:
  Orders(order_id, date, status, payment_status, customer, items, financial)
  Customers(phone, name, address, last_order)
  Users(username, password, role[, active])
  Cashbook(Date, Content, Amount, TM/CK, Note)
  ExtraCustomers(id, customer, pre_tax, actual, not_done, vat_rate, pit_tax, refund, status)
  Contracts(so_hd, ngay_ky, khach_hang, mst, nguoi_dd, tong_tien, dot1_amt, dot2_amt,
            items_json, extra_json, created_at)
  AuditLog(timestamp, username, action, details)  -- tự tạo khi cần
"""
import json
import re
import time
from datetime import datetime

import gspread
import streamlit as st
from google.oauth2.service_account import Credentials

from core.config import DEFAULT_SHEET_URL
from core.utils import safe_float

ORDERS_HEADERS = ["order_id", "date", "status", "payment_status", "customer", "items", "financial"]
CUSTOMERS_HEADERS = ["phone", "name", "address", "last_order"]
CASHBOOK_HEADERS = ["Date", "Content", "Amount", "TM/CK", "Note"]
EXTRA_HEADERS = ["id", "customer", "pre_tax", "actual", "not_done", "vat_rate", "pit_tax", "refund", "status"]
CONTRACTS_HEADERS = ["so_hd", "ngay_ky", "khach_hang", "mst", "nguoi_dd", "tong_tien",
                     "dot1_amt", "dot2_amt", "items_json", "extra_json", "created_at",
                     "da_nhan_lai"]  # khách đã gửi lại HĐ đã ký hay chưa
AUDIT_HEADERS = ["timestamp", "username", "action", "details"]


def sheet_url():
    try:
        return st.secrets.get("sheet_url", DEFAULT_SHEET_URL)
    except Exception:
        return DEFAULT_SHEET_URL


@st.cache_resource
def get_client():
    """Kết nối Google Sheets bằng service account trong st.secrets."""
    try:
        if "service_account" not in st.secrets:
            return None
        creds_dict = dict(st.secrets["service_account"])
        if "private_key" in creds_dict:
            creds_dict["private_key"] = creds_dict["private_key"].replace("\\n", "\n")
        scope = ["https://www.googleapis.com/auth/spreadsheets",
                 "https://www.googleapis.com/auth/drive"]
        creds = Credentials.from_service_account_info(creds_dict, scopes=scope)
        return gspread.authorize(creds)
    except Exception:
        return None


def _open_sheet():
    client = get_client()
    if not client:
        return None
    return client.open_by_url(sheet_url())


def _worksheet(sh, name, headers=None, create=False):
    """Lấy worksheet; create=True thì tự tạo kèm header nếu chưa có/trống."""
    try:
        ws = sh.worksheet(name)
        if create and headers and not ws.get_all_values():
            ws.append_row(headers)
        return ws
    except Exception:
        if not create:
            return None
        ws = sh.add_worksheet(name, 1000, max(len(headers or []), 10))
        if headers:
            ws.append_row(headers)
        return ws


def _clear_cache():
    st.cache_data.clear()


# ---------------------------------------------------------------- nhật ký
def audit(username, action, details=""):
    """Ghi nhật ký thao tác (best-effort: lỗi ghi log không chặn việc chính)."""
    try:
        sh = _open_sheet()
        if not sh:
            return
        ws = _worksheet(sh, "AuditLog", AUDIT_HEADERS, create=True)
        ws.append_row([
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            str(username or ""), str(action), str(details or ""),
        ])
    except Exception:
        pass


@st.cache_data(ttl=30)
def fetch_audit(limit=300):
    try:
        sh = _open_sheet()
        if not sh:
            return []
        ws = _worksheet(sh, "AuditLog")
        if not ws:
            return []
        rows = ws.get_all_records(numericise_ignore=AUDIT_HEADERS)
        return list(reversed(rows[-limit:]))
    except Exception:
        return []


# ---------------------------------------------------------------- khách hàng
@st.cache_data(ttl=30)
def fetch_customers():
    try:
        sh = _open_sheet()
        if not sh:
            return []
        ws = _worksheet(sh, "Customers")
        if not ws:
            return []
        # numericise_ignore: tránh mất số 0 đầu của SĐT
        return ws.get_all_records(numericise_ignore=["phone"])
    except Exception:
        return []


def save_customer(name, phone, address):
    """Thêm khách mới hoặc cập nhật tên/địa chỉ cho khách cũ (theo SĐT)."""
    if not phone:
        return
    try:
        sh = _open_sheet()
        if not sh:
            return
        ws = _worksheet(sh, "Customers", CUSTOMERS_HEADERS, create=True)
        phones = ws.col_values(1)
        if str(phone) not in phones:
            ws.append_row([str(phone), name, address, datetime.now().strftime("%Y-%m-%d")])
        else:
            r = phones.index(str(phone)) + 1
            ws.batch_update([{"range": f"B{r}:C{r}", "values": [[name, address]]}])
        _clear_cache()
    except Exception:
        pass


# ---------------------------------------------------------------- đơn hàng
@st.cache_data(ttl=30)
def fetch_orders():
    try:
        sh = _open_sheet()
        if not sh:
            return []
        ws = _worksheet(sh, "Orders")
        if not ws:
            return []
        processed = []
        for row in ws.get_all_records():
            # Parse từng trường JSON độc lập; lỗi thì dùng mặc định, không bỏ cả đơn
            for key, default in (("customer", {}), ("items", []), ("financial", {})):
                val = row.get(key)
                if isinstance(val, str) and val:
                    try:
                        parsed = json.loads(val)
                        row[key] = parsed if isinstance(parsed, type(default)) else default
                    except Exception:
                        row[key] = default
                elif not isinstance(val, type(default)):
                    row[key] = default
            processed.append(row)
        return processed
    except Exception:
        return []


def gen_order_id(orders=None):
    """Mã đơn tiếp theo dạng NNN/DH.YY, tính từ các đơn cùng năm."""
    if orders is None:
        orders = fetch_orders()
    year = datetime.now().strftime("%y")
    max_num = 0
    for o in orders:
        oid = str(o.get("order_id", "")).strip()
        if f"/DH.{year}" in oid:
            try:
                max_num = max(max_num, int(oid.split("/")[0]))
            except (ValueError, IndexError):
                continue
    return f"{max_num + 1:03d}/DH.{year}"


def add_order(order):
    """Thêm đơn mới. Trả về (thành công, mã đơn thực tế đã lưu).

    Nếu mã bị trùng (2 người lưu cùng lúc) tự tăng số để không trùng mã.
    """
    try:
        sh = _open_sheet()
        if not sh:
            return False, None
        ws = _worksheet(sh, "Orders", ORDERS_HEADERS, create=True)
        existing_ids = {str(v).strip() for v in ws.col_values(1)}
        oid = str(order.get("order_id") or gen_order_id())
        while oid in existing_ids:
            try:
                num = int(oid.split("/")[0]) + 1
                oid = f"{num:03d}/DH.{datetime.now().strftime('%y')}"
            except (ValueError, IndexError):
                oid = gen_order_id()
                if oid in existing_ids:
                    oid = f"{oid}-{int(time.time()) % 10000}"
        order = dict(order, order_id=oid)
        ws.append_row([
            oid, order.get("date"), order.get("status"), order.get("payment_status"),
            json.dumps(order.get("customer", {}), ensure_ascii=False),
            json.dumps(order.get("items", []), ensure_ascii=False),
            json.dumps(order.get("financial", {}), ensure_ascii=False),
        ])
        _clear_cache()
        return True, oid
    except Exception:
        return False, None


def _find_order_row(ws, order_id):
    cell = ws.find(str(order_id), in_column=1)
    return cell.row if cell else None


def update_order_status(order_id, new_status=None, new_payment_status=None, paid_amount=0):
    try:
        sh = _open_sheet()
        if not sh:
            return False
        ws = _worksheet(sh, "Orders")
        row_idx = _find_order_row(ws, order_id)
        if not row_idx:
            return False
        updates = []
        if new_status:
            updates.append({"range": f"C{row_idx}", "values": [[new_status]]})
        if new_payment_status:
            updates.append({"range": f"D{row_idx}", "values": [[new_payment_status]]})
        if paid_amount > 0:
            try:
                fin = json.loads(ws.cell(row_idx, 7).value or "{}")
            except Exception:
                fin = {}
            fin["paid"] = safe_float(fin.get("paid", 0)) + safe_float(paid_amount)
            fin["debt"] = max(safe_float(fin.get("total", 0)) - fin["paid"], 0)
            updates.append({"range": f"G{row_idx}",
                            "values": [[json.dumps(fin, ensure_ascii=False)]]})
        if updates:
            ws.batch_update(updates)
        _clear_cache()
        return True
    except Exception:
        return False


def set_commission_status(order_id, status_text):
    return set_commission_status_many([order_id], status_text)


def set_commission_status_many(order_ids, status_text):
    """Cập nhật trạng thái hoa hồng nhiều đơn trong 1 lần ghi."""
    if not order_ids:
        return False
    try:
        sh = _open_sheet()
        if not sh:
            return False
        ws = _worksheet(sh, "Orders")
        all_values = ws.get_all_values()
        id_to_idx = {}
        for idx, row in enumerate(all_values):
            if row and str(row[0]).strip():
                id_to_idx[str(row[0]).strip()] = idx
        updates = []
        for oid in order_ids:
            idx = id_to_idx.get(str(oid).strip())
            if idx is None:
                continue
            row = all_values[idx]
            try:
                fin = json.loads(row[6]) if len(row) > 6 and row[6] else {}
            except Exception:
                fin = {}
            fin["commission_status"] = status_text
            updates.append({"range": f"G{idx + 1}",
                            "values": [[json.dumps(fin, ensure_ascii=False)]]})
        if updates:
            ws.batch_update(updates)
        _clear_cache()
        return True
    except Exception:
        return False


def delete_order(order_id):
    try:
        sh = _open_sheet()
        if not sh:
            return False
        ws = _worksheet(sh, "Orders")
        row_idx = _find_order_row(ws, order_id)
        if not row_idx:
            return False
        ws.delete_rows(row_idx)
        _clear_cache()
        return True
    except Exception:
        return False


def edit_order(order_id, customer, total, items, profit, commission):
    try:
        sh = _open_sheet()
        if not sh:
            return False
        ws = _worksheet(sh, "Orders")
        r = _find_order_row(ws, order_id)
        if not r:
            return False
        try:
            fin = json.loads(ws.cell(r, 7).value or "{}")
        except Exception:
            fin = {}
        fin["total"] = total
        fin["debt"] = max(total - safe_float(fin.get("paid", 0)), 0)
        fin["total_profit"] = profit
        fin["total_comm"] = commission
        ws.batch_update([
            {"range": f"E{r}", "values": [[json.dumps(customer, ensure_ascii=False)]]},
            {"range": f"F{r}", "values": [[json.dumps(items, ensure_ascii=False)]]},
            {"range": f"G{r}", "values": [[json.dumps(fin, ensure_ascii=False)]]},
        ])
        save_customer(customer.get("name"), customer.get("phone"), customer.get("address"))
        _clear_cache()
        return True
    except Exception:
        return False


# ---------------------------------------------------------------- sổ quỹ
@st.cache_data(ttl=30)
def fetch_cashbook():
    try:
        sh = _open_sheet()
        if not sh:
            return []
        ws = _worksheet(sh, "Cashbook")
        if not ws:
            return []
        return ws.get_all_records(numericise_ignore=["Date", "Content", "TM/CK", "Note"])
    except Exception:
        return []


def add_cash_log(date, type_, amount, method, note):
    try:
        sh = _open_sheet()
        if not sh:
            return False
        ws = _worksheet(sh, "Cashbook", CASHBOOK_HEADERS, create=True)
        # float(): amount có thể là numpy float từ DataFrame, gspread không serialize được
        ws.append_row([str(date), type_, float(amount), method, note])
        _clear_cache()
        return True
    except Exception:
        return False


# ---------------------------------------------------------------- khách thêm
@st.cache_data(ttl=30)
def fetch_extra_customers():
    try:
        sh = _open_sheet()
        if not sh:
            return []
        ws = _worksheet(sh, "ExtraCustomers")
        if not ws:
            return []
        return ws.get_all_records(numericise_ignore=["id", "customer", "status"])
    except Exception:
        return []


def save_extra_customer(record):
    try:
        sh = _open_sheet()
        if not sh:
            return False
        ws = _worksheet(sh, "ExtraCustomers", EXTRA_HEADERS, create=True)
        ws.append_row([
            str(record["id"]), record["customer"],
            safe_float(record.get("pre_tax")), safe_float(record.get("actual")),
            safe_float(record.get("not_done")), safe_float(record.get("vat_rate")),
            safe_float(record.get("pit_tax")), safe_float(record.get("refund")),
            record.get("status", "Chưa chi"),
        ])
        _clear_cache()
        return True
    except Exception:
        return False


def set_extra_status(id_, status):
    try:
        sh = _open_sheet()
        if not sh:
            return False
        ws = _worksheet(sh, "ExtraCustomers")
        cell = ws.find(str(id_), in_column=1)
        if not cell:
            return False
        ws.update_cell(cell.row, 9, status)
        _clear_cache()
        return True
    except Exception:
        return False


def replace_extra_customers(records):
    """Ghi lại toàn bộ bảng Khách Thêm trong 1 lần (sau khi sửa/xóa trên UI)."""
    try:
        sh = _open_sheet()
        if not sh:
            return False
        ws = _worksheet(sh, "ExtraCustomers", EXTRA_HEADERS, create=True)
        rows = [EXTRA_HEADERS]
        for r in records:
            name = str(r.get("customer") or "").strip()
            if not name or name.lower() == "nan":
                continue
            rid = str(r.get("id") or "").strip()
            if not rid or rid.lower() == "nan":
                rid = f"KT-{int(time.time() * 1000)}"
            rows.append([
                rid, name, safe_float(r.get("pre_tax")), safe_float(r.get("actual")),
                safe_float(r.get("not_done")), safe_float(r.get("vat_rate")),
                safe_float(r.get("pit_tax")), safe_float(r.get("refund")),
                str(r.get("status") or "Chưa chi"),
            ])
        ws.clear()
        ws.append_rows(rows)
        _clear_cache()
        return True
    except Exception:
        return False


# ---------------------------------------------------------------- hợp đồng
@st.cache_data(ttl=30)
def next_contract_numbers():
    """Cấp số hồ sơ tiếp theo: bắt đầu từ 10, reset theo năm.

    HĐ: N/HĐMB-ALP.YY | BBGN/BBNT/ĐNTT/BBTL tương tự.
    """
    year = datetime.now().strftime("%y")
    max_num = 9
    try:
        sh = _open_sheet()
        if sh:
            ws = _worksheet(sh, "Contracts")
            if ws:
                for code in ws.col_values(1):
                    code_str = str(code).strip()
                    if f"-ALP.{year}" in code_str:
                        m = re.match(r"^(\d+)/HĐMB-ALP", code_str)
                        if m:
                            max_num = max(max_num, int(m.group(1)))
    except Exception:
        pass
    seq = max_num + 1
    return {
        "seq": seq,
        "year": year,
        "so_hd": f"{seq}/HĐMB-ALP.{year}",
        "so_bbgn": f"{seq}/BBGN.ALP.{year}",
        "so_bbnt": f"{seq}/BBNT.ALP.{year}",
        "so_dntt": f"{seq}/ĐNTT.ALP.{year}",
        "so_bbtl": f"{seq}/BBTL.ALP.{year}",
    }


def save_contract(data):
    """Lưu hợp đồng; trả False nếu số HĐ đã tồn tại (tránh trùng số)."""
    try:
        sh = _open_sheet()
        if not sh:
            return False
        ws = _worksheet(sh, "Contracts", CONTRACTS_HEADERS, create=True)
        existing = {str(v).strip() for v in ws.col_values(1)}
        if str(data["so_hd"]).strip() in existing:
            return False
        ws.append_row([
            data["so_hd"], data["ngay_ky"], data["khach_hang"], data["mst"],
            data["nguoi_dd"], safe_float(data["tong_tien"]),
            safe_float(data["dot1_amt"]), safe_float(data["dot2_amt"]),
            json.dumps(data["items"], ensure_ascii=False),
            json.dumps(data["extra_info"], ensure_ascii=False),
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Đã nhận" if data.get("da_nhan_lai") else "",
        ])
        _clear_cache()
        return True
    except Exception:
        return False


@st.cache_data(ttl=30)
def fetch_contracts():
    try:
        sh = _open_sheet()
        if not sh:
            return []
        ws = _worksheet(sh, "Contracts")
        if not ws:
            return []
        # numericise_ignore: MST không bị mất số 0 đầu
        raw = ws.get_all_records(
            numericise_ignore=["so_hd", "ngay_ky", "khach_hang", "mst", "nguoi_dd"])
        for r in raw:
            try:
                r["items"] = json.loads(r.get("items_json") or "[]")
            except Exception:
                r["items"] = []
            try:
                r["extra_info"] = json.loads(r.get("extra_json") or "{}")
            except Exception:
                r["extra_info"] = {}
            r["da_nhan_lai"] = str(r.get("da_nhan_lai") or "").strip().lower() in (
                "đã nhận", "true", "1", "x", "yes", "có")
        return raw
    except Exception:
        return []


def _contract_row(ws, so_hd):
    """Số dòng (1-based) của hợp đồng theo số HĐ, None nếu không thấy."""
    target = str(so_hd).strip()
    for idx, code in enumerate(ws.col_values(1), start=1):
        if idx > 1 and str(code).strip() == target:
            return idx
    return None


def update_contract(so_hd, data):
    """Cập nhật hợp đồng đã lưu (giữ nguyên số HĐ, ngày tạo, trạng thái nhận lại)."""
    try:
        sh = _open_sheet()
        if not sh:
            return False
        ws = _worksheet(sh, "Contracts", CONTRACTS_HEADERS, create=True)
        row = _contract_row(ws, so_hd)
        if row is None:
            return False
        ws.update(range_name=f"A{row}:J{row}", values=[[
            so_hd, data["ngay_ky"], data["khach_hang"], data["mst"],
            data["nguoi_dd"], safe_float(data["tong_tien"]),
            safe_float(data["dot1_amt"]), safe_float(data["dot2_amt"]),
            json.dumps(data["items"], ensure_ascii=False),
            json.dumps(data["extra_info"], ensure_ascii=False),
        ]])
        _clear_cache()
        return True
    except Exception:
        return False


def set_contract_received(so_hd, received):
    """Đánh dấu khách đã gửi lại hợp đồng đã ký hay chưa (cột da_nhan_lai)."""
    try:
        sh = _open_sheet()
        if not sh:
            return False
        ws = _worksheet(sh, "Contracts", CONTRACTS_HEADERS, create=True)
        row = _contract_row(ws, so_hd)
        if row is None:
            return False
        col = len(CONTRACTS_HEADERS)  # cột da_nhan_lai ở cuối
        if str(ws.cell(1, col).value or "").strip() != "da_nhan_lai":
            ws.update_cell(1, col, "da_nhan_lai")
        ws.update_cell(row, col, "Đã nhận" if received else "")
        _clear_cache()
        return True
    except Exception:
        return False
