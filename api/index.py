import json
import os
from http.server import BaseHTTPRequestHandler
from urllib.request import Request, urlopen
from urllib.error import HTTPError
from datetime import datetime, timezone, timedelta

APP_ID = os.environ.get("FEISHU_APP_ID", "")
APP_SECRET = os.environ.get("FEISHU_APP_SECRET", "")
SPREADSHEET_TOKEN = os.environ.get("SPREADSHEET_TOKEN", "")
SHEET_ID = os.environ.get("SHEET_ID", "")

EXCEL_EPOCH_OFFSET = 25569
BEIJING = timezone(timedelta(hours=8))

STYLE_CACHE = None
DATA_CACHE = None

COLUMNS = ["序号", "物料号", "物料名称", "供应商", "单位", "移动类型", "数量",
           "操作时间", "接收人", "提需人", "软/硬件版本号", "照片凭证", "批次",
           "经手人", "是否更新系统帐", "是否已系统验收", "是否已系统结算", "备注",
           "BPM流程", "系统数据", "日期"]
LAST_COL = "U"

def ts_to_excel(unix_ts_ms):
    if not unix_ts_ms or unix_ts_ms == 0:
        return None
    unix_ts_s = unix_ts_ms / 1000.0
    return unix_ts_s / 86400.0 + EXCEL_EPOCH_OFFSET

def fmt_cell(field_name, value):
    if value is None:
        return {"type": "Empty"}
    if field_name == "日期" or field_name == "操作时间":
        if isinstance(value, str):
            try:
                dt = datetime.strptime(value, "%Y-%m-%d %H:%M:%S" if ":" in value[10:] else "%Y-%m-%d")
                dt = dt.replace(tzinfo=BEIJING)
                return {"type": "Number", "value": dt.timestamp() / 86400.0 + EXCEL_EPOCH_OFFSET}
            except:
                return {"type": "String", "value": str(value)}
        return {"type": "Empty"}
    if field_name in ("序号", "数量"):
        try:
            num = float(value)
            if num == int(num):
                return {"type": "Number", "value": int(num)}
            return {"type": "Number", "value": num}
        except:
            return {"type": "String", "value": str(value)}
    return {"type": "String", "value": str(value)}

def get_tenant_token():
    body = json.dumps({"app_id": APP_ID, "app_secret": APP_SECRET}).encode()
    req = Request("https://open.feishu.cn/open-apis/auth/v3/tenant_access_token/internal",
                  data=body, headers={"Content-Type": "application/json"}, method="POST")
    resp = urlopen(req, timeout=10)
    data = json.loads(resp.read().decode())
    if data.get("code") != 0:
        raise Exception("Token failed: " + json.dumps(data))
    return data["tenant_access_token"]

def api_call(token, method, path, body=None):
    url = f"https://open.feishu.cn/open-apis{path}"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    data = json.dumps(body).encode() if body else None
    req = Request(url, data=data, headers=headers, method=method)
    resp = urlopen(req, timeout=30)
    return json.loads(resp.read().decode())

def ensure_styles(token):
    global STYLE_CACHE
    if STYLE_CACHE is not None:
        return
    STYLE_CACHE = True
    style_map = {}
    for col_name, fmt in [("日期", "yyyy-MM-dd"), ("操作时间", "yyyy-MM-dd HH:mm:ss"),
                           ("序号", "0"), ("数量", "0")]:
        if col_name in COLUMNS:
            col_letter = chr(65 + COLUMNS.index(col_name))
            style_map[col_letter] = {"formatter": fmt}
    if not style_map:
        return
    styles_payload = {col: {"style": fmt, "range": f"{col}2:{col}5000"} for col, fmt in style_map.items()}
    api_call(token, "PUT", f"/sheets/v2/spreadsheets/{SPREADSHEET_TOKEN}/style",
             {"appendStyle": styles_payload})

def ensure_data(token):
    global DATA_CACHE
    if DATA_CACHE is not None:
        return DATA_CACHE
    resp = api_call(token, "GET",
                    f"/sheets/v2/spreadsheets/{SPREADSHEET_TOKEN}/values/{SHEET_ID}!A1:A5000")
    if resp.get("code") == 0:
        DATA_CACHE = {}
        for row in resp.get("data", {}).get("valueRange", {}).get("values", []):
            if row:
                DATA_CACHE[str(row[0])] = True
    return DATA_CACHE

def find_next_row(token):
    resp = api_call(token, "GET",
                    f"/sheets/v2/spreadsheets/{SPREADSHEET_TOKEN}/values/{SHEET_ID}!A1:A5000")
    if resp.get("code") != 0:
        raise Exception("Read failed: " + json.dumps(resp))
    values = resp.get("data", {}).get("valueRange", {}).get("values", [])
    row = 2
    for v in values:
        if v and v[0]:
            try:
                idx = int(v[0])
                if idx >= row:
                    row = idx + 1
            except:
                pass
    return row

def write_row(token, row, values):
    body = {
        "valueRange": {
            "range": f"{SHEET_ID}!A{row}:{LAST_COL}{row}",
            "values": [values]
        }
    }
    resp = api_call(token, "PUT",
                    f"/sheets/v2/spreadsheets/{SPREADSHEET_TOKEN}/values", body)
    if resp.get("code") != 0:
        raise Exception("Write failed: " + json.dumps(resp))

def extract_payload(raw_body):
    if isinstance(raw_body, str):
        try:
            raw_body = json.loads(raw_body)
        except:
            return None
    if isinstance(raw_body, dict):
        for key in ("body", "event", "payload", "value"):
            if key in raw_body and isinstance(raw_body[key], dict):
                return raw_body[key]
        if "data" in raw_body:
            d = raw_body["data"]
            if isinstance(d, dict):
                if "object" in d:
                    return d["object"]
                return d
            if isinstance(d, str):
                try:
                    d = json.loads(d)
                    return d.get("object", d)
                except:
                    pass
        return raw_body
    return None

def do_sync(raw_body):
    token = get_tenant_token()
    payload = extract_payload(raw_body)
    if not payload:
        raise Exception("No valid payload")
    ensure_styles(token)
    data_map = ensure_data(token)
    seq_val = str(payload.get("序号", ""))
    if seq_val and seq_val in data_map:
        row = int(seq_val)
    else:
        row = find_next_row(token)
    values = []
    for col in COLUMNS:
        val = payload.get(col)
        cell = fmt_cell(col, val)
        values.append(cell)
    write_row(token, row, values)
    return row

class handler(BaseHTTPRequestHandler):
    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()

    def do_POST(self):
        length = int(self.headers.get("Content-Length", 0))
        raw = self.rfile.read(length).decode("utf-8") if length else "{}"
        try:
            body = json.loads(raw) if raw.strip() else {}
        except:
            body = {}
        try:
            row = do_sync(body)
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.end_headers()
            self.wfile.write(json.dumps({"success": True, "row": row}).encode())
        except Exception as e:
            self.send_response(500)
            self.send_header("Content-Type", "application/json")
            self.end_headers()
            self.wfile.write(json.dumps({"success": False, "error": str(e)}).encode())

    def log_message(self, format, *args):
        pass
