import json
import os
import random
import socket
import sys
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from xml.etree import ElementTree
from urllib.parse import parse_qs, urlparse


HOST = os.environ.get("CARPOOL_HOST", "0.0.0.0")
PORT = int(os.environ.get("CARPOOL_PORT", "8000"))
ALLOWED_ORIGIN = os.environ.get("CARPOOL_ALLOWED_ORIGIN", "*").strip() or "*"
BASE_DIR = Path(__file__).resolve().parent
INDEX_FILE = BASE_DIR / "test.html"

AADHAAR_MOBILE_MAP = {
    "123412341234": "9876543210",
    "432143214321": "9123456780",
}

PAN_MOBILE_MAP = {
    "ABCDE1234F": "9876543210",
    "PQRSX6789L": "9123456780",
}

DEFAULT_DB_XLSX = Path(r"C:\Users\seela\Downloads\members_sample_100.xlsx")
DB_XLSX_PATH = Path(os.environ.get("CARPOOL_DB_XLSX", str(DEFAULT_DB_XLSX)))
MEMBERS = []
MEMBER_COLS = {}

STATE = {
    "otp_by_login": {},
    "rides": [],
    "ride_requests": [],
    "bookings": [],
    "messages_by_booking": {},
    "next_ride_id": 1,
    "next_request_id": 1,
    "next_booking_id": 1,
}


def json_response(handler, status, payload):
    body = json.dumps(payload).encode("utf-8")
    handler.send_response(status)
    add_cors_headers(handler)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Content-Length", str(len(body)))
    handler.end_headers()
    handler.wfile.write(body)


def text_response(handler, status, content, content_type="text/html; charset=utf-8"):
    body = content.encode("utf-8")
    handler.send_response(status)
    add_cors_headers(handler)
    handler.send_header("Content-Type", content_type)
    handler.send_header("Content-Length", str(len(body)))
    handler.end_headers()
    handler.wfile.write(body)


def add_cors_headers(handler):
    if ALLOWED_ORIGIN == "*":
        handler.send_header("Access-Control-Allow-Origin", "*")
    else:
        origin = handler.headers.get("Origin", "")
        allowed = origin if origin == ALLOWED_ORIGIN else ALLOWED_ORIGIN
        handler.send_header("Access-Control-Allow-Origin", allowed)
        handler.send_header("Vary", "Origin")
    handler.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
    handler.send_header("Access-Control-Allow-Headers", "Content-Type, Authorization")


def bad_request(handler, message):
    json_response(handler, 400, {"ok": False, "error": message})


def not_found(handler):
    json_response(handler, 404, {"ok": False, "error": "Not found"})


def parse_json(handler):
    length = int(handler.headers.get("Content-Length", "0"))
    raw = handler.rfile.read(length) if length else b"{}"
    return json.loads(raw.decode("utf-8") or "{}")


def _xlsx_ns_tag(local):
    return f"{{http://schemas.openxmlformats.org/spreadsheetml/2006/main}}{local}"


def _rels_ns_tag(local):
    return f"{{http://schemas.openxmlformats.org/package/2006/relationships}}{local}"


def _col_to_index(col_letters):
    value = 0
    for ch in col_letters:
        if "A" <= ch <= "Z":
            value = value * 26 + (ord(ch) - ord("A") + 1)
    return value - 1


def _cell_ref_to_indices(ref):
    col = ""
    row = ""
    for ch in ref:
        if ch.isalpha():
            col += ch.upper()
        elif ch.isdigit():
            row += ch
    if not col or not row:
        return None, None
    return int(row) - 1, _col_to_index(col)


def read_xlsx_rows(path: Path, max_rows=10000):
    if not path.exists():
        raise FileNotFoundError(str(path))

    with zipfile.ZipFile(path, "r") as zf:
        shared_strings = []
        try:
            ss_root = ElementTree.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.findall(_xlsx_ns_tag("si")):
                texts = []
                for t in si.findall(".//" + _xlsx_ns_tag("t")):
                    if t.text:
                        texts.append(t.text)
                shared_strings.append("".join(texts))
        except KeyError:
            shared_strings = []

        wb_root = ElementTree.fromstring(zf.read("xl/workbook.xml"))
        sheets = wb_root.find(_xlsx_ns_tag("sheets"))
        if sheets is None or not list(sheets):
            raise ValueError("No sheets found in workbook.")
        first_sheet = list(sheets)[0]
        rel_id = first_sheet.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")

        sheet_path = "xl/worksheets/sheet1.xml"
        if rel_id:
            rels_root = ElementTree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            for rel in rels_root.findall(_rels_ns_tag("Relationship")):
                if rel.attrib.get("Id") == rel_id:
                    target = (rel.attrib.get("Target") or "").lstrip("/")
                    if target:
                        sheet_path = "xl/" + target if not target.startswith("xl/") else target
                    break

        sheet_root = ElementTree.fromstring(zf.read(sheet_path))
        sheet_data = sheet_root.find(_xlsx_ns_tag("sheetData"))
        if sheet_data is None:
            return []

        rows_out = []
        for row in sheet_data.findall(_xlsx_ns_tag("row")):
            if len(rows_out) >= max_rows:
                break
            cells = {}
            max_col = -1
            for c in row.findall(_xlsx_ns_tag("c")):
                ref = c.attrib.get("r", "")
                _, c_i = _cell_ref_to_indices(ref)
                if c_i is None:
                    continue
                max_col = max(max_col, c_i)
                cell_type = c.attrib.get("t", "")
                value = ""
                if cell_type == "s":
                    v = c.find(_xlsx_ns_tag("v"))
                    if v is not None and v.text is not None:
                        idx = int(v.text)
                        value = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
                elif cell_type == "inlineStr":
                    t = c.find(".//" + _xlsx_ns_tag("t"))
                    value = t.text if (t is not None and t.text is not None) else ""
                else:
                    v = c.find(_xlsx_ns_tag("v"))
                    value = v.text if (v is not None and v.text is not None) else ""
                cells[c_i] = value.strip()

            if max_col < 0:
                continue
            row_values = ["" for _ in range(max_col + 1)]
            for idx, val in cells.items():
                row_values[idx] = val
            rows_out.append(row_values)

        return rows_out


def _norm_digits(value):
    return "".join(ch for ch in (value or "").strip() if ch.isdigit())


def _norm_pan(value):
    return (value or "").strip().upper()


def find_member_columns(headers):
    normalized = [(h or "").strip().lower() for h in headers]

    def pick(*candidates):
        for cand in candidates:
            for i, h in enumerate(normalized):
                if h == cand:
                    return i
        for cand in candidates:
            for i, h in enumerate(normalized):
                if cand in h:
                    return i
        return None

    return {
        "aadhaar": pick("aadhaar", "aadhar", "aadhaar number", "aadhar number", "uidai"),
        "pan": pick("pan", "pan number"),
        "mobile": pick("mobile", "mobile number", "phone", "phone number", "contact", "contact number"),
        "name": pick("name", "full name", "member name"),
        "email": pick("email", "gmail", "e-mail"),
    }


def load_members_from_excel(path: Path):
    rows = read_xlsx_rows(path)
    if not rows:
        return [], {}

    header_row = None
    header_index = 0
    for i, r in enumerate(rows):
        if any((cell or "").strip() for cell in r):
            header_row = r
            header_index = i
            break
    if header_row is None:
        return [], {}

    cols = find_member_columns(header_row)
    if cols.get("aadhaar") is None or cols.get("pan") is None or cols.get("mobile") is None:
        raise ValueError("Excel missing required columns (need Aadhaar, PAN, Mobile).")

    members = []
    for r in rows[header_index + 1:]:
        def get(idx):
            return r[idx].strip() if idx is not None and idx < len(r) and r[idx] is not None else ""

        member = {
            "aadhaar": _norm_digits(get(cols["aadhaar"])),
            "pan": _norm_pan(get(cols["pan"])),
            "mobile": _norm_digits(get(cols["mobile"])),
            "name": get(cols.get("name")),
            "email": get(cols.get("email")),
        }
        if member["aadhaar"] and member["pan"] and member["mobile"]:
            members.append(member)

    return members, cols


def validate_linked_mobile(mobile, aadhaar, pan):
    mobile_n = _norm_digits(mobile)
    aadhaar_n = _norm_digits(aadhaar)
    pan_n = _norm_pan(pan)

    # Prefer Excel database if loaded
    if MEMBERS:
        matches_aadhaar = [m for m in MEMBERS if m["aadhaar"] == aadhaar_n]
        if not matches_aadhaar:
            return False, "Aadhaar number not found in member database."

        matches_pan = [m for m in matches_aadhaar if m["pan"] == pan_n]
        if not matches_pan:
            return False, "PAN does not match the provided Aadhaar in member database."

        member = matches_pan[0]
        if member["mobile"] != mobile_n:
            return False, "The entered mobile number does not match the number linked with Aadhaar and PAN."

        return True, ""

    # Fallback: demo maps
    aadhaar_mobile = AADHAAR_MOBILE_MAP.get(aadhaar_n)
    pan_mobile = PAN_MOBILE_MAP.get(pan_n)

    if not aadhaar_mobile:
        return False, "Aadhaar number not found in demo verification records."
    if not pan_mobile:
        return False, "PAN number not found in demo verification records."
    if aadhaar_mobile != pan_mobile:
        return False, "Aadhaar and PAN are not linked to the same mobile number."
    if mobile_n != aadhaar_mobile:
        return False, "The entered mobile number does not match the number linked with Aadhaar and PAN."

    return True, ""


class AppHandler(BaseHTTPRequestHandler):
    def do_OPTIONS(self):
        self.send_response(204)
        add_cors_headers(self)
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path

        if path == "/" or path == "/test.html":
            text_response(self, 200, INDEX_FILE.read_text(encoding="utf-8"))
            return

        if path == "/api/messages":
            booking_id = parse_qs(parsed.query).get("bookingId", [""])[0]
            if not booking_id:
                return bad_request(self, "bookingId is required.")
            messages = STATE["messages_by_booking"].get(int(booking_id), [])
            return json_response(self, 200, {"ok": True, "messages": messages})

        if path == "/api/bookings":
            query = parse_qs(parsed.query)
            booking_id = query.get("bookingId", [""])[0]
            if booking_id:
                try:
                    booking_id_int = int(booking_id)
                except ValueError:
                    return bad_request(self, "bookingId must be a number.")
                booking = next((b for b in STATE["bookings"] if b["id"] == booking_id_int), None)
                if not booking:
                    return bad_request(self, "Booking not found.")
                return json_response(self, 200, {"ok": True, "booking": booking})

            driver_name = query.get("driver", [""])[0].strip().lower()
            passenger_name = query.get("passenger", [""])[0].strip().lower()

            results = STATE["bookings"]
            if driver_name:
                results = [b for b in results if b["driver"].strip().lower() == driver_name]
            if passenger_name:
                results = [b for b in results if b["passenger"].strip().lower() == passenger_name]
            return json_response(self, 200, {"ok": True, "bookings": results})

        if path == "/api/ride-requests":
            query = parse_qs(parsed.query)
            request_id = query.get("requestId", [""])[0]
            if request_id:
                try:
                    request_id_int = int(request_id)
                except ValueError:
                    return bad_request(self, "requestId must be a number.")
                request_item = next((r for r in STATE["ride_requests"] if r["id"] == request_id_int), None)
                if not request_item:
                    return bad_request(self, "Request not found.")
                return json_response(self, 200, {"ok": True, "request": request_item})

            driver_name = query.get("driver", [""])[0].strip()
            if driver_name:
                requests = [
                    r for r in STATE["ride_requests"]
                    if r["driver"].strip().lower() == driver_name.lower() and r["status"] == "pending"
                ]
                return json_response(self, 200, {"ok": True, "requests": requests})

            return json_response(self, 200, {"ok": True, "requests": STATE["ride_requests"]})

        return not_found(self)

    def do_POST(self):
        parsed = urlparse(self.path)
        path = parsed.path

        try:
            data = parse_json(self)
        except json.JSONDecodeError:
            return bad_request(self, "Invalid JSON body.")

        if path == "/api/send-otp":
            login_id = data.get("loginId", "").strip()
            if not login_id:
                return bad_request(self, "loginId is required.")
            otp = str(random.randint(100000, 999999))
            STATE["otp_by_login"][login_id] = otp
            return json_response(self, 200, {"ok": True, "otp": otp})

        if path == "/api/verify-otp":
            login_id = data.get("loginId", "").strip()
            otp = data.get("otp", "").strip()
            if not login_id or not otp:
                return bad_request(self, "loginId and otp are required.")
            expected = STATE["otp_by_login"].get(login_id)
            if otp != expected:
                return bad_request(self, "Invalid OTP.")
            STATE["otp_by_login"].pop(login_id, None)
            return json_response(self, 200, {"ok": True})

        if path == "/api/verify-identity":
            mobile = data.get("mobile", "").strip()
            aadhaar = data.get("aadhaar", "").strip()
            pan = data.get("pan", "").strip().upper()
            linked, message = validate_linked_mobile(mobile, aadhaar, pan)
            if not linked:
                return bad_request(self, message)
            return json_response(self, 200, {"ok": True})

        if path == "/api/rides":
            linked, message = validate_linked_mobile(
                data.get("mobile", "").strip(),
                data.get("aadhaar", "").strip(),
                data.get("pan", "").strip().upper(),
            )
            if not linked:
                return bad_request(self, message)

            ride = {
                "id": STATE["next_ride_id"],
                "driver": data.get("driver", "").strip(),
                "mobile": data.get("mobile", "").strip(),
                "aadhaar": data.get("aadhaar", "").strip(),
                "pan": data.get("pan", "").strip().upper(),
                "vehicle": data.get("vehicle", "").strip(),
                "from": data.get("from", "").strip(),
                "to": data.get("to", "").strip(),
                "date": data.get("date", "").strip(),
                "seats": int(data.get("seats", 0)),
                "price": int(data.get("price", 0)),
            }
            if not all([ride["driver"], ride["vehicle"], ride["from"], ride["to"], ride["date"]]):
                return bad_request(self, "Missing required ride fields.")
            STATE["rides"].append(ride)
            STATE["next_ride_id"] += 1
            return json_response(self, 201, {"ok": True, "ride": ride})

        if path == "/api/rides/search":
            trip_from = data.get("from", "").strip().lower()
            trip_to = data.get("to", "").strip().lower()
            trip_date = data.get("date", "").strip()
            seats_required = int(data.get("seatsRequired", 0))

            results = [
                ride for ride in STATE["rides"]
                if ride["from"].strip().lower() == trip_from
                and ride["to"].strip().lower() == trip_to
                and ride["date"] == trip_date
                and ride["seats"] >= seats_required
            ]
            return json_response(self, 200, {"ok": True, "rides": results})

        if path == "/api/ride-requests":
            ride_id = int(data.get("rideId", 0))
            seats_requested = int(data.get("seatsRequested", 0))
            ride = next((item for item in STATE["rides"] if item["id"] == ride_id), None)
            if not ride:
                return bad_request(self, "Ride not found.")
            if seats_requested < 1:
                return bad_request(self, "seatsRequested must be at least 1.")
            if ride["seats"] < seats_requested:
                return bad_request(self, "Requested seats are not available.")

            linked, message = validate_linked_mobile(
                data.get("mobile", "").strip(),
                data.get("aadhaar", "").strip(),
                data.get("pan", "").strip().upper(),
            )
            if not linked:
                return bad_request(self, message)

            request_item = {
                "id": STATE["next_request_id"],
                "rideId": ride_id,
                "driver": ride["driver"],
                "passenger": data.get("passenger", "").strip(),
                "mobile": data.get("mobile", "").strip(),
                "aadhaar": data.get("aadhaar", "").strip(),
                "pan": data.get("pan", "").strip().upper(),
                "from": ride["from"],
                "to": ride["to"],
                "date": ride["date"],
                "seatsRequested": seats_requested,
                "price": ride["price"],
                "status": "pending",
            }
            if not request_item["passenger"]:
                return bad_request(self, "passenger is required.")

            STATE["ride_requests"].append(request_item)
            STATE["next_request_id"] += 1
            return json_response(self, 201, {"ok": True, "request": request_item})

        if path == "/api/ride-requests/respond":
            request_id = int(data.get("requestId", 0))
            action = data.get("action", "").strip().lower()
            if action not in {"accept", "reject"}:
                return bad_request(self, "action must be accept or reject.")

            request_item = next((r for r in STATE["ride_requests"] if r["id"] == request_id), None)
            if not request_item:
                return bad_request(self, "Request not found.")
            if request_item["status"] != "pending":
                return bad_request(self, f"Request already {request_item['status']}.")

            request_item["status"] = "accepted" if action == "accept" else "rejected"
            return json_response(self, 200, {"ok": True, "request": request_item})

        if path == "/api/bookings":
            request_id = int(data.get("requestId", 0))
            ride_id = int(data.get("rideId", 0))
            seats_booked = int(data.get("seatsBooked", 0))
            ride = next((item for item in STATE["rides"] if item["id"] == ride_id), None)
            if not ride:
                return bad_request(self, "Ride not found.")
            request_item = next((r for r in STATE["ride_requests"] if r["id"] == request_id), None)
            if not request_item:
                return bad_request(self, "Ride request not found.")
            if request_item["status"] != "accepted":
                return bad_request(self, "Driver has not accepted this request yet.")
            if request_item["rideId"] != ride_id:
                return bad_request(self, "Ride request does not match selected ride.")
            if seats_booked < 1 or ride["seats"] < seats_booked:
                return bad_request(self, "Requested seats are not available.")

            linked, message = validate_linked_mobile(
                data.get("mobile", "").strip(),
                data.get("aadhaar", "").strip(),
                data.get("pan", "").strip().upper(),
            )
            if not linked:
                return bad_request(self, message)

            ride["seats"] -= seats_booked
            booking = {
                "id": STATE["next_booking_id"],
                "requestId": request_id,
                "rideId": ride_id,
                "driver": ride["driver"],
                "passenger": data.get("passenger", "").strip(),
                "route": f'{ride["from"]} to {ride["to"]}',
                "date": ride["date"],
                "seatsBooked": seats_booked,
                "paymentMethod": data.get("paymentMethod", "").strip(),
                "status": "confirmed",
                "cancelledBy": "",
            }
            STATE["bookings"].append(booking)
            STATE["messages_by_booking"][booking["id"]] = [
                {"who": "Driver", "text": "Hello, I will reach the pickup point 10 minutes early."},
                {"who": "Passenger", "text": "Noted. I will be there on time."},
            ]
            request_item["status"] = "booked"
            STATE["next_booking_id"] += 1
            return json_response(self, 201, {"ok": True, "booking": booking, "ride": ride})

        if path == "/api/bookings/cancel":
            booking_id = int(data.get("bookingId", 0))
            who = data.get("who", "").strip()
            if who not in {"Driver", "Passenger"}:
                return bad_request(self, "who must be Driver or Passenger.")

            booking = next((b for b in STATE["bookings"] if b["id"] == booking_id), None)
            if not booking:
                return bad_request(self, "Booking not found.")
            if booking.get("status") == "cancelled":
                return bad_request(self, "Ride is already cancelled.")

            if who == "Driver" and booking["driver"].strip().lower() == "":
                return bad_request(self, "Invalid driver booking data.")
            if who == "Passenger" and booking["passenger"].strip().lower() == "":
                return bad_request(self, "Invalid passenger booking data.")

            ride = next((item for item in STATE["rides"] if item["id"] == booking["rideId"]), None)
            if ride:
                ride["seats"] += int(booking.get("seatsBooked", 0))

            booking["status"] = "cancelled"
            booking["cancelledBy"] = who

            request_item = next((r for r in STATE["ride_requests"] if r["id"] == booking.get("requestId")), None)
            if request_item:
                request_item["status"] = "cancelled"

            STATE["messages_by_booking"].setdefault(booking["id"], []).append(
                {"who": who, "text": "Ride cancelled."}
            )
            return json_response(self, 200, {"ok": True, "booking": booking, "ride": ride})

        if path == "/api/bookings/complete":
            booking_id = int(data.get("bookingId", 0))
            who = data.get("who", "").strip()
            if who not in {"Driver", "Passenger"}:
                return bad_request(self, "who must be Driver or Passenger.")

            booking = next((b for b in STATE["bookings"] if b["id"] == booking_id), None)
            if not booking:
                return bad_request(self, "Booking not found.")
            if booking.get("status") == "cancelled":
                return bad_request(self, "Cancelled ride cannot be marked completed.")
            if booking.get("status") == "completed":
                return bad_request(self, "Ride is already completed.")

            booking["status"] = "completed"
            booking["completedBy"] = who

            request_item = next((r for r in STATE["ride_requests"] if r["id"] == booking.get("requestId")), None)
            if request_item:
                request_item["status"] = "completed"

            STATE["messages_by_booking"].setdefault(booking["id"], []).append(
                {"who": who, "text": "Ride completed."}
            )
            return json_response(self, 200, {"ok": True, "booking": booking})

        if path == "/api/messages":
            booking_id = int(data.get("bookingId", 0))
            who = data.get("who", "").strip()
            text = data.get("text", "").strip()
            if booking_id not in STATE["messages_by_booking"]:
                return bad_request(self, "Booking not found.")
            if who not in {"Driver", "Passenger"} or not text:
                return bad_request(self, "who and text are required.")
            message = {"who": who, "text": text}
            STATE["messages_by_booking"][booking_id].append(message)
            return json_response(self, 201, {"ok": True, "message": message})

        return not_found(self)

    def log_message(self, format, *args):
        return


def get_lan_ip():
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sock:
            sock.connect(("8.8.8.8", 80))
            return sock.getsockname()[0]
    except OSError:
        return "127.0.0.1"


if __name__ == "__main__":
    try:
        MEMBERS, MEMBER_COLS = load_members_from_excel(DB_XLSX_PATH)
        print(f"Loaded {len(MEMBERS)} members from Excel: {DB_XLSX_PATH}", flush=True)
    except Exception as exc:
        print(f"Failed to load Excel database ({DB_XLSX_PATH}): {exc}", file=sys.stderr, flush=True)

    try:
        server = ThreadingHTTPServer((HOST, PORT), AppHandler)
    except OSError as exc:
        print(f"Failed to bind server on {HOST}:{PORT}: {exc}", file=sys.stderr, flush=True)
        raise

    lan_ip = get_lan_ip()
    if HOST == "0.0.0.0":
        print(f"Serving Carpool app at http://127.0.0.1:{PORT}", flush=True)
        print(f"LAN access URL: http://{lan_ip}:{PORT}", flush=True)
    else:
        print(f"Serving Carpool app at http://{HOST}:{PORT}", flush=True)
    server.serve_forever()
