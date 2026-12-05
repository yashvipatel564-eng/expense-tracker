"""Local HTTP server using expenses.xlsx as the database for Expense Tracker."""

from __future__ import annotations

import csv
import io
import json
import os
import sys
import tempfile
import time
import webbrowser
from http import HTTPStatus
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse

import excel_db

BASE_DIR = Path(__file__).resolve().parent
EXCEL_PATH = BASE_DIR / "expenses.xlsx"
HOST = "127.0.0.1"
PORT = int(os.environ.get("PORT", "8080"))


class ExpenseHandler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(BASE_DIR), **kwargs)

    def end_headers(self) -> None:
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def _send_json(self, status: int, payload: dict) -> None:
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _read_json_body(self) -> dict:
        length = int(self.headers.get("Content-Length", "0"))
        raw = self.rfile.read(length) if length > 0 else b"{}"
        return json.loads(raw.decode("utf-8"))

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/api/expenses":
            try:
                expenses = excel_db.load_all(EXCEL_PATH)
                self._send_json(HTTPStatus.OK, {"expenses": expenses, "file": EXCEL_PATH.name})
            except Exception as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})
            return

        if parsed.path == "/api/export":
            try:
                excel_db.load_all(EXCEL_PATH)
                data = EXCEL_PATH.read_bytes()
                self.send_response(HTTPStatus.OK)
                self.send_header(
                    "Content-Type",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
                self.send_header("Content-Disposition", f'attachment; filename="{EXCEL_PATH.name}"')
                self.send_header("Content-Length", str(len(data)))
                self.end_headers()
                self.wfile.write(data)
            except Exception as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})
            return

        super().do_GET()

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/api/expenses":
            try:
                payload = self._read_json_body()
                title = str(payload.get("title", "")).strip()
                category = str(payload.get("category", "Other")).strip() or "Other"
                date = str(payload.get("date", "")).strip()
                amount = float(payload.get("amount", 0))
            except (ValueError, TypeError, json.JSONDecodeError):
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": "Invalid expense payload."})
                return

            if not title or amount <= 0 or not date:
                self._send_json(
                    HTTPStatus.BAD_REQUEST,
                    {"error": "Please fill in the title, a valid amount, and the date."},
                )
                return

            item = {
                "id": int(payload.get("id") or int(time.time() * 1000)),
                "title": title,
                "category": category if category in excel_db.CATEGORIES else "Other",
                "date": date,
                "amount": int(amount) if amount.is_integer() else round(amount, 2),
            }

            try:
                expenses = excel_db.add_expense(EXCEL_PATH, item)
                self._send_json(HTTPStatus.CREATED, {"expense": item, "expenses": expenses})
            except PermissionError:
                self._send_json(
                    HTTPStatus.CONFLICT,
                    {"error": f"{EXCEL_PATH.name} is open in Excel. Close it and try again."},
                )
            except Exception as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})
            return

        if parsed.path == "/api/import":
            length = int(self.headers.get("Content-Length", "0"))
            if length <= 0:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": "Empty file upload."})
                return
            data = self.rfile.read(length)
            if data[:2] != b"PK":
                # Also support CSV exported from offline mode
                try:
                    text = data.decode("utf-8-sig")
                    reader = csv.DictReader(io.StringIO(text))
                    imported = []
                    for idx, row in enumerate(reader, start=1):
                        title = str(row.get("Title", "")).strip()
                        amount = float(row.get("Amount", 0))
                        if not title or amount <= 0:
                            continue
                        cat = str(row.get("Category", "Other")).strip() or "Other"
                        imported.append(
                            {
                                "id": int(float(row.get("ID") or (int(time.time() * 1000) + idx))),
                                "title": title,
                                "category": cat if cat in excel_db.CATEGORIES else "Other",
                                "date": str(row.get("Date", "")).strip(),
                                "amount": int(amount) if amount.is_integer() else round(amount, 2),
                            }
                        )
                    expenses = excel_db.replace_all(EXCEL_PATH, imported)
                    self._send_json(HTTPStatus.OK, {"expenses": expenses, "count": len(expenses)})
                    return
                except PermissionError:
                    self._send_json(
                        HTTPStatus.CONFLICT,
                        {"error": f"{EXCEL_PATH.name} is open in Excel. Close it and try again."},
                    )
                    return
                except Exception as exc:
                    self._send_json(HTTPStatus.BAD_REQUEST, {"error": f"Could not read file: {exc}"})
                    return

            fd, tmp_name = tempfile.mkstemp(prefix=".import_", suffix=".xlsx", dir=str(BASE_DIR))
            os.close(fd)
            tmp_path = Path(tmp_name)
            try:
                tmp_path.write_bytes(data)
                imported = excel_db.read_expenses_xlsx(tmp_path)
                expenses = excel_db.replace_all(EXCEL_PATH, imported)
                self._send_json(HTTPStatus.OK, {"expenses": expenses, "count": len(expenses)})
            except PermissionError:
                self._send_json(
                    HTTPStatus.CONFLICT,
                    {"error": f"{EXCEL_PATH.name} is open in Excel. Close it and try again."},
                )
            except Exception as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": f"Could not read Excel file: {exc}"})
            finally:
                if tmp_path.exists():
                    try:
                        tmp_path.unlink()
                    except OSError:
                        pass
            return

        self._send_json(HTTPStatus.NOT_FOUND, {"error": "Not found."})

    def do_DELETE(self) -> None:
        parsed = urlparse(self.path)
        prefix = "/api/expenses/"
        if parsed.path.startswith(prefix):
            id_part = parsed.path[len(prefix):].strip("/")
            try:
                expense_id = int(id_part)
            except ValueError:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": "Invalid expense ID."})
                return

            try:
                expenses = excel_db.delete_expense(EXCEL_PATH, expense_id)
                self._send_json(HTTPStatus.OK, {"expenses": expenses})
            except PermissionError:
                self._send_json(
                    HTTPStatus.CONFLICT,
                    {"error": f"{EXCEL_PATH.name} is open in Excel. Close it and try again."},
                )
            except Exception as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})
            return

        self._send_json(HTTPStatus.NOT_FOUND, {"error": "Not found."})


def _start_server() -> ThreadingHTTPServer:
    env_port = os.environ.get("PORT")
    candidates = [int(env_port)] if env_port else [8080, 5050, 5501, 8765, 9090, 3000, 4000, 0]
    last_err: OSError | None = None
    for port in candidates:
        try:
            return ThreadingHTTPServer((HOST, port), ExpenseHandler)
        except OSError as exc:
            last_err = exc
            if port == 0:
                raise
            print(f"Port {port} unavailable ({exc}); trying another port...")
    assert last_err is not None
    raise last_err


def main() -> None:
    excel_db.load_all(EXCEL_PATH)
    try:
        server = _start_server()
    except OSError as exc:
        print(f"Could not start local server: {exc}")
        print("Try running as Administrator or allow Python through Windows Firewall.")
        return

    actual_port = server.server_address[1]
    url = f"http://{HOST}:{actual_port}"
    print(f"Expense Tracker running at {url} (Excel DB: {EXCEL_PATH})")
    if "--open" in sys.argv[1:]:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping server.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
