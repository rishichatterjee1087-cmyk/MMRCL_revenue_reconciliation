from __future__ import annotations

import html
import io
import re
import uuid
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Iterable

import pandas as pd


HOST = "127.0.0.1"
PORT = 8000
OUTPUT_DIR = Path("web_reconciliation_output")
MAX_UPLOAD_BYTES = 200 * 1024 * 1024


def normalize_header(value) -> str:
    value = "" if pd.isna(value) else str(value)
    return re.sub(r"[^a-z0-9]+", "", value.strip().lower())


def normalize_ticket_id(value) -> str:
    if pd.isna(value):
        return ""
    value = str(value).strip()
    if value.endswith(".0"):
        value = value[:-2]
    return value.upper()


def looks_like_ticket(series: pd.Series) -> pd.Series:
    return series.str.match(r"^T\d+$", na=False)


def has_transaction_id(series: pd.Series) -> pd.Series:
    return series.fillna("").astype(str).str.strip().ne("")


def keep_settled_transaction_section(df: pd.DataFrame) -> pd.DataFrame:
    section_markers = {"REFUND TRANSACTIONS", "CHARGEBACK TRANSACTIONS", "NOTES"}
    first_column = df.iloc[:, 0].fillna("").astype(str).str.strip().str.upper()
    marker_rows = first_column[first_column.isin(section_markers)]
    if marker_rows.empty:
        return df
    return df.iloc[: marker_rows.index[0]].copy()


def find_column(columns: Iterable, candidates: set[str]) -> str | None:
    for column in columns:
        if normalize_header(column) in candidates:
            return column
    return None


def read_excel_with_required_columns(
    content: bytes,
    required: dict[str, set[str]],
    label: str,
) -> tuple[pd.DataFrame, dict[str, str], str]:
    excel_file = pd.ExcelFile(io.BytesIO(content))
    checked: list[str] = []

    for sheet_name in excel_file.sheet_names:
        for header_row in range(10):
            try:
                df = pd.read_excel(
                    excel_file,
                    sheet_name=sheet_name,
                    header=header_row,
                    dtype=str,
                )
            except Exception:
                continue

            columns = {key: find_column(df.columns, candidates) for key, candidates in required.items()}
            checked.append(f"{sheet_name} row {header_row + 1}")
            if all(columns.values()):
                return df, columns, sheet_name

    expected = ", ".join(required)
    raise ValueError(
        f"Could not find {expected} columns in {label}. "
        f"Checked the first 10 rows of each sheet: {', '.join(checked)}."
    )


def build_reconciliation_workbook(bookticket_content: bytes, ref_content: bytes) -> tuple[bytes, dict[str, int]]:
    book_required = {
        "ticket_no": {"ticketno"},
        "status": {"status"},
    }
    ref_required = {
        "ref_1": {"ref1", "reference1"},
    }

    book, book_columns, book_sheet = read_excel_with_required_columns(
        bookticket_content,
        book_required,
        "BookTicket file",
    )
    ref, ref_columns, ref_sheet = read_excel_with_required_columns(
        ref_content,
        ref_required,
        "Ref 1 file",
    )

    book = book.copy()
    ref = keep_settled_transaction_section(ref.copy())
    book["transaction_id"] = book[book_columns["ticket_no"]].map(normalize_ticket_id)
    book["status_norm"] = book[book_columns["status"]].fillna("").str.strip().str.lower()
    ref["transaction_id"] = ref[ref_columns["ref_1"]].map(normalize_ticket_id)

    book_tickets = book[has_transaction_id(book["transaction_id"])].copy()
    ref_tickets = ref[has_transaction_id(ref["transaction_id"])].copy()

    book_columns_to_keep = [
        "transaction_id",
        book_columns["ticket_no"],
        book_columns["status"],
    ]
    book_columns_to_keep.extend(
        column
        for column in ["created_at", "updated_at", "amount", "booking_time", "valid_till", "requested_from"]
        if column in book_tickets.columns and column not in book_columns_to_keep
    )

    ref_columns_to_keep = ["transaction_id", ref_columns["ref_1"]]
    ref_columns_to_keep.extend(
        column
        for column in [
            "Biller Id",
            "Bank Id",
            "Bank Ref. No.",
            "PGI Ref. No.",
            "Date of Txn",
            "Settlement Date",
            "Gross Amount(Rs.Ps)",
            "Net Amount(Rs.Ps)",
        ]
        if column in ref_tickets.columns and column not in ref_columns_to_keep
    )

    merged = ref_tickets[ref_columns_to_keep].merge(
        book_tickets[book_columns_to_keep],
        on="transaction_id",
        how="left",
        suffixes=("_ref", "_bookticket"),
    )

    status_column = book_columns["status"]
    status_norm = merged[status_column].fillna("").str.strip().str.lower()
    reconciled_booked = merged[merged[status_column].notna()].copy()
    status_not_booked = merged[(merged[status_column].notna()) & (status_norm != "booked")].copy()
    missing_in_bookticket = merged[merged[status_column].isna()].copy()

    summary_items = [
        ("BookTicket sheet used", book_sheet),
        ("Ref 1 sheet used", ref_sheet),
        ("BookTicket ticket rows", len(book_tickets)),
        ("BookTicket unique ticket IDs", book_tickets["transaction_id"].nunique()),
        ("Ref 1 ticket rows", len(ref_tickets)),
        ("Ref 1 unique ticket IDs", ref_tickets["transaction_id"].nunique()),
        ("Reconciled booked rows", len(reconciled_booked)),
        ("Reconciled booked unique ticket IDs", reconciled_booked["transaction_id"].nunique()),
        ("Status not booked rows", len(status_not_booked)),
        ("Status not booked unique ticket IDs", status_not_booked["transaction_id"].nunique()),
        ("Missing in BookTicket rows", len(missing_in_bookticket)),
        ("Missing in BookTicket unique ticket IDs", missing_in_bookticket["transaction_id"].nunique()),
    ]
    summary = pd.DataFrame(summary_items, columns=["metric", "value"])

    status_counts = (
        status_not_booked[status_column]
        .fillna("(blank)")
        .value_counts()
        .rename_axis("status")
        .reset_index(name="count")
    )

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        reconciled_booked.to_excel(writer, sheet_name="Reconciled_Booked", index=False)
        status_not_booked.to_excel(writer, sheet_name="Status_Not_Booked", index=False)
        missing_in_bookticket.to_excel(writer, sheet_name="Missing_In_BookTicket", index=False)
        status_counts.to_excel(writer, sheet_name="Status_Counts", index=False)

    counts = {
        "bookticket_rows": len(book_tickets),
        "ref_rows": len(ref_tickets),
        "booked": len(reconciled_booked),
        "not_booked": len(status_not_booked),
        "missing": len(missing_in_bookticket),
    }
    return output.getvalue(), counts


def parse_multipart(body: bytes, content_type: str) -> dict[str, bytes]:
    match = re.search(r"boundary=(?P<boundary>[^;]+)", content_type)
    if not match:
        raise ValueError("Upload request is missing a multipart boundary.")

    boundary = match.group("boundary").strip('"').encode()
    delimiter = b"--" + boundary
    files: dict[str, bytes] = {}

    for part in body.split(delimiter):
        part = part.strip()
        if not part or part == b"--":
            continue
        if part.endswith(b"--"):
            part = part[:-2].strip()
        if b"\r\n\r\n" not in part:
            continue

        raw_headers, content = part.split(b"\r\n\r\n", 1)
        content = content.rstrip(b"\r\n")
        headers = raw_headers.decode("utf-8", errors="replace")
        name_match = re.search(r'name="([^"]+)"', headers)
        filename_match = re.search(r'filename="([^"]*)"', headers)
        if name_match and filename_match and filename_match.group(1):
            files[name_match.group(1)] = content

    return files


def render_page(message: str = "", result_link: str = "", counts: dict[str, int] | None = None) -> bytes:
    escaped_message = html.escape(message)
    result_html = ""
    if result_link and counts:
        result_html = f"""
        <section class="result">
          <div class="counts">
            <div><span>{counts["booked"]}</span><small>Reconciled booked</small></div>
            <div><span>{counts["not_booked"]}</span><small>Status not booked</small></div>
            <div><span>{counts["missing"]}</span><small>Missing in BookTicket</small></div>
          </div>
          <a class="download" href="{html.escape(result_link)}">Download result workbook</a>
        </section>
        """

    notice = f'<p class="notice">{escaped_message}</p>' if message else ""
    page = f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Ticket Reconciliation</title>
  <style>
    :root {{
      color-scheme: light;
      --ink: #202124;
      --muted: #5f6368;
      --line: #d7dce2;
      --accent: #146c5f;
      --accent-dark: #0f5148;
      --surface: #ffffff;
      --page: #f5f7f9;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: Arial, Helvetica, sans-serif;
      background: var(--page);
      color: var(--ink);
    }}
    main {{
      width: min(920px, calc(100% - 32px));
      margin: 40px auto;
    }}
    h1 {{
      margin: 0 0 8px;
      font-size: 30px;
      line-height: 1.2;
      letter-spacing: 0;
    }}
    .sub {{
      margin: 0 0 24px;
      color: var(--muted);
      font-size: 15px;
      line-height: 1.5;
    }}
    form, .result {{
      background: var(--surface);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 22px;
    }}
    .grid {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 16px;
    }}
    label {{
      display: block;
      font-weight: 700;
      margin-bottom: 8px;
    }}
    .field {{
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 16px;
      background: #fbfcfd;
      min-height: 116px;
    }}
    input[type=file] {{
      display: block;
      width: 100%;
      max-width: 100%;
      margin-top: 12px;
      font-size: 14px;
    }}
    .hint {{
      display: block;
      color: var(--muted);
      font-weight: 400;
      font-size: 13px;
      line-height: 1.4;
    }}
    button, .download {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      min-height: 42px;
      border: 0;
      border-radius: 6px;
      padding: 0 16px;
      background: var(--accent);
      color: white;
      font-weight: 700;
      text-decoration: none;
      cursor: pointer;
      margin-top: 18px;
    }}
    button:hover, .download:hover {{ background: var(--accent-dark); }}
    .notice {{
      padding: 12px 14px;
      border: 1px solid #e2c96f;
      background: #fff8d8;
      border-radius: 8px;
      margin: 0 0 16px;
    }}
    .result {{ margin-top: 18px; }}
    .counts {{
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 12px;
      margin-bottom: 4px;
    }}
    .counts div {{
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 14px;
      background: #fbfcfd;
    }}
    .counts span {{
      display: block;
      font-size: 24px;
      font-weight: 700;
      margin-bottom: 4px;
    }}
    .counts small {{
      color: var(--muted);
      font-size: 13px;
    }}
    @media (max-width: 720px) {{
      main {{ margin: 24px auto; }}
      .grid, .counts {{ grid-template-columns: 1fr; }}
      h1 {{ font-size: 24px; }}
    }}
  </style>
</head>
<body>
  <main>
    <h1>Ticket Reconciliation</h1>
    <p class="sub">Upload a BookTicket Excel file with <strong>ticket_no</strong> and <strong>status</strong>, plus another Excel file with <strong>Ref. 1</strong>. The app splits the matched rows into booked, not booked, and missing lists.</p>
    {notice}
    <form method="post" action="/reconcile" enctype="multipart/form-data">
      <div class="grid">
        <div class="field">
          <label for="bookticket">BookTicket Excel</label>
          <span class="hint">Required columns: ticket_no, status</span>
          <input id="bookticket" name="bookticket" type="file" accept=".xlsx,.xls" required>
        </div>
        <div class="field">
          <label for="ref_file">Ref 1 Excel</label>
          <span class="hint">Required column: Ref. 1 or Ref 1</span>
          <input id="ref_file" name="ref_file" type="file" accept=".xlsx,.xls" required>
        </div>
      </div>
      <button type="submit">Reconcile Files</button>
    </form>
    {result_html}
  </main>
</body>
</html>"""
    return page.encode("utf-8")


class ReconciliationHandler(BaseHTTPRequestHandler):
    def do_GET(self) -> None:
        if self.path == "/" or self.path.startswith("/?"):
            self.send_html(render_page())
            return

        if self.path.startswith("/download/"):
            filename = self.path.rsplit("/", 1)[-1]
            if not re.fullmatch(r"result-[a-f0-9-]+\.xlsx", filename):
                self.send_error(HTTPStatus.NOT_FOUND)
                return
            path = OUTPUT_DIR / filename
            if not path.exists():
                self.send_error(HTTPStatus.NOT_FOUND)
                return
            content = path.read_bytes()
            self.send_response(HTTPStatus.OK)
            self.send_header(
                "Content-Type",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
            self.send_header("Content-Length", str(len(content)))
            self.end_headers()
            self.wfile.write(content)
            return

        self.send_error(HTTPStatus.NOT_FOUND)

    def do_POST(self) -> None:
        if self.path != "/reconcile":
            self.send_error(HTTPStatus.NOT_FOUND)
            return

        try:
            content_length = int(self.headers.get("Content-Length", "0"))
            if content_length <= 0:
                raise ValueError("No files were uploaded.")
            if content_length > MAX_UPLOAD_BYTES:
                raise ValueError("Upload is too large. Keep both files under 200 MB total.")

            body = self.rfile.read(content_length)
            files = parse_multipart(body, self.headers.get("Content-Type", ""))
            if "bookticket" not in files or "ref_file" not in files:
                raise ValueError("Please upload both Excel files.")

            workbook, counts = build_reconciliation_workbook(files["bookticket"], files["ref_file"])
            OUTPUT_DIR.mkdir(exist_ok=True)
            filename = f"result-{datetime.now():%Y%m%d-%H%M%S}-{uuid.uuid4()}.xlsx"
            (OUTPUT_DIR / filename).write_bytes(workbook)

            self.send_html(
                render_page(
                    message="Reconciliation complete.",
                    result_link=f"/download/{filename}",
                    counts=counts,
                )
            )
        except Exception as exc:
            self.send_html(render_page(message=str(exc)), status=HTTPStatus.BAD_REQUEST)

    def send_html(self, content: bytes, status: HTTPStatus = HTTPStatus.OK) -> None:
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)

    def log_message(self, format: str, *args) -> None:
        print(f"{self.address_string()} - {format % args}")


def main() -> None:
    OUTPUT_DIR.mkdir(exist_ok=True)
    server = ThreadingHTTPServer((HOST, PORT), ReconciliationHandler)
    print(f"Ticket reconciliation app running at http://{HOST}:{PORT}")
    print("Press Ctrl+C to stop the server.")
    server.serve_forever()


if __name__ == "__main__":
    main()
