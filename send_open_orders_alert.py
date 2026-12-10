"""
Sends an "Open Orders" summary email — Open <48H, At Risk, and Open >48H
combined — mirroring the exact SLA logic used in the dashboard (index.html
buildSlaRows()). Meant to run as a step in the same GitHub Actions workflow
that produces data.xlsx, right after extraction, so the numbers always match
what the dashboard shows.

Sends via Brevo's transactional email API (https://www.brevo.com) - free
tier, no domain/DNS verification needed, just a single verified sender email.

Required GitHub Secrets (Settings -> Secrets and variables -> Actions):
    BREVO_API_KEY       - API key from Brevo (SMTP & API -> API Keys)
    BREVO_SENDER_EMAIL   - the email address you verified as a Sender in Brevo
    ALERT_RECIPIENTS     - comma-separated list of recipient emails,
                            e.g. "person1@pw.live,person2@pw.live"

One-time Brevo setup:
    1. Sign up at https://app.brevo.com/signup
    2. Senders, Domains & Dedicated IPs -> Senders -> Add a Sender
       -> verify that email via the confirmation link Brevo sends it
    3. Profile icon (top-right) -> SMTP & API -> API Keys -> Generate a new API key
"""

import os
import sys
import glob
import json
import re
import urllib.request
import urllib.error
from datetime import datetime, date, timedelta, timezone

import openpyxl
import csv
import io

# Same published Google Sheet CSV link already used by the dashboard's own
# client-side index.html for WH remarks (Column A = Order No, Column B =
# Open Order remarks, Column C = TAT Breach remarks). Supabase isn't
# actually used for remarks in practice, so we read from the same source
# the dashboard really relies on instead.
GOOGLE_SHEET_CSV_URL = "https://docs.google.com/spreadsheets/d/1PokS-kQwkGTVsLLFCOz84P0okZWHoQQslZMabzSoKpE/export?format=csv&gid=1507121858"

IST = timezone(timedelta(hours=5, minutes=30))


def fetch_google_sheet_remarks():
    """Fetches order_id -> Open Order remark from the Google Sheet, by
    column POSITION (not header keyword matching - the dashboard's own
    fetchGoogleSheetData() switched to this because "Open Order remarks"
    itself contains the word "order", which previously caused it to be
    mistaken for the Order No column)."""
    url = GOOGLE_SHEET_CSV_URL + ("&" if "?" in GOOGLE_SHEET_CSV_URL else "?") + f"t={int(datetime.now().timestamp())}"
    try:
        req = urllib.request.Request(url)
        with urllib.request.urlopen(req) as resp:
            csv_text = resp.read().decode("utf-8")
        reader = csv.reader(io.StringIO(csv_text))
        rows = list(reader)
        if not rows:
            return {}
        remarks = {}
        for row in rows[1:]:  # skip header row
            if len(row) < 2:
                continue
            order_id = norm(row[0])
            open_remark = norm(row[1]) if len(row) > 1 else ""
            if order_id and open_remark:
                remarks[order_id] = open_remark
        return remarks
    except Exception as err:
        print(f"[diagnostic] Google Sheet remarks fetch failed (remarks column will be blank): {err}")
        return {}


def now_ist():
    """GitHub Actions runners run in UTC. The dashboard shows IST (browser's
    local timezone), so without this conversion 'now' was 5.5 hours behind
    real IST time - causing the email's 'As of ...' timestamp to be off by
    exactly 5h30m from when it actually arrived, and making elapsed-hours
    SLA calculations subtly wrong too."""
    return datetime.now(timezone.utc).astimezone(IST).replace(tzinfo=None)

ORDER_ID_FIELDS = ["Order No", "OrderNo", "Order Number", "Order_No", "Order_Number", "Order ID", "OrderID"]
DATE_FIELDS = ["Order create date", "OrderDate", "Order_Date", "Date"]
SHIP_DATE_FIELDS = ["Actual_ShipDate", "Ship_Date", "Shipped_Date"]
MANIFEST_DATE_FIELDS = ["Manifest Create Date", "Manifest_Create_Date", "ManifestCreateDate"]
DELIVERY_STATUS_FIELDS = ["Delivery Status", "DeliveryStatus"]
WAREHOUSE_FIELDS = ["FulfillmentLocationName", "Warehouse", "Location"]
FINANCE_CATEGORY_FIELDS = ["finance_category", "Finance Category", "Category"]
# Dashboard is scoped to a single warehouse only - kept in sync with
# DASHBOARD_WAREHOUSE_FILTER in index.html.
DASHBOARD_WAREHOUSE_FILTER = "Sikanderabad_FC1"
SHIPPED_STATUSES = {"shipped complete", "partially shipped", "delivered", "shipped & returned"}


def norm(v):
    return str(v).strip() if v is not None else ""


def get(row, names):
    for n in names:
        if row.get(n) not in (None, ""):
            return row[n]
    lower_map = {str(k).lower().replace(" ", "").replace("_", ""): k for k in row.keys()}
    for n in names:
        key = n.lower().replace(" ", "").replace("_", "")
        if key in lower_map and row.get(lower_map[key]) not in (None, ""):
            return row[lower_map[key]]
    return ""


def parse_date(v):
    if v in (None, ""):
        return None
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    s = str(v).strip()
    # Match a YYYY-MM-DD (or YYYY/MM/DD) prefix, with an optional time-of-day
    # (HH:MM[:SS]) captured too - mirrors the dashboard's dateVal(). Ignores
    # anything after that (like trailing ".0" fractional seconds). Previously
    # this only captured the date and discarded the time entirely, treating
    # every order as if created at midnight - which overestimated "Open
    # Hours" for any order actually created later in the day.
    m = re.match(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[ T](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?", s)
    if m:
        try:
            y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
            h, mi, se = int(m.group(4) or 0), int(m.group(5) or 0), int(m.group(6) or 0)
            return datetime(y, mo, d, h, mi, se)
        except ValueError:
            pass
    m = re.match(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{4})(?:[ T](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?", s)
    if m:
        try:
            d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
            h, mi, se = int(m.group(4) or 0), int(m.group(5) or 0), int(m.group(6) or 0)
            return datetime(y, mo, d, h, mi, se)
        except ValueError:
            pass
    try:
        return datetime.fromisoformat(s)
    except ValueError:
        return None


def order_id_of(row):
    return norm(get(row, ORDER_ID_FIELDS))


def _extract_rows(wb):
    best_rows = []
    for ws in wb.worksheets:
        rows_iter = ws.iter_rows(values_only=True)
        try:
            headers = next(rows_iter)
        except StopIteration:
            continue
        headers = [str(h).strip() if h is not None else "" for h in headers]
        sheet_rows = []
        for values in rows_iter:
            record = {h: v for h, v in zip(headers, values) if h}
            sheet_rows.append(record)
        if len(sheet_rows) > len(best_rows):
            best_rows = sheet_rows
    return best_rows


def read_xlsx_best_sheet(path):
    """Same idea as the dashboard's parseWorkbookBuffer(): pick whichever
    sheet in the workbook has the most data rows."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    rows = _extract_rows(wb)
    wb.close()

    if not rows and os.path.getsize(path) > 0:
        # read_only mode trusts the workbook's cached <dimension> tag to know
        # how many rows to iterate. Files exported by non-Excel tools (like
        # this one, downloaded via Selenium from Vinculum's web report) can
        # have a stale/missing dimension tag, which makes read_only mode
        # silently yield zero rows even though the file genuinely has data.
        # Falling back to a full (non-read-only) parse reads actual cell
        # data directly instead of trusting that metadata, and fixes it.
        print(f"[diagnostic] {path}: read_only pass found 0 rows despite a non-empty file - retrying with a full parse")
        wb = openpyxl.load_workbook(path, data_only=True, read_only=False)
        rows = _extract_rows(wb)
        wb.close()

    return rows


def merge_and_dedup(history_rows, current_rows):
    """Mirrors mergeAndDeduplicate() in index.html: keep every current-window
    row as-is, only pull in history rows for orders that don't appear in the
    current window at all."""
    current_ids = {order_id_of(r) for r in current_rows if order_id_of(r)}
    history_only = [r for r in history_rows if order_id_of(r) and order_id_of(r) not in current_ids]
    return history_only + current_rows


def order_level(rows):
    """Mirrors orderLevel(): one row per order, with line quantities summed."""
    seen = {}
    for r in rows:
        oid = order_id_of(r)
        if oid and oid not in seen:
            seen[oid] = dict(r)
        elif oid:
            order = seen[oid]
            for field in ("Order Qty", "Picked Qty", "Shipped Qty", "Open Qty"):
                value = get(r, [field])
                if value not in (None, ""):
                    try:
                        order[field] = float(get(order, [field]) or 0) + float(value)
                    except (TypeError, ValueError):
                        pass
            # Keep a populated shipment/manifest value from any line of the
            # order instead of leaving the order-level copy blank.
            shipment_fields = {"actualshipdate", "manifestcreatedate", "manifestno", "manifestnumber", "deliverydate", "deliverystatus"}
            for key, value in r.items():
                field_key = str(key).lower().replace(" ", "").replace("_", "")
                if field_key not in shipment_fields or value in (None, ""):
                    continue
                lower_map = {str(existing).lower().replace(" ", "").replace("_", ""): existing for existing in order.keys()}
                target_key = lower_map.get(field_key, key)
                if order.get(target_key) in (None, ""):
                    order[target_key] = value

    orders = list(seen.values())
    for order in orders:
        status = norm(get(order, ["Status"])).lower()
        try:
            order_qty = float(get(order, ["Order Qty", "Qty"]) or 0)
            shipped_qty = float(get(order, ["Shipped Qty"]) or 0)
            open_qty = float(get(order, ["Open Qty"]) or 0)
        except (TypeError, ValueError):
            continue
        actual_ship_date = get(order, SHIP_DATE_FIELDS)
        delivery_status = norm(get(order, DELIVERY_STATUS_FIELDS)).lower()
        shipped_evidence = bool(actual_ship_date) or "shipped" in delivery_status
        if status == "pick complete" and shipped_evidence:
            order["Status"] = "Shipped Complete"
        elif status == "packed" and order_qty > 0 and shipped_qty >= order_qty and open_qty <= 0:
            order["Status"] = "Shipped Complete"
    return orders


def build_open_orders(rows, remarks_map=None):
    """Mirrors buildSlaRows(), filtered down to just the still-open buckets:
    Open <48H, At Risk, Open >48H."""
    remarks_map = remarks_map or {}
    now = now_ist()
    open_orders = []
    skip_cancelled_closed = 0
    skip_no_date = 0
    skip_has_ship_date = 0
    skip_shipped_status_no_date = 0
    for r in rows:
        od = parse_date(get(r, DATE_FIELDS))
        status = norm(get(r, ["Status"])).lower()

        if status in ("cancelled", "closed"):
            skip_cancelled_closed += 1
            continue
        if not od:
            skip_no_date += 1
            continue

        sd = parse_date(get(r, SHIP_DATE_FIELDS))
        delivery_status = norm(get(r, DELIVERY_STATUS_FIELDS)).lower()
        is_shipped_status = status in SHIPPED_STATUSES or "shipped" in delivery_status

        if not sd and is_shipped_status:
            sd = parse_date(get(r, MANIFEST_DATE_FIELDS))

        if sd:
            skip_has_ship_date += 1
            continue  # already shipped (Within SLA or Breached) - not "open"
        if is_shipped_status:
            skip_shipped_status_no_date += 1
            continue  # status says shipped but no date at all - treated as shipped, not open

        hours = (now - od).total_seconds() / 3600
        if hours > 48:
            sla = "Open >48H"
        elif hours >= 42:
            sla = "At Risk"
        else:
            sla = "Open <48H"

        open_orders.append({
            "order_no": order_id_of(r),
            "warehouse": norm(get(r, WAREHOUSE_FIELDS)),
            "finance_category": norm(get(r, FINANCE_CATEGORY_FIELDS)),
            "status": norm(get(r, ["Status"])),
            "order_create_date": od,
            "sla": sla,
            "hours": hours,
            "remark": remarks_map.get(order_id_of(r), ""),
        })

    print(
        f"[diagnostic] input orders: {len(rows)} | "
        f"skipped(cancelled/closed): {skip_cancelled_closed} | "
        f"skipped(no order-create-date): {skip_no_date} | "
        f"skipped(has a ship date -> Within/Breached): {skip_has_ship_date} | "
        f"skipped(shipped-status, no date at all): {skip_shipped_status_no_date} | "
        f"-> open orders: {len(open_orders)}"
    )

    open_orders.sort(key=lambda x: x["hours"], reverse=True)
    return open_orders


def build_email_html(open_orders, max_rows=300):
    counts = {"Open <48H": 0, "At Risk": 0, "Open >48H": 0}
    for o in open_orders:
        counts[o["sla"]] += 1
    total = len(open_orders)

    summary_html = "".join(
        f'<td style="padding:10px 16px;border:1px solid #ddd;text-align:center">'
        f'<div style="font-size:11px;color:#666;text-transform:uppercase">{label}</div>'
        f'<div style="font-size:22px;font-weight:700">{count}</div></td>'
        for label, count in [("Open <48H", counts["Open <48H"]), ("At Risk", counts["At Risk"]),
                              ("Open >48H", counts["Open >48H"]), ("Total Open", total)]
    )

    rows_html = ""
    for o in open_orders[:max_rows]:
        color = "#c52f2f" if o["sla"] == "Open >48H" else ("#a46d00" if o["sla"] == "At Risk" else "#555")
        date_str = o["order_create_date"].strftime("%Y-%m-%d %H:%M") if o["order_create_date"] else ""
        rows_html += (
            f'<tr>'
            f'<td style="padding:6px 10px;border:1px solid #eee">{o["order_no"]}</td>'
            f'<td style="padding:6px 10px;border:1px solid #eee">{o["warehouse"]}</td>'
            f'<td style="padding:6px 10px;border:1px solid #eee">{o["finance_category"]}</td>'
            f'<td style="padding:6px 10px;border:1px solid #eee">{date_str}</td>'
            f'<td style="padding:6px 10px;border:1px solid #eee;color:{color};font-weight:600">{o["sla"]}</td>'
            f'<td style="padding:6px 10px;border:1px solid #eee;text-align:right">{o["hours"]:.1f}</td>'
            f'<td style="padding:6px 10px;border:1px solid #eee">{o["remark"]}</td>'
            f'</tr>'
        )

    truncated_note = ""
    if total > max_rows:
        truncated_note = (
            f'<p style="color:#888;font-size:12px">Showing top {max_rows} of {total} open orders '
            f'(sorted by longest open first). Full list is on the dashboard.</p>'
        )

    now_str = now_ist().strftime("%d %b %Y, %I:%M %p")

    return f"""
    <html><body style="font-family:Arial,sans-serif;color:#182230">
      <p>Hi Team,</p>
      <p>Please find attached the details of the below-mentioned open orders.</p>
      <p style="color:#555">
        <b>Note:</b> For orders that have been pending for a long time, kindly share the
        relevant remarks/reasons so that we can update the same in the dashboard accordingly.
      </p>
      <h2 style="margin-bottom:4px">Open Orders Summary</h2>
      <p style="color:#666;margin-top:0">As of {now_str}</p>
      <table style="border-collapse:collapse;margin-bottom:20px">
        <tr>{summary_html}</tr>
      </table>
      {truncated_note}
      <table style="border-collapse:collapse;width:100%;font-size:13px">
        <thead>
          <tr style="background:#f5f5f5">
            <th style="padding:8px 10px;border:1px solid #ddd;text-align:left">Order No</th>
            <th style="padding:8px 10px;border:1px solid #ddd;text-align:left">Warehouse</th>
            <th style="padding:8px 10px;border:1px solid #ddd;text-align:left">Finance Category</th>
            <th style="padding:8px 10px;border:1px solid #ddd;text-align:left">Order Create Date</th>
            <th style="padding:8px 10px;border:1px solid #ddd;text-align:left">SLA Status</th>
            <th style="padding:8px 10px;border:1px solid #ddd;text-align:right">Open Hours</th>
            <th style="padding:8px 10px;border:1px solid #ddd;text-align:left">Remarks</th>
          </tr>
        </thead>
        <tbody>{rows_html}</tbody>
      </table>
    </body></html>
    """


def send_email(html_body, subject):
    api_key = os.environ["BREVO_API_KEY"]
    sender_email = os.environ["BREVO_SENDER_EMAIL"]
    recipients = [e.strip() for e in os.environ["ALERT_RECIPIENTS"].split(",") if e.strip()]

    if not recipients:
        print("No recipients configured (ALERT_RECIPIENTS is empty) - skipping send.")
        return

    payload = {
        "sender": {"email": sender_email, "name": "PW Dashboard Alerts"},
        "to": [{"email": r} for r in recipients],
        "subject": subject,
        "htmlContent": html_body,
    }

    req = urllib.request.Request(
        "https://api.brevo.com/v3/smtp/email",
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "accept": "application/json",
            "api-key": api_key,
            "content-type": "application/json",
        },
        method="POST",
    )

    try:
        with urllib.request.urlopen(req) as resp:
            print(f"Email sent to: {', '.join(recipients)} (status {resp.status})")
    except urllib.error.HTTPError as e:
        body = e.read().decode("utf-8", errors="replace")
        print(f"Brevo API error {e.code}: {body}")
        raise


def main():
    # Data extraction + commit still happens every 2 hours (that schedule is
    # unchanged, on purpose - the dashboard needs fresh data that often).
    # Only the EMAIL is limited to twice a day, close to 9 AM and 7 PM IST.
    # The workflow's existing cron ("0 */2 * * *") triggers at :30 past every
    # even UTC hour, which lands at 9:30 AM and 7:30 PM IST specifically -
    # checking the hour (ignoring the :30 minutes) matches those two runs
    # among the 12 that happen per day, with no YAML/schedule changes needed.
    #
    # GitHub Actions scheduled workflows are "best effort" and can run late
    # (sometimes well past their intended trigger time during high load), so
    # the window includes the following hour too as a safety margin - a run
    # meant for 9:30 that actually starts at 10:15 should still count.
    #
    # A manually-triggered run (FORCE_EMAIL=true, set by main.yml when
    # github.event_name == 'workflow_dispatch') always sends the email
    # regardless of the time, so testing via "Run workflow" isn't blocked.
    EMAIL_HOURS_IST = {9, 10, 19, 20}
    current_hour = now_ist().hour
    force_email = os.environ.get("FORCE_EMAIL", "").strip().lower() == "true"

    if not force_email and current_hour not in EMAIL_HOURS_IST:
        print(f"[diagnostic] Current IST hour is {current_hour} - not an email-sending window ({sorted(EMAIL_HOURS_IST)}) and this isn't a manual run. Data still synced/committed normally, email skipped this run.")
        return
    if force_email:
        print("[diagnostic] Manual run (workflow_dispatch) - sending email regardless of current time.")

    current_rows = read_xlsx_best_sheet("data.xlsx") if os.path.exists("data.xlsx") else []
    print(f"[diagnostic] data.xlsx rows read: {len(current_rows)}")
    if current_rows:
        print(f"[diagnostic] sample columns detected: {list(current_rows[0].keys())[:15]}")

    history_rows = []
    for path in sorted(glob.glob("history*.xlsx")):
        this_file_rows = read_xlsx_best_sheet(path)
        print(f"[diagnostic] {path} rows read: {len(this_file_rows)}")
        history_rows.extend(this_file_rows)

    raw = merge_and_dedup(history_rows, current_rows)
    print(f"[diagnostic] merged raw rows: {len(raw)}")
    if not raw:
        print("No data found in data.xlsx/history files - skipping email.")
        sys.exit(0)

    orders = order_level(raw)
    print(f"[diagnostic] unique orders after order_level(): {len(orders)}")

    # Dashboard is now scoped to a single warehouse only - keep the email
    # consistent with that.
    orders = [o for o in orders if norm(get(o, WAREHOUSE_FIELDS)) == DASHBOARD_WAREHOUSE_FILTER]
    print(f"[diagnostic] orders after {DASHBOARD_WAREHOUSE_FILTER} warehouse filter: {len(orders)}")

    remarks_map = fetch_google_sheet_remarks()
    print(f"[diagnostic] Google Sheet remarks fetched: {len(remarks_map)}")

    open_orders = build_open_orders(orders, remarks_map)

    html_body = build_email_html(open_orders)
    total = len(open_orders)
    over48 = sum(1 for o in open_orders if o["sla"] == "Open >48H")
    subject = f"Open Orders Alert - {total} open ({over48} over 48H) - {now_ist().strftime('%d %b %I:%M %p')}"

    send_email(html_body, subject)


if __name__ == "__main__":
    main()
