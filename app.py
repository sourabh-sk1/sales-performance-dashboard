#!/usr/bin/env python3
"""
Local Sales Data Visualization Dashboard Server.

Zero-dependency Python web server that reads report.xlsx directly,
computes DAX-equivalent sales/profit/YoY metrics, and serves an
interactive dashboard at http://localhost:8050.
"""

from __future__ import annotations

import datetime
import json
import mimetypes
import os
import threading
import urllib.parse
import xml.etree.ElementTree as ET
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any

BASE_DIR = Path(__file__).resolve().parent
DATA_FILE = BASE_DIR / "report.xlsx"
TEMPLATES_DIR = BASE_DIR / "templates"
IMAGES_DIR = BASE_DIR / "images"

EXCEL_EPOCH = datetime.date(1899, 12, 30)
SPREADSHEET_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

MONTH_NAMES = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
]


def _parse_xlsx_sheets(path: Path) -> dict[str, list[dict[str, str]]]:
    """Parse all worksheets in an .xlsx file using Python's standard library."""
    with zipfile.ZipFile(path, "r") as zf:
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.findall(f"{SPREADSHEET_NS}si"):
                shared_strings.append(
                    "".join(t.text or "" for t in si.iter(f"{SPREADSHEET_NS}t"))
                )

        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_map = {r.attrib["Id"]: r.attrib["Target"] for r in rels_root}

        sheets: dict[str, list[dict[str, str]]] = {}
        for sheet_el in wb_root.iter(f"{SPREADSHEET_NS}sheet"):
            name = sheet_el.attrib["name"]
            rid = sheet_el.attrib[f"{REL_NS}id"]
            target = "xl/" + rel_map[rid].lstrip("/")
            sheet_root = ET.fromstring(zf.read(target))

            rows: list[dict[str, str]] = []
            headers: dict[str, str] = {}
            for idx, row_el in enumerate(sheet_root.iter(f"{SPREADSHEET_NS}row")):
                row_vals: dict[str, str] = {}
                for cell_el in row_el.findall(f"{SPREADSHEET_NS}c"):
                    ref = cell_el.attrib.get("r", "")
                    col = "".join(ch for ch in ref if ch.isalpha())
                    cell_type = cell_el.attrib.get("t", "")
                    val_el = cell_el.find(f"{SPREADSHEET_NS}v")
                    val = val_el.text if val_el is not None and val_el.text is not None else ""
                    if cell_type == "s" and val != "":
                        val = shared_strings[int(val)]
                    row_vals[col] = val

                if idx == 0:
                    headers = row_vals
                else:
                    record = {
                        headers[k]: v for k, v in row_vals.items() if k in headers
                    }
                    if record:
                        rows.append(record)
            sheets[name] = rows
        return sheets


class SalesDataStore:
    """In-memory joined star-schema store backed by report.xlsx."""

    def __init__(self, xlsx_path: Path) -> None:
        self.xlsx_path = xlsx_path
        self._lock = threading.Lock()
        self.records: list[dict[str, Any]] = []
        self.years: list[int] = []
        self.cities: list[str] = []
        self.products: list[str] = []
        self.channels: list[str] = []
        self.loaded_at: str = ""
        self.reload()

    def reload(self) -> None:
        """Reload and join Customers, Regions, Products, and Sales Orders."""
        sheets = _parse_xlsx_sheets(self.xlsx_path)

        customers = {
            row["Customer Index"].strip(): row["Customer Names"].strip()
            for row in sheets.get("Customers", [])
            if "Customer Index" in row
        }
        regions = {
            row["Index"].strip(): {
                "city": row.get("City", "").strip(),
                "suburb": row.get("Suburb", "").strip(),
            }
            for row in sheets.get("Regions", [])
            if "Index" in row
        }
        products = {
            row["Index"].strip(): row["Product Name"].strip()
            for row in sheets.get("Products", [])
            if "Index" in row
        }

        joined: list[dict[str, Any]] = []
        years_set: set[int] = set()
        cities_set: set[str] = set()
        products_set: set[str] = set()
        channels_set: set[str] = set()

        for row in sheets.get("Sales Orders", []):
            serial = int(float(row["OrderDate"]))
            order_date = EXCEL_EPOCH + datetime.timedelta(days=serial)
            qty = int(float(row["Order Quantity"]))
            unit_price = float(row["Unit Selling Price"])
            unit_cost = float(row["Unit Cost"])
            sales = qty * unit_price
            cost = qty * unit_cost
            profit = sales - cost

            customer_name = customers.get(
                row.get("Customer Name Index", "").strip(), "Unknown"
            )
            region_info = regions.get(
                row.get("Delivery Region Index", "").strip(),
                {"city": "Unknown", "suburb": ""},
            )
            product_name = products.get(
                row.get("Product Description Index", "").strip(), "Unknown"
            )
            channel = row.get("Channel", "Unknown").strip()
            city = region_info["city"]

            years_set.add(order_date.year)
            cities_set.add(city)
            products_set.add(product_name)
            channels_set.add(channel)

            joined.append(
                {
                    "order_number": row.get("OrderNumber", "").strip(),
                    "date": order_date.isoformat(),
                    "year": order_date.year,
                    "month": order_date.month,
                    "month_name": MONTH_NAMES[order_date.month - 1],
                    "customer": customer_name,
                    "city": city,
                    "product": product_name,
                    "channel": channel,
                    "qty": qty,
                    "sales": sales,
                    "profit": profit,
                }
            )

        with self._lock:
            self.records = joined
            self.years = sorted(years_set)
            self.cities = sorted(cities_set)
            self.products = sorted(
                products_set,
                key=lambda p: (
                    int(p.split()[-1]) if p.split()[-1].isdigit() else 999,
                    p,
                ),
            )
            self.channels = sorted(channels_set)
            self.loaded_at = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    def query_dashboard(self, params: dict[str, list[str]]) -> dict[str, Any]:
        """Compute KPIs, YoY comparisons, and chart series for active slicers."""
        year_param = params.get("year", ["All"])[0]
        month_param = params.get("month", ["All"])[0]
        city_param = params.get("city", ["All"])[0]
        product_param = params.get("product", ["All"])[0]
        channel_param = params.get("channel", ["All"])[0]

        with self._lock:
            records = self.records
            all_years = self.years
            filter_options = {
                "years": all_years,
                "months": list(range(1, 13)),
                "cities": self.cities,
                "products": self.products,
                "channels": self.channels,
            }
            loaded_at = self.loaded_at

        selected_year = int(year_param) if year_param != "All" else None
        selected_month = int(month_param) if month_param != "All" else None

        # Base non-date filter (City, Product, Channel, optional Month)
        def matches_dims(rec: dict[str, Any]) -> bool:
            if city_param != "All" and rec["city"] != city_param:
                return False
            if product_param != "All" and rec["product"] != product_param:
                return False
            if channel_param != "All" and rec["channel"] != channel_param:
                return False
            if selected_month is not None and rec["month"] != selected_month:
                return False
            return True

        dim_filtered = [r for r in records if matches_dims(r)]

        if selected_year is not None:
            cy_years = {selected_year}
            py_years = {selected_year - 1}
            yoy_cy_records = [r for r in dim_filtered if r["year"] in cy_years]
            yoy_py_records = [r for r in dim_filtered if r["year"] in py_years]
            yoy_label = f"vs {selected_year - 1}"
        else:
            cy_years = set(all_years)
            # Default YoY KPI comparison compares the latest year against the prior year (2019 vs 2018)
            latest_year = max(all_years) if all_years else None
            if latest_year is not None and (latest_year - 1) in cy_years:
                yoy_cy_records = [r for r in dim_filtered if r["year"] == latest_year]
                yoy_py_records = [r for r in dim_filtered if r["year"] == (latest_year - 1)]
                yoy_label = f"{latest_year} vs {latest_year - 1}"
            else:
                yoy_cy_records = []
                yoy_py_records = []
                yoy_label = "No PY data"

        cy_records = [r for r in dim_filtered if r["year"] in cy_years]
        py_records = [r for r in dim_filtered if r["year"] in (
            {selected_year - 1} if selected_year is not None else {y - 1 for y in all_years}
        )]

        total_sales = sum(r["sales"] for r in cy_records)
        total_profit = sum(r["profit"] for r in cy_records)
        total_qty = sum(r["qty"] for r in cy_records)
        total_orders = len(cy_records)
        profit_margin = (total_profit / total_sales) if total_sales else 0.0

        sales_py = sum(r["sales"] for r in yoy_py_records)
        profit_py = sum(r["profit"] for r in yoy_py_records)
        yoy_sales_cy = sum(r["sales"] for r in yoy_cy_records)
        yoy_profit_cy = sum(r["profit"] for r in yoy_cy_records)

        sales_vs_py = yoy_sales_cy - sales_py
        profit_vs_ly = yoy_profit_cy - profit_py
        # Standard YoY growth percentage: change divided by prior-year baseline
        sales_yoy_growth = (sales_vs_py / sales_py) if sales_py else None
        profit_yoy_growth = (profit_vs_ly / profit_py) if profit_py else None

        # 1. By Product
        prod_cy: dict[str, dict[str, float]] = {}
        prod_py: dict[str, float] = {}
        for r in cy_records:
            entry = prod_cy.setdefault(r["product"], {"sales": 0.0, "profit": 0.0, "qty": 0})
            entry["sales"] += r["sales"]
            entry["profit"] += r["profit"]
            entry["qty"] += r["qty"]
        for r in py_records:
            prod_py[r["product"]] = prod_py.get(r["product"], 0.0) + r["sales"]

        by_product = sorted(
            [
                {
                    "product": p,
                    "sales": v["sales"],
                    "sales_py": prod_py.get(p, 0.0),
                    "profit": v["profit"],
                    "qty": v["qty"],
                }
                for p, v in prod_cy.items()
            ],
            key=lambda x: x["sales"],
            reverse=True,
        )

        # 2. By Month (ordered Jan..Dec, or Year-Month when All years selected)
        if selected_year is not None:
            month_cy = {m: {"sales": 0.0, "profit": 0.0} for m in range(1, 13)}
            month_py = {m: 0.0 for m in range(1, 13)}
            for r in cy_records:
                month_cy[r["month"]]["sales"] += r["sales"]
                month_cy[r["month"]]["profit"] += r["profit"]
            for r in py_records:
                month_py[r["month"]] += r["sales"]
            by_month = [
                {
                    "label": f"{MONTH_NAMES[m - 1]} {selected_year}",
                    "month": m,
                    "sales": month_cy[m]["sales"],
                    "sales_py": month_py[m],
                    "profit": month_cy[m]["profit"],
                }
                for m in range(1, 13)
                if selected_month is None or m == selected_month
            ]
        else:
            ym_cy: dict[tuple[int, int], dict[str, float]] = {}
            ym_py: dict[tuple[int, int], float] = {}
            for r in cy_records:
                key = (r["year"], r["month"])
                entry = ym_cy.setdefault(key, {"sales": 0.0, "profit": 0.0})
                entry["sales"] += r["sales"]
                entry["profit"] += r["profit"]
            for r in py_records:
                # Shift +1 year to align prior-year comparison with CY key
                key = (r["year"] + 1, r["month"])
                ym_py[key] = ym_py.get(key, 0.0) + r["sales"]
            by_month = [
                {
                    "label": f"{MONTH_NAMES[m - 1]} {y}",
                    "month": m,
                    "sales": v["sales"],
                    "sales_py": ym_py.get((y, m), 0.0),
                    "profit": v["profit"],
                }
                for (y, m), v in sorted(ym_cy.items())
            ]

        # 3. Top Cities
        city_map: dict[str, dict[str, float]] = {}
        for r in cy_records:
            entry = city_map.setdefault(r["city"], {"sales": 0.0, "profit": 0.0, "orders": 0})
            entry["sales"] += r["sales"]
            entry["profit"] += r["profit"]
            entry["orders"] += 1
        cities_sorted = sorted(
            [{"city": c, **v} for c, v in city_map.items()],
            key=lambda x: x["sales"],
            reverse=True,
        )
        top_cities = cities_sorted[:5]
        if len(cities_sorted) > 5:
            other_sales = sum(x["sales"] for x in cities_sorted[5:])
            other_profit = sum(x["profit"] for x in cities_sorted[5:])
            top_cities.append(
                {
                    "city": "Other Cities",
                    "sales": other_sales,
                    "profit": other_profit,
                    "orders": sum(x["orders"] for x in cities_sorted[5:]),
                }
            )

        # 4. By Channel
        chan_cy: dict[str, dict[str, float]] = {}
        chan_py: dict[str, float] = {}
        for r in cy_records:
            entry = chan_cy.setdefault(r["channel"], {"sales": 0.0, "profit": 0.0, "qty": 0})
            entry["sales"] += r["sales"]
            entry["profit"] += r["profit"]
            entry["qty"] += r["qty"]
        for r in py_records:
            chan_py[r["channel"]] = chan_py.get(r["channel"], 0.0) + r["profit"]

        by_channel = sorted(
            [
                {
                    "channel": ch,
                    "sales": v["sales"],
                    "profit": v["profit"],
                    "profit_py": chan_py.get(ch, 0.0),
                    "margin": (v["profit"] / v["sales"]) if v["sales"] else 0.0,
                }
                for ch, v in chan_cy.items()
            ],
            key=lambda x: x["profit"],
            reverse=True,
        )

        # 5. By Customer (top 12 for bar chart, full list for table)
        cust_cy: dict[str, dict[str, Any]] = {}
        cust_py: dict[str, float] = {}
        for r in cy_records:
            entry = cust_cy.setdefault(
                r["customer"], {"sales": 0.0, "profit": 0.0, "qty": 0, "orders": 0}
            )
            entry["sales"] += r["sales"]
            entry["profit"] += r["profit"]
            entry["qty"] += r["qty"]
            entry["orders"] += 1
        for r in py_records:
            cust_py[r["customer"]] = cust_py.get(r["customer"], 0.0) + r["sales"]

        customers_full = sorted(
            [
                {
                    "customer": name,
                    "sales": v["sales"],
                    "sales_py": cust_py.get(name, 0.0),
                    "profit": v["profit"],
                    "margin": (v["profit"] / v["sales"]) if v["sales"] else 0.0,
                    "qty": v["qty"],
                    "orders": v["orders"],
                }
                for name, v in cust_cy.items()
            ],
            key=lambda x: x["sales"],
            reverse=True,
        )

        return {
            "meta": {
                "loaded_at": loaded_at,
                "total_rows": len(records),
                "filtered_rows": len(cy_records),
                "yoy_label": yoy_label,
                "has_py": sales_py > 0,
            },
            "filters": filter_options,
            "kpis": {
                "total_sales": total_sales,
                "sales_py": sales_py,
                "sales_vs_py": sales_vs_py,
                "sales_yoy_pct": sales_yoy_growth,
                "total_profit": total_profit,
                "profit_py": profit_py,
                "profit_vs_ly": profit_vs_ly,
                "profit_yoy_pct": profit_yoy_growth,
                "profit_margin": profit_margin,
                "products_sold": total_qty,
                "total_orders": total_orders,
            },
            "charts": {
                "by_product": by_product,
                "by_month": by_month,
                "top_cities": top_cities,
                "all_cities_count": len(cities_sorted),
                "by_channel": by_channel,
                "top_customers": customers_full[:10],
                "customers_table": customers_full,
            },
        }


DATA_STORE = SalesDataStore(DATA_FILE)


class DashboardHandler(BaseHTTPRequestHandler):
    """HTTP request handler serving the dashboard UI, icons, and JSON APIs."""

    server_version = "SalesDashboard/1.0"

    def log_message(self, format: str, *args: Any) -> None:
        return  # Keep console clean

    def _send_json(self, payload: Any, status: int = 200) -> None:
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _send_file(self, path: Path) -> None:
        if not path.is_file():
            self.send_error(404, "Not Found")
            return
        ctype, _ = mimetypes.guess_type(str(path))
        data = path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", ctype or "application/octet-stream")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/" or path == "/index.html":
            self._send_file(TEMPLATES_DIR / "index.html")
            return

        if path.startswith("/images/"):
            rel = path[len("/images/"):]
            safe_path = (IMAGES_DIR / rel).resolve()
            if safe_path.parent == IMAGES_DIR.resolve():
                self._send_file(safe_path)
            else:
                self.send_error(403, "Forbidden")
            return

        if path == "/api/dashboard":
            params = urllib.parse.parse_qs(parsed.query)
            self._send_json(DATA_STORE.query_dashboard(params))
            return

        if path == "/api/reload":
            DATA_STORE.reload()
            self._send_json({"status": "reloaded", "loaded_at": DATA_STORE.loaded_at})
            return

        if path == "/api/health":
            self._send_json({"status": "ok", "rows": len(DATA_STORE.records)})
            return

        self.send_error(404, "Not Found")


def main() -> None:
    port = int(os.environ.get("PORT", "8050"))
    host = os.environ.get("HOST", "127.0.0.1")
    server = ThreadingHTTPServer((host, port), DashboardHandler)
    print(f"Sales Data Visualization Dashboard running at http://{host}:{port}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down server...")
        server.server_close()


if __name__ == "__main__":
    main()
