"""Recalculate the dashboard figures from the raw CSV with pandas and compare them with the
values Excel computed in the workbook (All Hotels, All Years). Stops on any mismatch."""
from pathlib import Path
import sys
import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
raw = pd.read_csv(ROOT / "data" / "raw" / "hotel_bookings.csv")
d = raw[(raw.adults + raw.children.fillna(0) + raw.babies) > 0]
d = d[(d.adr >= 0) & (d.adr < 5000)].copy()
d["nights"] = d.stays_in_weekend_nights + d.stays_in_week_nights
d["value"] = d.adr * d.nights
kept = d[d.is_canceled == 0]
lost = d[d.is_canceled == 1]
seg = d.groupby("market_segment").is_canceled.mean()
ctry = d.groupby("country").is_canceled.mean()
band = pd.cut(d.lead_time, [-1, 7, 30, 90, 180, 365, 10**6], labels=range(6))
lt = d.groupby(band, observed=True).is_canceled.mean()

wb = load_workbook(ROOT / "excel" / "Hotel_Booking_Demand_Dashboard.xlsx", data_only=True, read_only=True)
an = {r[0].coordinate: r[0].value for r in []}
A = wb["Analysis"]
cell = lambda ref: A[ref].value

checks = [
    ("Bookings", len(d), cell("B7"), 0),
    ("Cancelled bookings", int(d.is_canceled.sum()), cell("B8"), 0),
    ("Cancellation rate", d.is_canceled.mean(), cell("B9"), 4),
    ("Room revenue earned", kept.value.sum(), cell("B10"), 0),
    ("Revenue lost to cancellations", lost.value.sum(), cell("B11"), 0),
    ("Share of booked value lost", lost.value.sum() / d.value.sum(), cell("B12"), 4),
    ("Average daily rate of stays", kept.adr.mean(), cell("B13"), 2),
    ("Average nights per stay", kept.nights.mean(), cell("B14"), 2),
    ("Non refundable cancellation rate", d[d.deposit_type == "Non Refund"].is_canceled.mean(), cell("B15"), 4),
    ("No deposit cancellation rate", d[d.deposit_type == "No Deposit"].is_canceled.mean(), cell("B16"), 4),
    ("Groups cancellation rate", seg["Groups"], cell("D49"), 4),
    ("Direct cancellation rate", seg["Direct"], cell("D50"), 4),
    ("Online TA revenue lost", lost[lost.market_segment == "Online TA"].value.sum(), cell("E47"), 0),
    ("Portugal cancellation rate", ctry["PRT"], cell("D58"), 4),
    ("United Kingdom cancellation rate", ctry["GBR"], cell("D59"), 4),
    ("Within a week cancellation rate", lt[0], cell("D21"), 4),
    ("Six to twelve months cancellation rate", lt[4], cell("D25"), 4),
    ("Repeat guest cancellation rate", d[d.is_repeated_guest == 1].is_canceled.mean(), cell("D74"), 4),
    ("Resort August daily rate", kept[(kept.hotel == "Resort Hotel") & (kept.arrival_date_month == "August")].adr.mean(), cell("G38"), 2),
    ("August revenue lost", lost[lost.arrival_date_month == "August"].value.sum(), cell("D38"), 0),
]
bad = 0
for name, py, xl, nd in checks:
    ok = xl is not None and round(py, nd) == round(xl, nd)
    bad += not ok
    print(f"{'ok  ' if ok else 'FAIL'} {name}: pandas {round(py, nd)} | Excel {None if xl is None else round(xl, nd)}")
print(f"\n{len(checks) - bad} of {len(checks)} figures match.")
sys.exit(1 if bad else 0)
