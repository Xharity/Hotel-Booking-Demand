# Hotel Booking Demand

## Project Overview

The objective of this project is to find out how much revenue two hotels lose to cancellations, and where those cancellations come from. The data covers 119,208 bookings for a city hotel in Lisbon and a resort hotel in the Algarve, for guests arriving between July 2015 and August 2017.

The result is a one page Excel dashboard. A Hotel and a Year dropdown drive every number, chart and written insight on the page, so the story updates itself for each hotel and year.

![Hotel Booking Demand dashboard](images/dashboard.png)

## Scope of the Project

### Data Collection

One file of 119,390 bookings with 32 columns (`data/raw/hotel_bookings.csv`): hotel, cancellation status, lead time, arrival date, nights booked, guests, meal plan, country, market segment, booking channel, repeat guest flag, deposit type, customer type, average daily rate and special requests.

Source: Hotel Booking Demand Datasets, Nuno Antonio, Ana Almeida and Luis Nunes, Data in Brief, Volume 22 (2019).

### Tools and Technologies

Excel: Excel table, PivotTable, PivotChart and slicers, COUNTIFS, SUMIFS, AVERAGEIFS, MINIFS, INDEX and MATCH, LOOKUP, TEXT, data validation dropdowns, named ranges, charts and a what if model

Python (pandas, openpyxl): data cleaning, building the workbook and checking every headline figure

### Data Cleaning and Preparation

1. Removed 180 bookings with no adults, children or babies.
2. Removed one booking with a negative daily rate and one with a daily rate of 5,400, far above every other booking.
3. Filled missing children with 0 and missing country with Unknown. Treated meal code Undefined as SC (no meal), as the source paper describes.
4. Kept identical rows. The file has no booking reference, so identical rows are most likely separate bookings made together, such as groups.
5. Added a Nights column (weekend plus week nights) and a Booking Value column (daily rate times nights) as Excel formulas, so the workbook shows how each value is built.
6. Grouped lead time into six bands with LOOKUP against a band table on the Lookups sheet.
7. Treated a booking as cancelled when it was cancelled or the guest did not show up.

This leaves 119,208 bookings in the Bookings table.

### Workbook Structure

Dashboard: the one page view. Hotel and Year dropdowns, five KPI cards, a one line story, six charts each with a written insight underneath, the proposals and a data check.

Analysis: every table behind the charts, built with COUNTIFS, SUMIFS and AVERAGEIFS. Two criteria cells, named fHotel and fYear, turn the dropdown choices into criteria that every formula shares ("*" for all hotels, "<>" for all years).

Pivot Analysis: a PivotTable of booking value by market segment and booking status (checked out, cancelled, no show), with Hotel and Arrival Year slicers and a stacked PivotChart. It gives the same €16.7m lost as the formula based dashboard (€16.3m cancelled plus €0.4m no shows), so the two methods check each other.

What If: enter the share of cancellations prevented and see the revenue won back, the growth in room revenue and the new cancellation rate, with a scenario table from 5% to 25%.

Bookings: the cleaned data as an Excel table, with the calculated columns.

Lookups: lead time bands, country names, plain names for market segments and the dropdown lists.

Notes: source, cleaning steps and definitions.

All the written insights are formulas. For example, the lead time insight reads its numbers straight from the Analysis sheet, so it stays true when the hotel or year changes.

### Inside the Workbook

**Analysis sheet.** The formula tables behind every chart. The two criteria cells at the top come from the dashboard dropdowns.

![Analysis sheet](images/analysis_tables.png)

**Pivot Analysis sheet.** Booking value by market segment and status, filtered with slicers.

![Pivot Analysis sheet](images/pivot_analysis.png)

**What If sheet.** Change the yellow input to test how much revenue fewer cancellations would win back.

![What If sheet](images/what_if.png)

### Analysis Areas

How much booked revenue is lost to cancellations, and in which months?

Which market segments lose the most money, and which cancel most often?

How does the time between booking and arrival affect cancellations?

How do room prices move through the year at each hotel?

Which guest countries cancel most?

Do repeat guests and guests who make special requests cancel less?

## Insights

1. Cancellations cost €16.7m of booked room revenue, €39 of every €100 booked. The hotels earned €26.0m from stays that went ahead.
2. 37.1% of bookings were cancelled: 41.8% at the city hotel and 27.8% at the resort.
3. The biggest monthly loss came in August, €3.0m, the busiest month for arrivals and the peak for resort prices.
4. Online travel agents lost the most money, €10.2m. Group bookings cancel 61% of the time, while direct bookings cancel only 15%.
5. The further ahead a booking is made, the less firm it is. 10% of bookings made within a week were cancelled, against 55% of those made six to twelve months ahead and 68% of those made over a year ahead.
6. The resort charges €181 a night in August and €49 at its lowest, so one lost peak room costs as much as 3.7 quiet season rooms. The city hotel stays between €82 and €121.
7. Guests from Portugal, the home market, cancelled 57% of their bookings, against 20% for the United Kingdom, the next largest market.
8. Repeat guests cancelled 15% of the time against 38% for first time guests. Guests who made no special request cancelled 48%, against 22% with one request.
9. Bookings marked non refundable were cancelled 99% of the time, against 28% with no deposit. This points to a recording or policy problem that should be confirmed before any decision on deposits.

## Recommendations

These are proposals drawn from the data, not decisions.

1. Ask for a deposit on bookings made six months or more ahead, where 57% are cancelled.
2. Review the group booking policy, with release dates and part payment, since groups cancel 61% of the time.
3. Grow direct bookings and repeat guests through the hotel website and a loyalty offer. Both cancel about 15% of the time.
4. Confirm how non refundable bookings are recorded before using deposit type in any decision.
5. Preventing one cancellation in ten would win back about €1.7m, a 6.4% rise in room revenue. The What If sheet tests other levels.

## How I Checked the Numbers

I recalculated 20 headline figures from the raw CSV with pandas and compared each one with the value Excel calculated in the workbook, from the booking count and revenue lost to the cancellation rates by segment, country, lead time and guest type. All 20 matched.

```bash
pip install pandas openpyxl
python python/build_workbook.py       # rebuilds the formula sheets and dashboard from the raw CSV (the PivotTable sheet was built by hand in Excel)
python python/validate_findings.py    # checks 20 figures against the workbook (open and save the workbook in Excel first so values are calculated)
```

## Notes

Daily rates are in euros as recorded by the two hotels. Revenue is room revenue only: the average daily rate times the nights booked.

The year filter uses the arrival year. 2015 starts in July and 2017 ends in August, so single years are not full calendar years.
