# ✈️ Airline Management System (Excel)

**Author:** Muhammad Mutaher Hafeez
**File:** `Airline_Management_System_by_muhammad_mutaher_hafeez.xlsx`
**Currency:** Pakistani Rupee (PKR)
**Period covered:** 1 – 22 November 2026

---

## 📌 Overview

This is an Excel-based airline management and performance analysis project for a Pakistani domestic airline. It tracks flights, passenger bookings, and operating expenses, then summarises everything in an analysis dashboard with charts, key findings, assumptions, and recommendations.

It answers questions such as:

- Which routes are the busiest?
- How full are the aircraft (load factor)?
- How does estimated revenue compare to expenses?
- Which expense category costs the most?
- Which booking channel is most popular, and how much payment is pending or refunded?

---

## 📂 Workbook Structure

The workbook has **4 sheets**:

| Sheet | Purpose | Records |
|-------|---------|---------|
| **Flights** | Flight schedule, aircraft, seats, passengers, fares, status + summary metrics | 22 flights |
| **Bookings** | Sample passenger bookings with class, amount, payment status, channel | 24 bookings |
| **Expenses** | Cost records per flight by category | 24 expense entries |
| **Analysis** | Dashboard: summary, route analysis, channel analysis, key findings, assumptions, recommendations, charts | — |

### 1. Flights
| Column | Description |
|--------|-------------|
| Flight ID | Unique ID (`PK101` – `PK122`) |
| Date | Flight date |
| Route | e.g. Lahore-Karachi |
| Aircraft | `A320` (180 seats) or `ATR72` (70 seats) |
| Seat Capacity | Total seats on the aircraft |
| Passengers | Passengers carried |
| Average Fare (PKR) | Average ticket fare |
| Status | `Completed`, `Delayed`, or `Cancelled` |

Below the data table there is a **Performance Analysis** block: total passengers, total seat capacity, overall load factor, estimated revenue, and average passengers per flight.

### 2. Bookings
Booking ID, Flight ID, Passenger Name, Class (Economy / Business), Ticket Amount (PKR), Payment Status (Paid / Pending / Refunded), and Booking Channel (Website / Mobile App / Travel Agent / Counter). Summary cells show total, paid, pending, and refunded value.

### 3. Expenses
Expense ID, Flight ID, Category (Fuel, Crew, Maintenance, Airport Fees, Catering), and Expense Amount (PKR), with totals per category.

### 4. Analysis
- **Airline Analysis Summary** – total revenue, total expenses, operating result
- **Route Analysis** – passengers per route
- **Booking by Channels** – number of bookings per channel
- **Key Findings** – busiest route, highest load factor flight, biggest expense, delays, cancellations, pending payments
- **Assumptions** and **Recommendations**
- **3 charts** (see below)

---

## 📊 Charts

1. **Passengers by Routes** – bar chart of passengers per route
2. **Revenue vs Expenses** – bar chart comparing total revenue and total expenses
3. **Sum of Expenses by Categories** – Pareto chart of expense categories

> Note: the Pareto chart is an Excel 2016+ chart type. It may not display in older Excel versions, LibreOffice, or Google Sheets.

---

## 🔢 Headline Results

| Metric | Value |
|--------|-------|
| Total passengers | 2,574 |
| Total seat capacity | 2,970 |
| Overall load factor | ≈ 86.7 % |
| A320 load factor | ≈ 92.8 % |
| ATR72 load factor | ≈ 64.0 % |
| Estimated revenue (Passengers × Avg Fare) | PKR 58,804,400 |
| Total recorded expenses | PKR 19,150,000 |
| Operating result | PKR 39,654,400 |
| Delayed flights | 2 (PK105, PK112) |
| Cancelled flights | 2 (PK106, PK115) |
| Busiest route | Karachi-Lahore (179 passengers on PK122) |
| Biggest expense | Fuel |
| Most popular booking channel | Website (8 of 24 bookings) |
| Booking value: Paid / Pending / Refunded | PKR 357,000 / 55,500 / 59,500 |

---

## 🧮 Key Formulas Used

`SUM`, `AVERAGE`, `SUMPRODUCT` (revenue), `SUMIF`, `COUNTIF`, `COUNTIFS`, `INDEX` + `MATCH` (busiest route / top flight lookups).

---

## 📝 Assumptions

1. No records were deleted; cancelled, pending, and refunded records are kept in the data.
2. Estimated revenue = Passengers × Average Fare (Flights sheet). The Bookings sheet is only a sample, so it is used for payment status and channel analysis, not for revenue.
3. Cancelled flights have 0 passengers (0 revenue), but their recorded expenses are still counted.
4. Pending and Refunded bookings are shown separately and are not treated as paid income.
5. Overall load factor includes the seats of cancelled flights.
6. Some flights have no expense records, so total expenses may be lower than the real cost.

---

## 💡 Recommendations (from the analysis)

- **ATR72 flights have a low load factor** while **A320 flights are almost full** – consider reviewing ATR72 routes/schedules or fares.
- **Fuel is by far the largest cost** – fuel-saving measures would have the biggest impact on profit.

---

## ⚠️ Known Issues / Suggested Fixes

While documenting the file, a few things were found that should be corrected so the numbers are fully reliable:

| Where | Issue | Suggested fix |
|-------|-------|---------------|
| `Flights!C28` | `=SUM(E2:E23,E23)` counts the last row twice (3,150 instead of 2,970), so the load factor shows 81.7 % instead of ≈ 86.7 % | Change to `=SUM(E2:E23)` |
| `Expenses!B32` | "Airport Fees" formula looks for `"Fuel"` and shows 14,500,000 | Change criteria to `"Airport Fees"` (correct value: 2,600,000) |
| `Expenses!C2` | Category is blank for EX9001 (1,450,000), so it is missed in the Fuel total | Enter `Fuel` if that is the correct category |
| `Expenses!B29–B33` | Ranges drift (`C2:C26`, `C2:C27`, `C2:C28`) | Use a consistent range like `C2:C25` |
| `Bookings!C29–C31` | Ranges drift (`F3:F26`, `F4:F27`) | Use `F2:F25` / `E2:E25` |
| `Bookings!B6` | Flight ID typed as ``PK103` `` (stray backtick) | Correct to `PK103` |
| `Bookings!A26` | Stray `` ` `` character | Delete it |
| `Bookings!C2` | Passenger name missing for BK5001 | Fill in the name |
| `Analysis!D35:D37` | Channel counts are typed in manually; label `Travel Agents` differs from `Travel Agent` in data | Use `COUNTIFS` and match the label |
| `Analysis!G44:G46` | Typed values (9, 10, 10) don't match the data (Website = 8; delayed and cancelled = 2 each, ≈ 9.1 % of flights) | Replace with formulas |
| `Analysis!G47` | Formula refers to an empty cell and returns 0 % (should be ≈ 11.8 % of booking value pending) | `=E47/Bookings!C28*100` |
| `Analysis!A55` | Mentions "20 flights" but the data has 22 | Update the text |
| `Analysis!A60` | Says fuel is "more than 90 %" of expenses; actual share is ≈ 76 % (≈ 83 % if EX9001 is Fuel) | Update the text |
| `Flights!B` | Dates are stored as text | Convert to real Excel dates |

---

## ▶️ How to Use

1. Open the file in **Microsoft Excel** (2016 or later recommended, for the Pareto chart).
2. Add or edit rows in **Flights**, **Bookings**, or **Expenses**.
3. Check the **Analysis** sheet – formulas and charts update automatically (if you extend the data, also extend the formula ranges).

---

## 🚀 Possible Future Improvements

- Convert data ranges to Excel Tables so formulas expand automatically
- Add profit per flight and per route
- Add data validation (drop-downs) for Status, Class, Payment Status, and Channel
- Add a monthly trend chart once more dates are available

---

## 👤 Author

**Muhammad Mutaher Hafeez**

*This project is for learning and demonstration purposes. All data is sample data.*
