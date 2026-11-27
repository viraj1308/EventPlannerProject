# Event Planner App — Access + Excel + VBA

**A small-business event management tool** that keeps clients, events and vendors in a relational Access database, with an Excel front end and VBA automation connecting the two.

*Built for the Programming for Business Analytics module of my MSc Business Analytics at Queen Mary University of London. The sample data was created for the project.*

---

## The business problem

Small event planners (weddings, corporate events, parties) often track clients, venues, budgets and vendors across scattered spreadsheets. That leads to duplicate records, missed dates and little visibility of where the money goes. This app centralises the data and gives the planner three simple screens: **see** events, **analyse** them, and **add** new ones.

## What it does

| Layer | What's in it |
|---|---|
| **Database (Access)** | 3 related tables: **Clients**, **Events** and **Vendors**. Clients → Events and Vendors → Events are both one-to-many, joined on foreign keys |
| **Queries** | **Events by Date** (upcoming schedule) · **Top Vendors** (vendors booked most often) · **Event Types** (count of events by type) |
| **Front end (Excel)** | **Events List**: all events with conditional formatting (past events red, upcoming green) · **Analysis**: pivot table of budgets by event type and vendor · **Add Event**: an input form with dropdowns for event type and vendor |
| **Middleware (VBA + ADODB)** | `ConnectToDatabase` · `ImportEvents` · `AddEventToDatabase` (checks the input and handles errors) · `RefreshPivotTable` |

## Data model

```
Clients (ClientID PK, Name, Contact, Email)
   │ 1
   │
   ▼ many
Events (EventID PK, ClientID FK, EventType, EventDate, Venue, Budget, VendorID FK)
   ▲ many
   │
   │ 1
Vendors (VendorID PK, Name, Specialty, Contact)
```

## Skills shown

- **Relational data modelling:** primary and foreign keys, normalised tables, one-to-many relationships
- **SQL queries** in Access for scheduling and vendor analysis
- **Excel automation:** VBA macros, an ADODB database connection, input checks and error handling
- **Business reporting:** pivot tables and conditional formatting a non-technical user can work with

## How to run it

1. Download `EventPlanner.accdb` and `EventPlanner.xlsm` into the **same folder**.
2. Open `EventPlanner.xlsm` in Excel 2016 or later and **enable macros**.
3. **Events List:** import the current events from the database.
4. **Add Event:** fill in the form and click **Add Event** to write a new event to the database.
5. **Analysis:** refresh the pivot table to see budgets by event type and vendor.

Requires Microsoft Access and Excel 2016+ on Windows, since VBA and ADODB need it.

## Files

| File | Purpose |
|---|---|
| `EventPlanner.accdb` | Access database (tables and queries) |
| `EventPlanner.xlsm` | Excel front end with VBA macros |
| `Report - Event Planner.pdf` | Project report: design, front end and middleware |

## What I'd build next

- Move the database to SQL Server or PostgreSQL so several users can work at once
- Replace the Excel front end with a Power BI report for budget and vendor analysis
- Add payment status and vendor costs so the app shows profit per event, not just budget

---

**Author:** [Viraj Pahade](https://github.com/viraj1308) · [LinkedIn](https://www.linkedin.com/in/virajpahade/)
