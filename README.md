# Automated Vehicle Data Lookup

**Data & Process Automation** · Excel · PowerShell · Supabase · REST API

I designed an Excel workflow for Windows to process **up to 1,000 vehicle registrations per run**. Users can submit a full list and review vehicle details in the same workbook.

![Illustrative run with 1,000 rows, 40 duplicates, 960 unique registrations and 960 matches](assets/batch-example.svg)

## The problem I set out to solve

A manual lookup requires switching from Excel to a vehicle data service, searching for a registration and copying the details back to the correct row. A duplicate registration can mean doing the same work twice.

I kept Excel as the interface so users can work in a familiar spreadsheet. PowerShell handles the repetitive steps, from cleaning the input to writing the results back into columns.

## A 1,000-row fleet example

With a limit of 100 rows, a user would have to split this list into ten runs. The 1,000-row version lets the user submit the entire list in one run.

In this fictional example, 40 rows repeat registrations already on the list. After removing those duplicates, PowerShell looks up **960 distinct registrations**. Assuming each returns a match, the results sheet contains 960 vehicle records.

### Preview of the results sheet

| Registration | Make and model | Model year | Vehicle identification number (VIN) |
| :--- | :--- | ---: | :--- |
| DEMO01 | Northline City | 2022 | SAMPLE-VIN-001 |
| DEMO02 | Fjord Estate | 2024 | SAMPLE-VIN-002 |
| DEMO03 | Summit Cargo | 2021 | SAMPLE-VIN-003 |

*All records are fictional. The figures illustrate an example workload and do not represent a performance test.*

## Engineering decisions

| Design choice | How it works | Why it matters |
| --- | --- | --- |
| Keep Excel as the interface | PowerShell reads and writes workbook cells through Windows COM. | Users can review results without transferring data between applications. |
| Clean the list before sending it | The script standardizes registrations and removes duplicates before lookup. | Each registration appears once on the lookup list. |
| Separate authentication from lookup | Supabase Auth manages sign-in and token refresh. | The script can authenticate without storing passwords in its source code. |
| Map the response to columns | PowerShell parses the REST API’s JSON response and writes each field to a consistent column. | Users can sort and compare vehicles directly in Excel. |

## System architecture

```mermaid
sequenceDiagram
    participant E as Excel
    participant P as PowerShell
    participant S as Supabase Auth
    participant V as Vehicle API
    E->>P: Registration numbers
    P->>P: Normalize and deduplicate
    P->>S: Authenticate
    S-->>P: Access token
    P->>V: Look up unique registrations
    V-->>P: Vehicle details (JSON)
    P->>E: Write structured results
```

---

**Portfolio scope** · This case study presents the workflow and design decisions. The implementation, credentials and live vehicle data remain private.
