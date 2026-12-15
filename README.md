# Automated Vehicle Data Lookup

**Data & Process Automation** · Excel · PowerShell · Supabase · REST API

I built a Windows-tested Excel workflow that looks up **up to 100 vehicle registrations in one batch**. Users start with a list of registration numbers and get a table of vehicle details in the same workbook.

![Example workflow showing four input rows, three unique registrations, one API request and three vehicle records](assets/batch-example.svg)

## The problem I set out to solve

A manual lookup requires switching from Excel to a vehicle data service, searching for a registration and copying the details back to the correct row. A duplicate registration can mean doing the same work twice.

I kept Excel as the interface so users can work in a familiar spreadsheet. PowerShell handles the repetitive steps, from cleaning the input to writing the results back into columns.

## A worked example

Imagine a workbook with four entries in this order.

`DEMO01` · `DEMO02` · `DEMO01` · `DEMO03`

The third entry repeats the first. The script sends each unique registration once in a single request. In this example, all three return a match.

| Registration | Make and model | Model year | Vehicle identification number (VIN) |
| :--- | :--- | ---: | :--- |
| DEMO01 | Northline City | 2022 | SAMPLE-VIN-001 |
| DEMO02 | Fjord Estate | 2024 | SAMPLE-VIN-002 |
| DEMO03 | Summit Cargo | 2021 | SAMPLE-VIN-003 |

*All records are fictional. The example illustrates the workflow using synthetic data.*

## Engineering decisions

| Design choice | How it works | Why it matters |
| --- | --- | --- |
| Keep Excel as the interface | PowerShell reads and writes workbook cells through Windows COM. | Users can review results without transferring data between applications. |
| Clean the list before sending it | The script standardizes registrations and removes duplicates before building the batch. | Repeated entries only appear once in the request. |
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
    P->>V: Authorized batch request
    V-->>P: Vehicle details (JSON)
    P->>E: Write structured results
```

---

**Portfolio scope** · This case study presents the workflow and design decisions. The implementation, credentials and live vehicle data remain private.
