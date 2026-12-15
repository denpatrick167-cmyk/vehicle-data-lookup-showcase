# Automated Vehicle Data Lookup | Data & Process Automation

A functional, Windows-tested automation solution for vehicle data retrieval using Excel, PowerShell, Supabase and REST API integration.

## From registration numbers to an Excel table

Looking up a list of vehicles by hand means switching between a spreadsheet and a lookup service, then copying each result back into the right row. I built a workflow that lets the user stay in Excel and process up to **100 registration numbers** in one batch.

### A sample run

**4 input rows → 3 unique registrations → 1 batch request**

| Excel input | Normalized value | Action |
| --- | --- | --- |
| `DEMO01` | DEMO01 | Include |
| `DEMO02` | DEMO02 | Include |
| `DEMO01` | DEMO01 | Skip duplicate |
| `DEMO03` | DEMO03 | Include |

The repeated entry is removed before the request. The user can then review vehicle details side by side in Excel.

| Registration | VIN | Make and model | Year |
| --- | --- | --- | ---: |
| DEMO01 | SAMPLE-VIN-001 | Northline City | 2022 |
| DEMO02 | SAMPLE-VIN-002 | Fjord Estate | 2024 |
| DEMO03 | SAMPLE-VIN-003 | Summit Cargo | 2021 |

*All sample values are fictional. The tables illustrate the workflow and contain no live service responses.*

## How the components work together

```mermaid
flowchart TD
    A["Excel input"] --> B["PowerShell cleans the list and removes duplicates"]
    B --> C["Supabase Auth verifies access"]
    C --> D["REST API receives one batch"]
    D --> E["PowerShell reads the JSON response"]
    E --> F["Excel displays structured results"]
```

| Skill | Application |
| --- | --- |
| Process automation | Replace repeated searches and manual copying with a batch workflow |
| Data preparation | Standardize registration numbers and remove duplicates before submission |
| API integration | Authenticate requests, handle JSON responses and manage errors |
| Excel automation | Read and write workbook data through Windows COM |

## What changes for the user

In the example, four spreadsheet rows require three distinct lookups. The script submits them together, so the user can focus on reviewing the result. Actual time savings depend on batch size and service response time.

This portfolio page documents the design. It contains no production code, credentials, live records or access to the lookup service.
