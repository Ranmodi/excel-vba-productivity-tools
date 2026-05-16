# Architecture

This project follows an Excel-centered automation architecture.

```mermaid
flowchart TD
    A[Workbook Events] --> B[Scheduling Layer]
    B --> C[Data Refresh]
    B --> D[Pivot Refresh]
    B --> E[Control Reset]
    C --> F[Operational Tables]
    F --> G[Alerts]
    F --> H[Order Support]
    G --> I[Outlook]
    H --> J[Audit / Execution Support]
```

## Layers

### Workbook lifecycle

The workbook open and close events are used to start and cancel scheduled routines.

### Scheduling layer

The scheduling modules use `Application.OnTime` to execute daily or intraday tasks.

### Operational layer

Operational tables, summaries and alert rules are refreshed from workbook data.

### Communication layer

Outlook automation is used to generate recurring e-mails, alerts and attachments.

### User interaction layer

UserForms support workflows where the user needs to select positions, prices or order details.
