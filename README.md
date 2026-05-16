# Excel VBA Productivity Tools

<p align="left">
  <img alt="VBA" src="https://img.shields.io/badge/VBA-Excel%20Automation-green">
  <img alt="Excel" src="https://img.shields.io/badge/Excel-Workbook%20Events-success">
  <img alt="Outlook" src="https://img.shields.io/badge/Outlook-Email%20Automation-blue">
  <img alt="Status" src="https://img.shields.io/badge/Status-Public--Safe%20Portfolio%20Version-success">
</p>

Public-safe collection of Excel/VBA productivity tools built to automate operational routines, workbook events, scheduled refreshes, pivot updates, order support workflows and Outlook-based reporting.

The project demonstrates how Excel can be transformed from a manual spreadsheet into an operational control hub for investment-desk workflows.

> This repository is a sanitized public version. It does not contain real client data, internal files, private e-mails, production paths, proprietary spreadsheets or confidential business information.

---

## Overview

Many financial operations still depend on Excel workbooks as the main interface for monitoring, execution support and daily controls.

Without automation, these workbooks tend to require repetitive manual actions such as refreshing bases, updating pivot tables, sending emails, clearing daily controls, preparing orders and checking operational alerts.

This project organizes VBA modules that automate those routines and create a more reliable Excel-based workflow.

```mermaid
flowchart TD
    A[Workbook Open Event] --> B[Daily Schedules]
    B --> C[Base Updates]
    B --> D[Pivot Refresh]
    B --> E[Checkbox Reset]
    C --> F[Operational Tables]
    D --> G[Dashboards / Summaries]
    F --> H[Alerts and Emails]
    F --> I[Order Support Tools]
    H --> J[Outlook Communication]
    I --> K[Execution / Audit Support]

    classDef trigger fill:#111827,stroke:#38bdf8,stroke-width:2px,color:#ffffff;
    classDef process fill:#1f2937,stroke:#60a5fa,stroke-width:2px,color:#ffffff;
    classDef output fill:#1e3a8a,stroke:#93c5fd,stroke-width:2px,color:#ffffff;

    class A,B trigger;
    class C,D,E,F,G,H,I process;
    class J,K output;
```

---

## Problem

Operational Excel files can become fragile when users need to manually:

- Refresh data sources;
- Update pivot tables;
- Reset daily checkboxes and controls;
- Prepare reports;
- Send repetitive e-mails;
- Highlight relevant accounts or positions;
- Create order-support tables;
- Register actions and execution support;
- Keep a consistent daily workflow.

This increases operational risk, consumes time and makes the process dependent on user discipline.

---

## Solution

This repository provides modular VBA routines for:

- Workbook open/close automation;
- Scheduled daily tasks;
- Automatic base refresh;
- Pivot table refresh;
- Operational table updates;
- Daily reset routines;
- Gain and balance alerts;
- Outlook e-mail automation;
- Order and stop-support workflows;
- UserForm-based data entry support.

---

## Key Features

| Feature | Description |
|---|---|
| Workbook Event Automation | Starts and stops scheduled routines when the workbook opens or closes. |
| Scheduled Refreshes | Uses `Application.OnTime` to run daily and intraday tasks. |
| Pivot Table Automation | Refreshes analytical views without manual intervention. |
| Daily Reset Controls | Resets operational checkboxes and controls at the start of the day. |
| Email Alerts | Builds and sends Outlook communications based on workbook data. |
| Operational Tables | Updates core operational tables used by the desk. |
| Order Support | Helps prepare order and stop workflows from existing positions. |
| UserForms | Provides form-based interaction for selected workflows. |
| Public-Safe Design | Uses placeholders for e-mails, paths and organization-specific references. |

---

## Repository Structure

```text
excel-vba-productivity-tools/
│
├── workbook_events/
│   └── ThisWorkbook.txt
│
├── scheduling/
│   ├── AtualizarBases.bas
│   ├── modAgendamentoEmail.bas
│   ├── ModAtualizaDinamicas.bas
│   ├── modResetCheckboxes.bas
│   └── modSaldoClientes.bas
│
├── operational_tables/
│   ├── modAtualizarClientes.bas
│   ├── modAtualizaTbRun.bas
│   ├── modResumo.bas
│   └── DestacarConta.bas
│
├── alerts_and_emails/
│   ├── modEmailAlertasMesa.bas
│   ├── modEmailSaldo.bas
│   ├── EmailRespaldo.bas
│   ├── modGain.bas
│   └── modMonitorGanho.bas
│
├── order_management/
│   ├── modPreencher.bas
│   ├── PosicoesOrdemStop.bas
│   ├── PreencheStop.bas
│   └── Registro.bas
│
├── options_and_exercise/
│   └── modExercicio.bas
│
├── forms_code_only/
│   ├── frmOrdemPosicoes.frm
│   └── frmPrecosStop.frm
│
├── config/
│   └── modConfigExample.bas
│
├── docs/
│   ├── architecture.md
│   ├── module_map.md
│   └── security_review.md
│
├── .gitignore
├── .gitattributes
├── LICENSE
└── README.md
```

---

## Module Groups

### Workbook Events

`workbook_events/ThisWorkbook.txt` contains the workbook lifecycle logic.

Typical responsibilities:

- Start scheduled routines on workbook open;
- Stop scheduled routines before workbook close;
- Centralize automation bootstrapping.

---

### Scheduling

The scheduling modules control recurring routines such as daily updates, e-mail schedules, pivot refreshes and daily resets.

Typical responsibilities:

- Schedule tasks with `Application.OnTime`;
- Refresh bases at predefined times;
- Update pivot tables throughout the day;
- Reset checkboxes and operational controls.

---

### Operational Tables

These modules update key workbook tables used for daily monitoring.

Typical responsibilities:

- Update client lists;
- Refresh operational run tables;
- Update summaries;
- Highlight accounts or rows that require attention.

---

### Alerts and Emails

These modules prepare and send Outlook-based communications.

Typical responsibilities:

- Generate advisor or operations alerts;
- Create styled HTML e-mails;
- Attach operational reports;
- Notify relevant users based on workbook data.

---

### Order Management

These modules support order preparation and registration workflows.

Typical responsibilities:

- Prepare orders from positions;
- Support stop-price input;
- Register operational actions;
- Improve traceability of execution support.

---

### Options and Exercise

`options_and_exercise/modExercicio.bas` supports workflows related to option exercise and position controls.

---

### Forms Code Only

The repository includes `.frm` files as code-only public examples.

The original binary `.frx` layout files were intentionally excluded from the public version to avoid publishing binary workbook artifacts.

---

## Example Workflow

```mermaid
sequenceDiagram
    participant User as User Opens Workbook
    participant WB as Workbook Events
    participant Scheduler as VBA Scheduler
    participant Tables as Operational Tables
    participant Outlook as Outlook

    User->>WB: Open workbook
    WB->>Scheduler: Start scheduled routines
    Scheduler->>Tables: Refresh bases and tables
    Scheduler->>Tables: Refresh pivots and summaries
    Tables->>Outlook: Generate alerts and reports
    Outlook->>User: Display or send e-mails
    User->>WB: Close workbook
    WB->>Scheduler: Cancel scheduled routines
```

---

## Technologies Used

| Category | Technologies |
|---|---|
| Spreadsheet Platform | Microsoft Excel |
| Automation Language | VBA |
| Scheduling | `Application.OnTime` |
| E-mail Automation | Outlook COM Automation |
| UI Support | VBA UserForms |
| Data Layer | Excel Tables, Pivot Tables and Worksheets |
| Public Documentation | Markdown and Mermaid |

---

## How to Use

This repository is intended as a public-safe portfolio version and as a reference structure.

To use the modules in a private workbook:

1. Open the Excel workbook;
2. Press `ALT + F11` to open the VBA Editor;
3. Import the `.bas` modules;
4. Copy the `ThisWorkbook` event code into the workbook object;
5. Import or rebuild UserForms if needed;
6. Replace placeholders in `config/modConfigExample.bas`;
7. Test all automations with e-mail sending disabled first.

---

## Safety Checklist Before Production Use

Before adapting this to a production workbook:

- Keep e-mail sending disabled during tests;
- Use test recipients first;
- Validate all workbook, sheet and table names;
- Confirm scheduled tasks are canceled on workbook close;
- Confirm no task is duplicated after reopening the workbook;
- Add error handling and logs where needed;
- Keep private file paths and real recipients outside public code.

---

## Business Impact

| Impact Area | Result |
|---|---|
| Time Savings | Reduces repetitive Excel and e-mail routines. |
| Process Control | Makes daily workflows more standardized. |
| Operational Risk | Reduces dependence on manual refreshes and reminders. |
| Communication | Automates recurring Outlook reports and alerts. |
| Monitoring | Keeps key tables, dashboards and alerts updated. |
| Traceability | Supports registration and audit of operational actions. |
| Scalability | Allows more routines to run from the same workbook framework. |

---

## Public-Safe Scope

This repository intentionally excludes:

- Real client data;
- Internal workbook files;
- Production paths;
- Real e-mail addresses;
- Private organization names;
- Binary workbook files;
- Private execution records;
- Sensitive business information.

```mermaid
flowchart TD
    A[Public Repository] --> B[Sanitized VBA Modules]
    A --> C[Code-Only Form Examples]
    A --> D[Generic Configuration Template]
    A --> E[Security Review]

    F[Private Production Workbook] --> G[Real Workbook Data]
    F --> H[Private Paths]
    F --> I[Real Recipients]
    F --> J[Internal Business Rules]

    classDef public fill:#064e3b,stroke:#6ee7b7,stroke-width:2px,color:#ffffff;
    classDef private fill:#7f1d1d,stroke:#fca5a5,stroke-width:2px,color:#ffffff;

    class A,B,C,D,E public;
    class F,G,H,I,J private;
```

---

## Status

Public-safe portfolio version.

The repository demonstrates the architecture and implementation approach for Excel/VBA-based operational automation without exposing confidential files, internal paths, clients or business data.

---

## Author

**Lucas Daniel de Oliveira Morandi**

Financial markets professional focused on automation, business intelligence, data workflows and operational efficiency for investment-related processes.
