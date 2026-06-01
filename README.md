# Azure Policy Compliance Dashboard

> **GRC Project #3** — Executive-ready multi-subscription Azure Policy compliance visualization platform enabling leadership to assess risk, track remediation, and make informed governance decisions.

---

## Overview

This project simulates a production Azure Policy GRC (Governance, Risk & Compliance) reporting pipeline. It generates realistic mock data mirroring the Azure Policy compliance API, runs a Python analytics engine to compute key GRC metrics, and delivers two polished executive reporting artifacts:

- **`dashboard.html`** — Interactive single-file dark-themed executive dashboard with 7 sections, live filters, and drill-down capability
- **`Azure_Policy_Compliance_Report.xlsx`** — 7-tab Excel workbook with conditional formatting, compliance heatmaps, and full raw data

### Scope

| Dimension | Details |
|-----------|---------|
| **Subscriptions** | 5 (Production Finance, Production Operations, Development Engineering, Staging HR, Production Marketing) |
| **Frameworks** | CIS Azure Benchmark v2.0, NIST SP 800-53, ISO 27001:2022, Azure Security Benchmark v3 |
| **Categories** | Compute, Networking, Storage, IAM, Monitoring, Data Protection |
| **Policy Records** | ~3,800 evaluations |
| **Compliance Target** | 90% green / 70–90% amber / <70% red |

---

## Architecture

```mermaid
graph TD
    A[generate_compliance_data.py] -->|3,800 records| B[(data/azure_policy_compliance.csv)]
    A -->|same data| C[(data/azure_policy_compliance.json)]
    B --> D[compliance_analysis.py]
    C --> D
    D -->|GRC metrics + trends| E[(data/compliance_summary.json)]
    E --> F[dashboard.html]
    B --> G[create_excel_report.py]
    E --> G
    G --> H[output/Azure_Policy_Compliance_Report.xlsx]

    style A fill:#0078d4,color:#fff
    style D fill:#0078d4,color:#fff
    style G fill:#0078d4,color:#fff
    style F fill:#1a7f37,color:#fff
    style H fill:#1a7f37,color:#fff
```

---

## Quick Start

### Prerequisites

```bash
pip install pandas openpyxl
```

### Run End-to-End

```bash
# Step 1 — Generate mock compliance data
python generate_compliance_data.py

# Step 2 — Run analytics engine (produces compliance_summary.json)
python compliance_analysis.py

# Step 3 — Open the interactive dashboard
open dashboard.html          # macOS
start dashboard.html         # Windows
xdg-open dashboard.html      # Linux

# Step 4 — Generate Excel workbook
python create_excel_report.py
# Output: output/Azure_Policy_Compliance_Report.xlsx
```

---

## Dashboard Sections

| Section | Description |
|---------|-------------|
| **A — Executive KPIs** | Gauge chart for overall compliance rate, total policies, non-compliant count, overdue remediations, and weighted risk score |
| **B — By Subscription** | Horizontal bar chart with RAG color coding per subscription |
| **C — By Category** | Horizontal bar chart across Compute, Networking, Storage, IAM, Monitoring, Data Protection |
| **D — By Framework** | Grouped bar chart: CIS vs NIST vs ISO 27001 vs Azure Security Benchmark per subscription |
| **E — Severity Heatmap** | Subscription × Category matrix colored by dominant non-compliance severity with hover tooltips |
| **F — Remediation Tracker** | Sortable/filterable table of top 10 non-compliant policies with SLA status |
| **G — 90-Day Trend** | Multi-line chart showing compliance trajectory per subscription |

### Dashboard Filters

- **Subscription dropdown** — isolate a single business unit
- **Framework toggle** — view one framework at a time
- **Severity checkboxes** — include/exclude Critical, High, Medium, Low findings
- **Export to PDF** — browser print dialog for executive reporting

---

## Excel Workbook Tabs

| Tab | Contents |
|-----|---------|
| **Executive Summary** | KPI cards, overall rate, severity distribution with weighted scores |
| **By Subscription** | Per-subscription breakdown with RAG conditional formatting |
| **By Category** | Compliance by policy domain |
| **By Framework** | CIS, NIST, ISO, Azure Benchmark compliance rates + cross-matrix |
| **Non-Compliant Details** | Full filtered list of all non-compliant resources |
| **Remediation Tracker** | Top policies, SLA status, aging analysis, overdue count |
| **Raw Data** | Complete 2,000-row analyst dataset with auto-filter |

---

## Data Model

| Field | Description | Example |
|-------|-------------|---------|
| `subscription_id` | Azure subscription identifier | `sub-prod-finance-001` |
| `subscription_name` | Business unit name | `Production - Finance` |
| `policy_initiative` | Compliance framework | `CIS Azure Benchmark v2.0` |
| `policy_definition` | Specific policy rule | `Ensure storage account uses HTTPS` |
| `category` | Policy domain | `Storage` |
| `compliance_state` | Evaluation result | `Compliant / NonCompliant / Exempt` |
| `severity` | Risk severity | `Critical / High / Medium / Low` |
| `resource_id` | Azure resource path | `/subscriptions/.../storageAccounts/sa01` |
| `resource_type` | Azure provider type | `Microsoft.Storage/storageAccounts` |
| `last_evaluated` | Timestamp of last scan | `2026-05-30T14:00:00Z` |
| `remediation_due` | SLA deadline | `2026-06-15` |
| `assigned_owner` | Remediation team | `Cloud Ops Team` |

---

## GRC Metrics Calculated

| Metric | Formula | Purpose |
|--------|---------|---------|
| **Overall Compliance Rate** | `(Compliant / Total) × 100` | Executive headline KPI |
| **Compliance by Subscription** | Per-subscription breakdown | Identify weakest business units |
| **Compliance by Category** | Per-category breakdown | Pinpoint systemic control gaps |
| **Compliance by Framework** | Per-initiative rates | Regulatory audit reporting |
| **Severity Distribution** | Count of NC by severity | Risk prioritization |
| **Remediation Aging** | Days overdue per finding | SLA adherence tracking |
| **Risk Score** | `Σ(count × severity_weight)` | Weighted exposure index |
| **90-Day Trend** | Simulated trajectory | Show improvement over time |

**Severity Weights:** Critical=10, High=5, Medium=2, Low=1

---

## Repository Structure

```
azure-policy-compliance-dashboard/
├── README.md                          # This file
├── RUNBOOK.md                         # SOP for recurring assessments
├── requirements.txt                   # Python dependencies
├── generate_compliance_data.py        # Phase 1: Mock data generator
├── compliance_analysis.py             # Phase 2: Analytics engine
├── create_excel_report.py             # Phase 4: Excel report generator
├── dashboard.html                     # Phase 3: Interactive dashboard
├── data/
│   ├── azure_policy_compliance.csv    # Raw compliance records
│   ├── azure_policy_compliance.json   # Same data in JSON format
│   └── compliance_summary.json        # Pre-computed GRC metrics
├── output/
│   └── Azure_Policy_Compliance_Report.xlsx
└── screenshots/
    └── (dashboard screenshots)
```

---

## Connecting to a Real Azure Tenant

In a live environment, replace the mock data generation with Azure Policy REST API calls:

```python
# Azure Policy Compliance States API
# GET https://management.azure.com/subscriptions/{subscriptionId}/
#     providers/Microsoft.PolicyInsights/policyStates/latest/queryResults
#     ?api-version=2019-10-01

import requests
from azure.identity import DefaultAzureCredential

credential = DefaultAzureCredential()
token = credential.get_token("https://management.azure.com/.default").token
headers = {"Authorization": f"Bearer {token}"}

url = (
    "https://management.azure.com/subscriptions/{sub_id}/"
    "providers/Microsoft.PolicyInsights/policyStates/latest/queryResults"
    "?api-version=2019-10-01"
)
response = requests.post(url, headers=headers, json={"$top": 1000})
data = response.json()["value"]
```

**Required Azure RBAC role:** `Security Reader` or `Policy Contributor` on target subscriptions.

---

## Technologies

| Tool | Purpose |
|------|---------|
| Python 3.x | Data generation, analytics, Excel generation |
| pandas | Data manipulation and analysis |
| openpyxl | Excel workbook creation and formatting |
| Chart.js 4.4 | Dashboard charting (CDN, no build step) |
| HTML/CSS/JS | Single-file self-contained dashboard |
| Azure Policy API | Real-world integration target |

---

## GRC Frameworks Referenced

- **CIS Microsoft Azure Foundations Benchmark v2.0** — Center for Internet Security
- **NIST SP 800-53 Rev 5** — NIST Security and Privacy Controls
- **ISO/IEC 27001:2022** — International information security standard
- **Microsoft Cloud Security Benchmark v3** — Azure-native security controls

---

*Part of the GRC Portfolio Series — demonstrating real-world governance, risk, and compliance tooling using simulated enterprise Azure environments.*
