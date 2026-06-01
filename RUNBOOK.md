# RUNBOOK — Azure Policy Compliance Assessment SOP

**Document Type:** Standard Operating Procedure  
**Version:** 1.0  
**Owner:** Cloud Governance / GRC Team  
**Effective Date:** 2026-05-31  
**Review Cycle:** Quarterly  

---

## 1. Purpose

This runbook defines the standard operating procedure for executing, reviewing, and escalating results from the Azure Policy Compliance Dashboard. It ensures consistent, repeatable governance assessments across all in-scope Azure subscriptions.

---

## 2. Scope

| In Scope | Details |
|----------|---------|
| Subscriptions | Production - Finance, Production - Operations, Development - Engineering, Staging - HR Systems, Production - Marketing |
| Frameworks | CIS Azure Benchmark v2.0, NIST SP 800-53, ISO 27001:2022, Azure Security Benchmark v3 |
| Categories | Compute, Networking, Storage, IAM, Monitoring, Data Protection |
| Frequency | Weekly quick scan · Monthly full report · Quarterly executive review |

---

## 3. Prerequisites

### 3.1 Software Dependencies

```bash
# Install required Python packages
pip install pandas openpyxl

# Verify installations
python -c "import pandas, openpyxl; print('Dependencies OK')"
```

### 3.2 Azure Access (Live Deployment)

- Azure AD account with `Security Reader` role on all in-scope subscriptions
- Azure CLI installed and authenticated: `az login`
- Or Service Principal with appropriate RBAC for automation

### 3.3 Repository

```bash
git clone https://github.com/<your-username>/azure-policy-compliance-dashboard.git
cd azure-policy-compliance-dashboard
```

---

## 4. Assessment Procedure

### 4.1 Weekly Quick Scan (15 minutes)

**Trigger:** Every Monday at 09:00 local time  
**Purpose:** Identify new critical/high non-compliance, track overdue SLAs

```bash
# Step 1: Generate fresh data (or pull from live Azure API)
python generate_compliance_data.py

# Step 2: Run analytics
python compliance_analysis.py

# Step 3: Open dashboard and review
open dashboard.html

# Focus areas for weekly scan:
# - Section A: Has overall compliance rate dropped >2% from last week?
# - Section F: Any new overdue findings?
# - Section E: Any new Critical cells in heatmap?
```

**Output:** Email summary to security-alerts DL if:
- Overall compliance drops below 70%
- Any new Critical overdue findings
- New subscription compliance drops below 70%

---

### 4.2 Monthly Full Report (1–2 hours)

**Trigger:** First business day of each month  
**Purpose:** Full GRC review, remediation tracking, executive reporting

```bash
# Step 1: Data collection
python generate_compliance_data.py

# Step 2: Analytics
python compliance_analysis.py

# Step 3: Excel report
python create_excel_report.py

# Step 4: Archive outputs
DATE=$(date +%Y%m)
mkdir -p archive/$DATE
cp data/compliance_summary.json archive/$DATE/
cp output/Azure_Policy_Compliance_Report.xlsx archive/$DATE/

# Step 5: Open dashboard for screenshots
open dashboard.html
```

**Deliverables:**
1. `Azure_Policy_Compliance_Report.xlsx` — send to compliance stakeholders
2. Dashboard screenshots for executive slides
3. Remediation assignments email to team owners

---

### 4.3 Quarterly Executive Review (Half day)

**Trigger:** Last week of each quarter  
**Purpose:** Board/leadership governance reporting, framework gap analysis, SLA review

**Agenda:**
1. 90-day trend analysis (Section G of dashboard)
2. Framework compliance scores vs. regulatory targets
3. Owner accountability review (top overdue owners)
4. Remediation backlog aging analysis
5. Risk score trajectory
6. Subscription risk ranking update

---

## 5. SLA Policy

| Severity | Remediation SLA | Escalation |
|----------|----------------|-----------|
| **Critical** | 7 days | Immediate email to CISO + subscription owner |
| **High** | 14 days | Email to Cloud Ops Lead on Day 10 |
| **Medium** | 30 days | Weekly reminder to assigned owner |
| **Low** | 60 days | Monthly digest to team lead |

---

## 6. Escalation Matrix

```
FINDING OVERDUE < 7 days
        │
        ▼
Assigned Owner (direct notification)
        │
        │ No response in 48h
        ▼
Team Lead (Cloud Ops / IAM / Network / Data Platform)
        │
        │ Critical: No resolution in 5 days
        ▼
Cloud Security Manager
        │
        │ 7+ days past SLA (Critical)
        ▼
CISO / Executive Sponsor
```

### 6.1 Contact Groups

| Role | Scope | Action Required |
|------|-------|----------------|
| Cloud Ops Team | Storage, Compute | Patch/configure resources |
| IAM Team | Identity, Access | Access policy remediation |
| Network Team | NSGs, VNets, FW | Network rule remediation |
| Data Platform Team | SQL, Key Vault | Data encryption/audit |
| Security Team | Cross-cutting | Policy enforcement |
| Finance IT | Finance subscription | Business unit coordination |
| HR Systems Team | HR subscription | Business unit coordination |

---

## 7. Interpretation Guide

### 7.1 Compliance Rate Thresholds

| Rate | Status | Action |
|------|--------|--------|
| ≥ 90% | ✅ GOOD | Maintain; review exemptions quarterly |
| 70–89% | ⚠ REVIEW | Assign owners; weekly tracking |
| < 70% | ❌ AT RISK | Immediate remediation plan; executive notification |

### 7.2 Risk Score Interpretation

Risk Score = Σ (NonCompliant Count × Severity Weight)  
Weights: Critical=10, High=5, Medium=2, Low=1

| Score Range | Interpretation |
|-------------|---------------|
| < 1,000 | Low exposure |
| 1,000–5,000 | Moderate — active remediation required |
| 5,000–10,000 | High — executive attention required |
| > 10,000 | Critical — immediate incident response |

---

## 8. Connecting to Live Azure Tenant

### 8.1 Authentication

```bash
# Option A: Azure CLI (interactive)
az login
az account set --subscription <subscription-id>

# Option B: Service Principal (automation)
export AZURE_CLIENT_ID="<app-id>"
export AZURE_CLIENT_SECRET="<secret>"
export AZURE_TENANT_ID="<tenant-id>"
```

### 8.2 API Call (replace generate_compliance_data.py)

```python
from azure.identity import DefaultAzureCredential
from azure.mgmt.policyinsights import PolicyInsightsClient

credential = DefaultAzureCredential()

SUBSCRIPTIONS = [
    "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx",  # Finance
    "yyyyyyyy-yyyy-yyyy-yyyy-yyyyyyyyyyyy",  # Operations
]

records = []
for sub_id in SUBSCRIPTIONS:
    client = PolicyInsightsClient(credential, sub_id)
    states = client.policy_states.list_query_results_for_subscription(
        policy_states_resource="latest",
        subscription_id=sub_id,
        query_options={"$top": 1000}
    )
    for state in states:
        records.append({
            "subscription_id": sub_id,
            "compliance_state": state.compliance_state,
            "policy_definition": state.policy_definition_name,
            # ... map remaining fields
        })
```

### 8.3 Required API Permissions

```
Microsoft.PolicyInsights/policyStates/read
Microsoft.PolicyInsights/policyEvents/read
Microsoft.Authorization/policyAssignments/read
```

Assign via: `Security Reader` built-in role at subscription scope.

---

## 9. Troubleshooting

| Issue | Cause | Fix |
|-------|-------|-----|
| `ModuleNotFoundError: pandas` | Missing dependency | `pip install pandas openpyxl` |
| Empty dashboard charts | `compliance_summary.json` missing | Run `compliance_analysis.py` first |
| Excel formula errors | Data mismatch | Delete output file and re-run |
| Dashboard won't open locally | CORS restriction | Use VS Code Live Server or Python: `python -m http.server 8080` |
| All compliance = 100% | Filter active | Check severity filter checkboxes in dashboard |

---

## 10. Change Log

| Version | Date | Author | Changes |
|---------|------|--------|---------|
| 1.0 | 2026-05-31 | GRC Team | Initial release |

---

*This SOP should be reviewed and updated whenever: subscription scope changes, new frameworks are added, SLA policies are revised, or Azure API endpoints change.*
