"""
generate_compliance_data.py
Generates realistic mock Azure Policy compliance data across simulated subscriptions.
Outputs: data/azure_policy_compliance.csv and data/azure_policy_compliance.json
"""

import json
import random
import uuid
from datetime import datetime, timedelta

import pandas as pd

random.seed(42)

SUBSCRIPTIONS = [
    {"id": "sub-prod-finance-001", "name": "Production - Finance"},
    {"id": "sub-prod-operations-002", "name": "Production - Operations"},
    {"id": "sub-dev-engineering-003", "name": "Development - Engineering"},
    {"id": "sub-staging-hr-004", "name": "Staging - HR Systems"},
    {"id": "sub-prod-marketing-005", "name": "Production - Marketing"},
]

FRAMEWORKS = [
    "CIS Azure Benchmark v2.0",
    "NIST SP 800-53",
    "ISO 27001:2022",
    "Azure Security Benchmark v3",
]

CATEGORIES = ["Compute", "Networking", "Storage", "IAM", "Monitoring", "Data Protection"]

POLICY_DEFINITIONS = {
    "Compute": [
        ("Ensure VMs use managed disks", "High"),
        ("Ensure endpoint protection is installed on VMs", "Critical"),
        ("Ensure VM OS disk encryption is enabled", "Critical"),
        ("Ensure Just-in-Time access is applied on VMs", "High"),
        ("Disable IP forwarding on VM NICs", "Medium"),
        ("Ensure VM extensions are approved", "Medium"),
        ("Require automatic OS upgrades on VMSS", "Low"),
        ("Ensure VM backup is enabled", "High"),
    ],
    "Networking": [
        ("Ensure NSG flow logs are enabled", "High"),
        ("Restrict SSH access from internet", "Critical"),
        ("Restrict RDP access from internet", "Critical"),
        ("Ensure Azure DDoS Protection Standard is enabled", "High"),
        ("Ensure Network Watcher is enabled per region", "Medium"),
        ("Deny open inbound ports on NSGs", "High"),
        ("Ensure HTTPS only on App Services", "High"),
        ("Ensure Web Application Firewall is enabled", "Medium"),
    ],
    "Storage": [
        ("Ensure storage accounts use HTTPS only", "High"),
        ("Ensure storage account public access is disabled", "Critical"),
        ("Enable Azure Defender for Storage", "High"),
        ("Ensure storage account uses CMK encryption", "Medium"),
        ("Audit unrestricted network access to storage accounts", "High"),
        ("Ensure soft delete is enabled for blob storage", "Medium"),
        ("Ensure geo-redundant storage is enabled", "Low"),
        ("Require secure transfer to storage accounts", "High"),
    ],
    "IAM": [
        ("Ensure MFA is enabled for all privileged users", "Critical"),
        ("Ensure MFA is enabled for all users", "High"),
        ("Ensure no custom subscription owner roles exist", "High"),
        ("Audit accounts with owner permissions on subscriptions", "Critical"),
        ("Ensure external accounts with write permissions are removed", "High"),
        ("Enable Azure AD Privileged Identity Management", "High"),
        ("Ensure service principals use certificates not passwords", "Medium"),
        ("Ensure guest accounts are reviewed monthly", "Medium"),
    ],
    "Monitoring": [
        ("Ensure activity log alert for policy assignment changes", "High"),
        ("Ensure activity log alert for NSG changes", "Medium"),
        ("Ensure activity log alert for security solution changes", "Medium"),
        ("Ensure diagnostic settings are enabled on all resources", "High"),
        ("Ensure Log Analytics workspace data retention >= 90 days", "Medium"),
        ("Ensure Microsoft Defender for Cloud is enabled", "High"),
        ("Ensure auto-provisioning of monitoring agents is on", "Medium"),
        ("Ensure email notification to subscription owners is set", "Low"),
    ],
    "Data Protection": [
        ("Enable Azure Defender for SQL", "High"),
        ("Ensure SQL server auditing is enabled", "High"),
        ("Ensure TDE is enabled on SQL databases", "Critical"),
        ("Ensure SQL servers have Azure AD admin configured", "High"),
        ("Enable Transparent Data Encryption on SQL databases", "Critical"),
        ("Ensure SQL database backup retention >= 90 days", "Medium"),
        ("Audit SQL servers with vulnerability assessment", "High"),
        ("Ensure Key Vault purge protection is enabled", "Medium"),
    ],
}

RESOURCE_TYPES = {
    "Compute": ["Microsoft.Compute/virtualMachines", "Microsoft.Compute/virtualMachineScaleSets"],
    "Networking": ["Microsoft.Network/networkSecurityGroups", "Microsoft.Network/virtualNetworks", "Microsoft.Network/applicationGateways"],
    "Storage": ["Microsoft.Storage/storageAccounts", "Microsoft.Storage/blobServices"],
    "IAM": ["Microsoft.Authorization/roleAssignments", "Microsoft.AAD/domainServices"],
    "Monitoring": ["Microsoft.Insights/diagnosticSettings", "Microsoft.OperationalInsights/workspaces"],
    "Data Protection": ["Microsoft.Sql/servers", "Microsoft.Sql/servers/databases", "Microsoft.KeyVault/vaults"],
}

OWNERS = [
    "Cloud Ops Team", "Security Team", "DevOps - Engineering", "Network Team",
    "IAM Team", "Data Platform Team", "Finance IT", "HR Systems Team",
]

SEVERITY_NON_COMPLIANCE_WEIGHTS = {"Critical": 0.38, "High": 0.30, "Medium": 0.18, "Low": 0.10}

BASE_DATE = datetime(2026, 5, 30, 14, 0, 0)


def gen_resource_id(subscription_id, category, resource_type):
    rg = random.choice(["rg-core", "rg-security", "rg-networking", "rg-data", "rg-compute"])
    name = f"{resource_type.split('/')[-1].lower()}-{random.randint(100, 999)}"
    return f"/subscriptions/{subscription_id}/resourceGroups/{rg}/providers/{resource_type}/{name}"


def should_be_compliant(severity, subscription_name):
    base_rates = {"Production - Finance": 0.88, "Production - Operations": 0.84,
                  "Development - Engineering": 0.72, "Staging - HR Systems": 0.78,
                  "Production - Marketing": 0.80}
    severity_penalty = {"Critical": 0.10, "High": 0.06, "Medium": 0.02, "Low": 0.00}
    rate = base_rates[subscription_name] - severity_penalty[severity]
    return random.random() < rate


def gen_remediation_due(compliance_state, severity, last_evaluated):
    if compliance_state != "NonCompliant":
        return None
    sla_days = {"Critical": 7, "High": 14, "Medium": 30, "Low": 60}
    days = sla_days[severity]
    offset = random.randint(-days, days * 2)
    return (last_evaluated + timedelta(days=days + offset)).strftime("%Y-%m-%d")


records = []

for sub in SUBSCRIPTIONS:
    for framework in FRAMEWORKS:
        for category, policies in POLICY_DEFINITIONS.items():
            for policy_name, severity in policies:
                num_resources = random.randint(2, 6)
                resource_type = random.choice(RESOURCE_TYPES[category])
                for _ in range(num_resources):
                    hours_ago = random.randint(0, 48)
                    last_evaluated = BASE_DATE - timedelta(hours=hours_ago)
                    compliance_state = "Compliant" if should_be_compliant(severity, sub["name"]) else "NonCompliant"
                    if compliance_state == "Compliant" and random.random() < 0.03:
                        compliance_state = "Exempt"
                    records.append({
                        "subscription_id": sub["id"],
                        "subscription_name": sub["name"],
                        "policy_initiative": framework,
                        "policy_definition": policy_name,
                        "category": category,
                        "compliance_state": compliance_state,
                        "severity": severity,
                        "resource_id": gen_resource_id(sub["id"], category, resource_type),
                        "resource_type": resource_type,
                        "last_evaluated": last_evaluated.strftime("%Y-%m-%dT%H:%M:%SZ"),
                        "remediation_due": gen_remediation_due(compliance_state, severity, last_evaluated),
                        "assigned_owner": random.choice(OWNERS),
                    })

df = pd.DataFrame(records)
df = df.sample(frac=1, random_state=42).reset_index(drop=True)

out_csv = "data/azure_policy_compliance.csv"
out_json = "data/azure_policy_compliance.json"

df.to_csv(out_csv, index=False)
df.to_json(out_json, orient="records", indent=2)

total = len(df)
compliant = (df["compliance_state"] == "Compliant").sum()
non_compliant = (df["compliance_state"] == "NonCompliant").sum()
exempt = (df["compliance_state"] == "Exempt").sum()

print(f"Generated {total} records")
print(f"  Compliant:     {compliant} ({compliant/total*100:.1f}%)")
print(f"  NonCompliant:  {non_compliant} ({non_compliant/total*100:.1f}%)")
print(f"  Exempt:        {exempt} ({exempt/total*100:.1f}%)")
print(f"Saved to {out_csv} and {out_json}")
