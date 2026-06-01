"""
compliance_analysis.py
Parses Azure Policy compliance data, calculates GRC metrics, and produces compliance_summary.json.
"""

import json
from datetime import datetime

import pandas as pd

INPUT_CSV = "data/azure_policy_compliance.csv"
OUTPUT_JSON = "data/compliance_summary.json"

df = pd.read_csv(INPUT_CSV, parse_dates=["last_evaluated"])
df["remediation_due"] = pd.to_datetime(df["remediation_due"], errors="coerce")

today = datetime(2026, 5, 31)

# ── Helper ────────────────────────────────────────────────────────────────────

def compliance_rate(subset):
    total = len(subset)
    if total == 0:
        return 0.0
    return round((subset["compliance_state"] == "Compliant").sum() / total * 100, 2)


# ── Overall KPIs ──────────────────────────────────────────────────────────────

total_evaluated = len(df)
total_compliant = int((df["compliance_state"] == "Compliant").sum())
total_non_compliant = int((df["compliance_state"] == "NonCompliant").sum())
total_exempt = int((df["compliance_state"] == "Exempt").sum())
overall_rate = round(total_compliant / total_evaluated * 100, 2)

nc_df = df[df["compliance_state"] == "NonCompliant"].copy()
nc_df["days_overdue"] = (today - nc_df["remediation_due"]).dt.days.clip(lower=0)
overdue_count = int((nc_df["days_overdue"] > 0).sum())

severity_order = ["Critical", "High", "Medium", "Low"]

# ── Compliance by Subscription ────────────────────────────────────────────────

by_sub = []
for sub_name, grp in df.groupby("subscription_name"):
    sub_nc = grp[grp["compliance_state"] == "NonCompliant"]
    by_sub.append({
        "subscription": sub_name,
        "total": int(len(grp)),
        "compliant": int((grp["compliance_state"] == "Compliant").sum()),
        "non_compliant": int(len(sub_nc)),
        "exempt": int((grp["compliance_state"] == "Exempt").sum()),
        "compliance_rate": compliance_rate(grp),
        "severity_breakdown": {
            s: int((sub_nc["severity"] == s).sum()) for s in severity_order
        },
    })
by_sub.sort(key=lambda x: x["compliance_rate"])

# ── Compliance by Category ────────────────────────────────────────────────────

by_category = []
for cat, grp in df.groupby("category"):
    cat_nc = grp[grp["compliance_state"] == "NonCompliant"]
    by_category.append({
        "category": cat,
        "total": int(len(grp)),
        "compliant": int((grp["compliance_state"] == "Compliant").sum()),
        "non_compliant": int(len(cat_nc)),
        "compliance_rate": compliance_rate(grp),
        "severity_breakdown": {
            s: int((cat_nc["severity"] == s).sum()) for s in severity_order
        },
    })
by_category.sort(key=lambda x: x["compliance_rate"])

# ── Compliance by Framework ───────────────────────────────────────────────────

by_framework = []
for fw, grp in df.groupby("policy_initiative"):
    by_framework.append({
        "framework": fw,
        "total": int(len(grp)),
        "compliant": int((grp["compliance_state"] == "Compliant").sum()),
        "non_compliant": int((grp["compliance_state"] == "NonCompliant").sum()),
        "compliance_rate": compliance_rate(grp),
    })
by_framework.sort(key=lambda x: x["compliance_rate"])

# ── Framework × Subscription Matrix ──────────────────────────────────────────

fw_sub_matrix = {}
for fw, fw_grp in df.groupby("policy_initiative"):
    fw_sub_matrix[fw] = {}
    for sub, sub_grp in fw_grp.groupby("subscription_name"):
        fw_sub_matrix[fw][sub] = compliance_rate(sub_grp)

# ── Severity Distribution (non-compliant only) ────────────────────────────────

severity_dist = {s: int((nc_df["severity"] == s).sum()) for s in severity_order}

# ── Top 10 Non-Compliant Policies ─────────────────────────────────────────────

policy_nc = (
    nc_df.groupby(["policy_definition", "severity", "category", "policy_initiative"])
    .agg(
        affected_resources=("resource_id", "nunique"),
        assigned_owner=("assigned_owner", lambda x: x.mode()[0]),
        earliest_due=("remediation_due", "min"),
    )
    .reset_index()
)

sev_rank = {"Critical": 0, "High": 1, "Medium": 2, "Low": 3}
policy_nc["sev_rank"] = policy_nc["severity"].map(sev_rank)
policy_nc = policy_nc.sort_values(["sev_rank", "affected_resources"], ascending=[True, False]).head(10)

top_policies = []
for _, row in policy_nc.iterrows():
    due = row["earliest_due"]
    due_str = due.strftime("%Y-%m-%d") if pd.notna(due) else None
    days_od = int((today - due).days) if pd.notna(due) and due < today else 0
    top_policies.append({
        "policy": row["policy_definition"],
        "severity": row["severity"],
        "category": row["category"],
        "framework": row["policy_initiative"],
        "affected_resources": int(row["affected_resources"]),
        "assigned_owner": row["assigned_owner"],
        "remediation_due": due_str,
        "days_overdue": days_od,
    })

# ── Remediation Aging ─────────────────────────────────────────────────────────

aging_buckets = {
    "on_track": int((nc_df["days_overdue"] <= 0).sum()),
    "1_7_days": int(((nc_df["days_overdue"] > 0) & (nc_df["days_overdue"] <= 7)).sum()),
    "8_30_days": int(((nc_df["days_overdue"] > 7) & (nc_df["days_overdue"] <= 30)).sum()),
    "31_plus_days": int((nc_df["days_overdue"] > 30).sum()),
}

# ── 90-Day Simulated Trend ────────────────────────────────────────────────────

import random as _rnd
_rnd.seed(7)

trend_data = []
sub_names = [s["subscription"] for s in by_sub]
sub_start_rates = {
    "Production - Finance": 78,
    "Production - Operations": 73,
    "Development - Engineering": 61,
    "Staging - HR Systems": 67,
    "Production - Marketing": 70,
}
for day_offset in range(89, -1, -1):
    date = today - pd.Timedelta(days=day_offset)
    day_entry = {"date": date.strftime("%Y-%m-%d"), "subscriptions": {}}
    for sub in sub_names:
        base = sub_start_rates[sub]
        progress = (89 - day_offset) / 89
        target = by_sub[[s["subscription"] for s in by_sub].index(sub)]["compliance_rate"]
        rate = base + (target - base) * progress + _rnd.uniform(-1.5, 1.5)
        rate = round(min(max(rate, 0), 100), 1)
        day_entry["subscriptions"][sub] = rate
    trend_data.append(day_entry)

# ── Severity Heatmap Matrix (Subscription × Category) ─────────────────────────

heatmap = {}
for sub in df["subscription_name"].unique():
    heatmap[sub] = {}
    sub_nc = nc_df[nc_df["subscription_name"] == sub]
    for cat in df["category"].unique():
        cat_nc = sub_nc[sub_nc["category"] == cat]
        if len(cat_nc) == 0:
            heatmap[sub][cat] = {"count": 0, "dominant_severity": "None"}
        else:
            dominant = cat_nc["severity"].map(sev_rank).idxmin() if len(cat_nc) > 0 else None
            dom_sev = cat_nc.loc[dominant, "severity"] if dominant is not None else "Low"
            heatmap[sub][cat] = {
                "count": int(len(cat_nc)),
                "dominant_severity": dom_sev,
            }

# ── Owner Accountability ──────────────────────────────────────────────────────

owner_stats = []
for owner, grp in nc_df.groupby("assigned_owner"):
    od_grp = grp[grp["days_overdue"] > 0]
    owner_stats.append({
        "owner": owner,
        "total_findings": int(len(grp)),
        "overdue": int(len(od_grp)),
        "avg_days_overdue": round(float(od_grp["days_overdue"].mean()), 1) if len(od_grp) > 0 else 0,
    })
owner_stats.sort(key=lambda x: x["overdue"], reverse=True)

# ── Risk Score ────────────────────────────────────────────────────────────────

sev_weights = {"Critical": 10, "High": 5, "Medium": 2, "Low": 1}
risk_score = sum(severity_dist[s] * sev_weights[s] for s in severity_order)
max_possible = total_evaluated * sev_weights["Critical"]
risk_pct = round(risk_score / max_possible * 100, 1)

# ── Assemble Summary ──────────────────────────────────────────────────────────

summary = {
    "generated_at": today.strftime("%Y-%m-%dT%H:%M:%SZ"),
    "kpis": {
        "total_evaluated": total_evaluated,
        "total_compliant": total_compliant,
        "total_non_compliant": total_non_compliant,
        "total_exempt": total_exempt,
        "overall_compliance_rate": overall_rate,
        "overdue_findings": overdue_count,
        "risk_score": risk_score,
        "risk_pct": risk_pct,
    },
    "by_subscription": by_sub,
    "by_category": by_category,
    "by_framework": by_framework,
    "framework_subscription_matrix": fw_sub_matrix,
    "severity_distribution": severity_dist,
    "top_non_compliant_policies": top_policies,
    "remediation_aging": aging_buckets,
    "trend_90d": trend_data,
    "heatmap": heatmap,
    "owner_accountability": owner_stats,
}

with open(OUTPUT_JSON, "w") as f:
    json.dump(summary, f, indent=2)

print(f"Overall Compliance Rate : {overall_rate}%")
print(f"Total Records           : {total_evaluated}")
print(f"Non-Compliant           : {total_non_compliant}")
print(f"Overdue Findings        : {overdue_count}")
print(f"Risk Score              : {risk_score} ({risk_pct}% of max)")
print(f"Saved summary → {OUTPUT_JSON}")
