# Azure Management & Reporting Toolset

A collection of PowerShell automation tools for querying, analyzing, and reporting on Azure infrastructure across multiple tenants and subscriptions.

## Features

- **Azure Virtual Desktop (AVD) Statistics (`avd-stats.ps1`)**: Discovers host pools across subscriptions, auto-resolves linked Log Analytics workspaces, and aggregates active sessions, active users, closed sessions (24h), and monthly unique users (30d).
- **Azure Cost Reporting (`azure-cost-report.ps1`)**: Queries Azure Cost Management REST APIs per tenant and subscription, categorizing monthly spend by pricing model (`Reservation`, `OnDemand`, `SavingsPlan`).
- **Multi-Tenant Cost Aggregation (`Merge-CostReports.ps1`)**: Merges multiple single-tenant cost reports into a consolidated master report with dynamic chronological pivoting and tenant subtotals.
- **GitHub Repository Activity Report (`github-activity-report.sh`)**: Bash + `gh` + Python (`openpyxl`) tool that queries GitHub GraphQL APIs to compare two calendar years month-by-month (commits, code line changes, releases, tags, pull requests, reviews, issues, active contributors, and YTD apples-to-apples totals) and exports a multi-sheet MS Excel (`.xlsx`) workbook with charts.

---

## Directory Structure

```text
.
├── AvdStats/
│   └── avd-stats.ps1             # AVD active sessions & user statistics
├── AzureCost/
│   ├── azure-cost-report.ps1     # Legacy monthly cost query by pricing model
│   ├── azure-cost-report-v2.ps1  # v2 monthly cost query with high-level resource type (VM, DB, etc.)
│   └── Merge-CostReports.ps1     # Multi-tenant cost consolidation and merge tool
├── GitHub/
│   └── github-activity-report.sh  # GitHub repo YoY monthly & yearly Excel report (Bash)
├── Output/                       # Default destination for generated CSV reports
└── README.md
```

---

## Prerequisites & Installation

### PowerShell Requirements

The scripts run on **PowerShell 7+ (`pwsh`)** or **Windows PowerShell 5.1**. Required Azure PowerShell modules are automatically detected and installed in the user scope if missing:

- `Az.Accounts`
- `Az.Resources`
- `Az.Monitor`
- `Az.OperationalInsights`

To manually install the Azure PowerShell module suite:

```powershell
pwsh -Command "Install-Module -Name Az -Scope CurrentUser -Force -AllowClobber"
```

### Azure RBAC Permissions (Read-Only)

The scripts only perform read queries. Ensure your Azure identity has the following roles:

- **AVD Stats**: `Reader` or `Desktop Virtualization Reader` on subscriptions/host pools, and `Monitoring Reader` or `Log Analytics Reader` on target Log Analytics workspaces.
- **Cost Reports**: `Cost Management Reader` (or `Reader` / `Billing Reader`) on target subscriptions.

### GitHub CLI & Python Requirements

The GitHub activity report (`GitHub/github-activity-report.sh`) uses Bash, [GitHub CLI (`gh`)](https://cli.github.com/) authenticated (`gh auth login`) with read access to the target repository, and `python3` (automatically provisions `openpyxl` in `~/.cache/a-tools/venv` if not already installed). PowerShell is only used for the Azure scripts.

> [!NOTE]
> **READ-ONLY GUARANTEE**: All scripts strictly query data (`Get-*`, `Connect-*`, `Set-AzContext`, `Invoke-AzOperationalInsightsQuery`, and `Invoke-RestMethod` to `Microsoft.CostManagement/query`). No cloud resources, budgets, subscriptions, or settings are ever created, modified, or deleted.

---

## Usage Guide

### 1. Azure Virtual Desktop (AVD) Stats

Collects active sessions and user counts across all host pools in a tenant:

```bash
# Interactive tenant selection (writes to Output/ by default)
pwsh AvdStats/avd-stats.ps1

# Target specific tenant by Name
pwsh AvdStats/avd-stats.ps1 -Tenant "AlternativeSoft"

# Target specific tenant by Tenant ID GUID and filter to specific subscription(s)
pwsh AvdStats/avd-stats.ps1 -TenantId "842ae988-60f7-4e75-9477-32c43f90daf5" -Subscription "ASWeb"

# Target specific tenant with multiple subscriptions
pwsh AvdStats/avd-stats.ps1 -Tenant "AlternativeSoft.cloud" -Subscriptions "CIBC","Wilshire" -OutputDir "Output"
```

#### Output Schema (`avd_active_sessions_<Tenant>_<Timestamp>.csv`)

| Column           | Description                                                            |
| :--------------- | :--------------------------------------------------------------------- |
| `HostPoolName`   | Name of the Azure Virtual Desktop host pool                            |
| `ActiveSessions` | Number of currently open sessions (`State == 'Connected'` in last 24h) |
| `ActiveUsers`    | Distinct users with active sessions                                    |
| `ClosedSessions` | Sessions that completed in the last 24 hours                           |
| `UsersLastMonth` | Unique active users with any connection in the last 30 days            |

---

### 2. Azure Cost Reports

#### A. Resource-Categorized Report (`azure-cost-report-v2.ps1` - Recommended)

Collects monthly actual cost broken down by **Pricing Model** (`Reservation`, `OnDemand`, `SavingsPlan`) AND **High-Level Resource Type** (`Virtual Machines`, `Databases`, `Storage`, `Networking`, etc.):

```bash
# Interactive tenant selection (defaults to last 12 months, outputs to Output/)
pwsh AzureCost/azure-cost-report-v2.ps1

# Target specific tenant and subscription
pwsh AzureCost/azure-cost-report-v2.ps1 -Tenant "AlternativeSoft.cloud" -Subscriptions "PNC Bank" -MonthsBack 6

# Skip current incomplete month (reports only last fully closed month)
pwsh AzureCost/azure-cost-report-v2.ps1 -Tenant "AlternativeSoft.cloud" -Subscriptions "PNC Bank" -MonthsBack 1 -SkipCurrentMonth

# Drill down into specific products/SKUs (to investigate unreserved VM sizes or DB tiers)
pwsh AzureCost/azure-cost-report-v2.ps1 -Tenant "AlternativeSoft.cloud" -Subscriptions "PNC Bank" -GroupBy Product
```

##### Output Schema (`cost_<Tenant>_flat_<Timestamp>.csv`):
- **Columns**: `TenantName`, `SubscriptionName`, `SubscriptionId`, `Month`, `ResourceCategory`, `ServiceName`, `PricingModel`, `Cost`, `Currency`
- **High-Level Resource Categories**: Spend is automatically categorized into clean buckets (`Virtual Machines`, `Databases`, `Storage`, `Networking`, `Virtual Desktop`, `Web & App Services`, `Management & Security`, `Other`) to maintain low column counts while clearly distinguishing VM vs Database vs Storage vs Network costs.
- **Skip Current Month**: Pass `-SkipCurrentMonth` (alias `-ExcludeCurrentMonth`) to exclude the current in-progress month and align reporting to the last completed calendar month.
- **GroupBy Modes**: Pass `-GroupBy` with `Category` (default), `Product` (for granular SKU / VM series drilldown), `ServiceFamily`, `ResourceGroup`, `ResourceType`, or `None`.

#### B. Legacy Report (`azure-cost-report.ps1`)

The original report remains completely untouched and produces cost records aggregated solely by `PricingModel`:

```bash
# Standard 12-month query
pwsh AzureCost/azure-cost-report.ps1 -Tenant "AlternativeSoft" -MonthsBack 12

# Skip current month in legacy script by setting -EndDate to the last day of the previous month
pwsh AzureCost/azure-cost-report.ps1 -Tenant "AlternativeSoft.cloud" -Subscriptions "PNC Bank" -EndDate "2026-10-31" -MonthsBack 1
```

##### Output Schema:
- **Columns**: `TenantName`, `SubscriptionName`, `SubscriptionId`, `Month`, `PricingModel`, `Cost`, `Currency`

---

### 3. Merging Multi-Tenant Cost Reports

Combines individual tenant cost CSV files into a unified master report:

```bash
# Scans Output/ directory, auto-detects latest tenant runs, and creates master file
pwsh AzureCost/Merge-CostReports.ps1

# Explicit input/output directories
pwsh AzureCost/Merge-CostReports.ps1 -InputDir "Output" -OutputDir "Output"

# Explicit list of specific CSV files
pwsh AzureCost/Merge-CostReports.ps1 -Files "Output/cost_AlternativeSoft_flat_20260805_1746.csv","Output/cost_AlternativeSoft_cloud_flat_20260805_1746.csv"
```

#### Master Output:

- **`cost_MASTER_flat_<Timestamp>.csv`**: Consolidated cost report across all tenants and subscriptions with an on-screen summary table.

---

## Typical Multi-Tenant Workflow

```bash
# Step 1: Run cost report for Tenant 1
pwsh AzureCost/azure-cost-report.ps1 -Tenant "AlternativeSoft" -OutputDir "Output"

# Step 2: Run cost report for Tenant 2
pwsh AzureCost/azure-cost-report.ps1 -Tenant "AlternativeSoft.cloud" -OutputDir "Output"

# Step 3: Merge into consolidated master report
pwsh AzureCost/Merge-CostReports.ps1 -InputDir "Output" -OutputDir "Output"

# Step 4: Run AVD usage stats for both tenants
pwsh AvdStats/avd-stats.ps1 -Tenant "AlternativeSoft" -OutputDir "Output"
pwsh AvdStats/avd-stats.ps1 -Tenant "AlternativeSoft.cloud" -OutputDir "Output"
```

---

### 4. GitHub Repository Activity Comparison (MS Excel)

Compares two calendar years of repository activity month-by-month (`Jan`–`Dec`) with full-year and apples-to-apples YTD summaries, exported as a multi-sheet MS Excel (`.xlsx`) workbook:

```bash
# Compare 2025 vs 2026 for a repository URL (writes .xlsx to Output/)
./GitHub/github-activity-report.sh --repo "https://github.com/alternativesoft/web" --compare-year 2025 --year 2026

# Positional repo argument (defaults to previous year vs current year)
./GitHub/github-activity-report.sh "https://github.com/alternativesoft/web"

# Custom branch and output directory
./GitHub/github-activity-report.sh -r "alternativesoft/web" -b "main" -o "Output"

# Include line-change counts from merge commits (excluded by default)
./GitHub/github-activity-report.sh -r "alternativesoft/web" --include-merge-lines
```

#### Output (`github_activity_<repo>_<CompareYear>_vs_<Year>_<Timestamp>.xlsx`)
- **`Yearly Summary` sheet**: Full-year and YTD comparison across commits, code line changes, active committers, active days, GitHub releases, Git tags, PRs, reviews, merge times, and issues.
- **`Monthly Comparison` sheet**: Month-by-month (`01 (Jan)`–`12 (Dec)`) plus `TOTAL` row with embedded clustered column charts (Monthly Commits, Monthly Lines Changed, Monthly PRs Merged).
- **`Releases & Tags` sheet**: Chronological list of all GitHub Releases and Git Tags across both years.
- **`Top Contributors` sheet**: Top 10 contributors per year with commit counts, share %, and line changes.
