# QRadar SOC Toolkit

Python scripts that automate routine IBM QRadar SIEM checks: log source inventory validation, onboarding sign-offs, rule effectiveness audits and application log verification.

[![Python 3.9+](https://img.shields.io/badge/python-3.9+-blue.svg)](https://www.python.org/downloads/)

None of the scripts changes QRadar configuration. They read through the REST API, run searches and generate reports, then write results to local files and Outlook.

## Scripts

| Script | What it does | Runs on |
|---|---|---|
| `Inventory_Validator.py` | Checks an Excel inventory against QRadar log sources and reports silent, missing or disabled ones | Windows + Outlook |
| `Signoff_Latest.py` | Reads sign-off request emails, checks each host and prepares a reply | Windows + Outlook |
| `SignOff_Manual.py` | Same host check for hostnames you type in | Windows + Outlook |
| `Signoff-Dashboard.py` | Local web dashboard for sign-off history | Any OS |
| `rules.py` | Compares rule activity over 1, 3 and 6 months using offense history | Windows + Outlook |
| `RuleTracker.py` | Reports dead and under-investigation rules using Use Case Manager data | Windows + Outlook |
| `qradar_rule_lookup.py` | Fills offense details into a spreadsheet of rule IDs | Any OS |
| `Logpull.py` | Checks that an application's expected events from EKS are reaching QRadar | Any OS |

## Setup

Requirements:

- Python 3.9 or later
- Network access to the QRadar console and an account allowed to read the APIs each script uses
- Desktop Outlook on Windows, for the scripts marked above
- The Use Case Manager app, for `RuleTracker.py`

```bash
git clone https://github.com/25S22/QRadar-Log-Source-Inventory-Validator.git
cd QRadar-Log-Source-Inventory-Validator
pip install -r requirements.txt
```

## Configuration

Each QRadar script has a configuration block near the top.

`Inventory_Validator.py`, `Signoff_Latest.py`, `SignOff_Manual.py` and `qradar_rule_lookup.py` read credentials from environment variables:

```powershell
$env:QRADAR_HOST     = "https://qradar.example.com"
$env:QRADAR_USERNAME = "api-user"
$env:QRADAR_PASSWORD = "..."
```

`qradar_rule_lookup.py` also accepts `QRADAR_SEC_TOKEN` in place of a username and password.

For `rules.py`, `RuleTracker.py` and `Logpull.py`, edit the values in the file. Do not commit real credentials.

> **TLS:** `VERIFY_SSL` is `False` by default. Set it to `True` wherever your console has a trusted certificate.

## Usage

### Log source inventory validation

```bash
python Inventory_Validator.py
```

Set `INPUT_EXCEL_PATH` and `SHEETS_TO_PROCESS` (`['all']` for every sheet). Each sheet needs these columns:

| In Qradar? | log source name | IP |
|---|---|---|
| Yes | example-server-01 | 192.0.2.10 |
| Pending-Maintenance | example-server-02 | 192.0.2.11 |

- Only rows marked `Yes` or `Pending-Maintenance` are checked. A maintenance host that is sending events again is flagged.
- Lookup is by name first, then by IP.
- A source is inactive after `ACTIVITY_THRESHOLD_DAYS` (default 7) without events. A time written in the QRadar log source group name or description, such as `SLA: 24 hours`, overrides it.
- **Results are written back into your input workbook**, so keep a copy. Problem rows also go to `inactive_and_errors.xlsx`, with an Outlook draft summary.

> **Check before use:** a row that is not found is marked `Inferred` (counted as active in charts) if its name contains `AP` or `FW`. This rule reflects one environment's wireless controller and FortiGate setup. It is case-sensitive and also matches names such as `SAP-01`. Change or remove it in the script if it does not apply to you.

### Sign-off automation

```bash
python Signoff_Latest.py --selftest   # test subject parsing without Outlook or QRadar
python Signoff_Latest.py              # process sign-off emails
python SignOff_Manual.py              # enter hostnames by hand
python Signoff-Dashboard.py           # open the dashboard (localhost only)
```

A request subject looks like `Security Signoff | SRV01 | SRV02`. Each result is tagged Active, Partial or Not Found and recorded in `signoff_data.json`, which the dashboard reads.

Before the first run, set your email address, escalation recipients, `TRIGGER_DL`, `SIGNOFF_FOLDER_NAME` (default `SIEM Signoffs`) and `OS_TYPE_GROUPS`.

Replies are saved as drafts by default. Automatic sending applies only to fully Active results, and needs `AUTO_SEND_ON_ACTIVE = True` and `AUTO_SEND_DRY_RUN = False`.

### Rule auditing

| You want | Use |
|---|---|
| Trends across 1, 3 and 6 months | `rules.py` |
| Dead rules independent of offense retention | `RuleTracker.py` |
| Offense details for a specific list of rules | `qradar_rule_lookup.py` |

**`rules.py`** classifies enabled rules as Dead, Recently Silent, Highly Active or Active, and produces an Excel workbook and an Outlook draft. Set `OUTPUT_DIR` first. Results are only as complete as your offense retention: if QRadar keeps less than six months, rules can look dead when they are not.

**`RuleTracker.py`** needs `OUTPUT_DIR`, `UCM_APP_ID` and, ideally, `UCM_AUTH_TOKEN`. Run once with `UCM_DEBUG = True` to confirm the response format for your Use Case Manager version. If `TRACKER_EXCEL_PATH` is set, it can update the tracker's "triggered" column, taking a backup first.

**`qradar_rule_lookup.py`** reads a `Rule ID` column (numeric ID or UUID):

```bash
python qradar_rule_lookup.py rules.xlsx --days 180 --dry-run
```

Remove `--dry-run` to save. A backup is made by default.

### EKS application log check

```bash
python Logpull.py
```

Set `LOG_SOURCE_NAME_PATTERN`, `TIME_RANGE_DAYS` and `VALIDATION_CASES`. The script asks for an application name and writes one worksheet per validation case to `qradar_eks_app_validation_report.xlsx`.

## Troubleshooting

| Problem | What to check |
|---|---|
| Authentication fails | Credentials, account permissions, lockout or expiry |
| Certificate error | Trust the console's CA, or set `VERIFY_SSL = False` for testing |
| Unexpected 4xx errors | Whether your QRadar release supports the API version the script sends |
| Outlook errors | Outlook is installed and open, and matches Python's 32/64-bit build |
| Sheet skipped | Column headers match the ones listed above |

## Data handling

Reports, logs and `signoff_data.json` can contain hostnames, IP addresses and email details. Keep them out of version control; the included `.gitignore` covers the common ones.
