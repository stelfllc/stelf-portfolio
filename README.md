# STELF Portfolio

Practical, self-contained Python tools built by [Lee — STELF Consulting](https://stelfsolutions.com) to solve real-world problems for small businesses and households: legal open-data sourcing, encrypted persistence, document parsing, and financial automation.

No API keys. No paid services. Standard-library first, with every script commented for readers.

---

## 🛰️ Headline Project: Local Business Prospect Scout (`new_business_scout.py`)

A weekly "radar" for **newly opened small businesses within a 50-mile radius** of a configurable home base — built for a solo consultancy that needs to know the moment a new prospect opens its doors.

**How it works:**
- Pulls every named shop, office, craft, healthcare, and amenity business from the **OpenStreetMap Overpass API** (free, legal, no key required)
- Diffs against last week's snapshot — **only genuinely new businesses are surfaced**
- Snapshots are stored **Fernet-encrypted at rest** (AES), with the key kept separately from the data
- Each new business is **profiled and scored against a client-fit model**: category fit, independent-vs-chain detection, data richness, and distance-to-home
- Prospects are tiered `HOT / WARM / COLD / OUT` and streamed into two cumulative CSV pipelines: `qualified_biz.csv` and `ruled_out_biz.csv`
- National chains, places of worship, schools, and public entities are auto-ruled-out with the reason recorded

**Showcases:** API integration with retry/mirror failover, encrypted local persistence, diffing engines, rules-based classification, and unattended scheduling via Windows Task Scheduler.

*Business data © OpenStreetMap contributors, licensed under ODbL.*

---

## 🚗 Transaction Mileage Analyzer (`transaction_mileage_analyzer.py`)

Estimates **real driving mileage from bank and card statement PDFs** — turning transaction descriptions into town-to-town mileage without any GPS or tracking app.

- Parses multi-format statement PDFs (checking + credit card layouts) using only the standard library
- Extracts merchant transactions and amounts with tolerant regex handling of three different date and amount formats
- Classifies each merchant to a town via an override list plus keyword rules
- Separates driving spend from non-driving activity (online purchases, subscriptions, bills, transfers, fees)
- Flags long regional trips separately for audit
- Outputs a mileage rollup suitable for tax record-keeping

**Showcases:** PDF text extraction, defensive regex engineering, heuristic classification, real-world data messiness handled without third-party dependencies.

---

## 💼 Budget Workbook Generator (`family_workbook_builder.py`)

Generates a full **budget workbook from raw account statements**: income classification, category rules, fixed-bill modeling, and savings ramp targets.

- Multi-account statement loaders with format-sniffing
- First-match-wins category rules engine for merchant descriptions
- Transfer/internal-movement filtering so internal shuffles never inflate spending
- Estimated vs. actual income lines with side-income detection
- All personal values (bill amounts, providers, holder names) are read from **environment variables**, keeping the tool data-neutral and shareable

**Showcases:** clean separation of configuration from logic, data aggregation, and producing a human-readable financial deliverable from messy inputs.

---

## Shared Design Principles

| Principle | In practice |
|---|---|
| **Zero keys, zero cost** | Everything runs on free/open APIs and the standard library |
| **Encrypted at rest** | Sensitive caches are Fernet-encrypted; keys never sit next to data |
| **Idempotent & schedulable** | Every tool is safe to run weekly, unattended, and only reports what changed |
| **Readable by humans** | Heavy commenting — these are teaching artifacts, not obfuscated magic |
| **Fail loud, not silent** | Missing data, failed endpoints, and verification failures stop the run |

## Requirements

- Python 3.12+
- `cryptography` (Prospect Scout only): `pip install cryptography`
- Everything else: standard library

## Run

```bash
# Prospect Scout — first run establishes the encrypted baseline
python new_business_scout.py --baseline

# Prospect Scout — weekly diff run (schedule via Task Scheduler / cron)
python new_business_scout.py

# Statement tools — point at a folder of exported statement PDFs
python transaction_mileage_analyzer.py
python family_workbook_builder.py
```

## About

Built and maintained by **STELF Consulting** — modernizing small-town enterprises with digital tools, operations technology, and growth strategies.

- 🌐 [stelfsolutions.com](https://stelfsolutions.com)
- 🧑‍💻 [github.com/stelfllc](https://github.com/stelfllc)
- 🔗 [LinkedIn](https://www.linkedin.com/in/norris-smith/)
