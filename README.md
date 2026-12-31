# Construction Procurement Skill

A Claude skill for construction procurement engineers in the UAE. It compares supplier quotations, tracks packages and RFQs, prepares follow-ups and reports, and reviews LOAs and contracts. It talks in Arabic and writes business documents in English.

## Install

1. Download `construction-procurement.skill`.
2. In Claude, open the page where you manage skills and upload the file.
3. Start a chat, upload your BOQ and quotations, and type `COMPARISON: [package]`.

Other commands include `DAILY BRIEF`, `PACKAGE START`, `FOLLOW-UP`, `CONTRACT CHECK` and `UPDATE TRACKER`. The full list is in `construction-procurement/SKILL.md`.

## Contents

| Path | What it is |
|---|---|
| `construction-procurement.skill` | The packaged skill, ready to install |
| `construction-procurement/SKILL.md` | Main instructions |
| `construction-procurement/references/` | Guides for each type of task |
| `construction-procurement/scripts/` | Excel tracker and quotation comparison (Python, `openpyxl`) |
| `construction-procurement/assets/` | Sample comparison data, invented |

## Status

Tested on sample data only, not yet on real quotations. A person must review every result before it is used for a decision.

This repository is public. Do not add company names, project names, real quotations, prices or contracts. Keep those in your own files and upload them only in your chat.
