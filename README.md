# How to Prioritise Your Inbox
## A Developer's Learning Path to Building a Revenue-First Email CRM

**Stack:** Google Apps Script · Gmail API · Gemini API · Google Sheets
**Audience:** Consultants, freelancers, and professionals drowning in email who know a little code
**Tone:** Honest — we show the dead ends, not just the solution

---

## The Story in One Paragraph

Every consultant I know has the same problem: somewhere in their inbox is an email from three weeks ago that could become their next project. They didn't ignore it on purpose — they just missed it. Keywords didn't catch it. Filters didn't flag it. The AI assistant suggested the same five threads it suggested yesterday. This tutorial is about building something better: a system that finds the *forgotten* email, not just the loudest one.

---

## The Learning Path

Each module is a self-contained step. The code is progressive — each level adds one concept.

> [!IMPORTANT]
> To use the dynamic configuration, you must integrate the `templates/Config_tab_template.csv` file as a sheet named **"Config"** in your Google Spreadsheet.

- **Module 1 — Hello Gmail:** Connecting Apps Script to Gmail. Understanding threads vs messages.
- **Module 2 — The Pre-Filter:** Two cheap, reliable gates (Labels & Senders).
- **Module 3 — Mapping Forgotten Emails:** Dual Search (Inbox + Sent) logic.
- **Module 4 — Scoring Without Keywords:** Building a priority score from structural signals.
- **Module 5 — The Config Layer:** Making it adjustable via Google Sheets.
- **Module 6 — The AI Layer:** Using Gemini for summarization (not classification).
- **Module 7 — The Living CRM:** Blacklisting and the daily workflow.

---

## Repository Structure

```
gmail-priority-crm/
│
├── README.md                          ← You are here
├── LICENSE
│
├── levels/
│   ├── level1_raw_pull.js             ← Module 1
│   ├── level2_label_filter.js         ← Module 2
│   ├── level3_dual_search.js          ← Module 3
│   ├── level4_structural_scorer.js    ← Module 4
│   ├── level5_dynamic_config.js       ← Module 5
│   ├── level6_gemini_summary.js       ← Module 6
│   └── level7_full_crm.js             ← Complete system
│
├── templates/
│   ├── Config_tab_template.csv        ← Paste into Google Sheets
│   ├── Blacklist_tab_template.csv
│   └── Current_ActionItems.md        ← Daily doc template
│
└── docs/
    ├── architecture.md                ← The three forgotten states diagram
    └── scoring_model.md               ← Scoring weights explained
```

---

## What We Learned Building This

- **Keyword filtering is too coarse.** "Meeting" catches calendar invites too often.
- **AI as first-pass classifier is a black box.** You lose trust when you don't know why something was hidden.
- **The magic is in the structure.** Thread depth and "who spoke last" are the highest quality signals for professional leads.
