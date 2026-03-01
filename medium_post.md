# Building a $0 Priority CRM with Google Antigravity and Gemini: A 6-Level Case Study

*By [USER NAME] & Antigravity (IA)*

In the world of professional services, your inbox is your inventory. But as any consultant knows, a high-volume inbox is a noisy, distracting monster. Over the last few sessions, I’ve used **Google Antigravity** to pair-program a professional-grade "Priority CRM" that doesn't just manage emails—it manages attention.

This is a deep dive into the 6-level journey of building a state-of-the-art tool using Google Apps Script, the Gemini API, and a new way of working: **Agentic Pair Programming.**

---

## The Challenge: IQ vs. Quota
The dream is an inbox that ranks itself. The reality is that AI tokens and API quotas are finite. If you try to point an LLM at every email you receive, you’ll hit the "429 Too Many Requests" wall before you finish coffee.

Our solution? **Structural Intelligence.**

---

## The 6-Level Evolution

### Phase 1: The Filtering Engine (Levels 1–3)
We began where all projects start: at the API level.
- **Level 1 (Raw Pull):** Simple ingestion. We learned that pulling everything is useless.
- **Level 2 & 3 (The Cheap Gates):** We build "Structural Filters." We identified "forgotten" emails—threads where you sent the last message but received no reply, or where you received a message but haven't responded in 14 days. These are the "Cold Leads" of the consulting world.

### Phase 2: The Ranking System (Level 4)
We didn't just filter; we scored. Using structural signals like **Thread Depth** (proving a real conversation exists) and **Reciprocity** (both parties have spoken), we built a mathematical model for priority.

### Phase 3: The Professional Shell (Level 5)
A tool isn't a product if you have to edit code to change your settings. Level 5 introduced the **Config Layer**. By moving thresholds, weights, and skip-lists into a Google Sheet tab, we separated the "HOW" (Code) from the "WHAT" (User Data).

### Phase 4: The Work Pump (Level 6)
The definitive technical breakthrough. To solve the Gmail/Gemini rate limits, we introduced the **Persistent Backlog.**
- **Persistence Solves Quotas:** We don't re-scan the inbox for no reason. We "Pump" 5 top-ranked leads into a backlog daily.
- **AI-Human Loop:** Gemini summarizes the survivors. It extracts the core request, suggests a next action, and highlights "Revenue Flags" (money or deadlines).

---

## Key Technical Takeaways (Trainer Highlight)

For the **Train-The-Trainer** audience, this project demonstrates three core Antigravity strengths:

1.  **Refactoring for Resilience:** When we realized Level 6 needed the same logic as Level 5, Antigravity refactored the "Brain" into a shared `runL5Scan` helper. This centralized logic is the hallmark of production-ready code.
2.  **Architecture over Brute Force:** Instead of asking Gemini "What's important?", we used structural signals to filter 500 emails down to 20, and then asked Gemini "What does this specific person need?". This reduced our API load by 95%.
3.  **Backlog Hygiene:** We implemented a self-cleaning system (90-day archive) and a "Physical Brake" (`-label:Archived`). This shows how agents can help design for **long-term maintainability**, not just one-off features.

---

## The Results
We built a system that:
- Costs **$0** (Free-tier Google Apps Script & Gemini Flash).
- Processes **500+ emails** daily.
- Delivers **5 precise summaries** to a persistent backlog.
- Self-cleans every **90 days.**

## Conclusion: The Agent Advantage
Building this solo would have taken days of debugging API response structures and edge cases. Working with **Antigravity**, the "IQ" of the architecture matched the speed of the code. 

We didn't just build a script; we built a state machine that respects the user's focus and the API's limits.

---
*Ready to build your own? Check the repo for the Level 1-6 source code.*
