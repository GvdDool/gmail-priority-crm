# Architecture: The Three Forgotten States

This CRM is built around the insight that most lost opportunities fall into three structural patterns.

## 1. Missed Reply (The "Ball in Your Court" State)
**Pattern:** They wrote (the last message is from an external sender), but you never replied.
**Where it lives:** Your Inbox.
**Weight:** Priority 1.
**Detection:** `in:inbox -in:sent` + `thread.getMessages().pop().getFrom() != myEmail`.

## 2. Dead End (The "They Overlooked You" State)
**Pattern:** You wrote (the last message is from you), but they never replied.
**Where it lives:** Your Sent folder.
**Weight:** Priority 2.
**Detection:** `in:sent` + `thread.getMessages().pop().getFrom() == myEmail`.

## 3. Dropped Thread (The "Cold Case" State)
**Pattern:** A multi-exchange conversation happened (thread depth >= 3), then total silence from either side for 14+ days.
**Where it lives:** Archives or Sent.
**Weight:** Priority 3 (Re-engagement opportunity).
**Detection:** `thread.getMessageCount() >= 3` + `older_than:14d`.

---

## Data Flow Diagram (Mermaid)

```mermaid
graph TD
    A[Gmail Search] --> B{Pre-Filters}
    B -->|System Labels| C[Discard]
    B -->|Human Label| D[Keep/Vouch]
    D --> E{Structural Scoring}
    E -->|Age| F[Points +]
    E -->|Depth| G[Points +]
    E -->|Recipient Count| H[Points +]
    E -->|Platform Domain| I[Points -]
    F & G & H & I --> J[Rank Top 5]
    J --> K[Gemini Summarization]
    K --> L[Google Sheet Daily Report]
---

## Security Note (Personal & Educational Use)

> [!TIP]
> **A Note on API Keys:** For this educational project/personal use, we store the Gemini API Key in a spreadsheet cell for simplicity. However, for a production-grade or shared tool, you should use **`PropertiesService`** in Apps Script. This stores secrets in the script's internal environment variables, keeping them invisible to spreadsheet viewers.

<!-- 
Educational Reference: 
To implement PropertiesService, use PropertiesService.getScriptProperties().setProperty('KEY', 'VALUE') 
and retrieve it with .getProperty('KEY').
-->
