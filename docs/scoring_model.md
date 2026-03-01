# Scoring Model: Structural Signals

The system assigns points based on the *shape* of the conversation, not what's being said. This makes it industry-agnostic.

| Signal | Points | Rationale |
|---|---|---|
| **Age** (Days since last external message) | +1 per week (max 4) | Older = more "forgotten". We cap this at 4 to prevent 3-year-old threads from dominating. |
| **Thread Depth** (Total messages >= 3) | +2 | A real conversation happened here, not just a cold email or a notification. |
| **Reciprocity** (You replied at least once) | +2 | You've already decided this person was worth your time in the past. |
| **Directness** (Single recipient in "To" field) | +1 | Personal emails are higher value than group broadcasts. |
| **Platform Noise** (LinkedIn, Substack, etc.) | -3 | These are notifications disguised as emails. |

## Thresholds (Defined in Config)
- **Forgotten Threshold:** 14 days. Anything newer is assumed to be "in progress".
- **Min Score:** 3. This filters out the "one-off" emails that don't meet enough of the criteria above.
