# Succession Agent

A low-cost successor matching and readiness scoring agent for critical roles, built on Google Sheets, Apps Script and the Gemini API free tier.

> **Design rule:** Formulas decide the scores. AI writes the words. Humans decide about people.

Personal project. Synthetic data only. Not legal advice.

## What it does

For each critical role, the agent:

1. Scores every eligible internal employee out of 100.
2. Assigns a readiness band: **Ready Now**, **Ready 1-2 years**, **Ready 3-5 years**, or *Not a current successor*.
3. Lists the top 5 candidates with their skill gaps and data-quality flags.
4. Asks Gemini to write a short rationale and **one development action per gap**.
5. Leaves a decision column for a named human reviewer: **Accept / Adjust / Reject**.

## Scoring (deterministic, no AI)

```
Score = 50·Skills + 20·Experience + 15·Performance + 15·Potential
```

| Rule | Effect |
|---|---|
| Skill match below 0.5 | Not a current successor |
| Must-have skill (weight 3) short by 2+ levels | Readiness capped at 1-2 years |
| Must-have skill short by 3+ levels | Readiness capped at 3-5 years |
| Score ≥ 80 and solid performance in both cycles | Ready Now |
| Score ≥ 65 | Ready 1-2 years |
| Score ≥ 50 with potential ≥ 2 | Ready 3-5 years |

Excluded automatically: the incumbent, anyone who said they are not interested, and anyone already above the role's level.

Flags: stale ratings (over 365 days), stale employee record, unknown aspiration, missing data, incumbent of another critical role, AI notes unavailable.

## Privacy and governance

- Employees are identified by **ID only**. No names, age, gender, race or other protected grounds are stored.
- Gemini receives only IDs, scores, readiness, gaps and flags. It cannot change a score or ranking.
- Every row requires a named human decision before it is used.
- Designed with the Ontario Human Rights Code and Quebec Law 25 (automated decisions) in mind.
- The Gemini free tier may use inputs to improve Google products. **Do not use real employee data on the free tier.**

## Repository contents

| File | What it is |
|---|---|
| `Code.gs` | The Apps Script (paste into Extensions › Apps Script) |
| `succession-beta-synthetic.xlsx` | Ready-to-import synthetic workbook (5 roles, 31 employees) |
| `roles.csv`, `role_skills.csv`, `employees.csv`, `employee_skills.csv` | The same synthetic tabs as CSV |
| `expected_results.csv` | Answer key used to verify the scoring |

## Setup (about 20 minutes)

1. Upload `succession-beta-synthetic.xlsx` to Google Drive and open it with Google Sheets.
2. Add a tab named `Results` if it is missing (headers are in the workbook).
3. Go to **Extensions › Apps Script**, delete the sample code and paste `Code.gs`. Save.
4. Get a free API key at Google AI Studio.
5. In Apps Script, open **Project Settings › Script Properties** and add `GEMINI_API_KEY` with your key. **Never paste the key into the code or the sheet.**
6. Reload the sheet. Use **Succession Agent › Run matching for all roles** and approve the permissions (the script only accesses this one spreadsheet).
7. Compare `Results` with `Expected_Results`.

## Beta results (synthetic data, 5 critical roles)

- 4 of 5 roles have at least one Ready Now successor.
- 1 role (Staff Security Engineer) has none.
- 3 employees appear on more than one slate.
- People leadership is the most common gap (in 10 of 25 slate rows).

## Testing

15 tests, including:

- **Answer key:** 25 of 25 rows matched expected results.
- **Twin test:** a duplicated employee produced identical scores and readiness.
- **AI outage:** with Gemini unavailable, scores and readiness were still written and flagged.
- **Messy data, missing must-have skills, wrong-level candidates:** flagged, capped or filtered as designed.
- **Human review:** 23 Accept, 2 Adjust, 0 Reject.

## Limits

- Ratings are only as good as the inputs. Calibrate performance and potential before use.
- Skill levels are self-reported or manager-assessed in the beta.
- Not a substitute for a talent review conversation.
- Review your own legal obligations before using real data.

## License

MIT. See `LICENSE`.
