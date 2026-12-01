# Tawazon Survey Data Documentation (`survey_responses.csv`)

- **Total Respondents:** 42 participants (`P01` to `P42`)
- **Total Columns:** 19 columns (bilingual comments preserved)

## 1. Variable Dictionary

| Variable | Question (English) | Scale Type | Notes for Analysis |
| :--- | :--- | :--- | :--- |
| `P_ID` | Participant ID (added) | Identifier | Anonymous ID used instead of names |
| `TS` | Timestamp | Date and time | Time the survey was submitted |
| `JOB` | Current employment type | Nominal | Four categories (`Full-time employee`, `Part-time employee`, `Freelancer`, `Shift work`) |
| `HRS` | Average daily working hours | Ordinal | `Less than 4 hours` to `More than 10 hours` |
| `OT` | Average weekly overtime hours | Ordinal | `No overtime` to `More than 10 hours` |
| `TASKS` | Number of concurrent tasks | Ordinal | `1 to 5 tasks` up to `More than 15 tasks` |
| `ABS` | Days absent last month | Ordinal | `Never absent` to `6 days or more` |
| `LATE` | Times late last month | Ordinal | `"Not applicable to my job"` treated as missing / 0 |
| `VAC` | Annual leave days in last 12 months | Ordinal | `"Don't remember"` treated as missing / neutral median |
| `FAT` | Frequency of exhaustion after work | Frequency | `Never` to `Always` |
| `OVL` | Frequency of workload exceeding capacity | Frequency | `Never` to `Always` |
| `STR` | Frequency of work pressure and coping difficulty | Frequency | `Never` to `Always` |
| `ENG` | Frequency of enthusiasm for work | Frequency | `Never` to `Always` (reverse-code when building a burnout index) |
| `BAL` | Frequency of achieving work-life balance | Frequency | `Never` to `Always` (reverse-code when building a burnout index) |
| `SUP` | Frequency of receiving support | Frequency | `Never` to `Always` (reverse-code when building a burnout index) |
| `FAM` | Impact of work pressure on personal and family life | Ordinal | `No impact at all` to `Very high impact` |
| `CHG` | Changes that would improve work experience | Multiple choice | Several answers separated by commas |
| `NOTE` | Additional comments | Free text | Original Arabic kept alongside an English translation column |

## 2. Data Cleaning & Preparation Log

| Action | Column / Area | Details |
| :--- | :--- | :--- |
| **Removed column** | Name (optional) | 21 names removed to protect respondent anonymity. Names were not needed for analysis. |
| **Removed stray characters** | Multiple columns | A leading `"-"` was removed from 14 answers (for example, `"- More than 10 hours"`). |
| **Standardised spacing** | All text | Extra spaces removed from 4 cells in the comments column. |
| **Standardised timestamps** | Timestamp | Converted to a single date and time format. |
| **Missing values** | Additional comments | 30 respondents left this field blank. Cells were kept empty, not filled. |
| **Kept as valid answer** | Annual leave days | `"Don't remember"` kept as answered. Treated as missing in statistical analysis. |
| **Translated** | All categorical answers and headers | Categorical answers and headers translated to English using a fixed mapping. Free-text comments: original Arabic kept in one column, and an English translation placed in the next column for all 12 non-empty comments. |
| **Anonymised IDs** | Participant ID | Added IDs `P01` to `P42` in the order of submission. |
| **Final sample** | All columns | 42 participants. |
