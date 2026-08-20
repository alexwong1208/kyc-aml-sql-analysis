# Excel / Google Sheets — Data Cleaning Reference

Real-world data is rarely clean. This document records a data cleaning workflow applied to a simulated customer dataset containing common quality issues: duplicate records, inconsistent capitalization, inconsistent country naming (abbreviations vs. full names), stray whitespace, missing values, and mixed date formats.

## 1. Identifying Duplicate Records

```
=COUNTIF(A:A, A2) > 1
```
Flags every row whose `customer_id` appears more than once in the column, before deciding how to handle duplicates.

**Resolution:** Data → Data cleanup → Remove duplicates (matched on `customer_id`).

**Caveat:** Removing duplicates this way only compares the column(s) selected — if two duplicate rows differ in formatting (e.g. "Hong Kong" vs "HONG KONG"), the tool still treats them as duplicates based on the ID alone; it does not resolve which version of the other fields is "correct."

## 2. Removing Stray Whitespace

```
=TRIM(B2)
```
Strips leading/trailing spaces and collapses internal double spaces — necessary before any exact-match comparison (e.g. `COUNTIF`, `VLOOKUP`) will work reliably.

## 3. Standardizing Capitalization

```
=TRIM(PROPER(E2))
```
Combines `PROPER()` (capitalizes each word) with `TRIM()` (removes whitespace) in a single formula — converts inputs like `" medium"`, `"HIGH"`, `"low"` into a consistent `"Medium"`, `"High"`, `"Low"`.

## 4. Standardizing Inconsistent Categories (Abbreviations → Full Names)

For values that aren't just a capitalization issue (e.g. "UK", "BVI", "US" instead of full country names), capitalization functions alone aren't enough. Two approaches:

**a) Mapping table + XLOOKUP (scalable — use when there are many variants):**
```
=IFERROR(XLOOKUP(TRIM(PROPER(C2)), country_mapping!A:A, country_mapping!B:B), TRIM(PROPER(C2)))
```
A separate reference sheet lists each non-standard value and its standard equivalent. `XLOOKUP` looks up the cleaned value; `IFERROR` falls back to the cleaned value itself if no mapping is found (i.e. the value was already standard).

**b) SUBSTITUTE (quick fix — use for a small, fixed number of replacements):**
```
=SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(C2, "BVI", "British Virgin Islands"), "UK", "United Kingdom"), "US", "United States")
```
Nested substitutions handle a few known variants directly, without maintaining a separate table.

## 5. Identifying and Flagging Missing Values

```
=COUNTIF(G:G, "") 
```
Counts how many rows have a blank `account_balance`.

```
=IF(ISBLANK(G2), "Missing", G2)
```
Explicitly labels missing values rather than leaving them blank or defaulting to 0 — a blank or a zero can both be misread as "no issue" when the real state is "we don't have this data."

## 6. Identifying Unparseable Date Formats

```
=NOT(ISNUMBER(DATEVALUE(F2)))
```
Flags rows where the spreadsheet cannot interpret the text as a valid date at all.

**Important limitation:** this only catches dates that fail to parse completely. It does not catch dates that parse *successfully but ambiguously* — e.g. `09/12/2022` could mean 9 September or 12 September depending on whether the source system uses DD/MM/YYYY or MM/DD/YYYY. No formula can resolve this kind of ambiguity reliably; it requires confirming the date convention with the data source, or documenting the assumption made in the analysis.

## 7. Validating the Cleaning Worked

Compare a `COUNTIF` on the raw column vs. the cleaned column for the same value (e.g. counting "United Kingdom") — the cleaned column should return a higher, accurate count, since the raw column misses variants like "UK" or "uk".

---

## Key Takeaways

- Whitespace and capitalization issues are usually fixable purely with formulas (`TRIM`, `PROPER`, `UPPER`/`LOWER`).
- Category inconsistencies with abbreviations need either a mapping table or explicit substitution — capitalization functions alone won't catch them.
- Missing values should be explicitly flagged, not silently left blank or zero-filled, to avoid misinterpretation downstream.
- Some data quality issues (particularly ambiguous date formats) cannot be resolved by formula alone and require going back to confirm the source convention — recognizing this limit is itself part of the skill.
