# Power Automate Expressions Reference

This guide documents the production **Workflow Definition Language (WDL)** expressions used across the workflows and explains the underlying Power Automate constraints they solve.

> **Important:** In the Power Automate designer, paste expressions into the **Expression** tab (never as raw text inside Dynamic Content). When copying expressions into **Filter array -> Edit in advanced mode**, omit any redundant leading `@` if the designer already wraps the block, or keep exact WDL syntax as shown below.

---

## 1. IST Date Anchoring (`varTodayIST` & `varThreshold`)

Excel tables are evaluated relative to **India Standard Time (`UTC+05:30`)**, ensuring morning alerts match the local calendar day even when the cloud runner executes at `00:30 UTC`.

**Today's date in IST (`varTodayIST`):**
```text
convertTimeZone(utcNow(), 'UTC', 'India Standard Time', 'yyyy-MM-dd')
```

**30-day lookahead boundary (`varThreshold`):**
```text
convertTimeZone(addDays(utcNow(), 30), 'UTC', 'India Standard Time', 'yyyy-MM-dd')
```

Storing both values as `yyyy-MM-dd` ISO strings allows direct lexicographical comparison via `lessOrEquals(...)` and `less(...)`.

---

## 2. Dual-Format Excel Date Normalization

Depending on cell formatting and how rows are edited, the `Excel Online (Business)` connector returns dates in two completely different representations:
- **ISO-8601 strings**, e.g. `2026-06-20T00:00:00Z`
- **Excel serial integers** (days elapsed since `1899-12-30`), e.g. `46182`

Checking `contains(string(...), 'T')` handles both formats in a single expression without throwing `formatDateTime` errors:

```text
formatDateTime(
  if(
    contains(string(item()?['NEXT REVIEW DATE']), 'T'),
    item()?['NEXT REVIEW DATE'],
    addDays('1899-12-30', int(string(item()?['NEXT REVIEW DATE'])))
  ),
  'yyyy-MM-dd'
)
```

For human-readable email table cells, swap the output format token to `'dd-MMM-yyyy'` (QSP / SDC) or `'dd-MMM-yy'` (Calibration).

---

## 3. Nested Two-Argument `and()` Filtering with Null Safety

When an Excel table contains blank separator rows (for example between two equipment sections), calling `int()` on an empty date cell crashes the entire flow. In addition, Power Automate's `and()` function expects two arguments in several designer contexts, so three conditions must be nested:

```text
and(
  and(
    not(empty(item()?['Alert'])),
    not(empty(item()?['Calibration Due']))
  ),
  lessOrEquals(
    formatDateTime(
      if(
        contains(string(item()?['Calibration Due']), 'T'),
        item()?['Calibration Due'],
        addDays('1899-12-30', int(string(item()?['Calibration Due'])))
      ),
      'yyyy-MM-dd'
    ),
    variables('varThreshold')
  )
)
```

Why the nested `and()` matters:
1. Inner `and(...)` verifies both the recipient email (`Alert`) and date (`Calibration Due`) are non-empty before date arithmetic runs.
2. Outer `and(...)` evaluates the normalized `<= varThreshold` check safely on valid rows only.

---

## 4. Exact Property Accessors for Special Column Headers

Excel Online returns JSON keys matching the exact column header string, including whitespace and punctuation. Dropping a single space produces blank columns in the final email:

| Sheet Header | Required Expression | Common Pitfall |
| :--- | :--- | :--- |
| `Equipment .No` | `item()?['Equipment .No']` | Missing the space before the dot (`Equipment.No`) yields `null` |
| `Model.No` | `item()?['Model.No']` | Omitting the dot (`Model No`) yields `null` |
| `NEXT REVIEW DATE` | `item()?['NEXT REVIEW DATE']` | Case-sensitive match required inside `item()?['...']` |
| `Email Alert` | `item()?['Email Alert']` | Trailing spaces in Excel headers silently break lookup |

---

## 5. Empty Array Short-Circuit Check

Used in the **Condition** action immediately following the primary `Filter array` step:

- **Left expression:** `empty(body('Filter_Matching_Docs'))`
- **Operator:** `is equal to`
- **Right value (literal):** `true`

If `true`, the **Yes** branch executes `Terminate` with status `Succeeded`. All recipient grouping and Outlook actions live inside the **No** branch.

---

## 6. Recipient Deduplication via Self-Union

Power Automate has no built-in `distinct()` function for string arrays. Passing the flat `Select` array into `union()` twice performs fast, deterministic deduplication:

1. **Select (`Get_Email_List`)** — Switch Map to Key/Value mode, leave Key blank, set Value to:
   ```text
   item()?['Email Alert']
   ```
2. **Compose (`Unique_Emails`)** — Set Inputs expression to:
   ```text
   union(body('Get_Email_List'), body('Get_Email_List'))
   ```

---

## 7. Per-Recipient Row Filtering & Email Binding

Inside `Apply to each` (iterating over `outputs('Unique_Emails')`):

- **Filter rows for current recipient (Basic mode recommended):**
  - Left field: `item()?['Alert']`
  - Operator: `is equal to`
  - Right field: `items('Apply_to_each')` *(or `items('Loop_Per_Email')` matching the loop's action name)*
- **Action name reference rule:** Power Automate replaces spaces with underscores in action references. For example, an action named `Filter array 1` must be referenced as `body('Filter_array_1')`, and `Select 1` as `body('Select_1')`.
- **Outlook `To` field:** `items('Loop_Per_Email')`
- **Outlook HTML table token:** Insert `body('Build_Email_Table')` via the **Dynamic content** tab inside Code View (`</>`).
