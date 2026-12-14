# Troubleshooting & Lessons Learned

Field notes from building, testing, and debugging these flows against real manufacturing trackers in Power Automate.

| Symptom | Root Cause | Fix Applied |
| :--- | :--- | :--- |
| **`Equipment .No` or `Model.No` renders blank in email** | Column headers contained non-obvious punctuation/spaces (`Equipment .No` has a space before `.`, `Model.No` has no space). | Match header keys character-for-character inside `item()?['Equipment .No']` and `item()?['Model.No']` in both the `Select` key and expression. |
| **Filter array throws argument error** | Single `and(c1, c2, c3)` call passed 3 arguments, or stray `@` prefix broke advanced mode parser. | Nest 2-argument `and()` calls: `and(and(c1, c2), c3)`, and keep expressions clean inside advanced mode. |
| **Flow crashes with `int()` conversion error** | Multi-section Excel tables had blank divider rows with empty date cells. | Guard date conversion with `not(empty(item()?['Calibration Due']))` inside the inner `and()` before calling `int()`. |
| **Dates appear as 5-digit numbers (`46182`) or fail parsing** | Excel Online returns serial day offsets (`1899-12-30` epoch) for unformatted/numeric date cells and ISO strings (`...T...`) for formatted ones. | Branch dynamically via `if(contains(string(val), 'T'), val, addDays('1899-12-30', int(string(val))))`. |
| **Recipient receives 5 separate emails instead of 1** | Looping directly over filtered rows triggers `Send an email (V2)` once per row. | Extract emails with `Select`, deduplicate with `union(arr, arr)`, loop over unique addresses, and re-filter inside the loop. |
| **Empty digest email sent when nothing is due** | `Apply to each` or downstream steps executed on empty array `[]`. | Short-circuit with `Condition`: `empty(body('Filter_array')) == true` -> `Terminate (Succeeded)`. |
| **HTML table loses styling in Outlook Desktop** | Some desktop Outlook versions strip or partially ignore `<style>` blocks inside HTML bodies. | Keep clean table markup (`Create HTML table -> Automatic`) and test rendered previews across Outlook Web and Outlook Desktop. |
| **Action reference returns `ActionNotFound`** | Renaming a step changes its internal identifier (spaces become underscores, e.g., `Filter array 1` -> `Filter_array_1`). | Either keep default names consistently or rename actions first before writing downstream `body('...')` expressions. |

## Verification Checklist Before Enabling a Flow

1. Run **Test -> Manually** in Power Automate and inspect **Flow run history** step by step.
2. Confirm a row with an empty email column is skipped without failing.
3. Confirm a row with a past date (overdue) and a row within `+30` days both appear in the same recipient's table.
4. Confirm multiple rows assigned to the same email collapse into **one** consolidated email.
5. Confirm a zero-match dataset terminates cleanly in the `Yes` branch with status `Succeeded`.
