"""Shared logic for finding key cells on an investor account statement tab.

Statement tabs don't all use the same rows: some entities have extra or missing
blank rows. Instead of hardcoding addresses like A31, we find two label anchors
(CASH and SUMMARY) in column A and read every cell a fixed distance from them.
"""

# ---------- Constants ----------
# Labels in column A that mark the top and bottom blocks of every statement tab
CASH_LABEL = "CASH"
SUMMARY_LABEL = "SUMMARY"

# Where those labels sit on the original layout (used to report how far a tab shifted)
EXPECTED_CASH_ROW = 26
EXPECTED_SUMMARY_ROW = 35

# How many rows below each anchor the key cells sit (these never change)
DATA_ROW_FROM_CASH = 5        # Original Investment, Cash Distribution, To-Date
START_ROW_FROM_SUMMARY = 3    # start date
RANGE_ROW_FROM_SUMMARY = 4    # year range
AVG_ROW_FROM_SUMMARY = 6      # remaining at risk, avg annual %


# ---------- Functions ----------
# Searches column A of one worksheet for a label (like "CASH") and returns its row number
def find_anchor(ws, label: str, max_row: int = 80) -> int | None:
    # Grab cells A1 through A80 in ONE trip to Excel
    column_a = ws.Range(f"A1:A{max_row}").Value2

    # Walk the cells; enumerate counts the rows for us, starting at 1
    for row_number, cell in enumerate(column_a, start=1):
        # Each cell comes back wrapped in a 1-item tuple like ("CASH",), so unwrap it
        value = cell[0]

        # Skip blank cells
        if value is None:
            continue

        # Exact, case-insensitive match after trimming spaces
        if str(value).strip().upper() == label.upper():
            return row_number

    # Label never found
    return None


# Finds both anchors on a tab and returns every key row number, or None if an anchor is missing
def locate_rows(ws) -> dict | None:
    # Find where this tab's CASH and SUMMARY labels actually are
    cash_row = find_anchor(ws, CASH_LABEL)
    summary_row = find_anchor(ws, SUMMARY_LABEL)

    # Fail loud: if either anchor is missing, return None so the caller flags the tab
    if cash_row is None or summary_row is None:
        return None

    # Every key row is a fixed distance from its anchor
    return {
        "cash_row": cash_row,
        "summary_row": summary_row,
        "top_offset": cash_row - EXPECTED_CASH_ROW,
        "bottom_offset": summary_row - EXPECTED_SUMMARY_ROW,
        "data_row": cash_row + DATA_ROW_FROM_CASH,
        "start_row": summary_row + START_ROW_FROM_SUMMARY,
        "range_row": summary_row + RANGE_ROW_FROM_SUMMARY,
        "avg_row": summary_row + AVG_ROW_FROM_SUMMARY,
    }