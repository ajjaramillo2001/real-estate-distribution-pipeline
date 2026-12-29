"""Read and update the annual distribution rate inside a Cash Distribution formula.

Real formula styles found across all 21 entities (Dec 28, 2026 audit):
    =+A29*0.06/12*3     (rate / 12 months * 3 months)
    =+A31*0.11/4        (rate / 4 quarters)
    =+A31*0.24*1/4      (rate * 1/4)
    =0.24*A34/4         (rate written first)
Anything else (like a fixed pool, =135000*C31) is NOT recognized on purpose,
so the caller fails loud instead of guessing.
"""

# ---------- Imports ----------
import re

# ---------- Constants ----------
# Every formula style we've seen; the rate is always capture group 1
RATE_PATTERNS = [
    # Rate after the Original Investment cell: =+A29*0.06/12*3, =+A31*0.11/4, =+A31*0.24*1/4
    re.compile(r"^=\+?A\d+\*(\d*\.?\d+)(/12\*3|/4|\*1/4)$"),
    # Rate written first: =0.24*A34/4
    re.compile(r"^=(\d*\.?\d+)\*A\d+/4$"),
]


# ---------- Functions ----------
# Tries each known pattern and returns the first match (or None if no pattern fits)
def find_rate(formula: str) -> re.Match | None:
    # Try the patterns one at a time, in order
    for pattern in RATE_PATTERNS:
        # Remove stray spaces, then check this pattern against the whole formula
        match = pattern.match(formula.strip())
        # The first pattern that fits wins
        if match:
            return match
    # No pattern fit, so this is a formula style we don't recognize
    return None


# Pulls the annual rate out of a formula, e.g. "=+A29*0.12/12*3" -> 0.12
def parse_rate(formula: str) -> float | None:
    match = find_rate(formula)
    # Unknown style: hand back None so the caller can stop and flag it
    if match is None:
        return None
    # group(1) is the rate text, like "0.12"; float() turns it into a number
    return float(match.group(1))


# Swaps in a new rate but keeps the entity's formula style, e.g. 0.12 -> 0.125
def replace_rate(formula: str, new_rate: float) -> str:
    formula = formula.strip()
    match = find_rate(formula)
    # A writing script must never guess, so stop loudly on an unknown style
    if match is None:
        raise ValueError(f"Unrecognized rate formula: {formula!r}")
    # span(1) gives the start and end positions of the rate text inside the formula
    start, end = match.span(1)
    # Round away floating-point noise (0.12 + 0.005 = 0.12500000000000001), then drop trailing zeros
    new_text = f"{round(new_rate, 6):g}"
    # Rebuild: everything before the rate + new rate + everything after it
    return formula[:start] + new_text + formula[end:]


# ---------- Self-check (runs only when you run this file directly) ----------
if __name__ == "__main__":
    # Every real style should parse to the right rate
    assert parse_rate("=+A29*0.06/12*3") == 0.06
    assert parse_rate("=+A31*0.11/4") == 0.11
    assert parse_rate("=+A31*0.24*1/4") == 0.24
    assert parse_rate("=0.24*A34/4") == 0.24
    assert parse_rate("=+A31*0.105/12*3") == 0.105
    # The fixed-pool style must NOT be mistaken for a rate
    assert parse_rate("=135000*C31") is None
    # Replacing keeps each style intact
    assert replace_rate("=+A29*0.12/12*3", 0.12 + 0.005) == "=+A29*0.125/12*3"
    assert replace_rate("=0.24*A34/4", 0.245) == "=0.245*A34/4"
    assert replace_rate("=+A31*0.24*1/4", 0.245) == "=+A31*0.245*1/4"
    print("All rate checks passed.")