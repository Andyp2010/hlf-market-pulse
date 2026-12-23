"""C33 counts loan purposes. A single commitment may have multiple purposes.

RBNZ, C33, Series description, Total borrowers:
https://www.rbnz.govt.nz/statistics/series/lending-and-monetary/new-residential-mortgage-lending-by-purpose
"""


def check_residuals(purpose, reviewed):
    # Residuals are the published total minus the sum of the four purposes.
    # Keep existing exceptions exact. For later observations, bound overlap by
    # the largest reviewed excess (19), without changing the NZDm tolerance.
    cutoff = max(reviewed)
    largest_excess = max(-count for _, count in reviewed.values())
    for month, row in purpose.items():
        amount = row["value_m_residual"]
        count = row["count_residual"]
        if [amount, count] == reviewed.get(month):
            continue
        overlap = month > cutoff and 0 < -count <= largest_excess
        if abs(amount) > 2 or (count != 0 and not overlap):
            raise ValueError(
                f"Review changed C33 differences for {month} "
                f"(total minus purposes: NZD {amount}m, count {count})"
            )


def install(lib):
    """Replace just the residual check in the temporary copy of the engine."""
    path = lib / "market46.py"
    source = path.read_text(encoding="utf-8")
    old = '''    for date, v in parts["purpose"].items():
        amount, count = v["value_m_residual"], v["count_residual"]
        if (abs(amount) > 2 or count != 0) and [amount, count] != historic.get(date):
            raise ValueError("Review changed C33 differences for " + date)'''
    if source.count(old) != 1:
        raise ValueError("Unexpected C33 validation code in market46.py")
    new = '''    import purpose23
    purpose23.check_residuals(parts["purpose"], historic)'''
    path.write_text(source.replace(old, new), encoding="utf-8")
