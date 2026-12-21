"""Shared eligibility rule for the Projects dashboard report inputs."""
import re

MIN_BATCH_YEAR = 2025
_FULL_YEAR = re.compile(r"(?<!\d)(?:19|20)\d{2}(?!\d)")
_MONTH = (r"jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|"
          r"jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|"
          r"oct(?:ober)?|nov(?:ember)?|dec(?:ember)?")
_SHORT_YEAR = re.compile(
    rf"(?<![a-z])(?:{_MONTH})[\s.'’/_–—-]+(?:[ab][\s.'’/_–—-]+)?(\d{{2}})(?!\d)",
    re.IGNORECASE,
)


def batch_start_year(batch):
    """Return earliest year stated in a cohort label, or None if unrecognised.

    Short years are accepted only after a month, so module/section numbers do
    not count as years. A Dec 24-Jan 25 cohort starts in 2024, not 2025.
    """
    label = str(batch).strip()
    years = [int(year) for year in _FULL_YEAR.findall(label)]
    years.extend(2000 + int(year) for year in _SHORT_YEAR.findall(label))
    return min(years) if years else None


def filter_eligible_batches(df):
    """Keep only explicitly identified 2025+ batches, before any aggregation.

    Do not infer eligibility from submission, evaluation or project-release
    dates. Preserve the original data columns and values.
    """
    if "Batch" not in df.columns:
        raise KeyError("Expected the Batch column for the 2025+ cohort restriction")
    years = df["Batch"].map(batch_start_year)
    mask = years.notna() & years.ge(MIN_BATCH_YEAR)
    print(f"Batch scope (>= {MIN_BATCH_YEAR}): kept {int(mask.sum()):,}/{len(df):,}; "
          f"excluded {int((years.notna() & ~mask).sum()):,} pre-2025 and "
          f"{int(years.isna().sum()):,} unknown-year rows")
    return df.loc[mask].copy()
