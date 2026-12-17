"""Which reported notation keys may count as a zero contribution.

Zero_Policy values used in lulucf_pool_config.xlsx:
    Never            notation keys are always missing values
    Source_NO        only an exact 'NO' (not occurring) cell is zero
    Source_notation  a cell made up only of NO, NA and IE, in any combination
                     (e.g. 'IE,NA,NO'), is zero. Category totals combine
                     sub-rows, so mixed keys are common. NE (not estimated),
                     blanks and text remain missing and block a total.
    Source_notation_NE  as Source_notation, and NE (not estimated) also counts
                     as zero. The country's own reported totals exclude what it
                     did not estimate, so this reproduces them; every use is
                     flagged (LULUCF_Data_Gaps, NE_Components columns).

IE means the amount is included in another reported row, so counting zero here
avoids double counting; it does not drop the emission from the inventory.
"""

ZERO_POLICIES = ('Never', 'Source_NO', 'Source_notation', 'Source_notation_NE')
ZERO_CODES = {'Never': frozenset(), 'Source_NO': frozenset({'NO'}),
              'Source_notation': frozenset({'NO', 'NA', 'IE'}),
              'Source_notation_NE': frozenset({'NO', 'NA', 'IE', 'NE'})}
# Reported reference totals (Table4 / Table10s1) use the broad rule.
REFERENCE_POLICY = 'Source_notation'


def zero_notation(note, policy):
    """True when a reported notation cell counts as zero under `policy`."""
    codes = ZERO_CODES.get(policy)
    if not codes or note is None or isinstance(note, (int, float)):
        return False
    tokens = {t.strip().upper() for t in str(note).split(',')}
    return bool(tokens) and '' not in tokens and tokens <= codes


def has_ne(note):
    """True when a notation cell contains NE (not estimated)."""
    return isinstance(note, str) and 'NE' in {t.strip().upper() for t in note.split(',')}
