"""Adapter for country-sector totals with selectable projection methods.

Load the independent Extended source, not the detailed V4 inventory. The
shared loader retains LULUCF and Agriculture totals and excludes AFOLU totals
to avoid overlap. Country method flags control which trajectories are produced."""
from model_core import load_source, run_adapter
from sector_routing import selections

def load(config):
    """Load the configured Extended workbook and return normalized rows/years."""
    return load_source(config,'Extended')

def run(raw,years,countries,runner):
    """Forecast only country settings assigned to Extended.

    The shared adapter applies the enabled Chronos/statistical flags, country
    start/end years, sector selection and minimum observation count."""
    return run_adapter(raw,years,selections(countries,'Extended'),runner)
