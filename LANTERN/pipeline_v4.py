"""Adapter for detailed V4 GHGI series; V4 forecasting is Chronos2-only.

Keep this small interface separate from Extended so future detailed-inventory
parsing and modelling changes can be introduced without changing the controller.
Source settings come from the V4 row of the Datasets configuration sheet."""
from model_core import load_source, run_adapter
from sector_routing import selections

def load(config):
    """Load the configured V4 workbook and return normalized source rows/years."""
    return load_source(config,'V4')

def run(raw,years,countries,runner):
    """Forecast only country settings assigned to V4 using the shared runner.

    run_adapter applies country sector/year/eligibility settings. V4 always requests
    Chronos2; Extended statistical switches do not affect this adapter."""
    return run_adapter(raw,years,selections(countries,'V4'),runner)
