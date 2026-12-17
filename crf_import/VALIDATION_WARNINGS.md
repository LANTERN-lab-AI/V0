# Required-input warning validation

The full regression suite passed with 37 tests: the 29 earlier extraction/year
checks plus eight focused warning checks. Tests used the supplied seven 2026
Canada/Australia sources and the two earlier Canadian 2025 originals.

The new checks cover readable country/input/year messages, missing annual files,
missing catalog selectors, unit failures, blank cells, uncached formulas,
reported NE, permitted/disallowed NO, numeric zero, country/Enabled filtering,
duplicate requirement suppression, and saved warning details in summary.json.

For both supplied 2026 sample imports, the console and JSON warning list include
forest land area for 2021 with reason "annual workbook missing". The examples
have 221 missing required input/year values for Canada and 224 for Australia,
mostly because only four and three detailed annual workbooks were supplied.
Canada's remaining warnings identify non-numeric reported information for
other-land area. These warnings do not imply that the available Table10s1
summary history is missing.

Scope-preservation checks compared both new sample outputs with the preceding
release: the complete Data sheet XML, extraction audit CSV bytes, and
uncompressed raw-cell archive contents are identical. The existing JSON summary
has added checklist/warning metadata. No model calculation or source value was
changed, and no forecasts were run. Python compilation and CLI help passed.

The supplied projection_requirements.csv contains a starting checklist of eight
inputs. It must be maintained to reflect any additional country-specific
projection dependencies. This validation does not establish that eight inputs
are sufficient for every future model configuration.

See tests_warnings.log for the full test run and README.md for configuration.
