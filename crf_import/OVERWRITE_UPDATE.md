# Automatic overwrite

Normal PyCharm, CLI and run() calls now replace the previous generated workbook,
extraction audit, raw-cell archive and JSON summary without --overwrite.
OVERWRITE_OUTPUT=True near the top of prepare_crf.py controls the default.
Original source files and mapping/configuration inputs are never overwritten.
The existing input-folder/output-path guards remain in place.

From this update, replace prepare_crf.py in your existing standalone importer
folder, retaining your country/path settings as appropriate. No changes to
projection code or input workbooks are required.

Seventeen focused importer/year/CLI tests passed. These include two consecutive
CLI runs without an overwrite flag, replacing all four stale generated outputs,
checking source bytes remain unchanged, and opting out with --no-overwrite.
Accounting/source-data tests from the preceding release remain documented in
VALIDATION_RECONCILIATION.md; they were not unnecessarily rerun for this default
change. The existing staging/publish behavior is unchanged.
