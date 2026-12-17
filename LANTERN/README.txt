LANTERN Australia wetlands D4 accounting exclusion

INSTALL
1. Keep gas_totals.py from the previously supplied HWP CO2 fix.
2. Replace pool_totals.py and pool_drivers.py in the LANTERN project.
3. Add accounting_exclusions.py beside main.py.
4. Put lulucf_accounting_exclusions.csv beside the pool configuration
   workbook actually selected by the model (normally lulucf_pool_config.xlsx).
5. Run the model normally. No edit to the source Data view workbook is needed.

The CSV is a separate explicit accounting mapping. The code reads it relative
to the selected pool workbook, including when --pool-config is used.
Without this CSV, existing accounting behaviour remains in effect.
Keep the D4 row included in the workbook; its CSV exclusion overrides its
additive role and is recorded in the effective output mapping. The CSV is
restricted to the reviewed AUS/Wetlands_CO2/D4 case.

BEHAVIOUR
D4 remains in LULUCF_Pool_Components with blank amount/uncertainty values,
the original historical notation, and the status Excluded from additive total.
It is not represented as a zero physical emission or as a forecast.
LULUCF_Pool_Mapping records Accounting_Exclusion and Exclusion_Reason.
Series_Status marks the source Accounting_exclusion.
No D4 emission-factor series is fitted or listed in LULUCF_Activity_Factors.
Other required components remain required; missing values are not filled.

Before calculation or driver preparation, the code checks every available
historical year before the country's projection start:
- D4 must still contain the reviewed IE,NA,NO combination.
- The three included wetlands stock-change components, with explicit unit
  conversion, must reproduce the configured reported wetlands CO2 reference.
Missing, ambiguous, changed or non-reconciling data stops the run with an
explanation. Post-cutoff observations are not used for these checks.
Future totals continue the same explicit accounting exclusion.

VALIDATION
Seven regression tests using the provided mapping/source files and a simulated
forecast runner. Tests cover historical reconciliation and preserved notation;
exclusion from driver generation and direct fitting; forecast sums/bounds;
changed source notation and reference discrepancy rejection; driver-run status;
and unchanged policy without the exclusion CSV.
All 35 historical wetlands totals (1990-2024) reconcile.
Combined with the HWP fix, all 35 historical Australian national GHG totals
reconcile to Table10s1 within configured tolerance. Maximum absolute national
difference: 1.46e-11 MtCO2e.
No fresh Chronos inference or full multi-scenario Excel export was run.
Other countries' missing mappings and independent quantile-crossing issues
are not changed by this patch.
