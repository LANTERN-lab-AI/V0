"""Console diagnostics for explicitly configured projection input requirements.

The CSV is a user-editable checklist, separate from projection execution. It
must be kept aligned with the country's actual pool/activity/gas mappings.
Diagnostics do not substitute values or change the prepared Data sheet.
"""
import csv
import logging
import math
import re
from collections import defaultdict
from pathlib import Path

LOG=logging.getLogger('crf.required_inputs')
FIELDS=('Sector','Table','Input_row','Input_column','Unit')
REASONS={
    'Missing_annual_workbook':'annual workbook missing',
    'Missing_sheet':'source table missing',
    'Missing_row_label':'source row not found',
    'Missing_column_label_or_year':'source column not found',
    'Missing_summary_year':'year not found in the summary table',
    'Blank_source_cell':'source cell is blank',
    'Reported_missing_marker':'source reports a dash/ellipsis rather than a number',
    'Ambiguous_HWP_reporting_blocks':'more than one populated HWP reporting block',
    'Formula_without_cached_value':'formula has no saved result',
    'Ambiguous_row_label':'more than one matching source row',
    'Ambiguous_column_label_or_year':'more than one matching source column',
    'Unit_not_confirmed':'source unit could not be confirmed',
    'Selector_not_in_earlier_layout':'selector absent from the earlier source layout',
    'Incomplete_HWP_sum':'one or more HWP contributions are unavailable',
    'Incomplete_explicit_sum':'one or more mapped contributions are unavailable',
    'Unrecognised_text_or_error':'unrecognised text or Excel error in the source cell',
    'Non_finite':'source number is not finite',
    'Invalid_boolean':'source cell contains a Boolean rather than a number'}


def flag(value,default=False):
    text=str(value or '').strip().lower()
    if not text:return default
    if text in {'true','yes','1'}:return True
    if text in {'false','no','0'}:return False
    raise ValueError(f'Invalid requirement switch {value!r}; use True or False.')


def read_requirements(path,country):
    """Select enabled requirements for this country; '*' applies to all countries."""
    path=Path(path)
    with path.open(encoding='utf-8-sig',newline='') as f:
        reader=csv.DictReader(f)
        if not {'Name',*FIELDS}<=set(reader.fieldnames or []):
            raise ValueError('Projection requirements need Name, Sector, Table, Input_row, Input_column and Unit columns.')
        result=[]
        for row in reader:
            if not any(str(v or '').strip() for v in row.values()):continue
            if not flag(row.get('Enabled'),True):continue
            countries={v.strip().upper() for v in str(row.get('ISO3') or '*').split(';')}
            if '*' not in countries and country.upper() not in countries:continue
            item={k:str(row.get(k) or '').strip() for k in ['Name',*FIELDS]}
            if not all(item[k] for k in ['Name','Sector','Table','Input_row']):
                raise ValueError('An enabled projection requirement has an empty name/sector/table/row.')
            item['Allow_NO']=flag(row.get('Allow_NO'))
            result.append(item)
    return result


def missing_required_inputs(country,requirements,catalog,years,values,audit,norm,emit=True):
    """Return one diagnostic per missing country/input/year; optionally log it."""
    selectors=defaultdict(list)
    for i,row in enumerate(catalog):
        selectors[tuple(norm(row.get(k if k!='Unit' else 'Unit ')) for k in FIELDS)].append(i)
    # The importer's existing audit contract: country/file/year/table/row/column/
    # unit/sheet/cell/status/value. No dependency on a projection module.
    statuses={(norm(r[3]),norm(r[4]),norm(r[5]),norm(r[6]),int(r[2])):r[9] for r in audit}
    issues=[];emitted=set()
    for requirement in requirements:
        key=tuple(norm(requirement[k]) for k in FIELDS);matches=selectors.get(key,[])
        for year in sorted(years):
            value=values.get((matches[0],year)) if len(matches)==1 else None
            if isinstance(value,(int,float)) and not isinstance(value,bool) and math.isfinite(value):continue
            if requirement['Allow_NO'] and isinstance(value,str) and set(re.split(r'[,;\s]+',value.strip().upper()))=={'NO'}:continue
            if not matches:reason='required selector is not in the extraction catalog';status='Required_selector_missing'
            elif len(matches)>1:reason='more than one matching catalog selector';status='Required_selector_ambiguous'
            elif value is not None:
                reason=f'source reports {value!r}, not a usable number';status='Reported_non_numeric_value'
            else:
                status=str(statuses.get((*key[1:],year),'Missing_value'))
                reason=REASONS.get(status.split(';',1)[0],status.replace('_',' ').lower())
            identifier=(key,year)
            if identifier in emitted:continue
            emitted.add(identifier)
            item=dict(ISO3=country,Input_Name=requirement['Name'],Year=int(year),
                      Reason=reason,Status=status,**{k:requirement[k] for k in FIELDS})
            issues.append(item)
            if emit:
                LOG.warning('%s: cannot find usable %s for year %s (%s).',country,requirement['Name'],year,reason)
    if emit and issues:
        LOG.warning('%s: %s required projection input/year values are unavailable; review the extraction audit and projection_requirements.csv.',country,len(issues))
    return issues
