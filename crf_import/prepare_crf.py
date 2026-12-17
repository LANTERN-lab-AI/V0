"""Standalone CRF/CRT inventory import. No forecasting modules are imported.

Edit COUNTRY/INPUT_DIR/START_YEAR/END_YEAR below and run this file in PyCharm, or use --help.
Annual source workbooks are opened once for values and once for formula audits.
Label matches must be unique; unresolved cells remain blank with an audit entry.
"""
from __future__ import annotations
import argparse
import csv
import gzip
import hashlib
import json
import logging
import math
import re
import tempfile
import unicodedata
from collections import Counter, defaultdict
from functools import lru_cache
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from layouts import source_coordinates,set_bounds,unit_norm,header_specs,row_label_variants
from required_inputs import read_requirements,missing_required_inputs
from reconciliation import build as build_reconciliation,append_sheet as append_reconciliation_sheet
import pool_config_builder

ROOT=Path(__file__).resolve().parent
COUNTRY='ZAF'  # Change to RUS, TUR, etc. One country per import.
INPUT_DIR=ROOT/'CRT'/f'{COUNTRY}-CRT-2024'
START_YEAR=1990  # Inclusive first inventory year in the prepared Data sheet.
END_YEAR=2024    # Inclusive last inventory year. Missing years stay blank.
OUTPUT_DIR=ROOT/'prepared'
OVERWRITE_OUTPUT=True  # Replace previous generated outputs when running normally.
CATALOG=ROOT/'crf_catalog.csv'
# The pool/gas mapping LANTERN reads. prepare_crf regenerates this country's rows in it
# (with a timestamped backup in LANTERN/config_backups) before the reconciliation check.
RECONCILIATION_CONFIG=pool_config_builder.POOL_CONFIG
GENERATE_POOL_CONFIG=True  # False: leave the mapping workbook unchanged and only reconcile against it.
REQUIRED_INPUTS=ROOT/'projection_requirements.csv'  # Inputs to check/warn about before forecasting.
# Optional manifest CSV: File,Year. Required if inventory year cannot be identified.
MANIFEST=None
# Optional explicit selectors CSV; see README for the columns and examples.
OVERRIDES=None
HEADERS=['ID','ISO3 code','Sector','Table','Input_row','Input_column','Unit ']
NOTATION={'NO','NE','NA','IE','C'}
ANCHORS={
    'Table4':'GREENHOUSE GAS SOURCE AND SINK CATEGORIES', 'Table4.1':'TO:',
    **{f'Table4.{x}':'Land-use category' for x in 'ABCDEF'},
    **{f'Table4({x})':'Land-use category' for x in ['I','II','III']},
    'Table4.Gs1':'GREENHOUSE GAS SOURCE AND SINK',
    'Table10s1':'GREENHOUSE GAS SOURCE AND SINK CATEGORIES'}


def norm(value):
    """Normalize typography/whitespace; preserve meaningful category parentheses."""
    if value is None:return ''
    text=unicodedata.normalize('NFKC',str(value)).replace('−','-').replace('–','-')
    text=re.sub(r'_x[0-9a-fA-F]{4}_',' ',text)
    text=re.sub(r'\s+',' ',text).strip()
    text=re.sub(r'\s*\(\d+(?:[,.]\s*\d+)*\)','',text).strip()
    text=re.sub(r'\s*([-／/])\s*',r'\1',text)
    return text.casefold().rstrip('.').strip()


def year_number(value):
    try:
        if isinstance(value,bool):return None
        number=float(norm(value))
        return int(number) if number.is_integer() and 1850<=number<=2200 else None
    except (ValueError,TypeError):return None


def read_catalog(path,template_country='AUS'):
    """Read selectors, never historical values, from CSV or a Data view workbook."""
    path=Path(path);out=[];duplicates=0
    if path.suffix.lower()=='.csv':
        with path.open(encoding='utf-8-sig',newline='') as f:
            for r in csv.DictReader(f):out.append({k:(r.get(k) or '').strip() for k in HEADERS[2:]})
        years=[]
    else:
        if path.suffix.lower()!='.xlsx':raise ValueError('Template must be .xlsx or catalog .csv.')
        b=load_workbook(path,read_only=True,data_only=True)
        try:
            s=b['Data'];header=None;years=[]
            for row in s.iter_rows(values_only=True):
                if header is None:
                    if 'Input_row' in row and 'Input_column' in row and 'ISO3 code' in row:
                        header={str(v).strip():i for i,v in enumerate(row) if v is not None}
                        years=[year_number(v) for v in row if year_number(v)]
                    continue
                if row[header['ISO3 code']]!=template_country:continue
                out.append({k:str(row[header[k.strip()]] or '').strip() for k in HEADERS[2:]})
        finally:b.close()
    seen=set();unique=[]
    for r in out:
        if not r['Table'] or not r['Input_row']:continue
        key=tuple(r[k] for k in HEADERS[2:])
        if key in seen:duplicates+=1;continue
        seen.add(key);unique.append(r)
    if not unique:raise ValueError('No catalog rows found; check template country and Data sheet.')
    return unique,sorted(set(years)),duplicates


def annual_year(book,path,explicit=None,submission_year=None):
    """Prefer explicit manifest, then labelled inventory-year metadata, then filename."""
    if explicit is not None:return explicit
    found=set()
    for s in book:
        for row in s.iter_rows(min_row=1,max_row=min(6,s.max_row),max_col=min(40,s.max_column),values_only=True):
            for i,v in enumerate(row):
                label=norm(v)
                match=re.search(r'(?:inventory\s+year|year)\s*[:=]\s*(\d{4})',label)
                if match:found.add(int(match[1]))
                elif label in {'year','inventory year'}:
                    for nxt in row[i+1:]:
                        y=year_number(nxt)
                        if y:found.add(y)
    if len(found)==1:return found.pop()
    if len(found)>1:raise ValueError(f'{path.name}: conflicting inventory-year metadata; use a manifest.')
    top_years=set()
    for sheet in book:
        if sheet.title.startswith('Table'):
            top_years.update(y for rr in sheet.iter_rows(max_row=1,max_col=min(40,sheet.max_column),values_only=True) for v in rr if (y:=year_number(v)))
    if len(top_years)==1:return top_years.pop()
    if len(top_years)>1:raise ValueError(f'{path.name}: conflicting table-header years; use a manifest.')
    structured=re.match(r'^[A-Z]{3}-(?:CRT|CRF)-(\d{4})-V[^-]+-(\d{4})(?:-|$)',path.stem,re.I)
    if structured:return int(structured[2])
    candidates={int(v) for v in re.findall(r'(?<!\d)(?:19|20)\d{2}(?!\d)',path.stem)}
    candidates.discard(submission_year)
    if len(candidates)==1:return candidates.pop()
    raise ValueError(f'{path.name}: inventory year is ambiguous; provide File,Year in manifest.csv. '
                     'Submission year is not the inventory year.')


def source_identity(book,country):
    """Record observed country/submission headers; explicitly permit EUA -> EUU."""
    sheet=book['Table4'] if 'Table4' in book else book.worksheets[0]
    result={}
    for row in sheet.iter_rows(max_row=3,max_col=min(40,sheet.max_column),values_only=True):
        for i,v in enumerate(row):
            if norm(v) in {'country','submission'}:
                candidates=[x for x in row[i+1:] if x is not None and str(x).strip()]
                if candidates:result[norm(v)]=str(candidates[0]).strip()
    if 'country' not in result:
        row=next(sheet.iter_rows(min_row=3,max_row=3,max_col=min(40,sheet.max_column),values_only=True))
        text=[str(v).strip() for v in row if v is not None and str(v).strip()]
        if text:result['country']=text[-1]
    reported=result.get('country','')
    if re.fullmatch('[A-Z]{3}',reported) and reported!=country:
        aliases={'EUA':{'EUU'}}
        if reported not in aliases.get(country,set()):raise ValueError(f'Selected {country} but source header reports {reported}.')
        logging.warning('Selected output code %s; source country header reports %s. Keeping the selected identifier and recording the source header.',country,reported)
    return result


def source_files(directory,manifest=None):
    """An explicit country folder avoids silently selecting another country's files."""
    directory=Path(directory).resolve()
    if not directory.is_dir():raise ValueError(f'Country input folder does not exist: {directory}')
    if manifest:
        files=[]
        with Path(manifest).open(encoding='utf-8-sig',newline='') as f:
            for row in csv.DictReader(f):
                p=(directory/row['File']).resolve();year=year_number(row['Year'])
                if not p.is_relative_to(directory):raise ValueError('Manifest file must be inside the selected country folder.')
                if not year:raise ValueError(f'Invalid manifest inventory year: {row["Year"]}')
                files.append((p,year))
    else:files=[(p,None) for p in sorted(directory.rglob('*.xlsx')) if not p.name.startswith('~$')]
    if not files:raise ValueError(f'No .xlsx workbooks found in {directory}')
    if any(p.suffix.lower()!='.xlsx' or not p.is_file() for p,_ in files):
        raise ValueError('All source files must exist and be .xlsx. Convert legacy .xls files separately.')
    if len({p for p,_ in files})!=len(files):raise ValueError('A source file appears more than once in the manifest.')
    return files


def merged_value(sheet,row,col):
    """Merged headers can be read from their actual top-left source cell."""
    value=sheet.cell(row,col).value
    if value is not None:return value
    for area in sheet.merged_cells.ranges:
        if area.min_row<=row<=area.max_row and area.min_col<=col<=area.max_col:
            return sheet.cell(area.min_row,area.min_col).value
    return None


@lru_cache(maxsize=64)
def specs(sheet,table,data_row=None):
    return header_specs(sheet,table,norm,merged_value,ANCHORS,data_row)


@lru_cache(maxsize=512)
def column_matches(sheet,name,table,data_row=None):
    return sorted(c for c,s in specs(sheet,table,data_row).items() if norm(name) in s['names'])


@lru_cache(maxsize=4096)
def row_matches(sheet,label):
    # B is used by the supplied code; A is supported for workbook exports that
    # start the table one column earlier. Explicit Cell overrides resolve shifts.
    hits=set();labels=row_label_variants(sheet.title,label,norm)
    for row in sheet.iter_rows(max_col=min(2,sheet.max_column)):
        for c in row:
            if norm(c.value) in labels:hits.add(c.row)
    if not hits and norm(label)=='4.h. other':
        for row in sheet.iter_rows(max_col=min(2,sheet.max_column)):
            for cell in row:
                if norm(cell.value)=='4.h. other (please specify)':hits.add(cell.row)
    if not hits and ' - ' in str(label):
        parent,child=str(label).rsplit(' - ',1)
        parents=row_matches(sheet,parent)
        if len(parents)==1:
            start=parents[0]+1;end=getattr(sheet,'crf_last_row',sheet.max_row)+1
            for r in range(start,end):
                value=sheet.cell(r,2).value
                if re.match(r'^4(?:\.|\()',norm(value)):break
                if norm(value)==norm(child):hits.add(r)
    return sorted(hits)


@lru_cache(maxsize=8192)
def detected_unit(sheet,col,data_row,expected):
    wanted=unit_norm(expected,norm)
    if sheet.title.strip()=='Table4.Gs1':
        local=specs(sheet,'Table4.Gs1',data_row).get(col)
        return bool(local and unit_norm(local['unit'],norm)==wanted)
    for r in range(1,min(data_row,35)):
        if unit_norm(merged_value(sheet,r,col),norm)==wanted:return True
    # Flattened CRT units apply to groups of columns, without merged cells.
    if sheet.title=='Table10s1':
        cols=summary_columns(sheet)
        if cols:
            header=min(c.row for rr in sheet.iter_rows(max_row=min(60,sheet.max_row),max_col=3)
                       for c in rr if norm(c.value)==norm(ANCHORS['Table10s1']))
            # This row explicitly declares a common mass unit for year columns.
            declared=[sheet.cell(header+1,c).value for c in range(3,col+1)]
            return any(unit_norm(v,norm)==wanted for v in declared)
    spec=specs(sheet,sheet.title.strip()).get(col)
    return bool(spec and unit_norm(spec['unit'],norm)==wanted)


def value_status(value,formula):
    if value is None:return None,'Formula_without_cached_value' if formula else 'Blank_source_cell'
    if isinstance(value,str) and not value.strip():return None,'Blank_source_cell'
    if isinstance(value,str) and value.strip() in {'–','—','-','…','...'}:return None,'Reported_missing_marker'
    if isinstance(value,bool):return None,'Invalid_boolean'
    if isinstance(value,(int,float)):
        return (value,'Numeric') if math.isfinite(value) else (None,'Non_finite')
    if set(re.split(r'[,;\s]+',str(value).strip().upper()))<=NOTATION:return str(value).strip().upper(),'Notation'
    if isinstance(value,str) and re.fullmatch(r'[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?',value.strip()):
        number=float(value.strip())
        return (number,'Numeric_text') if math.isfinite(number) else (None,'Non_finite')
    # Preserve text and errors in the raw archive; do not fabricate a number.
    return None,'Unrecognised_text_or_error'


def read_overrides(path):
    """Exact cell/scale mappings are explicit, versionable and optionally year-specific."""
    out={}
    if not path:return out
    with Path(path).open(encoding='utf-8-sig',newline='') as f:
        for r in csv.DictReader(f):
            key=tuple(norm(r.get(k)) for k in ['Table','Input_row','Input_column','Unit'])+(str(r.get('Year') or '').strip(),)
            if key in out:raise ValueError(f'Duplicate override: {key}')
            float(r.get('Multiplier') or 1)
            out[key]=r
    return out


@lru_cache(maxsize=16)
def summary_columns(sheet):
    """Read years only from the labelled summary header, never emissions cells."""
    anchors=[]
    for rr in sheet.iter_rows(max_row=min(60,sheet.max_row),max_col=min(3,sheet.max_column)):
        if any(norm(c.value)==norm('GREENHOUSE GAS SOURCE AND SINK CATEGORIES') for c in rr):
            anchors.append(rr[0].row)
    if len(anchors)!=1:return {}
    out=defaultdict(list)
    for c in sheet.iter_rows(min_row=anchors[0],max_row=anchors[0],max_col=getattr(sheet,'crf_last_col',sheet.max_column)).__next__():
        y=year_number(c.value)
        if y:out[y].append(c.column)
    return dict(out)


def clear_caches():
    for function in [specs,column_matches,row_matches,detected_unit,summary_columns]:function.cache_clear()


def split_hwp(sheet,formula_sheet,selector,assume_units=False):
    """Combine the two observed Approach-B HWP sections only when both exist."""
    sections={}
    for row in sheet.iter_rows(max_col=2):
        c=row[-1];text=norm(c.value)
        match=re.match(r'^4\.g\((ii|i)\)\.\s*hwp\b',text)
        if match:sections.setdefault(match[1],[]).append(c.row)
    if set(sections)!={'i','ii'} or any(len(v)!=1 for v in sections.values()):
        return None,'','Missing_or_ambiguous_HWP_sections'
    addresses=[];parts=[]
    for group in ['i','ii']:
        row=sections[group][0]
        cols=column_matches(sheet,selector['Input_column'],selector['Table'],row)
        if len(cols)!=1:return None,'','Missing_or_ambiguous_HWP_column'
        col=cols[0]
        if sheet.cell(row,col).value is None and norm(sheet.cell(row+1,2).value)=='total':row+=1
        cell=sheet.cell(row,col);value,status=value_status(cell.value,formula_sheet.cell(row,col).data_type=='f')
        if not detected_unit(sheet,col,row,selector['Unit ']) and not assume_units:
            return None,cell.coordinate,'Unit_not_confirmed; HWP'
        addresses.append(cell.coordinate);parts.append(value)
    if not all(isinstance(v,(int,float)) for v in parts):return None,';'.join(addresses),'Incomplete_HWP_sum'
    return sum(parts),';'.join(addresses),'Numeric; Derived_HWP_domestic_plus_exports'


def extract(sheet,formula_sheet,selector,year,override=None,assume_units=False):
    """Return value, source cell, status. No missing-to-zero/NO substitution."""
    expected=selector['Unit ']
    if override:
        address=override['Cell'].strip()
        addresses=[v.strip() for v in address.split(';') if v.strip()]
        if not addresses:raise ValueError('Override Cell is empty.')
        pairs=[value_status(sheet[a].value,formula_sheet[a].data_type=='f') for a in addresses]
        if len(pairs)==1:value,status=pairs[0]
        elif all(isinstance(v,(int,float)) for v,_ in pairs):value,status=sum(v for v,_ in pairs),'Numeric_sum'
        else:value,status=None,'Incomplete_explicit_sum'
        multiplier=float(override.get('Multiplier') or 1)
        if not math.isfinite(multiplier):raise ValueError('Override multiplier must be finite.')
        if isinstance(value,(int,float)):value*=multiplier
        return value,address,status+'; Explicit_mapping_and_unit_scale'
    rows=row_matches(sheet,selector['Input_row'])
    canonical_hwp=False
    if selector['Table']=='Table4.Gs1' and norm(selector['Input_row'])=='4.g. total hwp':
        candidates=sorted(set(rows)|{c.row for rr in sheet.iter_rows(max_col=2) for c in rr
                         if re.match(r'^4\.g\. total hwp\b',norm(c.value))})
        active=[]
        for candidate in candidates:
            columns=column_matches(sheet,selector['Input_column'],selector['Table'],candidate)
            if len(columns)==1:
                cell=sheet.cell(candidate,columns[0])
                if (cell.value is not None and str(cell.value).strip()) or formula_sheet.cell(candidate,columns[0]).data_type=='f':active.append(candidate)
        if len(active)>1:
            # Different HWP approaches must not be added or selected arbitrarily.
            # A sole NO in every populated total is an agreed reported state,
            # not a numeric estimate or an inferred choice of reporting method.
            cells=[sheet.cell(r,column_matches(sheet,selector['Input_column'],selector['Table'],r)[0]) for r in active]
            states=[value_status(c.value,formula_sheet[c.coordinate].data_type=='f')[0] for c in cells]
            if all(v=='NO' for v in states):
                address=';'.join(c.coordinate for c in cells)
                confirmed=all(detected_unit(sheet,c.column,c.row,expected) for c in cells)
                if expected and not confirmed and not assume_units:
                    return None,address,'Unit_not_confirmed; HWP_reporting_blocks'
                status='Notation; Agreed_NO_HWP_reporting_blocks'
                if expected and not confirmed:status+='; Template_unit_assumed_by_user'
                return 'NO',address,status
            return None,'','Ambiguous_HWP_reporting_blocks'
        if active:rows=active
        elif len(candidates)==1:rows=candidates
        else:return split_hwp(sheet,formula_sheet,selector,assume_units)
        canonical_hwp=True
    if len(rows)!=1:return None,'','Missing_row_label' if not rows else 'Ambiguous_row_label'
    row=rows[0]
    if selector['Table']=='Table10s1':
        cols=set(summary_columns(sheet).get(year,[]))
    else:cols=set(column_matches(sheet,selector['Input_column'],selector['Table'],row if selector['Table']=='Table4.Gs1' else None))
    if len(cols)>1 and expected:
        cols={c for c in cols if detected_unit(sheet,c,row,expected)}
    if len(cols)!=1:return None,'','Missing_column_label_or_year' if not cols else 'Ambiguous_column_label_or_year'
    col=next(iter(cols));cell=sheet.cell(row,col);formula=formula_sheet.cell(row,col).data_type=='f'
    value,status=value_status(cell.value,formula)
    if canonical_hwp:status+='; Canonical_HWP_total_label'
    if selector['Table']=='Table4(IV)' and selector['Input_column']=='Unit' and isinstance(cell.value,str):
        value,status=cell.value,'Activity_unit_descriptor'
    if (not override and len(row_label_variants(selector['Table'],selector['Input_row'],norm))>1
            and not any(norm(sheet.cell(row,c).value)==norm(selector['Input_row']) for c in [1,2])):
        status+='; Reviewed_row_label_alias'
    if expected and not detected_unit(sheet,col,row,expected):
        if not assume_units:return None,cell.coordinate,'Unit_not_confirmed; '+status
        status+='; Template_unit_assumed_by_user'
    return value,cell.coordinate,status


def add_transition_selectors(catalog,book):
    """Retain reported managed/unmanaged destinations without guessing an aggregate.

    The supplied template has unqualified Forest/Grassland/Wetlands destinations.
    Canada's Table4.1 explicitly separates these. Add exact source columns for
    the existing transition row categories; leave unqualified template cells blank.
    """
    if 'Table4.1' not in book:return []
    sheet=book['Table4.1'];known={tuple(r[k] for k in HEADERS[2:]) for r in catalog}
    rows={r['Input_row'] for r in catalog if r['Table']=='Table4.1'};added=[]
    for col,sp in specs(sheet,'Table4.1').items():
        header=merged_value(sheet,sp['header_row'],col)
        if not re.fullmatch(r'(?:forest land|grassland|wetlands) \((?:un)?managed\)',norm(header)):continue
        if unit_norm(sp['unit'],norm)!='kha':continue
        for row in sorted(rows):
            if len(row_matches(sheet,row))!=1:continue
            item=dict(Sector='LULUCF',Table='Table4.1',Input_row=row,
                      Input_column=re.sub(r'\s+',' ',str(header)).strip(),**{'Unit ':'kha'})
            key=tuple(item[k] for k in HEADERS[2:])
            if key not in known:known.add(key);catalog.append(item);added.append(item)
    return added


def export_data(path,country,catalog,years,values,reconciliation_rows=None):
    """Data sheet matches attached Data view: header B5, years from I5 onward."""
    book=Workbook(write_only=True);s=book.create_sheet('Data')
    for row in [[],[],[None,' ',None,None,None,None,None,None,'CRT_year'],
                [None,'CRT_ID',None,None,None,None,None,None,'CRT_table']]:s.append(row)
    s.append([None,*HEADERS,*years]);s.freeze_panes='I6'
    for i,item in enumerate(catalog):
        identifier=country+''.join(item[k] for k in ['Sector','Table','Input_row','Input_column'])
        row=[None,identifier,country,*[item[k] for k in HEADERS[2:]],*[values.get((i,y)) for y in years]]
        cells=[]
        for v in row:
            c=WriteOnlyCell(s,value=v)
            if isinstance(v,str):c.data_type='s'
            cells.append(c)
        s.append(cells)
    path=Path(path);path.parent.mkdir(parents=True,exist_ok=True)
    if reconciliation_rows is not None:append_reconciliation_sheet(book,reconciliation_rows)
    book.save(path)


def run(country,input_dir,output,catalog_path=CATALOG,manifest=None,overrides=None,
        submission_year=None,assume_units=False,template_country='AUS',overwrite=OVERWRITE_OUTPUT,
        start_year=None,end_year=None,requirements_path=REQUIRED_INPUTS,reconciliation_config=RECONCILIATION_CONFIG,
        generate_pool_config=False,pool_config_dry_run=False):
    """Extract one country. generate_pool_config=True also regenerates this country's rows in
    reconciliation_config (the LANTERN pool mapping) before reconciling; the CLI turns it on."""
    if (start_year is None)!=(end_year is None):raise ValueError('Provide both start_year and end_year, or neither for automatic years.')
    if start_year is not None:
        if any(isinstance(y,bool) or year_number(y)!=y for y in [start_year,end_year]):
            raise ValueError('Start/end years must be integer inventory years between 1850 and 2200.')
        if start_year>end_year:raise ValueError('Start year must not exceed end year.')
        start_year,end_year=int(start_year),int(end_year)
        requested_years=set(range(start_year,end_year+1))
    else:requested_years=None
    country=country.upper().strip()
    if not re.fullmatch(r'[A-Z]{3}',country):raise ValueError('Country must be a three-letter code, e.g. CAN.')
    requirements=read_requirements(requirements_path,country)
    output=Path(output).resolve()
    if output.suffix.lower()!='.xlsx':raise ValueError('Output must end in .xlsx.')
    files=source_files(input_dir,manifest)
    submissions={m.groups() for p,_ in files if (m:=re.match(r'^[A-Z]{3}-(?:CRT|CRF)-(\d{4})-(V[^-]+)-',p.name,re.I))}
    if len(submissions)>1:raise ValueError('Selected files mix submission years/versions. Select one submission/version using a separate folder or manifest.')
    if output.is_relative_to(Path(input_dir).resolve()):raise ValueError('Keep output outside the country source folder.')
    if output==Path(catalog_path).resolve():raise ValueError('Output cannot replace the template/catalog.')
    audit_path=output.with_suffix('.audit.csv');raw_path=output.with_suffix('.raw_cells.csv.gz');summary_path=output.with_suffix('.summary.json')
    report_path=output.with_suffix('.pool_config_report.xlsx')
    for p in [output,audit_path,raw_path,summary_path]+([report_path] if generate_pool_config else []):
        if p.exists() and not overwrite:raise ValueError(f'{p.name} already exists. Choose another output or use --overwrite.')
    catalog,template_years,duplicates=read_catalog(catalog_path,template_country)
    template_rows=len(catalog);added_selectors=[]
    mapping=read_overrides(overrides);values={};audit=[];seen_years=set();all_source_years=set()
    years=set(requested_years) if requested_years is not None else set(template_years);sources=[]
    output.parent.mkdir(parents=True,exist_ok=True)
    # Stage a complete run before publishing files. No partially written Data view
    # is exposed on a parsing error. Original source workbooks are never saved.
    with tempfile.TemporaryDirectory(dir=output.parent,prefix='crf_import_') as temp:
        temp=Path(temp)
        with gzip.open(temp/'raw.csv.gz','wt',encoding='utf-8',newline='') as f:
            raw=csv.writer(f);raw.writerow(['File','Inventory_Year','Sheet','Cell','Source_Value','Cached_Value','Source_Type'])
            for path,explicit_year in files:
                b=load_workbook(path,data_only=True);form=load_workbook(path,data_only=False)
                try:
                    coordinates=list(source_coordinates(path));set_bounds([b,form],coordinates)
                    year=annual_year(b,path,explicit_year,submission_year)
                    identity=source_identity(b,country)
                    annual_selected=requested_years is None or year in requested_years
                    new=add_transition_selectors(catalog,b) if annual_selected else []
                    added_selectors.extend(new)
                    for i in range(len(catalog)-len(new),len(catalog)):
                        item=catalog[i]
                        for earlier in sorted(seen_years):
                            audit.append([country,'',earlier,item['Table'],item['Input_row'],item['Input_column'],item['Unit '],'','','Selector_not_in_earlier_layout',None])
                    if year in all_source_years:raise ValueError(f'Multiple workbooks for inventory year {year}. Select one submission/version using a manifest.')
                    all_source_years.add(year)
                    if annual_selected:seen_years.add(year);years.add(year)
                    logging.info('Reading %s (%s; %s)',path.name,year,'annual data' if annual_selected else 'outside annual range; reference/archive only')
                    for title,addresses in coordinates:
                        sheet=form[title];cached=b[title]
                        for address in addresses:
                            cell=sheet[address]
                            if cell.value is not None:raw.writerow([path.name,year,title,address,cell.value,cached[address].value,cell.data_type])
                    sheets={norm(s):s for s in b.sheetnames}
                    prefix=re.match(r'^([A-Z]{3})[_-]',path.name)
                    if prefix and prefix[1]!=country:raise ValueError(f'{path.name}: filename country differs from {country}.')
                    for i,item in enumerate(catalog):
                        if not annual_selected or item['Table']=='Table10s1':continue
                        key=tuple(norm(item[k]) for k in ['Table','Input_row','Input_column','Unit '])
                        override=mapping.get(key+(str(year),),mapping.get(key+('',)))
                        sheet_name=override.get('Sheet') if override and override.get('Sheet') else sheets.get(norm(item['Table']))
                        if not sheet_name or sheet_name not in b:
                            value,address,status=None,'','Missing_sheet'
                        else:
                            value,address,status=extract(b[sheet_name],form[sheet_name],item,year,override,assume_units)
                        values[i,year]=value
                        audit.append([country,path.name,year,item['Table'],item['Input_row'],item['Input_column'],item['Unit '],sheet_name or '',address,status,value])
                    sources.append({'File':path.name,'Year':year,'SHA256':hashlib.sha256(path.read_bytes()).hexdigest(),
                                    'Sheets':b.sheetnames,'Path':str(path),'Annual_selected':annual_selected,'Reported_country':identity.get('country',''),'Reported_submission':identity.get('submission','')})
                finally:b.close();form.close();clear_caches()
            # A single chosen submission is assumed; use its latest inventory-year
            # file's complete Table10s1 time series. Revisions in older files do not
            # overwrite the latest summary values.
            latest=max(sources,key=lambda r:r['Year']);b=load_workbook(latest['Path'],data_only=True);form=load_workbook(latest['Path'],data_only=False)
            try:
                set_bounds([b,form],list(source_coordinates(Path(latest['Path']))))
                names={norm(s):s for s in b.sheetnames};summary_sheet=names.get(norm('Table10s1'))
                if summary_sheet and requested_years is None:
                    years.update(summary_columns(b[summary_sheet]))
                for i,item in enumerate(catalog):
                    if item['Table']!='Table10s1':continue
                    for y in sorted(years):
                        key=tuple(norm(item[k]) for k in ['Table','Input_row','Input_column','Unit '])
                        override=mapping.get(key+(str(y),),mapping.get(key+('',)))
                        sn=(override.get('Sheet') if override and override.get('Sheet') else summary_sheet)
                        if sn and sn in b:
                            if not override and y not in summary_columns(b[sn]):value,address,status=None,'','Missing_summary_year'
                            else:value,address,status=extract(b[sn],form[sn],item,y,override,assume_units)
                        else:value,address,status=None,'','Missing_sheet'
                        values[i,y]=value;audit.append([country,latest['File'],y,item['Table'],item['Input_row'],item['Input_column'],item['Unit '],sn or '',address,status,value])
            finally:b.close();form.close();clear_caches()
        for i,item in enumerate(catalog):
            if item['Table']=='Table10s1':continue
            for y in sorted(years-seen_years):
                audit.append([country,'',y,item['Table'],item['Input_row'],item['Input_column'],item['Unit '],'','','Missing_annual_workbook',None])
        years=sorted(years)
        required_issues=missing_required_inputs(country,requirements,catalog,years,values,audit,norm)
        pool_config={}
        if generate_pool_config:
            pool_config=pool_config_builder.generate(country,catalog,years,values,reconciliation_config,
                report_path=report_path,dry_run=pool_config_dry_run)
        reconciliation_rows=build_reconciliation(country,catalog,years,values,reconciliation_config,norm)
        export_data(temp/'data.xlsx',country,catalog,years,values,reconciliation_rows)
        with (temp/'audit.csv').open('w',encoding='utf-8-sig',newline='') as f:
            writer=csv.writer(f);writer.writerow(['ISO3','File','Year','Table','Input_row','Input_column','Unit','Sheet','Cell','Status','Output_Value']);writer.writerows(audit)
        counts=Counter(r[-2] for r in audit)
        summary={'Country':country,'Rows':len(catalog),'Template_rows':template_rows,
                 'Requested_start_year':start_year,'Requested_end_year':end_year,
                 'Missing_annual_years':sorted(set(years)-seen_years),'All_source_years':sorted(all_source_years),
                 'Source_years_outside_range':sorted(all_source_years-set(years)),'Summary_source_year':latest['Year'],
                 'Source_specific_rows_added':len(added_selectors),'Added_selectors':added_selectors,'Years':years,'Annual_source_years':sorted(seen_years),
                 'Reconciliation_config':str(Path(reconciliation_config).resolve()),
                 'Reconciliation_mapping_sha256':hashlib.sha256(Path(reconciliation_config).read_bytes()).hexdigest() if Path(reconciliation_config).is_file() else None,
                 'National_reconciliation_status':dict(Counter(r['Status'] for r in reconciliation_rows if r['Level']=='National')),
                 **pool_config,
                 'Required_inputs_config':str(Path(requirements_path).resolve()),'Required_inputs_checked':len(requirements),
                 'Required_input_warning_count':len(required_issues),'Required_input_warnings':required_issues,
                 'Template_duplicate_selectors_removed':duplicates,'Status_counts':dict(counts),'Sources':sources,
                 'Unit_assumption_enabled':assume_units,'Template_or_catalog':str(Path(catalog_path).resolve()),
                 'Scope':'Template selectors in Data; every nonempty source cell in raw archive. No projections.',
                 'Unmatched_and_ambiguous_values':'Blank, never zero or NO. Inspect audit before modelling.'}
        (temp/'summary.json').write_text(json.dumps(summary,indent=2),encoding='utf-8')
        for src,dst in [('data.xlsx',output),('audit.csv',audit_path),('raw.csv.gz',raw_path),('summary.json',summary_path)]:
            (temp/src).replace(dst)
    return summary


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('--country',default=COUNTRY);p.add_argument('--input-dir',type=Path)
    p.add_argument('--reconciliation-config',type=Path,default=RECONCILIATION_CONFIG,help='Pool/gas/GWP mapping workbook shared with projections')
    p.add_argument('--no-pool-config',dest='generate_pool_config',action='store_false',default=GENERATE_POOL_CONFIG,
                   help='Do not regenerate this country in the pool mapping workbook')
    p.add_argument('--pool-config-dry-run',action='store_true',help='Write the pool-config report only; leave the workbook unchanged')
    p.add_argument('--requirements',type=Path,default=REQUIRED_INPUTS,help='CSV checklist of projection inputs that must be available')
    p.add_argument('--start-year',type=int,default=START_YEAR,help='Inclusive first inventory year (default: %(default)s)')
    p.add_argument('--end-year',type=int,default=END_YEAR,help='Inclusive last inventory year (default: %(default)s)')
    p.add_argument('--output',type=Path);p.add_argument('--catalog',type=Path,default=CATALOG)
    p.add_argument('--template-country',default='AUS');p.add_argument('--manifest',type=Path,default=MANIFEST)
    p.add_argument('--overrides',type=Path,default=OVERRIDES);p.add_argument('--submission-year',type=int)
    p.add_argument('--accept-template-units',action='store_true',help='Explicitly assume template units where source header cannot confirm them; audited.')
    overwrite_options=p.add_mutually_exclusive_group()
    overwrite_options.add_argument('--overwrite',dest='overwrite',action='store_true',help='Replace previous outputs (default)')
    overwrite_options.add_argument('--no-overwrite',dest='overwrite',action='store_false',help='Keep existing outputs and stop if a destination exists')
    p.set_defaults(overwrite=OVERWRITE_OUTPUT)
    a=p.parse_args();directory=a.input_dir or (INPUT_DIR if a.country==COUNTRY else ROOT/'CRT'/a.country)
    output=a.output or OUTPUT_DIR/f'Data_view_{a.country.upper()}.xlsx'
    logging.basicConfig(level=logging.INFO,format='%(levelname)s: %(message)s')
    result=run(a.country,directory,output,a.catalog,a.manifest,a.overrides,a.submission_year,a.accept_template_units,a.template_country,a.overwrite,start_year=a.start_year,end_year=a.end_year,requirements_path=a.requirements,reconciliation_config=a.reconciliation_config,
               generate_pool_config=a.generate_pool_config,pool_config_dry_run=a.pool_config_dry_run)
    print(json.dumps({k:v for k,v in result.items() if k not in {'Sources','Added_selectors','Required_input_warnings'}},indent=2))
    if result.get('Pool_config_report'):print(f'Pool mapping report (decisions, changes, yearly reconciliation): {result["Pool_config_report"]}')
    print(f'Prepared inventory: {output}\nReview the adjacent audit and summary before forecasting.')

if __name__=='__main__':main()
