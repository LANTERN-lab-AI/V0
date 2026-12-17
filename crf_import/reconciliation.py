"""Historical-only reconstruction using the projection pool/gas mapping workbook.

No projection code is imported. No residual is fitted or added to force closure.
All contributions are converted to kt CO2e before comparison with Table10s1.
"""
import math
from collections import defaultdict
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font,PatternFill
from openpyxl.utils import get_column_letter

HEADERS=['Level','Year','Category','Component','Name','Reported_Table10s1','Calculated_ktCO2e',
         'Difference_ktCO2e','Difference_pct','Status','Missing_Inputs','Zero_Assumptions',
         'Available_Contribution_Sum','Available_Sum_Difference_ktCO2e','Reported_Category_Sum_ktCO2e',
         'Category_Sum_Difference_ktCO2e','Category_Sum_Status','Category_Sum_Missing',
         'Reported_Table4_Total_ktCO2e','Table4_Total_Difference_ktCO2e','Table4_Total_Status','Unit','Activity_Factor_Status','GWP_CH4','GWP_N2O',
         'Source_Table','Source_Row','Source_Column','Source_Unit','Source_Value',
         'Activity_Value','Activity_Unit','Factor_Value','Factor_Unit','Conversion_Factor',
         'Calculation_Basis','Mapping_File']


def enabled(v):return v is True or str(v).strip().lower() in {'true','1','yes'}
def finite(v):return isinstance(v,(int,float)) and not isinstance(v,bool) and math.isfinite(v)
def unit(v):return ''.join(str(v or '').split()).replace('₂','2').replace('₄','4')
# Same rule as LANTERN/notation.py. Source_notation: cells made up only of
# NO/NA/IE count as zero; NE, blanks and text stay missing.
ZERO_CODES={'Never':frozenset(),'Source_NO':frozenset({'NO'}),'Source_notation':frozenset({'NO','NA','IE'}),
            'Source_notation_NE':frozenset({'NO','NA','IE','NE'})}
REFERENCE_POLICY='Source_notation'
def zero_notation(v,policy):
    codes=ZERO_CODES.get(policy)
    if not codes or not isinstance(v,str):return False
    tokens={t.strip().upper() for t in v.split(',')}
    return bool(tokens) and '' not in tokens and tokens<=codes
def children(r):return [v.strip() for v in str(r.get('Inputs') or '').split(',') if v.strip()]


def read_mapping(path,country):
    path=Path(path)
    if not path.is_file():return None
    book=load_workbook(path,read_only=True,data_only=True);out={}
    try:
        for name in ['LULUCF_Totals','LULUCF_Components','LULUCF_GHG_Targets','LULUCF_Gases','LULUCF_GWP','LULUCF_CO2_Supplements']:
            if name not in book:
                if name=='LULUCF_CO2_Supplements':out[name]=[];continue
                raise ValueError(f'Reconciliation mapping lacks {name}.')
            rows=book[name].iter_rows(values_only=True);headers=next(rows)
            records=[{str(k):('' if v is None else v) for k,v in zip(headers,row) if k is not None} for row in rows]
            records=[r for r in records if str(r.get('ISO3','')).upper()==country]
            switch='Include' if name=='LULUCF_Components' else ('Enabled' if name in ['LULUCF_Totals','LULUCF_GHG_Targets'] else None)
            out[name]=[r for r in records if not switch or enabled(r.get(switch))]
    finally:book.close()
    for name,key in [('LULUCF_Totals','Target_ID'),('LULUCF_Components','Component_ID'),('LULUCF_GHG_Targets','Target_ID'),('LULUCF_GWP','Gas')]:
        ids=[r[key] for r in out[name]]
        if len(ids)!=len(set(ids)):raise ValueError(f'Duplicate reconciliation mapping key: {name}/{key}.')
    return out if out['LULUCF_GHG_Targets'] else None


def carbon_factor(quantity,native):
    options={'Carbon_stock_change':{'tC':-44/12/1000,'ktC':-44/12,'MtC':-44/12*1000},
             'CO2_emissions':{'tCO2':.001,'ktCO2':1.,'MtCO2':1000.},
             'Carbon_stock_change_per_area':{'tC/ha':-44/12}}
    try:return options[quantity][unit(native)]
    except KeyError:raise ValueError(f'Unsupported reconciliation quantity/unit: {quantity}/{native}')


def build(country,catalog,years,values,mapping_path,norm):
    """Return consistently shaped rows: national checks first, then categories/inputs."""
    mapping=read_mapping(mapping_path,country);index=defaultdict(list)
    for i,r in enumerate(catalog):index[tuple(norm(r[k]) for k in ['Table','Input_row','Input_column','Unit '])].append(i)
    def get(table,row,column,native,year,policy='Never'):
        matches=index.get(tuple(norm(v) for v in [table,row,column,native]),[])
        if len(matches)!=1:return None,'Missing selector' if not matches else 'Ambiguous selector',''
        v=values.get((matches[0],year))
        if finite(v):return float(v),'Complete',''
        if zero_notation(v,policy):return 0.,'Complete',f'Reported {v} explicitly treated as zero ({policy})'
        return None,('Reported '+str(v)) if v is not None else 'Missing value',''
    def ref(definition,y):
        v,_,_=get(definition['Reference_Table'],definition['Reference_Row'],definition.get('Reference_Column',''),definition.get('Reference_Unit','kt CO2 equivalents (kt)'),y,REFERENCE_POLICY)
        factor={'ktCO2equivalents(kt)':1.,'ktCO2e':1.,'MtCO2e':1000.,'tCO2e':.001}.get(unit(definition.get('Reference_Unit','kt CO2 equivalents (kt)')))
        if factor is None:raise ValueError('Unsupported reconciliation reference unit.')
        return v*factor if v is not None else None
    def table4_total(y,reference):
        total,st,_=get('Table4','4. Total LULUCF','Total GHG emissions/removals','kt CO2e',y,REFERENCE_POLICY)
        diff=total-reference if total is not None and reference is not None else None
        return dict(Reported_Table4_Total_ktCO2e=total,Table4_Total_Difference_ktCO2e=diff,
                    Table4_Total_Status='Reported Table4 total unavailable' if total is None else 'Reference unavailable' if reference is None else 'Within tolerance' if abs(diff)<=.001 else 'Difference requires review')

    result=[];path=str(Path(mapping_path).resolve())
    def base(level,y,category='',component='',name=''):
        return dict(Level=level,Year=y,Category=category,Component=component,Name=name,Unit='kt CO2e',Mapping_File=path)
    if not mapping:
        for y in years:
            r=base('National',y,'LULUCF_GHG',name='National LULUCF')
            r.update(Reported_Table10s1=ref(dict(Reference_Table='Table10s1',Reference_Row='4. Land use, land-use change and forestry',Reference_Column=''),y),
                     Status='Mapping unavailable',Missing_Inputs='No projection pool/gas mapping for '+country)
            reference=r['Reported_Table10s1'];r.update(table4_total(y,reference))
            labels=['4.A. Forest land','4.B. Cropland','4.C. Grassland','4.D. Wetlands','4.E. Settlements','4.F. Other land','4.G. Harvested wood products','4.H. Other']
            parts=[];missing=[]
            for label in labels:
                v,st,_=get('Table4',label,'Total GHG emissions/removals','kt CO2e',y,REFERENCE_POLICY)
                if v is None:missing.append(label+': '+st)
                else:parts.append(v)
            total=sum(parts) if not missing else None
            diff=total-reference if total is not None and reference is not None else None
            r.update(Reported_Category_Sum_ktCO2e=total,Category_Sum_Difference_ktCO2e=diff,Category_Sum_Missing='; '.join(missing),
                     Category_Sum_Status='Incomplete reported categories' if missing else 'Reference unavailable' if reference is None else 'Within tolerance' if abs(diff)<=.001 else 'Difference requires review')
            result.append(r)
        return result
    defs=mapping['LULUCF_Totals'];ghgdefs=mapping['LULUCF_GHG_Targets']
    gwp={r['Gas']:r for r in mapping['LULUCF_GWP']}
    components=mapping['LULUCF_Components'];supplements=mapping['LULUCF_CO2_Supplements']
    for c in components+supplements+mapping['LULUCF_Gases']:
        if c['Zero_Policy'] not in ZERO_CODES:raise ValueError('Invalid mapped zero policy.')
    for c in components:
        if not enabled(c['Required']):raise ValueError('Included pool components must be required; exclude explicitly instead.')
    for row in gwp.values():
        if not finite(row['GWP100']) or row['GWP100']<0:raise ValueError('Invalid declared GWP100.')
    # Reject overlapping source components. Category subtotals cannot be added
    # to their own pools through the same source selection.
    sources=[tuple(r.get(k,'') for k in ['Table','Input_row','Input_column','Expected_Unit']) for r in components]
    if len(sources)!=len(set(sources)):raise ValueError('Duplicate pool source would double count.')
    def combine(parts):
        return dict(value=sum(p['value'] for p in parts) if parts and all(p['value'] is not None for p in parts) else None,
                    available=sum(p['available'] for p in parts),missing=[s for p in parts for s in p['missing']],
                    assumptions=[s for p in parts for s in p['assumptions']],leaves=[s for p in parts for s in p['leaves']])
    def part(value,id,status,assumption=''):
        return dict(value=value,available=value if value is not None else 0.,missing=[] if value is not None else [id+': '+status],assumptions=[id+': '+assumption] if assumption else [],leaves=[id])
    for y in years:
        leaves=defaultdict(list)
        for c in components+supplements:
            is_supp='Kind' in c;id=c['Component_ID'];target=c['Target_ID'];policy=c['Zero_Policy']
            v,status,assumption=get(c['Table'],c['Input_row'],c['Input_column'],c['Expected_Unit'],y,policy)
            activity=None;factor_value=None;activity_unit='';factor_unit='';driver_status='Direct annual amount permitted'
            row=base('Component',y,target,id,c.get('Component_Name') or c.get('Note') or id)
            row.update(Source_Table=c['Table'],Source_Row=c['Input_row'],Source_Column=c['Input_column'],Source_Unit=c['Expected_Unit'],Source_Value=v)
            if is_supp:
                quantity=c['Kind'];conversion=1. if quantity=='Reported_CO2' else .001
                if quantity=='Reported_CO2' and unit(c['Expected_Unit']) not in ['kt','ktCO2']:raise ValueError('Supplemental CO2 requires a kt CO2 source.')
                if quantity=='Activity_times_CO2_EF':
                    activity,ast,aa=get(c['Activity_Table'],c['Activity_Row'],c['Activity_Column'],c.get('Activity_Unit',''),y,policy)
                    assumption='; '.join(s for s in [assumption,aa] if s);factor_value=v;factor_unit=c['Expected_Unit'];activity_unit=c.get('Activity_Unit','')
                    amount=activity*v if activity is not None and v is not None else None
                    if activity is None:status+='; activity '+ast
                    driver_status='Reported activity x CO2 factor' if amount is not None else 'Activity/factor unavailable'
                elif quantity=='Reported_CO2':amount=v
                else:raise ValueError('Unsupported CO2 supplement kind '+quantity)
            else:
                quantity=c['Quantity_Type'];conversion=carbon_factor(quantity,c['Expected_Unit']);amount=v
                if quantity=='Carbon_stock_change_per_area':
                    activity,ast,aa=get(c['Area_Table'],c['Area_Row'],c['Area_Column'],c['Area_Unit'],y,policy)
                    activity_unit=c['Area_Unit'];factor_value=v;factor_unit=c['Expected_Unit'];amount=activity*v if activity is not None and v is not None else None
                    if activity is None:status+='; area '+ast
                    driver_status='Reported area x carbon factor' if amount is not None else 'Activity/factor unavailable'
                elif quantity=='Carbon_stock_change' and c['Table'] in ['Table4.'+a for a in 'ABCDEF']:
                    area_col='Area of mineral soil' if 'Mineral soils' in c['Input_column'] else ('Area of organic soil' if 'Organic soils' in c['Input_column'] else 'Total area')
                    activity,_,_=get(c['Table'],c['Input_row'],area_col,'kha',y,policy);activity_unit='kha'
                    native_to_kt={'tC':.001,'ktC':1.,'MtC':1000.}[unit(c['Expected_Unit'])]
                    factor_value=v*native_to_kt/activity if v is not None and activity is not None and activity>0 else None
                    factor_unit='t C/ha';driver_status='Implied factor from stock change / area' if factor_value is not None else 'Historical amount available; factor/area unavailable' if v is not None else 'Activity/factor unavailable'
            contribution=amount*conversion if amount is not None else None
            p=part(contribution,id,status,assumption);leaves[target].append(p)
            row.update(Calculated_ktCO2e=contribution,Status='Complete' if contribution is not None else 'Incomplete inputs',
                       Missing_Inputs='; '.join(p['missing']),Zero_Assumptions='; '.join(p['assumptions']),
                       Activity_Value=activity,Activity_Unit=activity_unit,Factor_Value=factor_value,Factor_Unit=factor_unit,
                       Conversion_Factor=conversion,Calculation_Basis=quantity,Activity_Factor_Status=driver_status)
            result.append(row)
        totals={};pending={r['Target_ID']:r for r in defs}
        while pending:
            progress=False
            for id,d in list(pending.items()):
                deps=children(d)
                if deps and any(k not in totals for k in deps):continue
                if deps and leaves.get(id):raise ValueError('Target combines parent inputs with direct components.')
                p=combine([totals[k] for k in deps] if deps else leaves.get(id,[]))
                if len(p['leaves'])!=len(set(p['leaves'])):raise ValueError('Overlapping mapped components would double count.')
                if not p['leaves']:p['missing'].append(id+': no mapped components')
                totals[id]=p;del pending[id];progress=True
            if not progress:raise ValueError('Undefined or cyclic CO2 target inputs.')
        ghg={};pending={r['Target_ID']:r for r in ghgdefs}
        while pending:
            progress=False
            for id,d in list(pending.items()):
                deps=children(d)
                if deps and any(k not in ghg for k in deps):continue
                if deps:p=combine([ghg[k] for k in deps])
                else:
                    co2=totals.get(d['CO2_Target_ID'],part(None,d['CO2_Target_ID'],'CO2 target missing'));parts=[co2]
                    mapped_gases=[g for g in mapping['LULUCF_Gases'] if g['Target_ID']==id]
                    for missing_gas in {'CH4','N2O'}-{g['Gas'] for g in mapped_gases}:
                        parts.append(part(None,id+':'+missing_gas,'gas mapping missing'))
                    for gas in mapped_gases:
                        if gas['Target_ID']!=id:continue
                        g=gas['Gas'];cid=id+':'+g;v,st,ass=get(gas['Table'],gas['Input_row'],gas['Input_column'],gas['Expected_Unit'],y,gas['Zero_Policy'])
                        # Same as LANTERN gas_totals: Required=FALSE (CO2-only HWP) is a structural zero.
                        if gas.get('Required') is False or str(gas.get('Required')).strip().lower() in {'false','0','no'}:
                            v,st,ass=0.,'Complete','Excluded: CO2-only HWP accounting (Required=FALSE)'
                        factor=gwp.get(g,{}).get('GWP100');mass={'t'+g:.001,'kt'+g:1.,'Mt'+g:1000.}.get(unit(gas['Expected_Unit']))
                        if mass is None:raise ValueError('Unsupported gas source unit.')
                        conversion=mass*factor if finite(factor) else None
                        contribution=v*conversion if v is not None and conversion is not None else None
                        if conversion is None:st+='; missing declared GWP'
                        gp=part(contribution,cid,st,ass);parts.append(gp)
                        row=base('Component',y,id,cid,g+' emissions')
                        row.update(Source_Table=gas['Table'],Source_Row=gas['Input_row'],Source_Column=gas['Input_column'],Source_Unit=gas['Expected_Unit'],Source_Value=v,
                                   Calculated_ktCO2e=contribution,Conversion_Factor=conversion,Calculation_Basis='Gas mass x declared GWP100',
                                   Status='Complete' if contribution is not None else 'Incomplete inputs',Missing_Inputs='; '.join(gp['missing']),Zero_Assumptions='; '.join(gp['assumptions']))
                        result.append(row)
                    p=combine(parts)
                if len(p['leaves'])!=len(set(p['leaves'])):raise ValueError('Overlapping GHG target inputs.')
                ghg[id]=p;reference=ref(d,y);difference=p['value']-reference if p['value'] is not None and reference is not None else None
                tolerance=float(d.get('Tolerance_Mt') or 1e-6)*1000
                row=base('National' if id=='LULUCF_GHG' else 'Category',y,id,name=d.get('Label',id))
                bridge_defs=[r for r in ghgdefs if not children(r)] if id=='LULUCF_GHG' else [d]
                bridge_parts=[];bridge_missing=[]
                for leaf in bridge_defs:
                    reported,bst,_=get('Table4',leaf['Reference_Row'],'Total GHG emissions/removals','kt CO2e',y,REFERENCE_POLICY)
                    if reported is None:bridge_missing.append(leaf['Target_ID']+': '+bst)
                    else:bridge_parts.append(reported)
                bridge=sum(bridge_parts) if not bridge_missing else None
                bridge_diff=bridge-reference if bridge is not None and reference is not None else None
                row.update(Reported_Table10s1=reference,Calculated_ktCO2e=p['value'],Available_Contribution_Sum=p['available'],
                           Available_Sum_Difference_ktCO2e=p['available']-reference if reference is not None else None,
                           Reported_Category_Sum_ktCO2e=bridge,Category_Sum_Difference_ktCO2e=bridge_diff,
                           Category_Sum_Status='Incomplete reported categories' if bridge_missing else 'Reference unavailable' if reference is None else 'Within tolerance' if abs(bridge_diff)<=tolerance else 'Difference requires review',
                           Category_Sum_Missing='; '.join(bridge_missing),
                           Difference_ktCO2e=difference,Difference_pct=difference/abs(reference)*100 if difference is not None and reference!=0 else None,
                           Status='Incomplete inputs' if p['value'] is None else 'Reference unavailable' if reference is None else 'Within tolerance' if abs(difference)<=tolerance else 'Difference requires review',
                           Missing_Inputs='; '.join(dict.fromkeys(p['missing'])),Zero_Assumptions='; '.join(dict.fromkeys(p['assumptions'])),
                           GWP_CH4=gwp.get('CH4',{}).get('GWP100'),GWP_N2O=gwp.get('N2O',{}).get('GWP100'),Calculation_Basis='Mapped pools + supplemental CO2 + HWP + CH4/N2O; no residual')
                if id=='LULUCF_GHG':row.update(table4_total(y,reference))
                result.append(row);del pending[id];progress=True
            if not progress:raise ValueError('Undefined or cyclic GHG target inputs.')
    rank={'National':0,'Category':1,'Component':2}
    return sorted(result,key=lambda r:(rank[r['Level']],r['Year'],r['Category'],r['Component']))


def append_sheet(book,rows):
    sheet=book.create_sheet('Reconciliation');sheet.freeze_panes='F2';sheet.sheet_view.showGridLines=False
    for i,h in enumerate(HEADERS,1):sheet.column_dimensions[get_column_letter(i)].width=18 if i<3 else 30 if i<11 else 42
    header=[]
    for h in HEADERS:
        c=WriteOnlyCell(sheet,value=h);c.font=Font(bold=True,color='FFFFFF');c.fill=PatternFill('solid',fgColor='243D55');header.append(c)
    sheet.append(header)
    for row in rows:
        cells=[]
        for h in HEADERS:
            v=row.get(h);v=None if isinstance(v,float) and not math.isfinite(v) else v
            c=WriteOnlyCell(sheet,value=v)
            if isinstance(v,str):c.data_type='s'
            if isinstance(v,float):c.number_format='0.000000'
            if row.get('Level')=='National':c.font=Font(bold=True)
            cells.append(c)
        sheet.append(cells)
    sheet.auto_filter.ref=f'A1:{get_column_letter(len(HEADERS))}{len(rows)+1}'
