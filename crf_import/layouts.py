"""Observed CRF/CRT layout handling; no conversions or forecast calculations."""
import posixpath
import re
import zipfile
from xml.etree import ElementTree as ET
from openpyxl.utils.cell import coordinate_to_tuple


def source_coordinates(path):
    """Read populated coordinates from OOXML, ignoring inflated formatted dimensions.

    Canada's sheets declare 1,024 columns although their data occupy far fewer.
    Looking at XML content prevents allocating millions of blank openpyxl cells.
    Both formulas and inline/shared strings are retained, including uncached formulas.
    """
    ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
        'r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
    with zipfile.ZipFile(path) as z:
        relations=ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        targets={r.attrib['Id']:r.attrib['Target'] for r in relations}
        book=ET.fromstring(z.read('xl/workbook.xml'))
        for s in book.find('m:sheets',ns):
            target=targets[s.attrib['{'+ns['r']+'}id']]
            member=target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target)
            if '/worksheets/' not in member:continue
            xml=ET.fromstring(z.read(member));cells=[]
            for c in xml.iter('{'+ns['m']+'}c'):
                content=[c.find('m:v',ns),c.find('m:f',ns),c.find('m:is',ns)]
                if content[1] is not None or any(v is not None and (v.text is not None or len(v)>0) for v in content):cells.append(c.attrib['r'])
            yield s.attrib['name'],cells


def set_bounds(books,coordinates):
    for title,addresses in coordinates:
        rows,cols=zip(*(coordinate_to_tuple(c) for c in addresses)) if addresses else ([1],[1])
        for book in books:
            book[title].crf_last_row=max(rows);book[title].crf_last_col=max(cols)


def unit_norm(value,norm):
    text=norm(value)
    # Unit parentheses differ from meaningful category qualifiers.
    if text.startswith('(') and text.endswith(')'):text=text[1:-1].strip()
    if 'co2' in text and ('equivalent' in text or 'co2e' in text) and 'kt' in text:return 'kt co2e'
    return text.replace(' ','')


def header_specs(sheet,table,norm,merged_value,anchors,before_row=None):
    """Return column names and source units for merged OR flattened grouped headers."""
    last=getattr(sheet,'crf_last_col',sheet.max_column)
    limit=min(60,getattr(sheet,'crf_last_row',sheet.max_row));row=None
    if table=='Table4(IV)':
        found=[r for r in range(1,limit+1)
               if {'unit','values'}<=set(norm(sheet.cell(r,c).value) for c in range(2,min(last,30)+1))]
        if len(found)==1:row=found[0]
    else:
        found=[]
        for r in range(1,limit+1):
            if any(norm(sheet.cell(r,c).value)==norm(anchors.get(table,''))
                   for c in range(1,min(last,3)+1)) and anchors.get(table):found.append(r)
        if before_row is not None:found=[r for r in found if r<before_row]
        if len(found)==1:row=found[0]
        elif found and table=='Table4.Gs1':row=max(found)
    if row is None:return {}
    detail=table in {f'Table4.{x}' for x in 'ABCDEF'}
    units_row=row+(2 if detail or table=='Table4.Gs1' else 1)
    # Small synthetic/minimal workbooks may put a units row one line further down.
    if not detail and not any(sheet.cell(units_row,c).value for c in range(3,min(last,30)+1)):
        units_row+=1
    out={};parent='';upper='';unit=''
    for c in range(3,last+1):
        raw=merged_value(sheet,row,c);sub=merged_value(sheet,row+1,c) if detail else None
        if norm(raw):parent=raw
        first=parent if detail else raw
        names={norm(first)} if norm(first) and (norm(raw) or norm(sub)) else set()
        if detail and norm(sub):
            names={norm(f'{first} - {sub}')} if norm(first) else set()
        if table=='Table4(I)':
            top=merged_value(sheet,row-1,c)
            if norm(top):upper=top
            if norm(raw) and norm(upper):names.add(norm(f'{upper} - {raw}'))
            if not norm(raw) and norm(top):names.add(norm(upper))
        source_unit=merged_value(sheet,units_row,c)
        if source_unit is not None and norm(source_unit):unit=source_unit
        actual_unit=unit
        if table=='Table4' and unit_norm(unit,norm)=='kt':
            gas={3:'CO2',4:'CH4',5:'N2O',6:'NOx',7:'CO',8:'NMVOC'}.get(c)
            if gas:actual_unit='kt '+gas
        if table=='Table4(I)' and unit_norm(unit,norm)=='kt':actual_unit='kt N2O'
        out[c]={'names':names,'unit':actual_unit,'header_row':row,'units_row':units_row}
    return out

# Reviewed source spellings for legacy template selectors. These are exact,
# table-specific alternatives, never a fuzzy/category-code-only match. The eight
# Table4(III) selectors inherited incorrect destination names from the template;
# retain their output IDs while matching the observed, correctly labelled rows.
ROW_LABEL_ALIASES={
    'Table4(III)':{
        '4(III).C.2.c. Wetlands converted to cropland':'4(III).C.2.c. Wetlands converted to grasslands',
        '4(III).C.2.d. Settlements converted to cropland':'4(III).C.2.d. Settlements converted to grasslands',
        '4(III).C.2.e. Other land converted to cropland':'4(III).C.2.e. Other land converted to grasslands',
        '4(III).D.2.a. Forest land converted to grasslands':'4(III).D.2.a. Forest land converted to wetlands',
        '4(III).D.2.b. Cropland converted to grasslands':'4(III).D.2.b. Cropland converted to wetlands',
        '4(III).D.2.d. Settlements converted to cropland':'4(III).D.2.d. Settlements converted to wetlands',
        '4(III).D.2.e. Other land converted to cropland':'4(III).D.2.e. Other land converted to wetlands',
        '4(III).E.2.e. Other land converted to cropland':'4(III).E.2.e. Other land converted to settlements',
    },
    'Table4(IV)':{'4(IV).H. Other':'4(IV).H. Other (please specify)'},
}


def row_label_variants(table,label,norm):
    """Return the requested label and its explicitly reviewed alternative."""
    names={norm(label)}
    for old,new in ROW_LABEL_ALIASES.get(table.strip(),{}).items():
        if norm(label)==norm(old):names.add(norm(new))
    return names
