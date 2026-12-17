"""One-off local configuration upgrade, independent of forecasting.

Keep every existing country/region/dataset setting. Add sector selectors using
the effective legacy choices; save a backup before replacing the workbook.
This uses the project's existing Excel dependency, without model loading.
"""
from pathlib import Path
from copy import copy
import os
import shutil
import tempfile
from sector_routing import SECTORS,COLUMNS,pipeline_for


def upgrade(path):
    from openpyxl import load_workbook
    from openpyxl.worksheet.datavalidation import DataValidation
    path=Path(path).resolve()
    if path.suffix.lower()!='.xlsx':raise ValueError('upgrade-config supports .xlsx configuration workbooks.')
    book=load_workbook(path)
    if 'Countries' not in book:raise ValueError('Configuration has no Countries sheet.')
    sheet=book['Countries'];header=None
    for cells in sheet.iter_rows(min_row=1,max_row=min(12,sheet.max_row)):
        names={str(c.value).strip():c.column for c in cells if c.value is not None}
        if {'ISO3','Projection_Start','Projection_End'}<=set(names):header=cells[0].row;break
    if header is None:raise ValueError('Cannot locate Countries configuration header.')
    missing=[COLUMNS[s] for s in SECTORS if COLUMNS[s] not in names]
    if not missing:return dict(Config=str(path),Status='Already contains both sector pipeline columns',Changed=False)
    if 'Pipeline' not in names:raise ValueError('Legacy Pipeline is needed to initialize missing sector selectors.')
    last=max(names.values());rows=[]
    for n in range(header+1,sheet.max_row+1):
        if sheet.cell(n,names['ISO3']).value is None:continue
        record={k:sheet.cell(n,col).value for k,col in names.items()}
        rows.append((n,record))
    for sector in SECTORS:
        name=COLUMNS[sector]
        if name not in missing:continue
        last+=1;column=last;cell=sheet.cell(header,column,name)
        cell._style=copy(sheet.cell(header,names['Pipeline'])._style)
        sheet.column_dimensions[cell.column_letter].width=23
        for n,record in rows:
            dest=sheet.cell(n,column,pipeline_for(record,sector))
            dest._style=copy(sheet.cell(n,names['Pipeline'])._style)
        if rows:
            validation=DataValidation(type='list',formula1='"V4,Extended,Skip"',allow_blank=True)
            validation.errorTitle='Choose a pipeline';validation.error='Use V4, Extended or Skip.'
            validation.showErrorMessage=True;sheet.add_data_validation(validation)
            validation.add(f'{cell.column_letter}{header+1}:{cell.column_letter}{max(n for n,_ in rows)}')
    backup=path.with_name(path.stem+'.before_sector_pipelines'+path.suffix);number=1
    while backup.exists():
        backup=path.with_name(path.stem+f'.before_sector_pipelines_{number}'+path.suffix);number+=1
    shutil.copy2(path,backup)
    fd,temp=tempfile.mkstemp(prefix=path.stem+'_upgrade_',suffix=path.suffix,dir=path.parent);os.close(fd)
    try:
        book.save(temp);book.close();os.replace(temp,path)
    finally:
        if os.path.exists(temp):os.unlink(temp)
    return dict(Config=str(path),Backup=str(backup),Status='Added independent sector pipeline selectors',
                Columns_Added=missing,Countries=len(rows),Changed=True)


if __name__=='__main__':
    import argparse,json
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config',type=Path,default=Path(__file__).resolve().parent/'country_config.xlsx')
    print(json.dumps(upgrade(parser.parse_args().config),indent=2))
