"""Rule-driven part-number expansion. No network or AI dependency."""
import json
import itertools
from collections import Counter
from pathlib import Path

MAX_PARTS = 500000

class RuleError(ValueError): pass

def validate_rules(config):
    if not isinstance(config, dict): raise RuleError('Rule set must be a JSON object.')
    for key in ('manufacturer','series','part_number_format','segments'):
        if key not in config: raise RuleError('Missing required field: '+key)
    segments = config['segments']
    if not isinstance(segments,list) or not segments: raise RuleError('segments must be a non-empty array.')
    ids = [seg.get('id') for seg in segments]
    if any(not isinstance(i,str) or not i.isidentifier() for i in ids) or len(set(ids)) != len(ids):
        raise RuleError('Segment ids must be distinct identifiers without spaces.')
    if any(not isinstance(seg.get('options'),list) or not seg['options'] for seg in segments):
        raise RuleError('Each segment requires a non-empty options list.')
    if '{' not in config['part_number_format']: raise RuleError('part_number_format needs placeholders, e.g. {series}{size}{packing}.')
    for seg in segments:
        for opt in seg['options']:
            if not isinstance(opt,dict) or 'code' not in opt: raise RuleError('Every option must be an object with code.')
            if not isinstance(opt['code'],str): raise RuleError('Option codes must be strings, preserving leading zeros.')
    return True

def match_condition(selection, condition):
    return all(key in selection and selection[key]['code'] in allowed for key,allowed in condition.items())

def selection_valid(selection, rules):
    for seg_id, opt in selection.items():
        when=opt.get('allowed_when',{})
        if when and all(k in selection for k in when) and not match_condition(selection,when): return False
    for rule in rules:
        condition=rule.get('when',{})
        if not all(k in selection for k in condition): continue
        if not match_condition(selection,condition): continue
        for k,allowed in rule.get('allowed',{}).items():
            if k in selection and selection[k]['code'] not in allowed: return False
        for k,blocked in rule.get('blocked',{}).items():
            if k in selection and selection[k]['code'] in blocked: return False
    return True

def iter_rows(config,limit=MAX_PARTS):
    validate_rules(config)
    segments=config['segments']; rules=config.get('rules',[])
    ids=[seg['id'] for seg in segments]
    found=set(); num=0
    def walk(i, selection):
        nonlocal num
        if i == len(segments):
            codes={k:v['code'] for k,v in selection.items()}
            try:
                part=config['part_number_format'].format(series=config['series'],prefix=config.get('prefix',''),suffix=config.get('suffix',''),**codes)
            except (KeyError,ValueError) as e: raise RuleError('Invalid part_number_format: '+str(e))
            if not part.strip() or part in found: return
            found.add(part); num+=1
            if num>limit: raise RuleError(f'Too many combinations (>{limit:,}). Narrow your rules or increase the limit.')
            row={'PartNumber':part,'Manufacturer':config['manufacturer'],'Series':config['series']}
            row.update(config.get('common_features',{}))
            for seg in segments:
                opt=selection[seg['id']]
                row[seg.get('column',seg['id'])]=opt.get('display',opt['code'])
                row.update(opt.get('features',{}))
            for fr in config.get('feature_rules',[]):
                if match_condition(selection,fr.get('when',{})): row.update(fr.get('features',{}))
            row['Validation Status']='Theoretical combination - not independently confirmed orderable'
            row['Source URL']=config.get('source_url','')
            row['Source Pages']=config.get('source_pages','')
            yield row
            return
        seg=segments[i]
        for opt in seg['options']:
            selection[seg['id']]=opt
            if selection_valid(selection,rules): yield from walk(i+1,selection)
            del selection[seg['id']]
    yield from walk(0,{})

def extract_pdf(path):
    import fitz
    doc=fitz.open(str(path))
    data=[]
    for idx,page in enumerate(doc):
        content=page.get_text('text',sort=True)
        data.append(f'===== PAGE {idx+1} =====\n'+content)
    return '\n\n'.join(data),len(doc)

def save_excel(config,path, limit=MAX_PARTS, progress=None):
    from openpyxl import Workbook
    from openpyxl.styles import Font,PatternFill,Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table,TableStyleInfo
    wb=Workbook(); ws=wb.active;ws.title='Generated Parts'
    columns=['PartNumber','Manufacturer','Series']
    columns+=list(config.get('common_features',{}).keys())
    for seg in config['segments']:
        columns.append(seg.get('column',seg['id']))
        for opt in seg['options']:
            columns+=list(opt.get('features',{}).keys())
    for f in config.get('feature_rules',[]):columns+=list(f.get('features',{}).keys())
    columns += ['Validation Status','Source URL','Source Pages']
    columns=list(dict.fromkeys(columns))
    ws.append(columns); stats=Counter(); total=0
    for row in iter_rows(config,limit):
        ws.append([row.get(col,'') for col in columns]);total+=1
        first=config['segments'][0].get('column',config['segments'][0]['id'])
        stats[str(row.get(first,''))]+=1
        if progress and total%2500==0: progress(total)
    ws.freeze_panes='D2';ws.sheet_view.showGridLines=False
    ws.auto_filter.ref=f'A1:{get_column_letter(len(columns))}{max(1,total+1)}'
    for c in ws[1]:c.fill=PatternFill('solid',fgColor='15314B');c.font=Font(bold=True,color='FFFFFF');c.alignment=Alignment(wrap_text=True,vertical='center')
    ws.row_dimensions[1].height=34
    for idx,name in enumerate(columns,1):
        ws.column_dimensions[get_column_letter(idx)].width=min(40,max(14,len(name)+3))
    for r in ws.iter_rows(min_row=2,max_row=total+1):
        for cell in r:
            if cell.column in (1,2,3):cell.font=Font(color='166534',size=10)
    summary=wb.create_sheet('Summary');summary.append(['Datasheet part number generator','Value'])
    for k,v in [('Manufacturer',config['manufacturer']),('Series',config['series']),('Generated theoretical part numbers',total),('Status','NOT verified as commercially orderable'),('Source',config.get('source_url','')),('Note','Order-code candidates; review manufacturer restrictions before using.')]:summary.append([k,v])
    summary.append([]);summary.append([config['segments'][0].get('column',config['segments'][0]['id']),'Count'])
    for k,n in sorted(stats.items()):summary.append([k,n])
    summary.column_dimensions['A'].width=51;summary.column_dimensions['B'].width=78
    summary.freeze_panes='A2';summary.sheet_view.showGridLines=False
    rules=wb.create_sheet('Rules and Sources')
    rules.append(['Rule set JSON (editable in application, not in this sheet)'])
    for line in json.dumps(config,ensure_ascii=False,indent=2).splitlines():rules.append([line])
    rules.column_dimensions['A'].width=115; rules.sheet_view.showGridLines=False
    for s in [summary,rules]:
        for c in s[1]:c.fill=PatternFill('solid',fgColor='15314B');c.font=Font(color='FFFFFF',bold=True)
    wb.save(path)
    return total
