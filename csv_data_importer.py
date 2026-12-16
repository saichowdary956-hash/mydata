#!/usr/bin/env python3
"""Import Data Logger CSV files into the two-sheet DataTrackingtool workbook."""
from __future__ import annotations
import csv, re
from datetime import datetime, date
from pathlib import Path
from copy import copy
from typing import Any
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

SHEETS = {
    'Overall Tracker': {'header_row': 8, 'first_data_row': 9, 'start_col': 1},
    'Day-to-Day Tracker': {'header_row': 12, 'first_data_row': 13, 'start_col': 2},
}
META_ALIASES = {
    'vehicle': {'vehicle','vehicle name','vehicle type'},
    'route #': {'route','route #','route no','route number','route id'},
    'state': {'state','gps state','location state'}, 'city': {'city','gps city','location city'},
    'city state country (gps)': {'city, state, country (gps)','city state country (gps)','gps location'},
    'start point': {'start point','starting point','start location','from'},
    'end point': {'end point','ending point','end location','to'},
    'start time': {'start time','session start','session start time','session starttime','drive cycle start time'},
    'end time': {'end time','session end','session end time','session endtime','drive cycle end time'},
    'day': {'day','day number'}, 'day of week': {'day of week','weekday'},
    'date': {'date','drive date','session date'}, 'driver': {'driver'}, 'annotator': {'annotator'},
    'drive id': {'drive id','driveid'}, 'rsu start date': {'rsu start date','rsu startdate'},
    'rsu storage %': {'rsu storage','rsu storage %','storage %'}, 'rsu number': {'rsu number','rsu no'},
    'comments': {'comments','comment','notes'},
    'total drive time': {'total drive time','drive time','overall session time','session total time','overall sessiontime'},
    'supplier': {'supplier','client','company'},
}
CATEGORY_ALIASES={'weather':'weather','road type':'road type','roadtype':'road type','lighting':'lighting','traffic':'traffic','speed':'speed'}
CONDITIONS={
 'weather': {'sunny':'Sunny','low sun':'Low Sun','cloudy':'Cloudy','rain':'Rain','fog':'Fog','snow':'Snow'},
 'road type': {'city':'City (road type)','urban':'City (road type)','country':'Rural','rural':'Rural','highway':'Highway','construction':'Cons','construction site':'Cons','cons':'Cons','tunnel':'Tunnel'},
 'lighting': {'day':'Day','dawn':'Dawn','dusk':'Dusk','lit night':'Lit Night','dark night':'Dark Night'},
 'traffic': {'flow':'Flow','jam':'Jam','traffic jam':'Jam'},
 'speed': {'0-3mph':'0-5KPH','0-3 mph':'0-5KPH','3-18mph':'5-30KPH','3-18 mph':'5-30KPH','19-37mph':'30-60KPH','19-37 mph':'30-60KPH','38-55mph':'60-90KPH','38-55 mph':'60-90KPH','56-80mph':'90-130KPH','56-80 mph':'90-130KPH','81-155mph':'>130KPH','81-155 mph':'>130KPH'}
}
CATEGORY_COLUMNS=list(dict.fromkeys(v for group in CONDITIONS.values() for v in group.values()))

def norm(v):
 s=str(v or '').strip().lower().replace('_',' ').replace('–','-').replace('—','-')
 return re.sub(r'\s+',' ',s).rstrip(':')

def parse_date(v):
 if isinstance(v, datetime): return v.date()
 if isinstance(v, date): return v
 for f in ('%m/%d/%Y','%m/%d/%y','%Y-%m-%d','%Y/%m/%d','%m-%d-%Y','%m-%d-%y','%d-%m-%Y','%d/%m/%Y'):
  try:return datetime.strptime(str(v).strip(),f).date()
  except ValueError:pass
 return None

def duration_minutes(v):
 s=str(v or '').strip()
 if not s:return None
 m=re.fullmatch(r'(\d+):([0-5]?\d):([0-5]?\d)',s)
 if m:
  h,mi,se=map(int,m.groups()); return round(h*60+mi+se/60,1)
 m=re.fullmatch(r'(\d+):([0-5]?\d)',s)
 if m:
  mi,se=map(int,m.groups()); return round(mi+se/60,1)
 try:return float(s)
 except ValueError:return s

def read_rows(path):
 raw=Path(path).read_bytes(); text=None
 for enc in ('utf-8-sig','cp1252','latin-1'):
  try:text=raw.decode(enc);break
  except UnicodeDecodeError:continue
 try:dialect=csv.Sniffer().sniff(text[:8192],delimiters=',;\t|')
 except csv.Error:dialect=csv.excel
 return [[c.strip().lstrip('\ufeff') for c in row] for row in csv.reader(text.splitlines(),dialect)]

def parse_csv(path):
 rows=read_rows(path); result={}; alias={a:f for f,als in META_ALIASES.items() for a in als}
 for row in rows:
  if len(row)<2:continue
  k=norm(row[0]);
  if k in alias: result[alias[k]]=row[1].strip()
 # Parse GPS string only into fields explicitly represented in it.
 gps=result.get('city state country (gps)','')
 for part in re.split(r'\s*\|\s*',gps):
  m=re.match(r'^(Start|End):\s*(.*)$',part,re.I)
  if not m:continue
  place=m.group(2).strip(); bits=[x.strip() for x in place.split(',')]
  if len(bits)>=2:
   city=bits[0]; state=bits[1]
   if not result.get('city'):result['city']=city
   if not result.get('state'):result['state']=state
 # Day of week is only copied if CSV explicitly contains it; never infer.
 head=next((i for i,r in enumerate(rows) if any(CATEGORY_ALIASES.get(norm(c)) for c in r)),None)
 totals={}
 if head is not None:
  c2d={k:v for grp in CONDITIONS.values() for k,v in grp.items()}
  for row in rows[head+1:]:
   for i in range(len(row)-1):
    dest=c2d.get(norm(row[i]))
    if dest:
     val=duration_minutes(row[i+1])
     if isinstance(val,(int,float)):totals[dest]=totals.get(dest,0)+float(val)
 result['category_values']=totals; result['source_file']=Path(path).name
 if not result.keys()-{'category_values','source_file'} and not totals:raise ValueError('No recognizable metadata or category values found.')
 result['_date_sort']=parse_date(result.get('date'))
 result['_day_sort']=str(result.get('day','')).strip()
 if result['_date_sort']:
  result['day of week']=result['_date_sort'].strftime('%A')
 result['supplier']='HCLTech'
 return result

def header_map(ws,hr,sc):
 return {norm(ws.cell(hr,c).value):c for c in range(sc,ws.max_column+1) if ws.cell(hr,c).value not in (None,'')}

def ensure_extra_headers(ws,hr,sc):
 hm=header_map(ws,hr,sc)
 # The old template called this Driver ID. It is actually Drive ID.
 if 'driver id' in hm and 'drive id' not in hm:
  ws.cell(hr,hm['driver id']).value='Drive ID'
  hm=header_map(ws,hr,sc)
 return hm

def copy_row_style(ws,source_row,target_row,max_col):
 for c in range(1,max_col+1):
  src=ws.cell(source_row,c); dst=ws.cell(target_row,c)
  if src.has_style:dst._style=copy(src._style)
  if src.number_format:dst.number_format=src.number_format
  if src.alignment:dst.alignment=copy(src.alignment)

def write_group(ws, cfg, reports):
 hr, first, sc=cfg['header_row'],cfg['first_data_row'],cfg['start_col']
 hm=ensure_extra_headers(ws,hr,sc)
 maxc=max(hm.values())

 # Clear only the generated data area. The manual planning section is untouched.
 for r in range(first,ws.max_row+1):
  for c in range(sc,maxc+1):
   cell=ws.cell(r,c)
   cell.value=None
   cell.fill=PatternFill(fill_type='solid', fgColor='FFFFFFFF')

 # Group by calendar date only, so every CSV for the same date contributes
 # to one 24-hour daily total even if its day label differs.
 ordered=sorted(
  enumerate(reports),
  key=lambda x: (x[1]['_date_sort'] or date.max, x[1]['_day_sort'], x[0])
 )
 groups=[]
 for _,rep in ordered:
  daydate=rep['_date_sort']
  key=('date',daydate) if daydate else ('label',rep['_day_sort'] or 'UNDATED')
  if not groups or groups[-1][0] != key:
   groups.append((key,daydate,[]))
  groups[-1][2].append(rep)

 row=first
 summary_rows=[]
 total_fields=list(CATEGORY_COLUMNS)
 if 'total drive time' not in [norm(x) for x in total_fields]:
  total_fields.append('Total Drive Time')

 for group_key,daydate,items in groups:
  data_rows=[]
  for rep in items:
   copy_row_style(ws,first,row,maxc)
   for field,value in rep.items():
    if field.startswith('_') or field in ('category_values','source_file','city state country (gps)') or value in (None,''):
     continue
    col=hm.get(norm(field))
    if col:
     if field=='date' and parse_date(value):
      value=parse_date(value)
     if norm(field)=='total drive time':
      mins=duration_minutes(value)
      if isinstance(mins,(int,float)):
       value=round(float(mins),1)
       ws.cell(row,col).number_format='0.0'
     ws.cell(row,col).value=value

   for field,value in rep['category_values'].items():
    col=hm.get(norm(field))
    if col:
     ws.cell(row,col).value=round(value,1)
     ws.cell(row,col).number_format='0.0'

   # Week intentionally remains blank.
   if hm.get('week'):
    ws.cell(row,hm['week']).value=None

   # Keep imported rows white and single-line.
   for cc in range(sc,maxc+1):
    cell=ws.cell(row,cc)
    cell.fill=PatternFill(fill_type='solid', fgColor='FFFFFFFF')
    cell.alignment=copy(cell.alignment)
    cell.alignment=cell.alignment.copy(wrap_text=False)

   data_rows.append(row)
   row+=1

  summary_row=row
  copy_row_style(ws,first,summary_row,maxc)
  ws.cell(summary_row,sc).value=(
   f"DAY {daydate.strftime('%m/%d/%Y') if daydate else group_key[1]} TOTAL"
  )

  # Write calculated numeric totals (not formulas). This makes totals visible
  # immediately in Excel desktop, Excel Online, and mobile viewers without
  # depending on each application's formula recalculation/cache behavior.
  for field in total_fields:
   col=hm.get(norm(field))
   if col:
    total = 0.0
    for data_row in data_rows:
     value = ws.cell(data_row, col).value
     if isinstance(value, (int, float)):
      total += float(value)
    ws.cell(summary_row,col).value=round(total,1)
    ws.cell(summary_row,col).number_format='0.0'

  if hm.get('week'):
   ws.cell(summary_row,hm['week']).value=None

  summary_rows.append(summary_row)
  row+=1

 # Add a grand-total row to Overall Tracker so totals across all uploaded
 # records are visible in the workbook (not just the per-day subtotals).
 if ws.title == 'Overall Tracker' and summary_rows:
  grand_row = row
  copy_row_style(ws, first, grand_row, maxc)
  ws.cell(grand_row, sc).value = 'OVERALL TOTAL'
  for field in total_fields:
   col = hm.get(norm(field))
   if col:
    total = 0.0
    for data_row in range(first, grand_row):
     # Exclude per-day subtotal rows by summing only imported record rows.
     if data_row in summary_rows:
      continue
     value = ws.cell(data_row, col).value
     if isinstance(value, (int, float)):
      total += float(value)
    ws.cell(grand_row, col).value = round(total, 1)
    ws.cell(grand_row, col).number_format = '0.0'
  yellow = PatternFill(fill_type='solid', fgColor='FFFFFF00')
  for cc in range(sc, maxc + 1):
   ws.cell(grand_row, cc).fill = copy(yellow)
   ws.cell(grand_row, cc).font = Font(bold=True)
  row += 1

 # Auto-size columns to the longest value, with no width cap.
 for c in range(sc,maxc+1):
  header_text=str(ws.cell(hr,c).value or '')
  longest=len(header_text)
  for rr in range(first,row):
   value=ws.cell(rr,c).value
   if value is None:
    continue
   if isinstance(value,datetime):
    text_value=value.strftime('%m/%d/%Y %H:%M:%S')
   elif isinstance(value,date):
    text_value=value.strftime('%m/%d/%Y')
   else:
    text_value=str(value)
   longest=max(longest,len(text_value))
  ws.column_dimensions[ws.cell(1,c).column_letter].width=max(12,longest+2)

 # Apply yellow to the entire daily total row AFTER all white-fill formatting.
 yellow=PatternFill(fill_type='solid', fgColor='FFFFFF00')
 for rr in summary_rows:
  for cc in range(sc,maxc+1):
   ws.cell(rr,cc).fill=copy(yellow)
  ws.cell(rr,sc).font=Font(bold=True)
  for field in total_fields:
   col=hm.get(norm(field))
   if col:
    ws.cell(rr,col).font=Font(bold=True)
    ws.cell(rr,col).number_format='0.0'

def sync_many(csv_paths, workbook_path):
 reports=[parse_csv(p) for p in csv_paths]
 if not reports:raise ValueError('No CSV files were supplied.')
 wb=load_workbook(workbook_path)
 # Recalculate daily summary formulas when opened in Excel.
 wb.calculation.fullCalcOnLoad = True
 wb.calculation.forceFullCalc = True
 wb.calculation.calcMode = 'auto'
 try:
  for name,cfg in SHEETS.items():
   if name not in wb.sheetnames:raise ValueError(f"Required worksheet '{name}' is missing.")
   write_group(wb[name],cfg,reports)
  wb.save(workbook_path)
 finally:wb.close()
 return f'Imported {len(reports)} CSV file(s), grouped by date with daily and overall numeric totals.'

def sync_one(csv_path,workbook_path,sheet_name=None):
 if sheet_name:
  raise ValueError('Use sync_many to populate both tracker sheets together.')
 return sync_many([csv_path],workbook_path)
