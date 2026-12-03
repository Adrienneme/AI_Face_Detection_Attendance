"""Create seven monthly registers and a matching flat CSV snapshot for one subject."""
import calendar
from openpyxl import load_workbook
import os
from tempfile import NamedTemporaryFile
from datetime import datetime, date
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.utils import get_column_letter as col
from openpyxl.workbook.properties import CalcProperties

STATUSES = ("Present", "Late", "Absent", "Excused")
STATUS_COLORS = {"Present": "FF92D050", "Late": "FFFFE066", "Absent": "FFFF8080", "Excused": "FFB9DAF5"}

def status_rules(sheet, area):
    for label, color in STATUS_COLORS.items():
        sheet.conditional_formatting.add(area, CellIsRule(operator="equal", formula=[f'"{label}"'],
                                        fill=PatternFill("solid", fgColor=color)))
DAYS = tuple(calendar.day_name)
LEGEND = "Present: up to 30 min after start   |   Late: over 30 min   |   Absent: missed class or marked on exit   |   Excused: approved excuse"
EDGE = Side(style="thin", color="CAD7DA")

def arrival_status(stamp, start):
    scheduled = datetime.combine(stamp.date(), datetime.strptime(start, "%H:%M").time())
    minutes = (stamp - scheduled).total_seconds()/60
    return "Late" if minutes > 30 else "Present"

def paint(cell, bg, fg="163A42", bold=False):
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(name="Calibri", size=11, color=fg, bold=bold)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = Border(left=EDGE,right=EDGE,top=EDGE,bottom=EDGE)

def heading(sheet,row,last,text,dark):
    sheet.merge_cells(start_row=row,start_column=1,end_row=row,end_column=last)
    c=sheet.cell(row,1,text)
    c.data_type="s"
    paint(c, "16525B" if dark else "DCEEEF", "FFFFFF" if dark else "163A42", True)
    sheet.row_dimensions[row].height=26

def build_report(title,first,schedule,roster,grid,month_dates,book=None):
    # roster: (key, school ID, name); grid: (key, date) -> text; month_dates: [(year, month, [class dates])]
    if book is None:
        book=Workbook()
        summary=book.active
        summary.title="Summary"
    else:
        summary=book.create_sheet("Summary",0)
    book.calculation=CalcProperties(fullCalcOnLoad=True)
    blank=not roster
    rows=roster or [("","","")]*25
    months=[]
    schedule_text="; ".join(f"{day[:3]} {start}–{end}" for _,day,start,end in schedule) or "No schedule available"
    for year,month,dates in month_dates:
        sheet=book.create_sheet(date(year,month,1).strftime("%b %Y"))
        sheet.sheet_view.showGridLines=False
        start_sum=3+len(dates)
        months.append((sheet.title,start_sum))
        heading(sheet,1,start_sum+4,f"{title} – Attendance – {sheet.title}",True)
        heading(sheet,2,start_sum+4,schedule_text,False)
        headers=["Student ID","Student Name"]+dates+["Total Present","Total Late","Total Absent","Total Excused","Attendance %"]
        for j,value in enumerate(headers,1):
            c=sheet.cell(4,j,value)
            paint(c,"286873","FFFFFF",True)
            sheet.column_dimensions[col(j)].width=14
        sheet.column_dimensions["A"].width=19
        sheet.column_dimensions["B"].width=30
        sheet.freeze_panes="C6"
        lastrow=5+len(rows)
        if dates:
            valid=DataValidation(type="list",formula1='"Present,Late,Absent,Excused"',allow_blank=True,showErrorMessage=True)
            valid.error="Select one of the listed attendance statuses."
            sheet.add_data_validation(valid)
            valid.add(f"C6:{col(start_sum-1)}{lastrow}")
        for j,dt in enumerate(dates,3):
            sheet.cell(4,j).number_format="mmm d"
            paint(sheet.cell(5,j,dt.strftime("%a")),"DCEEEF",bold=True)
        for i,(key,number,name) in enumerate(rows):
            r=i+6
            for j,value in enumerate((number,name),1):
                c=sheet.cell(r,j,value);c.data_type="s";paint(c,"FFFFFF")
                c.alignment=Alignment(horizontal="left")
            for j,dt in enumerate(dates,3):
                value=grid.get((key,dt),"") if key else ""
                c=sheet.cell(r,j,value)
                if isinstance(value,str):c.data_type="s"
                paint(c,STATUS_COLORS.get(value,"FFFFFF"))
            span=f"C{r}:{col(start_sum-1)}{r}"
            for j,st in enumerate(STATUSES,start_sum):
                paint(sheet.cell(r,j,f'=IF($B{r}="","",COUNTIF({span},"{st}"))' if dates else f'=IF($B{r}="","",0)'),"E4EFF0")
            c=sheet.cell(r,start_sum+4,f'=IF(OR($B{r}="",{len(dates)}=0),"",({col(start_sum)}{r}+{col(start_sum+1)}{r})/MAX(1,{len(dates)}))')
            paint(c,"D9EAEC");c.number_format="0.0%"
        if dates:
            status_rules(sheet, f"C6:{col(start_sum-1)}{lastrow}")
        heading(sheet,lastrow+2,start_sum+4,LEGEND,False)
    heading(summary,1,6,f"{title} – Attendance summary",True)
    for j,value in enumerate(("Student ID","Student Name",*STATUSES),1):
        paint(summary.cell(3,j,value),"286873","FFFFFF",True)
        summary.column_dimensions[col(j)].width=30 if j==2 else 18
    for i,(_,number,name) in enumerate(rows,4):
        for j,value in enumerate((number,name),1):
            # The first month is the roster source for the blank standalone template.
            c=summary.cell(i,j, f'=IF(\'{months[0][0]}\'!{col(j)}{i+2}="","",\'{months[0][0]}\'!{col(j)}{i+2})' if blank else value)
            if not blank:c.data_type="s"
        for j in range(4):
            refs=",".join(f"'{label}'!{col(k+j)}{i+2}" for label,k in months)
            summary.cell(i,3+j,f'=IF(B{i}="","",SUM({refs}))')
    if blank:
        for sheet in [book[label] for label,_ in months[1:]]:
            for r in range(6,6+len(rows)):
                for j in (1,2):
                    ref=f"'{months[0][0]}'!{col(j)}{r}"
                    sheet.cell(r,j).value=f'=IF({ref}="","",{ref})'
    summary.freeze_panes="C4"
    return book

def norm(value):
    return str(value or "").strip().casefold()

def month_list(first):
    for offset in range(7):
        idx=first.year*12+first.month-1+offset
        yield idx//12,idx%12+1

def read_register(old,first):
    """What the workbook holds now: roster rows, marks and the dates that have columns."""
    labels={m:date(*m,1).strftime("%b %Y") for m in month_list(first)}
    def sheet_keys(ws,fallback):
        end=next((r for r in range(6,ws.max_row+1) if str(ws.cell(r,1).value or "").startswith("Present:")),ws.max_row+1)
        found={}
        for r in range(6,end):
            number,name=(ws.cell(r,j).value for j in (1,2))
            number,name=(None if str(v or "").startswith("=") else v for v in (number,name))
            key=norm(number) or norm(name)
            if key:found[r]=(key,str(number or ""),str(name or ""))
            elif r in fallback:found[r]=fallback[r]
        return found
    roster,marks,columns,first_rows=[],{},{},{}
    for n,(month,label) in enumerate(labels.items()):
        if label not in old.sheetnames:continue
        ws=old[label]
        rows=sheet_keys(ws,first_rows)
        if n==0 or not first_rows:first_rows=rows
        seen={k for k,_,_ in roster}
        for key,number,name in rows.values():
            if key not in seen:
                roster.append((key,number,name));seen.add(key)
        dates={}
        for j in range(3,ws.max_column+1):
            v=ws.cell(4,j).value
            if isinstance(v,datetime):v=v.date()
            if isinstance(v,date):dates[v]=j
        columns[month]=dates
        for r,(key,*_) in rows.items():
            for d,j in dates.items():
                v=ws.cell(r,j).value
                if v not in (None,""):marks[key,d]=v
    return roster,marks,columns

def read_state(old):
    """Cells and students FaceDesk itself wrote, so user edits to them are never overwritten."""
    known,written=set(),{}
    if "_FaceDeskState" in old:
        ws=old["_FaceDeskState"]
        if ws.cell(1,3).value=="Value":
            for key,day,value in ws.iter_rows(min_row=2,max_col=3,values_only=True):
                if key and day:written[key,day.date() if isinstance(day,datetime) else day]=value or ""
                elif key:known.add(key)
            return known,written,True
    return known,written,False

def sync_register(book,title,first,path,token):
    """The workbook is the source of truth: only empty cells, new students and future class days change."""
    import records
    path=Path(path)
    now=datetime.now()
    today=now.date()
    old=None
    roster,marks,columns,known,written,tracked=[],{},{},set(),{},False
    if path.exists():
        old=load_workbook(path)
        if old.properties.identifier != token or "_FaceDeskState" not in old:
            old.close()
            raise ValueError("Choose a new filename. This workbook belongs to another record.")
        roster,marks,columns=read_register(old,first)
        known,written,tracked=read_state(old)
    slots=[(m,d,s,e) for m,n,_,d,s,e in records.meetings(book) if n.casefold()==title.casefold()]
    slot_ids={m for m,*_ in slots}
    profiles={r[0]:r for r in list(book["Users"].values)[1:]}
    members={}
    for row in list(book["ClassRoster"].values)[1:]:
        slot,uid,*extra=row
        if slot in slot_ids and uid in profiles:
            members.setdefault(uid,{})[slot]=extra[0] if extra else None
    db={}
    for uid,entries in members.items():
        number,name=str(profiles[uid][4] or ""),str(profiles[uid][1] or "")
        db[uid]=(norm(number) or norm(name),number,name,entries)
    ledger=records.subject_sheet(book,title)
    logs={}
    for row in list(book["ScanLog"].values)[1:]:
        if row[4] and str(row[4]).casefold()==title.casefold():
            logs.setdefault((row[2],row[7]),[]).append(row[1])
    visits={}
    for stamp,number,name,_,start,recorded,slot,*_ in list(ledger.values)[1:]:
        keys=logs.get((stamp,slot),[])
        uid=keys.pop(0) if keys else None
        key=db[uid][0] if uid in db else (norm(number) or norm(name))
        status=recorded if recorded in STATUSES else arrival_status(stamp,start)
        k=(key,stamp.date())
        if k not in visits or STATUSES.index(status)<STATUSES.index(visits[k]):visits[k]=status
    in_file={k for k,_,_ in roster}
    for key,number,name,_ in sorted(db.values(),key=lambda s:(s[2].casefold(),s[1])):
        if key not in in_file and key not in known:
            roster.append((key,number,name));in_file.add(key)
    active_days={d for _,d,_,_ in slots}
    by_day={}
    for slot,day,_,end in slots:by_day.setdefault(day,[]).append((slot,end))
    def computed(key,day):
        if (key,day) in visits:return visits[key,day]
        for uid,(k,_,_,entries) in db.items():
            if k!=key:continue
            for slot,end in by_day.get(DAYS[day.weekday()],[]):
                since=entries.get(slot)
                stop=datetime.combine(day,datetime.strptime(end,"%H:%M").time())
                if slot in entries and isinstance(since,datetime) and since.date()<=day and stop<=now and since<stop:
                    return "Absent"
        return ""
    month_dates,grid=[],{}
    for month in month_list(first):
        want=[date(*month,d) for d in range(1,calendar.monthrange(*month)[1]+1) if DAYS[date(*month,d).weekday()] in active_days]
        if old is not None and month in columns:
            have=columns[month]
            keep={d for d in have if d<today or d in want or any(marks.get((k,d)) for k,_,_ in roster)}
            days=sorted(keep|{d for d in want if d>=today})
        else:
            days=want
        month_dates.append((*month,days))
        for key,_,_ in roster:
            for d in days:
                cur=marks.get((key,d),"")
                if (key,d) in written:
                    own=written[key,d]
                    new=computed(key,d) if d==today and cur==own else ""
                    if new and new!=cur:cur=new;written[key,d]=new
                elif old is not None and not tracked and month in columns and d in columns[month]:
                    written[key,d]=""  # file predates change tracking: treat its present cells as the user's
                elif cur=="" and computed(key,d):
                    cur=computed(key,d);written[key,d]=cur
                if cur!="":grid[key,d]=cur
    shown={d for _,_,ds in month_dates for d in ds}
    written={k:v for k,v in written.items() if k[1] in shown}
    known|={k for k,_,_ in roster}
    if old is not None:
        output=old
        for label in [f"{date(*m,1):%b %Y}" for m in month_list(first)]+["Summary","Attendance log","_FaceDeskState"]:
            if label in output.sheetnames:del output[label]
        build_report(title,first,slots,roster,grid,month_dates,output)
    else:
        output=build_report(title,first,slots,roster,grid,month_dates)
    output.properties.identifier=token
    audit=output.create_sheet("Attendance log")
    for row in ledger.values:
        audit.append(row)
        for cell in audit[audit.max_row]:
            if isinstance(cell.value,str):
                cell.data_type="s"
    if audit.max_row >= 2:
        for (cell,) in audit.iter_rows(min_row=2,min_col=6,max_col=6):
            if cell.value in STATUS_COLORS:
                paint(cell, STATUS_COLORS[cell.value])
        status_rules(audit, f"F2:F{audit.max_row}")
    audit.freeze_panes="A2"
    for field,width in zip("ABCDEFG",(22,20,32,18,20,14,36)):
        audit.column_dimensions[field].width=width
    state=output.create_sheet("_FaceDeskState")
    state.sheet_state="hidden"
    state.append(["Key","Date","Value"])
    for key in sorted(known):state.append([key,None,None])
    for (key,day),value in written.items():state.append([key,datetime.combine(day,datetime.min.time()),value])
    with NamedTemporaryFile(dir=path.parent,suffix=".xlsx",delete=False) as tmp:
        temp=Path(tmp.name)
    try:
        output.save(temp)
        os.replace(temp,path)
    finally:
        temp.unlink(missing_ok=True)
        output.close()
