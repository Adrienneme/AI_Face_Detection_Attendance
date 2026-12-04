"""Excel operations. Each successful visit is committed in one workbook save."""
from contextlib import contextmanager
from datetime import datetime
import json
import os
import re
from pathlib import Path
from tempfile import NamedTemporaryFile
from uuid import uuid4
from attendance_export import arrival_status, sync_register
from openpyxl import Workbook, load_workbook
@contextmanager
def exclusive(path):
    """OS releases this advisory lock even if the application exits unexpectedly."""
    with open(path, "a+b") as handle:
        handle.seek(0)
        if os.name == "nt":
            import msvcrt
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
        yield

BOOK = Path(__file__).resolve().parent / "FaceDesk.xlsx"

@contextmanager
def workbook(write=False):
    with exclusive(str(BOOK) + ".lock"):
        if BOOK.exists():
            book = load_workbook(BOOK)
        else:
            book = Workbook()
            book.active.title = "Users"
            book.active.append(["UserID", "Name", "Section", "FaceTemplate"])
            book.create_sheet("ScanLog").append(["ScanID", "UserID", "Time", "VisitType"])
        try:
            if "Schedule" not in book:
                book.create_sheet("Schedule").append(["MeetingID", "Class", "Section", "Day", "Start", "End"])
            book["Schedule"].cell(1, 7, "Admission")
            if "ClassRoster" not in book:
                book.create_sheet("ClassRoster").append(["MeetingID", "UserID"])
            book["ClassRoster"].cell(1,3,"EnrolledAt")
            for col, label in enumerate(("Class", "Section", "ScheduledStart", "MeetingID"), 5):
                book["ScanLog"].cell(1, col, label)
            book["Users"].cell(1, 5, "StudentID")
            if "SubjectSheets" not in book:
                book.create_sheet("SubjectSheets").append(["Subject", "Worksheet"])
            for col,label in enumerate(("File","FileKey","FirstMonth","Pending"),3):
                book["SubjectSheets"].cell(1,col,label)
            yield book
            if write:
                persist(book)
                pending=[r for r in list(book["SubjectSheets"].rows)[1:] if r[5].value]
                for row in pending:
                    try:
                        sync_register(book,row[0].value,datetime.strptime(row[4].value,"%Y-%m").date(),
                                      row[2].value,row[3].value)
                    except Exception as exc:
                        raise OSError(f"FaceDesk saved the local record, but could not update {row[2].value}. "
                                      f"Close Excel or reconnect the folder, then restart the camera to retry. {exc}") from exc
                    row[5].value=None
                if pending:
                    persist(book)
        finally:
            book.close()

def persist(book):
    with NamedTemporaryFile(dir=BOOK.parent, suffix=".xlsx", delete=False) as tmp:
        path = Path(tmp.name)
    try:
        book.save(path)
        os.replace(path, BOOK)
    finally:
        path.unlink(missing_ok=True)

def profiles():
    with workbook() as book:
        return list(book["Users"].values)[1:]

def locate(sheet, user_id):
    for row in list(sheet.rows)[1:]:
        if row[0].value == user_id:
            return row
    raise ValueError("Profile no longer exists.")

def set_details(row, name, section):
    if not name.strip():
        raise ValueError("Enter a name.")
    for cell, value in zip(row[1:3], (name, section)):
        cell.value = value.strip()
        cell.data_type = "s"  # Treat typed names as text, even if they begin with '='.

DAYS = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")

def clock(value):
    if hasattr(value, "strftime"):
        return value.strftime("%H:%M")
    try:
        return datetime.strptime(str(value).strip(), "%H:%M").strftime("%H:%M")
    except ValueError:
        raise ValueError("Enter a time like 09:00 or 14:30.") from None

def meetings(book):
    for uid, name, section, day, start, end in book["Schedule"].iter_rows(min_row=2, max_col=6, values_only=True):
        if uid:
            yield uid, str(name), str(section), day, clock(start), clock(end)

def schedule_rows():
    with workbook() as book:
        return list(meetings(book))

def save_schedule(previous, title, days, start, end, destination, first_month):
    """Update a weekly block as one transaction, keeping IDs for retained days."""
    title = title.strip()
    start, end = clock(start), clock(end)
    if not title or not days or not set(days) <= set(DAYS) or start >= end:
        raise ValueError("Enter a subject, select meeting days, and set an end time after the start.")
    with workbook(True) as book:
        rows = list(meetings(book))
        old = [r for r in rows if r[0] in previous]
        group = old[0][2] if old else "General"
        if len(old) != len(previous):
            raise ValueError("Schedule changed. Reopen Subjects.")
        for slot, other, section, day, first, last in rows:
            if slot not in previous and section.casefold() == group.casefold() and day in days and start < last and first < end:
                raise ValueError(f"{day} overlaps {other} ({first}–{last}).")
        sheet = book["Schedule"]
        related = set(previous) | {r[0] for r in rows if r[1].casefold() == title.casefold() and r[2] == group}
        members = {student for meeting, student, *_ in list(book["ClassRoster"].values)[1:] if meeting in related}
        existing = {r[3]: r[0] for r in old}
        for day, slot in existing.items():
            if day not in days:
                sheet.delete_rows(locate(sheet, slot)[0].row)
                drop_memberships(book, 1, slot)
        for day in DAYS:
            if day not in days:
                continue
            slot = existing.get(day)
            if slot is None:
                slot = uuid4().hex
                sheet.append([slot])
                for student in members:
                    book["ClassRoster"].append([slot, student, datetime.now()])
            row = locate(sheet, slot)[0].row
            for col, value in enumerate((title, group, day, start, end), 2):
                cell = sheet.cell(row, col)
                cell.value = value
                cell.data_type = "s"
        subject_sheet(book, title)
        configure_file(book,title,destination,first_month)

def file_row(book,title):
    return next((row for row in list(book["SubjectSheets"].rows)[1:] if row[0].value.casefold()==title.casefold()),None)

def file_settings(title):
    with workbook() as book:
        row=file_row(book,title)
        return (row[2].value,row[4].value) if row and row[2].value else ("",datetime.now().strftime("%Y-%m"))

def configure_file(book,title,destination,first_month):
    if not destination:
        raise ValueError("Browse for an attendance workbook first.")
    first_month=datetime.strptime(first_month.strip(),"%Y-%m").strftime("%Y-%m")
    path=Path(destination).expanduser().resolve()
    if path.suffix.lower()!=".xlsx" or not path.parent.is_dir() or path==BOOK.resolve():
        raise ValueError("Choose a separate .xlsx file in an available folder.")
    row=file_row(book,title)
    same=bool(row[2].value and Path(row[2].value)==path)
    if path.exists() and not same:
        raise ValueError("Choose a new filename so existing Excel data is protected.")
    if any(r[2].value and Path(r[2].value)==path and r[0].row!=row[0].row for r in list(book["SubjectSheets"].rows)[1:]):
        raise ValueError("Another subject uses that file.")
    row[2].value=str(path)
    row[3].value=row[3].value or uuid4().hex
    row[4].value=first_month
    row[5].value=True

def retry_files():
    with workbook() as book:
        pending=any(r[5] for r in list(book["SubjectSheets"].values)[1:])
    if pending:
        with workbook(True):
            pass

def delete_schedule(slots):
    with workbook(True) as book:
        for slot in slots:
            sheet = book["Schedule"]
            sheet.delete_rows(locate(sheet, slot)[0].row)
            drop_memberships(book, 1, slot)

def enrollment_choices(now=None):
    now = now or datetime.now()
    options, active = {}, set()
    rows = schedule_rows()
    sections = {}
    for _, title, group, *_ in rows:
        sections.setdefault(title, set()).add(group)
    for slot, title, group, day, first, last in rows:
        label = title if len(sections[title]) == 1 else f"{title} ({group})"
        options.setdefault(label, slot)
        if day == DAYS[now.weekday()] and first <= now.strftime("%H:%M") < last:
            active.add(label)
    return options, next(iter(active)) if len(active) == 1 else ""

def subject_names():
    with workbook() as book:
        names = {r[1] for r in meetings(book)}  # only scheduled subjects; history stays in the workbook
        return sorted(names, key=str.casefold)

def subject_view(title):
    with workbook() as book:
        slots = {r[0] for r in meetings(book) if r[1].casefold() == title.casefold()}
        ids = {u for m, u, *_ in list(book["ClassRoster"].values)[1:] if m in slots}
        students = [(r[0], r[4] or "", r[1]) for r in list(book["Users"].values)[1:] if r[0] in ids]
        visits = []
        for name, tab, *_ in list(book["SubjectSheets"].values)[1:]:
            if name.casefold() == title.casefold():
                visits = [(row[1], row[2], row[0], row[5]) for row in list(book[tab].values)[1:]]
                break
        return sorted(students, key=lambda r: r[2].casefold()), visits[::-1]

def drop_memberships(book, column, key):
    sheet = book["ClassRoster"]
    for index in range(sheet.max_row, 1, -1):
        if sheet.cell(index, column).value == key:
            sheet.delete_rows(index)

def visit(book, user_id, kind, section, now=None):
    now = now or datetime.now()
    enrolled = {slot for slot, uid, *_ in list(book["ClassRoster"].values)[1:] if uid == user_id}
    active = [meeting for meeting in meetings(book) if meeting[3] == DAYS[now.weekday()]
              and meeting[4] <= now.strftime("%H:%M") < meeting[5]]
    eligible = [(slot, name, group, start) for slot, name, group, _, start, _ in active if slot in enrolled]
    if len(eligible) > 1:
        return "Conflicting active classes for this student. Check the schedule and rosters."
    if eligible:
        slot, name, group, start = eligible[0]
        destination=file_row(book,name)
        if not destination or not destination[2].value:
            return f"Choose an attendance file for {name} under Subjects before scanning."
        log = book["ScanLog"]
        profile = locate(book["Users"], user_id)
        ledger = subject_sheet(book, name)
        for row in list(log.iter_rows(min_row=2, max_col=8)):
            if row[1].value == user_id and row[7].value == slot and isinstance(row[2].value, datetime) and row[2].value.date() == now.date():
                if row[3].value != "Absent":
                    return f"Attendance already recorded for {name}."
                log.delete_rows(row[0].row)  # a real scan overrides the exit-time Absent mark
                for entry in list(ledger.iter_rows(min_row=2, max_col=7)):
                    if (entry[6].value == slot and entry[5].value == "Absent" and entry[1].value == (profile[4].value or "")
                            and isinstance(entry[0].value, datetime) and entry[0].value.date() == now.date()):
                        ledger.delete_rows(entry[0].row)
                        break
                break
        log.append([uuid4().hex, user_id, now, kind, name, group, start, slot])
        for col in (5, 6):
            log.cell(log.max_row, col).data_type = "s"
        status = arrival_status(now,start)
        ledger.append([now, profile[4].value or "", profile[1].value, group, start, status, slot])
        for col in (2, 3, 4):
            ledger.cell(ledger.max_row, col).data_type = "s"
        destination[5].value=True
        return f"{status} — {name}."
    if active:
        return "Student is not on the active class list."
    return "No class scheduled right now."

def unscanned(book, now, ended=False):
    """(slot, class, section, start, user_id) for enrolled students of running (or, if ended, finished) classes with no scan today."""
    day, clock_now = DAYS[now.weekday()], now.strftime("%H:%M")
    scanned = {(r[1], r[7]) for r in book["ScanLog"].iter_rows(min_row=2, max_col=8, values_only=True)
               if isinstance(r[2], datetime) and r[2].date() == now.date()}
    running = {m[0]: m for m in meetings(book) if m[3] == day
               and (m[5] <= clock_now if ended else m[4] <= clock_now < m[5])}
    def joined_in_time(slot, since):  # students enrolled after the class ended are not absent
        return not ended or not isinstance(since, datetime) or since.strftime("%H:%M") < running[slot][5] or since.date() < now.date()
    return [(slot, running[slot][1], running[slot][2], running[slot][4], uid)
            for slot, uid, *since in list(book["ClassRoster"].values)[1:]
            if slot in running and (uid, slot) not in scanned and joined_in_time(slot, since[0] if since else None)]

def pending_absent(now=None, ended=False):
    with workbook() as book:
        return len(unscanned(book, now or datetime.now(), ended))

def mark_absent(now=None, ended=False):
    now = now or datetime.now()
    with workbook(True) as book:
        for slot, name, group, start, uid in unscanned(book, now, ended):
            destination = file_row(book, name)
            if not destination or not destination[2].value:
                continue  # shortcut: no attendance file chosen for this subject, skipped like scans are
            log = book["ScanLog"]
            log.append([uuid4().hex, uid, now, "Absent", name, group, start, slot])
            for col in (5, 6):
                log.cell(log.max_row, col).data_type = "s"
            profile = locate(book["Users"], uid)
            ledger = subject_sheet(book, name)
            ledger.append([now, profile[4].value or "", profile[1].value, group, start, "Absent", slot])
            for col in (2, 3, 4):
                ledger.cell(ledger.max_row, col).data_type = "s"
            destination[5].value = True

def subject_sheet(book, subject):
    index = book["SubjectSheets"]
    for title, tab, *_ in list(index.values)[1:]:
        if title.casefold() == subject.casefold():
            return book[tab]
    base = re.sub(r"[\\/*?:\[\]]", "-", subject).strip("'")[:31] or "Subject"
    tab = base
    number = 2
    while tab.casefold() in {key.casefold() for key in book.sheetnames} | {"history"}:
        suffix = f" ({number})"
        tab = base[:31-len(suffix)] + suffix
        number += 1
    ledger = book.create_sheet(tab)
    ledger.append(["Time", "Student ID", "Name", "Section", "Scheduled start", "Status", "Meeting ID"])
    ledger.freeze_panes = "A2"
    for col, width in zip("ABCDEFG", (22, 20, 30, 18, 18, 14, 34)):
        ledger.column_dimensions[col].width = width
    index.append([subject, tab])
    for cell in index[index.max_row]:
        cell.data_type = "s"
    return ledger

def enroll(name, student_id, meeting_id, template, matched_uid):
    name, student_id = name.strip(), student_id.strip()
    if not name or not student_id:
        raise ValueError("Enter the student's name and ID number.")
    with workbook(True) as book:
        subject = locate(book["Schedule"], meeting_id)
        title, section = subject[1].value, subject[2].value
        users = book["Users"]
        for row in list(users.values)[1:]:
            if str(row[4] or "").casefold() == student_id.casefold() and row[0] != matched_uid:
                raise ValueError("This ID belongs to another profile. Check the ID and rescan.")
        uid = matched_uid
        if uid:
            profile = locate(users, uid)
            if profile[4].value and str(profile[4].value).casefold() != student_id.casefold():
                raise ValueError("This face is already registered with another ID.")
            index = profile[0].row
        else:
            uid = uuid4().hex
            users.append([uid, "", "", json.dumps(template)])
            index = users.max_row
        set_details(users[index], name, section)
        id_cell = users.cell(index, 5, student_id)
        id_cell.data_type = "s"
        present = {r[:2] for r in list(book["ClassRoster"].values)[1:]}
        for slot, course, group, *_ in meetings(book):
            if course.casefold() == title.casefold() and group.casefold() == section.casefold() and (slot, uid) not in present:
                book["ClassRoster"].append([slot, uid, datetime.now()])
        subject_sheet(book, title)
        row=file_row(book,title)
        if row[2].value:
            row[5].value=True
    return uid

def returning(user_id):
    with workbook(True) as book:
        row = locate(book["Users"], user_id)
        section = row[2].value or ""
        outcome = visit(book, user_id, "Returning", section)
        return row[1].value, section, outcome

def edit(user_id, name, student_id):
    with workbook(True) as book:
        student_id = student_id.strip()
        if not student_id or any(str(r[4] or "").casefold() == student_id.casefold() and r[0] != user_id for r in list(book["Users"].values)[1:]):
            raise ValueError("Enter a unique student ID.")
        profile = locate(book["Users"], user_id)
        set_details(profile, name, profile[2].value or "")
        profile[4].value = student_id
        profile[4].data_type = "s"

def delete(user_id):
    with workbook(True) as book:
        sheet = book["Users"]
        sheet.delete_rows(locate(sheet, user_id)[0].row)
        drop_memberships(book, 2, user_id)
