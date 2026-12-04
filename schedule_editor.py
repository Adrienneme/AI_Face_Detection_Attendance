"""Weekly subject schedule editor."""
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from pathlib import Path
import re
from datetime import datetime
import records

def open_editor(root, changed=lambda: None):
    win = tk.Toplevel(root)
    win.title("Subjects")
    win.transient(root)
    win.grab_set()
    body = ttk.Frame(win, padding=14)
    body.pack(fill="both", expand=True)
    grid = ttk.Treeview(body, columns=("Subject", "Days", "Start", "End"), show="headings", height=7)
    for col, width in zip(grid["columns"], (210, 210, 75, 75)):
        grid.heading(col, text=col)
        grid.column(col, width=width)
    grid.pack(fill="both", expand=True)
    fields = ttk.Frame(body)
    fields.pack(fill="x", pady=10)
    title = ttk.Entry(fields, width=23)
    days = {d: tk.BooleanVar(win) for d in records.DAYS}
    picker = ttk.Menubutton(fields, text="Choose days", width=23)
    menu = tk.Menu(picker, tearoff=False)
    picker.configure(menu=menu)
    def day_label():
        picker.configure(text=", ".join(d[:3] for d, flag in days.items() if flag.get()) or "Choose days")
    for d, flag in days.items():
        menu.add_checkbutton(label=d, variable=flag, command=day_label)
    times = [f"{h:02}:{m:02}" for h in range(24) for m in (0, 15, 30, 45)]
    first, last = [ttk.Combobox(fields, values=times, width=8) for _ in range(2)]
    for i, (label, widget) in enumerate(zip(("Subject name", "Meeting days", "Start", "End"), (title, picker, first, last))):
        ttk.Label(fields, text=label).grid(row=0, column=i, sticky="w")
        widget.grid(row=1, column=i, padx=(0, 6), sticky="ew")
    file_path = tk.StringVar(win)
    month = tk.StringVar(win)
    ttk.Label(fields, text="Attendance workbook").grid(row=2,column=0,sticky="w",pady=(10,0))
    ttk.Entry(fields,textvariable=file_path,state="readonly").grid(row=3,column=0,columnspan=3,sticky="ew")
    def browse():
        saved = Path(file_path.get()) if file_path.get() else None
        filename = re.sub(r'[<>:"/\\|?*]', "-", title.get().strip()) or "Attendance"
        chosen = filedialog.asksaveasfilename(parent=win,title="Choose this subject's attendance workbook",
            initialdir=str(saved.parent if saved else Path.home()),initialfile=saved.name if saved else filename+".xlsx",
            defaultextension=".xlsx",filetypes=[("Excel workbook","*.xlsx")])
        if chosen:
            file_path.set(chosen)
    ttk.Button(fields,text="Browse…",command=browse).grid(row=3,column=3)
    ttk.Label(fields,text="First month (YYYY-MM)").grid(row=4,column=0,sticky="w",pady=(6,0))
    ttk.Entry(fields,textvariable=month,width=12).grid(row=4,column=1,sticky="w")
    groups = {}
    def populate(name, selected, start, end):
        title.delete(0, "end")
        title.insert(0, name)
        for day, flag in days.items():
            flag.set(day in selected)
        day_label()
        first.set(start)
        last.set(end)
        destination, first_month=records.file_settings(name)
        file_path.set(destination)
        month.set(first_month)
    def new():
        grid.selection_remove(*grid.selection())
        populate("", [records.DAYS[datetime.now().weekday()]], "09:00", "10:00")
        title.focus_set()
    def refresh():
        grid.delete(*grid.get_children())
        groups.clear()
        blocks = {}
        for uid, name, section, day, start, end in records.schedule_rows():
            blocks.setdefault((name, section, start, end), {})[day] = uid
        for (name, section, start, end), slots in blocks.items():
            label = name if section == "General" else f"{name} ({section})"
            item = grid.insert("", "end", values=(label, ", ".join(d[:3] for d in records.DAYS if d in slots), start, end))
            groups[item] = (name, slots, start, end)
        new()
    def selected():
        return groups.get(grid.selection()[0]) if grid.selection() else None
    def pick(event):
        block = selected()
        if block:
            populate(*block)
    def save():
        block = selected()
        if not file_path.get():
            destination, first_month = records.file_settings(title.get().strip())
            file_path.set(destination)
            month.set(first_month)
        try:
            records.save_schedule(set(block[1].values()) if block else set(), title.get(),
                                  [d for d, f in days.items() if f.get()], first.get(), last.get(), file_path.get(), month.get())
            refresh()
            changed()
        except (ValueError, OSError) as exc:
            messagebox.showerror("Subject schedule", str(exc), parent=win)
    def remove():
        block = selected()
        if block and messagebox.askyesno("Remove schedule", f"Remove the selected weekly schedule for {block[0]}? Attendance history stays available.", parent=win):
            records.delete_schedule(block[1].values())
            refresh()
            changed()
    grid.bind("<<TreeviewSelect>>", pick)
    grid.bind("<Delete>", lambda e: remove())
    actions = ttk.Frame(body)
    actions.pack(fill="x")
    for label, action in (("New schedule", new), ("Save schedule", save), ("Remove schedule", remove)):
        ttk.Button(actions, text=label, command=action).pack(side="left", padx=(0,6))
    refresh()
    root.wait_window(win)
