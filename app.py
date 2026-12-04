"""Launch from VS Code with python app.py."""
from datetime import datetime
from time import monotonic
import tkinter as tk
from tkinter import ttk, simpledialog, messagebox
import cv2
import numpy as np
from camera import Scanner, LIVE_MIN, MATCH_MIN, identify
import records
from schedule_editor import open_editor


class App:
    def __init__(self, root):
        self.root = root
        root.title("FaceDesk")
        self.scanner = None
        self.cap = None
        self.job = None
        self.photo = None
        self.last_minute = None
        self.enrolling = False
        self.pending = None
        self.recent = {}
        panels = ttk.Frame(root, padding=8)
        panels.pack(fill="both", expand=True)
        live = ttk.LabelFrame(panels, text="Live camera", padding=6)
        live.pack(side="left", fill="both", expand=True)
        self.preview = ttk.Label(live, text="Camera stopped", anchor="center")
        self.preview.pack(fill="both", expand=True)
        history = ttk.LabelFrame(panels, text="Recent scans", padding=6)
        history.pack(side="left", fill="both")
        self.gallery = ttk.Treeview(history, columns=("details",), height=4,
                                    style="Gallery.Treeview", selectmode="none")
        ttk.Style(root).configure("Gallery.Treeview", rowheight=72)
        self.gallery.heading("#0", text="Photo")
        self.gallery.heading("details", text="Visit")
        self.gallery.column("#0", width=85, stretch=False)
        self.gallery.column("details", width=360)
        scroll = ttk.Scrollbar(history, orient="vertical", command=self.gallery.yview)
        self.gallery.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.gallery.pack(side="left", fill="both", expand=True)
        self.status = tk.StringVar(value="Ready to take attendance.")
        self.banner = tk.Label(root, textvariable=self.status, padx=12, pady=8, anchor="w",
                               font=("Segoe UI", 11, "bold"), wraplength=760)
        self.banner.pack(fill="x", padx=8, pady=4)
        self.status.trace_add("write", self.style_banner)
        self.style_banner()
        controls = ttk.Frame(root, padding=(8, 0))
        controls.pack(fill="x")
        self.camera_button = ttk.Button(controls, text="Start camera", command=self.toggle_camera)
        self.camera_button.pack(side="left")
        ttk.Button(controls, text="Add student", command=self.add_student).pack(side="left", padx=5)
        ttk.Button(controls, text="Subjects", command=self.schedule).pack(side="left")
        records_area = ttk.LabelFrame(root, text="Subject records", padding=8)
        records_area.pack(fill="both", expand=True, padx=8, pady=8)
        selector = ttk.Frame(records_area)
        selector.pack(fill="x")
        ttk.Label(selector, text="Subject").pack(side="left")
        self.filter = ttk.Combobox(selector, state="readonly", width=32)
        self.filter.pack(side="left", padx=8)
        self.filter.bind("<<ComboboxSelected>>", lambda _: self.load_lists())
        self.count = ttk.Label(selector)
        self.count.pack(side="right")
        tabs = ttk.Notebook(records_area)
        tabs.pack(fill="both", expand=True, pady=(8,0))
        self.attendance = self.make_list(tabs, "Attendance", ("ID number", "Name", "Date and time", "Status"))
        self.students = self.make_list(tabs, "Enrolled students", ("ID number", "Name"))
        menu = tk.Menu(root, tearoff=False)
        menu.add_command(label="Edit student", command=self.edit)
        menu.add_command(label="Delete profile", command=self.delete)
        def profile_menu(event):
            row = self.students.identify_row(event.y)
            if row:
                self.students.selection_set(row)
                menu.tk_popup(event.x_root, event.y_root)
        self.students.bind("<Button-3>", profile_menu)
        self.refresh()
        self.sweep_ended()
        root.protocol("WM_DELETE_WINDOW", self.close)

    def style_banner(self, *_):
        warning = self.status.get().startswith("Alert:")
        self.banner.configure(bg="#FFE4D6" if warning else "#E8F1EF",
                              fg="#802809" if warning else "#173C35")

    @staticmethod
    def make_list(tabs, label, columns):
        pane = ttk.Frame(tabs)
        tabs.add(pane, text=label)
        view = ttk.Treeview(pane, columns=columns, show="headings", height=5)
        for column in columns:
            view.heading(column, text=column)
            view.column(column, width=145)
        scroll = ttk.Scrollbar(pane, command=view.yview)
        scroll.pack(side="right", fill="y")
        view.configure(yscrollcommand=scroll.set)
        view.pack(fill="both", expand=True)
        return view

    def sweep_ended(self):
        """Every 30 s: mark Absent anyone unscanned in a class that has ended, so the Excel files get it."""
        try:
            if records.pending_absent(ended=True):
                records.mark_absent(ended=True)
                self.load_lists()
        except OSError as error:
            self.status.set(str(error))
        self.root.after(30000, self.sweep_ended)

    def refresh(self):
        self.users = records.profiles()
        names = records.subject_names()
        self.filter.configure(values=names)
        if self.filter.get() not in names:
            _, active = records.enrollment_choices()
            self.filter.set(active if active in names else (names[0] if names else ""))
        self.load_lists()

    def load_lists(self):
        students, visits = records.subject_view(self.filter.get())
        self.students.delete(*self.students.get_children())
        self.attendance.delete(*self.attendance.get_children())
        for uid, number, name in students:
            self.students.insert("", "end", iid=uid, values=(number, name))
        for number, name, timestamp, status in visits:
            stamp = timestamp.strftime("%Y-%m-%d %H:%M:%S") if isinstance(timestamp, datetime) else timestamp
            self.attendance.insert("", "end", values=(number, name, stamp, status))
        self.count.configure(text=f"{len(students)} enrolled · {len(visits)} attendance records")

    def edit(self):
        uid = self.students.selection()[0]
        number, name = self.students.item(uid, "values")
        name = simpledialog.askstring("Edit student", "Name", initialvalue=name, parent=self.root)
        if name:
            number = simpledialog.askstring("Edit student", "ID number", initialvalue=number, parent=self.root)
            if number:
                records.edit(uid, name, number)
                self.refresh()

    def delete(self):
        uid = self.students.selection()[0]
        if messagebox.askyesno("Delete profile", "Delete this student's profile and all enrollments? Past attendance is kept."):
            records.delete(uid)
            self.refresh()

    def toggle_camera(self):
        if self.cap is None:
            self.start()
        else:
            self.stop()

    def start(self):
        if self.cap is not None:
            return
        try:
            records.retry_files()
            self.cap = cv2.VideoCapture(0)
            if not self.cap.isOpened():
                raise RuntimeError("Camera unavailable. Check Windows camera permission and close other camera apps.")
            ok, frame = self.cap.read()
            if not ok or frame is None:
                raise RuntimeError("Camera opened but no frame arrived. Check the webcam and retry.")
            if self.scanner is None:
                self.scanner = Scanner()
            self.active_uid = None
            self.active_message = ""
            self.active_vector = None
            self.empty_since = None
            self.samples = []
            self.camera_button.configure(text="Stop camera")
            self.tick()
        except Exception as error:
            self.stop()
            messagebox.showerror("Camera", str(error))

    def tick(self):
        self.job = None
        try:
            ok, frame = self.cap.read()
            if not ok:
                raise RuntimeError("Camera stopped sending frames.")
            faces = self.scanner.faces(frame)
            display = frame.copy()
            for face in faces:
                x, y, w, h = face[:4].astype(int)
                cv2.rectangle(display, (x, y), (x+w, y+h), (0, 200, 0), 2)
            self.show_frame(display)
            self.process(frame, faces)
            if self.cap is not None:
                self.job = self.root.after(90, self.tick)
        except Exception as error:
            self.stop()
            messagebox.showerror("Scan paused", str(error))

    def show_frame(self, display):
        self.photo = self.make_photo(display, 480)
        self.preview.configure(image=self.photo)

    @staticmethod
    def make_photo(display, target_width):
        height, width = display.shape[:2]
        view = cv2.resize(display, (target_width, max(1, round(target_width * height / width))))
        rgb = cv2.cvtColor(view, cv2.COLOR_BGR2RGB)
        header = f"P6 {rgb.shape[1]} {rgb.shape[0]} 255\n".encode()
        return tk.PhotoImage(data=header+rgb.tobytes(), format="PPM")

    def record_card(self, uid, name, section, kind, crop):
        photo = self.make_photo(cv2.resize(crop, (64, 64)), 64)
        details = f"{name}  {section}\n{kind} · {datetime.now():%H:%M:%S}"
        item = self.gallery.insert("", 0, image=photo, values=(details,))
        self.recent[item] = photo
        if len(self.recent) > 50:
            oldest = self.gallery.get_children()[-1]
            self.gallery.delete(oldest)
            del self.recent[oldest]
        self.gallery.yview_moveto(0)
        self.active_uid = uid
        self.load_lists()
        self.active_message = f"{name} — {kind}"
        self.status.set(self.active_message)
        if kind.startswith(("Present — ", "Late — ", "Absent — ")):
            self.active_message = f"{name} — Attendance already recorded."

    def schedule(self):
        if self.pending is not None:
            return
        self.stop()
        open_editor(self.root, self.refresh)
        self.refresh()

    def add_student(self):
        if self.pending is not None:
            self.pending.lift()
            return
        if not records.schedule_rows():
            messagebox.showinfo("Add student", "Open Subjects and save a weekly schedule first.")
            self.schedule()
            return
        self.enrolling = True
        self.active_vector = None
        self.active_uid = None
        self.samples = []
        self.status.set("Enrollment: show the student's live face. Stop cancels.")
        if self.cap is None:
            self.start()

    def register_face(self, vector, uid):
        dialog = tk.Toplevel(self.root)
        self.pending = dialog
        dialog.title("Add student / face")
        dialog.transient(self.root)
        dialog.grab_set()
        matched = next((row for row in self.users if row[0] == uid), None)
        courses, current = records.enrollment_choices()
        ttk.Label(dialog, text="Subject").pack(anchor="w", padx=12)
        subject = ttk.Combobox(dialog, values=list(courses), state="readonly", width=38)
        subject.pack(padx=12, pady=4)
        subject.set(current)
        entries = []
        for label, initial in (("ID number", matched[4] if matched else ""),
                               ("Name", matched[1] if matched else "")):
            ttk.Label(dialog, text=label).pack(anchor="w", padx=12)
            entry = ttk.Entry(dialog, width=40)
            entry.insert(0, initial or "")
            entry.pack(padx=12, pady=4)
            entries.append(entry)
        (entries[0] if current else subject).focus_set()

        def dismiss():
            self.pending = None
            self.enrolling = False
            dialog.destroy()
            self.active_message = "Enrollment finished. Step away before scanning for attendance."
            self.status.set(self.active_message)

        def save():
            try:
                if subject.get() not in courses:
                    raise ValueError("Choose a subject before saving.")
                records.enroll(entries[1].get(), entries[0].get(), courses[subject.get()],
                               vector.tolist(), uid)
            except (ValueError, OSError) as error:
                messagebox.showerror("Enrollment", str(error), parent=dialog)
                return
            dismiss()
            self.refresh()

        ttk.Button(dialog, text="Save student", command=save).pack(side="left", padx=12, pady=8)
        ttk.Button(dialog, text="Cancel", command=dismiss).pack(side="right", padx=12, pady=8)
        dialog.protocol("WM_DELETE_WINDOW", dismiss)
        self.status.set("Enrollment: enter the student's details.")

    def process(self, frame, faces):
        if self.pending is not None:
            return
        minute = datetime.now().replace(second=0, microsecond=0)
        if self.last_minute != minute:
            self.active_vector = None
            self.active_uid = None
            self.last_minute = minute
        if not len(faces):
            if self.empty_since is None:
                self.empty_since = monotonic()
            if monotonic() - self.empty_since >= 1:
                self.active_uid = None
                self.active_vector = None
        else:
            self.empty_since = None
        if len(faces) != 1:
            self.samples.clear()
            if len(faces):
                self.status.set("Alert: multiple faces detected. One student at a time.")
            else:
                obj = self.scanner.scan_object(frame)
                if obj:
                    self.status.set(f"Alert: {obj} detected in the scan area. Show one live face.")
                else:
                    self.status.set("Waiting for one live face.")

            return
        self.scanner.next_object_check = 0
        face = faces[0]
        score = self.scanner.live_score(frame, face)
        if not score >= LIVE_MIN:
            self.samples.clear()
            self.status.set(f"Alert: live face not verified ({score:.2f}). Rescan.")
            return
        vector = self.scanner.template(frame, face)
        if self.active_vector is not None and float(np.dot(vector, self.active_vector)) >= MATCH_MIN:
            self.samples.clear()
            self.status.set(self.active_message or "Face already scanned.")
            return
        if self.samples and float(np.dot(self.samples[0], vector)) < MATCH_MIN:
            self.samples.clear()
        self.samples.append(vector)
        if len(self.samples) < 3:
            self.status.set("Checking live face. Hold still.")
            return
        vector = np.mean(self.samples, axis=0)
        vector /= np.linalg.norm(vector)
        self.samples.clear()
        result, uid = identify(vector, self.users)
        if result == "uncertain":
            self.status.set("Alert: identity unclear. Face the camera and rescan.")
            return
        self.active_vector = vector.copy()
        if self.enrolling:
            self.register_face(vector, uid)
            return
        if uid is not None and uid == self.active_uid:
            self.status.set("Visit already recorded.")
            return
        x, y, w, h = face[:4].astype(int)
        crop = frame[max(0,y):min(frame.shape[0],y+h), max(0,x):min(frame.shape[1],x+w)].copy()
        if not crop.size:
            self.active_vector = None
            return
        if result == "new":
            self.active_uid = None
            self.active_message = "Alert: face not recognized. Attendance was not marked."
            self.status.set(self.active_message)
        else:
            name, section, outcome = records.returning(uid)
            if outcome.startswith(("Present — ", "Late — ", "Absent — ")):
                self.record_card(uid, name, section, outcome, crop)
            else:
                self.active_uid = uid
                prefix = "" if outcome.startswith("Attendance already recorded") else "Alert: "
                self.active_message = f"{prefix}{name} — {outcome}"
                self.status.set(self.active_message)

    def stop(self):
        self.enrolling = False
        if self.pending is not None:
            self.pending.destroy()
            self.pending = None
        if self.job is not None:
            self.root.after_cancel(self.job)
            self.job = None
        if self.cap is not None:
            self.cap.release()
            self.cap = None
        self.camera_button.configure(text="Start camera")
        self.preview.configure(image="", text="Camera stopped")
        self.status.set("Camera stopped.")

    def close(self):
        waiting = records.pending_absent()
        if waiting:
            box = tk.Toplevel(self.root)
            box.title("Exit FaceDesk")
            box.transient(self.root)
            ttk.Label(box, wraplength=360, padding=16, text=f"{waiting} enrolled student(s) in the current class time have not checked in. "
                      "Proceeding marks all of them Absent.").pack()
            choice = {}
            def pick(value):
                choice["go"] = value
                box.destroy()
            row = ttk.Frame(box, padding=(16, 0, 16, 16))
            row.pack()
            ttk.Button(row, text="Proceed", command=lambda: pick(True)).pack(side="left", padx=4)
            ttk.Button(row, text="Exit without mark", command=lambda: pick(False)).pack(side="left", padx=4)
            box.protocol("WM_DELETE_WINDOW", lambda: pick(None))
            box.grab_set()
            self.root.wait_window(box)
            if "go" not in choice or choice["go"] is None:
                return  # dialog dismissed: stay open
            if choice["go"]:
                records.mark_absent()
        self.stop()
        self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    root.report_callback_exception = lambda kind, error, trace: messagebox.showerror("Action failed", str(error))
    try:
        with records.exclusive(str(records.BOOK) + ".session"):
            App(root)
            root.mainloop()
    except OSError as error:
        messagebox.showerror("Cannot open FaceDesk", f"Close any other FaceDesk instance and check folder access.\n{error}")
