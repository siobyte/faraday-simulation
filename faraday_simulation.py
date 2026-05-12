#faradays.simulation

import sys
import os
import time
import json
import platform
import datetime
import threading
import subprocess
import numpy as np
import pyvista as pv
try:
    from docx import Document as DocxDocument
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
from pyvistaqt import QtInteractor
from PyQt5 import QtWidgets, QtCore, QtGui

# ─────────────────────────────────────────────
#  RECORDING BACKEND  (auto-detect at import)
# ─────────────────────────────────────────────

RECORD_BACKEND = None   # "opencv" | "ffmpeg" | None
RECORD_WARNING = ""

try:
    import cv2
    RECORD_BACKEND = "opencv"
except ImportError:
    # Try ffmpeg on PATH
    try:
        result = subprocess.run(
            ["ffmpeg", "-version"],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL
        )
        if result.returncode == 0:
            RECORD_BACKEND = "ffmpeg"
    except FileNotFoundError:
        pass

if RECORD_BACKEND is None:
    RECORD_WARNING = (
        "Screen recording is unavailable on this machine.\n\n"
        "To enable it, do ONE of the following:\n"
        "  • pip install opencv-python\n"
        "  • Install ffmpeg and add it to your PATH\n\n"
        "Activity logs will still be saved normally."
    )

# ─────────────────────────────────────────────
#  SESSION FOLDER  (OS auto-detect)
# ─────────────────────────────────────────────

def get_session_folder():
    if platform.system() == "Windows":
        base = "C:/faraday_sessions"
    else:
        base = os.path.expanduser("~/faraday_sessions")
    os.makedirs(base, exist_ok=True)
    return base

# ─────────────────────────────────────────────
#  ACTIVITY LOGGER
# ─────────────────────────────────────────────

class ActivityLogger:
    """
    Writes two files per session:
      _events.json  — compact, deduplicated event log
      _summary.txt  — human-readable plain-English report
    Thread-safe via a single lock.
    """

    def __init__(self, student_name: str, session_folder: str):
        self.student_name  = student_name
        self.session_start = time.time()
        self._lock         = threading.Lock()
        self._events       = []

        # ── tracked state (for deduplication + summary stats) ────────
        self._state = {
            "magnet_x":       0.0,
            "turns_N":        4,
            "field_strength": 15,
            "auto_move":      False,
            "speed":          7,
            "dA_choice":      None,
            "view":           "default",
            "dl_visible":     False,
        }
        self._state_entered_at = time.time()

        # ── summary stats ─────────────────────────────────────────────
        self._slider_move_counts  = {}   # slider_name -> count
        self._button_click_counts = {}   # button_name -> count
        self._view_durations      = {}   # view_name   -> total seconds
        self._dA_choices          = []   # list of "+X"/"-X" with timestamps
        self._last_event_summary  = {}   # last value seen per slider (dedup)

        # ── file paths ────────────────────────────────────────────────
        ts   = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        safe = "".join(c if c.isalnum() or c in "-_" else "_"
                       for c in student_name)
        self._base_path  = os.path.join(session_folder, f"{safe}_{ts}")
        self.log_path    = self._base_path + "_events.json"
        self._summary_path = self._base_path + "_summary.txt"

        self._write_events_file()

    # ── internal helpers ──────────────────────────────────────────────

    def _ts(self) -> float:
        return round(time.time() - self.session_start, 2)

    def _hms(self, seconds: float) -> str:
        """Convert raw seconds to mm:ss string."""
        m, s = divmod(int(seconds), 60)
        return f"{m:02d}:{s:02d}"

    def _abs_time(self, offset_s: float) -> str:
        """Session-start + offset → HH:MM:SS string."""
        t = datetime.datetime.fromtimestamp(self.session_start + offset_s)
        return t.strftime("%H:%M:%S")

    def _write_events_file(self):
        """Rewrite the compact JSON events file."""
        try:
            payload = {
                "student":       self.student_name,
                "session_start": datetime.datetime.fromtimestamp(
                    self.session_start).isoformat(timespec="seconds")
            }
            with open(self.log_path, "w") as f:
                json.dump(payload, f, indent=2)
        except Exception:
            pass
    def _write_summary_file(self, duration_s: float):
        """Write a formatted .docx summary report. Falls back to .txt if python-docx missing."""

        # ── helpers ───────────────────────────────────────────────────
        def safe_str(v):
            return str(v) if v is not None else "not set"

        slider_labels = {
            "magnet_x":       "Magnet position",
            "turns_N":        "Number of turns (N)",
            "field_strength": "Magnetic field strength",
            "speed":          "Auto-move speed",
        }
        button_labels = {
            "auto_move":    "Auto-move (start/stop)",
            "dA_direction": "dA direction chosen",
            "show_dl":      "Show path element (dl)",
            "camera_view":  "Camera view changed",
        }

        if not DOCX_AVAILABLE:
            # ── plain-text fallback ───────────────────────────────────
            self._summary_path = self._base_path + "_summary.txt"
            try:
                lines = [
                    "FARADAY'S LAW SIMULATION — SESSION REPORT",
                    "=" * 60,
                    f"Student      : {self.student_name}",
                    f"Date         : {datetime.datetime.fromtimestamp(self.session_start).strftime('%d %B %Y')}",
                    f"Session start: {datetime.datetime.fromtimestamp(self.session_start).strftime('%H:%M:%S')}",
                    f"Duration     : {self._hms(duration_s)} ({duration_s:.0f} seconds)",
                    f"Platform     : {platform.system()}",
                    "",
                    "INTERACTION SUMMARY",
                    "-" * 40,
                ]
                for k, count in self._slider_move_counts.items():
                    lines.append(f"  {slider_labels.get(k, k)}: {count} times")
                for k, count in self._button_click_counts.items():
                    lines.append(f"  {button_labels.get(k, k)}: {count} times")

                # ── enhanced detail ───────────────────────────────────
                lines.append("")
                lines.append("DETAILED INTERACTION")
                lines.append("-" * 40)

                # Magnet positions
                if hasattr(self, '_magnet_positions') and self._magnet_positions:
                    pos_vals = [p[0] for p in self._magnet_positions]
                    signs    = [p[1] for p in self._magnet_positions]
                    lines.append(f"  Magnet position range : {min(pos_vals):.2f} to {max(pos_vals):.2f}")
                    
                # Origin crossings
                if hasattr(self, '_origin_crossings'):
                    lines.append(f"  Auto-move origin crossings : {self._origin_crossings}")

                # Current at stop
                if hasattr(self, '_current_at_stop') and self._current_at_stop:
                    lines.append(f"  Current readings at stop: {self._current_at_stop}")

                # Field strength
                if hasattr(self, '_field_strength_changes') and self._field_strength_changes:
                    lines.append(f"  Field strength changes : {self._field_strength_changes}")
                else:
                    lines.append(f"  Field strength         : never changed from default")

                # Camera rotation
                if hasattr(self, '_camera_rotation_deg'):
                    lines.append(f"  Camera rotated         : {self._camera_rotation_deg:.1f} degrees total")
                   
                
                with open(self._summary_path, "w") as f:
                    f.write("\n".join(lines))
            except Exception as e:
                print(f"[Logger] txt fallback write error: {e}")
            return

        # ── full .docx report ─────────────────────────────────────────
        self._summary_path = self._base_path + "_summary.docx"
        try:
            doc = DocxDocument()

            # ── title ─────────────────────────────────────────────────
            title = doc.add_heading("Faraday's Law Simulation", level=0)
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            sub = doc.add_heading("Session Report", level=2)
            sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
            doc.add_paragraph()

            # ── session info table ────────────────────────────────────
            doc.add_heading("Session Information", level=1)
            tbl = doc.add_table(rows=6, cols=2)
            tbl.style = "Table Grid"
            info_rows = [
                ("Student",        self.student_name),
                ("Date",           datetime.datetime.fromtimestamp(
                                       self.session_start).strftime("%d %B %Y")),
                ("Session Start",  datetime.datetime.fromtimestamp(
                                       self.session_start).strftime("%H:%M:%S")),
                ("Duration",       f"{self._hms(duration_s)}  ({duration_s:.0f} seconds)"),
                ("Platform",       platform.system()),
                ("Total Events",   str(len(self._events))),
            ]
            for i, (label, value) in enumerate(info_rows):
                row = tbl.rows[i]
                cell_label = row.cells[0]
                cell_value = row.cells[1]
                cell_label.text = label
                cell_value.text = value
                # Bold the label column
                for run in cell_label.paragraphs[0].runs:
                    run.bold = True
            doc.add_paragraph()

            # ── sliders ───────────────────────────────────────────────
            doc.add_heading("Slider Interactions", level=1)
            if self._slider_move_counts:
                tbl2 = doc.add_table(rows=1 + len(self._slider_move_counts), cols=2)
                tbl2.style = "Table Grid"
                hdr = tbl2.rows[0]
                hdr.cells[0].text = "Slider"
                hdr.cells[1].text = "Times Adjusted"
                for run in hdr.cells[0].paragraphs[0].runs:
                    run.bold = True
                for run in hdr.cells[1].paragraphs[0].runs:
                    run.bold = True
                for i, (k, count) in enumerate(self._slider_move_counts.items(), start=1):
                    tbl2.rows[i].cells[0].text = slider_labels.get(k, k)
                    tbl2.rows[i].cells[1].text = str(count)
            else:
                doc.add_paragraph("No sliders were adjusted this session.")
            doc.add_paragraph()

            # ── buttons ───────────────────────────────────────────────
            doc.add_heading("Button Interactions", level=1)
            if self._button_click_counts:
                tbl3 = doc.add_table(rows=1 + len(self._button_click_counts), cols=2)
                tbl3.style = "Table Grid"
                hdr3 = tbl3.rows[0]
                hdr3.cells[0].text = "Button"
                hdr3.cells[1].text = "Times Clicked"
                for run in hdr3.cells[0].paragraphs[0].runs:
                    run.bold = True
                for run in hdr3.cells[1].paragraphs[0].runs:
                    run.bold = True
                for i, (k, count) in enumerate(self._button_click_counts.items(), start=1):
                    tbl3.rows[i].cells[0].text = button_labels.get(k, k)
                    tbl3.rows[i].cells[1].text = str(count)
            else:
                doc.add_paragraph("No buttons were clicked this session.")
            doc.add_paragraph()

            # ── dA choices ────────────────────────────────────────────
            doc.add_heading("dA Direction Choices", level=1)
            if self._dA_choices:
                tbl4 = doc.add_table(rows=1 + len(self._dA_choices), cols=3)
                tbl4.style = "Table Grid"
                for txt, cell in zip(
                    ["Clock Time", "Direction", "Time Held (s)"],
                    tbl4.rows[0].cells
                ):
                    cell.text = txt
                    for run in cell.paragraphs[0].runs:
                        run.bold = True
                for i, entry in enumerate(self._dA_choices, start=1):
                    tbl4.rows[i].cells[0].text = entry["clock"]
                    tbl4.rows[i].cells[1].text = entry["value"]
                    tbl4.rows[i].cells[2].text = (
                        f"{entry['dwell_s']:.1f}" if entry["dwell_s"] else "—"
                    )
            else:
                doc.add_paragraph("Student did not choose a dA direction.")
            doc.add_paragraph()

            # ── camera views ──────────────────────────────────────────
            doc.add_heading("Camera Views Used", level=1)
            if self._view_durations:
                tbl5 = doc.add_table(rows=1 + len(self._view_durations), cols=2)
                tbl5.style = "Table Grid"
                tbl5.rows[0].cells[0].text = "View"
                tbl5.rows[0].cells[1].text = "Time Spent (s)"
                for run in tbl5.rows[0].cells[0].paragraphs[0].runs:
                    run.bold = True
                for run in tbl5.rows[0].cells[1].paragraphs[0].runs:
                    run.bold = True
                for i, (view, secs) in enumerate(self._view_durations.items(), start=1):
                    tbl5.rows[i].cells[0].text = view
                    tbl5.rows[i].cells[1].text = f"{secs:.1f}"
            else:
                doc.add_paragraph("No camera views were changed.")
            doc.add_paragraph()

            # ── final state ───────────────────────────────────────────
            doc.add_heading("Final Simulation State", level=1)
            s = self._state
            state_rows = [
                ("Magnet position",   safe_str(s["magnet_x"])),
                ("Turns N",           safe_str(s["turns_N"])),
                ("Field strength",    safe_str(s["field_strength"])),
                ("Auto-move on",      safe_str(s["auto_move"])),
                ("Auto-move speed",   safe_str(s["speed"])),
                ("dA choice",         safe_str(s["dA_choice"])),
                ("dl arrows shown",   safe_str(s["dl_visible"])),
                ("Last camera view",  safe_str(s["view"])),
            ]
            tbl6 = doc.add_table(rows=len(state_rows), cols=2)
            tbl6.style = "Table Grid"
            for i, (label, value) in enumerate(state_rows):
                tbl6.rows[i].cells[0].text = label
                tbl6.rows[i].cells[1].text = value
                for run in tbl6.rows[i].cells[0].paragraphs[0].runs:
                    run.bold = True
            doc.add_paragraph()

            # ── event timeline ────────────────────────────────────────
            doc.add_heading("Event Timeline", level=1)
            doc.add_paragraph(
                "Magnet position slider moves are omitted for readability. "
                "Consecutive identical events are condensed."
            )
            tbl7 = doc.add_table(rows=1, cols=3)
            tbl7.style = "Table Grid"
            for txt, cell in zip(
                ["Time", "Event", "Value"],
                tbl7.rows[0].cells
            ):
                cell.text = txt
                for run in cell.paragraphs[0].runs:
                    run.bold = True

            last_type = None
            for ev in self._events:
                etype = ev["event"]
                if etype == "slider_move" and ev.get("data", {}).get(
                        "slider") == "magnet_x":
                    continue
                if etype in {"slider_move"} and etype == last_type:
                    continue
                clock = self._abs_time(ev["t"])
                label = etype.replace("state_change:", "changed → ")
                data  = ev.get("data", "")
                if isinstance(data, dict):
                    data = data.get("value", data.get("to", str(data)))
                row = tbl7.add_row()
                row.cells[0].text = clock
                row.cells[1].text = label
                row.cells[2].text = str(data)
                last_type = etype

            doc.add_paragraph()
            doc.add_paragraph("— End of Report —").alignment = \
                WD_ALIGN_PARAGRAPH.CENTER

            doc.save(self._summary_path)

        except Exception as e:
            # Surface the error visibly — never silently fail
            err_path = self._base_path + "_summary_ERROR.txt"
            try:
                with open(err_path, "w") as f:
                    import traceback
                    f.write(f"Summary write failed:\n{traceback.format_exc()}")
            except Exception:
                pass
            print(f"[Logger] docx summary error: {e}")

    # ── public API ────────────────────────────────────────────────────

    def log(self, event: str, data=None):
        """Log a named event. Deduplicates consecutive identical slider moves."""
        # Deduplicate rapid slider spam — only log if value changed
        if event == "slider_move" and isinstance(data, dict):
            key = data.get("slider", "")
            val = data.get("value")
            if self._last_event_summary.get(key) == val:
                return                              # same value, skip
            self._last_event_summary[key] = val
            self._slider_move_counts[key] = \
                self._slider_move_counts.get(key, 0) + 1

        if event == "button_click" and isinstance(data, dict):
            key = data.get("button", "")
            self._button_click_counts[key] = \
                self._button_click_counts.get(key, 0) + 1

            # Track dA choices with clock time
            if key == "dA_direction" and data.get("value") in ("+X", "-X"):
                self._dA_choices.append({
                    "clock":   self._abs_time(self._ts()),
                    "value":   data["value"],
                    "dwell_s": None,
                })

        entry = {"t": self._ts(), "event": event}
        if data is not None:
            entry["data"] = data
        with self._lock:
            self._events.append(entry)
            self._write_events_file()

    def log_state_change(self, key: str, new_value):
        """Log a state change with dwell time. Skips if value unchanged."""
        now   = time.time()
        dwell = round(now - self._state_entered_at, 2)

        with self._lock:
            old_value = self._state.get(key)
            if old_value == new_value:
                return                              # no actual change, skip

            self._state[key]       = new_value
            self._state_entered_at = now

            # Track view durations
            if key == "view":
                self._view_durations[str(old_value)] = \
                    self._view_durations.get(str(old_value), 0) + dwell

            # Update dA dwell time retroactively
            if key == "dA_choice" and self._dA_choices:
                self._dA_choices[-1]["dwell_s"] = dwell

            self._events.append({
                "t":     self._ts(),
                "event": f"state_change:{key}",
                "data":  {
                    "from":    old_value,
                    "to":      new_value,
                    "dwell_s": dwell,
                }
                # full_state removed — too bloated
            })
            self._write_events_file()

    def log_session_end(self):
        duration = round(time.time() - self.session_start, 2)
        self.log("session_end", {"duration_s": duration})
        with self._lock:
            try:
                with open(self.log_path, "r") as f:
                    data = json.load(f)
                data["session_end"]      = datetime.datetime.now().isoformat(
                    timespec="seconds")
                data["duration_seconds"] = duration
                data["total_events"]     = len(self._events)
                data["events"]           = self._events
                with open(self.log_path, "w") as f:
                    json.dump(data, f, indent=2)
            except Exception:
                pass
        self._write_summary_file(duration)

    def get_log_path(self) -> str:
        return self.log_path

    def get_summary_path(self) -> str:
        return self._summary_path


# ─────────────────────────────────────────────
#  SCREEN RECORDER
# ─────────────────────────────────────────────

class ScreenRecorder:
    """
    Records the primary screen at ~10 fps and saves to MP4.
    Uses opencv if available, falls back to ffmpeg, else no-ops.
    Runs in a background thread so the UI stays responsive.
    """

    FPS          = 24
    FFMPEG_FPS   = 24

    def __init__(self, output_path: str):
        self.output_path  = output_path
        self._stop_event  = threading.Event()
        self._thread      = None
        self._started     = False

    # ── opencv path ───────────────────────────────────────────────────

    def _record_opencv(self):
        try:
            import cv2
            from PIL import ImageGrab          # pip install pillow
            screen = ImageGrab.grab()
            w, h   = screen.size
            fourcc = cv2.VideoWriter_fourcc(*"mp4v")
            writer = cv2.VideoWriter(self.output_path, fourcc, self.FPS, (w, h))
            interval = 1.0 / self.FPS
            while not self._stop_event.is_set():
                t0     = time.time()
                frame  = ImageGrab.grab()
                frame  = cv2.cvtColor(np.array(frame), cv2.COLOR_RGB2BGR)
                writer.write(frame)
                elapsed = time.time() - t0
                time.sleep(max(0, interval - elapsed))
            writer.release()
        except Exception as e:
            print(f"[Recorder] opencv error: {e}")

    # ── ffmpeg path ───────────────────────────────────────────────────

    def _record_ffmpeg(self):
        """
        Uses ffmpeg's screen capture.
        Input device varies by OS:
          Windows  → gdigrab
          macOS    → avfoundation
          Linux    → x11grab
        """
        system = platform.system()
        if system == "Windows":
            input_args = ["-f", "gdigrab", "-framerate", str(self.FFMPEG_FPS),
                          "-i", "desktop"]
        elif system == "Darwin":
            input_args = ["-f", "avfoundation", "-framerate", str(self.FFMPEG_FPS),
                          "-i", "1:none"]
        else:
            display = os.environ.get("DISPLAY", ":0")
            input_args = ["-f", "x11grab", "-framerate", str(self.FFMPEG_FPS),
                          "-i", display]

        cmd = (
            ["ffmpeg", "-y"]
            + input_args
            + ["-vcodec", "libx264", "-preset", "ultrafast",
               "-pix_fmt", "yuv420p", self.output_path]
        )
        try:
            self._ffmpeg_proc = subprocess.Popen(
                cmd,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL
            )
            self._stop_event.wait()          # block until stop() is called
            self._ffmpeg_proc.terminate()
            self._ffmpeg_proc.wait(timeout=5)
        except Exception as e:
            print(f"[Recorder] ffmpeg error: {e}")

    # ── public API ────────────────────────────────────────────────────

    def start(self):
        if RECORD_BACKEND is None or self._started:
            return
        self._started    = True
        self._stop_event = threading.Event()
        if RECORD_BACKEND == "opencv":
            self._thread = threading.Thread(
                target=self._record_opencv, daemon=True)
        else:
            self._thread = threading.Thread(
                target=self._record_ffmpeg, daemon=True)
        self._thread.start()

    def stop(self):
        if not self._started:
            return
        self._stop_event.set()
        if self._thread:
            self._thread.join(timeout=8)
        self._started = False


# ─────────────────────────────────────────────
#  STARTUP DIALOG  (student name)
# ─────────────────────────────────────────────

class StartupDialog(QtWidgets.QDialog):
    """
    Simple name-entry dialog shown before the simulation opens.
    Blocks until the student enters a non-empty name and clicks OK.
    """

    def __init__(self):
        super().__init__()
        self.setWindowTitle("Faraday's Law Simulation")
        self.setFixedSize(400, 180)
        self.student_name = ""

        layout = QtWidgets.QVBoxLayout(self)
        layout.setSpacing(12)
        layout.setContentsMargins(24, 24, 24, 24)

        layout.addWidget(QtWidgets.QLabel(
            "<b>Please enter your name below</b>"
        ))
        layout.addWidget(QtWidgets.QLabel(
            "(Your session activity will be recorded)"
        ))

        self.name_input = QtWidgets.QLineEdit()
        self.name_input.setPlaceholderText("e.g Saurabhee Huli")
        self.name_input.setMinimumHeight(32)
        layout.addWidget(self.name_input)

        btn = QtWidgets.QPushButton("Start Simulation")
        btn.setMinimumHeight(36)
        btn.clicked.connect(self._on_ok)
        layout.addWidget(btn)

        self.name_input.returnPressed.connect(self._on_ok)

    def _on_ok(self):
        name = self.name_input.text().strip()
        if not name:
            QtWidgets.QMessageBox.warning(
                self, "Name required",
                "Please enter your name to continue."
            )
            return
        self.student_name = name
        self.accept()


# ─────────────────────────────────────────────
#  PHYSICS
# ─────────────────────────────────────────────

MU0 = 4 * np.pi * 1e-7

def magnetic_flux(x, R, L, N, m):
    t1 = x / np.sqrt(x**2 + R**2)
    t2 = (L - x) / np.sqrt((L - x)**2 + R**2)
    return (MU0 * N * m) / (2 * max(L, 1e-3)) * (t1 + t2)

def dflux_dx(x, R, L, N, m):
    t1 = R**2 / (x**2 + R**2)**1.5
    t2 = R**2 / ((L - x)**2 + R**2)**1.5
    return (MU0 * N * m) / (2 * max(L, 1e-3)) * (t1 - t2)


# ─────────────────────────────────────────────
#  GEOMETRY  (unchanged from .13)
# ─────────────────────────────────────────────

def dipole_B(points):
    r    = points
    rmag = np.linalg.norm(r, axis=1).reshape(-1, 1) + 1e-12
    rhat = r / rmag
    m    = np.array([1.0, 0.0, 0.0])
    mdotr = np.sum(rhat * m, axis=1).reshape(-1, 1)
    return (3 * mdotr * rhat - m) / (rmag**3)

def get_field_lines(n_lines=12):
    seeds  = []
    n      = max(4, int(n_lines))
    angles = np.linspace(0, 2*np.pi, n, endpoint=False)
    radii  = np.linspace(0.15, 0.25, 4)
    for r in radii:
        for th in angles:
            y = r * np.cos(th)
            z = r * np.sin(th)
            seeds.append([+0.5,y,z])
            seeds.append([-0.5,y,z])
    grid        = pv.ImageData(dimensions=(30,30,30),
                               spacing=(0.4,0.4,0.4),
                               origin=(-6,-6,-6))
    grid["B"]   = dipole_B(grid.points)
    return grid.streamlines_from_source(
        pv.PolyData(np.array(seeds)), vectors="B",
        max_time=20, initial_step_length=0.2,
        integration_direction="both"
    )

def make_triangle_glyph():
    pts = np.array([
        [ 0.5,  0.0,   0.0],
        [-0.5,  0.433, 0.0],
        [-0.5, -0.433, 0.0],
    ], dtype=np.float32)
    tri       = pv.PolyData()
    tri.points = pts
    tri.faces  = np.array([3, 0, 1, 2])
    return tri

def add_arrows(lines, scale=0.1):
    if lines.n_points == 0:
        return pv.PolyData()
    lines["tangent"] = np.gradient(lines.points, axis=0)
    norms = np.linalg.norm(lines["tangent"], axis=1, keepdims=True) + 1e-12
    lines["tangent"] /= norms
    return lines.glyph(orient="tangent", scale=False, factor=scale,
                       geom=make_triangle_glyph(), tolerance=0.1)

def make_label_on_cylinder(letter, pole_x, R=0.3):
    txt = pv.Text3D(letter, depth=0.01)
    c   = txt.center
    txt.translate([-c[0], -c[1], -c[2]], inplace=True)
    txt.scale([0.2, 0.2, 0.1], inplace=True)
    txt.rotate_x(-90, inplace=True)
    txt.translate([pole_x, R, 0.15], inplace=True)
    return txt

def make_magnet():
    pole_height = 0.5
    total_half  = 2.0
    mid_start   = -total_half + pole_height
    mid_end     =  total_half - pole_height
    mid_center  = (mid_start + mid_end) / 2
    mid_height  = mid_end - mid_start
    north_cyl   = pv.Cylinder(center=( total_half - pole_height/2, 0, 0),
                               direction=(1,0,0), radius=0.3, height=pole_height)
    south_cyl   = pv.Cylinder(center=(-total_half + pole_height/2, 0, 0),
                               direction=(1,0,0), radius=0.3, height=pole_height)
    middle_cyl  = pv.Cylinder(center=(mid_center, 0, 0),
                               direction=(1,0,0), radius=0.3, height=mid_height)
    return north_cyl, south_cyl, middle_cyl

def dA_arrow(sign=1):
    pd      = pv.PolyData([[0, 0, 0]])
    pd["v"] = [[sign * 5.0, 0, 0]]
    return pd.glyph(orient="v", scale=False, factor=1.5)

def dl_arrow(R, sign=1):
    pd      = pv.PolyData([[0, R, 0]])
    pd["v"] = [[0, 0, sign * 6.0]]
    return pd.glyph(orient="v", scale=False, factor=1.5)

def dl_arrow2(R, sign=1):
    pd      = pv.PolyData([[0, 0, R]])
    pd["v"] = [[0, -sign * 6.0, 0]]
    return pd.glyph(orient="v", scale=False, factor=1.5)

def dl_arrow3(R, sign=1):
    pd      = pv.PolyData([[0, -R, 0]])
    pd["v"] = [[0, 0, -sign * 6.0]]
    return pd.glyph(orient="v", scale=False, factor=1.5)

def dl_arrow4(R, sign=1):
    pd      = pv.PolyData([[0, 0, -R]])
    pd["v"] = [[0, sign * 6.0, 0]]
    return pd.glyph(orient="v", scale=False, factor=1.5)

def generate_circuit_path(R=1.8, length=0.4, turns=5, pts_per_turn=100):
    total_pts  = int(turns * pts_per_turn)
    t          = np.linspace(0, 2*np.pi*turns, total_pts)
    x_helix    = np.linspace(-length/2, length/2, total_pts)
    y_helix    = R * np.cos(t)
    z_helix    = R * np.sin(t)
    helix_pts  = np.column_stack((x_helix, y_helix, z_helix))

    start_pt       = helix_pts[0]
    end_pt         = helix_pts[-1]
    y_ammeter      = R + 5.0
    corner_rt      = np.array([ length/2 + 1.0,  R,         0])
    corner_rb      = np.array([ length/2 + 1.0,  y_ammeter, 0])
    corner_lt      = np.array([-length/2 - 1.0,  R,         0])
    corner_lb      = np.array([-length/2 - 1.0,  y_ammeter, 0])
    ammeter_left   = np.array([-length/2 - 1.0,  y_ammeter, 0])

    def _seg(p1, p2, n): return np.linspace(p1, p2, n)

    return np.vstack((
        helix_pts,
        _seg(end_pt,       corner_rt,   10),
        _seg(corner_rt,    corner_rb,   20),
        _seg(corner_rb,    ammeter_left,40),
        _seg(ammeter_left, corner_lb,    5),
        _seg(corner_lb,    corner_lt,   20),
        _seg(corner_lt,    start_pt,    10),
    )).astype(np.float32)

def make_coil_mesh(path, thickness=0.04):
    return pv.Spline(path, len(path)).tube(radius=thickness)

def make_ring_mesh(path, current_idx, length_pts=20, thickness=0.1):
    total     = len(path)
    start_idx = int(current_idx)
    indices   = [(start_idx + i) % total for i in range(length_pts)]
    return pv.Spline(path[indices], length_pts).tube(radius=thickness)

def make_direction_tip(path, tip_idx, length_pts=15, reverse=False):
    total     = len(path)
    start_idx = int(tip_idx)
    p0 = path[(start_idx - length_pts // 2) % total]
    p1 = path[(start_idx + length_pts // 2) % total]
    tangent   = (p1 - p0).astype(float)
    norm      = np.linalg.norm(tangent)
    tangent   = tangent / norm if norm > 1e-10 else np.array([1.0, 0.0, 0.0])
    if reverse:
        tangent = -tangent
    return pv.Arrow(start=path[start_idx].astype(float), direction=tangent,
                    tip_length=0.4, tip_radius=0.17, shaft_radius=0.08, scale=1.0)

def find_nearest_path_index(path, target_point):
    dists = np.linalg.norm(path - np.array(target_point), axis=1)
    return int(np.argmin(dists))

def make_ammeter_case(R=1.8):
    return pv.Cube(center=(0, R+5.0, 0), x_length=1.4,
                   y_length=1.0, z_length=1.0)

def make_ammeter_face(R=1.8):
    return pv.Plane(center=(0, R+5.0, 0.51), i_size=1.2,
                    j_size=0.8, direction=(0, 0, 1))

def make_gaussian_disc(R=1.8, resolution=60):
    return pv.Disc(center=(0,0,0), inner=0, outer=R*0.98,
                   normal=(1,0,0), r_res=8, c_res=resolution)

def count_field_lines_through_disc(field_lines_mesh, magnet_x,
                                   coil_x=0.0, R=1.8, x_tol=0.15):
    if field_lines_mesh is None or field_lines_mesh.n_points < 2:
        return 0
    pts       = field_lines_mesh.points.copy()
    pts[:,0] += magnet_x
    x_world   = pts[:,0] - coil_x
    yz_r2     = pts[:,1]**2 + pts[:,2]**2
    candidates = pts[(np.abs(x_world) < x_tol) & (yz_r2 < R**2)]
    if len(candidates) == 0:
        return 0
    merge_r = R * 0.3
    used    = np.zeros(len(candidates), dtype=bool)
    count   = 0
    for i in range(len(candidates)):
        if used[i]:
            continue
        count += 1
        dists  = np.sum((candidates[:,1:] - candidates[i,1:])**2, axis=1)
        used  |= dists < merge_r**2
    return count

def compute_tip_indices_for_every3rd_loop(coil_path, N, pts_per_turn, R):
    n_helix   = int(N * pts_per_turn)
    helix_pts = coil_path[:n_helix]
    x_start   = float(helix_pts[0,  0])
    x_end     = float(helix_pts[-1, 0])
    tip_indices = []
    for loop_num in range(3, N + 1, 3):
        frac      = loop_num / N
        x_at_loop = x_start + frac * (x_end - x_start)
        target    = np.array([x_at_loop, R, R])
        idx       = find_nearest_path_index(helix_pts, target)
        tip_indices.append(idx)
    return tip_indices


# ─────────────────────────────────────────────
#  MAIN APPLICATION
# ─────────────────────────────────────────────

class InductionApp(QtWidgets.QMainWindow):

    def __init__(self, student_name: str, session_folder: str):
        super().__init__()
        self.setWindowTitle(
            f"Faraday's Law Simulation  —  {student_name}"
        )

        # ── logging + recording ───────────────────────────────────────
        self.logger   = ActivityLogger(student_name, session_folder)
        self.recorder = ScreenRecorder(
            os.path.join(
                session_folder,
                os.path.splitext(
                    os.path.basename(self.logger.get_log_path())
                )[0] + ".mp4"
            )
        )
        self.logger.log("session_start", {
            "student":        student_name,
            "record_backend": RECORD_BACKEND or "none",
        })

        # ── physics state ─────────────────────────────────────────────
        self.R           = 1.8
        self.N           = 4
        self.L           = 0.125 * self.N
        self.m           = 2.0
        self.Rload       = 1.0
        self.pts_per_turn = 200

        self.x             = 0
        self.prev_x        = self.x
        self.dA_sign       = +1
        self.target_I      = 0.0
        self.smoothed_I    = 0.0
        self.last_move_time   = time.time()
        self._last_frame_time = time.time()
        self.n_field_lines    = 15
        self.is_auto_playing  = False
        self.auto_velocity    = 7
        self.auto_direction   = 1
        self.auto_x           = -12.0
        self._v_sign = 0

        self.vectors_visible  = False
        self.dl_visible       = False
        self._field_lines_mesh = None
        self._magnet_x         = 0.0

        self.coil_path    = generate_circuit_path(
            self.R, self.L, self.N, self.pts_per_turn)
        self.ring_pos     = -15
        self.ring_len     = len(self.coil_path)
        self.ammeter_y_pos     = self.R + 5.0
        self.ammeter_text_actor = None
        self._flux_update_counter = 0

         # ── frame counter ─────────────────────────────────────────────
        self._frame_count     = 0
        self._total_frames    = 0 
        self._fps_last_time   = time.time()
        self._fps_display     = 24
        self._fps_actor       = None

        self.tip_speed      = 0.018
        self.dir_tip_actors = []
        self.tip_indices    = compute_tip_indices_for_every3rd_loop(
            self.coil_path, self.N, self.pts_per_turn, self.R)

        # ── UI ────────────────────────────────────────────────────────
        central = QtWidgets.QWidget()
        self.setCentralWidget(central)
        layout  = QtWidgets.QHBoxLayout(central)

        self.plotter = QtInteractor(self)
        layout.addWidget(self.plotter, 4)

        panel = QtWidgets.QVBoxLayout()
        layout.addLayout(panel, 1)

        # ── status bar (shows log path) ───────────────────────────────
        self.statusBar().showMessage(
            f"Logging to: {self.logger.get_log_path()}"
        )

        # ── recording indicator ───────────────────────────────────────
        rec_row = QtWidgets.QHBoxLayout()
        self._rec_dot = QtWidgets.QLabel("●")
        self._rec_dot.setStyleSheet("color: red; font-size: 16px;")
        self._rec_lbl = QtWidgets.QLabel(
            "Recording" if RECORD_BACKEND else "Recording unavailable"
        )
        self._rec_lbl.setStyleSheet(
            "color: red;" if RECORD_BACKEND else "color: gray;"
        )
        rec_row.addWidget(self._rec_dot)
        rec_row.addWidget(self._rec_lbl)
        rec_row.addStretch()
        panel.addLayout(rec_row)

        if RECORD_WARNING:
            warn_btn = QtWidgets.QPushButton("⚠ Recording setup info")
            warn_btn.setStyleSheet("color: orange;")
            warn_btn.clicked.connect(self._show_record_warning)
            panel.addWidget(warn_btn)

       

        # ── red close button (taskbar-style square) at top-right ─────────
        top_row = QtWidgets.QHBoxLayout()
        top_row.addStretch()                        # pushes button to the right

        close_btn = QtWidgets.QPushButton("✕")
        close_btn.setFixedSize(45, 45)              # standard taskbar close size
        close_btn.setStyleSheet("""QPushButton {background-color: #d32f2f;  color: white;font-size: 20px;font-weight: bold;border: none;
        border-radius: 0px;
        }
        QPushButton:hover {background-color: #b71c1c;  }
        QPushButton:pressed { background-color: #7f0000;  }""")
        close_btn.clicked.connect(self.close)
        top_row.addWidget(close_btn)
        panel.addLayout(top_row)

        panel.addWidget(QtWidgets.QLabel("<b>System Controls</b>"))

        # Sliders
        self.slider_x, self.lbl_x = self._create_slider(
            panel, "Magnet Position x", -1200, 1200, -1200, 200)
        self.slider_x.valueChanged.connect(self.update_physics)

        self.slider_N, self.lbl_N = self._create_slider(
            panel, "Number of Turns N", 1, 20, self.N, 1)
        self.slider_N.valueChanged.connect(self.update_turns)

        self.slider_lines, self.lbl_lines = self._create_slider(
            panel, "Magnetic Strength", 4, 40, self.n_field_lines, 4)
        self.slider_lines.valueChanged.connect(self.update_field_density)

        panel.addSpacing(15)
        panel.addWidget(QtWidgets.QLabel("<b>Auto-Move Control</b>"))

        self.btn_play = QtWidgets.QPushButton("Start Auto-Move")
        self.btn_play.setCheckable(True)
        self.btn_play.clicked.connect(self.toggle_auto_move)
        panel.addWidget(self.btn_play)

        self.slider_velocity, self.lbl_vel = self._create_slider(
            panel, "Speed", 1, 50, self.auto_velocity, 5)
        self.slider_velocity.valueChanged.connect(self.update_velocity)

        panel.addSpacing(15)
        panel.addWidget(QtWidgets.QLabel("<b>Camera Perspectives</b>"))
        view_layout = QtWidgets.QHBoxLayout()
        self.chk_view_xy  = QtWidgets.QCheckBox("X-Y")
        self.chk_view_yz  = QtWidgets.QCheckBox("Y-Z")
        self.chk_view_zx  = QtWidgets.QCheckBox("Z-X")
        self.view_group   = QtWidgets.QButtonGroup(self)
        for chk in (self.chk_view_xy, self.chk_view_yz, self.chk_view_zx):
            self.view_group.addButton(chk)
            view_layout.addWidget(chk)
        self.view_group.setExclusive(True)
        self.chk_view_xy.clicked.connect(lambda: self.set_view('xy'))
        self.chk_view_yz.clicked.connect(lambda: self.set_view('yz'))
        self.chk_view_zx.clicked.connect(lambda: self.set_view('zx'))
        panel.addLayout(view_layout)

        panel.addSpacing(15)
        panel.addWidget(QtWidgets.QLabel("<b>Choose dA :</b>"))
        da_btn_layout     = QtWidgets.QHBoxLayout()
        self.btn_dA_opt1  = QtWidgets.QPushButton("+X direction")
        self.btn_dA_opt1.setCheckable(True)
        self.btn_dA_opt1.setToolTip("dA points in +X; dl follows right-hand rule")
        self.btn_dA_opt1.clicked.connect(self.choose_dA_option1)
        self.btn_dA_opt2  = QtWidgets.QPushButton("-X direction")
        self.btn_dA_opt2.setCheckable(True)
        self.btn_dA_opt2.setToolTip("dA points in -X; dl reverses accordingly")
        self.btn_dA_opt2.clicked.connect(self.choose_dA_option2)
        self.dA_btn_group = QtWidgets.QButtonGroup(self)
        self.dA_btn_group.addButton(self.btn_dA_opt1)
        self.dA_btn_group.addButton(self.btn_dA_opt2)
        self.dA_btn_group.setExclusive(False)
        da_btn_layout.addWidget(self.btn_dA_opt1)
        da_btn_layout.addWidget(self.btn_dA_opt2)
        panel.addLayout(da_btn_layout)

        self.chk_show_dl = QtWidgets.QCheckBox("Show Path Element (dl)")
        self.chk_show_dl.setVisible(False)
        self.chk_show_dl.setChecked(False)
        self.chk_show_dl.toggled.connect(self.update_dl_visibility)
        panel.addWidget(self.chk_show_dl)

        self.btn_show_direction = QtWidgets.QPushButton("Direction")
        self.btn_show_direction.setCheckable(True)
        self.btn_show_direction.setChecked(False)
        self.btn_show_direction.setVisible(False)   # hidden until dA is chosen
        self.btn_show_direction.setToolTip(
        "Show direction of Φ and dΦ/dt based on your dA choice")
        self.btn_show_direction.clicked.connect(self.update_direction_display)
        panel.addWidget(self.btn_show_direction)

        # Direction readout labels
        dir_layout = QtWidgets.QVBoxLayout()
        self.lbl_flux_dir   = QtWidgets.QLabel("")
        self.lbl_dflux_dir  = QtWidgets.QLabel("")
        for lbl in (self.lbl_flux_dir, self.lbl_dflux_dir):
         lbl.setStyleSheet(
         "font-size: 20px; font-weight: bold; color: #1a7abf;"
         "border: 1px solid #aac4de; border-radius: 4px;"
         "padding: 2px 8px; min-width: 80px;")
         lbl.setAlignment(QtCore.Qt.AlignCenter)
         lbl.setVisible(False)
        dir_layout.addWidget(self.lbl_flux_dir)
        dir_layout.addWidget(self.lbl_dflux_dir)
        panel.addLayout(dir_layout)

        panel.addSpacing(15)
        panel.addWidget(QtWidgets.QLabel("<b>Show Flux: </b>"))
        fl_count_layout = QtWidgets.QHBoxLayout()
        fl_count_layout.addWidget(
            QtWidgets.QLabel("No. of MF lines through loop:"))
        self.lbl_flux_count = QtWidgets.QLabel("0")
        self.lbl_flux_count.setStyleSheet(
            "font-size: 25px; font-weight: bold; color: #1a7abf;"
            "border: 1px solid #aac4de; border-radius: 4px; padding: 2px 8px;"
        )
        fl_count_layout.addWidget(self.lbl_flux_count)
        panel.addLayout(fl_count_layout)

        panel.addStretch()
        lbl_disc = QtWidgets.QLabel("All units in this simulation are arbitrary")
        lbl_disc.setAlignment(QtCore.Qt.AlignCenter)
        lbl_disc.setStyleSheet(
            "color: gray; font-style: italic; font-size: 15px; margin-top: 15px;"
        )
        panel.addWidget(lbl_disc)

        # ── timer + scene ─────────────────────────────────────────────
        self.timer = QtCore.QTimer()
        self.timer.timeout.connect(self.animate_loop)
        self.timer.start(42)
        self._build_scene()

        # ── start recording AFTER window is built ─────────────────────
        self.recorder.start()

        # ── blink timer for recording dot ─────────────────────────────
        if RECORD_BACKEND:
            self._blink_state = True
            self._blink_timer = QtCore.QTimer()
            self._blink_timer.timeout.connect(self._blink_rec_dot)
            self._blink_timer.start(800)

    # ── recording indicator blink ─────────────────────────────────────

    def _blink_rec_dot(self):
        self._blink_state = not self._blink_state
        self._rec_dot.setStyleSheet(
            f"color: {'red' if self._blink_state else 'transparent'};"
            " font-size: 16px;"
        )

    def _show_record_warning(self):
        QtWidgets.QMessageBox.information(
            self, "Screen Recording Setup", RECORD_WARNING)

    # ── close event: stop recording, finalise log ─────────────────────

    def closeEvent(self, event):
        self.timer.stop()
        self.recorder.stop()
        self.logger.log_session_end()

        folder = os.path.dirname(self.logger.get_log_path())
        QtWidgets.QMessageBox.information(
            self, "Session Saved",
            f"Your session has been saved to:\n{folder}\n\n"
            f"Summary : {os.path.basename(self.logger.get_summary_path())}\n"
            + (f"Video   : {os.path.basename(self.recorder.output_path)}"
               if RECORD_BACKEND else "Video   : not recorded (library missing)"))
    # ── tip helpers ───────────────────────────────────────────────────

    def _recompute_tip_indices(self):
        self.tip_indices = compute_tip_indices_for_every3rd_loop(
            self.coil_path, self.N, self.pts_per_turn, self.R)

    def _rebuild_tip_actors(self):
        for actor in self.dir_tip_actors:
            self.plotter.remove_actor(actor)
        self.dir_tip_actors = []
        self._recompute_tip_indices()
        for idx in self.tip_indices:
            tip   = make_direction_tip(self.coil_path, idx, length_pts=15)
            actor = self.plotter.add_mesh(
                tip, color="black", smooth_shading=True, opacity=1.0)
            actor.SetVisibility(False)
            self.dir_tip_actors.append(actor)

    # ── slider factory ────────────────────────────────────────────────

    def _create_slider(self, layout, label_text, min_val, max_val,
                       init_val, tick_int):
        layout.addWidget(QtWidgets.QLabel(label_text))
        h_layout = QtWidgets.QHBoxLayout()
        slider   = QtWidgets.QSlider(QtCore.Qt.Horizontal)
        slider.setRange(min_val, max_val)
        slider.setValue(init_val)
        slider.setTickPosition(QtWidgets.QSlider.TicksBelow)
        slider.setTickInterval(tick_int)

        val_label = QtWidgets.QLabel(str(init_val))
        val_label.setFixedWidth(40)
        val_label.setAlignment(QtCore.Qt.AlignRight | QtCore.Qt.AlignVCenter)

        h_layout.addWidget(slider)
        h_layout.addWidget(val_label)

        row_grad = QtWidgets.QHBoxLayout()
        steps = 4
        span  = max_val - min_val
        for i in range(steps + 1):
            val = min_val + (span * i / steps)
            lbl = QtWidgets.QLabel(f"{int(val)}")
            lbl.setStyleSheet("color: gray; font-size: 10px;")
            lbl.setAlignment(
                QtCore.Qt.AlignLeft if i == 0 else
                QtCore.Qt.AlignRight if i == steps else
                QtCore.Qt.AlignCenter
            )
            row_grad.addWidget(lbl)

        block = QtWidgets.QVBoxLayout()
        block.addLayout(h_layout)
        block.addLayout(row_grad)
        layout.addLayout(block)
        layout.addSpacing(5)

        slider.valueChanged.connect(lambda v: val_label.setText(str(v)))
        return slider, val_label

    # ── scene ─────────────────────────────────────────────────────────

    def _build_scene(self):
        self.plotter.set_background("white")
        self.add_world_axes(length=100.0)
        
        
        self.coil_actor = self.plotter.add_mesh(
            make_coil_mesh(self.coil_path),
            color="silver", opacity=0.8, smooth_shading=True)
        self.plotter.add_mesh(make_ammeter_case(self.R), color="black")
        self.plotter.add_mesh(make_ammeter_face(self.R),
                              color="white", smooth_shading=True)
        self.update_ammeter_text(0.0)

        north_cyl, south_cyl, middle_cyl = make_magnet()
        self.magnet_actor_n   = self.plotter.add_mesh(
            north_cyl,  color="red",     smooth_shading=True)
        self.magnet_actor_s   = self.plotter.add_mesh(
            south_cyl,  color="blue",    smooth_shading=True)
        self.magnet_actor_mid = self.plotter.add_mesh(
            middle_cyl, color="#56575E", smooth_shading=True)

        ns_labels = make_label_on_cylinder("N", +1.8).merge(
                    make_label_on_cylinder("S", -1.8))
        self.ns_label_actor = self.plotter.add_mesh(
            ns_labels, color="white", smooth_shading=True)

        lines = get_field_lines(self.n_field_lines)
        self._field_lines_mesh = lines
        self.field_lines  = self.plotter.add_mesh(
            lines, color="#E279F4", opacity=0.7)
        self.field_arrows = self.plotter.add_mesh(
            add_arrows(lines), color="#8F16A4")

        initial_ring = make_ring_mesh(self.coil_path, 0, self.ring_len)
        self.ring_actor = self.plotter.add_mesh(
            initial_ring, color="cyan", smooth_shading=True, opacity=0.2)
        self.ring_actor.SetVisibility(False)

        self.dir_tip_actors = []
        for idx in self.tip_indices:
            tip   = make_direction_tip(self.coil_path, idx, length_pts=15)
            actor = self.plotter.add_mesh(
                tip, color="black", smooth_shading=True, opacity=1.0)
            actor.SetVisibility(False)
            self.dir_tip_actors.append(actor)

        self.dA_actor = self.plotter.add_mesh(
            dA_arrow(self.dA_sign), color="lime")
        self.dA_actor.SetVisibility(False)

        self.dl_actor  = self.plotter.add_mesh(
            dl_arrow( self.R, self.dA_sign), color="darkred")
        self.dl2_actor = self.plotter.add_mesh(
            dl_arrow2(self.R, self.dA_sign), color="darkred")
        self.dl3_actor = self.plotter.add_mesh(
            dl_arrow3(self.R, self.dA_sign), color="darkred")
        self.dl4_actor = self.plotter.add_mesh(
            dl_arrow4(self.R, self.dA_sign), color="darkred")
        for a in (self.dl_actor, self.dl2_actor,
                  self.dl3_actor, self.dl4_actor):
            a.SetVisibility(False)

        self.gaussian_disc_actor = self.plotter.add_mesh(
            make_gaussian_disc(self.R),
            color="grey", opacity=0.3, smooth_shading=True, show_edges=False)

        self.plotter.camera.position = (14, 14, 8)
        self.plotter.camera.focal_point = (0, 0, 0)
        self.plotter.camera.up = (0, 0, 1)
        self._update_flux_count()
        # ── fps overlay (top-right of viewport) ───────────────────────
        self._fps_actor = self.plotter.add_text(
            "FPS: --  Frame: 0",
            position="lower_left",
            font_size=8,
            color="black",
            name="fps_overlay"
        )

    def add_world_axes(self, length=200.0):
     import vtk

     def _line_actor(p1, p2, r, g, b, width=2.75):
        line   = vtk.vtkLineSource()
        line.SetPoint1(*p1)
        line.SetPoint2(*p2)
        mapper = vtk.vtkPolyDataMapper()
        mapper.SetInputConnection(line.GetOutputPort())
        actor  = vtk.vtkActor()
        actor.SetMapper(mapper)
        actor.GetProperty().SetColor(r, g, b)
        actor.GetProperty().SetLineWidth(width)
        actor.GetProperty().LightingOff()
        return actor

     def _label_actor(text, pos, r, g, b, scale=3.5):
        src    = vtk.vtkVectorText()
        src.SetText(text)
        mapper = vtk.vtkPolyDataMapper()
        mapper.SetInputConnection(src.GetOutputPort())
        actor  = vtk.vtkFollower()
        actor.SetMapper(mapper)
        actor.SetScale(scale, scale, scale)
        actor.GetProperty().SetColor(r, g, b)
        actor.GetProperty().LightingOff()
        actor.SetPosition(*pos)
        return actor

     L  = length
     Xc = (0.74, 0.36, 0.36)   # rosybrown
     Yc = (0.18, 0.55, 0.34)   # seagreen
     Zc = (0.28, 0.24, 0.55)   # darkslateblue

     x_actor = _line_actor((-L, 0, 0), (L, 0, 0), *Xc)
     y_actor = _line_actor((0, -L, 0), (0, L, 0), *Yc)
     z_actor = _line_actor((0, 0, -L), (0, 0, L), *Zc)

     pad      = L * 0.05
     xl_actor = _label_actor("X", (L+pad, 0,     0    ), *Xc)
     yl_actor = _label_actor("Y", (0,     L+pad, 0    ), *Yc)
     zl_actor = _label_actor("Z", (0,     0,     L+pad), *Zc)

     bg_renderer = vtk.vtkRenderer()
     bg_renderer.SetLayer(0)
     bg_renderer.InteractiveOff()
     bg_renderer.SetBackground(1, 1, 1)

     for actor in (x_actor, y_actor, z_actor, xl_actor, yl_actor, zl_actor):
        bg_renderer.AddActor(actor)

     cam = bg_renderer.GetActiveCamera()
     cam.SetPosition(0, 0, length * 3)
     cam.SetFocalPoint(0, 0, 0)
     cam.SetViewUp(0, 1, 0)
     cam.ParallelProjectionOn()
     cam.SetParallelScale(length * 0.8)
     bg_renderer.ResetCameraClippingRange()
     self._bg_cam_scale = length * 0.8

     for la in (xl_actor, yl_actor, zl_actor):
        la.SetCamera(cam)

     main_renderer = self.plotter.renderer
     main_renderer.SetLayer(1)
     main_renderer.SetBackgroundAlpha(0)
     main_renderer.GradientBackgroundOff()

     rw = self.plotter.render_window
     rw.SetNumberOfLayers(2)
     rw.AddRenderer(bg_renderer)
     bg_renderer.SetLayer(0)
     main_renderer.SetLayer(1)

     self._bg_renderer     = bg_renderer
     self._bg_label_actors = (xl_actor, yl_actor, zl_actor)


    # ── flux helpers ──────────────────────────────────────────────────
    def sync_bg_camera(self):
     if not hasattr(self, '_bg_renderer'):
        return

     main_cam  = self.plotter.camera
     bg_cam    = self._bg_renderer.GetActiveCamera()

     pos       = np.array(main_cam.position)
     foc       = np.array(main_cam.focal_point)
     direction = foc - pos
     norm      = np.linalg.norm(direction)
     if norm < 1e-10:
        return
     direction /= norm

     fixed_dist = self._bg_cam_scale * 3.0
     bg_cam.SetFocalPoint(0.0, 0.0, 0.0)
     bg_cam.SetPosition(*(-direction * fixed_dist))
     bg_cam.SetViewUp(*main_cam.up)
     bg_cam.SetParallelScale(self._bg_cam_scale)
     self._bg_renderer.ResetCameraClippingRange()

     if hasattr(self, '_bg_label_actors'):
        for la in self._bg_label_actors:
            la.SetCamera(bg_cam)

    def _update_flux_count(self):
        if self._field_lines_mesh is None:
            self.lbl_flux_count.setText("0")
            return
        count = count_field_lines_through_disc(
            self._field_lines_mesh, self._magnet_x)
        self.lbl_flux_count.setText(str(count))

    # ── dA / dl ───────────────────────────────────────────────────────

    def _apply_dA(self, sign, visible=True):
        self.dA_sign = sign
        self.plotter.remove_actor(self.dA_actor)
        self.dA_actor = self.plotter.add_mesh(
            dA_arrow(self.dA_sign), color="lime")
        self.dA_actor.SetVisibility(visible)

        for attr in ("dl_actor","dl2_actor","dl3_actor","dl4_actor"):
            self.plotter.remove_actor(getattr(self, attr))

        show_dl = self.chk_show_dl.isChecked() and visible
        self.dl_actor  = self.plotter.add_mesh(
            dl_arrow( self.R, self.dA_sign), color="darkred", opacity=1.0 if show_dl else 0.0)
        self.dl2_actor = self.plotter.add_mesh(
            dl_arrow2(self.R, self.dA_sign), color="darkred", opacity=1.0 if show_dl else 0.0)
        self.dl3_actor = self.plotter.add_mesh(
            dl_arrow3(self.R, self.dA_sign), color="darkred", opacity=1.0 if show_dl else 0.0)
        self.dl4_actor = self.plotter.add_mesh(
            dl_arrow4(self.R, self.dA_sign), color="darkred", opacity=1.0 if show_dl else 0.0)

        for a in (self.dl_actor, self.dl2_actor, self.dl3_actor, self.dl4_actor):
            a.SetVisibility(show_dl)
        self.chk_show_dl.setVisible(visible)
        self.btn_show_direction.setVisible(visible)
        if not visible:
         self.chk_show_dl.setChecked(False)
         self.btn_show_direction.setChecked(False)
         for lbl in (self.lbl_flux_dir, self.lbl_dflux_dir):
          lbl.setVisible(False)

        self.update_dl_visibility()
        self.update_physics(self.slider_x.value())
        self.plotter.render()

    def choose_dA_option1(self):
        if self.btn_dA_opt1.isChecked():
            self.btn_dA_opt2.setChecked(False)
            self._apply_dA(+1, visible=True)
            self.logger.log("button_click",
                            {"button": "dA_direction", "value": "+X"})
            self.logger.log_state_change("dA_choice", "+X")
        else:
            self._apply_dA(+1, visible=False)
            self.logger.log("button_click",
                            {"button": "dA_direction", "value": "hidden"})

    def choose_dA_option2(self):
        if self.btn_dA_opt2.isChecked():
            self.btn_dA_opt1.setChecked(False)
            self._apply_dA(-1, visible=True)
            self.logger.log("button_click",
                            {"button": "dA_direction", "value": "-X"})
            self.logger.log_state_change("dA_choice", "-X")
        else:
            self._apply_dA(-1, visible=False)
            self.logger.log("button_click",
                            {"button": "dA_direction", "value": "hidden"})

    def update_dl_visibility(self):
        show_dl = self.chk_show_dl.isChecked()
        for a in (self.dl_actor, self.dl2_actor, self.dl3_actor, self.dl4_actor):
            a.SetVisibility(show_dl)
            a.prop.opacity = 1.0 if show_dl else 0.0
        self.plotter.render()
        self.logger.log("button_click",
                        {"button": "show_dl", "value": show_dl})
        self.logger.log_state_change("dl_visible", show_dl)



    def set_view(self, plane):
        if plane == 'xy':
            self.plotter.view_xy()
        elif plane == 'yz':
            self.plotter.view_yz()
        elif plane == 'zx':
            self.plotter.view_zx()
        self.plotter.camera.zoom(5.0)
        self.plotter.render()
        self.logger.log("button_click",
                        {"button": "camera_view", "value": plane})
        self.logger.log_state_change("view", plane)

    # ── coil / field updates ──────────────────────────────────────────

    def update_turns(self, val):
        self.N = val
        self.L = 0.125 * self.N
        self.coil_path = generate_circuit_path(
            self.R, self.L, self.N, self.pts_per_turn)
        self.ring_len  = len(self.coil_path)
        self.plotter.remove_actor(self.coil_actor)
        self.coil_actor = self.plotter.add_mesh(
            make_coil_mesh(self.coil_path),
            color="silver", opacity=0.8, smooth_shading=True)
        new_ring = make_ring_mesh(self.coil_path, 0, self.ring_len)
        self.ring_actor.mapper.SetInputData(new_ring)
        self._rebuild_tip_actors()
        # Log slider move + state
        self.logger.log("slider_move",
                        {"slider": "turns_N", "value": val})
        self.logger.log_state_change("turns_N", val)

    def update_field_density(self, val):
        self.n_field_lines = val
        new_lines  = get_field_lines(self.n_field_lines)
        new_arrows = add_arrows(new_lines)
        self._field_lines_mesh = new_lines
        self.field_lines.mapper.SetInputData(new_lines)
        self.field_arrows.mapper.SetInputData(new_arrows)
        self._update_flux_count()
        self.logger.log("slider_move",
                        {"slider": "field_strength", "value": val})
        self.logger.log_state_change("field_strength", val)

    def toggle_auto_move(self):
        self.is_auto_playing = self.btn_play.isChecked()
        if self.is_auto_playing:
            self.auto_x = self.slider_x.value() / 100.0
        label = "Stop Auto-Move" if self.is_auto_playing else "Start Auto-Move" 
        self.btn_play.setText(label)
        self.logger.log("button_click",
                        {"button": "auto_move",
                         "value": "start" if self.is_auto_playing else "stop"})
        self.logger.log_state_change("auto_move", self.is_auto_playing)

    def update_velocity(self, val):
        self.auto_velocity = val
        self.logger.log("slider_move",
                        {"slider": "speed", "value": val})
        self.logger.log_state_change("speed", val)

    # ── physics ───────────────────────────────────────────────────────

    def _update_physics_from_float(self, x, dt):
        dx             = x - self.prev_x
        self.prev_x    = x
        self._magnet_x = x
        self._v_sign   = int(np.sign(dx)) if abs(dx) > 1e-6 else getattr(self, '_v_sign', 0)

        self.magnet_actor_n.SetPosition(x, 0, 0)
        self.magnet_actor_s.SetPosition(x, 0, 0)
        self.magnet_actor_mid.SetPosition(x, 0, 0)
        self.ns_label_actor.SetPosition(x, 0, 0)
        self.field_lines.SetPosition(x, 0, 0)
        self.field_arrows.SetPosition(x, 0, 0)

        v             = dx / max(dt, 0.001)
        emf           = -self.dA_sign * v * dflux_dx(
                            x, self.R, self.L, self.N, self.m)
        self.target_I = emf / self.Rload

        self._flux_update_counter += 1
        if self._flux_update_counter % 5 == 0:
            self._update_flux_count()
    
    def update_direction_display(self):
      """Update the Φ and dΦ/dt direction labels based on dA sign and current."""
      on = self.btn_show_direction.isChecked()

      for lbl in (self.lbl_flux_dir, self.lbl_dflux_dir):
        lbl.setVisible(on)

      # ── Direction of Φ ─────────────────────────────────────────
        # phi_sign = sign(v) * dA_sign
        # v_sign tracked directly from dx — immune to dflux_dx sign changes
        v_sign   = self._v_sign
        phi_sign = v_sign * self.dA_sign
        flux_dir = "+X" if phi_sign > 0 else "−X"
        if phi_sign > 0:
            self.lbl_flux_dir.setStyleSheet(
                "font-size: 20px; font-weight: bold; color: #1a7abf;"
                "border: 1px solid #aac4de; border-radius: 4px;"
                "padding: 2px 8px; min-width: 80px;"
            )
        else:
            self.lbl_flux_dir.setStyleSheet(
                "font-size: 20px; font-weight: bold; color: #9e4a4a;"
                "border: 1px solid #c9a0a0; border-radius: 4px;"
                "padding: 2px 8px; min-width: 80px;"
            )
        self.lbl_flux_dir.setText(f"Φ : {flux_dir}")

        # ── Direction of dΦ/dt ─────────────────────────────────────
        # approaching: |x| decreasing → x and v opposite signs
        x           = self._magnet_x
        approaching = (x * v_sign) < 0
        dphi_sign   = phi_sign if approaching else -phi_sign
        dflux_dir   = "+X" if dphi_sign > 0 else "−X"

        if dphi_sign > 0:
            self.lbl_dflux_dir.setStyleSheet(
                "font-size: 20px; font-weight: bold; color: #1a7abf;"
                "border: 1px solid #aac4de; border-radius: 4px;"
                "padding: 2px 8px; min-width: 80px;"
            )
        else:
            self.lbl_dflux_dir.setStyleSheet(
                "font-size: 20px; font-weight: bold; color: #9e4a4a;"
                "border: 1px solid #c9a0a0; border-radius: 4px;"
                "padding: 2px 8px; min-width: 80px;"
            )
        self.lbl_dflux_dir.setText(f"dΦ/dt : {dflux_dir}")

    def update_physics(self, val):
        now  = time.time()
        dt   = max(now - self.last_move_time, 0.001)
        self.last_move_time = now
        self._update_physics_from_float(val / 100.0, dt)
        # Log every slider move (throttled: only when value changes)
        x_real = round(val / 100.0, 2)
        self.logger.log("slider_move", {"slider": "magnet_x", "value": x_real})
        self.logger.log_state_change("magnet_x", x_real)

    def update_ammeter_text(self, current_val):
        if abs(current_val) < 1e-14:
            current_val = 0.0
        txt       = f"{current_val:.2e}"
        text_mesh = pv.Text3D(txt, depth=0.0)
        center    = text_mesh.center
        text_mesh.translate((-center[0], -center[1], -center[2]), inplace=True)
        text_mesh.scale([0.17, 0.17, 0.17], inplace=True)
        text_mesh.rotate_z(180, inplace=True)
        text_mesh.translate((0, self.ammeter_y_pos, 0.52), inplace=True)
        col = "red" if current_val < 0 else "black"
        if self.ammeter_text_actor is None:
            self.ammeter_text_actor = self.plotter.add_mesh(
                text_mesh, color=col)
        else:
            self.ammeter_text_actor.mapper.SetInputData(text_mesh)
            self.ammeter_text_actor.prop.color = col

    # ── animation loop ────────────────────────────────────────────────

    def animate_loop(self):
        now = time.time()
        dt  = min(now - self._last_frame_time, 0.05)
        self._last_frame_time = now

       # ── live FPS counter ──────────────────────────────────────────
        self._frame_count  += 1
        self._total_frames += 1
        elapsed = now - self._fps_last_time
        if elapsed >= 1.0:
            self._fps_display   = self._frame_count / elapsed
            self._frame_count   = 0
            self._fps_last_time = now
            # Remove old actor and redraw with new value
            if self._fps_actor is not None:
                self.plotter.remove_actor(self._fps_actor)
            self._fps_actor = self.plotter.add_text(
                f"FPS: {self._fps_display:.1f}",
                position="lower_left",
                font_size=9,
                color="black",
                font="arial",shadow="True",
                name="fps_overlay")
    
        if self.is_auto_playing:
            self.auto_x += self.auto_velocity * self.auto_direction * dt
            if self.auto_x >= 12.0:
                self.auto_x         = 12.0
                self.auto_direction = -1
            elif self.auto_x <= -12.0:
                self.auto_x         = -12.0
                self.auto_direction = 1

            self.slider_x.blockSignals(True)
            self.slider_x.setValue(int(self.auto_x * 100))
            self.slider_x.blockSignals(False)
            self._update_physics_from_float(self.auto_x, dt)

        elif now - self.last_move_time > 0.15:
            self.target_I   = 0.0
            self.smoothed_I = 0.0

        self.smoothed_I = self.smoothed_I * 0.85 + self.target_I * 0.15
        self.update_ammeter_text(self.smoothed_I)

        # Cache last tip direction so we only rebuild mesh on direction flip
        current_reverse = self.smoothed_I < 0
        if abs(self.smoothed_I) > 1e-15:
            self.ring_actor.SetVisibility(True)
            col = "black" if self.smoothed_I > 0 else "#E9670AFF"
            for actor, idx in zip(self.dir_tip_actors, self.tip_indices):
                actor.SetVisibility(True)
                tip_mesh = make_direction_tip(
                    self.coil_path, idx,
                    length_pts=15, reverse=current_reverse)
                actor.mapper.SetInputData(tip_mesh)
                actor.prop.color = col
        else:
            for actor in self.dir_tip_actors:
                actor.SetVisibility(False)
            self.ring_actor.SetVisibility(False)
        show_dl = self.chk_show_dl.isChecked()

        for a in (self.dl_actor, self.dl2_actor, self.dl3_actor, self.dl4_actor):
            a.SetVisibility(show_dl)
            if self.btn_show_direction.isChecked():
              self.update_direction_display()
        self.sync_bg_camera()
        self.plotter.render()


# ─────────────────────────────────────────────
#  ENTRY POINT
# ─────────────────────────────────────────────

if __name__ == "__main__":
    app = QtWidgets.QApplication(sys.argv)

    # ── startup name dialog ───────────────────────────────────────────
    dialog = StartupDialog()
    if dialog.exec_() != QtWidgets.QDialog.Accepted:
        sys.exit(0)                        # user closed without a name

    student_name   = dialog.student_name
    session_folder = get_session_folder()

    # ── show recording warning if needed (before main window) ─────────
    if RECORD_WARNING:
        QtWidgets.QMessageBox.warning(
            None, "Screen Recording Unavailable", RECORD_WARNING)

    try:
        w = InductionApp(student_name, session_folder)
        w.showFullScreen()
        sys.exit(app.exec_())
    except Exception as e:
        import traceback
        traceback.print_exc()
        input("Press Enter to close...")  # keeps terminal open so you can read the error