"""
PowerPoint -> Video batch exporter (Windows + desktop PowerPoint required)

Install:   pip install pywin32 PySide6
Optional:  ffmpeg on PATH for the compression option

GUI:  python pptx_video.py
CLI:  python pptx_video.py in.pptx out.mp4
      python pptx_video.py --batch input_folder output_folder --workers 2
"""
import argparse
import logging
import os
import queue
import shutil
import subprocess
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from pathlib import Path

log = logging.getLogger("pptx_video")

# CreateVideoStatus values
ST_NONE, ST_IN_PROGRESS, ST_QUEUED, ST_DONE, ST_FAILED = 0, 1, 2, 3, 4
RES_MAP = {1: 1080, 2: 720, 3: 480}


@dataclass
class Result:
    index: int
    pptx: Path
    success: bool
    message: str = ""
    video: Path = None
    size_bytes: int = 0
    elapsed_s: float = 0.0
    compressed: bool = False


FFMPEG_PATH = None  # set by the GUI when the user browses to ffmpeg.exe


def find_ffmpeg():
    """Look for ffmpeg: user-chosen path, PATH, then next to this script."""
    if FFMPEG_PATH and Path(FFMPEG_PATH).exists():
        return str(FFMPEG_PATH)
    found = shutil.which("ffmpeg")
    if found:
        return found
    here = Path(__file__).resolve().parent
    for cand in (here / "ffmpeg.exe", here / "ffmpeg" / "bin" / "ffmpeg.exe",
                 here / "bin" / "ffmpeg.exe"):
        if cand.exists():
            return str(cand)
    return None


def ffmpeg_available():
    return find_ffmpeg() is not None


def compress_video(src: Path, crf: int, preset: str):
    """Re-encode to H.265. Replaces src only if the result is smaller."""
    tmp = src.with_suffix(".tmp.mp4")
    cmd = [find_ffmpeg() or "ffmpeg", "-y", "-i", str(src), "-c:v", "libx265", "-crf", str(crf),
           "-preset", preset, "-tag:v", "hvc1", "-c:a", "aac", "-b:a", "128k",
           str(tmp)]
    flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
    p = subprocess.run(cmd, capture_output=True, creationflags=flags)
    if p.returncode != 0 or not tmp.exists():
        tmp.unlink(missing_ok=True)
        return False
    if tmp.stat().st_size < src.stat().st_size:
        os.replace(tmp, src)
        return True
    tmp.unlink(missing_ok=True)
    return False


class PowerPointExporter:
    """Owns ONE PowerPoint instance. Must be created, used and closed on the
    same thread (COM apartment rule) - that is the usual cause of 'stuck'."""

    def __init__(self):
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        self._pythoncom = pythoncom
        # DispatchEx = always a NEW PowerPoint process (safe for parallel use)
        self.app = win32com.client.DispatchEx("PowerPoint.Application")
        try:
            self.app.DisplayAlerts = 1  # ppAlertsNone: never show dialogs
        except Exception:
            pass
        self.count = 0

    def close(self):
        try:
            self.app.Quit()
        except Exception:
            pass
        self.app = None
        try:
            self._pythoncom.CoUninitialize()
        except Exception:
            pass

    def _open(self, path: str, with_window: bool):
        # Open(FileName, ReadOnly, Untitled, WithWindow)
        return self.app.Presentations.Open(path, True, False, with_window)

    def export(self, pptx: Path, out: Path, quality=1, fps=30,
               default_slide_duration=5, use_narration=True, timeout_s=3600,
               compress=False, crf=28, preset="fast", progress_cb=None,
               index=0, **_):
        t0 = time.time()
        pptx = Path(pptx).resolve()
        out = Path(out).resolve()
        out.parent.mkdir(parents=True, exist_ok=True)
        if out.exists():
            out.unlink()
        pres = None
        try:
            try:
                pres = self._open(str(pptx), False)
            except Exception:
                pres = self._open(str(pptx), True)
            pres.CreateVideo(str(out), bool(use_narration),
                             int(default_slide_duration), RES_MAP[quality],
                             int(fps), 85)
            # CreateVideo returns immediately -> we must poll the status.
            deadline = time.time() + timeout_s
            while True:
                status = pres.CreateVideoStatus
                size = out.stat().st_size if out.exists() else 0
                if progress_cb:
                    progress_cb(size, status)
                if status == ST_DONE:
                    break
                if status == ST_FAILED:
                    raise RuntimeError("PowerPoint reported export failure")
                if time.time() > deadline:
                    raise TimeoutError(f"Timed out after {timeout_s}s")
                time.sleep(1.0)
            compressed = False
            if compress:
                if progress_cb:
                    progress_cb(out.stat().st_size, "compressing")
                compressed = compress_video(out, crf, preset)
            self.count += 1
            return Result(index, pptx, True, "ok", out, out.stat().st_size,
                          time.time() - t0, compressed)
        except Exception as e:
            return Result(index, pptx, False, f"{type(e).__name__}: {e}",
                          elapsed_s=time.time() - t0)
        finally:
            if pres is not None:
                try:
                    pres.Close()
                except Exception:
                    pass


def run_batch(decks, output_dir, workers=1, restart_every=25,
              on_result=None, on_start=None, on_progress=None,
              cancel_flag=lambda: False, **export_kwargs):
    """Each worker thread has its own PowerPoint instance. workers=1 is
    sequential. PowerPoint is restarted every `restart_every` files to keep
    memory use down on long batches."""
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    q = queue.Queue()
    for i, d in enumerate(decks):
        q.put((i, Path(d)))
    results = []
    lock = threading.Lock()

    def worker():
        exporter = None
        try:
            while not cancel_flag():
                try:
                    i, deck = q.get_nowait()
                except queue.Empty:
                    break
                if on_start:
                    on_start(i, deck)
                try:
                    if exporter is None or (restart_every and
                                            exporter.count >= restart_every):
                        if exporter:
                            exporter.close()
                        exporter = PowerPointExporter()
                    out = output_dir / (deck.stem + ".mp4")
                    cb = (lambda size, st, i=i: on_progress(i, size, st)) \
                        if on_progress else None
                    r = exporter.export(deck, out, progress_cb=cb, index=i,
                                        **export_kwargs)
                except Exception as e:  # PowerPoint itself crashed
                    r = Result(i, deck, False, f"{type(e).__name__}: {e}")
                    if exporter:
                        exporter.close()
                    exporter = None
                with lock:
                    results.append(r)
                if on_result:
                    on_result(r)
        finally:
            if exporter:
                exporter.close()

    with ThreadPoolExecutor(max_workers=max(1, workers)) as ex:
        futs = [ex.submit(worker) for _ in range(max(1, workers))]
        for f in futs:
            f.result()
    return results


# ===========================================================================
# GUI
# ===========================================================================
def run_gui():
    from PySide6.QtCore import QThread, Signal, Slot
    from PySide6.QtGui import QColor, QFont
    from PySide6.QtWidgets import (
        QAbstractItemView, QApplication, QCheckBox, QComboBox, QFileDialog,
        QHBoxLayout, QHeaderView, QLabel, QMainWindow, QMessageBox,
        QPlainTextEdit, QProgressBar, QPushButton, QSpinBox, QTableWidget,
        QTableWidgetItem, QVBoxLayout, QWidget)

    class BatchWorker(QThread):
        file_started = Signal(int)
        file_progress = Signal(int, str)
        file_finished = Signal(object)
        overall = Signal(int, int)
        log_line = Signal(str)

        def __init__(self, decks, out_dir, workers, restart_every, kwargs):
            super().__init__()
            self.decks, self.out_dir = list(decks), out_dir
            self.workers, self.restart_every = workers, restart_every
            self.kwargs = kwargs
            self._cancel = False
            self._done = 0
            self._times = {}

        def cancel(self):
            self._cancel = True

        def run(self):
            total = len(self.decks)

            def on_start(i, deck):
                self._times[i] = time.time()
                self.file_started.emit(i)

            def on_progress(i, size, status):
                el = time.time() - self._times.get(i, time.time())
                names = {1: "exporting", 2: "queued", 3: "done",
                         4: "failed"}
                s = names.get(status, status)
                self.file_progress.emit(
                    i, f"{s} - {size/1e6:.1f} MB - {el:.0f}s")

            def on_result(r):
                self._done += 1
                self.file_finished.emit(r)
                self.overall.emit(self._done, total)

            try:
                run_batch(self.decks, self.out_dir, workers=self.workers,
                          restart_every=self.restart_every,
                          on_result=on_result, on_start=on_start,
                          on_progress=on_progress,
                          cancel_flag=lambda: self._cancel, **self.kwargs)
            except Exception as e:
                self.log_line.emit(f"Batch crashed: {e}")

    class MainWindow(QMainWindow):
        C_NAME, C_STATUS, C_DETAIL = range(3)

        def __init__(self):
            super().__init__()
            self.setWindowTitle("PowerPoint -> Video")
            self.resize(1000, 720)
            self.decks, self.worker, self.output_dir = [], None, None
            self.started_at = 0.0
            self._build()

        def _build(self):
            c = QWidget()
            self.setCentralWidget(c)
            root = QVBoxLayout(c)

            r = QHBoxLayout()
            for text, fn in (("Add Files…", self._add_files),
                             ("Add Folder…", self._add_folder),
                             ("Clear", self._clear)):
                b = QPushButton(text)
                b.clicked.connect(fn)
                r.addWidget(b)
            r.addStretch(1)
            root.addLayout(r)

            r = QHBoxLayout()
            r.addWidget(QLabel("Output folder:"))
            self.lbl_out = QLabel("(not set)")
            r.addWidget(self.lbl_out, 1)
            b = QPushButton("Choose…")
            b.clicked.connect(self._choose_out)
            r.addWidget(b)
            root.addLayout(r)

            r = QHBoxLayout()
            r.addWidget(QLabel("Quality:"))
            self.cmb_quality = QComboBox()
            self.cmb_quality.addItems(["1080p", "720p", "480p"])
            r.addWidget(self.cmb_quality)
            r.addWidget(QLabel("FPS:"))
            self.spn_fps = QSpinBox()
            self.spn_fps.setRange(10, 60)
            self.spn_fps.setValue(30)
            r.addWidget(self.spn_fps)
            r.addWidget(QLabel("Parallel PowerPoints:"))
            self.spn_workers = QSpinBox()
            self.spn_workers.setRange(1, 6)
            self.spn_workers.setValue(1)
            r.addWidget(self.spn_workers)
            r.addWidget(QLabel("Restart PowerPoint every N files:"))
            self.spn_restart = QSpinBox()
            self.spn_restart.setRange(0, 500)
            self.spn_restart.setValue(25)
            r.addWidget(self.spn_restart)
            self.chk_narr = QCheckBox("Use timings && narration")
            self.chk_narr.setChecked(True)
            r.addWidget(self.chk_narr)
            r.addStretch(1)
            root.addLayout(r)

            r = QHBoxLayout()
            self.chk_comp = QCheckBox("Compress with ffmpeg (H.265)")
            self.chk_comp.toggled.connect(
                lambda on: on and not ffmpeg_available() and self._ensure_ffmpeg())
            r.addWidget(self.chk_comp)
            r.addWidget(QLabel("CRF:"))
            self.spn_crf = QSpinBox()
            self.spn_crf.setRange(18, 36)
            self.spn_crf.setValue(28)
            r.addWidget(self.spn_crf)
            r.addWidget(QLabel("Preset:"))
            self.cmb_preset = QComboBox()
            self.cmb_preset.addItems(["ultrafast", "fast", "medium", "slow"])
            self.cmb_preset.setCurrentText("fast")
            r.addWidget(self.cmb_preset)
            r.addStretch(1)
            root.addLayout(r)

            r = QHBoxLayout()
            self.btn_start = QPushButton("▶  Start Export")
            self.btn_start.clicked.connect(self._start)
            self.btn_cancel = QPushButton("Cancel (after current file)")
            self.btn_cancel.setEnabled(False)
            self.btn_cancel.clicked.connect(self._cancel)
            r.addWidget(self.btn_start, 2)
            r.addWidget(self.btn_cancel, 1)
            root.addLayout(r)

            self.overall = QProgressBar()
            self.overall.setFormat("Overall: %v / %m files")
            root.addWidget(self.overall)

            self.table = QTableWidget(0, 3)
            self.table.setHorizontalHeaderLabels(["File", "Status", "Detail"])
            h = self.table.horizontalHeader()
            h.setSectionResizeMode(0, QHeaderView.Stretch)
            h.setSectionResizeMode(1, QHeaderView.ResizeToContents)
            h.setSectionResizeMode(2, QHeaderView.Stretch)
            self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
            root.addWidget(self.table, 2)

            self.log = QPlainTextEdit()
            self.log.setReadOnly(True)
            self.log.setFont(QFont("Consolas", 9))
            root.addWidget(self.log, 1)

        # ---- file list ----
        def _add(self, paths):
            for p in paths:
                p = Path(p)
                if p.name.startswith("~$"):   # PowerPoint temp/lock files
                    continue
                if p not in self.decks:
                    self.decks.append(p)
            self._refresh()

        def _add_files(self):
            files, _ = QFileDialog.getOpenFileNames(
                self, "Add PowerPoint files", "", "PowerPoint (*.pptx *.pptm *.ppt)")
            self._add(files)

        def _add_folder(self):
            d = QFileDialog.getExistingDirectory(self, "Add folder")
            if d:
                self._add(sorted(p for ext in ("*.pptx", "*.pptm", "*.ppt")
                                 for p in Path(d).glob(ext)))

        def _clear(self):
            self.decks.clear()
            self._refresh()

        def _choose_out(self):
            d = QFileDialog.getExistingDirectory(self, "Output folder")
            if d:
                self.output_dir = Path(d)
                self.lbl_out.setText(d)

        def _refresh(self):
            self.table.setRowCount(0)
            for d in self.decks:
                r = self.table.rowCount()
                self.table.insertRow(r)
                for c, t in enumerate((d.name, "Queued", "")):
                    self.table.setItem(r, c, QTableWidgetItem(t))
            self.overall.setRange(0, max(1, len(self.decks)))
            self.overall.setValue(0)

        def _set(self, i, status=None, detail=None, color=None):
            if status is not None:
                it = self.table.item(i, self.C_STATUS)
                it.setText(status)
                if color:
                    it.setForeground(QColor(color))
            if detail is not None:
                self.table.item(i, self.C_DETAIL).setText(detail)

        def _toggle(self, running):
            self.btn_start.setEnabled(not running)
            self.btn_cancel.setEnabled(running)
            for w in (self.cmb_quality, self.spn_fps, self.spn_workers,
                      self.spn_restart, self.chk_narr, self.chk_comp,
                      self.spn_crf, self.cmb_preset):
                w.setEnabled(not running)

        def _ensure_ffmpeg(self):
            """True if ffmpeg is usable; otherwise ask the user to locate it."""
            global FFMPEG_PATH
            if ffmpeg_available():
                return True
            QMessageBox.information(
                self, "ffmpeg not found",
                "ffmpeg was not found on PATH.\n\n"
                "Select ffmpeg.exe (download from https://www.gyan.dev/ffmpeg/builds/ "
                "and unzip, or install with:  winget install Gyan.FFmpeg ).\n"
                "You can also put ffmpeg.exe next to this script.")
            f, _ = QFileDialog.getOpenFileName(
                self, "Locate ffmpeg.exe", "", "ffmpeg (ffmpeg.exe);;All files (*)")
            if f and Path(f).exists():
                FFMPEG_PATH = f
                self.log.appendPlainText(f"Using ffmpeg: {f}")
                return True
            self.chk_comp.setChecked(False)
            return False

        # ---- run ----
        def _start(self):
            if sys.platform != "win32":
                QMessageBox.warning(self, "Windows only",
                                    "Needs Windows with desktop PowerPoint.")
                return
            if not self.decks:
                QMessageBox.warning(self, "No files", "Add files first.")
                return
            if not self.output_dir:
                QMessageBox.warning(self, "No output", "Choose an output folder.")
                return
            if self.chk_comp.isChecked() and not self._ensure_ffmpeg():
                return
            self._refresh()
            self.started_at = time.time()
            self._toggle(True)
            kwargs = dict(
                quality=self.cmb_quality.currentIndex() + 1,
                fps=self.spn_fps.value(),
                use_narration=self.chk_narr.isChecked(),
                timeout_s=3600,
                compress=self.chk_comp.isChecked(),
                crf=self.spn_crf.value(),
                preset=self.cmb_preset.currentText())
            w = BatchWorker(self.decks, self.output_dir,
                            self.spn_workers.value(),
                            self.spn_restart.value(), kwargs)
            w.file_started.connect(self._on_started)
            w.file_progress.connect(self._on_progress)
            w.file_finished.connect(self._on_finished)
            w.overall.connect(self._on_overall)
            w.log_line.connect(self.log.appendPlainText)
            w.finished.connect(self._on_done)
            self.worker = w
            w.start()

        def _cancel(self):
            if self.worker:
                self.worker.cancel()
                self.log.appendPlainText("Cancel requested - finishing current file(s)…")
            self.btn_cancel.setEnabled(False)

        @Slot(int)
        def _on_started(self, i):
            self._set(i, "Starting PowerPoint…", "", "#e0a000")
            self.log.appendPlainText(f"▶ {self.decks[i].name}")

        @Slot(int, str)
        def _on_progress(self, i, text):
            self._set(i, "Exporting…", text, "#e0a000")

        @Slot(object)
        def _on_finished(self, r):
            if r.success:
                tag = "compressed" if r.compressed else "raw"
                self._set(r.index, "OK",
                          f"{r.size_bytes/1e6:.1f} MB ({tag}) in {r.elapsed_s:.0f}s",
                          "#2e9e44")
                self.log.appendPlainText(f"✔ {r.pptx.name}")
            else:
                self._set(r.index, "FAILED", r.message, "#c0392b")
                self.log.appendPlainText(f"✖ {r.pptx.name}: {r.message}")

        @Slot(int, int)
        def _on_overall(self, done, total):
            self.overall.setRange(0, total)
            self.overall.setValue(done)

        @Slot()
        def _on_done(self):
            self._toggle(False)
            self.log.appendPlainText(
                f"— Finished in {time.time()-self.started_at:.0f}s —")
            self.worker = None

    app = QApplication(sys.argv)
    win = MainWindow()
    win.show()
    sys.exit(app.exec())


# ===========================================================================
# CLI
# ===========================================================================
def run_cli(argv=None):
    p = argparse.ArgumentParser(description="Export PowerPoint decks to MP4.")
    p.add_argument("input", nargs="?", type=Path)
    p.add_argument("output", nargs="?", type=Path)
    p.add_argument("--batch", action="store_true")
    p.add_argument("--workers", type=int, default=1)
    p.add_argument("--restart-every", type=int, default=25)
    p.add_argument("--quality", type=int, default=1, choices=[1, 2, 3])
    p.add_argument("--fps", type=int, default=30)
    p.add_argument("--default-duration", type=int, default=5)
    p.add_argument("--no-narration", action="store_true")
    p.add_argument("--timeout", type=int, default=3600)
    p.add_argument("--compress", action="store_true")
    p.add_argument("--crf", type=int, default=28)
    p.add_argument("--preset", default="fast",
                   choices=["ultrafast", "fast", "medium", "slow"])
    p.add_argument("-v", "--verbose", action="store_true")
    a = p.parse_args(argv)
    logging.basicConfig(level=logging.DEBUG if a.verbose else logging.INFO,
                        format="%(asctime)s %(levelname)s %(message)s")
    if a.input is None or a.output is None:
        log.error("Need INPUT and OUTPUT")
        return 2
    if a.compress and not ffmpeg_available():
        log.error("ffmpeg not found")
        return 2
    kw = dict(quality=a.quality, fps=a.fps,
              default_slide_duration=a.default_duration,
              use_narration=not a.no_narration, timeout_s=a.timeout,
              compress=a.compress, crf=a.crf, preset=a.preset)
    if a.batch:
        decks = sorted(p for ext in ("*.pptx", "*.pptm", "*.ppt")
                       for p in a.input.glob(ext) if not p.name.startswith("~$"))
        if not decks:
            log.error("No presentations in %s", a.input)
            return 1
        res = run_batch(
            decks, a.output, workers=a.workers, restart_every=a.restart_every,
            on_result=lambda r: log.info("[%s] %s %s",
                                         "OK" if r.success else "ERR",
                                         r.pptx.name, r.message), **kw)
        ok = sum(r.success for r in res)
        log.info("Done: %d/%d succeeded", ok, len(res))
        return 0 if ok == len(res) else 1
    ex = PowerPointExporter()
    try:
        r = ex.export(a.input, a.output, **kw)
    finally:
        ex.close()
    log.info("%s: %s", "OK" if r.success else "FAILED", r.message)
    return 0 if r.success else 1


if __name__ == "__main__":
    if len(sys.argv) == 1:
        run_gui()
    else:
        sys.exit(run_cli())
