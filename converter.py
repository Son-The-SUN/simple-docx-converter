"""
docx-converter
==============

A small Tkinter GUI that walks a folder tree, finds legacy Word ``.doc`` files
and converts each one to ``.docx`` by driving a single hidden instance of
Microsoft Word through COM automation.

Windows + Microsoft Word only.  See README.md for setup.
"""

from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
import traceback
from tkinter import filedialog, messagebox, ttk
from typing import Iterator, NamedTuple, Optional, Tuple

APP_TITLE = "DOC -> DOCX Converter"

# Word enumeration values (hard-coded so no makepy type library is needed).
WD_FORMAT_DOCUMENT_DEFAULT = 16  # WdSaveFormat.wdFormatDocumentDefault -> .docx
WD_DO_NOT_SAVE_CHANGES = 0       # WdSaveOptions.wdDoNotSaveChanges
WD_ALERTS_NONE = 0               # WdAlertLevel.wdAlertsNone
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3  # block macros while we automate

# Word pops up a password prompt when it cannot open a protected document.
# Feeding it a bogus password makes it raise an error instead of blocking on a
# modal dialog in a hidden, headless Word instance.
DUMMY_PASSWORD = "\0dummy-password"

# Windows' classic path limit.  Word refuses longer paths, so we report those
# ourselves rather than letting COM fail with an opaque error.
MAX_PATH = 259


class Result(NamedTuple):
    """Outcome of a single file, accumulated into the final summary."""

    converted: int = 0
    skipped: int = 0
    failed: int = 0


def find_doc_files(root: str) -> Iterator[str]:
    """Yield every ``.doc`` file under *root*, recursively.

    ``.docx``/``.docm`` are excluded by the exact-extension test, and Word's
    ``~$`` lock/owner files are ignored.
    """
    for dirpath, _dirnames, filenames in os.walk(root):
        for name in sorted(filenames):
            if name.startswith("~$"):
                continue
            if os.path.splitext(name)[1].lower() == ".doc":
                yield os.path.join(dirpath, name)


def describe_error(exc: BaseException) -> str:
    """Turn a COM or OS error into something worth putting in the log pane."""
    # pywin32 raises com_error, whose excepinfo[2] holds Word's own message.
    excepinfo = getattr(exc, "excepinfo", None)
    if excepinfo and len(excepinfo) > 2 and excepinfo[2]:
        return str(excepinfo[2]).strip()
    strerror = getattr(exc, "strerror", None)
    if strerror:
        return str(strerror)
    return str(exc) or exc.__class__.__name__


class WordSession:
    """A single hidden Word instance, reused for every file in the run."""

    def __init__(self) -> None:
        self._word = None

    def __enter__(self) -> "WordSession":
        import win32com.client  # imported late so the GUI can start without it

        # DispatchEx starts a *private* instance instead of attaching to the
        # copy of Word the user may already have open with unsaved work.
        self._word = win32com.client.DispatchEx("Word.Application")
        self._word.Visible = False
        self._word.DisplayAlerts = WD_ALERTS_NONE
        try:
            self._word.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        except Exception:
            pass  # not supported on very old versions; harmless
        return self

    def __exit__(self, *_exc_info: object) -> None:
        word, self._word = self._word, None
        if word is not None:
            try:
                word.Quit(WD_DO_NOT_SAVE_CHANGES)
            except Exception:
                pass

    def convert(self, src: str, dst: str) -> None:
        """Open *src* in Word and save a .docx copy at *dst*."""
        if self._word is None:
            raise RuntimeError("WordSession used outside its context manager")
        doc = self._word.Documents.Open(
            FileName=src,
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
            PasswordDocument=DUMMY_PASSWORD,
            Visible=False,
        )
        try:
            try:
                doc.SaveAs2(FileName=dst, FileFormat=WD_FORMAT_DOCUMENT_DEFAULT)
            except AttributeError:
                # SaveAs2 arrived in Word 2010; older versions still have SaveAs.
                doc.SaveAs(FileName=dst, FileFormat=WD_FORMAT_DOCUMENT_DEFAULT)
        finally:
            try:
                doc.Close(WD_DO_NOT_SAVE_CHANGES)
            except Exception:
                pass


class ConversionWorker(threading.Thread):
    """Runs the whole conversion off the Tk main loop.

    Talks back through *out_queue* as ``(kind, payload)`` messages so that only
    the main thread ever touches a widget.
    """

    def __init__(
        self,
        root: str,
        skip_existing: bool,
        delete_original: bool,
        out_queue: "queue.Queue[Tuple[str, object]]",
        cancel: threading.Event,
    ) -> None:
        super().__init__(daemon=True)
        self.root = root
        self.skip_existing = skip_existing
        self.delete_original = delete_original
        self.queue = out_queue
        self.cancel = cancel

    def log(self, message: str, tag: str = "info") -> None:
        self.queue.put(("log", (message, tag)))

    def run(self) -> None:
        import pythoncom

        # Every thread that touches COM must initialise it for itself.
        pythoncom.CoInitialize()
        try:
            self._run()
        except Exception as exc:  # defensive: never lose the thread silently
            self.log("Fatal error: " + describe_error(exc), "error")
            self.log(traceback.format_exc(), "error")
            self.queue.put(("done", Result()))
        finally:
            pythoncom.CoUninitialize()

    def _run(self) -> None:
        self.log("Scanning " + self.root + " ...")
        files = list(find_doc_files(self.root))
        total = len(files)
        if not total:
            self.log("No .doc files found.", "warn")
            self.queue.put(("done", Result()))
            return

        self.log("Found {0} .doc file(s).".format(total))
        self.queue.put(("total", total))

        converted = skipped = failed = 0
        try:
            with WordSession() as word:
                self.log("Started Word.")
                for index, src in enumerate(files, start=1):
                    if self.cancel.is_set():
                        self.log("Cancelled by user.", "warn")
                        break
                    self.queue.put(("progress", (index, total, os.path.basename(src))))
                    outcome = self._convert_one(word, src)
                    converted += outcome.converted
                    skipped += outcome.skipped
                    failed += outcome.failed
        except Exception as exc:
            self.log("Could not start Word: " + describe_error(exc), "error")
            failed = total - converted - skipped

        self.queue.put(("done", Result(converted, skipped, failed)))

    def _convert_one(self, word: WordSession, src: str) -> Result:
        dst = os.path.splitext(src)[0] + ".docx"
        rel = os.path.relpath(src, self.root)

        if self.skip_existing and os.path.exists(dst):
            self.log("SKIP   " + rel + "  (.docx already exists)", "skip")
            return Result(skipped=1)

        if max(len(src), len(dst)) > MAX_PATH:
            self.log(
                "FAIL   {0}  (path longer than {1} characters)".format(rel, MAX_PATH),
                "error",
            )
            return Result(failed=1)

        try:
            word.convert(src, dst)
        except Exception as exc:
            self.log("FAIL   " + rel + "  (" + describe_error(exc) + ")", "error")
            return Result(failed=1)

        self.log("OK     " + rel, "ok")

        if self.delete_original:
            try:
                os.remove(src)
            except OSError as exc:
                self.log(
                    "       could not delete original: " + describe_error(exc), "warn"
                )
        return Result(converted=1)


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("780x540")
        self.minsize(620, 430)

        self.folder = tk.StringVar()
        self.skip_existing = tk.BooleanVar(value=True)
        self.delete_original = tk.BooleanVar(value=False)
        self.status = tk.StringVar(value="Choose a folder to begin.")

        self.queue: "queue.Queue[Tuple[str, object]]" = queue.Queue()
        self.cancel = threading.Event()
        self.worker: Optional[ConversionWorker] = None

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(100, self._drain_queue)

    # -- layout ------------------------------------------------------------
    def _build_ui(self) -> None:
        pad = {"padx": 8, "pady": 4}

        folder_row = ttk.Frame(self)
        folder_row.pack(fill="x", **pad)
        ttk.Label(folder_row, text="Folder:").pack(side="left")
        ttk.Entry(folder_row, textvariable=self.folder).pack(
            side="left", fill="x", expand=True, padx=6
        )
        self.browse_button = ttk.Button(folder_row, text="Browse...", command=self._browse)
        self.browse_button.pack(side="left")

        options = ttk.LabelFrame(self, text="Options")
        options.pack(fill="x", **pad)
        ttk.Checkbutton(
            options,
            text="Skip if a .docx with the same name already exists",
            variable=self.skip_existing,
        ).pack(anchor="w", padx=8, pady=(6, 0))
        ttk.Checkbutton(
            options,
            text="Delete the original .doc after a successful conversion",
            variable=self.delete_original,
        ).pack(anchor="w", padx=8, pady=(0, 6))

        buttons = ttk.Frame(self)
        buttons.pack(fill="x", **pad)
        self.start_button = ttk.Button(
            buttons, text="▶ Start Conversion", command=self._start
        )
        self.start_button.pack(side="left")
        self.stop_button = ttk.Button(
            buttons, text="Stop", command=self._stop, state="disabled"
        )
        self.stop_button.pack(side="left", padx=6)

        self.progress = ttk.Progressbar(self, mode="determinate")
        self.progress.pack(fill="x", **pad)
        ttk.Label(self, textvariable=self.status).pack(anchor="w", padx=8)

        log_frame = ttk.Frame(self)
        log_frame.pack(fill="both", expand=True, **pad)
        self.log_widget = tk.Text(
            log_frame,
            wrap="none",
            state="disabled",
            height=12,
            font=("Consolas", 9),
        )
        self.log_widget.pack(side="left", fill="both", expand=True)
        scrollbar = ttk.Scrollbar(
            log_frame, orient="vertical", command=self.log_widget.yview
        )
        scrollbar.pack(side="right", fill="y")
        self.log_widget.configure(yscrollcommand=scrollbar.set)

        self.log_widget.tag_configure("ok", foreground="#1a7f37")
        self.log_widget.tag_configure("skip", foreground="#6e7781")
        self.log_widget.tag_configure("warn", foreground="#9a6700")
        self.log_widget.tag_configure("error", foreground="#cf222e")

    # -- actions -----------------------------------------------------------
    def _browse(self) -> None:
        chosen = filedialog.askdirectory(
            title="Select the folder to convert",
            initialdir=self.folder.get() or os.path.expanduser("~"),
        )
        if chosen:
            self.folder.set(os.path.normpath(chosen))

    def _start(self) -> None:
        root = self.folder.get().strip()
        if not root or not os.path.isdir(root):
            messagebox.showerror(APP_TITLE, "Please choose an existing folder first.")
            return
        if self.delete_original.get():
            confirmed = messagebox.askyesno(
                APP_TITLE,
                "Original .doc files will be deleted after they convert "
                "successfully.\n\nContinue?",
            )
            if not confirmed:
                return

        self._clear_log()
        self.cancel.clear()
        self.progress.configure(value=0, maximum=100)
        self._set_running(True)

        self.worker = ConversionWorker(
            root=os.path.abspath(root),
            skip_existing=self.skip_existing.get(),
            delete_original=self.delete_original.get(),
            out_queue=self.queue,
            cancel=self.cancel,
        )
        self.worker.start()

    def _stop(self) -> None:
        self.cancel.set()
        self.stop_button.configure(state="disabled")
        self.status.set("Stopping after the current file...")

    def _set_running(self, running: bool) -> None:
        state = "disabled" if running else "normal"
        self.start_button.configure(state=state)
        self.browse_button.configure(state=state)
        self.stop_button.configure(state="normal" if running else "disabled")

    # -- log / queue -------------------------------------------------------
    def _clear_log(self) -> None:
        self.log_widget.configure(state="normal")
        self.log_widget.delete("1.0", "end")
        self.log_widget.configure(state="disabled")

    def _append_log(self, message: str, tag: str = "info") -> None:
        self.log_widget.configure(state="normal")
        self.log_widget.insert("end", message + "\n", tag)
        self.log_widget.see("end")
        self.log_widget.configure(state="disabled")

    def _drain_queue(self) -> None:
        try:
            while True:
                kind, payload = self.queue.get_nowait()
                if kind == "log":
                    message, tag = payload  # type: ignore[misc]
                    self._append_log(message, tag)
                elif kind == "total":
                    self.progress.configure(maximum=payload, value=0)
                elif kind == "progress":
                    index, total, name = payload  # type: ignore[misc]
                    self.progress.configure(value=index)
                    self.status.set("[{0}/{1}] {2}".format(index, total, name))
                elif kind == "done":
                    self._on_done(payload)  # type: ignore[arg-type]
        except queue.Empty:
            pass
        self.after(100, self._drain_queue)

    def _on_done(self, result: Result) -> None:
        self._set_running(False)
        summary = "Done - {0} converted, {1} skipped, {2} failed.".format(
            result.converted, result.skipped, result.failed
        )
        self.status.set(summary)
        self._append_log(summary, "error" if result.failed else "ok")
        self.worker = None

    def _on_close(self) -> None:
        if self.worker is not None and self.worker.is_alive():
            if not messagebox.askyesno(
                APP_TITLE, "A conversion is still running. Quit anyway?"
            ):
                return
            self.cancel.set()
        self.destroy()


def main() -> None:
    app = App()
    if os.name != "nt":
        messagebox.showerror(
            APP_TITLE,
            "This app automates Microsoft Word through COM and only runs on Windows.",
        )
    else:
        try:
            import win32com.client  # noqa: F401
        except ImportError:
            messagebox.showerror(
                APP_TITLE,
                "pywin32 is not installed.\n\nRun:  pip install -r requirements.txt",
            )
    app.mainloop()


if __name__ == "__main__":
    main()
