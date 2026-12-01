#!/usr/bin/env python3
"""
docpane-mcp: Cross-platform LibreOffice UNO host for Linux, macOS, and Windows fallback.

Implements the exact same tab-delimited stdin / JSON-lines stdout protocol as native/office-host.cpp,
enabling live two-way co-editing of .docx, .doc, .xlsx, and .pptx via LibreOffice UNO:
- Isolated LibreOffice process (-env:UserInstallation inside sessionRoot, random localhost UNO port)
- Parent-death process cleanup on Linux via PR_SET_PDEATHSIG(SIGTERM) + process group teardown
- Forced macro lockdown (MacroExecutionMode = 0 / NEVER_EXECUTE)
- Full live read/edit commands with native Ctrl+Z Undo support, atomic snapshot export, and native PDF export
- On Linux X11 / XWayland: borderless owned overlay via ctypes libX11 (_MOTIF_WM_HINTS + XSetTransientForHint)
- On Wayland / macOS / Windows / headless: native container window positioning (popout / docked / hidden)

License: Apache-2.0
"""

import atexit
import ctypes
import json
import os
import platform
import shutil
import signal
import socket
import struct
import subprocess
import sys
import threading
import time
from pathlib import Path
from urllib.parse import quote as url_quote

# Executable & UNO discovery

def find_soffice() -> str:
    env_override = os.environ.get("DOCPANE_SOFFICE_BIN", "").strip()
    if env_override and os.path.isfile(env_override):
        return env_override
    system = platform.system()
    if system == "Windows":
        for p in (
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ):
            if os.path.isfile(p):
                return p
    elif system == "Darwin":
        for p in (
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            str(Path.home() / "Applications/LibreOffice.app/Contents/MacOS/soffice"),
        ):
            if os.path.isfile(p):
                return p
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            if system == "Windows" and found.lower().endswith(".com"):
                exe_alt = found[:-4] + ".exe"
                if os.path.isfile(exe_alt):
                    return exe_alt
            return found
    for p in ("/usr/bin/soffice", "/usr/bin/libreoffice", "/usr/local/bin/soffice", "/snap/bin/libreoffice"):
        if os.path.isfile(p):
            return p
    return ""


def probe_libreoffice() -> dict:
    soffice = find_soffice()
    has_uno = False
    try:
        import uno  # noqa: F401
        has_uno = True
    except Exception:
        has_uno = False
    ok = bool(soffice and has_uno)
    return {
        "probe": True,
        "backend": "libreoffice",
        "platform": sys.platform,
        "soffice": soffice,
        "python": sys.executable,
        "uno": has_uno,
        "word": soffice if ok else "",
        "excel": soffice if ok else "",
        "powerpoint": soffice if ok else "",
    }


if "--probe" in sys.argv:
    sys.stdout.write(json.dumps(probe_libreoffice()) + "\n")
    sys.stdout.flush()
    sys.exit(0)

# Import UNO only when actually running as a host (after --probe fast path).
try:
    import uno
    from com.sun.star.beans import PropertyValue
    from com.sun.star.awt import Point as UnoPoint, Size as UnoSize
    from com.sun.star.awt.PosSize import POSSIZE as UNO_POSSIZE
except Exception as exc:
    sys.stdout.write(json.dumps({
        "event": "fatal",
        "error": f"LibreOffice Python UNO module is unavailable ({exc}). Install python3-uno or run with LibreOffice's bundled python."
    }) + "\n")
    sys.stdout.flush()
    sys.exit(1)


# Helpers

SAVE_FILTERS = {
    0: ("MS Word 97", ".doc"),
    16: ("MS Word 2007 XML", ".docx"),
    51: ("Calc MS Excel 2007 XML", ".xlsx"),
    24: ("Impress MS PowerPoint 2007 XML", ".pptx"),
}

PDF_FILTERS = {
    "word": "writer_pdf_Export",
    "excel": "calc_pdf_Export",
    "powerpoint": "impress_pdf_Export",
}


def path_to_file_url(p: str) -> str:
    resolved = str(Path(p).resolve())
    if platform.system() == "Windows":
        resolved = resolved.replace("\\", "/")
        if not resolved.startswith("/"):
            resolved = "/" + resolved
    return "file://" + url_quote(resolved, safe="/:")


def unhex_utf16(hex_str: str) -> str:
    if not hex_str:
        return ""
    if len(hex_str) % 4 != 0 or len(hex_str) > 2_000_000:
        raise ValueError("Invalid UTF-16LE hex payload")
    raw = bytes.fromhex(hex_str)
    text = raw.decode("utf-16le")
    if "\x00" in text:
        raise ValueError("NUL byte in UTF-16LE payload")
    return text


def prop(name: str, value) -> PropertyValue:
    p = PropertyValue()
    p.Name = name
    p.Value = value
    return p


def pick_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def is_path_inside(child: Path, root: Path) -> bool:
    try:
        child.resolve().relative_to(root.resolve())
        return True
    except ValueError:
        return False


def create_windows_kill_job():
    """Create a Win32 Job Object with JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE so child soffice.bin dies cleanly."""
    if platform.system() != "Windows":
        return None
    try:
        k32 = ctypes.windll.kernel32
        k32.CreateJobObjectW.restype = ctypes.c_void_p
        k32.CreateJobObjectW.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p]
        k32.SetInformationJobObject.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_void_p, ctypes.c_uint32]
        k32.SetInformationJobObject.restype = ctypes.c_int
        job = k32.CreateJobObjectW(None, None)
        if not job:
            return None

        class IO_COUNTERS(ctypes.Structure):
            _fields_ = [(n, ctypes.c_uint64) for n in ("ReadOp", "WriteOp", "OtherOp", "ReadTx", "WriteTx", "OtherTx")]

        class BASIC_LIMIT(ctypes.Structure):
            _fields_ = [
                ("PerProcessUserTimeLimit", ctypes.c_int64),
                ("PerJobUserTimeLimit", ctypes.c_int64),
                ("LimitFlags", ctypes.c_uint32),
                ("MinimumWorkingSetSize", ctypes.c_size_t),
                ("MaximumWorkingSetSize", ctypes.c_size_t),
                ("ActiveProcessLimit", ctypes.c_uint32),
                ("Affinity", ctypes.c_size_t),
                ("PriorityClass", ctypes.c_uint32),
                ("SchedulingClass", ctypes.c_uint32),
            ]

        class EXTENDED_LIMIT(ctypes.Structure):
            _fields_ = [
                ("BasicLimitInformation", BASIC_LIMIT),
                ("IoInfo", IO_COUNTERS),
                ("ProcessMemoryLimit", ctypes.c_size_t),
                ("JobMemoryLimit", ctypes.c_size_t),
                ("PeakProcessMemoryUsed", ctypes.c_size_t),
                ("PeakJobMemoryUsed", ctypes.c_size_t),
            ]

        info = EXTENDED_LIMIT()
        info.BasicLimitInformation.LimitFlags = 0x2000  # JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        if not k32.SetInformationJobObject(job, 9, ctypes.byref(info), ctypes.sizeof(info)):
            k32.CloseHandle(job)
            return None
        return job
    except Exception:
        return None


def assign_windows_job(job, pid: int) -> None:
    if not job or not pid or platform.system() != "Windows":
        return
    try:
        k32 = ctypes.windll.kernel32
        k32.OpenProcess.restype = ctypes.c_void_p
        k32.OpenProcess.argtypes = [ctypes.c_uint32, ctypes.c_int, ctypes.c_uint32]
        k32.AssignProcessToJobObject.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        k32.CloseHandle.argtypes = [ctypes.c_void_p]
        # PROCESS_SET_QUOTA (0x0100) | PROCESS_TERMINATE (0x0001)
        hproc = k32.OpenProcess(0x0101, 0, int(pid))
        if hproc:
            try:
                k32.AssignProcessToJobObject(job, hproc)
            finally:
                k32.CloseHandle(hproc)
    except Exception:
        pass


def close_windows_job(job) -> None:
    if not job or platform.system() != "Windows":
        return
    try:
        k32 = ctypes.windll.kernel32
        k32.CloseHandle.argtypes = [ctypes.c_void_p]
        k32.CloseHandle(job)
    except Exception:
        pass


def set_linux_pdeathsig() -> None:
    if platform.system() != "Linux":
        return
    try:
        libc = ctypes.CDLL("libc.so.6")
        PR_SET_PDEATHSIG = 1
        libc.prctl(PR_SET_PDEATHSIG, signal.SIGTERM)
    except Exception:
        pass


# Optional Linux X11 borderless owned-overlay helper (zero pip deps!)

class X11OverlayHelper:
    """
    Lightweight ctypes wrapper over libX11 for Linux X11 / XWayland sessions.
    Never calls XReparentWindow (avoids input-queue deadlocks); uses _MOTIF_WM_HINTS
    to remove titlebars + XSetTransientForHint to keep Z-order above the host IDE window.
    Gracefully degrades to no-op on pure Wayland, macOS, Windows, or headless environments.
    """

    def __init__(self) -> None:
        self.available = False
        self.x11 = None
        self.display = None
        self.root = 0
        self.owner_win = 0
        self.office_win = 0
        self.atom_net_client_list = 0
        self.atom_net_wm_pid = 0
        self.atom_motif = 0
        if platform.system() != "Linux" or not os.environ.get("DISPLAY"):
            return
        try:
            lib = ctypes.CDLL("libX11.so.6")
            lib.XOpenDisplay.argtypes = [ctypes.c_char_p]
            lib.XOpenDisplay.restype = ctypes.c_void_p
            lib.XCloseDisplay.argtypes = [ctypes.c_void_p]
            lib.XDefaultRootWindow.argtypes = [ctypes.c_void_p]
            lib.XDefaultRootWindow.restype = ctypes.c_ulong
            lib.XInternAtom.argtypes = [ctypes.c_void_p, ctypes.c_char_p, ctypes.c_int]
            lib.XInternAtom.restype = ctypes.c_ulong
            lib.XGetWindowProperty.argtypes = [
                ctypes.c_void_p, ctypes.c_ulong, ctypes.c_ulong,
                ctypes.c_long, ctypes.c_long, ctypes.c_int, ctypes.c_ulong,
                ctypes.POINTER(ctypes.c_ulong), ctypes.POINTER(ctypes.c_int),
                ctypes.POINTER(ctypes.c_ulong), ctypes.POINTER(ctypes.c_ulong),
                ctypes.POINTER(ctypes.c_void_p),
            ]
            lib.XGetWindowProperty.restype = ctypes.c_int
            lib.XFree.argtypes = [ctypes.c_void_p]
            lib.XChangeProperty.argtypes = [
                ctypes.c_void_p, ctypes.c_ulong, ctypes.c_ulong, ctypes.c_ulong,
                ctypes.c_int, ctypes.c_int, ctypes.c_void_p, ctypes.c_int,
            ]
            lib.XSetTransientForHint.argtypes = [ctypes.c_void_p, ctypes.c_ulong, ctypes.c_ulong]
            lib.XMoveResizeWindow.argtypes = [
                ctypes.c_void_p, ctypes.c_ulong,
                ctypes.c_int, ctypes.c_int, ctypes.c_uint, ctypes.c_uint,
            ]
            lib.XMapWindow.argtypes = [ctypes.c_void_p, ctypes.c_ulong]
            lib.XUnmapWindow.argtypes = [ctypes.c_void_p, ctypes.c_ulong]
            lib.XRaiseWindow.argtypes = [ctypes.c_void_p, ctypes.c_ulong]
            lib.XFlush.argtypes = [ctypes.c_void_p]

            dpy = lib.XOpenDisplay(None)
            if not dpy:
                return
            self.x11 = lib
            self.display = dpy
            self.root = lib.XDefaultRootWindow(dpy)
            self.atom_net_client_list = lib.XInternAtom(dpy, b"_NET_CLIENT_LIST", 0)
            self.atom_net_wm_pid = lib.XInternAtom(dpy, b"_NET_WM_PID", 0)
            self.atom_motif = lib.XInternAtom(dpy, b"_MOTIF_WM_HINTS", 0)
            self.available = True
        except Exception:
            self.available = False

    def _get_ulong_prop(self, win: int, atom: int) -> list[int]:
        if not self.available or not win or not atom:
            return []
        actual_type = ctypes.c_ulong(0)
        actual_fmt = ctypes.c_int(0)
        nitems = ctypes.c_ulong(0)
        bytes_after = ctypes.c_ulong(0)
        prop_ptr = ctypes.c_void_p(0)
        rc = self.x11.XGetWindowProperty(
            self.display, win, atom, 0, 1024, 0, 0,
            ctypes.byref(actual_type), ctypes.byref(actual_fmt),
            ctypes.byref(nitems), ctypes.byref(bytes_after),
            ctypes.byref(prop_ptr),
        )
        if rc != 0 or not prop_ptr.value:
            return []
        try:
            arr = (ctypes.c_ulong * nitems.value).from_address(prop_ptr.value)
            return [int(arr[i]) for i in range(nitems.value)]
        finally:
            self.x11.XFree(prop_ptr)

    def find_window_by_pid(self, target_pid: int) -> int:
        if not self.available or not target_pid:
            return 0
        clients = self._get_ulong_prop(self.root, self.atom_net_client_list)
        for win in reversed(clients):
            pids = self._get_ulong_prop(win, self.atom_net_wm_pid)
            if pids and pids[0] == target_pid:
                return win
        return 0

    def set_decorations(self, win: int, decorated: bool) -> None:
        if not self.available or not win or not self.atom_motif:
            return
        # MotifWmHints { flags=2 (MWM_HINTS_DECORATIONS), functions=0, decorations=1|0, input_mode=0, status=0 }
        hints = (ctypes.c_ulong * 5)(2, 0, 1 if decorated else 0, 0, 0)
        PropModeReplace = 0
        self.x11.XChangeProperty(
            self.display, win, self.atom_motif, self.atom_motif,
            32, PropModeReplace, ctypes.byref(hints), 5,
        )

    def dock(self, office_pid: int, x: int, y: int, w: int, h: int, visible: bool) -> bool:
        if not self.available:
            return False
        win = self.find_window_by_pid(office_pid)
        if not win:
            return False
        self.office_win = win
        self.set_decorations(win, False)
        if visible:
            self.x11.XMoveResizeWindow(self.display, win, int(x), int(y), max(80, int(w)), max(80, int(h)))
            self.x11.XMapWindow(self.display, win)
            self.x11.XRaiseWindow(self.display, win)
        else:
            self.x11.XUnmapWindow(self.display, win)
        self.x11.XFlush(self.display)
        return True

    def popout(self, office_pid: int, visible: bool) -> bool:
        if not self.available:
            return False
        win = self.office_win or self.find_window_by_pid(office_pid)
        if not win:
            return False
        self.office_win = win
        self.set_decorations(win, True)
        self.x11.XSetTransientForHint(self.display, win, 0)
        if visible:
            self.x11.XMoveResizeWindow(self.display, win, 120, 80, 1200, 820)
            self.x11.XMapWindow(self.display, win)
            self.x11.XRaiseWindow(self.display, win)
        else:
            self.x11.XUnmapWindow(self.display, win)
        self.x11.XFlush(self.display)
        return True

    def hide(self) -> None:
        if self.available and self.office_win:
            self.x11.XUnmapWindow(self.display, self.office_win)
            self.x11.XFlush(self.display)

    def close(self) -> None:
        if self.available and self.display:
            try:
                self.x11.XCloseDisplay(self.display)
            except Exception:
                pass
            self.display = None
            self.available = False


# LibreOffice UNO Session Host

class LibreOfficeHost:
    def __init__(self, kind: str, session_root: Path, files_root: Path) -> None:
        self.kind = kind
        self.session_root = session_root.resolve()
        self.files_root = files_root.resolve()
        self.save_format = {"word": 16, "excel": 51, "powerpoint": 24}[kind]
        self.soffice_bin = find_soffice()
        if not self.soffice_bin:
            raise RuntimeError("LibreOffice (soffice) executable not found")

        self.log_path = self.session_root / "office-host.jsonl"
        self.out_lock = threading.Lock()
        self.cmd_lock = threading.Lock()

        self.proc: subprocess.Popen | None = None
        self.win_job = None
        self.port = pick_free_port()
        self.desktop = None
        self.doc = None
        self.active_input: Path | None = None

        self.mode = "hidden"  # hidden | docked | popout
        self.visible = False
        self.last_dirty = False
        self.last_rect = None  # (left, top, right, bottom)
        self.last_hb_ts = 0.0
        self.has_received_hb = False
        self.stopping = False
        self.has_gui = self._detect_gui()
        self.x11 = X11OverlayHelper()

    @staticmethod
    def _detect_gui() -> bool:
        if platform.system() in ("Windows", "Darwin"):
            return True
        return bool(os.environ.get("DISPLAY") or os.environ.get("WAYLAND_DISPLAY"))

    def emit(self, payload: dict) -> None:
        line = json.dumps(payload, ensure_ascii=False) + "\n"
        with self.out_lock:
            sys.stdout.write(line)
            sys.stdout.flush()
            try:
                with open(self.log_path, "a", encoding="utf-8") as f:
                    f.write(line)
            except Exception:
                pass

    def emit_event(self, name: str, **extra) -> None:
        self.emit({"event": name, **extra})

    def scoped_path(self, hex_str: str) -> Path:
        raw = unhex_utf16(hex_str)
        p = Path(raw).resolve()
        if not is_path_inside(p, self.files_root):
            raise ValueError("Path outside the editor session root")
        return p

    def start_office(self) -> None:
        if self.desktop is not None and self.proc and self.proc.poll() is None:
            return
        profile_dir = self.session_root / "lo-profile"
        profile_dir.mkdir(parents=True, exist_ok=True)

        args = [
            self.soffice_bin,
            f"-env:UserInstallation={path_to_file_url(str(profile_dir))}",
            f"--accept=socket,host=127.0.0.1,port={self.port};urp;StarOffice.ComponentContext",
            "--norestore",
            "--nologo",
            "--nodefault",
            "--nofirststartwizard",
            "--invisible" if self.has_gui else "--headless",
        ]

        popen_kwargs: dict = {
            "cwd": str(self.session_root),
            "stdout": subprocess.DEVNULL,
            "stderr": subprocess.DEVNULL,
        }
        if platform.system() != "Windows":
            popen_kwargs["preexec_fn"] = lambda: (os.setsid(), set_linux_pdeathsig())
        else:
            popen_kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)

        self.win_job = create_windows_kill_job()
        self.proc = subprocess.Popen(args, **popen_kwargs)
        assign_windows_job(self.win_job, self.proc.pid)
        self.emit_event("office_started", pid=self.proc.pid, executable=os.path.basename(self.soffice_bin), backend="libreoffice")

        local_ctx = uno.getComponentContext()
        resolver = local_ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.bridge.UnoUrlResolver", local_ctx
        )
        conn_str = f"uno:socket,host=127.0.0.1,port={self.port};urp;StarOffice.ComponentContext"
        deadline = time.monotonic() + 30.0
        ctx = None
        last_err = None
        while time.monotonic() < deadline:
            rc = self.proc.poll()
            # On Windows, soffice.exe is a launcher that spawns soffice.bin inside our Job Object and exits 0.
            if rc is not None and rc not in (0, 81):
                raise RuntimeError(f"LibreOffice exited prematurely (code={rc})")
            try:
                ctx = resolver.resolve(conn_str)
                break
            except Exception as err:
                last_err = err
                time.sleep(0.15)
        if ctx is None:
            raise RuntimeError(f"Timed out connecting to LibreOffice UNO socket: {last_err}")

        smgr = ctx.ServiceManager
        self.desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)

    def stop_office(self) -> None:
        self.close_document(permit_discard=True)
        if self.desktop is not None:
            try:
                self.desktop.terminate()
            except Exception:
                pass
            self.desktop = None
        if self.proc is not None:
            try:
                self.proc.wait(timeout=2.0)
            except Exception:
                try:
                    if platform.system() != "Windows":
                        os.killpg(os.getpgid(self.proc.pid), signal.SIGTERM)
                    else:
                        self.proc.terminate()
                    self.proc.wait(timeout=2.0)
                except Exception:
                    try:
                        self.proc.kill()
                    except Exception:
                        pass
            self.proc = None
        if self.win_job:
            close_windows_job(self.win_job)
            self.win_job = None
        self.x11.close()
        self.emit_event("office_stopped")

    def _container_window(self):
        if not self.doc:
            return None
        try:
            ctrl = self.doc.getCurrentController()
            if not ctrl:
                return None
            frame = ctrl.getFrame()
            return frame.getContainerWindow() if frame else None
        except Exception:
            return None

    def _set_visible(self, visible: bool, rect: tuple[int, int, int, int] | None = None) -> None:
        self.visible = bool(visible)
        if not self.has_gui:
            return
        win = self._container_window()
        if win is not None:
            try:
                if visible and rect:
                    l, t, r, b = rect
                    win.setPosSize(int(l), int(t), max(80, int(r - l)), max(80, int(b - t)), UNO_POSSIZE)
                win.setVisible(bool(visible))
            except Exception:
                pass
        if self.proc and self.x11.available:
            if not visible:
                self.x11.hide()
            elif self.mode == "popout":
                self.x11.popout(self.proc.pid, True)
            elif rect:
                l, t, r, b = rect
                self.x11.dock(self.proc.pid, l, t, r - l, b - t, True)

    def is_dirty(self) -> bool:
        if not self.doc:
            return False
        try:
            return bool(self.doc.isModified())
        except Exception:
            return False

    def open_document(self, file_path: Path, fmt: int) -> dict:
        if self.doc is not None:
            raise RuntimeError("Close the active document first")
        if fmt not in SAVE_FILTERS:
            raise ValueError(f"Unsupported format code: {fmt}")
        _, expected_ext = SAVE_FILTERS[fmt]
        if file_path.suffix.lower() != expected_ext:
            raise ValueError("File extension does not match the selected editor")

        self.save_format = fmt
        self.active_input = file_path
        self.start_office()

        # Load with MacroExecutionMode=0 (NEVER_EXECUTE) and Hidden until docked/popout!
        load_props = (
            prop("Hidden", True),
            prop("MacroExecutionMode", 0),
            prop("ReadOnly", False),
            prop("UpdateDocMode", 0),
        )
        self.doc = self.desktop.loadComponentFromURL(
            path_to_file_url(str(file_path)), "_blank", 0, load_props
        )
        if self.doc is None:
            raise RuntimeError(f"LibreOffice failed to open: {file_path}")
        try:
            self.doc.setModified(False)
        except Exception:
            pass
        self.last_dirty = False
        self.mode = "hidden"
        self.visible = False
        self.emit_event("document_opened", officePid=self.proc.pid if self.proc else 0, backend="libreoffice")
        return self.stats_dict()

    def close_document(self, permit_discard: bool) -> None:
        if self.doc is None:
            return
        if not permit_discard and self.is_dirty():
            raise RuntimeError("Unsaved changes: close refused")
        self._set_visible(False)
        try:
            self.doc.setModified(False)
        except Exception:
            pass
        try:
            self.doc.close(True)
        except Exception:
            try:
                self.doc.dispose()
            except Exception:
                pass
        self.doc = None
        self.active_input = None
        self.last_dirty = False
        self.mode = "hidden"
        self.visible = False

    def fast_stats_dict(self) -> dict:
        if self.doc is None:
            return {"open": False}
        return {
            "open": True,
            "dirty": self.last_dirty,
            "officePid": self.proc.pid if self.proc else 0,
            "mode": self.mode,
            "visible": self.visible,
            "backend": "libreoffice",
        }

    def stats_dict(self) -> dict:
        if self.doc is None:
            return {"open": False}
        res = {
            "open": True,
            "dirty": self.is_dirty(),
            "officePid": self.proc.pid if self.proc else 0,
            "mode": self.mode,
            "visible": self.visible,
            "backend": "libreoffice",
        }
        try:
            if self.kind == "word":
                tables = self.doc.getTextTables()
                res["Tables"] = int(tables.getCount()) if tables else 0
                try:
                    ctrl = self.doc.getCurrentController()
                    res["pages"] = int(getattr(ctrl, "PageCount", 1))
                except Exception:
                    res["pages"] = 1
                try:
                    text = self.doc.getText().getString()
                    res["Paragraphs"] = len([ln for ln in text.splitlines() if ln.strip()]) or 1
                except Exception:
                    res["Paragraphs"] = 1
                try:
                    objs = self.doc.getEmbeddedObjects()
                    omaths = 0
                    for i in range(objs.getCount()):
                        try:
                            o = objs.getByIndex(i)
                            if o.getExtendedControlOverEmbeddedObject():
                                clsid = str(getattr(o, "CLSID", ""))
                                if clsid.lower() == "078b7aba-54fc-457f-8551-6147e776a997":
                                    omaths += 1
                        except Exception:
                            pass
                    res["OMaths"] = omaths
                except Exception:
                    res["OMaths"] = 0
            elif self.kind == "excel":
                sheets = self.doc.getSheets()
                names = list(sheets.getElementNames())
                res["sheets"] = len(names)
                res["sheetNames"] = names
                try:
                    active = self.doc.getCurrentController().getActiveSheet()
                    res["activeSheet"] = str(active.getName())
                except Exception:
                    res["activeSheet"] = names[0] if names else ""
            else:
                pages = self.doc.getDrawPages()
                res["slides"] = int(pages.getCount()) if pages else 0
        except Exception:
            pass
        return res

    def read_selection(self) -> dict:
        if self.doc is None:
            return {"open": False, "text": ""}
        if self.kind == "word":
            text = ""
            try:
                sel = self.doc.getCurrentController().getSelection()
                if sel and sel.getCount() > 0:
                    text = str(sel.getByIndex(0).getString() or "")
            except Exception:
                pass
            return {"kind": "word", "start": 0, "end": len(text), "text": text}
        if self.kind == "excel":
            sheet_name = ""
            addr = ""
            lines: list[str] = []
            try:
                ctrl = self.doc.getCurrentController()
                sheet = ctrl.getActiveSheet()
                sheet_name = str(sheet.getName())
                sel = ctrl.getSelection()
                if hasattr(sel, "getRangeAddress"):
                    ra = sel.getRangeAddress()
                    addr = str(getattr(sel, "AbsoluteName", ""))
                    r_count = min(50, ra.EndRow - ra.StartRow + 1)
                    c_count = min(20, ra.EndColumn - ra.StartColumn + 1)
                    for r in range(r_count):
                        row_vals = []
                        for c in range(c_count):
                            cell = sheet.getCellByPosition(ra.StartColumn + c, ra.StartRow + r)
                            row_vals.append(str(cell.getString() or ""))
                        lines.append("\t".join(row_vals))
            except Exception:
                pass
            return {"kind": "excel", "sheet": sheet_name, "address": addr, "text": "\n".join(lines)}
        # PowerPoint / Impress
        slide_idx = 1
        text = ""
        try:
            ctrl = self.doc.getCurrentController()
            cur_page = ctrl.getCurrentPage()
            pages = self.doc.getDrawPages()
            for i in range(pages.getCount()):
                if pages.getByIndex(i) == cur_page:
                    slide_idx = i + 1
                    break
            sel = ctrl.getSelection()
            if sel and hasattr(sel, "getCount") and sel.getCount() > 0:
                sh = sel.getByIndex(0)
                if hasattr(sh, "getString"):
                    text = str(sh.getString() or "")
        except Exception:
            pass
        return {"kind": "powerpoint", "slide": slide_idx, "text": text}

    def read_content(self, max_chars: int) -> dict:
        if self.doc is None:
            return {"open": False}
        max_chars = max(256, min(200_000, int(max_chars)))
        if self.kind == "word":
            text = str(self.doc.getText().getString() or "")
            truncated = len(text) > max_chars
            if truncated:
                text = text[:max_chars]
            return {"kind": "word", "truncated": truncated, "text": text}
        if self.kind == "excel":
            sheet = self.doc.getCurrentController().getActiveSheet()
            sheet_name = str(sheet.getName())
            cursor = sheet.createCursor()
            cursor.gotoStartOfUsedArea(False)
            cursor.gotoEndOfUsedArea(True)
            ra = cursor.getRangeAddress()
            total_r = ra.EndRow - ra.StartRow + 1
            total_c = ra.EndColumn - ra.StartColumn + 1
            lim_r = min(100, total_r)
            lim_c = min(26, total_c)
            rows = []
            for r in range(lim_r):
                row_vals = []
                for c in range(lim_c):
                    cell = sheet.getCellByPosition(ra.StartColumn + c, ra.StartRow + r)
                    txt = str(cell.getString() or "")
                    if not txt:
                        val = cell.getValue()
                        if val != 0:
                            txt = str(val)
                    row_vals.append(txt)
                rows.append(row_vals)
            return {
                "kind": "excel",
                "sheet": sheet_name,
                "address": str(getattr(cursor, "AbsoluteName", "")),
                "startRow": int(ra.StartRow + 1),
                "startCol": int(ra.StartColumn + 1),
                "totalRows": int(total_r),
                "totalCols": int(total_c),
                "truncated": bool(total_r > lim_r or total_c > lim_c),
                "rows": rows,
            }
        # Impress
        pages = self.doc.getDrawPages()
        slides = []
        for i in range(pages.getCount()):
            page = pages.getByIndex(i)
            parts = []
            for j in range(page.getCount()):
                sh = page.getByIndex(j)
                if hasattr(sh, "getString"):
                    t = str(sh.getString() or "").strip()
                    if t:
                        parts.append(t)
            slides.append({"index": i + 1, "text": "\n".join(parts)})
        return {"kind": "powerpoint", "slides": slides}

    def edit_word_replace_selection(self, text: str) -> dict:
        ctrl = self.doc.getCurrentController()
        sel = ctrl.getSelection()
        if sel and sel.getCount() > 0:
            sel.getByIndex(0).setString(text)
        else:
            t = self.doc.getText()
            t.insertString(t.getEnd(), text, False)
        return self.stats_dict()

    def edit_word_insert_after(self, text: str) -> dict:
        t = self.doc.getText()
        t.insertString(t.getEnd(), text, False)
        return self.stats_dict()

    def edit_word_find_replace(self, find_text: str, replace_text: str, replace_all: bool) -> dict:
        desc = self.doc.createReplaceDescriptor()
        desc.setSearchString(find_text)
        desc.setReplaceString(replace_text)
        if replace_all:
            count = int(self.doc.replaceAll(desc))
            return {"replaced": count > 0, "count": count, "dirty": self.is_dirty()}
        found = self.doc.findFirst(desc)
        if found is not None:
            found.setString(replace_text)
            return {"replaced": True, "count": 1, "dirty": self.is_dirty()}
        return {"replaced": False, "count": 0, "dirty": self.is_dirty()}

    def edit_excel_set_cell(self, sheet_name: str, cell_ref: str, val: str) -> dict:
        if sheet_name:
            sheet = self.doc.getSheets().getByName(sheet_name)
        else:
            sheet = self.doc.getCurrentController().getActiveSheet()
        cell = sheet.getCellRangeByName(cell_ref)
        if val.startswith("="):
            cell.setFormula(val)
        else:
            try:
                num = float(val)
                cell.setValue(num)
            except ValueError:
                cell.setString(val)
        try:
            self.doc.calculate()
        except Exception:
            pass
        return self.stats_dict()

    def edit_ppt_replace_text(self, slide_idx: int, find_text: str, replace_text: str) -> dict:
        pages = self.doc.getDrawPages()
        page = pages.getByIndex(slide_idx - 1)
        replaced = 0
        for j in range(page.getCount()):
            sh = page.getByIndex(j)
            if hasattr(sh, "getString") and hasattr(sh, "setString"):
                cur = str(sh.getString() or "")
                if find_text and find_text in cur:
                    cnt = cur.count(find_text)
                    sh.setString(cur.replace(find_text, replace_text))
                    replaced += cnt
        return {"replacedCount": replaced, "dirty": self.is_dirty()}

    def edit_ppt_add_textbox(self, slide_idx: int, text: str) -> dict:
        pages = self.doc.getDrawPages()
        page = pages.getByIndex(slide_idx - 1)
        shape = self.doc.createInstance("com.sun.star.drawing.TextShape")
        shape.setPosition(UnoPoint(1500, 1500))
        shape.setSize(UnoSize(18000, 2500))
        page.add(shape)
        shape.setString(text)
        return self.stats_dict()

    def snapshot(self, out_path: Path, keep_dirty: bool) -> dict:
        filter_name, _ = SAVE_FILTERS[self.save_format]
        self.doc.storeToURL(
            path_to_file_url(str(out_path)),
            (prop("FilterName", filter_name), prop("Overwrite", True)),
        )
        try:
            self.doc.setModified(bool(keep_dirty))
        except Exception:
            pass
        self.last_dirty = bool(keep_dirty)
        return {"written": True}

    def export_pdf(self, out_path: Path) -> dict:
        pdf_filter = PDF_FILTERS[self.kind]
        self.doc.storeToURL(
            path_to_file_url(str(out_path)),
            (prop("FilterName", pdf_filter), prop("Overwrite", True)),
        )
        return {"exported": True}

    @staticmethod
    def _parse_rgb_hex(color_hex: str) -> int | None:
        s = (color_hex or "").strip().lstrip("#")
        if len(s) != 6:
            return None
        try:
            return int(s, 16)
        except ValueError:
            return None

    @staticmethod
    def _parse_grid(raw: str) -> list[list[str]]:
        if not raw:
            return []
        return [row.split("\x1f") for row in raw.split("\x1e")]

    @staticmethod
    def _png_dimensions(path: Path) -> tuple[int, int]:
        try:
            with open(path, "rb") as f:
                head = f.read(24)
            if len(head) >= 24 and head[:8] == b"\x89PNG\r\n\x1a\n":
                w, h = struct.unpack(">II", head[16:24])
                return int(w), int(h)
        except Exception:
            pass
        return 0, 0

    def capture_screenshot(self, out_path: Path, area: str = "window") -> dict:
        if self.doc is None:
            raise RuntimeError("Document is not open")
        # Direct LibreOffice PNG export for Writer & Impress (works headless + GUI on Linux/macOS/Windows).
        png_filter = {
            "word": "writer_png_Export",
            "powerpoint": "impress_png_Export",
            "excel": "calc_png_Export",
        }.get(self.kind, "")
        exported = False
        if png_filter:
            try:
                filter_data = (
                    prop("PixelWidth", 1280),
                    prop("Compression", 6),
                )
                self.doc.storeToURL(
                    path_to_file_url(str(out_path)),
                    (
                        prop("FilterName", png_filter),
                        prop("Overwrite", True),
                        prop("FilterData", uno.Any("[]com.sun.star.beans.PropertyValue", filter_data)),
                    ),
                )
                if out_path.is_file() and out_path.stat().st_size > 100:
                    exported = True
            except Exception:
                exported = False

        if not exported:
            # Universal fallback (especially for Calc where calc_png_Export may not exist):
            # export page 1 to PDF and rasterize with pdftoppm if available.
            pdftoppm = shutil.which("pdftoppm")
            if not pdftoppm:
                raise RuntimeError(
                    f"PNG export filter ({png_filter}) is unavailable in this LibreOffice build and 'pdftoppm' (poppler-utils) was not found."
                )
            tmp_pdf = out_path.with_suffix(".tmp.pdf")
            tmp_prefix = str(out_path.with_suffix("")) + "_p"
            try:
                self.export_pdf(tmp_pdf)
                subprocess.run(
                    [pdftoppm, "-png", "-f", "1", "-l", "1", "-r", "150", "-singlefile", str(tmp_pdf), tmp_prefix],
                    check=True,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    timeout=20,
                )
                produced = Path(tmp_prefix + ".png")
                if not produced.is_file():
                    raise RuntimeError("pdftoppm produced no PNG output")
                produced.replace(out_path)
            finally:
                try:
                    tmp_pdf.unlink(missing_ok=True)
                except Exception:
                    pass

        w, h = self._png_dimensions(out_path)
        return {"captured": True, "width": w, "height": h, "area": area, "backend": "libreoffice"}

    def navigate(self, target: str, arg1: str, arg2: str) -> dict:
        if self.doc is None:
            raise RuntimeError("Document is not open")
        ctrl = self.doc.getCurrentController()
        if self.kind == "word":
            vc = ctrl.getViewCursor()
            if target == "start":
                vc.gotoStart(False)
                return {"navigated": True, "kind": "word", "target": "start", "page": int(vc.getPage())}
            if target == "end":
                vc.gotoEnd(False)
                return {"navigated": True, "kind": "word", "target": "end", "page": int(vc.getPage())}
            if target == "page":
                page_num = max(1, int(arg1 or "1"))
                vc.jumpToPage(page_num)
                return {"navigated": True, "kind": "word", "target": "page", "page": int(vc.getPage())}
            if target == "paragraph":
                idx = max(1, int(arg1 or "1"))
                enum = self.doc.getText().createEnumeration()
                cur = 0
                last_para = None
                while enum.hasMoreElements():
                    el = enum.nextElement()
                    if el.supportsService("com.sun.star.text.Paragraph"):
                        cur += 1
                        last_para = el
                        if cur == idx:
                            break
                if last_para is None:
                    return {"navigated": False, "kind": "word", "target": "paragraph"}
                vc.gotoRange(last_para.getStart(), False)
                vc.gotoRange(last_para.getEnd(), True)
                txt = str(last_para.getString() or "")[:240]
                return {"navigated": True, "kind": "word", "target": "paragraph", "paragraph": cur, "text": txt}
            if target == "find":
                if not arg1:
                    raise ValueError("navigate find requires non-empty text")
                desc = self.doc.createSearchDescriptor()
                desc.setSearchString(arg1)
                found = self.doc.findFirst(desc)
                if found is None:
                    return {"navigated": False, "found": False, "kind": "word", "target": "find"}
                vc.gotoRange(found.getStart(), False)
                vc.gotoRange(found.getEnd(), True)
                return {
                    "navigated": True,
                    "found": True,
                    "kind": "word",
                    "target": "find",
                    "page": int(vc.getPage()),
                    "text": str(found.getString() or ""),
                }
            raise ValueError(f"Unsupported Word navigate target: {target}")
        if self.kind == "excel":
            if target == "sheet":
                sheet = self.doc.getSheets().getByName(arg1)
                ctrl.setActiveSheet(sheet)
                return {"navigated": True, "kind": "excel", "target": "sheet", "sheet": str(sheet.getName())}
            if target == "cell":
                sheet = self.doc.getSheets().getByName(arg1) if arg1 else ctrl.getActiveSheet()
                ctrl.setActiveSheet(sheet)
                rng = sheet.getCellRangeByName(arg2)
                ctrl.select(rng)
                return {
                    "navigated": True,
                    "kind": "excel",
                    "target": "cell",
                    "sheet": str(sheet.getName()),
                    "address": str(getattr(rng, "AbsoluteName", arg2)),
                }
            raise ValueError(f"Unsupported Excel navigate target: {target}")
        if target == "slide":
            pages = self.doc.getDrawPages()
            total = int(pages.getCount())
            idx = max(1, min(total, int(arg1 or "1")))
            ctrl.setCurrentPage(pages.getByIndex(idx - 1))
            return {"navigated": True, "kind": "powerpoint", "target": "slide", "slide": idx, "totalSlides": total}
        raise ValueError(f"Unsupported PowerPoint navigate target: {target}")

    def edit_word_format_selection(
        self, bold: str, italic: str, underline: str, font_name: str, font_size: str, color_hex: str, align: str, style_name: str,
        keep_with_next: str = "-1", line_spacing: str = "-1", space_before: str = "-1", space_after: str = "-1", first_line_cm: str = "-1", list_type: str = ""
    ) -> dict:
        ctrl = self.doc.getCurrentController()
        sel = ctrl.getSelection()
        target = sel.getByIndex(0) if (sel and sel.getCount() > 0) else ctrl.getViewCursor()
        if bold in ("0", "1"):
            target.CharWeight = 150.0 if bold == "1" else 100.0
        if italic in ("0", "1"):
            target.CharPosture = uno.Enum("com.sun.star.awt.FontSlant", "ITALIC" if italic == "1" else "NONE")
        if underline in ("0", "1"):
            target.CharUnderline = 1 if underline == "1" else 0
        if font_name:
            target.CharFontName = font_name
        if font_size and font_size != "-1":
            pt = float(font_size)
            if 4.0 <= pt <= 200.0:
                target.CharHeight = pt
        rgb = self._parse_rgb_hex(color_hex)
        if rgb is not None:
            target.CharColor = rgb
        if align in ("left", "center", "right", "justify"):
            amap = {"left": 0, "right": 1, "justify": 2, "center": 3}
            target.ParaAdjust = amap[align]
        if style_name:
            try:
                target.ParaStyleName = style_name
            except Exception:
                pass
        if keep_with_next in ("0", "1"):
            try:
                target.ParaKeepTogether = keep_with_next == "1"
            except Exception:
                pass
        if space_before and space_before != "-1":
            try:
                target.ParaTopMargin = int(float(space_before) * 35.2778)
            except Exception:
                pass
        if space_after and space_after != "-1":
            try:
                target.ParaBottomMargin = int(float(space_after) * 35.2778)
            except Exception:
                pass
        if first_line_cm and first_line_cm != "-1":
            try:
                target.ParaFirstLineIndent = int(float(first_line_cm) * 1000)
            except Exception:
                pass
        return self.stats_dict()

    def edit_word_insert_hyperlink(self, url: str, display_text: str, find_text: str) -> dict:
        target = None
        if find_text:
            desc = self.doc.createSearchDescriptor()
            desc.setSearchString(find_text)
            found = self.doc.findFirst(desc)
            if found is None:
                raise RuntimeError("Target text for hyperlink not found in document")
            target = found
            if display_text:
                target.setString(display_text)
        else:
            ctrl = self.doc.getCurrentController()
            vc = ctrl.getViewCursor()
            txt = display_text or url
            vc.setString(txt)
            target = vc
        try:
            target.HyperLinkURL = url
        except Exception:
            pass
        return {"hyperlinkAdded": True, "dirty": True}

    def edit_word_table_edit(
        self, table_index: int, sub: str, row_idx: int, col_idx: int, text: str, values_raw: str,
        col_widths_csv: str, auto_fit: str, bold_flag: str, bg_hex: str, fg_hex: str
    ) -> dict:
        tables = self.doc.getTextTables()
        if table_index < 1 or table_index > tables.getCount():
            raise RuntimeError("Table index out of range")
        tbl = tables.getByIndex(table_index - 1)
        if sub == "add_row":
            rows = tbl.getRows()
            rows.insertByIndex(rows.getCount(), 1)
            new_r = rows.getCount() - 1
            vals = values_raw.split("\x1f") if values_raw else []
            for c, val in enumerate(vals):
                if c < tbl.getColumns().getCount():
                    tbl.getCellByPosition(c, new_r).setString(val)
        elif sub == "delete_row":
            rows = tbl.getRows()
            idx = (row_idx - 1) if (1 <= row_idx <= rows.getCount()) else (rows.getCount() - 1)
            rows.removeByIndex(idx, 1)
        elif sub == "set_cell":
            tbl.getCellByPosition(col_idx - 1, row_idx - 1).setString(text)
        elif sub == "style_row":
            r0 = max(0, row_idx - 1)
            bg = self._parse_rgb_hex(bg_hex)
            fg = self._parse_rgb_hex(fg_hex)
            for c in range(tbl.getColumns().getCount()):
                cell = tbl.getCellByPosition(c, r0)
                if bg is not None:
                    cell.BackColor = bg
                cur = cell.getText().createTextCursor()
                cur.gotoStart(False)
                cur.gotoEnd(True)
                if bold_flag in ("0", "1"):
                    cur.CharWeight = 150.0 if bold_flag == "1" else 100.0
                if fg is not None:
                    cur.CharColor = fg
        return self.stats_dict()

    def edit_word_add_comment(self, find_text: str, comment_text: str) -> dict:
        text_obj = self.doc.getText()
        anchor = None
        if find_text:
            desc = self.doc.createSearchDescriptor()
            desc.setSearchString(find_text)
            found = self.doc.findFirst(desc)
            if found is None:
                raise RuntimeError("Target text for comment not found in document")
            anchor = found
        else:
            ctrl = self.doc.getCurrentController()
            sel = ctrl.getSelection()
            anchor = sel.getByIndex(0) if (sel and sel.getCount() > 0) else ctrl.getViewCursor()
        ann = self.doc.createInstance("com.sun.star.text.textfield.Annotation")
        ann.Author = "DocPane"
        ann.Content = comment_text
        text_obj.insertTextContent(anchor, ann, False)
        return {"commentAdded": True, "dirty": self.is_dirty()}

    def edit_word_track_changes(self, enabled: bool) -> dict:
        self.doc.RecordChanges = bool(enabled)
        try:
            self.doc.ShowChanges = True
        except Exception:
            pass
        return {"trackChanges": bool(enabled)}

    def edit_word_insert_table(self, rows: int, cols: int, raw_grid: str) -> dict:
        rows = max(1, min(100, int(rows)))
        cols = max(1, min(30, int(cols)))
        grid = self._parse_grid(raw_grid)
        tbl = self.doc.createInstance("com.sun.star.text.TextTable")
        tbl.initialize(rows, cols)
        text_obj = self.doc.getText()
        try:
            cursor = self.doc.getCurrentController().getViewCursor()
        except Exception:
            cursor = text_obj.getEnd()
        text_obj.insertTextContent(cursor, tbl, False)
        for r in range(min(rows, len(grid))):
            for c in range(min(cols, len(grid[r]))):
                tbl.getCellByPosition(c, r).setString(grid[r][c])
        return self.stats_dict()

    def edit_excel_set_range(self, sheet_name: str, start_cell: str, raw_grid: str) -> dict:
        sheet = self.doc.getSheets().getByName(sheet_name) if sheet_name else self.doc.getCurrentController().getActiveSheet()
        anchor = sheet.getCellRangeByName(start_cell).getRangeAddress()
        grid = self._parse_grid(raw_grid)
        written = 0
        for r_idx, row in enumerate(grid):
            for c_idx, val in enumerate(row):
                cell = sheet.getCellByPosition(anchor.StartColumn + c_idx, anchor.StartRow + r_idx)
                if val.startswith("="):
                    cell.setFormula(val)
                else:
                    try:
                        cell.setValue(float(val))
                    except ValueError:
                        cell.setString(val)
                written += 1
        try:
            self.doc.calculate()
        except Exception:
            pass
        return {"writtenCells": written, "dirty": True}

    def edit_excel_format_range(
        self, sheet_name: str, range_ref: str, bold: str, italic: str, fg_hex: str, bg_hex: str, num_fmt: str, auto_fit: bool
    ) -> dict:
        sheet = self.doc.getSheets().getByName(sheet_name) if sheet_name else self.doc.getCurrentController().getActiveSheet()
        rng = sheet.getCellRangeByName(range_ref)
        if bold in ("0", "1"):
            rng.CharWeight = 150.0 if bold == "1" else 100.0
        if italic in ("0", "1"):
            rng.CharPosture = uno.Enum("com.sun.star.awt.FontSlant", "ITALIC" if italic == "1" else "NONE")
        fg = self._parse_rgb_hex(fg_hex)
        if fg is not None:
            rng.CharColor = fg
        bg = self._parse_rgb_hex(bg_hex)
        if bg is not None:
            rng.CellBackColor = bg
        if num_fmt:
            try:
                nf = self.doc.getNumberFormats()
                locale = uno.createUnoStruct("com.sun.star.lang.Locale")
                key = nf.queryKey(num_fmt, locale, True)
                if key == -1:
                    key = nf.addNew(num_fmt, locale)
                rng.NumberFormat = key
            except Exception:
                pass
        if auto_fit:
            try:
                cols = rng.getColumns()
                for i in range(cols.getCount()):
                    cols.getByIndex(i).OptimalWidth = True
            except Exception:
                pass
        return {"formatted": True, "dirty": True}

    def edit_ppt_add_slide(self, title_text: str, body_text: str) -> dict:
        pages = self.doc.getDrawPages()
        idx = int(pages.getCount())
        page = pages.insertNewByIndex(idx)
        if title_text:
            sh = self.doc.createInstance("com.sun.star.drawing.TextShape")
            sh.setPosition(UnoPoint(1500, 1200))
            sh.setSize(UnoSize(25000, 2500))
            page.add(sh)
            sh.setString(title_text)
        if body_text:
            sh2 = self.doc.createInstance("com.sun.star.drawing.TextShape")
            sh2.setPosition(UnoPoint(1500, 4500))
            sh2.setSize(UnoSize(25000, 12000))
            page.add(sh2)
            sh2.setString(body_text)
        try:
            self.doc.getCurrentController().setCurrentPage(page)
        except Exception:
            pass
        return {"slideAdded": idx + 1, "dirty": True}

    def edit_ppt_set_notes(self, slide_idx: int, notes_text: str) -> dict:
        pages = self.doc.getDrawPages()
        page = pages.getByIndex(slide_idx - 1)
        notes_page = page.getNotesPage()
        updated = False
        for i in range(notes_page.getCount()):
            sh = notes_page.getByIndex(i)
            if sh.supportsService("com.sun.star.presentation.NotesShape") or (i > 0 and hasattr(sh, "setString")):
                sh.setString(notes_text)
                updated = True
                break
        if not updated:
            sh = self.doc.createInstance("com.sun.star.drawing.TextShape")
            sh.setPosition(UnoPoint(1500, 14000))
            sh.setSize(UnoSize(18000, 8000))
            notes_page.add(sh)
            sh.setString(notes_text)
        return {"notesUpdated": True, "slide": slide_idx, "dirty": True}

    def handle_command(self, args: list[str]) -> dict:
        if len(args) < 2:
            raise ValueError("Invalid command")
        op = args[1]

        if op == "open" and len(args) in (4, 5):
            return self.open_document(self.scoped_path(args[2]), int(args[3]))
        if op == "state" and len(args) == 2:
            return self.stats_dict()
        if op == "attach-pointer" and len(args) in (11, 12):
            sx, sy = int(args[2]), int(args[3])
            ox, oy = int(args[4]), int(args[5])
            w, h = int(args[6]), int(args[7])
            vis = args[10] == "1"
            l, t = sx - ox, sy - oy
            self.last_rect = (l, t, l + w, t + h)
            self.mode = "docked" if vis else "hidden"
            if vis:
                self.last_hb_ts = time.monotonic()
            self._set_visible(vis, self.last_rect)
            method = "x11-overlay" if self.x11.available else "uno-window"
            return {"attached": True, "method": method}
        if op == "attach-screen" and len(args) in (7, 9):
            l, t, r, b = int(args[2]), int(args[3]), int(args[4]), int(args[5])
            vis = args[6] == "1"
            self.last_rect = (l, t, r, b)
            self.mode = "docked" if vis else "hidden"
            if vis:
                self.last_hb_ts = time.monotonic()
            self._set_visible(vis, self.last_rect)
            method = "x11-overlay" if self.x11.available else "uno-window"
            return {"attached": True, "method": method}
        if op == "resize-docked" and len(args) in (7, 8):
            w, h = int(args[2]), int(args[3])
            vis = args[6] == "1"
            if not self.last_rect:
                return {"attached": False, "method": "anchored-resize"}
            _, top, right, _ = self.last_rect
            self.last_rect = (right - w, top, right, top + h)
            self.mode = "docked" if vis else "hidden"
            if vis:
                self.last_hb_ts = time.monotonic()
            self._set_visible(vis, self.last_rect)
            return {"attached": True, "method": "anchored-resize"}
        if op == "heartbeat" and len(args) == 3:
            vis = args[2] == "1"
            self.has_received_hb = True
            if vis:
                self.last_hb_ts = time.monotonic()
                if self.mode == "docked" and not self.visible:
                    self._set_visible(True, self.last_rect)
            elif self.mode == "docked":
                self._set_visible(False)
            return self.fast_stats_dict()
        if op == "popout" and len(args) == 3:
            vis = args[2] == "1"
            self.mode = "popout"
            self._set_visible(vis, (120, 80, 1320, 900) if vis else None)
            return {"mode": "popout"}
        if op == "hide" and len(args) == 2:
            self.mode = "hidden"
            self._set_visible(False)
            return {}
        if op == "read-selection" and len(args) == 2:
            return self.read_selection()
        if op == "read-content" and len(args) == 3:
            return self.read_content(int(args[2]))
        if op == "edit-word-replace-selection" and len(args) == 3 and self.kind == "word":
            return self.edit_word_replace_selection(unhex_utf16(args[2]))
        if op == "edit-word-insert-after" and len(args) == 3 and self.kind == "word":
            return self.edit_word_insert_after(unhex_utf16(args[2]))
        if op == "edit-word-find-replace" and len(args) == 5 and self.kind == "word":
            return self.edit_word_find_replace(unhex_utf16(args[2]), unhex_utf16(args[3]), args[4] == "1")
        if op == "edit-excel-set-cell" and len(args) == 5 and self.kind == "excel":
            return self.edit_excel_set_cell(unhex_utf16(args[2]), unhex_utf16(args[3]), unhex_utf16(args[4]))
        if op == "edit-ppt-replace-text" and len(args) == 5 and self.kind == "powerpoint":
            return self.edit_ppt_replace_text(int(args[2]), unhex_utf16(args[3]), unhex_utf16(args[4]))
        if op == "edit-ppt-add-textbox" and len(args) == 4 and self.kind == "powerpoint":
            return self.edit_ppt_add_textbox(int(args[2]), unhex_utf16(args[3]))
        if op == "snapshot" and len(args) == 4:
            return self.snapshot(self.scoped_path(args[2]), args[3] == "1")
        if op == "save-ack" and len(args) == 3:
            clean = args[2] == "1"
            if self.doc:
                try:
                    self.doc.setModified(not clean)
                except Exception:
                    pass
            self.last_dirty = not clean
            return {}
        if op == "export-pdf" and len(args) == 3:
            return self.export_pdf(self.scoped_path(args[2]))
        if op == "screenshot" and len(args) in (3, 4):
            area = args[3] if len(args) == 4 else "window"
            return self.capture_screenshot(self.scoped_path(args[2]), area)
        if op == "navigate" and len(args) == 5:
            return self.navigate(args[2], unhex_utf16(args[3]), unhex_utf16(args[4]))
        if op == "agent-overlay" and len(args) == 7:
            return {"active": args[2] == "1"}
        if op == "edit-word-format-selection" and len(args) in (10, 16) and self.kind == "word":
            extra = args[10:16] if len(args) == 16 else ["-1", "-1", "-1", "-1", "-1", ""]
            return self.edit_word_format_selection(
                args[2], args[3], args[4], unhex_utf16(args[5]), args[6], args[7], args[8], unhex_utf16(args[9]),
                *extra
            )
        if op == "edit-word-type-text" and len(args) in (3, 4) and self.kind == "word":
            return self.edit_word_replace_selection(unhex_utf16(args[2]))
        if op == "edit-word-clipboard" and len(args) == 3 and self.kind == "word":
            return self.stats_dict()
        if op == "edit-word-revisions" and len(args) == 3 and self.kind == "word":
            return self.stats_dict()
        if op == "edit-word-insert-hyperlink" and len(args) == 5 and self.kind == "word":
            return self.edit_word_insert_hyperlink(unhex_utf16(args[2]), unhex_utf16(args[3]), unhex_utf16(args[4]))
        if op == "edit-word-add-comment" and len(args) == 4 and self.kind == "word":
            return self.edit_word_add_comment(unhex_utf16(args[2]), unhex_utf16(args[3]))
        if op == "edit-word-track-changes" and len(args) == 3 and self.kind == "word":
            return self.edit_word_track_changes(args[2] == "1")
        if op == "edit-word-insert-table" and len(args) in (5, 9) and self.kind == "word":
            return self.edit_word_insert_table(int(args[2]), int(args[3]), unhex_utf16(args[4]))
        if op == "edit-word-table-edit" and len(args) == 13 and self.kind == "word":
            return self.edit_word_table_edit(
                int(args[2]), args[3], int(args[4]), int(args[5]), unhex_utf16(args[6]), unhex_utf16(args[7]),
                args[8], args[9], args[10], args[11], args[12]
            )
        if op == "edit-excel-set-range" and len(args) == 5 and self.kind == "excel":
            return self.edit_excel_set_range(unhex_utf16(args[2]), unhex_utf16(args[3]), unhex_utf16(args[4]))
        if op == "edit-excel-format-range" and len(args) == 10 and self.kind == "excel":
            return self.edit_excel_format_range(
                unhex_utf16(args[2]), unhex_utf16(args[3]), args[4], args[5], args[6], args[7], unhex_utf16(args[8]), args[9] == "1"
            )
        if op == "edit-ppt-add-slide" and len(args) == 4 and self.kind == "powerpoint":
            return self.edit_ppt_add_slide(unhex_utf16(args[2]), unhex_utf16(args[3]))
        if op == "edit-ppt-set-notes" and len(args) == 4 and self.kind == "powerpoint":
            return self.edit_ppt_set_notes(int(args[2]), unhex_utf16(args[3]))
        if op == "close" and len(args) == 3:
            self.close_document(args[2] == "discard")
            self.stop_office()
            return {}
        if op == "quit" and len(args) == 2:
            if self.doc and self.is_dirty():
                raise RuntimeError("Unsaved document: quit refused")
            self.close_document(False)
            self.stopping = True
            return {}

        raise ValueError(f"Unknown native host command: {op}")

    def _watchdog_loop(self) -> None:
        while not self.stopping:
            time.sleep(0.2)
            with self.cmd_lock:
                if not self.doc:
                    continue
                if self.mode == "docked" and self.visible and self.has_received_hb and self.last_hb_ts > 0:
                    if time.monotonic() - self.last_hb_ts > 1.1:
                        self._set_visible(False)
                try:
                    dirty = self.is_dirty()
                    if dirty != self.last_dirty:
                        self.last_dirty = dirty
                        self.emit_event("dirty_changed", dirty=dirty)
                except Exception:
                    pass

    def run(self) -> int:
        atexit.register(self.stop_office)
        self.start_office()
        self.emit_event("ready", pid=os.getpid(), officePid=self.proc.pid if self.proc else 0, backend="libreoffice")

        wd = threading.Thread(target=self._watchdog_loop, daemon=True)
        wd.start()

        for raw_line in sys.stdin:
            line = raw_line.rstrip("\r\n")
            if not line:
                continue
            args = line.split("\t")
            cmd_id = int(args[0]) if args and args[0].isdigit() else 0
            try:
                with self.cmd_lock:
                    res = self.handle_command(args)
                self.emit({"id": cmd_id, "ok": True, "result": res})
            except Exception as exc:
                self.emit({"id": cmd_id, "ok": False, "error": str(exc)})
            if self.stopping:
                break

        self.stop_office()
        return 0


def main() -> int:
    kind = os.environ.get("DOCPANE_EDITOR_KIND") or ""
    session_root = os.environ.get("DOCPANE_SESSION_ROOT") or ""
    files_root = os.environ.get("DOCPANE_FILES_ROOT") or ""
    if kind not in ("word", "excel", "powerpoint") or not session_root or not files_root:
        sys.stdout.write(json.dumps({"event": "fatal", "error": "Missing required DOCPANE_* environment variables"}) + "\n")
        sys.stdout.flush()
        return 1
    try:
        host = LibreOfficeHost(kind, Path(session_root), Path(files_root))
        return host.run()
    except Exception as exc:
        sys.stdout.write(json.dumps({"event": "fatal", "error": str(exc)}) + "\n")
        sys.stdout.flush()
        return 1


if __name__ == "__main__":
    sys.exit(main())
