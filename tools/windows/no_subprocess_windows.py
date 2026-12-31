"""Stop a pythonw.exe script's child processes from flashing console windows.

A script started by ``pythonw.exe`` has no console of its own, which is why it
is silent. But anything it launches through ``subprocess`` that is itself a
console program -- ``python.exe``, ``cmd.exe``, ``git``, ``ffmpeg``, a ``.bat``
-- is given a brand new console window by Windows, and that window steals
keyboard focus the moment it appears. The Task Scheduler change in this folder
hides the *task's* window; it cannot touch windows opened by children of a
pythonw parent. This module does.

It patches ``subprocess.Popen`` so every child is created with
``CREATE_NO_WINDOW`` unless the caller explicitly asked for its own console
(``CREATE_NEW_CONSOLE``) or a detached process (``DETACHED_PROCESS``) -- those
two flags are mutually exclusive with ``CREATE_NO_WINDOW``, so blindly OR-ing it
in would make Windows reject the call. ``subprocess.run``/``call``/
``check_output``/``Popen`` all funnel through ``Popen.__init__``, so patching it
once covers them all.

Windows only; a harmless no-op on every other platform and importable anywhere
(so it can live in a repo that is linted/tested on Linux). Importing twice
patches only once.

Two ways to deploy it (see README.md "Jobs that start from pythonw.exe"):

1. Explicit, per script -- put this file where the script can import it and add
   this as the very first import, before anything that might spawn a child::

       import no_subprocess_windows  # noqa: F401

2. Global, zero script edits -- copy this file to ``sitecustomize.py`` on the
   RemotePC's Python path (``python -c "import site,os;print(site.getsitepackages())"``).
   Python imports ``sitecustomize`` automatically at startup, so every
   pythonw-launched script is covered without being touched.
"""

from __future__ import annotations

import subprocess
import sys

__all__ = ["apply", "with_no_window", "is_active"]

# Win32 process-creation flags, by value so this module imports on any platform
# (subprocess.CREATE_* are defined only on Windows). getattr prefers the real
# constant when it exists, so a future Windows build that changed a value wins.
CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
CREATE_NEW_CONSOLE = getattr(subprocess, "CREATE_NEW_CONSOLE", 0x00000010)
DETACHED_PROCESS = getattr(subprocess, "DETACHED_PROCESS", 0x00000008)

# CREATE_NO_WINDOW cannot be combined with either of these.
_WANTS_OWN_CONSOLE = CREATE_NEW_CONSOLE | DETACHED_PROCESS


def with_no_window(creationflags: int) -> int:
    """Return ``creationflags`` with ``CREATE_NO_WINDOW`` added.

    The flag is left off when the caller already asked for a new console or a
    detached process, because Windows treats those as mutually exclusive.
    Pure and side-effect free, so it is unit-testable on any platform.
    """
    if creationflags & _WANTS_OWN_CONSOLE:
        return creationflags
    return creationflags | CREATE_NO_WINDOW


def is_active() -> bool:
    """True once the Popen patch is installed in this interpreter."""
    return bool(getattr(subprocess, "_no_subprocess_windows_patched", False))


def apply() -> bool:
    """Install the Popen patch. Returns True if it did, False if it was a no-op.

    A no-op off Windows, or if already applied. Called automatically on import;
    exposed so a caller can be explicit, and so importing stays safe to repeat.
    """
    if sys.platform != "win32" or is_active():
        return False

    _orig_popen_init = subprocess.Popen.__init__

    def _popen_init(self, *args, **kwargs):  # type: ignore[no-untyped-def]
        kwargs["creationflags"] = with_no_window(kwargs.get("creationflags", 0))
        _orig_popen_init(self, *args, **kwargs)

    subprocess.Popen.__init__ = _popen_init  # type: ignore[method-assign]
    # Keep a handle to the original so the patch is visible and reversible.
    subprocess._no_subprocess_windows_patched = True  # type: ignore[attr-defined]
    subprocess._no_subprocess_windows_orig_init = _orig_popen_init  # type: ignore[attr-defined]
    return True


apply()
