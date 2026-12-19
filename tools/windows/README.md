# Hidden launcher for Task Scheduler jobs (Windows)

Scheduled jobs on the RemotePC run PowerShell, cmd and Python with the task set to
"Run only when user is logged on". Windows opens a console window for each one inside
the interactive session and gives it keyboard focus, which interrupts whatever is being
typed. The two files here make those jobs run with no window while changing nothing
else about them.

| File | Purpose |
|---|---|
| `run-hidden.js` | Launcher. Starts a `.ps1`, `.py`, `.cmd`, `.bat` or `.exe` with its console hidden, logs its output beside it, passes its exit code back to Task Scheduler. |
| `Convert-TasksToHidden.ps1` | Re-points existing tasks through the launcher in bulk. Dry run by default, backs every task up first. |
| `install.ps1` | One-shot runner: downloads the two files above, smoke-tests the launcher, runs the converter, lists what is left. |
| `no_subprocess_windows.py` | For jobs started by `pythonw.exe`: hides the console windows their own `subprocess` children would otherwise flash. See the pythonw section below. |

## Quickest route: one line on the RemotePC

In an administrator PowerShell on the RemotePC, this downloads both files to `C:\Automation`,
smoke-tests the launcher, previews every candidate task and converts them all (each one is
backed up first). Leave off `-Apply` to preview only.

```powershell
& ([scriptblock]::Create((irm 'https://raw.githubusercontent.com/PezPerry/equity-blog/main/tools/windows/install.ps1'))) -Apply
```

While the PR is unmerged, point it at the branch instead:

```powershell
& ([scriptblock]::Create((irm 'https://raw.githubusercontent.com/PezPerry/equity-blog/claude/powershell-background-windows-epgzi9/tools/windows/install.ps1'))) -Ref claude/powershell-background-windows-epgzi9 -Apply
```

## Manual install (once, on the RemotePC)

```powershell
New-Item -ItemType Directory -Force C:\Automation | Out-Null
$base = 'https://raw.githubusercontent.com/PezPerry/equity-blog/main/tools/windows'
Invoke-WebRequest -UseBasicParsing "$base/run-hidden.js" -OutFile C:\Automation\run-hidden.js
Invoke-WebRequest -UseBasicParsing "$base/Convert-TasksToHidden.ps1" -OutFile C:\Automation\Convert-TasksToHidden.ps1
```

## Convert the tasks

Open PowerShell as administrator, then:

```powershell
cd C:\Automation
powershell -ExecutionPolicy Bypass -File .\Convert-TasksToHidden.ps1                       # preview only
powershell -ExecutionPolicy Bypass -File .\Convert-TasksToHidden.ps1 -TaskName 'PricePublish' -Apply
Start-ScheduledTask -TaskName 'PricePublish'                                              # test it
Get-Content C:\Automation\hidden\PricePublish.log -Tail 20                                # read its output
powershell -ExecutionPolicy Bypass -File .\Convert-TasksToHidden.ps1 -All -Apply          # the rest
```

What the converter does to each task:

1. Exports the task to `C:\Automation\backups\<task>.xml`.
2. Writes `C:\Automation\hidden\<task>.cmd` holding the task's original command line.
3. Sets the task's action to `wscript.exe //B "C:\Automation\run-hidden.js" "C:\Automation\hidden\<task>.cmd"`.

Triggers, the account, "run only when logged on", the working directory and all settings
stay as they were, so jobs that need the desktop (DDE, Outlook COM, a headed browser)
keep working. Output goes to `C:\Automation\hidden\<task>.log`, rolled to `.log.old` at
5 MB. The task's Last Run Result is the job's real exit code.

Tasks whose actions already run `pythonw.exe` or `wscript.exe` are windowless and are
skipped. A task whose command line contains something cmd.exe would reinterpret (an
unquoted `& | < > ^`, or a `%` that is not part of a `%NAME%` variable) is listed as
SKIP; edit that task by hand in Task Scheduler instead.

Roll a task back:

```powershell
Register-ScheduledTask -TaskName 'PricePublish' -Xml (Get-Content 'C:\Automation\backups\PricePublish.xml' -Raw) -Force
```

## Using the launcher for a single job

For a new task, or one done by hand, set the action to:

```
Program:    wscript.exe
Arguments:  //B "C:\Automation\run-hidden.js" "C:\path\to\job.ps1"
Start in:   C:\path\to
```

A `.ps1` runs through `powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File`,
a `.py` through `python.exe`, anything else directly. Extra arguments after the script path
are passed on. Output goes to `job.log` next to the script.

## Jobs that start from pythonw.exe

`pythonw.exe` has no console, so the task itself is silent and the converter above
skips it. But every console program such a script launches (`powershell.exe`,
`python.exe`, `git.exe`, `ffmpeg`, a `.bat`) is still handed a brand new, visible
window that steals focus the moment it appears. The Task Scheduler change cannot touch
those child windows; the fix is on the Python side.

`no_subprocess_windows.py` is that fix. It patches `subprocess.Popen` so every child is
created with `CREATE_NO_WINDOW` — unless the caller explicitly asked for its own console
(`CREATE_NEW_CONSOLE`) or a detached process (`DETACHED_PROCESS`), which Windows will not
combine with it. `subprocess.run` / `call` / `check_output` / `Popen` all go through
`Popen`, so one patch covers them all. It is Windows-only and a no-op elsewhere, and
importing it twice patches once.

On the RemotePC these pythonw tasks are the ones it is for:

- Group Mission Control Runner
- MasterControl Watcher
- MasterControl Social Publisher Preflight
- Plaud Doorbell
- Plaud Gmail Puller

Download it alongside the other tools:

```powershell
$base = 'https://raw.githubusercontent.com/PezPerry/equity-blog/main/tools/windows'
Invoke-WebRequest -UseBasicParsing "$base/no_subprocess_windows.py" -OutFile C:\Automation\no_subprocess_windows.py
```

Then pick one of two ways to apply it.

**A. Global, no script edits (simplest).** Copy it to the Python install's
`site-packages` as `sitecustomize.py`; Python imports that automatically at startup, so
every pythonw job is covered without being touched. Find the folder and copy:

```powershell
$sp = python -c "import site; print(site.getsitepackages()[0])"
Copy-Item C:\Automation\no_subprocess_windows.py (Join-Path $sp 'sitecustomize.py')
```

(If a `sitecustomize.py` already exists there, add `import no_subprocess_windows` to it
instead of overwriting, and keep `no_subprocess_windows.py` on the path.) This affects
every Python process on that machine — which is what you want on a box that only runs
these jobs, but keep it in mind if you ever use that Python interactively.

**B. Per script, explicit.** Put `no_subprocess_windows.py` where the script can import it
(the same folder, or any folder on `PYTHONPATH`) and make this the script's **first**
import, before anything that might spawn a child:

```python
import no_subprocess_windows  # noqa: F401
```

Verify from a `pythonw`-style process (no console of its own) that a child no longer
shows a window:

```powershell
pythonw -c "import sys; sys.path.insert(0,'C:\Automation'); import no_subprocess_windows; import subprocess; subprocess.run(['cmd','/c','echo hi'])"
```

No window should flash. `os.system()` and `os.popen()` are not covered (they do not go
through `subprocess.Popen`); replace those with `subprocess.run(...)` where a script uses
them.

## If a window still flashes

On Windows 11 with Windows Terminal set as the default terminal, a console can be shown
before the program gets a chance to hide it. Settings > Privacy & security > For developers
> Terminal > choose **Windows Console Host**.
