![Test Anything](assets/banner.jpg)

# Test Anything

**Record a task once, then let a robot repeat or test it safely in any Windows desktop application,
with checks, evidence and a human in the loop.**

Test Anything is a skill for [Claude Code](https://claude.com/claude-code). It is an open-source,
UiPath-style robot (RPA) and UI test tool for Windows apps of any kind: ERP, CRM, accounting,
laboratory or in-house applications, built with Win32, .NET WinForms/WPF, UWP, PowerBuilder, Delphi,
VB6 and others. It never reads the screen as images.

What you can do with it:
- **Data entry**: one record with values you give now, or hundreds from Excel. Records can have
  table lines (order lines, invoice lines, recipe items…).
- **Testing**: data-driven test cases with expected results. Positive cases check what the app
  calculates or shows; negative cases check that it rejects wrong input with the right message.
  The run report is the test report.
- **Reading values**: look up a list of codes and collect what the app shows for each one.
- **Any repetitive task** made of clicks, menus and keys (prints, exports, updates).

In every case it reads messages and errors, and checks that the application really accepted what was
typed.

It works on **Windows only**, on the PC where the application is open, because the robot really
clicks and types on the screen.

## How it works

The work is split between two roles. That split keeps runs safe and repeatable:

- **Claude** talks with you, reads the recording, writes the steps file (YAML), asks for the values
  of each run, checks the results and suggests fixes.
- **The robot** (`scripts/testanything.py`, plain Python, no AI) runs the steps the same way every
  time and writes results, logs and evidence.

```
 call the skill    Home ... End            Claude builds the YAML        asks only the values
 ┌───────────┐   ┌──────────────────┐   ┌─────────────────────────┐   ┌──────────────────────┐
 │ recorder  │ ─►│ you do the task  │ ─►│ one YAML per app,       │ ─►│ values → check →     │
 │ starts    │   │ once, any window │   │ parameters, no questions│   │ robot runs at once   │
 └───────────┘   └──────────────────┘   └─────────────────────────┘   └──────────┬───────────┘
                                   report.html, results.csv, log, SHA-256  ◄─────┘
```

1. **Record.** When you call the skill, the recorder starts at once, with no questions. Press
   **Home**: a Windows notification says "Ξεκίνησε η καταγραφή" (recording started). Do the task once,
   in as many windows and applications as it needs. Press **End**: a notification says
   "Τέλος καταγραφής" (recording stopped). Password fields are stored as `***`; Claude's own window
   is not recorded; no screenshots are taken.
2. **Build.** Claude reads the recording on its own and writes one YAML per application. Values that
   change become **parameters**, repeated rows become **table lines**, and the save click (if the
   task saves) is marked as the point of no return. Anything unclear is decided from the recording,
   not asked.
3. **Ask.** Claude asks only for the values that change (or takes them from your Excel file), and the
   robot validates all of them before it touches the application.
4. **Run and report.** The robot runs at once, with no extra confirmation. Each run gets its own
   folder with an HTML report, a CSV of results, a log, screenshots of errors and SHA-256 checksums.

## Features

**Recording and steps**
- Desktop recorder (`scripts/record_desktop.py`) for clicks, typing, keys, scrolling, menus, new
  windows and message boxes across all applications, File Explorer, Start, search and Run. **Home**
  starts and **End** stops it, each with a silent Windows notification. It produces one draft YAML
  per application. The single-window `record "<title>"` (stopped with `Ctrl+Shift+F12`) still exists.
- Plain-text YAML per task: `click`, `right_click`, `double_click`, `fill`, `type`, `keys`, `menu`,
  `scroll`, `wait`, `wait_for`, `expect`, `expect_value`, `capture`, `screenshot`, `for_each_line`.
- Records with any number of table lines (`group_by` + `for_each_line`), entered with the keyboard so
  long lists scroll on their own.
- Step options: `saves: true` (the save step), `optional: true` (a window that only appears
  sometimes), `timeout: N`, `expect_error: "text"` (negative test: this step must show that error).

**Finding elements (no images)**
- By name or label through Windows UI Automation / MSAA, then keyboard, then `[x, y]` as a last resort.
- Precise locators when names repeat: `id:btnSave`, `type:Button and name:OK and index:2`,
  `name:Lines > type:Edit and index:3`, `window:New order and name:OK`.
- Object repository (`objects.yaml`): give a locator a name once and use `"@Save lines"` in any step.
- `inspect --hover` ("show me"): point at something with the mouse, it gets a red outline, and you get
  the exact YAML line that finds only that element (verified on screen).
- `check --live`: looks up every element of the steps in the open app **without clicking or
  typing**. It reports missing, disabled and duplicate elements and suggests exact locators.

**Data and validation**: see [Validation](#validation).
- Data from Excel `.xlsx` directly (dates, numbers and leading zeros handled), or CSV.
- `template --xlsx` creates an empty Excel file with the right columns. Text columns are formatted as
  Text so codes like `007` keep their zeros.

**Safety**
- Values always come from you (or a default in the YAML). The run starts right after you give them.
- Emergency stop: `Ctrl+Shift+F12` or move the mouse into a screen corner. The robot stops at once
  and clicks nothing else.
- `--step`: a red outline on the element and "Run / Skip / Stop" before every action.
- `--resume` after an interruption: records already done are skipped, so **nothing is entered
  twice**. Records that failed before the save step run again. Records that failed at the save step
  are marked CHECK, so you look in the app before anything is repeated.
- Safe automatic retry: once, only if the failure happened before the save step and the cleanup
  closed every window it opened.
- It will not start if the app is not at its start screen (for example a form left open after an
  emergency stop). While cancelling a half-entered record every question is answered "No", except the
  ones you list in `on_error_answers` (such as "Are you sure you want to cancel?").
- Typos in the YAML (an unknown key, action or option, a bad locator) stop the check before anything runs.
- Before every click it checks that the app is in front and the button is not covered by another
  window (Outlook, Teams…). It waits while the app shows an hourglass or is "not responding".

**Evidence**
- One folder per run, `runs/<date_time>_<task>/`, containing:
  - `report.html`: a self-contained report with a summary, a step log per record and embedded
    screenshots,
  - `results.csv` and `robot_run.log`,
  - copies of the inputs,
  - `run_info.json`: who, when, which PC, versions, input checksums and settings,
  - `SHA256SUMS.txt`.
- A screenshot of the window on every error and message. Screenshots are evidence only; they are
  never read.
- A Windows notification when the run ends.

**Speed without losing quality**
- Human-like pace: about 0.5 s before each action, with ±30% random variation.
- Smart wait: after a click the robot continues early **only** when Windows confirms that the
  application has finished and is waiting for input. Otherwise it keeps the full wait.
  - Before the save step and at the end of each record, the rest of the wait is always checked, so a
    late error message is never missed.
  - If an app ever shows a late message, smart wait turns itself off for the rest of the run and the
    report says so.

## Validation

Values are checked at three points:

1. **Before the run (input data).** Each parameter in `steps.yaml` can have:
   - a type (`text`, `number`, `date`, `choice`) and `required`,
   - a `pattern` (regex),
   - `min`/`max`, a list of `choices`, a `default` (for example `today`), a decimal comma and a date
     format.

   `check` validates **all** records and normalises them (for example `5/12/26` becomes
   `05/12/2026`). `run` refuses to start if even one value is wrong. It also checks that header
   values agree on every line of a multi-line order, that every `${name}` exists, and that every step
   is well formed.
2. **While entering.** The robot reads back every value it typed, through UI Automation, MSAA or
   Win32, and compares it after the app has processed it (numbers and dates are compared by
   meaning, so `3.5` equals `3,50`). The *Verification* column says how many values were confirmed
   and which fields the app does not expose.
3. **After entering (what the app calculated).**
   - `expect_value: {"Total": "${Expected total}"}` compares a value shown on screen with an expected
     value, which can come from a column of your Excel file. This makes data-driven tests with
     expected results possible.
   - `expect` checks for a success message.
   - `expect_error: "${Expected error}"` makes a step pass only if the app shows that error
     (negative tests). An empty value means "no error allowed", so positive and negative cases live
     in the same file.
   - `capture` keeps a value the app shows or assigned (for example a document number) in the results.
   - Error dialogs and status-bar errors fail the record automatically, unless they were expected.

## Testing an application

Each data row is one test case, and `report.html` / `results.csv` are the test report (`OK` =
passed). A complete example is in `examples/test_example.yaml` with `examples/test_data_example.csv`:

```yaml
parameters:
  Amount:         {ask: "Net amount?", type: number}
  VAT rate:       {ask: "VAT rate (%)?", choices: ["24", "13", "6"]}
  Expected total: {ask: "Expected total?", required: false}
  Expected error: {ask: "Expected error (empty = must succeed)?", required: false}
answers:
  "Να αποθηκευτούν οι αλλαγές": "Όχι"    # a test never saves
steps:
  - click: "Νέο"
  - fill: {"Ποσό": "${Amount}", "ΦΠΑ %": "${VAT rate}"}
    expect_error: "${Expected error}"     # negative case: this error must appear
  - expect_value: {"Σύνολο": "${Expected total}"}
  - click: "Κλείσιμο"
```

| Amount | VAT rate | Expected total | Expected error |
|---|---|---|---|
| 100 | 24 | 124,00 | |
| -10 | 24 | | πρέπει να είναι θετικό |

When a case fails, Claude separates **findings** (the app behaved wrongly, which is what the test is
for) from problems in the YAML or the data, and never changes an expected value just to make a test
pass.

## Which applications work

The robot uses what the application exposes to Windows (UI Automation, MSAA, Win32). Quick check for
any app: `inspect "<title>"`. If `elements.txt` lists the buttons and fields by name, everything works.

| Application | What to expect |
|---|---|
| Win32, .NET WinForms / WPF, UWP, Delphi, VB6, PowerBuilder | Full support. PowerBuilder DataWindow grids often have no cell names: keyboard is used there |
| Qt, Electron, Chrome / Edge web apps | Usually works, often slower. For pure web apps, browser tools (for example Playwright) fit better |
| Office (Excel, Word) | Buttons and dialogs yes; for cell data prefer a file |
| Java Swing / AWT | Usually **no** element names (Java Access Bridge serves a different interface that the robot does not use): keyboard and positions only. JavaFX usually works |
| Citrix, remote desktop (RDP), VNC | Arrive as a picture, no elements: run the robot **inside** the remote machine |
| App running "as administrator" | Windows blocks control from a program with fewer rights: the robot must run with the same rights. Ask your IT department |
| Games, drawing apps, custom-painted screens | Keyboard and positions only; values cannot be read |

## Requirements

- Windows 10/11 with the application you want to automate.
- [Claude Code](https://claude.com/claude-code) on the same PC.
- Python 3.9+ and the packages in `scripts/requirements.txt`: `pywinauto`, `pyperclip`, `pyyaml`,
  `pillow`, `pynput`, `openpyxl`.

## Installation

```bat
:: 1. Put the skill in your personal Claude Code skills folder
::    %USERPROFILE%\.claude\skills\test-anything\   (SKILL.md must be directly inside)

:: 2. Python packages (if blocked by proxy or permissions, ask your IT department)
python -m pip install -r "%USERPROFILE%\.claude\skills\test-anything\scripts\requirements.txt"

:: 3. Self-test: simulation, 2-3 minutes, does not touch the screen
python "%USERPROFILE%\.claude\skills\test-anything\scripts\testanything.py" selftest

:: 4. Real Windows test: opens the test app "Robot Test ERP" and drives it (1-2 minutes,
::    do not touch mouse or keyboard)
python "%USERPROFILE%\.claude\skills\test-anything\scripts\testanything.py" selftest --windows
```

If an older version is installed as `desktop-robot`, delete that folder.

## Usage

Open Claude Code and describe the task in your own words. For example: *"record how I create a new
customer"*, *"enter these 30 invoices from Excel"*, *"test that this form rejects negative amounts"*,
or *"read the stock of these 200 items"*.
Claude guides you through recording, building the YAML, the values and the confirmation.

## Robot commands

Claude runs these for you; you can also run them yourself.

| Command | What it does |
|---|---|
| `inspect "<title>"` | Lists the elements of the window (`elements.txt`) |
| `inspect "<title>" --hover` | "Show me": outlines what the mouse points at and prints its locator (`hover.txt`) |
| `where "<title>"` | Mouse position inside the window, for `[x, y]` |
| `popups "<title>"` | Open dialogs and how they are classified |
| `record "<title>"` | Records until `Ctrl+Shift+F12` (`recording.json` + draft YAML) |
| `check steps.yaml data.xlsx` | Validates the data and prints a summary, without touching the app |
| `check ... --live` | Also finds every element in the open app, without clicking |
| `template steps.yaml [--xlsx]` | Empty data file with the right columns |
| `run steps.yaml data.xlsx` | Runs once per record |
| `run ... --limit 1` | First record only |
| `run ... --step` | Step by step, with confirmation before every action |
| `run ... --resume` | Only records not yet entered in previous runs |
| `run ... --sheet "<name>"` | Excel sheet (otherwise the first one) |
| `selftest [--windows]` | Logic tests in simulation (and the real Windows test) |

## The steps file

YAML is written in English. Button, field and window names are written exactly as the application
shows them. This example enters orders with lines in a Greek application; for a test example see
[Testing an application](#testing-an-application).

```yaml
app: "Παραγγελίες"                     # part of the main window title
group_by: "Order"                      # data rows with the same Order = one order
parameters:                            # what Claude asks before each run, and the robot validates
  Customer: {ask: "Customer code?", pattern: "CUST\\d{3}", example: "CUST001"}
  Date:     {ask: "Order date?", type: date, default: today}
  Item:     {ask: "Item code?", line: true}
  Quantity: {ask: "Quantity?", type: number, min: 0.001, line: true}
answers:
  "Θέλετε να εκτυπώσετε": "Όχι"         # known question -> button
steps:
  - click: "Νέα"
  - wait_for: "Νέα παραγγελία"
  - fill: {"Πελάτης": "${Customer}", "Ημερομηνία": "${Date}"}
  - for_each_line:
      - type: "${Item}"
      - keys: "{TAB}"
      - type: "${Quantity}"
      - keys: "{TAB}"
  - click: "Αποθήκευση"
    saves: true                        # point of no return: no retry after this
  - expect: "καταχωρήθηκε"
  - capture: {"Order no": "Αριθμός"}
on_error:
  - click: "Ακύρωση"
```

The full reference is in [`references/yaml_reference.md`](references/yaml_reference.md) (in Greek).

## Results

At the end of each run the robot prints the run folder. `results.csv` has one row per record:

| Column | Meaning |
|---|---|
| Αποτέλεσμα (Result) | `OK`, `ΣΦΑΛΜΑ` (error), `ΚΡΙΣΙΜΟ` (critical: app hung or closed), `ΔΙΑΚΟΠΗ` (stopped), `ΠΑΡΑΛΕΙΨΗ` (skipped, already done), `ΕΛΕΓΧΟΣ` (check in the app) |
| Βήμα / Μήνυμα | The step that failed and the application's message (also the expected error of a negative test) |
| Επαλήθευση | How many typed values were read back and confirmed |
| Αποθήκευση | Whether the failure happened before (`όχι`) or at/after (`ναι`) the save step |
| Προσπάθειες | 1, or 2 if it was retried automatically |
| Διάρκεια | Seconds per record |
| + captured values, + your data columns | |

## Safety and data

- Runs only after explicit confirmation, every time.
- Passwords are never stored in YAML or data files. Log in to the app by hand before a run.
- Recordings, element lists, screenshots and reports may contain business data. **They stay on your
  PC** and the skill does not send them anywhere.
- The skill does not try to bypass company IT controls (proxy, PowerShell policy, antivirus).
- It is designed for **attended** runs: a person is in front of the PC and does not touch mouse or
  keyboard while it runs. Start in a test environment.
- For regulated (GxP) environments, the run folder gives traceability: inputs with checksums, who
  and where, versions, results and screenshots. Formal validation of the tool remains your
  organisation's responsibility.

## Tests

```bat
python tests\run_tests.py            :: logic tests in simulation (161 checks, ~2-3 minutes)
python tests\run_tests.py --windows  :: + end-to-end test on real Windows
```

- **Logic tests** run on any OS against a fake Windows layer (`tests/fakes.py`). They cover menus
  and windows, recording to replay, value verification, examples, the "Robot Test ERP" scenario,
  emergency stop, resume without duplicates, retries, step mode, run folder and report, human pace,
  smart wait (including late messages), locators, object repository, hover, `check --live`, Excel,
  the start-screen check and negative tests (`expect_error`).
- **Windows test** (`tests/windows/`): a small WinForms app, "Robot Test ERP", started through
  PowerShell. The robot enters 3 orders (8, 2 and 1 lines; the last one has an unknown customer).
  The test then compares what the app actually saved with the data. It also checks the report and
  checksums, and runs `--resume` to prove nothing is entered twice.

**Status:** all 161 logic checks pass (Python 3.9 and 3.13). The Windows test is written but has **not yet run on a real
Windows PC**. Your first `selftest --windows` will confirm it.

## Limits and known issues

- Apps that expose no element names (see [Which applications work](#which-applications-work)) can
  only be driven with the keyboard and, as a last resort, `[x, y]`. `inspect` shows this at once.
- Antivirus software may block keyboard recording (it looks like a keylogger). The skill can build
  the YAML without a recording.
- One application per steps file.
- No scheduler and no credential vault, by design.

## Folder structure

```
test-anything/
├── SKILL.md                    instructions for Claude (Greek)
├── README.md                   this file
├── assets/banner.jpg
├── scripts/
│   ├── testanything.py         the robot
│   └── requirements.txt
├── references/
│   └── yaml_reference.md       full YAML reference (Greek)
├── examples/                   data entry with lines, and a test with positive/negative cases
└── tests/
    ├── run_tests.py            all tests (or: testanything.py selftest)
    ├── fakes.py                fake Windows layer for logic tests
    ├── test_*.py               logic tests
    └── windows/                "Robot Test ERP" test app and real Windows test
```

## Acknowledgements

Several ideas come from other open-source automation tools:
- locator syntax from Robocorp `RPA.Windows`,
- the object repository from TagUI,
- "indicate" from OpenRPA and UiPath,
- dry-run checks from Robot Framework,
- the fail-safe corner from PyAutoGUI.

No code was copied.

## Version history

| Version | Changes |
|---|---|
| 2026-12-06 (c) | Generic for any Windows application: data entry, testing, reading values, repetitive tasks. Negative tests with `expect_error`. Test example. "Which applications work" table. Friendly message when Python packages are missing |
| 2026-12-06 (b) | Renamed to **Test Anything**. Emergency stop, `--resume` without duplicates, safe retry, `--step` with red outline, locators, object repository, `inspect --hover`, `check --live`, Excel `.xlsx`, optional steps and per-step timeout, run folder with HTML report, run info and SHA-256, screenshot on every error, notification, human pace, evidence-based smart wait. Start-screen check, `on_error_answers`, typo detection for YAML keys. YAML in English. English README |
| 2026-12-06 (a) | Tests built into the skill (`selftest`). "Robot Test ERP" test app and real Windows test. Menu detection for any toolkit |
| 2026-12-05 (d) | Universal checks without images: value read-back (UIA / MSAA / Win32), window in front, covered buttons, focus, status bar, "not responding". New steps `capture`, `expect_value`. Image-based clicks removed |
| 2026-12-05 (c) | Buttons that appear after another click: search in all windows, wait for disabled buttons, menus and forms are not messages, `right_click`, `double_click`, `wait_for` window title |
| 2026-12-05 (b) | Parameters: values asked before each run, `check` and `template` commands |
| 2026-12-05 (a) | First version: recording, YAML, run, messages, order lines |
