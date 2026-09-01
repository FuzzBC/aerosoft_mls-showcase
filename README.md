# MLS-PC — Mazak Logs Soft, Processing Control

> 📖 **Public showcase.** This repo holds only this README and the
> screenshots below — no source code. The app itself lives in a private
> repository; the write-up here documents its architecture and behavior
> in full. See the companion project, **[Mazak Tools](https://github.com/FuzzBC/aerosoft_mztool-showcase)**.

A single-file Windows desktop app (HTA) that turns a Mazak control's raw
binary shift-log files (`.lbd` / `.nlbd`) into shop-floor utilization
reports: RUN / idle-alarm / stopped / standby / powered-off, per 10-second
sample, rolled up into per-shift bars, per-program totals, and an alarm
log — exported to CSV, Excel, or LibreOffice Calc.

It is a from-scratch rewrite of an older VBScript toolchain (`CBin.vbs`,
`tpotF.vbs`, `tpotP.vbs` are referenced throughout the source as the
ports' originals) into one self-contained HTA, plus a handful of
`cscript.exe`-hosted helper scripts for the pieces that genuinely need a
real process boundary (Excel/LibreOffice COM automation, unattended
scheduled runs).

## Screenshots

| | |
|---|---|
| ![Dashboard](docs/screenshots/01-dashboard.png) **Dashboard** — fleet status, environment, one-click theme | ![CNC Machines](docs/screenshots/02-cnc-machines.png) **CNC Machines** — configured fleet, live online/offline, per-row Ping |
| ![Detected files](docs/screenshots/03-process-detected-files.png) **Process → Detected files** — every `.lbd`/`.nlbd` in range, auto-checked | ![Live console](docs/screenshots/09-live-console.png) **Live Console** — the actual per-file extraction narrated line by line |
| ![Shift utilization](docs/screenshots/04-results-shift-utilization.png) **Results** — RUN/AV0/STOP/STANDBY/SHUTDOWN bars per shift, per day | ![Program totals](docs/screenshots/05-results-program-totals.png) **Results** — per-program work/idle totals across the whole period |
| ![Day details](docs/screenshots/10-results-day-details.png) **Results → Details** — the same day as a segment-by-segment timeline: exact state transitions and the program active in each | ![Settings engine](docs/screenshots/06-settings-engine.png) **Settings** — sampling interval, thresholds, behavior, automation |
| ![Settings alarms](docs/screenshots/07-settings-alarms.png) **Settings** — alarm code dictionary, AV0/standby numbers, skip names | ![Add machine](docs/screenshots/08-add-machine.png) **Add machine** — the only thing behind the SuperPower gate on a fresh install |

All screenshots are from the throwaway demo fixture in
[`test-data/`](#test-data) running under a non-master demo account created
just for these screenshots — see [Demoing it yourself](#demoing-it-yourself).
No real machine, network path, or the real SuperPower password appears
anywhere above (the password field is masked in the screenshot regardless).

## What it does

1. **Configure machines** — name, series, and a log directory (local path
   or `\\host\share`) per CNC, stored encrypted in `MLSPC_Config.json`.
2. **Select a period** — a month, a week, or a single day, either read live
   from an online machine's own folder or from the app's local `LOGs/`
   staging folder.
3. **Process** — every `.lbd`/`.nlbd` file in range is sampled every
   *N* seconds (30s by default) across the full 24h and each sample is
   classified into one of five states; results are aggregated per shift,
   per program, and into a dedupe'd alarm log.
4. **Review results** — shift-utilization bars, per-program totals, an
   alarm log, and (with "Detailed statistics" on) a per-day **Details**
   drawer breaking that day down into its actual state-transition
   segments — exact start/end time and which program was active in each,
   down to the individual AV0/STANDBY blip. Exports to CSV / `.xlsx` (via
   Excel COM) / `.ods` (via LibreOffice UNO), or a formatted in-app view
   with no file written at all.

An **unattended automation** mode (`MLS-PC.hta?auto`, launched by
`MLS-PC\scriptRes\run_auto.vbs` from Windows Task Scheduler) runs the exact same
pipeline against every currently-online machine for last week's data, with
retries for machines that are briefly offline, then closes itself.

`README.md`, `docs/`, and `test-data/` sit at the repo root; the actual
runnable app is self-contained in the **`MLS-PC/`** subfolder — copy that
one folder anywhere and it runs as-is (every path it uses is resolved
relative to its own `.hta`, so nothing needs updating after a move).

```
MLS-PC/                       the actual app — copy this folder as a whole
  MLS-PC.hta                   the entire app: UI, engine, crypto, everything (~7,500 lines)
  scriptRes/
    excel_bridge.vbs           out-of-process Excel COM detection (see "Why separate processes")
    libre_bridge.vbs           out-of-process LibreOffice UNO automation (detect / convert / convert-colored)
    file_bridge.vbs            copies a remote/UNC/HTTP(S) file to a local temp path (ADODB.Stream fallback path)
    run_auto.vbs                hidden launcher for ?auto mode, meant to be the Task Scheduler target
    MLSPC_Config.json          runtime config (git-ignored — see Configuration)
  LOGs/                        local staging folder for "read local LOGs folder" mode (git-ignored)
  output/                      generated reports land here by default (git-ignored)
  Parola_Master_Setari.txt    plaintext password reference for a live deployment (git-ignored)
test-data/
  DemoMachine01/               3 synthetic .nlbd fixtures — see Test data
docs/screenshots/              README images
README.md
```

## How it works

### Machine reachability

Same ping-then-read algorithm as [Mazak Tools](https://github.com/FuzzBC/aerosoft_mztool-showcase)
(this app's `APP.nc` is in fact the origin that Mazak Tools' `APP.net` was
later ported from): a non-UNC path is online the instant `FolderExists()` says
so; a UNC path gets a capped `ping.exe -n 1 -w <timeout>` first (default
1000ms, configurable in Settings), and only a successful ping is followed
by an actual `FolderExists()` on the share. Checked sequentially across
the fleet, asynchronously via `setInterval` polling of `WshShell.Exec`
(HTA has no blocking `Sleep`), with a hard-kill if a ping process outlives
its own timeout.

### Byte-exact binary log reading — `APP.bin`

The core of the whole app. A `.lbd`/`.nlbd` file is one fixed-size binary
record every 10 seconds across a 24-hour day — `RECORD_SPAN_SEC = 10`, so
`8640` records/file — with the per-record size derived from the file's own
size (`fileSize / 8640`), typically **144 bytes** for a "Smooth" control.

The file is loaded through `ADODB.Stream` in **binary mode** (`Type = 1`)
and converted to a byte-preserving JS string via `VBArray(...).toArray()`.
This wasn't the original approach — an earlier version read it in *text*
mode with `Charset="iso-8859-1"`, on the (wrong) assumption that Windows'
"iso-8859-1" really means Latin-1, byte-for-byte. It doesn't: Windows
resolves that charset name to **windows-1252**, which remaps the 0x80–0x9F
byte range to smart quotes/dashes/the euro sign instead of preserving the
raw byte. A raw `AlarmNo` byte of `0x80` came back as the Unicode codepoint
for "€" instead of `128`, silently corrupting the status-byte decode below
and flipping RUN samples to STOP. Binary mode sidesteps the codepage layer
entirely.

Each record is decoded at fixed 1-indexed offsets (mirroring the original
VBScript's `Mid()` calls) into named fields:

| Field | Offset (1-indexed) | Type | Meaning |
|---|---|---|---|
| `SpLoad` | 1–2 | int16 LE | Spindle load % |
| AUTO byte | 9 | bitfield | bit·8→`AutoMDI`, bit·2→`AutoTape`, bit·1→`AutoMemory` |
| SGNL byte | 11 | bitfield | bit·8→`sgnlPROC`, bit·4→`sgnlSMZ` |
| `SpRPM` | 13–16 | int32 LE | Spindle RPM (÷1000 if record ≥144B — "Smooth control" scaling) |
| `SpOverride` | 31–32 | int16 LE | Spindle override % |
| `FeedOverride` | 39 | byte | Feed override % |
| `RapidOverride` | 40 | byte | Rapid override % |
| `ProgName` | 41–72 | ASCII, NUL-stripped | Active program name |
| `AlarmNo` | 79–80 | int16 LE | Current alarm number |
| `AlarmCode` | 81–84 | 4 raw bytes | Extended alarm code (hex, `0,0,0,0` = none) |

(The `AutoMDI` bit position was itself a bug fix along the way — per
Mazak's own manual, section 11-3-5, bit·2 is unused/hardwired 0, and the
real MDI flag is bit·3. Currently a no-op in practice since true MDI
always also zeroes `AutoTape`/`AutoMemory`, but fixed for correctness
rather than relying on that coincidence.)

### Classifying a sample — `APP.classify`

Each decoded record becomes one of five states:

- **SHUTDOWN** — empty program name *and* every numeric field is zero
  (machine genuinely powered down/idle, not just between programs).
- **RUN** (or **AV0** if the current `AlarmNo` is in the configured AV0
  list) — `AutoMDI = 0` and `AutoTape + sgnlPROC + sgnlSMZ = 3`, i.e. all
  three "actually cutting" signals are on together (or `AutoMemory`
  instead of `AutoTape`, depending on the `workWithTape` setting).
- **STANDBY** (or plain **STOP**) — the RUN gate fails; STANDBY if
  `AlarmNo` is in the configured standby list, STOP otherwise.

### Aggregation — `APP.engine`

`processFileBytes()` walks one file's 8640 raw records at the configured
sampling stride (`processTime / 10` — e.g. 30s sampling reads every 3rd
record and credits it 30s of span) and, per sample, updates:

- **Per-day, per-program** working/AV0 totals (RUN/AV0 states only).
- **Whole-run per-program** totals across *every* state, including
  STOP/STANDBY/SHUTDOWN — this is what "Program Totals — full period"
  shows.
- **Per-shift buckets** (4 shifts, boundaries at 06:00/14:00/22:00/24:00)
  feeding the Results tab's utilization bars.
- **A detailed segment log** — contiguous runs of the same state (and,
  within RUN, the same program name) become one segment with a start/end
  time and an accumulated feed-override average, which is what "Detailed
  statistics" exports.
- **Alarm capture**, deduplicated per alarm *code* with a 180-minute
  window — a single fault latched on for hours is logged once per window
  instead of flooding the report, without silencing a *different* fault
  that happens to fire during that same window (an actual bug in the
  original: it deduped against the single most-recent alarm regardless of
  code, capping a whole 7-day week's alarm list at ~56 entries no matter
  how many distinct faults occurred).

### Config & secrets — `APP.crypto`

`MLSPC_Config.json` (machine list, per-user accounts, every Settings
value) is encrypted at rest with a small hand-rolled scheme: a
pure-JScript SHA-256 implementation (FIPS 180-4, no CAPICOM/.NET
dependency so it runs on any bare Windows box) derives a keystream —
`sha256(key + "|" + counter)` blocks concatenated until long enough — which
is XORed with the UTF-8 plaintext and base64-wrapped for safe storage in a
plain-text file. This is explicitly **obfuscation, not vault-grade
crypto**: the key lives in the same source file that does the decrypting.
Its purpose is keeping the config out of a casual Notepad edit, not
defeating a determined attacker with the source in hand.

The same SHA-256 routine hashes the "SuperPower" password gate:
add/edit/remove machines, Settings, and the developer log all require
unlocking with either the one built-in master account (full access,
hash baked into the source, **not** editable from the UI) or a per-user
account with individually granted permissions (machines, automation,
themes, sampling, thresholds, alarm dictionaries, …) — each stored as just
that user's password hash, never the plaintext.

### Excel / LibreOffice export, and why they're separate processes

`excel_bridge.vbs` and `libre_bridge.vbs` exist because
`CreateObject("Excel.Application")` (or LibreOffice's
`com.sun.star.ServiceManager`, which launches `soffice.bin` as a child
process) can occasionally take tens of seconds — Windows Installer
"repairing" the Office install, a misbehaving COM add-in — and that call
is synchronous. JScript/HTA has exactly one thread, so a slow first launch
made **in-process** froze the entire UI for however long Office felt like
taking, with no way to cancel a blocking call from the same thread that
issued it. Both detections instead run inside a genuine `cscript.exe`
child process, launched hidden with a real timeout from the HTA; if it
never answers in time the app just stops waiting; if Excel/LibreOffice
does eventually respond, it responds to the orphaned `cscript.exe`
instead of freezing anything.

`libre_bridge.vbs convert-colored` also carries per-cell background
color/bold instructions (`row,col,rgbInt,boldFlag`) generated by running
the *exact same* row-building logic used for the Excel export against a
"recording" session instead of live Excel COM calls — so the LibreOffice
`.ods` output ends up with the same coloring as the `.xlsx` output despite
going through a completely different automation API.

`file_bridge.vbs` is the fallback path when `ADODB.Stream.LoadFromFile`
can't reach a source directly (also handles plain `http(s)://` sources via
`MSXML2.XMLHTTP`).

### Unattended automation

`run_auto.vbs`, meant to be the actual Task Scheduler target (not
`mshta.exe` directly), exists because an HTA always opens a visible window
the instant it starts — there's no headless mode — so the one reliable way
to get a genuinely hidden run is `WScript.Shell.Run(..., 0, True)` launching
`mshta.exe MLS-PC.hta?auto` with a hidden window style, then blocking until
it exits so Task Scheduler's reported duration reflects the real run, not
just the launch. It also pre-flight-checks for an already-running instance
via WMI (`SELECT CommandLine FROM Win32_Process WHERE Name='mshta.exe'`) —
`MLS-PC.hta` declares `SINGLEINSTANCE="yes"`, so launching a second copy
while someone's using it at their desk would silently just refocus the
existing window and drop the `?auto` argument on the floor, making a
Task Scheduler run report "success" while quietly doing nothing.

## Configuration

`MLSPC_Config.json` (encrypted, see above) is written automatically with
sensible defaults the first time the app runs — nothing needs to be
hand-authored. The interesting defaults:

| Setting | Default | Meaning |
|---|---|---|
| `processTime` | 30s | Sampling interval; must be a divisor that still covers a full day exactly |
| `minWorkingPercent` / `sdnMaxPercent` | 75 / 15 | Dashboard's green/red utilization thresholds |
| `workWithTape` | `true` | Whether `AutoTape` (vs. `AutoMemory`) is the RUN-gate's work-reference signal |
| `use24hCalc` | `true` | Whether shutdown time is subtracted from the utilization-% denominator |
| `pingTimeoutMs` | 1000 | `ping.exe -w` wait for the machine online-check |
| `autoLockMinutes` | 15 | SuperPower auto-relocks this many minutes after unlock, regardless of activity |
| `av0Codes` | `[1104, 131, 102]` | Alarm numbers that reclassify a RUN sample as AV0 |
| `standbyCodes` | `[375]` | Alarm numbers that reclassify a STOP sample as STANDBY |
| `skipNames` | `["STANDBY", "O9980"]` | Program names excluded from per-program totals (idle/placeholder markers) |

A config file that's still **plain, unencrypted JSON** (starts with `{`) is
accepted transparently on load — for hand-authoring a fresh config, or
migrating from an older unencrypted copy — and is immediately rewritten
encrypted on the next save, so a plaintext copy never lingers on disk.

## Requirements

- Windows with `mshta.exe` (ships with Windows). No install, no build
  step — open `MLS-PC/MLS-PC.hta` directly.
- `.xlsx` export needs Excel installed (detected automatically); `.ods`
  export needs LibreOffice (detected automatically). Neither is required
  for CSV or the in-app "View Only" mode.
- If Windows flags the file after copying it ("this file came from
  another computer"), right-click → Properties → **Unblock**.

## Test data

`test-data/DemoMachine01/` holds three **synthetic** `.nlbd` fixtures
(`20260825.nlbd`, `20260826.nlbd`, `20260827.nlbd`, ~1.2MB each — 8640
144-byte records, byte-exact to the format above) generated for this repo,
each describing one invented 24-hour shift: overnight SHUTDOWN, a morning
RUN block on a demo program, a short AV0 blip (alarm 131), a lunch STOP, an
afternoon RUN block on a second demo program, a STANDBY blip (alarm 375),
and another overnight SHUTDOWN. **No real machine, program name, or
production log data is in this repository** — every byte was generated
from the record layout documented above, not copied from a live system.

## Demoing it yourself

The screenshots above come from a config that never touches
`MLS-PC/scriptRes/MLSPC_Config.json` in this repo (which doesn't exist
here at all — it's git-ignored, see [Credentials & what's excluded](#credentials--whats-excluded)):
a plaintext legacy config pointing a demo machine straight at
`test-data/DemoMachine01/` (a local path, so it's "online" with no network
involved), processed against the August 2026 period to pick up the three
fixture files, and — for the Settings/Add-machine screenshots — a **second,
throwaway, non-master account** created for the occasion (name "Demo
Reviewer", a password invented just for that session, full permissions).
The real built-in master account was never entered or displayed anywhere
in the making of this README.

## Credentials & what's excluded

**Nothing in this repository can unlock a real deployment or reveal a
real machine's location.** Specifically excluded from version control
(see `.gitignore`):

- `MLS-PC/scriptRes/MLSPC_Config.json` — the live, encrypted machine list
  and user accounts for whatever machine this app is actually installed
  on. It's regenerated automatically (empty) on first run.
- `MLS-PC/Parola_Master_Setari.txt` — a plaintext password reference kept
  alongside a live deployment; never read or transcribed anywhere in this
  repo or its documentation.
- `MLS-PC/LOGs/`, `MLS-PC/output/` — real shift logs and generated
  reports from actual runs.

The master account's password hash **is** present in `MLS-PC.hta`'s
source (`MASTER_PASSWORD_HASH`, a bare SHA-256 digest) because that's how
the app itself validates it — the source comment next to it deliberately
does **not** carry the plaintext password. Treat that hash the way you'd
treat any password hash: fine to ship with the app, not something to
publish alongside the plaintext, and worth rotating if this repository's
visibility ever changes.

## Credits

A ground-up HTA rewrite of an older VBScript toolchain, for Aerostar's
Mazak CNC shop floor.
