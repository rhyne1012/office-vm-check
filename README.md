# office-vm-check

[中文說明](README.zh-TW.md)

Check Word, PowerPoint and Excel files in **real Microsoft Office**, from Linux. `office-check` sends
the file to a small server in a Windows VM (KVM/libvirt), which opens it in Office and reports what
Office sees. It is meant for files made by programs or AI assistants (pandoc, python-docx,
python-pptx, openpyxl and the like): they can write a file that looks fine to the library, or to
LibreOffice, and that Word still refuses or lays out differently.

The original file is only read, never changed.

```bash
office-check report.docx [slides.pptx table.xlsx ...]
```

```text
== report.docx  (word, Office 16.0.20625, 9.1 s)
opened in Office: yes (28 pages)
problems: none found
fonts Office used (from the PDF): Calibri-Bold, Cambria, CambriaMath, Consolas
output: ~/office-check-results/20261210_180613_report
```

## What it reports

Mostly text and numbers that Office itself gives; for the look, the PDF and pictures Office makes.
Pictures are taken only of the check's own Office windows: when Office shows an unexpected
dialog, or when it hangs.

- **Does it open**: Office's error when it refuses the file. Word then tries "Open and Repair" and the
  report says whether that worked (what a person double-clicking would see as "Word found unreadable
  content").
- **Dialogs**: any window Office raises: its title, text and a picture; then it is cancelled.
- **Package**: whether the zip and every XML part parse.
- **Word**: pages, words, counts of tables, pictures, equations, tables of contents; field errors
  (such as "Error! Reference source not found.") with their page.
- **PowerPoint**: slide count, size, first slide number; text overflowing its box, shapes outside the
  slide; whether audio and video are found, embedded or linked, and their length.
- **Excel**: the used range of each sheet; formula errors (`#DIV/0!`, `#NAME?`, `#REF!` ...).
- **Fonts**: fonts the file asks for that Windows does not have, and the fonts Office really used
  (read from the PDF, so a substituted font shows).

With `--slideshow`, PowerPoint also runs the slide show and watches every slide that has audio or
video, clicking nothing: after 2 s, 5 s and 3 s past the longest clip's length it reports each clip's
state and position (so: does it start by itself, does it repeat) and takes a picture of the screen
(`slideshow/slide_NNN_T.Ts.png`; clips that should run in step show it there).

Not covered: other animations, and taste in layout (look at the PNGs).

Output, one folder per file:

| File | Content |
| --- | --- |
| `summary.txt` | the short result (also printed) |
| `report.json` | everything found |
| `output.pdf` | the file as Office lays it out |
| `slides/slide_NNN.png` | each slide, drawn by PowerPoint |
| `pages/page-N.png` | each page of a Word or Excel file (from Office's PDF) |
| `dialog_N.png` | a dialog Office showed |
| `pdf_fonts.txt` | the fonts Office used |

Exit code: `0` no problems, `1` problems found (see the summary), `2` could not check (VM or
connection). Options: `--update-fields` (Word: update fields and tables of contents first, like F9),
`--no-png` (PDF only), `--slideshow` (PowerPoint: watch the clips in the slide show), `-o DIR`,
`--keep-vm-on`.

## The VM is shared, so office-check is careful with it

| VM state when the check starts | office-check | after the check |
| --- | --- | --- |
| running | uses it as it is | leaves it on (not its boot) |
| shut off or crashed | boots it | shuts it down, if nobody uses it |
| shutting down | waits until it is off, then boots it | as above |
| paused | resumes it | leaves it on (not its boot) |

"Nobody uses it" means, when the check ends: no viewer (virt-manager console, virt-viewer) is
showing the VM's screen; none of the programs in `busy_programs` runs in it; no other `office-check`
is waiting (the last in the queue shuts down, so a batch boots the VM once). If someone starts
using the VM during a check, the VM is theirs from then on and later checks leave it on.
`--keep-vm-on` does the same.

Inside the VM, each check starts its own Word or Excel and handles only the dialogs of that
process. PowerPoint allows one instance: if one is already open, the check does not use it and asks
you to close it (exit code 2). Escape is pressed only when the dialog is really in front.

Checks from several terminals or agents queue one at a time.

## How it works

```text
[Linux]  office-check ── HTTP 8766 + token ──▶ [Windows VM]
                                                  office_check_server.py (in the logged-on desktop)
                                                    └─ COM ─▶ Word / PowerPoint / Excel
         install-to-vm ── qemu-guest-agent ──▶ install, update, restart
```

- Office automation needs an interactive desktop, so the server runs at log-on of the desktop
  user (scheduled task `Office_Check_Server`, not elevated), not as a service.
- Files are opened read-only with macros forced off and alerts suppressed. One file at a time.
- A check that hangs for 240 s gets pictures of its Office windows, and only the Office process it
  started is ended.
- Job folders in the VM (`C:\office-check\jobs`) are kept 7 days.

## Requirements

Linux host:

- libvirt with `virsh` (your user in the `libvirt` group), Python 3.9+, `poppler-utils`
  (`pdftoppm`, `pdffonts`).

Windows VM:

- Windows 10 or 11 with the QEMU guest agent running (it comes with the virtio-win guest tools).
- A desktop user that logs on automatically at boot.
- Python 3.11 or newer, installed for all users (in the Python installer: Customize installation →
  Install Python for all users; `install-to-vm` runs as SYSTEM and does not find a per-user Python).
  Tested with 3.12. The installer adds `pywin32` and `Pillow` in its own venv (needs internet).
- Microsoft Office desktop apps, installed and activated (tested with Microsoft 365 Apps 16.0).
- Reachable from the host (libvirt's default NAT network is fine).

You need your own licences for Windows and Office. This project is not affiliated with Microsoft.

## Install

```bash
git clone <this repo> && cd office-vm-check
linux/install-to-vm --vm YOUR_VM_NAME          # `virsh list --all` shows the names
mkdir -p ~/.local/bin && ln -s "$PWD/linux/office-check" ~/.local/bin/office-check
```

If `~/.local/bin` is not on your `PATH`, run `linux/office-check` by its path instead.

`install-to-vm` works through the guest agent (no SSH, no password). Run it again any time to update
the server; it keeps the venv and the token. It sets up:

- In the VM: `C:\office-check\{app,venv,jobs,logs,token.txt}`, the scheduled task, and a firewall
  rule for TCP 8766 from the local subnet only.
- On Linux: `~/.config/office-vm-check/config.ini` and the token in `~/.config/office-vm-check/token`
  (mode 600).

If you revert the VM to a snapshot taken before the install, run `install-to-vm` again.

## Settings

`~/.config/office-vm-check/config.ini`, written by `install-to-vm`; see
[config.example.ini](config.example.ini). An environment variable wins over the file.

| Setting | Variable | Default |
| --- | --- | --- |
| `[vm] name`: libvirt name of the VM | `OFFICE_CHECK_VM` | required |
| `[vm] connect`: libvirt URI | `OFFICE_CHECK_CONNECT` | `qemu:///system` |
| `[vm] ip`: the VM's address | `OFFICE_CHECK_IP` | asked from libvirt |
| `[vm] busy_programs`: programs that mean someone works in the VM | `OFFICE_CHECK_BUSY_PROGRAMS` | none |
| `[output] dir`: where results go | `OFFICE_CHECK_OUT` | `~/office-check-results` |

`install-to-vm --vm --connect --ip --out --busy-programs` save these for you.

## Fonts

Windows in most languages lacks the East Asian fonts documents often ask for (an English Windows has
no 標楷體 / DFKai-SB or 新細明體 / PMingLiU, for example). Office then substitutes another font, and
`office-check` reports it. The fonts come as Windows optional features (needs internet, several
minutes each), for example, in an elevated PowerShell in the VM:

```powershell
Add-WindowsCapability -Online -Name 'Language.Fonts.Hant~~~und-HANT~0.0.1.0'  # Traditional Chinese
Add-WindowsCapability -Online -Name 'Language.Fonts.Hans~~~und-HANS~0.0.1.0'  # Simplified Chinese
Add-WindowsCapability -Online -Name 'Language.Fonts.Jpan~~~und-JPAN~0.0.1.0'  # Japanese
```

The "missing font" check matches common English and Chinese font names; an unusual name may be
reported missing by mistake. `pdf_fonts.txt` is the final word.

## Security

- The server listens on TCP 8766 in the VM, allowed from the local subnet only, and every check
  needs the token. Do not forward that port beyond the host.
- Files are copied into the VM and opened read-only with macros forced off, but they are still
  opened by Office: check only files you would open yourself.
- Do not share the VM image or its snapshots: they hold your Windows and Office activation and
  sign-in, and the token.

## License

[MIT](LICENSE)
