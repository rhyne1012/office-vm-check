"""office-vm-check server: open Office files in real Microsoft Office and report what Office sees.

Runs inside the Windows VM, in the logged-in desktop session (Office automation is unreliable
from a service session). A Linux client POSTs a file; the server opens it read-only in Word,
PowerPoint or Excel, records errors and any dialog Office raises, collects checks, exports a PDF
(and slide PNGs for PowerPoint), and returns everything as one zip.

Only the Python standard library plus pywin32 and Pillow.
"""
import argparse
import datetime as dt
import hmac
import http.server
import io
import json
import os
import re
import shutil
import threading
import time
import traceback
import urllib.parse
import uuid
import zipfile
from pathlib import Path

import pythoncom
import pywintypes
import win32api
import win32con
import win32gui
import win32process
import winreg
import win32com.client

try:
    from PIL import ImageGrab
except ImportError:  # screenshots are optional
    ImageGrab = None

VERSION = '0.1.0'
MAX_UPLOAD = 300 * 1024 * 1024
JOB_TIMEOUT_S = 240
KEEP_JOBS_DAYS = 7

WORD_EXT = {'.docx', '.docm', '.doc', '.dotx', '.rtf'}
PPT_EXT = {'.pptx', '.pptm', '.ppt', '.ppsx', '.potx'}
XL_EXT = {'.xlsx', '.xlsm', '.xls', '.xltx', '.csv'}
APP_EXE = {'word': 'WINWORD.EXE', 'powerpoint': 'POWERPNT.EXE', 'excel': 'EXCEL.EXE'}
MAIN_WINDOW_CLASSES = {'OpusApp', 'PPTFrameClass', 'XLMAIN', 'screenClass', 'paneClassDC', 'MsoSplash',
                       'MsoCommandBar', 'MsoCommandBarPopup', 'Net UI Tool Window',
                       'MSO_BORDEREFFECT_WINDOW_CLASS', 'Shell_TrayWnd', 'IME',
                       'MSCTFIME UI', 'tooltips_class32', 'Default IME'}
FIELD_ERROR_RE = re.compile(r'(Error!|錯誤!|錯誤！|Fehler!|Erreur)', re.I)

LOCK = threading.Lock()


def log(msg):
    print(f'{dt.datetime.now():%Y-%m-%d %H:%M:%S} {msg}', flush=True)


# ---------------------------------------------------------------- processes and windows

def pids_of(exe):
    """PIDs of running processes whose image name is exe (case-insensitive)."""
    out = set()
    for pid in win32process.EnumProcesses():
        try:
            h = win32api.OpenProcess(win32con.PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
            try:
                name = win32process.GetModuleFileNameEx(h, 0)
            finally:
                win32api.CloseHandle(h)
        except pywintypes.error:
            continue
        if os.path.basename(name).lower() == exe.lower():
            out.add(pid)
    return out


def top_windows_of(pids):
    found = []

    def cb(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd):
            return True
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        if pid in pids:
            found.append(hwnd)
        return True

    win32gui.EnumWindows(cb, None)
    return found


def child_texts(hwnd):
    texts = []

    def cb(child, _):
        try:
            t = win32gui.GetWindowText(child).strip()
        except pywintypes.error:
            t = ''
        if t:
            texts.append(t)
        return True

    try:
        win32gui.EnumChildWindows(hwnd, cb, None)
    except pywintypes.error:
        pass
    return texts


def grab(path, bbox=None):
    if ImageGrab is None:
        return None
    try:
        img = ImageGrab.grab(bbox=bbox, all_screens=True)
        img.save(path)
        return path.name
    except Exception as exc:  # the desktop may be locked
        log(f'screenshot failed: {exc}')
        return None


class DialogWatch(threading.Thread):
    """Watch the Office process for dialogs, record them (title, texts, picture) and close them.

    Office raises modal dialogs ("unreadable content, repair?", "update fields?") that block
    the COM call. Closing the dialog (WM_CLOSE, as Cancel / the window's X) lets the call
    return or fail, and the report says what the dialog said.
    """

    def __init__(self, app_kind, pids_before, job_dir):
        super().__init__(daemon=True)
        self.exe = APP_EXE[app_kind]
        self.pids_before = pids_before
        self.job_dir = job_dir
        self.dialogs = []
        self.seen = set()
        self.app_pids = set()
        self.stop_event = threading.Event()
        self.deadline = time.time() + JOB_TIMEOUT_S
        self.killed = False
        self.timeout_pictures = []

    def run(self):
        while not self.stop_event.wait(0.4):
            try:
                current = pids_of(self.exe)
                # Only the Office process this job started; someone else's Word is not ours to touch.
                self.app_pids = (current - self.pids_before) or self.app_pids
                for hwnd in top_windows_of(self.app_pids):
                    cls = win32gui.GetClassName(hwnd)
                    if cls in MAIN_WINDOW_CLASSES or hwnd in self.seen:
                        continue
                    self.seen.add(hwnd)
                    self._record_and_close(hwnd, cls)
                if time.time() > self.deadline and not self.killed:
                    self._timeout()
            except Exception as exc:
                log(f'dialog watch error: {exc}')

    def _record_and_close(self, hwnd, cls):
        time.sleep(0.6)  # let the dialog finish drawing
        title = win32gui.GetWindowText(hwnd)
        texts = child_texts(hwnd)
        picture = None
        try:
            rect = win32gui.GetWindowRect(hwnd)
            if rect[2] - rect[0] > 20 and rect[3] - rect[1] > 20:
                picture = grab(self.job_dir / f'dialog_{len(self.dialogs) + 1}.png', rect)
        except pywintypes.error:
            pass
        entry = {'title': title, 'class': cls, 'texts': texts, 'picture': picture, 'closed': False}
        self.dialogs.append(entry)
        log(f'dialog: {title!r} {cls} {texts[:6]}')
        try:
            win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
            for _ in range(10):
                time.sleep(0.3)
                if not win32gui.IsWindow(hwnd) or not win32gui.IsWindowVisible(hwnd):
                    entry['closed'] = True
                    return
            # Some Office dialogs ignore WM_CLOSE; Escape is Cancel. Send it only if the dialog
            # really is in front, so a key never lands in a window someone is working in.
            try:
                win32gui.SetForegroundWindow(hwnd)
            except pywintypes.error:
                pass
            if win32gui.GetForegroundWindow() == hwnd:
                win32api.keybd_event(win32con.VK_ESCAPE, 0, 0, 0)
                win32api.keybd_event(win32con.VK_ESCAPE, 0, win32con.KEYEVENTF_KEYUP, 0)
                time.sleep(0.5)
            entry['closed'] = not win32gui.IsWindow(hwnd) or not win32gui.IsWindowVisible(hwnd)
        except pywintypes.error:
            entry['closed'] = not win32gui.IsWindow(hwnd)

    def _timeout(self):
        """The job ran too long: picture its Office windows (not the whole desktop, which may show
        someone else's work), then end only the Office instance we started."""
        self.killed = True
        for hwnd in top_windows_of(self.app_pids):
            try:
                rect = win32gui.GetWindowRect(hwnd)
            except pywintypes.error:
                continue
            if rect[2] - rect[0] > 20 and rect[3] - rect[1] > 20:
                name = grab(self.job_dir / f'timeout_window_{len(self.timeout_pictures) + 1}.png', rect)
                if name:
                    self.timeout_pictures.append(name)
        for pid in self.app_pids - self.pids_before:
            try:
                h = win32api.OpenProcess(win32con.PROCESS_TERMINATE, False, pid)
                win32api.TerminateProcess(h, 1)
                win32api.CloseHandle(h)
                log(f'timeout: ended {self.exe} pid {pid}')
            except pywintypes.error:
                pass

    def stop(self):
        self.stop_event.set()


# ---------------------------------------------------------------- fonts

# Windows registers fonts under English names; documents often ask for the local name.
FONT_ALIASES = {
    '標楷體': 'dfkai-sb', '新細明體': 'pmingliu', '細明體': 'mingliu', '微軟正黑體': 'microsoft jhenghei',
    '微软雅黑': 'microsoft yahei', '微軟雅黑': 'microsoft yahei', '宋体': 'simsun', '新宋体': 'nsimsun',
    '黑体': 'simhei', '楷体': 'kaiti', '仿宋': 'fangsong', '等线': 'dengxian', '細明體_hkscs': 'mingliu_hkscs',
    'ｍｓ 明朝': 'ms mincho', 'ｍｓ ゴシック': 'ms gothic', '游明朝': 'yu mincho', '游ゴシック': 'yu gothic',
    'メイリオ': 'meiryo', '맑은 고딕': 'malgun gothic', '바탕': 'batang', '굴림': 'gulim',
}


def installed_fonts():
    """Font names in Windows (machine, per-user and Office cloud fonts), lower-case."""
    names = set()
    cloud = Path(os.environ.get('LOCALAPPDATA', '')) / 'Microsoft' / 'FontCache' / '4' / 'CloudFonts'
    if cloud.is_dir():
        names.update(d.name.lower() for d in cloud.iterdir() if d.is_dir())
    keys = [(winreg.HKEY_LOCAL_MACHINE, r'SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts'),
            (winreg.HKEY_CURRENT_USER, r'SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts')]
    for root, sub in keys:
        try:
            with winreg.OpenKey(root, sub) as k:
                i = 0
                while True:
                    try:
                        name, _, _ = winreg.EnumValue(k, i)
                    except OSError:
                        break
                    i += 1
                    name = re.sub(r'\s*\((TrueType|OpenType|All res)\)\s*$', '', name, flags=re.I)
                    for part in name.split('&'):
                        part = part.strip().lower()
                        if part:
                            names.add(part)
                            names.add(re.sub(r'\s+(bold|italic|bold italic|light|semibold)$', '', part))
        except OSError:
            continue
    return names


def ooxml_fonts(path):
    """Fonts a docx/pptx/xlsx asks for, read from its XML (not what Office substitutes)."""
    wanted = set()
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if not name.endswith('.xml') or 'media/' in name:
                    continue
                text = z.read(name).decode('utf-8', 'replace')
                for el in re.finditer(r'<w:rFonts\b[^>]*>', text):  # not w:lang, which has w:eastAsia too
                    for m in re.finditer(r'w:(?:ascii|hAnsi|eastAsia|cs)="([^"]+)"', el.group(0)):
                        wanted.add(m.group(1))
                for m in re.finditer(r'<w:font w:name="([^"]+)"', text):
                    wanted.add(m.group(1))
                for m in re.finditer(r'<a:(?:latin|ea|cs) typeface="([^"]+)"', text):
                    wanted.add(m.group(1))
                for m in re.finditer(r'<(?:x:)?name val="([^"]+)"', text):
                    if name.startswith('xl/styles'):
                        wanted.add(m.group(1))
    except zipfile.BadZipFile:
        return None
    return sorted(f for f in wanted if f and not f.startswith('+'))


def font_report(path):
    wanted = ooxml_fonts(path)
    if wanted is None:
        return {'note': 'not a zip (OOXML) file; font list skipped'}
    have = installed_fonts()
    alt = {}  # Word's own alternative names: <w:font w:name="X"><w:altName w:val="Y"/>
    try:
        with zipfile.ZipFile(path) as z:
            if 'word/fontTable.xml' in z.namelist():
                table = z.read('word/fontTable.xml').decode('utf-8', 'replace')
                for m in re.finditer(r'<w:font w:name="([^"]+)">(.*?)</w:font>', table, re.S):
                    a = re.search(r'<w:altName w:val="([^"]+)"', m.group(2))
                    if a:
                        alt[m.group(1).lower()] = a.group(1).lower()
    except zipfile.BadZipFile:
        pass
    missing = [f for f in wanted
               if f.lower() not in have and FONT_ALIASES.get(f.lower(), '\0') not in have
               and alt.get(f.lower(), '\0') not in have]
    return {'requested': wanted, 'not_installed_in_vm': missing,
            'note': 'requested = names in the file; the fonts Office really used are in the PDF'}


# ---------------------------------------------------------------- per-application checks

def check_word(path, job_dir, opts, r):
    app = win32com.client.DispatchEx('Word.Application')
    try:
        app.Visible = False
        app.DisplayAlerts = 0  # wdAlertsNone
        try:
            app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable: no macros
        except pywintypes.com_error:
            pass
        r['office_version'] = app.Build

        def open_doc(repair):
            return app.Documents.Open(FileName=str(path), ConfirmConversions=False, ReadOnly=True,
                                      AddToRecentFiles=False, Revert=False, Visible=False,
                                      OpenAndRepair=repair, NoEncodingDialog=True)
        try:
            doc = open_doc(False)
        except pywintypes.com_error as exc:
            # Double-clicking such a file, a person gets "Word found unreadable content ...
            # Do you want to recover?". Try that recovery to see whether Word can read it at all.
            r['open_error'] = com_message(exc)
            doc = open_doc(True)
            r['opened_after_repair'] = True
        r['opened'] = True
        if opts.get('update_fields'):
            doc.Fields.Update()
            for toc in doc.TablesOfContents:
                toc.Update()
            r['fields_updated'] = True
        r['pages'] = doc.ComputeStatistics(2)  # wdStatisticPages
        r['words'] = doc.ComputeStatistics(0)
        r['compatibility_mode'] = doc.CompatibilityMode  # 15 = Word 2013 and later
        r['counts'] = {
            'sections': doc.Sections.Count, 'paragraphs': doc.Paragraphs.Count,
            'tables': doc.Tables.Count, 'inline_pictures': doc.InlineShapes.Count,
            'floating_shapes': doc.Shapes.Count, 'equations': doc.OMaths.Count,
            'fields': doc.Fields.Count, 'tables_of_contents': doc.TablesOfContents.Count,
            'footnotes': doc.Footnotes.Count, 'comments': doc.Comments.Count,
            'revisions': doc.Revisions.Count,
        }
        field_errors = []
        for f in doc.Fields:
            try:
                res = f.Result.Text
            except pywintypes.com_error:
                continue
            if FIELD_ERROR_RE.search(res or ''):
                field_errors.append({'code': f.Code.Text.strip(), 'result': res.strip()[:200],
                                     'page': f.Result.Information(3)})
        r['field_errors'] = field_errors
        text = doc.Content.Text
        r['error_text_in_body'] = sorted({m.group(0) for m in re.finditer(
            r'(Error! [^.\r\n]{0,60}\.|錯誤[!！][^。\r\n]{0,40}[。.]?)', text)})
        pdf = job_dir / 'output.pdf'
        doc.ExportAsFixedFormat(OutputFileName=str(pdf), ExportFormat=17,  # wdExportFormatPDF
                                OpenAfterExport=False, OptimizeFor=0, Range=0, Item=0,
                                IncludeDocProps=True, KeepIRM=True, CreateBookmarks=1,
                                DocStructureTags=True, BitmapMissingFonts=True,
                                UseISO19005_1=False)
        r['pdf'] = pdf.name
        doc.Close(0)
    finally:
        try:
            app.Quit(0)
        except pywintypes.com_error:
            pass
    return r


def check_powerpoint(path, job_dir, opts, r):
    app = win32com.client.DispatchEx('PowerPoint.Application')
    try:
        app.DisplayAlerts = 1  # ppAlertsNone
        try:
            app.AutomationSecurity = 3
        except pywintypes.com_error:
            pass
        r['office_version'] = f'{app.Version}.{app.Build}'
        pres = app.Presentations.Open(FileName=str(path), ReadOnly=True, Untitled=False,
                                      WithWindow=False)
        r['opened'] = True
        setup = pres.PageSetup
        sw, sh = setup.SlideWidth, setup.SlideHeight
        r['slide_size_pt'] = [round(sw, 1), round(sh, 1)]
        r['first_slide_number'] = setup.FirstSlideNumber
        r['slides'] = pres.Slides.Count
        fonts = []
        try:
            for i in range(1, pres.Fonts.Count + 1):
                try:
                    f = pres.Fonts.Item(i)
                    fonts.append({'name': f.Name, 'embedded': bool(f.Embedded)})
                except pywintypes.com_error as exc:
                    fonts.append({'index': i, 'error': com_message(exc)})
        except pywintypes.com_error as exc:
            fonts.append({'error': com_message(exc)})
        r['fonts_powerpoint_lists'] = fonts
        problems, media = [], []
        for slide in pres.Slides:
            n = slide.SlideIndex
            for shp in slide.Shapes:
                where = f'slide {n} "{shp.Name}"'
                try:
                    if shp.Type == 16:  # msoMedia
                        item = {'slide': n, 'shape': shp.Name, 'media_type': shp.MediaType}
                        try:
                            mf = shp.MediaFormat
                            item.update({'linked': bool(mf.IsLinked), 'length_ms': mf.Length})
                        except pywintypes.com_error as exc:
                            item['error'] = com_message(exc)
                            problems.append(f'{where}: PowerPoint cannot read this media ({item["error"]})')
                        media.append(item)
                    if shp.Left + shp.Width > sw + 2 or shp.Top + shp.Height > sh + 2 \
                            or shp.Left < -2 or shp.Top < -2:
                        problems.append(f'{where}: reaches outside the slide')
                    if shp.HasTextFrame and shp.TextFrame.HasText:
                        tf2 = shp.TextFrame2
                        tr = shp.TextFrame.TextRange
                        if tf2.AutoSize == 0 and tr.BoundHeight > shp.Height + 2:
                            problems.append(f'{where}: text taller than its box '
                                            f'({tr.BoundHeight:.0f} > {shp.Height:.0f} pt)')
                except pywintypes.com_error:
                    continue
        r['media'] = media
        r['layout_problems'] = problems
        pdf = job_dir / 'output.pdf'
        pres.SaveAs(str(pdf), 32)  # ppSaveAsPDF
        r['pdf'] = pdf.name
        if opts.get('png', True):
            sdir = job_dir / 'slides'
            sdir.mkdir(exist_ok=True)
            width = 1920
            height = int(round(width * sh / sw))
            for slide in pres.Slides:
                slide.Export(str(sdir / f'slide_{slide.SlideIndex:03d}.png'), 'PNG', width, height)
            r['slide_pngs'] = f'slides/ ({pres.Slides.Count} files, {width}x{height})'
        if opts.get('slideshow') and media:
            try:
                r['slideshow'] = slideshow_check(pres, job_dir, media)
            except pywintypes.com_error as exc:
                r['slideshow'] = {'error': com_message(exc)}
            try:  # a presentation opened without a window closes with its slide show
                pres.Close()
            except pywintypes.com_error:
                pass
        else:
            pres.Close()
    finally:
        try:  # someone may have opened a presentation in it meanwhile
            if app.Presentations.Count == 0:
                app.Quit()
        except pywintypes.com_error:
            pass
    return r


SHOW_STATES = {0: 'playing', 1: 'paused', 2: 'stopped', 3: 'not ready'}
SHOW_SLIDE_MAX_S = 45  # longest watch of one slide


def slideshow_check(pres, job_dir, media):
    """Run the slide show and watch every slide that has audio or video: nothing is clicked, so
    what plays is what starts by itself. For each such slide, at 2 s, 5 s and 3 s after its longest
    clip's length (to see a repeat), each clip's state and position as PowerPoint reports them, and
    a picture of the screen. The clips are read one after another (at_s to read_s, about half a
    second each in a VM), so positions read in one sample differ by that even when the clips run
    in step: whether they are in step shows in the picture."""
    sdir = job_dir / 'slideshow'
    sdir.mkdir(exist_ok=True)
    settings = pres.SlideShowSettings
    settings.ShowType = 1  # ppShowTypeSpeaker (full screen)
    settings.AdvanceMode = 1  # ppSlideShowManualAdvance
    settings.LoopUntilStopped = False
    win = settings.Run()
    out = []
    try:
        view = win.View
        for n in sorted({m['slide'] for m in media}):
            mine = [m for m in media if m['slide'] == n]
            longest = max([m.get('length_ms') or 0 for m in mine]) / 1000.0
            times = [2.0, 5.0]
            if longest:
                times.append(min(longest + 3.0, SHOW_SLIDE_MAX_S))
            view.GotoSlide(n)
            t0 = time.time()
            ids = {shp.Name: shp.Id for shp in pres.Slides(n).Shapes if shp.Type == 16}
            samples = []
            for at in sorted(set(times)):
                time.sleep(max(0.0, at - (time.time() - t0)))
                sample = {'at_s': round(time.time() - t0, 2), 'clips': []}
                for name, sid in ids.items():
                    clip = {'shape': name}
                    try:
                        player = view.Player(sid)
                        clip['state'] = SHOW_STATES.get(player.State, str(player.State))
                        clip['position_ms'] = player.CurrentPosition
                    except pywintypes.com_error as exc:
                        clip['error'] = com_message(exc)
                    sample['clips'].append(clip)
                sample['read_s'] = round(time.time() - t0, 2)
                sample['picture'] = grab(sdir / f'slide_{n:03d}_{at:04.1f}s.png')
                if sample['picture']:
                    sample['picture'] = 'slideshow/' + sample['picture']
                samples.append(sample)
            out.append({'slide': n, 'longest_clip_s': round(longest, 1), 'samples': samples})
    finally:
        try:
            win.View.Exit()
        except pywintypes.com_error:
            pass
    return {'slides': out}


def check_excel(path, job_dir, opts, r):
    app = win32com.client.DispatchEx('Excel.Application')
    try:
        app.Visible = False
        app.DisplayAlerts = False
        try:
            app.AutomationSecurity = 3
        except pywintypes.com_error:
            pass
        r['office_version'] = f'{app.Version}.{int(app.Build)}'
        wb = app.Workbooks.Open(Filename=str(path), UpdateLinks=0, ReadOnly=True,
                                IgnoreReadOnlyRecommended=True, Notify=False, AddToMru=False,
                                CorruptLoad=0)  # xlNormalLoad: no silent repair
        r['opened'] = True
        app.CalculateFull()
        sheets, errors = [], []
        for ws in wb.Worksheets:
            sheets.append({'name': ws.Name, 'used_range': ws.UsedRange.Address})
            try:
                cells = ws.UsedRange.SpecialCells(-4123, 16)  # formulas that give errors
                for c in cells:
                    errors.append({'sheet': ws.Name, 'cell': c.Address, 'formula': c.Formula,
                                   'shows': c.Text})
                    if len(errors) > 200:
                        break
            except pywintypes.com_error:
                pass  # none
        r['sheets'] = sheets
        r['formula_errors'] = errors
        pdf = job_dir / 'output.pdf'
        wb.ExportAsFixedFormat(Type=0, Filename=str(pdf))  # xlTypePDF
        r['pdf'] = pdf.name
        wb.Close(False)
    finally:
        try:
            app.Quit()
        except pywintypes.com_error:
            pass
    return r


def first_line(text):
    return (text or '').strip().splitlines()[0] if (text or '').strip() else ''


def package_errors(path):
    """For OOXML files: the zip and every XML part must be readable. Lists what is not."""
    from xml.etree import ElementTree as ET
    if path.suffix.lower() not in {'.docx', '.docm', '.dotx', '.pptx', '.pptm', '.ppsx', '.potx',
                                   '.xlsx', '.xlsm', '.xltx'}:
        return []
    errs = []
    try:
        with zipfile.ZipFile(path) as z:
            bad = z.testzip()
            if bad:
                errs.append(f'zip entry {bad} is damaged')
            names = z.namelist()
            if '[Content_Types].xml' not in names:
                errs.append('[Content_Types].xml is missing')
            for n in names:
                if n.endswith(('.xml', '.rels')):
                    try:
                        ET.fromstring(z.read(n))
                    except ET.ParseError as exc:
                        errs.append(f'{n} is not well-formed XML ({exc})')
    except zipfile.BadZipFile:
        errs.append('not a valid zip file (an OOXML file is a zip)')
    return errs


def com_message(exc):
    try:
        info = exc.excepinfo
        if info and info[2]:
            return str(info[2]).strip()
    except Exception:
        pass
    return str(exc)


# ---------------------------------------------------------------- one job

def app_kind(name):
    ext = Path(name).suffix.lower()
    if ext in WORD_EXT:
        return 'word'
    if ext in PPT_EXT:
        return 'powerpoint'
    if ext in XL_EXT:
        return 'excel'
    return None


def run_job(src, job_dir, opts):
    kind = app_kind(src.name)
    report = {'service': 'office-vm-check', 'version': VERSION, 'file': src.name,
              'bytes': src.stat().st_size, 'started': dt.datetime.now().isoformat(timespec='seconds'),
              'app': kind, 'opened': False}
    report['package_errors'] = package_errors(src)
    report['fonts'] = font_report(src)
    pythoncom.CoInitialize()
    watch = DialogWatch(kind, pids_of(APP_EXE[kind]), job_dir)
    watch.start()
    opts = dict(opts, watch=watch)
    t0 = time.time()
    try:
        check = {'word': check_word, 'powerpoint': check_powerpoint, 'excel': check_excel}[kind]
        check(src, job_dir, opts, report)
    except pywintypes.com_error as exc:
        report['error'] = com_message(exc)
        report['traceback'] = traceback.format_exc()[-2000:]
    except Exception as exc:
        report['error'] = f'{type(exc).__name__}: {exc}'
        report['traceback'] = traceback.format_exc()[-2000:]
    finally:
        time.sleep(0.8)  # catch a dialog raised while closing
        watch.stop()
        watch.join(3)
        pythoncom.CoUninitialize()
    report['seconds'] = round(time.time() - t0, 1)
    report['dialogs'] = watch.dialogs
    report['timed_out'] = watch.killed
    if watch.timeout_pictures:
        report['timeout_pictures'] = watch.timeout_pictures
    report['problems'] = summarize(report)
    report['ok'] = not report['problems']
    return report


def summarize(r):
    p = []
    for b in r.get('package_errors') or []:
        p.append(f'file structure: {b}')
    if r.get('opened_after_repair'):
        p.append(f"Word refused the file as it is ({first_line(r.get('open_error'))}); it opened only "
                 "with repair. A person double-clicking it gets \"Word found unreadable content\". "
                 "The checks and the PDF below are of the repaired document.")
    if r.get('open_error') and not r.get('opened'):
        p.append(f"Word refused the file ({first_line(r['open_error'])}) and could not repair it either")
    elif r.get('error'):
        p.append(f"Office could not finish: {first_line(r['error'])}")
    if r.get('timed_out'):
        seen = ', '.join(r.get('timeout_pictures', [])) or 'no window to picture'
        p.append(f'Office stopped responding; it was ended after the time limit ({seen})')
    for d in r.get('dialogs', []):
        words = ' / '.join(d['texts'][:4]) or '(text not readable; see picture)'
        p.append(f"Office showed a dialog \"{d['title']}\": {words}")
    for f in r.get('field_errors', []):
        p.append(f"field error on page {f['page']}: {f['result']} ({f['code']})")
    for t in r.get('error_text_in_body', []):
        p.append(f'error text in the document: {t}')
    p.extend(r.get('layout_problems', []))
    for e in r.get('formula_errors', []):
        p.append(f"formula error {e['sheet']}!{e['cell']}: {e['shows']} ({e['formula']})")
    missing = (r.get('fonts') or {}).get('not_installed_in_vm') or []
    if missing:
        p.append('fonts not installed in the VM (Office substitutes them): ' + ', '.join(missing))
    return p


def clean_old_jobs(root):
    limit = time.time() - KEEP_JOBS_DAYS * 86400
    for d in root.iterdir():
        try:
            if d.is_dir() and d.stat().st_mtime < limit:
                shutil.rmtree(d, ignore_errors=True)
        except OSError:
            pass


def safe_name(name):
    name = os.path.basename(name or 'file')
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', name).strip(' .') or 'file'
    stem, ext = os.path.splitext(name)
    return stem[:80] + ext[:10]


def zip_job(job_dir, report):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('report.json', json.dumps(report, ensure_ascii=False, indent=2))
        for p in sorted(job_dir.rglob('*')):
            if p.is_file() and p.name != report['file'] and p.suffix.lower() in ('.pdf', '.png'):
                z.write(p, p.relative_to(job_dir).as_posix())
    return buf.getvalue()


# ---------------------------------------------------------------- HTTP

class Handler(http.server.BaseHTTPRequestHandler):
    server_version = f'office-vm-check/{VERSION}'

    def log_message(self, fmt, *args):
        log(f'{self.client_address[0]} {fmt % args}')

    def _json(self, code, obj):
        body = json.dumps(obj, ensure_ascii=False).encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _authorized(self):
        auth = self.headers.get('Authorization', '')
        token = self.server.token
        return auth.startswith('Bearer ') and hmac.compare_digest(auth[7:].strip(), token)

    def do_GET(self):
        if self.path.split('?')[0] != '/health':
            return self._json(404, {'error': 'not found'})
        apps = {k: bool(shutil.which(v) or app_path(v)) for k, v in APP_EXE.items()}
        self._json(200, {'ok': True, 'service': 'office-vm-check', 'version': VERSION,
                         'busy': LOCK.locked(), 'office_apps': apps, 'auth_required': True})

    def do_POST(self):
        url = urllib.parse.urlparse(self.path)
        if url.path != '/check':
            return self._json(404, {'error': 'not found'})
        if not self._authorized():
            return self._json(401, {'error': 'unauthorized'})
        q = urllib.parse.parse_qs(url.query)
        name = safe_name(q.get('name', ['file'])[0])
        if app_kind(name) is None:
            return self._json(400, {'error': f'unsupported file type: {name}'})
        length = int(self.headers.get('Content-Length') or 0)
        if length <= 0 or length > MAX_UPLOAD:
            return self._json(413, {'error': f'file size {length} not in 1..{MAX_UPLOAD}'})
        data = self.rfile.read(length)
        opts = {'update_fields': q.get('update_fields', ['0'])[0] == '1',
                'png': q.get('png', ['1'])[0] != '0',
                'slideshow': q.get('slideshow', ['0'])[0] == '1'}
        root = self.server.jobs_root
        job_dir = root / f'{dt.datetime.now():%Y%m%d_%H%M%S}_{uuid.uuid4().hex[:6]}'
        job_dir.mkdir(parents=True)
        src = job_dir / name
        src.write_bytes(data)
        if not LOCK.acquire(timeout=600):
            return self._json(503, {'error': 'busy with another file for 10 minutes'})
        try:
            clean_old_jobs(root)
            if app_kind(name) == 'powerpoint' and pids_of(APP_EXE['powerpoint']):
                # PowerPoint allows one instance, so the check would run inside the open one, whose
                # dialogs may be someone's work and are not ours to close; one could block every later check.
                shutil.rmtree(job_dir, ignore_errors=True)
                return self._json(409, {'error': 'PowerPoint is already open in the VM; '
                                                 'close it there and check again'})
            log(f'job {job_dir.name}: {name} ({length} bytes) {opts}')
            report = run_job(src, job_dir, opts)
            report['job'] = job_dir.name
            (job_dir / 'report.json').write_text(json.dumps(report, ensure_ascii=False, indent=2),
                                                 encoding='utf-8')
            body = zip_job(job_dir, report)
        finally:
            LOCK.release()
        log(f'job {job_dir.name}: ok={report["ok"]} problems={len(report["problems"])} '
            f'{report["seconds"]} s')
        self.send_response(200)
        self.send_header('Content-Type', 'application/zip')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)


def app_path(exe):
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                            rf'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{exe}') as k:
            return winreg.QueryValue(k, None)
    except OSError:
        return None


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument('--host', default='0.0.0.0')
    ap.add_argument('--port', type=int, default=8766)
    ap.add_argument('--token-file', required=True)
    ap.add_argument('--jobs', default=r'C:\office-check\jobs')
    a = ap.parse_args()
    token = Path(a.token_file).read_text(encoding='utf-8').strip()
    if len(token) < 16:
        raise SystemExit('token file is empty or too short')
    srv = http.server.ThreadingHTTPServer((a.host, a.port), Handler)
    srv.token = token
    srv.jobs_root = Path(a.jobs)
    srv.jobs_root.mkdir(parents=True, exist_ok=True)
    log(f'office-vm-check {VERSION} listening on {a.host}:{a.port}, jobs in {srv.jobs_root}')
    srv.serve_forever()


if __name__ == '__main__':
    main()
