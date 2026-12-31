"""
Fill printIQ job statuses into the job number tab of a workbook you have open in
Excel. Does not edit jobs in printIQ.

  pip install playwright pywin32           (uses your installed Chrome and Excel)
  python printiq_status.py                 (lists your open workbooks to choose from)

printIQ opens in its own Chrome window, separate from your everyday Chrome.
First run: log in there, then do ONE search by hand so the script learns which
search box and button to use. Later runs repeat that search by themselves.

Searches only the series number (J486544), then matches each item (-01, -001).
Fills Status, Factory Location, Description (the job's title in printIQ) and Last
Updated (added if missing, 16 pt, columns sized to fit), colours rows green if ready
to pack and red if not, saves, and prints which packs are ready.
"Series J486544" sub-headings, a "Job Series" heading and the series list under it
are labels: never searched or coloured. Packing Sheets' "Shared with" notes move to
the right end, after the status columns, and keep their own colour.
A copy of the workbook from just before the changes is kept in
%LOCALAPPDATA%\\printiq_status\\backups.
"""
import argparse
import ctypes
import json
import os
import re
import sys
import threading
import time
from ctypes import wintypes
from datetime import datetime
from pathlib import Path
from urllib.parse import urlparse

import pythoncom
import pywintypes
import win32com.client
import win32gui
import win32process
from playwright.sync_api import Error, sync_playwright

BOARD = "https://dashinggroup.printiq.com/Boards/AllJobsBoard.aspx"
# printIQ keeps part of its pages in these two stores: always allowed, with printIQ itself. Any other
# site stays blocked unless --allow names it. Whole names only, never all of blob.core.windows.net
# (anyone can rent a store there)
PRINTIQ_FILES = ("dashinggroup.blob.core.windows.net", "printiq.blob.core.windows.net")
JOB = re.compile(r"\bJ\d{5,7}(?:-\d{1,3})?\b", re.I)

# ---- Packing rules: edit here if printIQ's wording changes ----
READY_ANY = ("finished production",)         # ready at every factory location
READY_LARGE_ONLY = ("packaging ready",)      # ready only if made in Large Format
LARGE = "large format"
GREEN, RED = 0xCEEFC6, 0xCEC7FF              # Excel wants blue-green-red order
HEADERS = ("Status", "Factory Location", "Description", "Last Updated")  # left to right
FONT_SIZE = 16                               # as the rest of the Job numbers tab
BOLD = ("Status", "Factory Location")        # the other two columns stay normal
# Packing Sheets' note beside a job number used in more than one pack: "⚠ Shared with: Tab | Pack 2"
SHARED = re.compile(r"^\W*shared with\b", re.I)
# Rows that only label series: "Series J486544" (under each pack) and "Job Series" (top of the tab)
SERIES_LABEL = re.compile(r"^(?:job\s+)?series\b", re.I)
JOB_SERIES = re.compile(r"^job\s+series\b", re.I)

DATA = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "printiq_status"
SESSION = DATA / "session.json"    # login cookies: treat like a password
CONTROLS = DATA / "controls.json"  # which box/buttons to use
BACKUPS = DATA / "backups"

# Finds each job number in the grid's rows, then the cell in its row that sits under "Status".
# The Status heading is told from any other "Status" on the page (a filter, a group) by where it
# sits: above the job rows, with their cells lined up under it; a real column heading (th,
# columnheader) wins a tie. The job number column's own heading isn't needed: its name varies.
READ_GRID = r"""() => {
  const text = e => (e.innerText || '').trim();
  const shown = e => e.getClientRects().length > 0;
  const rowOf = e => e.closest('tr,[role=row]');
  const cellsOf = row => row.matches('tr') ? [...row.cells] : [...row.querySelectorAll('[role=gridcell]')];
  const jobs = [...document.querySelectorAll('td,[role=gridcell],a,span,div')]
    .filter(e => shown(e) && /^J\d{5,7}(-\d{1,3})?$/i.test(text(e)) && rowOf(e));
  const under = (head, row) => {
    const h = (head.closest('th,td,[role=columnheader]') || head).getBoundingClientRect();
    const mid = h.left + h.width / 2;
    return cellsOf(row).find(c => { const r = c.getBoundingClientRect(); return r.left <= mid && r.right >= mid; });
  };
  const below = (head, row) => !row.contains(head)
    && row.getBoundingClientRect().top >= head.getBoundingClientRect().bottom - 1;
  let best = null, score = 0;
  for (const head of [...document.querySelectorAll('th,[role=columnheader],td,div,span,a')]) {
    if (!shown(head) || text(head) !== 'Status') continue;
    const hits = jobs.filter(e => { const r = rowOf(e), c = below(head, r) && under(head, r); return c && text(c); }).length;
    const s = hits * 2 + (head.closest('th,[role=columnheader],thead') ? 1 : 0);
    if (s > score) { best = head; score = s; }
  }
  if (!best) return null;
  const out = {};
  for (const e of jobs) {
    const row = rowOf(e), c = below(best, row) && under(best, row);
    if (c) out[text(e).toUpperCase()] = text(c);
  }
  return out;
}"""

# Reads Factory Location and Job title from the box shown for this job (and only this job).
BOX = r"""job => {
  const line = (t, name) => {
    const m = t.match(new RegExp(name + ':[^\\S\\n]*\\n?[^\\S\\n]*([^\\n]+)', 'i'));
    // Nothing filled in: the match is the box's next line, not this one's value
    return !m || /^(Job No|Job title|Type|Job value|Factory Location):/i.test(m[1]) ? '' : m[1].trim();
  };
  const w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
  while (w.nextNode()) {
    if (!/Factory Location/i.test(w.currentNode.data)) continue;
    let e = w.currentNode.parentElement;
    if (!e.getClientRects().length || getComputedStyle(e).visibility === 'hidden') continue;
    for (let i = 0; e && i < 6; e = e.parentElement, i++) {
      const t = e.innerText || '';
      const no = t.match(/Job No:\s*(J[\d-]+)/i);
      if (!no) continue;
      const place = line(t, 'Factory Location');
      if (no[1].toUpperCase() === job && place) return {place, title: line(t, 'Job title')};
      break;
    }
  }
  return null;
}"""

# Finds and tags the "next page" control. Never one inside a job's row or a calendar.
NEXT = r"""current => {
  document.querySelectorAll('[data-piq-next]').forEach(e => e.removeAttribute('data-piq-next'));
  const ok = e => e.getClientRects().length && !e.disabled
    && !e.closest('[class*=disabled i],[aria-disabled=true],[class*=calendar i],[class*=datepicker i]')
    && !/J\d{5,}/.test((e.closest('tr,[role=row]') || e).innerText || '');
  const all = [...document.querySelectorAll('a,button,input,[role=button]')].filter(ok);
  const names = e => [e.title, e.getAttribute('aria-label'), e.alt, e.value, e.innerText]
    .map(t => (t || '').trim());
  let hit = all.find(e => /\brgPageNext\b/.test(e.className)
    || names(e).some(t => /^((go to (the )?)?next( page)?\s*[>\u203a\u00bb]*|[>\u203a])$/i.test(t)));
  // Otherwise a plain row of page numbers: 1 2 3 ...
  hit = hit || all.find(e => (e.innerText || '').trim() === String(current + 1)
    && /^[\d\s.\u2026<>|\u00ab\u00bb\u2039\u203a]+$/.test(
        (e.closest('ul,tr,td,div') || e).innerText || ''));
  if (hit) hit.setAttribute('data-piq-next', '1');
  return !!hit;
}"""

# During setup only: note which controls you click in your one manual search.
RECORD = r"""() => {
  if (window.__rec) return; window.__rec = true;
  const path = e => {
    if (e.id) return '#' + CSS.escape(e.id);
    const parts = [];
    for (; e && e.nodeType === 1; e = e.parentElement) {
      if (e.id) { parts.unshift('#' + CSS.escape(e.id)); break; }
      let n = 1, s = e;
      while ((s = s.previousElementSibling)) if (s.tagName === e.tagName) n++;
      parts.unshift(e.tagName.toLowerCase() + ':nth-of-type(' + n + ')');
    }
    return parts.join(' > ');
  };
  document.addEventListener('click', ev => {
    if (!ev.isTrusted) return;
    const e = ev.target.closest('input,button,a,label') || ev.target;
    const box = e.matches('input') && /^(text|search)$/.test(e.type);
    window.__note({css: path(e), box,
      label: (e.innerText || e.value || e.placeholder || e.type || '').trim().slice(0, 40)});
  }, true);
}"""


# What Excel answers while a cell is being edited or a box is open
BUSY = (-2147418111, -2147417846, -2146777998)


def excel(action):
    """Do something in Excel, waiting if it's busy (e.g. you're typing in a cell).
    A busy Excel can also answer a name lookup with nothing, which pywin32 reports as
    AttributeError('<unknown>.Name'): waited on too, for up to two minutes."""
    told, since = False, time.time()
    while True:
        try:
            return action()
        except pywintypes.com_error as e:
            if e.hresult not in BUSY:
                raise
        except AttributeError as e:
            if not str(e).startswith("<unknown>."):
                raise
            if time.time() - since > 120:
                sys.exit("Excel didn't answer for two minutes. Close any open box in Excel, press Enter or "
                         "Esc if a cell is being edited, then run again.")
        if not told:
            print("Excel is busy. Finish typing in the cell or close any open box...")
            told = True
        time.sleep(1)


def excel_window(hwnd):
    """Excel's own object for one of its workbook windows."""
    found = ctypes.c_void_p()
    iid = (ctypes.c_byte * 16).from_buffer_copy(bytes(pythoncom.IID_IDispatch))
    ctypes.oledll.oleacc.AccessibleObjectFromWindow(
        wintypes.HWND(hwnd), wintypes.DWORD(0xFFFFFFF0), ctypes.byref(iid), ctypes.byref(found))
    try:
        return win32com.client.Dispatch(pythoncom.ObjectFromAddress(found.value, pythoncom.IID_IDispatch))
    finally:  # let go of the first hold on it (pywin32 has its own), else Excel stays on, hidden, once closed
        ctypes.WINFUNCTYPE(ctypes.c_ulong)(2, "Release")(found)


def open_workbooks():
    """The workbooks in every Excel on screen: ([(workbook, name, read-only, folder)], whether an
    Excel was too busy to answer, [names open in Protected View]).
    Windows' own "active Excel" isn't asked: it names only one, which can be a hidden, empty Excel
    that File Explorer or Outlook runs to preview a file, and then no workbook was ever found
    (31 Dec 2026). A hidden Excel (a preview, the Warehouse app at work) is never listed."""
    windows = []
    win32gui.EnumWindows(lambda h, _: windows.append(h), None)
    books, asked, busy, protected = [], set(), False, []
    for hwnd in windows:
        try:
            if win32gui.GetClassName(hwnd) != "XLMAIN" or not win32gui.IsWindowVisible(hwnd):
                continue
            title = win32gui.GetWindowText(hwnd)
            view = re.search(r"\W*protected view\b", title, re.I)
            if view:  # can't be read or written until Enable Editing is clicked
                protected.append(title[:view.start()].strip() or title)
                continue
            pid = win32process.GetWindowThreadProcessId(hwnd)[1]
            desk = win32gui.FindWindowEx(hwnd, 0, "XLDESK", None)
            sheet = win32gui.FindWindowEx(desk, 0, "EXCEL7", None) if desk else 0
        except pywintypes.error:  # closed in the meantime
            continue
        if not sheet or pid in asked:
            continue
        try:
            found = [(b, b.Name, b.ReadOnly, b.Path) for b in excel_window(sheet).Application.Workbooks]
        except (pywintypes.com_error, AttributeError, OSError) as e:
            if getattr(e, "hresult", None) in BUSY or str(e).startswith("<unknown>."):
                asked.add(pid)
                busy = True
            continue  # anything else: another window of the same Excel may answer
        asked.add(pid)
        books += found
    return books, busy, protected


def pick_workbook():
    """Choose from the workbooks open in Excel right now."""
    told = False
    while True:
        books, busy, protected = open_workbooks()
        if busy and not books:
            if not told:
                print("Excel is busy. Finish typing in the cell or close any open box...")
                told = True
            time.sleep(1)
            continue
        told = False
        if protected:
            print(f"In Protected View, can't be used yet: {', '.join(protected)}\n"
                  "  Click Enable Editing in Excel first.")
        if not books:
            input("No open workbook found. Open it in Excel, then press Enter... ")
            continue
        print("Workbooks open in Excel:")
        for i, (_, name, read_only, _) in enumerate(books, 1):
            print(f"  {i}. {name}{'  (read-only)' if read_only else ''}")
        if busy:
            print("  Another Excel is busy (a cell being edited, or a box open): its workbooks aren't listed.")
        answer = input("Type a number, or press Enter to refresh the list: ").strip()
        if not (answer.isdigit() and 1 <= int(answer) <= len(books)):
            continue
        book, _, read_only, folder = books[int(answer) - 1]
        if read_only or not folder:
            print("That one can't be saved: it's read-only or has never been saved.\n")
            continue
        return book


def sheet_rows(ws):
    """Every row of the tab from row 1, column A, as tuples of values."""
    used = ws.UsedRange
    values = used.Value
    if not isinstance(values, tuple):  # a single cell comes back bare
        values = ((values,),)
    left = (None,) * (used.Column - 1)
    return [()] * (used.Row - 1) + [left + tuple(row) for row in values]


def written(grid, rows, col):
    """{job: what an earlier run put in this column} (col None: no such column yet). Only rows of one
    job: a row standing for several has their values joined, which are nobody's own."""
    out = {}
    for r, js in rows.items():
        value = grid[r - 1][col - 1] if col and len(grid[r - 1]) >= col else None
        text = " ".join(str(value).split()) if value is not None else ""
        if len(js) == 1 and "-" in js[0] and text:
            out[js[0]] = text
    return out


def read_jobs(book, sheet):
    """Reads the job tab. Returns a dict with:
    name, rows {row: [jobs]}, packs [(heading, [jobs])], cols {header: column},
    head (row for the headers), last_col (the last one used, the shared notes left
    out), shared (the column of Packing Sheets' "Shared with" notes, or None), and known and
    titles ({job: Factory Location} and {job: Description} an earlier run wrote)."""
    every = [ws.Name for ws in book.Worksheets]
    names = [sheet] if sheet else ([n for n in every if "job" in n.lower()] or every)
    for name in names:
        grid = sheet_rows(book.Worksheets(name))
        # The "Shared with" notes' column: never read for job numbers, and moved to the
        # right end when the status columns are added (fill)
        shared = next((c for row in grid for c, v in enumerate(row, 1)
                       if v is not None and SHARED.match(str(v).strip())), None)
        rows, packs, cols, head, last_col, other = {}, [], {}, None, 0, []
        series_list = False  # the row under a "Job Series" heading lists the series
        top = None  # the "Job Series" heading, else the first pack heading: new headers go there
        for r, row in enumerate(grid, 1):
            cells = [(c, str(v).strip()) for c, v in enumerate(row, 1)
                     if v is not None and str(v).strip() and c != shared]
            last_col = max([last_col, *(c for c, _ in cells)])
            found = [m.upper() for c, v in cells if c not in cols.values()
                     for m in JOB.findall(v)]
            first = cells[0][1] if cells else ""
            # "Series J486544", "Job Series" and the series listed under it only label
            # the job numbers: they're neither searched nor coloured
            if series_list or SERIES_LABEL.match(first):
                series_list = bool(JOB_SERIES.match(first))
                if series_list and top is None:
                    top = r
                found = []
            # Pack headings look like "DL ... | Pack 4", even if they mention a job.
            elif re.search(r"\bpack\b", first, re.I) and not JOB.fullmatch(first):
                packs.append((" ".join(first.split()), []))
                if top is None:
                    top = r
                found = []
            if not found:
                other.append(r)
                for h in HEADERS:
                    for c, v in cells:
                        if v.lower() == h.lower() and h not in cols:
                            cols[h], head = c, r
                continue
            full = [j for j in found if "-" in j]
            # A series number beside its own item is just a label, so skip it.
            keep = [j for j in found if "-" in j
                    or not any(f.startswith(j + "-") for f in full)]
            rows[r] = list(dict.fromkeys(keep))
            if packs:
                packs[-1][1].extend(rows[r])
        if rows:
            if head is None and top is not None and top < min(rows):
                head = top  # the top of the tab: beside "Job Series", or the first pack's heading
            if head is None:  # just above the first job, else the nearest spare row
                above = [r for r in other if r < min(rows)]
                head = max(above) if above else min(other, default=max(rows) + 1)
            # What an earlier run wrote (a job has one Factory Location and one title): those jobs aren't
            # hovered again
            return dict(name=name, rows=rows, packs=[p for p in packs if p[1]],
                        cols=cols, head=head, last_col=last_col, shared=shared,
                        known={j: t for j, t in written(grid, rows, cols.get("Factory Location")).items()
                               if " / " not in t},
                        titles=written(grid, rows, cols.get("Description")))
    sys.exit(f"No job numbers found in: {', '.join(names)}. Try --sheet \"tab name\".")


def read_grid(page):
    for frame in page.frames:
        try:
            rows = frame.evaluate(READ_GRID)
        except Error:  # page is mid-reload
            continue
        if rows is not None:
            return rows
    return None


def on_board(page):
    return (urlparse(page.url).path.lower() == urlparse(BOARD).path.lower()
            and read_grid(page) is not None)


def board_page(ctx):
    """The tab showing the All Jobs board with its grid, if any (printIQ may open it in a new tab)."""
    return next((pg for pg in ctx.pages if on_board(pg)), None)


def signing_in(ctx):
    """Whether a tab still shows a password box: the sign-in hasn't finished."""
    for pg in ctx.pages:
        for frame in pg.frames:
            try:
                if frame.evaluate("() => [...document.querySelectorAll('input[type=password]')]"
                                  ".some(e => e.getClientRects().length > 0)"):
                    return True
            except Error:
                continue
    return False


# What a tab shows, for the message when the board can't be seen: only whether the grid's
# headings are there and whether the page has finished loading, never any job details.
FACTS = r"""() => {
  const text = e => (e.innerText || '').trim();
  const shown = e => e.getClientRects().length > 0;
  const all = [...document.querySelectorAll('th,td,div,span,a')].filter(shown);
  const headings = [...document.querySelectorAll('th,[role=columnheader]')].filter(shown)
    .map(e => text(e).replace(/\s+/g, ' ').slice(0, 25)).filter(Boolean);
  return {status: all.some(e => text(e) === 'Status'),
          jobs: new Set(all.filter(e => /^J\d{5,7}(-\d{1,3})?$/i.test(text(e)) && e.closest('tr,[role=row]'))
                    .map(text)).size,
          headings: [...new Set(headings)].slice(0, 15),
          ready: document.readyState};
}"""


def why_not_board(ctx, allowed, blocked, sockets, failed):
    """Lines saying why the board wasn't found: where each tab is (site and path only), whether
    the grid's headings were seen, live connections to sites not allowed, and what failed."""
    lines = []
    for pg in ctx.pages:
        facts = []
        for frame in pg.frames:
            try:
                facts.append(frame.evaluate(FACTS))
            except Error:
                continue
        where = f"{urlparse(pg.url).hostname or ''}{urlparse(pg.url).path}" or pg.url[:40]
        status = "found" if any(f["status"] for f in facts) else "NOT found"
        state = "finished loading" if any(f["ready"] == "complete" for f in facts) else "still loading"
        jobs = sum(f["jobs"] for f in facts)
        lines.append(f"  Tab on {where}: 'Status' heading {status}, {jobs} job numbers in rows, {state}")
        headings = list(dict.fromkeys(h for f in facts for h in f["headings"]))
        if headings:  # the grid's column names only: no job details
            lines.append(f"    Column headings: {' | '.join(headings)}")
    for host in sorted(sockets):
        lines.append(f"  Live connection (WebSocket) to {host}"
                     + ("" if host in allowed else "  <- not allowed: try --allow " + host))
    for host, why in sorted(failed.items()):
        lines.append(f"  Couldn't load from {host}: {', '.join(sorted(why))}")
    lines.append(f"  Sites blocked: {', '.join(sorted(blocked)) or 'none'}")
    return "\n".join(lines)


def ask(page, prompt):
    """input() while the browser keeps working. Lock 2 answers the page's requests only while
    Playwright gets to run: a plain input() froze every request until Enter was pressed, so a
    sign-in (or the setup search) never finished. The typing waits in a thread of its own."""
    answer = {}
    reader = threading.Thread(target=lambda: answer.setdefault("text", input(prompt)), daemon=True)
    reader.start()
    while reader.is_alive():
        try:
            page.wait_for_timeout(200)
        except Error:  # the tab was closed: nothing left to serve
            time.sleep(0.2)
    return answer.get("text", "")


# printIQ's answer to a password it didn't take, or to a locked account
LOGIN_REFUSED = re.compile(r"login attempt was not successful|account\s+(?:has\s+been\s+|is\s+)?"
                           r"(?:temporarily\s+)?locked|locked\s+out", re.I)


def login_refused(ctx):
    """Whether a sign-in page says the login didn't work (only on a page with "login" in its address
    or a password box showing, so a job called "Locked" on the board never counts)."""
    for pg in ctx.pages:
        for frame in pg.frames:
            try:
                if "login" not in urlparse(frame.url).path.lower() and not frame.evaluate(
                        "() => [...document.querySelectorAll('input[type=password]')].some(e => e.getClientRects().length)"):
                    continue
                if LOGIN_REFUSED.search(frame.evaluate("() => document.body ? document.body.innerText : ''")):
                    return True
            except Error:
                continue
    return False


def wait_for_login(ctx, page, seconds):
    """While the user logs in in Chrome: the board, in any tab, once it shows its grid. The browser
    keeps working all the while (no input()). printIQ goes back to the board by itself after
    sign-in (Login.aspx?ReturnUrl=...); if it lands elsewhere, one trip to the board's address,
    and only once the password box has gone, so nothing typed is cleared.
    Once signed in the login is kept straight away (SESSION), so a later run needn't ask for it even if
    this one stops before the board. If printIQ says the login didn't work, the script stops there:
    a mistyped password costs one attempt, never several (too many lock the account)."""
    board_path = urlparse(BOARD).path.lower()
    seen_form, since, tried, kept = False, None, False, False
    for i in range(int(seconds * 2)):
        found = board_page(ctx)
        if found:
            return found
        if login_refused(ctx):
            sys.exit("\nprintIQ says the login didn't work. The script has stopped, so no more attempts are made.\n"
                     "Don't try again here: log in once in a normal Chrome window to check the password\n"
                     "(too many failed attempts lock the account), then run the script again.")
        form = signing_in(ctx)
        seen_form = seen_form or form
        if seen_form and not form and not kept and any(
                urlparse(pg.url).hostname == urlparse(BOARD).hostname and "login" not in urlparse(pg.url).path.lower()
                for pg in ctx.pages):
            kept = True  # signed in: keep the login cookie now (never the password)
            ctx.storage_state(path=str(SESSION))
        away = not any(urlparse(pg.url).path.lower() == board_path for pg in ctx.pages)
        since = (since if since is not None else i) if (seen_form and not form and away) else None
        if since is not None and i - since >= 10 and not tried:  # 5 s signed in, not on the board
            tried = True
            try:
                page.goto(BOARD, wait_until="domcontentloaded")
            except Error:
                pass  # printIQ took it somewhere itself: keep watching
        page.wait_for_timeout(500)
    return None


def wait_for(page, check, seconds):
    for _ in range(int(seconds * 2)):
        result = check()
        if result:
            return result
        page.wait_for_timeout(500)
    return None


def learn(page):
    clicks = []
    page.context.expose_binding("__note", lambda source, c: clicks.append(c))
    page.context.add_init_script(f"({RECORD})()")
    for frame in page.frames:
        frame.evaluate(RECORD)
    print("\nSETUP: in the browser window, do one normal search:")
    print("  1. click the search box and type a job number, e.g. J486544")
    print("  2. click 'Search all'")
    print("  3. click the blue search button (click it, don't press Enter)")
    print("Click nothing else. When the results show, come back here.")
    ask(page, "Press Enter here when done... ")
    page.wait_for_timeout(500)  # lets the recorded clicks arrive
    box = next((i for i, c in enumerate(clicks) if c["box"]), None)
    if box is None or box == len(clicks) - 1:
        sys.exit("Didn't see a click in the search box then on a button. Run with --setup.")
    steps = []
    for c in clicks[box:]:
        if c not in steps and not (steps and c["box"]):
            steps.append(c)
    print("\nEvery search will click exactly these, and nothing else:")
    for c in steps:
        print(f"   {'[search box]' if c['box'] else c['label'] or c['css']}")
    if ask(page, "Is that right? (y/n) ").strip().lower() != "y":
        sys.exit("Nothing saved. Run with --setup to try again.")
    CONTROLS.write_text(json.dumps(steps, indent=1))
    return steps


def find(page, css, seconds=0.0):
    """A control learned at setup, in whichever frame has it once and shows it; waits up to seconds
    for it to show. None when it doesn't."""
    for _ in range(max(1, int(seconds * 5))):
        for frame in page.frames:
            try:
                loc = frame.locator(css)
                if loc.count() == 1 and loc.is_visible():
                    return loc
            except Error:
                continue
        if seconds:
            page.wait_for_timeout(200)
    return None


# What a learned click is: a tick box or option (or the label of one), and whether it's on
KIND = r"""e => {
  const c = e.matches('input') ? e : e.control;
  return {toggle: !!(c && /^(checkbox|radio)$/i.test(c.type)), on: !!(c && c.checked)};
}"""
_searched = []  # searches done this run: the second on, a panel left open needn't be opened again


def search(page, term, steps):
    """Repeats the search learned at setup, as a person would: clicks the search box and types the
    series key by key (the page may show its buttons only once it sees typing), then each control
    in turn, waiting for it to show. A tick box or option ("Search all") is only ever switched on,
    never off: setup notes a label and its box as two clicks. On a later search, a button that
    opens what the next control sits in (Advanced Search) is left alone when that's already open."""
    box = find(page, steps[0]["css"], 10)
    if box is None:
        sys.exit("\nCan't see the search box learned at setup. Run again with --setup.")
    box.click()
    box.fill("")
    box.press_sequentially(term, delay=40)
    rest, again = steps[1:], bool(_searched)
    for i, step in enumerate(rest):
        name = step.get("label") or step["css"]
        last = i == len(rest) - 1
        # After the first search printIQ leaves its search panel open (Search all still on, the Search
        # button showing) and Advanced Search goes: what opened the panel isn't needed or shown again
        target = find(page, step["css"], 8 if last or not again else 1.5)
        if target is None:
            if again and not last:
                continue
            sys.exit(f"\nCan't see '{name}' (click {i + 2} of the learned search) after typing {term}.\n"
                     "Run again with --setup and do the search once more, exactly as you would by hand.")
        kind = target.evaluate(KIND)
        if kind["toggle"]:
            if not kind["on"]:
                target.click()
            continue
        if not last and again and find(page, rest[i + 1]["css"]):
            continue  # it opens the next control, which is showing already: a click could close it
        target.click()
    _searched.append(term)

    def matches():
        rows = read_grid(page) or {}
        hits = {j: s for j, s in rows.items() if j == term or j.startswith(term + "-")}
        # Only trust the grid once the previous search's rows have gone.
        return hits if hits and len(hits) == len(rows) else None

    if not wait_for(page, matches, 25):
        return {}
    page.wait_for_timeout(700)
    state = rows_250(page)  # every result on one page, where it can be set (the grid reloads)
    if state == "set":
        page.wait_for_timeout(1500)
        wait_for(page, matches, 25)
    elif state != "already" and "rows" not in _told:
        _told.add("rows")
        print("\n      Couldn't set 'Rows per page' to 250 here: keep it on 250 in printIQ (the run says if a "
              "series has more jobs than it read).")
    return matches() or {}


# The grid's "Rows per page" list: tagged and its 250 option's value returned, or what stops it
ROWS_PER_PAGE = r"""() => {
  const shown = e => e.getClientRects().length > 0;
  for (const s of document.querySelectorAll('select')) {
    const near = (s.closest('div,td,tr,span') || s.parentElement || s).innerText || '';
    if (!shown(s) || !/rows\s*per\s*page/i.test(near)) continue;
    const opt = [...s.options].find(o => o.text.trim() === '250' || o.value.trim() === '250');
    if (!opt) return 'no 250';
    if (s.value === opt.value) return 'already';
    s.setAttribute('data-piq-rows', '1');
    return 'value:' + opt.value;
  }
  return 'none';
}"""
# "Showing 1 to 20 of 20": how many jobs printIQ found for the search, or null
FOOTER = r"""() => {
  const m = (document.body ? document.body.innerText : '').match(/Showing\s+\d+\s+to\s+\d+\s+of\s+(\d+)/i);
  return m ? Number(m[1]) : null;
}"""
_told = set()  # notes said once a run


def rows_250(page):
    """Puts the grid's "Rows per page" on 250, so a series' jobs are on one page. Returns 'set',
    'already', or why it couldn't ('none': no such list here, 'no 250')."""
    found = "none"
    for frame in page.frames:
        try:
            got = frame.evaluate(ROWS_PER_PAGE)
        except Error:
            continue
        if got.startswith("value:"):
            frame.locator("select[data-piq-rows]").select_option(got[len("value:"):])
            return "set"
        if got != "none":
            return got
    return found


def footer_total(page):
    for frame in page.frames:
        try:
            total = frame.evaluate(FOOTER)
        except Error:
            continue
        if total is not None:
            return total
    return None


def next_page(page, term, current, before):
    """Go to the next page of results. Returns its rows, or {} if there isn't one."""
    for frame in page.frames:
        try:
            if not frame.evaluate(NEXT, current):
                continue
            frame.locator("[data-piq-next]").click(timeout=5000)
        except Error:
            continue

        def changed():
            rows = read_grid(page) or {}
            return rows if (rows and set(rows) != set(before)
                            and all(j.split("-")[0] == term for j in rows)) else None
        if wait_for(page, changed, 12):
            page.wait_for_timeout(500)
            return changed() or {}
        return {}
    return {}


def job_box(page, job):
    """Hover over the job number (no click) and read the box: (Factory Location, Job title)."""
    exact = re.compile(rf"^\s*{re.escape(job)}\s*$", re.I)
    for _ in range(2):
        for frame in page.frames:
            link = frame.locator("tr, [role=row]").get_by_text(exact).first
            try:
                if link.count() == 0:
                    continue
                page.mouse.move(0, 0)
                page.wait_for_timeout(150)
                link.hover(timeout=5000)
                for _ in range(20):
                    page.wait_for_timeout(150)
                    for f in page.frames:
                        found = f.evaluate(BOX, job)
                        if found:
                            return found["place"], found["title"]
            except Error:
                continue
    return "", ""


def look_up(page, base, steps, jobs, seen, places, titles):
    """Search one series and read every page needed. Returns pages read."""
    listed = [j for j in jobs if j.startswith(base + "-")]
    hits, pages = search(page, base, steps), 0
    while hits:
        pages += 1
        seen.update(hits)
        # Only hover over jobs in the sheet. A bare J486544 with no items listed
        # stands for whatever printIQ has under it.
        want = [j for j in hits if j in jobs or not listed]
        for job in want:
            if not places.get(job) or not titles.get(job):  # both in the sheet already: no hover needed
                place, title = job_box(page, job)
                places[job] = place or places.get(job, "")
                titles[job] = title or titles.get(job, "")
        if (all(j in seen for j in listed) if listed else base in seen) or pages >= 100:
            break
        hits = next_page(page, base, pages, hits)
    # printIQ's own count ("Showing 1 to 250 of 300"): more than were read means a page was missed
    total, got = footer_total(page), sum(j.split("-")[0] == base for j in seen)
    if pages and total and total > got:
        print(f"\n      printIQ says {total} jobs for {base}, but {got} were read: set 'Rows per page' to "
              f"250 in printIQ and run again")
    return pages


def items_of(job, jobs, seen):
    """What a row stands for: the job itself, or a bare series number's items."""
    if "-" in job or job in seen:
        return [job]
    return ([j for j in jobs if j.startswith(job + "-")]
            or [j for j in seen if j.startswith(job + "-")] or [job])


def is_ready(job, seen, places):
    status = " ".join(seen.get(job, "").lower().split())
    return status in READY_ANY or (
        status in READY_LARGE_ONLY and places.get(job, "").lower() == LARGE)


def pack_report(packs, jobs, seen, places, checked):
    done, waiting = [], []
    for name, members in packs:
        items = list(dict.fromkeys(i for j in members for i in items_of(j, jobs, seen)))
        good = [j for j in items if is_ready(j, seen, places)]
        if len(good) == len(items):
            done.append(f"  {name}  ({len(items)} jobs)")
            continue
        held = {}
        for j in items:
            if j in good:
                continue
            why = (seen.get(j) or "Not found") if j.split("-")[0] in checked else "Not checked"
            if why.lower() in READY_LARGE_ONLY:
                why += f", {places.get(j) or 'factory location not read'}"
            held.setdefault(why, []).append(j)
        waiting.append(f"  {name}  ({len(good)} of {len(items)} ready)")
        waiting += [f"      {why}: {', '.join(js)}" for why, js in held.items()]
    print("\n===== READY TO PACK =====", *(done or ["  none"]), sep="\n")
    print("\n===== NOT READY =====", *(waiting or ["  none"]), sep="\n")


def fill(book, tab, results):
    """Write {row: (status, location, description, ready)} into the open workbook. Packing Sheets'
    "Shared with" notes move to the right end, after the status columns, first: every
    other cell of a row gets its green or red, the notes keep their own colour.
    A sheet from before there was a Description gets one, left of its Last Updated.
    Each change waits for a busy Excel on its own: done again from the top, a column would be
    put in or moved twice."""
    ws = excel(lambda: book.Worksheets(tab["name"]))
    cols, last_col, shared = dict(tab["cols"]), tab["last_col"], tab.get("shared")  # last_col leaves the notes out
    new = [h for h in HEADERS if h not in cols]
    stamp_col = cols.get("Last Updated")
    if stamp_col and "Description" not in cols:
        def clear_copy():  # else Excel puts in the cells you last copied, not an empty column
            book.Application.CutCopyMode = False
        excel(clear_copy)
        excel(lambda: ws.Columns(stamp_col).Insert())
        cols = {h: c + (c >= stamp_col) for h, c in cols.items()}
        cols["Description"] = stamp_col
        last_col += 1
        if shared and shared >= stamp_col:
            shared += 1
    spare = last_col + 1
    for h in new:
        if h not in cols:
            cols[h], spare = spare, spare + 1
    last = max(last_col, *cols.values())
    if shared and shared <= last:
        # Moved whole (values, colours, borders, width): the cells left behind are empty
        width = excel(lambda: ws.Columns(shared).ColumnWidth)
        excel(lambda: ws.Columns(shared).Cut(ws.Columns(last + 1)))

        def keep_width():
            ws.Columns(last + 1).ColumnWidth = width
        excel(keep_width)
    for h in new:
        def heading(h=h):
            ws.Cells(tab["head"], cols[h]).Value = h
        excel(heading)
    now = (datetime.now() - datetime(1899, 12, 30)).total_seconds() / 86400
    for r, (status, place, title, good) in results.items():
        def write(r=r, status=status, place=place, title=title, good=good):
            ws.Cells(r, cols["Status"]).Value = status
            ws.Cells(r, cols["Factory Location"]).Value = place
            # Typed by people in printIQ: the ' keeps it as text ("=..." is no formula, "1/2" no date)
            ws.Cells(r, cols["Description"]).Value = "'" + title if title else None
            stamp = ws.Cells(r, cols["Last Updated"])
            stamp.NumberFormat = "dd/mm/yyyy hh:mm"
            stamp.Value2 = now  # Excel's own date number
            ws.Range(ws.Cells(r, 1), ws.Cells(r, last)).Interior.Color = (
                GREEN if good else RED)
        excel(write)
    used = [tab["head"], *tab["rows"]]
    for h in HEADERS:
        def size(c=cols[h], bold=h in BOLD):  # said for each: a column put in copies its neighbour's
            font = ws.Range(ws.Cells(min(used), c), ws.Cells(max(used), c)).Font
            font.Size, font.Bold = FONT_SIZE, bold
            ws.Columns(c).AutoFit()
        excel(size)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--sheet", help="tab name, if the job tab isn't picked up")
    ap.add_argument("--setup", action="store_true", help="learn the search controls again")
    ap.add_argument("--limit", type=int, help="trial run: only search the first N series")
    ap.add_argument("--allow", action="append", default=[], metavar="HOST",
                    help="also allow this site, e.g. a Microsoft sign-in page")
    a = ap.parse_args()

    book = pick_workbook()
    name = book.Name
    tab = excel(lambda: read_jobs(book, a.sheet))
    if book.Worksheets(tab["name"]).ProtectContents:
        sys.exit(f"The tab '{tab['name']}' is protected. Unprotect it in Excel first.")
    jobs = list(dict.fromkeys(j for js in tab["rows"].values() for j in js))
    bases = list(dict.fromkeys(j.split("-")[0] for j in jobs))[: a.limit]
    print(f"Tab '{tab['name']}': {len(jobs)} job numbers, {len(tab['packs'])} packs, "
          f"{len(bases)} series to search")
    DATA.mkdir(parents=True, exist_ok=True)

    allowed = {urlparse(BOARD).hostname, *PRINTIQ_FILES, *a.allow}
    blocked = set()

    def refuse(host):
        """A site not on the allowed list: said straight away, so a sign-in that hangs on it
        names the site to allow."""
        if host and host not in allowed and host not in blocked:
            blocked.add(host)
            print(f"\n  Blocked {host} (not on the allowed list). If the page stops loading, "
                  f"run again with --allow {host}")

    def gate(route):
        host = urlparse(route.request.url).hostname
        if host is None or host in allowed:  # None = data:/blob:, no network
            route.continue_()
        else:
            refuse(host)
            route.abort()

    # Lock 1: the browser itself can't look up any other site's address.
    rules = "MAP * ~NOTFOUND , " + " , ".join(f"EXCLUDE {h}" for h in sorted(allowed))
    with sync_playwright() as p:
        browser = p.chromium.launch(channel="chrome", headless=False,
                                    args=[f"--host-resolver-rules={rules}"])
        ctx = browser.new_context(
            storage_state=str(SESSION) if SESSION.exists() else None,
            accept_downloads=False, service_workers="block", no_viewport=True)
        ctx.route("**/*", gate)  # Lock 2: refuse and list requests to other sites
        # For the message if the board can't be seen: live connections (which the locks see
        # only as names: Lock 2 doesn't catch them) and requests that failed for another reason
        sockets, failed = set(), {}

        def watch(pg):
            pg.on("websocket", lambda ws: sockets.add(urlparse(ws.url).hostname))

        def on_failed(request):
            host = urlparse(request.url).hostname
            why = (request.failure or "").strip()
            if host and host not in blocked and "ERR_ABORTED" not in why:
                failed.setdefault(host, set()).add(why or "failed")
        ctx.on("page", watch)
        ctx.on("requestfailed", on_failed)
        # Every request, the ones a redirect leads to as well: Lock 2 sees only the first of a
        # redirect chain, so a sign-in that hands over to another site is caught (by Lock 1) here
        ctx.on("request", lambda request: refuse(urlparse(request.url).hostname))
        page = ctx.new_page()
        watch(page)
        try:
            page.goto(BOARD, wait_until="domcontentloaded")
        except Error:
            pass  # printIQ sent it on (to its sign-in page) before it finished: watched below

        found = wait_for(page, lambda: board_page(ctx), 8)
        if not found:
            # No Enter to press: the script watches for the board, the browser working throughout
            print("\nLog in to printIQ in the new Chrome window and choose Decline on cookies.")
            print("The script carries on by itself once the All Jobs board shows (it waits up to "
                  "5 minutes; Ctrl+C here stops it).")
            found = wait_for_login(ctx, page, 300)
            if not found:
                print("Can't see the All Jobs board. What the browser shows (no job details):")
                print(why_not_board(ctx, allowed, blocked, sockets, failed))
                sys.exit("Send these lines to whoever looks after this script. If a site above says "
                         "'not allowed', run again with --allow and that site.")
        page = found  # the tab with the board (printIQ may have opened it in a new one)
        ctx.storage_state(path=str(SESSION))

        if a.setup or not CONTROLS.exists():
            steps = learn(page)
        else:
            steps = json.loads(CONTROLS.read_text())

        # Already in the sheet: only the jobs without a Factory Location or Description are hovered over
        seen, places, titles, checked = {}, dict(tab["known"]), dict(tab["titles"]), set()
        both = places.keys() & titles.keys()
        if both:
            print(f"{len(both)} job numbers already have their Factory Location and Description: not hovered again")
        try:
            for i, base in enumerate(bases, 1):
                print(f"[{i}/{len(bases)}] {base}", end=" ", flush=True)
                pages = look_up(page, base, steps, jobs, seen, places, titles)
                if not on_board(page):
                    print("Logged out or moved off the board, stopping early.")
                    break
                checked.add(base)
                count = sum(j.split("-")[0] == base for j in seen)
                print(f"{count} items, {pages} page(s)" if pages else "not found")
                if base in seen and not any(j.startswith(base + "-") for j in seen) \
                        and any(j.startswith(base + "-") for j in jobs):
                    # The sheet lists its items (-01 ...), printIQ only the job itself: worth knowing
                    print(f"      printIQ listed {base} as one job, not its items (-01 ...): "
                          "tell whoever looks after this script")
                page.wait_for_timeout(1000)  # be gentle on the server
            ctx.storage_state(path=str(SESSION))
        finally:
            if checked:
                pack_report(tab["packs"], jobs, seen, places, checked)
                if not tab["packs"]:
                    print("  (No pack headings found in the tab, so no pack summary.)")
                BACKUPS.mkdir(exist_ok=True)
                excel(lambda: book.SaveCopyAs(str(BACKUPS / name)))
                # Read again in case rows moved in Excel during the run.
                tab = excel(lambda: read_jobs(book, tab["name"]))
                jobs = list(dict.fromkeys(j for js in tab["rows"].values() for j in js))
                results = {}
                for r, js in tab["rows"].items():
                    if any(j.split("-")[0] not in checked for j in js):
                        continue  # not searched this time: leave the row alone
                    items = [i for j in js for i in items_of(j, jobs, seen)]
                    join = lambda vals: " / ".join(dict.fromkeys(v for v in vals if v))
                    results[r] = (join(seen.get(i) or "NOT FOUND" for i in items),
                                  join(places.get(i, "") for i in items),
                                  join(titles.get(i, "") for i in items),
                                  all(is_ready(i, seen, places) for i in items))
                fill(book, tab, results)
                excel(lambda: book.Save())
        browser.close()

    if not checked:
        sys.exit("Nothing was read, so the workbook wasn't changed.")
    blank = [j for j in jobs if j in seen and not places.get(j)]
    if blank:
        print(f"\nFactory location couldn't be read for: {', '.join(blank)}")
    untitled = [j for j in jobs if j in seen and not titles.get(j) and j not in blank]
    if untitled:
        print(f"\nNo description (Job title) in printIQ for: {', '.join(untitled)}")
    green = sum(r[-1] for r in results.values())
    print(f"\nSaved in {name}: {green} rows green, {len(results) - green} red, "
          f"{len(tab['rows']) - len(results)} not searched")
    print(f"Sites contacted: {', '.join(sorted(allowed))}")
    print(f"Sites blocked:   {', '.join(sorted(blocked)) or 'none'}")


if __name__ == "__main__":
    main()
