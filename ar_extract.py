#!/usr/bin/env python3
"""
Annual Report Financials Extractor
==================================

For every annual-report PDF in a folder, saves two PDFs:

    CFS    Consolidated Balance Sheet, Statement of Profit and Loss and
           Cash Flow Statement, followed by the "Revenue from operations" and
           "Other expenses" notes (banks: Schedules 13, 14 and 16)
           (the Statement of Changes in Equity is left out)
    CFSN   Notes to the Consolidated Financial Statements

Files are named <Company>_<FY>_CFS.pdf and <Company>_<FY>_CFSN.pdf, with the
company and year read from the report itself.

Most people should use the window (double-click "Extract Financials.bat" on Windows,
or "Extract Financials.command" on a Mac).
Command line, mainly for testing:
    python ar_extract.py "C:\\...\\Annual_Reports"
    python ar_extract.py "C:\\...\\Annual_Reports" --dry-run
    python3 ar_extract.py ~/Documents/Annual_Reports              (Mac)
"""

import argparse
import datetime
import os
import re
import unicodedata
import sys
from dataclasses import dataclass, field

try:
    import pypdfium2 as pdfium
    from pypdf import PdfReader, PdfWriter
except ImportError:
    sys.exit("Missing libraries. Install them with:\n    pip install pypdf pypdfium2")

SECTIONS = {
    "cfs": "Consolidated Financial Statements",
    "cfsn": "Notes to Consolidated Financial Statements",
}
FILE_TAG = {"cfs": "CFS", "cfsn": "CFSN"}
OUT_DIR_NAME = "Extracted"

HEADING_ZONE = 0.35      # top share of the page searched for headings
MAX_HEADING_WORDS = 16   # a heading line is short; body text is not


# ---------------------------------------------------------------- text utils

LIGATURE_FIXES = [  # broken fi/fl/ff ligatures (no text mapping in the PDF) come out as U+FFFD
    ("\ufffdo", "flo"), ("\ufffdect", "ffect"), ("\ufffder", "ffer"), ("\ufffd", "fi")]


def norm(s):
    s = unicodedata.normalize("NFKC", s)  # real ligature characters (U+FB01 etc.) -> letters
    if "\ufffd" in s:
        for bad, good in LIGATURE_FIXES:
            s = s.replace(bad, good)
    s = s.lower().replace("\u2019", "").replace("'", "").replace("`", "")
    s = s.replace("&", " and ")
    s = re.sub(r"[^a-z0-9\-\s]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


@dataclass
class Page:
    index: int
    full: str            # normalized text of the whole page
    head_lines: list     # normalized lines in the heading zone
    all_lines: list      # normalized lines of the whole page
    has_text: bool
    ctx: str = ""        # basis the surrounding pages point to (see set_context)
    boiler: frozenset = frozenset()   # running header/footer lines of this report


def read_pages(path):
    pdf = pdfium.PdfDocument(path)
    pages = []
    for i in range(len(pdf)):
        page = pdf[i]
        tp = page.get_textpage()
        raw = tp.get_text_range() or ""
        if page.get_rotation() in (90, 270):
            head_raw = raw  # rotated landscape page: "top" is unreliable
        else:
            # The crop box, not (0, 0, width, height): some PDFs don't start at the origin
            left, bottom, right, top = page.get_cropbox()
            head_raw = tp.get_text_bounded(left, top - (top - bottom) * HEADING_ZONE, right, top) or ""
        split = lambda t: [norm(l) for l in re.split(r"[\r\n]+", t) if norm(l)]
        pages.append(Page(i, norm(raw), split(head_raw), split(raw),
                          len(raw.strip()) > 30))
        tp.close()
        page.close()
    pdf.close()
    set_context(pages)
    return pages


def set_context(pages):
    """Two report-wide facts the page tests need.

    boiler: lines printed at the top of many pages (section menus such as
    "corporate overview / management discussion and analysis / ..."), which
    must not be read as the start of that section.

    ctx: for each page, whether the nearby auditor's report or notes are
    consolidated or standalone. Many statements are titled just "Balance
    Sheet"; the consolidated auditor's report before them or "Notes to the
    consolidated financial statements" after them settles which they are.
    """
    count = {}
    for p in pages:
        for ln in set(p.head_lines[:8]):
            count[ln] = count.get(ln, 0) + 1
    boiler = frozenset(ln for ln, c in count.items() if c >= max(8, 0.08 * len(pages)))

    audit_rx = re.compile(r"report on (the )?audit of (the )?(consolidated|standalone)")
    audit, notes = {}, {}
    for p in pages:
        m = audit_rx.search(p.full[:2500])
        if m:
            audit[p.index] = m.group(3)
        for ln in p.head_lines[:8]:
            if re.search(P["notes"], ln) and len(ln.split()) <= MAX_HEADING_WORDS:
                if "consolidated" in ln and "standalone" not in ln:
                    notes[p.index] = "consolidated"
                elif "standalone" in ln and "consolidated" not in ln:
                    notes[p.index] = "standalone"
                break

    def near(found, i, back, ahead):
        for d in range(1, max(back, ahead) + 1):
            if d <= back and i - d in found:
                return found[i - d]
            if d <= ahead and i + d in found:
                return found[i + d]
        return ""

    for p in pages:
        p.boiler = boiler
        prev_audit = next((audit[j] for j in range(p.index, max(-1, p.index - 16), -1) if j in audit), "")
        next_notes = next((notes[j] for j in range(p.index + 1, min(len(pages), p.index + 9)) if j in notes), "")
        p.ctx = prev_audit or next_notes or near(notes, p.index, 12, 0)


# ---------------------------------------------------------- pattern matching

STATEMENT_TITLES = {
    "bs": r"balance sheet",
    "pl": r"(statement of profit and loss|profit and loss (account|statement)"
          r"|statement of (comprehensive )?income|income statement)",
    "soce": r"statement of changes in (equity|shareholders equity)",
    "cf": r"(statement of cash ?flows?|cash ?flows? statement)",
}
P = {
    "auditor": r"auditors? report",
    "notes": r"(notes|schedules?) (to|forming part of|to and forming part of|on|annexed to)"
             r"( the)?( ind as)? (consolidated |standalone )?(ind as )?(financial statements?|accounts)",
    "mda": r"^management(s)? discussion and analysis",
    "directors": r"^(boards|directors) report",
    "cg": r"^(report on )?corporate governance( report)?$",
    "brsr": r"^business responsibility( and sustainability)? report|^section a general disclosures",
    "aoc1": (r"form (no )?aoc ?- ?1|salient features of (the )?financial statements? of subsidiar"
             r"|^statement pursuant to (the first proviso to )?(sub-? ?)?section 129"),   # HDFC Bank
    "shareholders": r"^(general )?shareholder information$|^financial calendar$",
    "notice": r"^notice( of (the )?\d*\w* annual general meeting)?$|^notice is hereby given",
    "proxy": r"^(proxy form|attendance slip|route map)",
    "ifrs": r"^extract of (the )?ifrs",   # Dr Reddy's prints IFRS statements after the notes
    "glossary": r"^(glossary|abbreviations)$",
    "pillar3": r"^basel (ii|iii) .*pillar|^pillar ?(3|iii) disclosures?",    # banks, after the notes
    "agm_annex": r"^details of (the )?directors? seeking (re-? ?)?appointment",
}
# Text that only appears in an auditor's report, never on a statement page
AUDIT_TEXT = (r"we have audited|key audit matters?|basis for opinion|in conjunction with our audit"
              r"|our responsibility is to express|auditors responsibilit")
DATED = r"as at|as on|year ended|period ended|for the year|consolidated|standalone|contd|continued|\bcont\b"


def heading_hit(lines, pattern, max_words=MAX_HEADING_WORDS):
    """Return the first short line matching pattern (joined with the lines
    after it, which usually carry the date), else None."""
    rx = re.compile(pattern)
    for k, ln in enumerate(lines):
        nxt = lines[k + 1] if k + 1 < len(lines) else ""
        after = lines[k + 2] if k + 2 < len(lines) else ""
        if len(ln.split()) > max_words:
            continue
        if rx.search(ln):
            return f"{ln} | {nxt} | {after}"
        # titles often wrap: "statement of cash" / "flows"
        if nxt and len(nxt.split()) <= 4 and rx.search(ln + " " + nxt):
            return f"{ln} {nxt} | {after}"
    return None


def heading(page, pattern, max_words=MAX_HEADING_WORDS):
    hit = heading_hit(page.head_lines, pattern, max_words)
    if hit is None and not page.head_lines:
        hit = heading_hit(page.all_lines[:15], pattern, max_words)
    return hit


def page_basis(title, page):
    """'consolidated' or 'standalone' for a statement title on a page."""
    if "consolidated" in title:
        return "consolidated"
    if "standalone" in title:
        return "standalone"
    # Title without the word; look at the rest of the page's heading area,
    # then at the auditor's report / notes around the page
    head = " ".join(page.head_lines[:8])
    if "consolidated" in head and "standalone" not in head:
        return "consolidated"
    if "standalone" in head and "consolidated" not in head:
        return "standalone"
    return page.ctx or "standalone"


def number_share(page):
    """Share of words that are numbers: about 0.3-0.6 on a statement page,
    under 0.05 on prose such as an auditor's report or accounting policies."""
    words = page.full.split()
    return sum(bool(re.fullmatch(r"[\d\-]+", w)) for w in words) / max(len(words), 1)


def statement_kind(page, basis):
    """Which primary statement this page is titled as (bs/pl/soce/cf), else None.
    The title must start its line, so sentences such as "...the consolidated
    balance sheet..." in an auditor's report do not count."""
    share = number_share(page)
    if re.search(AUDIT_TEXT, page.full) or share < 0.10:
        return None
    # Changes in Equity last: on a page holding two statements (spreads, half-page
    # layouts) the other one decides, so the page isn't dropped as SOCE.
    for kind in ("bs", "pl", "cf", "soce"):
        pat = STATEMENT_TITLES[kind]
        # A title ends its line or runs into a date / "continued"; a sentence such
        # as "the balance sheet shows the following amounts" is not a title.
        # ("the balance sheet / as at ..." inside a note is a sentence, not a title:
        # "the" only before "consolidated"/"standalone")
        rx = (rf"^((the )?(consolidated|standalone) )?(ind as )?{pat}"
              rf"($|\s+(as|for|contd|continued|cont|and|including|of|at|on|year|period|\d))")
        hit = heading(page, rx)
        if not (hit and re.search(DATED, hit) and page_basis(hit, page) == basis
                and not re.search(P["notes"], hit)):
            continue
        # A statement sharing its page with prose (e.g. a two-page spread where the
        # notes begin beside the Cash Flow) has fewer numbers: accept that only
        # when the title is the very first heading on the page.
        top = (page.head_lines or page.all_lines)[:2]
        if share >= 0.15 or any(re.search(rx, ln) for ln in top):
            return kind
    return None


def content_kind(page):
    """Classify a statement page by its wording, for pages whose title was
    not found (continuation pages, sideways pages, titles drawn as images)."""
    f = page.full
    cf = re.search(r"(operating|investing|financing) activities", f)
    bs = "total assets" in f or "equity and liabilities" in f
    pl = re.search(r"revenue from operations|total income|profit before tax|total expenses", f)
    soce = "changes in equity" in f or (
        "retained earnings" in f and re.search(r"balance (as at|at the)", f))
    if soce and not (cf or bs or pl):
        return "soce"
    if cf:
        return "cf"
    if bs:
        return "bs"
    if pl:
        return "pl"
    return "soce" if soce else None


NOT_A_HEADING = r"accompanying|integral part|refer|read with|in terms of|see "
NOTES_OPENING = (r"^((material|significant) accounting policies|(1 )?corporate information"
                 r"|(1 )?(the )?(general information|company overview|overview|group information|background and operations))")


def is_notes_heading(page, basis, opening=False):
    """Notes title page. With opening=True also accept the first-note
    headings ("Material accounting policies", "1 Corporate information")
    that some reports use instead of a "Notes to..." title."""
    lines = page.head_lines or page.all_lines[:15]
    # a title broken after its first word: "notes" / "to the consolidated financial statements" (Redington)
    lines = lines + [f"{ln} {nxt}" for ln, nxt in zip(lines, lines[1:]) if len(ln.split()) <= 2]
    other = "standalone" if basis == "consolidated" else "consolidated"
    if any(len(ln.split()) <= MAX_HEADING_WORDS and re.search(P["notes"], ln)
           and other not in ln and not re.search(NOT_A_HEADING, ln)
           for ln in lines):
        return True
    return opening and any(re.search(NOTES_OPENING, ln) for ln in lines[:6])


def is_toc(page):
    keys = [P["auditor"], "management discussion", "directors report", "corporate governance",
            "business responsibility", "notice"]
    hits = sum(1 for k in keys if re.search(k, page.full))
    numbered = sum(1 for ln in page.all_lines if re.search(r"\b\d{1,3}$", ln))
    return hits >= 3 and (page.index < 12 or numbered >= 8)


AUDIT_OPENING = r"report on the audit of (the )?(consolidated |standalone )?(ind as )?financial statements"


def is_auditor_first_page(page):
    to_members = re.search(r"to the (members|shareholders|board of directors)", page.full)
    line = heading(page, P["auditor"])
    if line and "annexure" not in line:
        return bool(to_members)
    # some reports print the title as artwork; the text starts at "To the Members"
    return bool(to_members and heading(page, AUDIT_OPENING))


# ----------------------------------------------------------------- detection

@dataclass
class Result:
    pages: dict = field(default_factory=dict)    # section -> list of 0-based page indexes
    basis: str = "consolidated"
    warnings: list = field(default_factory=list)
    company: str = ""    # e.g. "Premier_Energies"
    fy: str = ""         # e.g. "FY2026"
    n_pages: int = 0


def find_statement_cluster(pages, basis):
    """Locate the block of primary statements (BS/PL/SOCE/CF) for a basis."""
    hits = [(p.index, statement_kind(p, basis)) for p in pages if not is_toc(p)]
    hits = [(i, k) for i, k in hits if k]

    def bridgeable(a, b):
        """Pages a+1..b-1 may sit inside the statements block: a Changes in
        Equity running over several pages, or its "nature of reserves" page
        (Infosys, TCS, Eternal). Notes or an auditor's report end the block."""
        if b - a <= 3:
            return True
        if b - a > 9:
            return False
        # bank schedules between the statements mean the bank layout (find_bank_layout)
        return not any(is_notes_heading(pages[j], basis, opening=True) or is_auditor_first_page(pages[j])
                       or any(re.match(r"schedule \d", ln) for ln in pages[j].head_lines[:6])
                       for j in range(a + 1, b))

    clusters, cur = [], []
    for i, k in hits:
        if cur and not bridgeable(cur[-1][0], i):
            clusters.append(cur)
            cur = []
        cur.append((i, k))
    if cur:
        clusters.append(cur)

    def score(cl):
        kinds = {k for _, k in cl}
        end = cl[-1][0]
        # real statements carry a "Note" column and are followed by notes
        note_col = sum(1 for i, _ in cl if re.search(r"\bnotes?\b|\bschedule\b", pages[i].full))
        notes_after = any(is_notes_heading(pages[j], basis, opening=True)
                          for j in range(end + 1, min(end + 5, len(pages))))
        return notes_after * 5 + min(note_col, 3) + len(kinds)

    clusters = [c for c in clusters if len({k for _, k in c}) >= 2]
    if not clusters:
        return None
    best = max(clusters, key=score)
    return best[0][0], best[-1][0]


def find_untitled_statements(pages, basis):
    """Last resort for statements whose titles are drawn as pictures (Wipro):
    a short run of number-heavy pages that read as Balance Sheet, Profit and
    Loss and Cash Flow, in that order, followed by the notes."""
    def candidate(p):
        return (content_kind(p) in ("bs", "pl", "cf", "soce") and number_share(p) >= 0.2
                and not is_toc(p) and not re.search(AUDIT_TEXT, p.full)
                and not is_notes_heading(p, basis) and page_basis("", p) == basis)

    runs, cur = [], []
    for p in pages:
        if candidate(p):
            if cur and p.index - cur[-1] > 2:
                runs.append(cur)
                cur = []
            cur.append(p.index)
    if cur:
        runs.append(cur)
    for run in runs:
        kinds = [content_kind(pages[i]) for i in run]
        if not (2 <= len(run) <= 16 and kinds[0] == "bs" and "pl" in kinds and "cf" in kinds
                and kinds.index("pl") < len(kinds) - 1 - kinds[::-1].index("cf")):
            continue
        end = run[-1]
        if any(is_notes_heading(pages[j], basis, opening=True) for j in range(end + 1, min(end + 4, len(pages)))):
            return run[0], end
    return None


def find_bank_layout(pages, basis):
    """Banks (SBI and other public sector banks) print Balance Sheet, its
    schedules, Profit and Loss Account, its schedules and notes, and only then
    the Cash Flow Statement. Returns (statement pages, schedule pages) or None."""
    hits = [(p.index, statement_kind(p, basis)) for p in pages if not is_toc(p)]
    hits = [(i, k) for i, k in hits if k in ("bs", "pl", "cf")]
    for i, k in hits:
        if k != "bs":
            continue
        pl = next((j for j, kk in hits if kk == "pl" and i < j <= i + 40), None)
        cf = next((j for j, kk in hits if kk == "cf" and pl is not None and pl < j <= pl + 120), None)
        if pl is None or cf is None:
            continue
        stmts = []
        for s in (i, pl, cf):
            stmts.append(s)
            # a statement running onto the next page, before its schedules start
            nxt = s + 1
            if (nxt < len(pages) and number_share(pages[nxt]) >= 0.2
                    and not any("schedule" in ln for ln in pages[nxt].head_lines[:6])
                    and not is_notes_heading(pages[nxt], basis)):
                stmts.append(nxt)
        schedules = [j for j in range(i + 1, cf) if j not in stmts]
        return stmts, schedules
    return None


def detect_financials(pages, basis, res):
    cl = find_statement_cluster(pages, basis)
    if not cl:
        bank = find_bank_layout(pages, basis)
        if bank:
            res.pages["cfs"], res.pages["cfsn"] = bank
            add_breakup_notes(pages, res)
            return True
        cl = find_untitled_statements(pages, basis)
        if not cl:
            return False
        res.warnings.append("statement titles not readable; found the statements by their contents")
    fs_start, last_stmt = cl
    n = len(pages)

    # A balance sheet whose title wasn't readable can sit just before the block
    while (fs_start > 0 and content_kind(pages[fs_start - 1]) == "bs"
           and not re.search(AUDIT_TEXT, pages[fs_start - 1].full)
           and not is_notes_heading(pages[fs_start - 1], basis)):
        fs_start -= 1

    # Notes start: first notes-heading page after the statements. A page can't
    # start the notes if a statement not yet seen (e.g. the Cash Flow after a
    # long Changes in Equity) still follows it; a repeated title inside the
    # notes doesn't hold the start back.
    first_seen = {}
    for j in range(fs_start, last_stmt + 1):
        k = statement_kind(pages[j], basis)
        if k in ("bs", "pl", "cf"):
            first_seen.setdefault(k, j)
    notes_start = None
    for j in range(fs_start + 1, min(last_stmt + 6, n)):
        if any(i > j for i in first_seen.values()):
            continue
        if is_notes_heading(pages[j], basis, opening=True) and not statement_kind(pages[j], basis):
            notes_start = j
            break
    if notes_start is None:
        notes_start = last_stmt + 1
        # not into a Changes in Equity printed after the Cash Flow (Vedanta)
        while notes_start < n - 1 and (statement_kind(pages[notes_start], basis) == "soce" or (
                content_kind(pages[notes_start]) == "soce" and number_share(pages[notes_start]) >= 0.2)):
            notes_start += 1
        res.warnings.append("notes heading not found; assumed notes start after last statement")

    # Keep Balance Sheet, P&L and Cash Flow pages; leave out Changes in Equity
    def has_cash_flow(p):
        return bool(re.search(r"(operating|investing|financing) activities", p.full)) and number_share(p) >= 0.12

    keep, prev = [], None
    for j in range(fs_start, notes_start):
        kind = statement_kind(pages[j], basis) or content_kind(pages[j]) or prev
        # a half-page Changes in Equity with the Cash Flow beginning below it (Maruti)
        if kind == "soce" and has_cash_flow(pages[j]):
            kind = "cf"
        if kind != "soce":
            keep.append(j)
        prev = kind
    # The Cash Flow can end on the page where the notes begin (two-column layouts)
    if (notes_start < n and keep and prev == "cf" and notes_start not in keep
            and (statement_kind(pages[notes_start], basis) == "cf" or has_cash_flow(pages[notes_start]))):
        keep.append(notes_start)
    res.pages["cfs"] = keep
    # Two-page spreads: the notes can begin on the same page as the last statement
    notes_first = notes_start
    if keep and keep[-1] == notes_start - 1 and is_notes_heading(pages[keep[-1]], basis):
        notes_first = keep[-1]

    # Notes end: next page whose title clearly starts something else
    other = "standalone" if basis == "consolidated" else "consolidated"

    def other_notes(p):
        top = p.head_lines[:6] or p.all_lines[:6]
        return any(re.search(P["notes"], ln) and other in ln and len(ln.split()) <= MAX_HEADING_WORDS
                   for ln in top)

    notes_end = n - 1
    for j in range(notes_start + 1, n):
        p = pages[j]
        if is_toc(p):
            continue
        # Lines printed on many pages (a section menu such as "management discussion
        # and analysis | financial statements") don't start a section (L&T).
        top = [ln for ln in (p.head_lines[:6] or p.all_lines[:6]) if ln not in p.boiler]
        stop = (is_auditor_first_page(p)
                or statement_kind(p, other)
                # a second set of accounts under IFRS (Wipro: running header "... under ifrs")
                or (any("ifrs" in ln and "financial statement" in ln for ln in p.head_lines[:6])
                    and not any("ifrs" in ln for ln in pages[notes_start].head_lines[:6]))
                # one mislabelled header ("notes to the standalone ..." inside the
                # consolidated notes, Amines) isn't the other section starting
                or (other_notes(p) and (j + 1 >= n or other_notes(pages[j + 1])))
                or any(heading_hit(top, P[k], 12) for k in
                       ("aoc1", "notice", "proxy", "mda", "directors", "brsr", "cg", "ifrs", "glossary",
                        "pillar3", "agm_annex", "shareholders")))
        if stop:
            notes_end = j - 1
            # don't end on a blank or section-divider page (a few words of title
            # artwork, or the contents of an "IFRS financial statements" section)
            while notes_end > notes_start and (
                    len(pages[notes_end].full.split()) < 15
                    or (len(pages[notes_end].full.split()) < 80 and "ifrs" in pages[notes_end].full)):
                notes_end -= 1
            break
    if notes_end == n - 1:
        # Reports that end with the financials finish with blank "Notes" memo
        # pages and the back cover; trimming those means the notes ended normally.
        while notes_end > notes_start and len(pages[notes_end].full.split()) < 30:
            notes_end -= 1
        if notes_end == n - 1:
            res.warnings.append("notes run to end of file; check the last pages")
    res.pages["cfsn"] = list(range(notes_first, notes_end + 1))
    add_breakup_notes(pages, res)
    return True


# Notes that break up P&L lines, added at the end of CFS for building financials.
# Note titles: "Revenue from operations", "Revenue from contracts with customers" ...
REVENUE = (r"revenue from operations?( net)?|revenue from contracts? with customers( and trade receivables)?"
           r"|revenue from sale of (products|goods)( and services)?|income from operations|revenue")
# "Other expenses", "Other operating expenses", "Selling and other expenses" (Dr Reddy's) ...
OTHER_EXP = (r"(selling (general )?(and )?|operating and )?other (operating )?expen(ses|diture)( net)?"
             r"|(sales |selling )?(general )?(and )?administration and other expenses")   # L&T
# Infosys calls it just "Expenses"; tried only when no "Other expenses" note exists
EXPENSES = r"expenses"
# Banks: Schedule 13 Interest earned, 14 Other income, 16 Operating expenses
BANK_REVENUE = (r"interest earned", r"other income")
BANK_EXPENSES = r"operating expenses"


def add_breakup_notes(pages, res):
    """Revenue and Other expenses notes (banks: their schedules) go after the
    statements in CFS, in the order they appear in the report."""
    notes = res.pages.get("cfsn", [])
    keep = res.pages.get("cfs", [])
    bank = sorted(set(sum((find_note(pages, notes, t, schedules_only=True) for t in BANK_REVENUE), [])))
    if bank:  # banks: Schedules 13/14 and 16
        rev, oe = bank, find_note(pages, notes, BANK_EXPENSES, schedules_only=True)
        if not oe:  # "Operating expenses" printed without its schedule number (HDFC Bank)
            oe = [j for j in notes if rev[-1] <= j <= rev[-1] + 2
                  and any(ln == BANK_EXPENSES for ln in pages[j].all_lines)][:1]
    else:
        rev = find_note(pages, notes, REVENUE)
        oe = find_other_expenses(pages, notes) or find_note(pages, notes, EXPENSES)
    if not rev:  # some reports don't number their notes (L&T, TCS): the title alone, on a table page
        rev = find_unnumbered(pages, notes, REVENUE_PLAIN)
        if rev:
            res.warnings.append("Revenue note found by its title only; check it")
    if not rev:
        res.warnings.append("Revenue note not found")
    if not oe:
        oe = find_unnumbered(pages, notes, OTHER_EXP)
        if oe:
            res.warnings.append("Other expenses note found by its title only; check it")
    if not oe:
        res.warnings.append("Other expenses note not found")
    extra = sorted(set(rev + oe) - set(keep))
    res.pages["cfs"] = keep + extra


REVENUE_PLAIN = r"revenue from operations|revenue from contracts? with customers"


def find_unnumbered(pages, notes, title):
    rx = re.compile(rf"^({title})$")
    for j in notes:
        if number_share(pages[j]) >= 0.12 and any(rx.match(ln) for ln in pages[j].all_lines):
            return [j]
    return []


def find_other_expenses(pages, notes):
    return find_note(pages, notes, OTHER_EXP)


def find_note(pages, notes, title, schedules_only=False):
    """Pages of one note, found by its numbered heading ('35 Other expenses',
    '2.18 Revenue from operations', 'Schedule 16 - Operating expenses'), plus
    any 'contd' pages that follow."""
    # note numbers: "35", "35a", and "2.21" (which norm() turns into "2 21")
    num = r"\d{1,3}([ .]\d{1,2})?( ?[a-z])?"
    unit = r"( (in )?(rs |inr )?(million|crores?|lakhs?|thousands?|billion|mn))?"
    sched = rf"s(c)?hedule {num} ?-? ?"   # HDFC Bank prints "Shedule 16"
    # lettered sub-notes too: "b other expenses" (TCS)
    label = sched if schedules_only else rf"(note )?{num} |{sched}|[a-z] "
    head_rx = re.compile(rf"^({label})({title}){unit}$")
    contd_rx = re.compile(rf"^({label}|(note )?)({title}){unit} (contd|continued|cont)$")
    for pos, j in enumerate(notes):
        lines = pages[j].all_lines
        k = next((k for k, ln in enumerate(lines) if head_rx.search(ln)), None)
        if k is None:
            continue
        found, title_line = [j], lines[k]
        # Table cut off by the page end (no total after the heading): take the next page too
        spill = not any(ln.startswith("total") for ln in lines[k + 1:])
        for nxt in notes[pos + 1:pos + 3]:
            top = pages[nxt].all_lines[:25]
            # "... contd", or the same heading printed again at the top of the next page
            if any(contd_rx.search(ln) or ln == title_line for ln in top) or spill:
                found.append(nxt)
                spill = False
            else:
                break
        return found
    return []


def detect_company(pages):
    names = {}
    for p in pages:
        for m in re.finditer(r"to the (?:members|shareholders) of ([a-z0-9 \-]{3,60}?) (?:limited|ltd)\b", p.full):
            names[m.group(1)] = names.get(m.group(1), 0) + 1
    if not names:
        return ""
    best = max(names, key=names.get)
    return "_".join(w.upper() if len(w) <= 3 and w not in ("and", "the", "of") else w.capitalize()
                    for w in best.split())


def detect_fy(pages, res):
    """Year of the statements. Their headings show this year and last year
    ('As at March 31, 2026 | As at March 31, 2025', sometimes the dates on a
    line of their own), so it's the latest year on the statement pages."""
    latest = datetime.date.today().year + 1
    stmt_pages = [i for i in res.pages.get("cfs", [])
                  if statement_kind(pages[i], res.basis) or content_kind(pages[i])][:6]
    found = []
    for i in stmt_pages:
        lines = pages[i].head_lines[:14]
        if any(re.search(r"as at|as on|year ended|period ended|for the year", ln) for ln in lines):
            for ln in lines:
                found += [int(y) for y in re.findall(r"\b((?:19|20)\d{2})\b", ln) if int(y) <= latest]
    if found:
        return f"FY{max(found)}"
    # fallback: the most common year in "as at" / "year ended" headings anywhere in CFS
    years = {}
    scope = res.pages.get("cfs") or range(len(pages))
    for i in scope:
        for ln in pages[i].head_lines[:12]:
            if re.search(r"as at|as on|year ended|period ended", ln):
                for y in re.findall(r"\b((?:19|20)\d{2})\b", ln)[:1]:
                    years[y] = years.get(y, 0) + 1
    return f"FY{max(years, key=years.get)}" if years else ""


def company_from_name(name):
    first = re.split(r"[_\-\s.]+", os.path.splitext(name)[0])[0]
    return first if re.fullmatch(r"[A-Za-z][A-Za-z&]{1,30}", first) and first.upper() not in ("AR", "ANNUAL") else ""


def fy_from_name(name):
    """'Voltas_AR_2023.pdf' -> FY2023, 'AR25.pdf' -> FY2025, 'AR_2022-23' -> FY2023."""
    m = re.findall(r"(?:19|20)\d{2}", name)
    if m:
        m2 = re.search(r"((?:19|20)\d{2})\s*[-_]\s*(\d{2})(?!\d)", name)
        return f"FY{m2.group(1)[:2]}{m2.group(2)}" if m2 else f"FY{m[-1]}"
    m = re.findall(r"(?<!\d)(\d{2})(?!\d)", name)
    return f"FY20{m[-1]}" if m else ""


def detect(path):
    """Find the consolidated statements and notes in one report. Falls back
    to standalone when the company has no consolidated statements."""
    pages = read_pages(path)
    res = Result(n_pages=len(pages))
    if not any(p.has_text for p in pages):
        res.warnings.append("no text in this PDF (scanned?) - it needs OCR first")
        res.fy = fy_from_name(os.path.basename(path))
        return res
    if sum(p.has_text for p in pages) < 0.5 * len(pages):
        res.warnings.append("many pages have no text; results may be incomplete")
    if not detect_financials(pages, "consolidated", res):
        if detect_financials(pages, "standalone", res):
            res.basis = "standalone"
            res.warnings.append("no consolidated statements in this report; standalone saved instead")
    # Banks address the report to their board or the President of India, not "the
    # members of X Limited": fall back to the file name ("SBI_AR_2026.pdf" -> SBI)
    res.company = detect_company(pages) or company_from_name(os.path.basename(path))
    res.fy = detect_fy(pages, res) or fy_from_name(os.path.basename(path))
    for s in SECTIONS:
        if not res.pages.get(s):
            res.warnings.append(f"{FILE_TAG[s]} not found")
    return res


# ------------------------------------------------------------------- output

def fmt_pages(idx):
    """[82, 83, 85, 86] -> '83-84, 86-87' (1-based, as shown in a PDF viewer)."""
    if not idx:
        return ""
    runs, start, prev = [], idx[0], idx[0]
    for i in list(idx[1:]) + [None]:
        if i is not None and i == prev + 1:
            prev = i
            continue
        runs.append(f"{start + 1}" if start == prev else f"{start + 1}-{prev + 1}")
        if i is not None:
            start = prev = i
    return ", ".join(runs)


def parse_pages(text, n):
    """'83-84, 86-87' -> [82, 83, 85, 86]. Raises ValueError on bad input."""
    out = []
    for part in re.split(r"[,;]", text or ""):
        part = part.strip()
        if not part:
            continue
        m = re.fullmatch(r"(\d+)\s*(?:(?:-|to)\s*(\d+))?", part)
        if not m:
            raise ValueError(f"'{part}' is not a page range (use e.g. 45-78)")
        a, b = int(m.group(1)), int(m.group(2) or m.group(1))
        if not (1 <= a <= b <= n):
            raise ValueError(f"'{part}' is outside pages 1-{n}")
        out.extend(range(a - 1, b))
    return out


def safe_name(s):
    return re.sub(r'[<>:"/\\|?*\s]+', "_", s).strip("_.")


def base_name(res, path, fallback_company=""):
    """'Voltas_FY2025' (or the file name if company and year are unknown)."""
    stem = os.path.splitext(os.path.basename(path))[0]
    return safe_name("_".join(x for x in (res.company or fallback_company, res.fy) if x) or stem)


def output_path(out_dir, base, section, basis):
    suffix = "_STANDALONE" if basis == "standalone" else ""
    return os.path.join(out_dir, f"{base}_{FILE_TAG[section]}{suffix}.pdf")


def write_pdf(src_path, page_idx, dest):
    reader = PdfReader(src_path)
    w = PdfWriter()
    for i in page_idx:
        w.add_page(reader.pages[i])
    with open(dest, "wb") as f:
        w.write(f)


def list_reports(folder):
    files = [os.path.join(folder, f) for f in os.listdir(folder) if f.lower().endswith(".pdf")]
    return sorted(files, key=lambda f: (fy_from_name(os.path.basename(f)) or "~", f.lower()))


def main(argv=None):
    ap = argparse.ArgumentParser(description="Extract consolidated financial statements and notes.")
    ap.add_argument("folder", help="folder with annual-report PDFs (or a single PDF)")
    ap.add_argument("-o", "--out", help=f"output folder (default: <folder>/{OUT_DIR_NAME})")
    ap.add_argument("--dry-run", action="store_true", help="only detect and print page ranges")
    args = ap.parse_args(argv)

    src = os.path.abspath(args.folder)
    if os.path.isfile(src):
        files, folder = [src], os.path.dirname(src)
    else:
        folder, files = src, list_reports(src)
    if not files:
        sys.exit(f"No PDF files found in {src}")
    out = os.path.abspath(args.out or os.path.join(folder, OUT_DIR_NAME))
    os.makedirs(out, exist_ok=True)

    used = set()
    for path in files:
        print(f"\n{os.path.basename(path)}")
        try:
            res = detect(path)
        except Exception as e:  # damaged / encrypted PDF etc.
            print(f"  ERROR reading file: {e}")
            continue
        base = base_name(res, path)
        if base in used:
            base = safe_name(f"{base}_{os.path.splitext(os.path.basename(path))[0]}")
        used.add(base)
        print(f"  {res.company or '?'} / {res.fy or '?'} ({res.basis})")
        for s in SECTIONS:
            print(f"  {FILE_TAG[s]:<5} pages {fmt_pages(res.pages.get(s)) or 'NOT FOUND'}")
        for w in res.warnings:
            print(f"  ! {w}")
        if args.dry_run:
            continue
        for s in SECTIONS:
            if res.pages.get(s):
                dest = output_path(out, base, s, res.basis)
                write_pdf(path, res.pages[s], dest)
                print(f"  saved {os.path.basename(dest)}")
    print(f"\nDone. Output: {out}")


if __name__ == "__main__":
    main()
