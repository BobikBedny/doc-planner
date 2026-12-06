import calendar
import copy
import json
import os
import re
import sys
import tempfile
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path

import docx
import openpyxl
from docx.oxml.ns import qn
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.properties import Outline

KS_DAYS = 5
LAST_YEAR_OFFSET = 1

DEFAULT_WORDS = [
    "необходимо: необходимо, необходим, необходима, необходимы",
    "представить: представить, представит, представят, представьте, представлять, представляет, представляют, представляется, представляются, представление, представлен, представлена, представлено, представлены",
    "доложить: доложить, доложит, доложат, доложите, доложено, докладывать, докладывает, докладывают, доклад",
    "выполнить: выполнить, выполнит, выполнят, выполните, выполнять, выполняет, выполняют, выполняется, выполняются, выполнение, выполнено, выполнены",
    "направить: направить, направит, направят, направьте, направлять, направляет, направляют, направляется, направляются, направление, направлен, направлена, направлено, направлены",
    "подготовить: подготовить, подготовит, подготовят, подготовьте, подготовиться, подготавливать, подготовка, подготовку, подготовлен, подготовлена, подготовлено, подготовлены",
    "проверить: проверить, проверит, проверят, проверьте, проверять, проверяет, проверяют, проверяется, проверяются, проверка, проверку, проверен, проверена, проверено, проверены",
    "провести: провести, проведет, проведут, проведите, проводить, проводит, проводят, проводится, проводятся, проведение, проведен, проведена, проведено, проведены",
    "отработать: отработать, отработает, отработают, отработайте, отрабатывать, отрабатывает, отрабатывают, отработка, отработку, отработан, отработана, отработано, отработаны",
    "оценить: оценить, оценит, оценят, оцените, оценивать, оценивает, оценивают, оценивается, оценка, оценку",
    "внести: внести, внесет, внесут, внесите, вносить, вносит, вносят, вносится, вносятся, внесение, внесен, внесена, внесено, внесены",
    "довести: довести, доведет, доведут, доведите, доводить, доводит, доводят, доводится, доводятся, доведение, доведен, доведена, доведено, доведены",
    "выработать: выработать, выработает, выработают, выработайте, вырабатывать, выработка, выработку, выработаны",
    "организовать: организовать, организует, организуют, организуйте, организовывать, организовывает, организовывают, организован, организована, организовано, организованы",
    "реализовать: реализовать, реализует, реализуют, реализуйте, реализовывать, реализация, реализацию, реализован, реализована, реализовано, реализованы",
    "актуализировать: актуализировать, актуализирует, актуализируют, актуализируйте, актуализируется, актуализируются, актуализация, актуализацию, актуализирован, актуализирована, актуализировано, актуализированы",
    "уточнить: уточнить, уточнит, уточнят, уточните, уточнять, уточняет, уточняют, уточняется, уточняются, уточнение, уточнен, уточнена, уточнено, уточнены",
    "получить: получить, получит, получат, получите, получать, получает, получают, получение, получен, получена, получено, получены",
    "изучить: изучить, изучит, изучат, изучите, изучать, изучает, изучают, изучается, изучаются, изучение, изучен, изучена, изучено, изучены",
    "обучить: обучить, обучит, обучат, обучите, обучать, обучает, обучают, обучение, обучен, обучена, обучено, обучены",
    "приобрести: приобрести, приобретет, приобретут, приобретите, приобретать, приобретает, приобретают, приобретение, приобретен, приобретена, приобретено, приобретены",
    "разработать: разработать, разработает, разработают, разработайте, разрабатывать, разрабатывает, разрабатывают, разработка, разработку, разработан, разработана, разработано, разработаны",
    "передать: передать, передаст, передадут, передайте, передавать, передает, передают, передача, передачу, передан, передана, передано, переданы",
    "спланировать: спланировать, спланирует, спланируют, спланируйте, спланирован, спланирована, спланировано, спланированы",
    "решили: решили, решил, решила, решено",
    "в план: в план, в планы",
    "в справку: в справку, в справки",
    "в схему: в схему, в схемы",
    "в систему: в систему, в системы",
    "в СКРМ: в СКРМ",
]


def forms_of(line):
    name, sep, rest = line.partition(":")
    return [" ".join(f.split()) for f in (rest if sep else name).split(",") if f.strip()]


def set_keywords(lines):
    global KEY_RE
    forms = sorted({f.lower().replace("ё", "е") for line in lines for f in forms_of(line)},
                   key=len, reverse=True)
    body = "|".join(r"\s+".join(re.escape(part).replace("е", "[её]") for part in f.split())
                    for f in forms) or r"(?!)"
    KEY_RE = re.compile(r"(?<![\w-])(?:" + body + r")(?![\w-])", re.I)


def upgrade_words(lines):
    known = {d.partition(":")[0].lower(): d for d in DEFAULT_WORDS}
    return [known.get(l.lower(), l) if ":" not in l else l for l in lines]


set_keywords(DEFAULT_WORDS)

# названия документов («О проведении ...», «Об инвентаризации ...») - не мероприятия
TITLE_START_RE = re.compile(r"^[\s\d.)\-–—]*[«\"“]?\s*(?:О|Об|Обо|ОБ|ОБО)\s+(?=\w)")
TITLE_QUOTED_RE = re.compile(r"[«\"“]\s*(?:О|Об|Обо|ОБ|ОБО)\s+[^«»\"“”]*[»\"”]")


def find_words(text):
    if TITLE_START_RE.match(text):
        return []
    return list(dict.fromkeys(m.group().lower() for m in KEY_RE.finditer(TITLE_QUOTED_RE.sub(" ", text))))


BASIS_RE = re.compile(r"(?<!\w)(?:в соответствии|в рамках|на основании)(?!\w)[^,;]*", re.I)

MONTHS = ["январ", "феврал", "март", "апрел", "ма[йяе]", "июн", "июл", "август",
          "сентябр", "октябр", "ноябр", "декабр"]
MONTH_NAMES = ["январь", "февраль", "март", "апрель", "май", "июнь", "июль",
               "август", "сентябрь", "октябрь", "ноябрь", "декабрь"]
MON = (r"(?:январ[ьяе]|феврал[ьяе]|марта?|марте|апрел[ьяе]|ма[йяе]|июн[ьяе]|июл[ьяе]|"
       r"августа?|августе|сентябр[ьяе]|октябр[ьяе]|ноябр[ьяе]|декабр[ьяе])(?!\w)")
YEAR = r"(?:\s*(?:(?P<{0}>20\d\d)(?:\s*(?:года|год|г\.))?|(?P<{0}t>т\.\s?г\.|текущего года|этого года)))"


def month_number(word):
    for i, stem in enumerate(MONTHS, 1):
        if re.match(stem, word, re.I):
            return i


def month_end(y, m):
    return date(y, m, calendar.monthrange(y, m)[1])


def safe_date(y, m, d):
    try:
        return date(y, m, d)
    except ValueError:
        return None


def _one(prefix):
    """Одна дата: 05.03[.2027] или «5» марта [2027|т.г.]."""
    return (rf"(?:(?<![\d.])(?P<{prefix}d>[0-3]?\d)\.(?P<{prefix}m>0[1-9]|1[0-2])"
            rf"(?:\.(?P<{prefix}y>20\d\d|\d\d)(?!\d))?(?!\.?\d)(?:\s*(?:года|г\.|(?P<{prefix}yt>т\.\s?г\.)))?"
            rf"|(?<![\d.])«?(?P<{prefix}D>[0-3]?\d)»?(?:-?го)?\s+(?P<{prefix}M>{MON})"
            + YEAR.format(prefix + "Y") + "?)")


RANGE_RE = re.compile(rf"(?:(?<!\w)с\s+)?{_one('a')}\s*(?:по|до|-|–|—)\s*{_one('b')}", re.I)
SHORT_RANGE_RE = re.compile(
    rf"(?:(?<!\w)с\s+(?P<s>[0-3]?\d)\s+(?:по|до)\s+|(?<![\d./№-])(?P<s2>[0-3]?\d)\s*[-–—]\s*)"
    rf"(?P<e>[0-3]?\d)\s+(?P<M>{MON})" + YEAR.format("Y") + "?", re.I)
SINGLE_RE = re.compile(_one("a"), re.I)
MONTH_ONLY_RE = re.compile(
    rf"(?<!\w)(?:до конца|в конце|до|в|к)\s+(?P<M>{MON})(?:\s*[-–—]\s*(?P<M2>{MON}))?"
    + "(?:" + YEAR.format("Y") + ")?", re.I)
DAY_OF_MONTH_RE = re.compile(r"(?<!\w)(?:до|к|не позднее)\s+(?P<d>[0-3]?\d)(?:-?го)?\s+числа", re.I)
MONTHLY_RE = re.compile(r"ежемесячн\w*|кажд(?:ый|ого) месяца?", re.I)
QUARTERLY_RE = re.compile(r"ежеквартальн\w*|кажд(?:ый|ого) квартала?", re.I)
# перед такой датой стоит реквизит документа или номер пункта - это не срок
# «от 21.01.2027» - срок, а «приказ от 21.01.2027», «№ 5 от ...», «от ... № 5» - реквизит
NOT_DEADLINE_RE = re.compile(r"(?:(?<!\w)п\.|(?<!\w)пп\.|пункт\w*|(?<!\w)ст\.|№)\s*$", re.I)
DOC_WORD = (r"(?<!\w)(?:приказ(?:а|у|ом|е|ы|ов|ами|ах)?|приказани\w+|директив\w*|указани\w+|распоряжени\w+|"
            r"постановлени\w+|письм\w+|телеграмм\w*|шифротелеграмм\w*|протокол\w*|решени\w+|договор\w*|"
            r"контракт\w*|акт(?:а|у|ом|е)?|закон\w*|положени\w+|инструкци\w+|регламент\w*|рапорт\w*|ШТ|исх\.|вх\.)(?!\w)")
REF_BEFORE_RE = re.compile(
    rf"(?:{DOC_WORD}[^,;:]{{0,80}}?|(?:№|(?<!\w)N|(?<!\w)НР)\s*\S+\s+)(?<!\w)от\s*$", re.I)


def is_reference(text, start, end):
    before = text[:start]
    if NOT_DEADLINE_RE.search(before) or REF_BEFORE_RE.search(before):
        return True
    return bool(re.search(r"(?<!\w)от\s*$", before, re.I)
                and re.match(r"\s*(?:г\.|года)?\s*(?:№|N\s*\d|НР)", text[end:]))


def _make(m, p, today, doc_year, not_before=None):
    g = m.groupdict()
    if g.get(p + "d"):
        d, mon, y = int(g[p + "d"]), int(g[p + "m"]), g.get(p + "y")
        this_year = g.get(p + "yt")
    else:
        d, mon, y = int(g[p + "D"]), month_number(g[p + "M"]), g.get(p + "Y")
        this_year = g.get(p + "Yt")
    return _resolve(d, mon, y, this_year, today, doc_year, not_before)


PAST_DAYS = 45 # на столько дней раньше документа дата ещё относится к тому же году


def _resolve(d, mon, y, this_year, today, doc_year, not_before=None):
    if y:
        y = int(y)
        return safe_date(y + 2000 if y < 100 else y, mon, d)
    if this_year:
        return safe_date(doc_year, mon, d)
    earliest = today - timedelta(days=PAST_DAYS)
    for year in (today.year - 1, today.year, today.year + 1):
        res = safe_date(year, mon, d)
        if res and res >= earliest:
            return res


def find_dates(text, today, doc_year, doc_date=None):
    found, taken = [], []

    def free(m):
        return all(m.end() <= a or m.start() >= b for a, b in taken)

    def add(m, start, end):
        if start and end:
            found.append((m.start(), start, end))
            taken.append(m.span())

    for m in RANGE_RE.finditer(text):
        if is_reference(text, m.start(), m.end()):
            continue
        end = _make(m, "b", today, doc_year)
        if not end:
            continue
        g = m.groupdict()
        mon = int(g["am"]) if g["am"] else month_number(g["aM"])
        day = int(g["ad"] or g["aD"])
        if g.get("ay") or g.get("aY"):
            start = _make(m, "a", today, doc_year)
        else:                       # год начала берём из конца диапазона
            start = safe_date(end.year, mon, day)
            if start and start > end:
                start = safe_date(end.year - 1, mon, day)
        add(m, start, end)
    for m in SHORT_RANGE_RE.finditer(text):
        if free(m):
            mon = month_number(m["M"])
            end = _resolve(int(m["e"]), mon, m["Y"], m["Yt"], today, doc_year)
            if end:
                start = safe_date(end.year, mon, int(m["s"] or m["s2"]))
                if start and start <= end:
                    add(m, start, end)
    for m in SINGLE_RE.finditer(text):
        if free(m) and not is_reference(text, m.start(), m.end()):
            d = _make(m, "a", today, doc_year)
            add(m, d, d)
    for m in MONTH_ONLY_RE.finditer(text):
        if free(m):
            mon = month_number(m["M2"] or m["M"])
            if m["Y"]:
                y = int(m["Y"])
            elif m["Yt"]:
                y = doc_year
            else:
                y = today.year if (today.year, mon) >= (today.year, today.month - 1) else today.year + 1
            add(m, month_end(y, mon), month_end(y, mon))
    return [(s, e) for _, s, e in sorted(found)]


def periodicity(text):
    return "M" if MONTHLY_RE.search(text) else "Q" if QUARTERLY_RE.search(text) else None


def _text_of(el):
    out = []
    for x in el.iter(qn("w:t"), qn("w:tab"), qn("w:br")):
        out.append(x.text or "" if x.tag == qn("w:t") else " ")
    return "".join(out)


def read_docx(path):
    d = docx.Document(path)
    lines = []
    for el in d.element.body.iterchildren():
        if el.tag == qn("w:p"):
            lines.append(_text_of(el))
        elif el.tag == qn("w:tbl"):
            for row in el.iter(qn("w:tr")):
                cells = [" ".join(_text_of(p) for p in c.iter(qn("w:p"))).strip()
                         for c in row.iter(qn("w:tc"))]
                if len(cells) > 1 and (cells[0].isdigit() and len(cells[0]) <= 3
                                       or strip_number(cells[0] + " Х") == "Х"):
                    cells = cells[1:]
                lines.append(" ".join(cells))
        elif el.tag == qn("w:sdt"):
            lines += [_text_of(p) for p in el.iter(qn("w:p"))]
    extra = []
    for s in d.sections:
        for part in (s.first_page_header, s.header, s.footer):
            if not part.is_linked_to_previous:
                extra += [_text_of(p) for p in part._element.iter(qn("w:p"))]
    return lines, extra


def read_doc(path):
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        raise RuntimeError("Для .doc нужны MS Word и библиотека pywin32")
    pythoncom.CoInitialize()
    word = win32com.client.DispatchEx("Word.Application")
    try:
        word.Visible = False
        word.DisplayAlerts = 0
        with tempfile.TemporaryDirectory() as tmp:
            out = os.path.join(tmp, "converted.docx")
            doc = word.Documents.Open(str(Path(path).resolve()), ReadOnly=True,
                                      AddToRecentFiles=False, ConfirmConversions=False)
            doc.SaveAs2(out, FileFormat=16)
            doc.Close(False)
            return read_docx(out)
    finally:
        word.Quit()


def read_txt(path):
    raw = Path(path).read_bytes()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        text = raw.decode("utf-16")
    else:
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            head = raw[:4000]
            # кириллица DOS (cp866) против Windows (cp1251)
            dos = sum(0x80 <= b <= 0xAF for b in head) > sum(b >= 0xC0 for b in head)
            text = raw.decode("cp866" if dos else "cp1251", errors="replace")
    return text.splitlines(), []


def read_file(path):
    ext = Path(path).suffix.lower()
    readers = {".docx": read_docx, ".doc": read_doc, ".txt": read_txt}
    if ext not in readers:
        raise RuntimeError("Формат не поддерживается: " + ext)
    lines, extra = readers[ext](path)
    clean = lambda seq: [t for t in (re.sub(r"\s+", " ", s).strip() for s in seq) if t]
    return clean(lines), clean(extra)


NUMBER_RE = re.compile(r"(?:№|(?<![A-Za-zА-Яа-я])(?:N|НР)(?![A-Za-zА-Яа-я]))\s*([^\s,;«»()]*\d[^\s,;«»()]*)")


def requisites(lines, extra):
    zone = lines[:4] + extra + lines[-4:]
    for line in zone:
        m = NUMBER_RE.search(line)
        if m:
            return "№ " + m[1].rstrip(".")
    return ""


def document_date(lines):
    for line in lines[:4] + lines[-2:] + lines[4:8]:
        m = re.search(r"(?<![\d.])([0-3]?\d)(?:\.([01]\d)\.|\s+(" + MON + r")\s+)(20\d\d)", line, re.I)
        if m:
            found = safe_date(int(m[4]), int(m[2]) if m[2] else month_number(m[3]), int(m[1]))
            if found:
                return found


LIST_MARK_RE = re.compile(
    r"^(?:(?!\d\d\.(?:0[1-9]|1[0-2])(?!\d))" # дата 05.03 - не номер пункта
    r"(?:(?:\d{1,3}\.)+(?=\s|[А-ЯЁA-Z«])"       # 1.  2.3.
    r"|\d{1,3}(?:\.\d{1,3})*\)"                 # 1)  1.2)
    r"|\d{1,2}(?:\.\d{1,2})+(?=\s+[А-ЯЁ«]))"    # 1.2 Провести
    r"|\(?(?:[а-яёa-z]|\d{1,3})\)"              # а)  (1)
    r"|[IVX]{1,5}[.)](?=\s)"                    # II.
    r"|[-–—•·▪●*])\s*")


def strip_number(text):
    while True:
        cut = LIST_MARK_RE.sub("", text, count=1).strip()
        if cut == text:
            return text
        text = cut


def sentences(text):
    parts, start = [], 0
    for m in re.finditer(r"[.!?;]+\s+(?=[«\"(]?[А-ЯЁA-Z0-9])|;\s+", text):
        before = text[start:m.start()]
        # не режем после сокращений и инициалов
        if m.group().startswith(".") and re.search(
                r"(?:^|[\s.(])(?:[А-ЯЁA-Z]|г|гг|п|пп|ст|ул|им|др|т|см|тыс|руб|чел|подп)$", before):
            continue
        parts.append(text[start:m.end()].strip())
        start = m.end()
    parts.append(text[start:].strip())
    return [p for p in parts if p]


@dataclass
class Event:
    due: date
    start: date
    what: str
    text: str
    basis: str
    number: str
    path: str
    note: str = ""
    month: tuple = None

    @property
    def ks(self):
        return self.start - timedelta(days=KS_DAYS) if self.start else None

    @property
    def block(self):
        """Место в таблице: месяц КС, а без даты - заданный месяц."""
        return (self.ks.year, self.ks.month) if self.start else self.month

    @property
    def dz_value(self):
        if self.start == self.due:
            return self.due
        return f"{self.start:%d.%m.%Y}-{self.due:%d.%m.%Y}"


LONG_PARAGRAPH = 250


def shorten(parts, base, year):
    word = [bool(find_words(t)) for t in parts]
    term = [bool(find_dates(t, base, year) or periodicity(t) or DAY_OF_MONTH_RE.search(t)) for t in parts]
    used = {i for i in range(len(parts)) if word[i] and term[i]}
    groups = [[i] for i in used]
    for i in range(len(parts)):
        if term[i] and not word[i]:
            j = next((j for j in (i - 1, i + 1)
                      if 0 <= j < len(parts) and word[j] and not term[j] and j not in used), None)
            if j is not None:
                used.add(j)
                groups.append(sorted((i, j)))
    groups += [[i] for i in range(len(parts)) if word[i] and i not in used]
    return [" ".join(strip_number(parts[i]) for i in g) for g in sorted(groups)]


def periodic_dates(kind, text, dates, today):
    day = None
    m = DAY_OF_MONTH_RE.search(text)
    if m:
        day = int(m["d"])
    elif dates:
        day = dates[0][1].day
    months = range(1, 13) if kind == "M" else (3, 6, 9, 12)
    for y in range(today.year, today.year + LAST_YEAR_OFFSET + 1):
        for mon in months:
            last = month_end(y, mon)
            d = date(y, mon, min(day, last.day)) if day else None
            if (d or last) >= today:
                yield d, (y, mon)


def events_from_file(path, today=None, limit=LONG_PARAGRAPH):
    today = today or date.today()
    lines, extra = read_file(path)
    number = requisites(lines, extra)
    written = document_date(lines)
    base = written or today
    year = base.year
    events = []
    for para in map(strip_number, lines):
        if not find_words(para):
            continue
        marks = len(find_dates(para, base, year)) + bool(periodicity(para))
        if len(para) > limit:
            chunks = shorten(sentences(para), base, year)
        else:
            chunks = sentences(para) if marks > 1 else [para]
        for chunk in chunks:
            chunk = strip_number(chunk)
            words = find_words(chunk)
            if not words:
                continue
            basis = "; ".join(m.group().strip(" .") for m in BASIS_RE.finditer(chunk))
            common = dict(what=", ".join(words), text=chunk, basis=basis,
                          number=number, path=str(Path(path).resolve()))
            dates = find_dates(chunk, base, year)
            kind = periodicity(chunk)
            if kind:
                note = "ежемесячно" if kind == "M" else "ежеквартально"
                events += [Event(d, d, note=note, month=mon, **common)
                           for d, mon in periodic_dates(kind, chunk, dates, today)]
            elif dates:
                for s, e in dict.fromkeys(dates):
                    events.append(Event(e, s, note="срок прошёл" if e < today else "", **common))
            else:
                m = DAY_OF_MONTH_RE.search(chunk)
                d = safe_date(today.year, today.month, int(m["d"])) if m else None
                if d and d >= today:
                    events.append(Event(d, d, **common))
                else:
                    events.append(Event(None, None, note="без даты",
                                        month=(today.year, today.month), **common))
    return events


COL = dict(num=1, ks=2, dz=3, left=4, what=5, text=6, basis=9, number=10, link=11)


def headers(ws):
    res = []
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, COL["text"]).value
        m = isinstance(v, str) and re.fullmatch(r"\s*([А-Яа-яЁё]+)\s+(20\d\d)\s*(?:г\.?|года?)?\s*", v)
        if not m or not month_number(m[1]):
            continue
        key = (int(m[2]), month_number(m[1]))
        if res and key <= res[-1][1]:       # «Февраля 2027» после «Январь 2028»
            key = (res[-1][1][0], key[1])
            if key <= res[-1][1]:
                key = (key[0] + 1, key[1])
        res.append((r, key))
    return res


def is_year_row(ws, r):
    return bool(re.fullmatch(r"\s*20\d\d\s*", str(ws.cell(r, COL["text"]).value or "")))


def insert_row(ws, idx):
    props = {r: (d.height, d.hidden, d.outlineLevel, d.collapsed) for r, d in ws.row_dimensions.items()}
    last = max([ws.max_row, *props])
    ws.insert_rows(idx)
    for r in range(idx + 1, ws.max_row + 1):
        for cell in ws[r]:
            if isinstance(cell.value, str) and cell.value.startswith("=") and cell.data_type == "f":
                old = f"{cell.column_letter}{r - 1}"
                cell.value = Translator(cell.value, origin=old).translate_formula(cell.coordinate)
            if cell.hyperlink:
                cell.hyperlink.ref = cell.coordinate
    for r in range(last + 1, idx - 1, -1):
        height, hidden, level, collapsed = props.get(r - 1 if r > idx else None, (None, False, 0, False))
        d = ws.row_dimensions[r]
        d.height, d.hidden, d.outlineLevel, d.collapsed = height, hidden, level, collapsed
    new_cf = ConditionalFormattingList()
    for cf in ws.conditional_formatting:
        ranges = []
        for rng in cf.sqref.ranges:
            c = CellRange(rng.coord)
            if c.min_row >= idx:
                c.shift(row_shift=1)
            elif c.max_row >= idx:
                c.expand(down=1)
            ranges.append(c.coord)
        for rule in cf.rules:
            new_cf.add(" ".join(ranges), rule)
    ws.conditional_formatting = new_cf


def copy_style(ws, src, dst):
    for c in range(1, 14):
        ws.cell(dst, c)._style = copy.copy(ws.cell(src, c)._style)


def ensure_block(ws, key):
    hs = headers(ws)
    if key not in [k for _, k in hs]:
        later = [r for r, k in hs if k > key]
        pos = later[0] if later else ws.max_row + 1
        while pos - 1 > 1 and is_year_row(ws, pos - 1):
            pos -= 1
        sample = hs[0][0] if hs else None
        for _ in range(2):
            insert_row(ws, pos)
        if sample is None:
            style_block(ws, pos)
        else:
            if sample >= pos:
                sample += 2
            copy_style(ws, sample, pos)
            copy_style(ws, sample + 1, pos + 1)
        ws.cell(pos, COL["text"], f"{MONTH_NAMES[key[1] - 1]} {key[0]}")
        hs = headers(ws)
    return block_rows(ws, [k for _, k in hs].index(key), hs)


def norm(v):
    if isinstance(v, datetime):
        v = v.date()
    return re.sub(r"\s+", " ", str(v or "")).strip().lower()


def event_key(block, dz, text):
    return (norm(dz) or block, norm(strip_number(str(text or ""))))


def existing_keys(ws):
    keys, hs = set(), headers(ws)
    for r in range(2, ws.max_row + 1):
        month = next((k for h, k in reversed(hs) if h < r), None)
        keys.add(event_key(month, ws.cell(r, COL["dz"]).value, ws.cell(r, COL["text"]).value))
    return keys


def cover_with_cf(ws, row):
    cell = f"D{row}"
    cfs = [cf for cf in ws.conditional_formatting]
    if any(cell in cf.sqref and not any(r.stopIfTrue for r in cf.rules) for cf in cfs):
        return
    sample = next((cf for cf in cfs if all(r.min_col == 4 == r.max_col for r in cf.sqref.ranges)
                   and not any(r.stopIfTrue for r in cf.rules)), None)
    for rule in (sample.rules if sample else status_rules()):
        ws.conditional_formatting.add(cell, copy.copy(rule))


def block_rows(ws, i, hs):
    first = hs[i][0] + 1
    end = hs[i + 1][0] - 1 if i + 1 < len(hs) else ws.max_row
    while end >= first and is_year_row(ws, end):
        end -= 1
    return first, end


def group_blocks(ws, opened):
    ws.sheet_properties.outlinePr = Outline(summaryBelow=False, summaryRight=True)
    ws.sheet_format.outlineLevelRow = max(ws.sheet_format.outlineLevelRow or 0, 1)
    hs = headers(ws)
    for i, (header, key) in enumerate(hs):
        first, end = block_rows(ws, i, hs)
        for r in range(first, end + 1):
            d = ws.row_dimensions[r]
            d.outlineLevel = max(d.outlineLevel or 0, 1)
            if key in opened:
                d.hidden = False
        if key in opened:
            ws.row_dimensions[header].collapsed = False


NO_DATE_MARK = "NOT(ISNUMBER($B"


def no_red_without_date(ws):
    kept = ConditionalFormattingList()
    others = []
    for cf in ws.conditional_formatting:
        for rule in cf.rules:
            if not (rule.formula and rule.formula[0].startswith("OR(" + NO_DATE_MARK)):
                kept.add(str(cf.sqref), rule)
                others.append(rule)
    for number, rule in enumerate(sorted(others, key=lambda r: r.priority), 2):
        rule.priority = number
    ws.conditional_formatting = kept
    last = max(ws.max_row, 500)
    stop = FormulaRule(formula=[f"OR({NO_DATE_MARK}2)),N($B2)<=0)"], stopIfTrue=True)
    kept.add(f"D2:D{last}", stop)
    stop.priority = 1


def delete_row(ws, idx):
    props = {r: (d.height, d.hidden, d.outlineLevel, d.collapsed) for r, d in ws.row_dimensions.items()}
    last = max([ws.max_row, *props])
    ws.delete_rows(idx)
    for r in range(idx, ws.max_row + 1):
        for cell in ws[r]:
            if isinstance(cell.value, str) and cell.value.startswith("=") and cell.data_type == "f":
                old = f"{cell.column_letter}{r + 1}"
                cell.value = Translator(cell.value, origin=old).translate_formula(cell.coordinate)
            if cell.hyperlink:
                cell.hyperlink.ref = cell.coordinate
    for r in range(idx, last + 1):
        d = ws.row_dimensions[r]
        d.height, d.hidden, d.outlineLevel, d.collapsed = props.get(r + 1, (None, False, 0, False))
    new_cf = ConditionalFormattingList()
    for cf in ws.conditional_formatting:
        ranges = []
        for rng in cf.sqref.ranges:
            c = CellRange(rng.coord)
            top = c.min_row - (c.min_row > idx)
            bottom = c.max_row - (c.max_row >= idx)
            if bottom >= top:
                ranges.append(f"{get_column_letter(c.min_col)}{top}:{get_column_letter(c.max_col)}{bottom}")
        if ranges:
            for rule in cf.rules:
                new_cf.add(" ".join(ranges), rule)
    ws.conditional_formatting = new_cf


def remove_empty_blocks(ws):
    hs = headers(ws)
    doomed = []
    for i, (header, key) in enumerate(hs):
        first, end = block_rows(ws, i, hs)
        used = any(ws.cell(r, c).value not in (None, "")
                   for r in range(first, end + 1) for c in range(2, ws.max_column + 1) if c != COL["left"])
        if not used:
            doomed.append((header, end))
        elif str(key[0]) not in str(ws.cell(header, COL["text"]).value):
            ws.cell(header, COL["text"]).value = f"{MONTH_NAMES[key[1] - 1]} {key[0]}"
    for header, end in reversed(doomed):
        for r in range(end, header - 1, -1):
            delete_row(ws, r)
    removed = bool(doomed)
    for r in range(ws.max_row, 1, -1):
        if is_year_row(ws, r):
            year = int(str(ws.cell(r, COL["text"]).value).strip())
            later = [k for h, k in headers(ws) if h > r]
            if not later or later[0][0] != year:
                delete_row(ws, r)
                removed = True
    return removed


def style_block(ws, row):
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in range(1, 14):
        head, data = ws.cell(row, c), ws.cell(row + 1, c)
        head.fill, head.border, head.font = PatternFill("solid", fgColor="FFD966"), border, Font(bold=True)
        data.border = border
        data.alignment = Alignment(vertical="top", wrap_text=True)
    ws.cell(row, COL["text"]).alignment = Alignment(horizontal="center")


def status_rules():
    return [CellIsRule(operator=op, formula=formula, fill=PatternFill(bgColor=color))
            for op, formula, color in (("lessThan", ["1"], "FF5A33"), ("between", ["1", "5"], "FFFF66"),
                                       ("greaterThan", ["5"], "ABDB77"))]


def write_event(ws, ev):
    key = ev.block
    first, end = ensure_block(ws, key)
    used = ("ks", "dz", "what", "text", "number", "link")
    filled = [r for r in range(first, end + 1)
              if any(ws.cell(r, COL[c]).value not in (None, "") for c in used)]
    row = max(filled, default=first - 1) + 1
    if ev.start:                        # события без даты остаются в конце месяца
        while row - 1 >= first and row - 1 in filled and all(
                ws.cell(row - 1, COL[c]).value in (None, "") for c in ("ks", "dz")):
            row -= 1
    insert_row(ws, row)
    sample = next((r + (r >= row) for r in reversed(filled)), row + 1)
    copy_style(ws, sample, row)
    for c in range(1, 14):
        ws.cell(row, c).fill = PatternFill()
        font = copy.copy(ws.cell(row, c).font)
        ws.cell(row, c).font = Font(name=font.name, size=font.size)
    first, end = ensure_block(ws, key)

    nums = [v for r in range(first, end + 1)
            if r != row and isinstance(v := ws.cell(r, 1).value, int)]
    ws.cell(row, 1, max(nums, default=0) + 1)
    ws.cell(row, 1).number_format = "0"
    values = dict(ks=ev.ks, dz=ev.dz_value, what=ev.what, text=ev.text,
                  basis=ev.basis, number=ev.number, link=Path(ev.path).name)
    for name, value in values.items():
        cell = ws.cell(row, COL[name], value)
        if isinstance(value, str) and value.startswith("="):
            cell.data_type = "s"
        al = copy.copy(cell.alignment)
        cell.alignment = Alignment(horizontal=al.horizontal, vertical="top", wrap_text=True)
    for name in ("ks", "dz"):
        ws.cell(row, COL[name]).number_format = "dd.mm.yyyy"
    if ev.start:
        ws.cell(row, COL["left"], f"=B{row}-TODAY()").number_format = "0"
    link = ws.cell(row, COL["link"])
    link.hyperlink = ev.path
    font = copy.copy(link.font)
    link.font = Font(name=font.name, size=font.size, color="0563C1", underline="single")
    ws.row_dimensions[row].height = None
    cover_with_cf(ws, row)
    return key


def set_filters(ws):
    last_row = max((c.row for row in ws.iter_rows() for c in row if c.value not in (None, "")), default=1)
    last_col = max([13] + [c.column for c in ws[1] if c.value not in (None, "")])
    ref = f"A1:{get_column_letter(last_col)}{max(last_row, ws.max_row)}"
    if ws.auto_filter.ref == ref:
        return False
    if not (ws.auto_filter.ref or "").startswith("A1:"):
        ws.auto_filter.filterColumn = []
        ws.auto_filter.sortState = None
    ws.auto_filter.ref = ref
    return True


def safe_save(wb, table):
    table = Path(table)
    fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=table.parent)
    os.close(fd)
    try:
        wb.save(tmp)
        os.replace(tmp, table)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def prepare_table(table):
    wb = openpyxl.load_workbook(table)
    ws = wb.worksheets[0]
    if not headers(ws) and "мероприяти" not in str(ws.cell(1, COL["text"]).value).lower():
        raise RuntimeError("Это не похоже на план: в столбце F нет колонки «Мероприятия»")
    if set_filters(ws):
        safe_save(wb, table)


PLAN_COLUMNS = [
    ("№", 6.4, "A6A6A6"), ("КС", 11.1, "A6A6A6"), ("ДЗ", 22, "A9D08E"), (None, 6.7, "A6A6A6"),
    ("что", 18, "A9D08E"), ("Мероприятия", 100, "8EA9DB"), ("Линия\nработы", 9, "FFFF00"),
    ("Направление\nработы", 15, "FFFF00"), ("В рамках чего", 22, "FFFF00"),
    ("Реквизиты\nдокум", 14, "8EA9DB"), ("Файл (ссылка)", 20, "8EA9DB"),
    ("Исполнитель", 17, "FFFF00"), ("отметка об исполнении (доклад)", 27, "A6A6A6")]


def create_plan(path):
    if os.path.exists(path):
        raise RuntimeError("Такой файл уже есть, задайте другое имя")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Лист1"
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill = lambda color: PatternFill("solid", fgColor=color)
    for c, (title, width, color) in enumerate(PLAN_COLUMNS, 1):
        cell = ws.cell(1, c, title)
        cell.font, cell.fill, cell.border = Font(bold=True), fill(color), border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(c)].width = width
    ws.row_dimensions[1].height = 48
    ws.freeze_panes = "A2"
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0
    no_red_without_date(ws)
    group_blocks(ws, set())
    set_filters(ws)
    safe_save(wb, path)


def save_events(table, events):
    table = Path(table)
    wb = openpyxl.load_workbook(table)
    ws = wb.worksheets[0]
    seen = existing_keys(ws)
    added = skipped = 0
    opened = set()
    for ev in sorted(events, key=lambda e: (e.block, e.start is None, e.ks or date.max, e.due or date.max)):
        k = event_key(ev.block, ev.dz_value, ev.text)
        if k in seen:
            skipped += 1
            continue
        opened.add(write_event(ws, ev))
        seen.add(k)
        added += 1
    removed = remove_empty_blocks(ws)
    if added or removed:
        group_blocks(ws, opened)
        no_red_without_date(ws)
    if set_filters(ws) or added or removed:
        safe_save(wb, table)
    return added, skipped


SETTINGS = Path(os.environ.get("APPDATA", Path.home())) / "PlanFiller" / "settings.json"


def load_settings():
    data = {"table": "", "keywords": list(DEFAULT_WORDS), "open_after": True,
            "long_limit": LONG_PARAGRAPH}
    try:
        data.update(json.loads(SETTINGS.read_text(encoding="utf-8")))
    except (OSError, ValueError, TypeError):
        pass
    data["keywords"] = upgrade_words(data["keywords"])
    return data


def save_settings(data):
    SETTINGS.parent.mkdir(parents=True, exist_ok=True)
    SETTINGS.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def open_file(path):
    if hasattr(os, "startfile"):
        os.startfile(path)


def resource(name):
    return os.path.join(getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__))), name)


def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("Мероприятия из документов в План")
    root.geometry("1150x650")
    try:
        root.iconbitmap(default=resource("app.ico"))
    except tk.TclError:
        pass
    cfg = load_settings()
    set_keywords(cfg["keywords"])
    state = {"events": [], "on": []}
    label = tk.StringVar()

    def table_ok():
        return bool(cfg["table"]) and os.path.isfile(cfg["table"])

    def show_table():
        label.set("Таблица: " + (cfg["table"] if table_ok() else "не выбрана"))

    def use_table(p, parent=root):
        try:
            prepare_table(p)
        except PermissionError:
            messagebox.showerror("Таблица занята", "Закройте таблицу в Excel и повторите", parent=parent)
            return False
        except Exception as e:
            messagebox.showerror("Не удалось выбрать план", str(e), parent=parent)
            return False
        cfg["table"] = p
        save_settings(cfg)
        show_table()
        return True

    def choose_table():
        p = filedialog.askopenfilename(title="Выберите существующий план", filetypes=[("Excel", "*.xlsx")])
        if p:
            use_table(p)

    def new_table(parent=root):
        p = filedialog.asksaveasfilename(parent=parent, title="Где создать новый план",
                                         initialfile="План.xlsx", defaultextension=".xlsx",
                                         filetypes=[("Excel", "*.xlsx")], confirmoverwrite=False)
        if not p:
            return None
        try:
            create_plan(p)
        except Exception as e:
            messagebox.showerror("Не удалось создать план", str(e), parent=parent)
            return None
        cfg["table"] = p
        save_settings(cfg)
        show_table()
        return p

    def ask_table():
        answer = messagebox.askyesnocancel(
            "План не выбран", "Создать новый план?\n\nДа - создать новый\nНет - выбрать существующий")
        if answer is True:
            new_table()
        elif answer is False:
            choose_table()

    def open_settings():
        win = tk.Toplevel(root)
        win.title("Настройки")
        win.geometry("620x520")
        win.transient(root)
        win.grab_set()

        ttk.Label(win, text="Файл плана:").pack(anchor="w", padx=8, pady=(8, 0))
        row = ttk.Frame(win)
        row.pack(fill="x", padx=8)
        path = tk.StringVar(value=cfg["table"])
        ttk.Entry(row, textvariable=path).pack(side="left", fill="x", expand=True)

        def browse():
            p = filedialog.askopenfilename(parent=win, filetypes=[("Excel", "*.xlsx")])
            if p:
                path.set(p)

        def create():
            p = new_table(win)
            if p:
                path.set(p)

        ttk.Button(row, text="Выбрать…", command=browse).pack(side="left", padx=(4, 0))
        ttk.Button(row, text="Создать новый…", command=create).pack(side="left", padx=(4, 0))
        open_after = tk.BooleanVar(value=cfg["open_after"])
        ttk.Checkbutton(win, text="Открывать план после записи",
                        variable=open_after).pack(anchor="w", padx=8, pady=6)

        long_row = ttk.Frame(win)
        long_row.pack(anchor="w", padx=8, pady=(0, 6))
        ttk.Label(long_row, text="Абзац длиннее (символов) сокращать до предложений:").pack(side="left")
        long_limit = tk.StringVar(value=str(cfg["long_limit"]))
        ttk.Spinbox(long_row, from_=50, to=5000, increment=50, width=6,
                    textvariable=long_limit).pack(side="left", padx=4)
        ttk.Label(win, text="Каждая строка: «слово: форма, форма, …». Ищутся только перечисленные формы."
                  ).pack(anchor="w", padx=8)
        buttons = ttk.Frame(win)
        buttons.pack(side="bottom", fill="x", padx=8, pady=8)
        words = tk.Text(win, wrap="word", undo=True, spacing3=6)
        words.pack(fill="both", expand=True, padx=8, pady=4)
        words.insert("1.0", "\n".join(cfg["keywords"]))
        words.edit_reset()

        def defaults():
            words.delete("1.0", "end")
            words.insert("1.0", "\n".join(DEFAULT_WORDS))

        def save():
            lines = [" ".join(w.split()) for w in words.get("1.0", "end").splitlines()]
            lines = list(dict.fromkeys(w for w in lines if forms_of(w)))
            if not lines:
                messagebox.showwarning("Нет слов", "Добавьте хотя бы одно слово", parent=win)
                return
            limit = long_limit.get().strip()
            if not limit.isdigit() or int(limit) < 1:
                messagebox.showwarning("Длина абзаца", "Введите целое число", parent=win)
                return
            table = path.get().strip()
            if table and table != cfg["table"] and not use_table(table, win):
                return
            cfg.update(table=table, keywords=lines, open_after=open_after.get(), long_limit=int(limit))
            save_settings(cfg)
            set_keywords(lines)
            show_table()
            state["events"], state["on"] = [], []
            tree.delete(*tree.get_children())
            full.delete("1.0", "end")
            win.destroy()

        ttk.Button(buttons, text="Стандартные слова", command=defaults).pack(side="left")
        ttk.Button(buttons, text="Отмена", command=win.destroy).pack(side="right")
        ttk.Button(buttons, text="Сохранить", command=save).pack(side="right", padx=6)

    top = ttk.Frame(root, padding=6)
    top.pack(fill="x")
    pane = ttk.PanedWindow(root, orient="vertical")     # границу можно тянуть мышью
    pane.pack(fill="both", expand=True, padx=6, pady=(0, 6))
    middle = ttk.Frame(pane)
    pane.add(middle, weight=4)
    cols = ("on", "dz", "ks", "what", "text", "note", "file")
    tree = ttk.Treeview(middle, columns=cols, show="headings")
    for c, title, w in zip(cols, ("✔", "ДЗ", "КС", "Что", "Мероприятие", "Примечание", "Файл"),
                           (30, 150, 80, 120, 450, 100, 130)):
        tree.heading(c, text=title)
        tree.column(c, width=w, stretch=c == "text")
    scroll = ttk.Scrollbar(middle, command=tree.yview)
    tree.configure(yscrollcommand=scroll.set)
    tree.pack(side="left", fill="both", expand=True)
    scroll.pack(side="right", fill="y")

    full = tk.Text(pane, height=6, wrap="word")
    pane.add(full, weight=1)

    def toggle(item):
        i = int(item)
        state["on"][i] = not state["on"][i]
        tree.set(item, "on", "✔" if state["on"][i] else "")

    def click(e):
        item = tree.identify_row(e.y)
        if item and tree.identify_column(e.x) == "#1":
            toggle(item)

    def select(_):
        full.delete("1.0", "end")
        if tree.selection():
            full.insert("1.0", state["events"][int(tree.selection()[0])].text)

    def check_all(value):
        state["on"] = [value] * len(state["events"])
        for item in tree.get_children():
            tree.set(item, "on", "✔" if value else "")

    tree.bind("<Button-1>", click)
    tree.bind("<space>", lambda e: [toggle(i) for i in tree.selection()])
    tree.bind("<<TreeviewSelect>>", select)

    def show_events(events, on):
        state["events"], state["on"] = events, on
        full.delete("1.0", "end")
        tree.delete(*tree.get_children())
        for i, e in enumerate(events):
            dz = e.dz_value if isinstance(e.dz_value, str) else f"{e.due:%d.%m.%Y}" if e.due else ""
            note = e.note if e.start else f"{e.note}: {MONTH_NAMES[e.month[1] - 1]} {e.month[0]}"
            tree.insert("", "end", iid=str(i), values=(
                "✔" if on[i] else "", dz, f"{e.ks:%d.%m.%Y}" if e.ks else "", e.what,
                e.text, note, Path(e.path).name))

    def choose_docs():
        paths = filedialog.askopenfilenames(
            title="Выберите документы",
            filetypes=[("Документы", "*.docx *.doc *.txt"), ("Все файлы", "*.*")])
        if not paths:
            return
        events, errors = [], []
        root.config(cursor="watch")
        root.update()
        for p in paths:
            try:
                events += events_from_file(p, limit=cfg["long_limit"])
            except Exception as e:
                errors.append(f"{Path(p).name}: {e}")
        root.config(cursor="")
        show_events(events, [True] * len(events))
        if errors:
            messagebox.showwarning("Не прочитаны файлы", "\n".join(errors))
        elif not events:
            messagebox.showinfo("Результат", "Мероприятия не найдены")

    def write():
        chosen = [e for e, on in zip(state["events"], state["on"]) if on]
        if not chosen:
            messagebox.showinfo("Нечего записывать", "Выберите документы и отметьте строки")
            return
        if not table_ok():
            ask_table()
        if not table_ok():
            return
        try:
            added, skipped = save_events(cfg["table"], chosen)
        except PermissionError:
            messagebox.showerror("Таблица занята", "Закройте таблицу в Excel и повторите")
            return
        except Exception as e:
            messagebox.showerror("Ошибка", str(e))
            return
        rest = [e for e, on in zip(state["events"], state["on"]) if not on]
        show_events(rest, [False] * len(rest))      # записанные убираем из списка
        msg = f"Добавлено: {added}\nУже были в таблице: {skipped}"
        messagebox.showinfo("Готово", msg)
        if cfg["open_after"]:
            try:
                open_file(cfg["table"])
            except OSError as e:
                messagebox.showwarning("Не удалось открыть план", str(e))

    ttk.Button(top, text="1. Выбрать документы", command=choose_docs).pack(side="left")
    ttk.Button(top, text="2. Записать в таблицу", command=write).pack(side="left", padx=6)
    for title, command in (("Отметить все", lambda: check_all(True)), ("Снять все", lambda: check_all(False))):
        ttk.Button(top, text=title, command=command).pack(side="left", padx=(0, 4))
    ttk.Button(top, text="Настройки", command=open_settings).pack(side="right")
    plan_row = ttk.Frame(root)
    plan_row.pack(fill="x", padx=6, pady=(0, 4))
    ttk.Button(plan_row, text="Новый план", command=new_table).pack(side="left")
    ttk.Button(plan_row, text="Выбрать план", command=choose_table).pack(side="left", padx=4)
    ttk.Label(plan_row, textvariable=label).pack(side="left", padx=6)
    show_table()
    if not table_ok():
        root.after(200, ask_table)
    root.mainloop()


if __name__ == "__main__":
    run_gui()
