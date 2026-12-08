"""Скачивает файлы замен с сайта колледжа и сохраняет замены группы в changes.json.
Запускается автоматически GitHub Actions (см. .github/workflows/update.yml)."""
import datetime as dt
import io
import json
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
from html.parser import HTMLParser
from zoneinfo import ZoneInfo

from docx import Document

PAGE_URLS = ["https://smolapo.ru/rasp-2/", "http://smolapo.ru/rasp-2/"]
FILES_ROOT = "https://smolapo.ru/sites/default/files/Studentam/"
MASK = "{root}{year}/izm/izm{d:%d%m}.docx"
LOOKAHEAD = 4
GROUP_RE = re.compile(r"(?<!\d)6\s*1\s*2\s*[-–—]?\s*Б", re.I)
LABEL_RE = re.compile(r"^\d{3}[А-ЯЁ]{1,4}$")
MONTHS = ["января", "февраля", "марта", "апреля", "мая", "июня", "июля",
          "августа", "сентября", "октября", "ноября", "декабря"]
TZ = ZoneInfo("Europe/Moscow")


def norm(s):
    return re.sub(r"[\s\-–—.]", "", s).upper().replace("B", "Б")


def is_label(t):
    return bool(LABEL_RE.match(norm(t)))


def is_ours(t):
    return bool(GROUP_RE.search(t.replace("B", "Б")))


def pairs_of(t):
    t = t.strip()
    m = re.match(r"^(\d)\s*[-–]\s*(\d)", t)
    if m:
        return list(range(int(m[1]), int(m[2]) + 1))
    return [int(x) for x in re.findall(r"(?<!\d)([1-7])(?!\d)", t)] if re.match(r"^[\d\s,;\-–]*(пара|п\.?)?\s*$", t, re.I) and t else []


def find_date(text):
    m = re.search(r"(\d{1,2})\.(\d{1,2})\.(\d{2,4})", text)
    if m:
        y = int(m[3]); y += 2000 if y < 100 else 0
        return dt.date(y, int(m[2]), int(m[1]))
    m = re.search(r"(\d{1,2})\s+(" + "|".join(MONTHS) + r")(?:\s+(\d{4}))?", text, re.I)
    if m:
        y = int(m[3]) if m[3] else dt.datetime.now(TZ).year
        return dt.date(y, MONTHS.index(m[2].lower()) + 1, int(m[1]))
    return None


def dedupe(texts):
    out = []
    for t in texts:
        if not out or out[-1] != t:
            out.append(t)
    return out


def parse_legacy(doc):
    """Запасной разбор «на угад» — на случай, если колледж изменит формат таблицы."""
    entries = []
    for table in doc.tables:
        header, cur = None, None
        for row in table.rows:
            texts = [c.text.strip() for c in row.cells]
            labels = {i: norm(t) for i, t in enumerate(texts) if is_label(t)}
            if len(set(labels.values())) >= 2:          # группы идут столбцами
                header = labels
                continue
            if header:
                first = min(header)
                pair = next((pairs_of(t) for t in texts[:first] if pairs_of(t)), [])
                for i, g in header.items():
                    if g == "612Б" and i < len(texts) and texts[i]:
                        entries.append({"pairs": pair, "text": texts[i]})
                continue
            # группы идут строками
            for t in texts:
                if is_ours(t):
                    cur = "ours"; break
                if is_label(t):
                    cur = None; break
            if cur != "ours":
                continue
            rest = [t for t in dedupe(texts) if t and not is_ours(t)]
            pair = next((pairs_of(t) for t in rest if pairs_of(t)), [])
            rest = [t for t in rest if not pairs_of(t)]
            if rest:
                entries.append({"pairs": pair, "text": " | ".join(rest)})
    if not entries:                                     # замены текстом, без таблицы
        for p in doc.paragraphs:
            if is_ours(p.text):
                entries.append({"pairs": [], "text": p.text.strip()})
    return entries


def uniq_cells(row):
    """Ячейки строки без повторов: python-docx отдаёт объединённую ячейку несколько раз подряд."""
    out, seen = [], []
    for c in row.cells:
        if any(c._tc is t for t in seen):
            continue
        seen.append(c._tc)
        out.append(c)
    return out


def cell_lines(cell):
    """Строки внутри ячейки: так колледж записывает подгруппы (1 строка = 1 подгруппа)."""
    return [x.strip() for x in cell.text.split("\n") if x.strip()]


def parse_columns(doc):
    """Разбор по колонкам: Группа | Пара | Было (предмет, преподаватель) | Стало (предмет, преподаватель) | Ауд.
    Что в какой колонке стоит — известно по месту, а не по виду текста.
    Возвращает None, если такой таблицы в файле нет (тогда включается запасной разбор)."""
    found, entries = False, []
    for table in doc.tables:
        rows = [uniq_cells(r) for r in table.rows]
        head = "\n".join(c.text for r in rows[:3] for c in r).lower()
        if "было" not in head or "стало" not in head:
            continue
        found, group = True, ""
        for cells in rows:
            if not any(c.text.strip() for c in cells):
                continue                                   # пустая строка
            if len(cells) != 7:                            # строка не по формату
                texts = [c.text.strip() for c in cells if c.text.strip()]
                if any(is_ours(t) for t in texts):
                    entries.append({"pairs": [], "text": " | ".join(dedupe(texts))})
                continue
            g = cells[0].text.strip()
            if g.lower() == "группа":
                continue                                   # шапка
            if g:
                group = g                                  # пустая группа = продолжение предыдущей
            if not is_ours(group):
                continue
            was_s, was_t = cell_lines(cells[2]), cell_lines(cells[3])
            now_s, now_t, room = cell_lines(cells[4]), cell_lines(cells[5]), cell_lines(cells[6])
            if not (was_s or was_t or now_s or now_t or room):
                continue
            entries.append({
                "pairs": pairs_of(cells[1].text),
                "text": " | ".join("\n".join(x) for x in (was_s, was_t, now_s, now_t, room) if x),
                "was": {"subj": was_s, "teacher": was_t},
                "now": {"subj": now_s, "teacher": now_t, "room": room},
            })
    return entries if found else None


def parse(doc):
    entries = parse_columns(doc)
    if entries is None:                                    # формат файла незнакомый
        entries = parse_legacy(doc)
    return entries


def load_previous():
    """Прошлый changes.json: если сайт колледжа недоступен, оставляем из него последние удачные данные."""
    try:
        with open("changes.json", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def fetch(url):
    url = urllib.parse.quote(url, safe="%/:=&?~#+!$,;'@()*[]")
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    return urllib.request.urlopen(req, timeout=60).read()


def academic_year(d):
    y = d.year if d.month >= 8 else d.year - 1
    return f"{y}-{y + 1}"


def closest_year(day, month, today):
    best = None
    for y in (today.year - 1, today.year, today.year + 1):
        try:
            c = dt.date(y, month, day)
        except ValueError:
            continue
        if best is None or abs((c - today).days) < abs((best - today).days):
            best = c
    return best


def date_from_name(url, today):
    m = re.search(r"izm[_-]?(\d{2})(\d{2})(?!\d)", url.rsplit("/", 1)[-1].lower())
    return closest_year(int(m[1]), int(m[2]), today) if m else None


def date_from_text(text, today):
    m = re.search(r"(?<!\d)(\d{1,2})\s+(" + "|".join(MONTHS) + r")(?!\w)", text, re.I)
    if m:
        return closest_year(int(m[1]), MONTHS.index(m[2].lower()) + 1, today)
    return None


class Links(HTMLParser):
    def __init__(self):
        super().__init__()
        self.links, self._href, self._text = [], None, []

    def handle_starttag(self, tag, attrs):
        if tag == "a":
            self._href, self._text = dict(attrs).get("href"), []

    def handle_data(self, data):
        if self._href is not None:
            self._text.append(data)

    def handle_endtag(self, tag):
        if tag == "a" and self._href is not None:
            self.links.append((self._href, " ".join("".join(self._text).split())))
            self._href = None


def find_candidates(today):
    """Ссылки на файлы замен прямо со страницы расписания: ищем по виду ссылки, а не по имени файла."""
    err = None
    for page in PAGE_URLS:
        try:
            html = fetch(page).decode("utf-8", "replace")
            break
        except Exception as e:
            err = e
    else:
        raise err
    parser = Links()
    parser.feed(html)
    found, seen = [], set()
    for href, text in parser.links:
        url = urllib.parse.urljoin(page, href)
        if url in seen or not url.lower().split("?")[0].endswith(".docx"):
            continue
        if not re.search(r"izm|измен|замен", url + " " + text, re.I):
            continue
        seen.add(url)
        found.append((url, text, date_from_name(url, today) or date_from_text(text, today)))
    year = academic_year(today)
    return [c for c in found if year in c[0]] or found


def load_file(url, hint, today):
    doc = Document(io.BytesIO(fetch(url)))
    head = "\n".join(p.text for p in doc.paragraphs[:15])
    if doc.tables:
        head += "\n" + "\n".join(c.text for r in doc.tables[0].rows[:3] for c in r.cells)
    in_file = find_date(head)
    d = hint or in_file
    if d is None:
        raise ValueError("в файле и в ссылке не нашёл дату")
    if d < today:
        return None
    info = {"url": url, "ok": True, "date": d.isoformat(), "entries": parse(doc)}
    if in_file and in_file != d:
        info["note"] = "дата в файле: " + in_file.isoformat()
    return info


def main():
    now = dt.datetime.now(TZ)
    today = now.date()
    prev = load_previous()
    errors, page_failed = [], False
    try:
        cands = find_candidates(today)
        by_mask = False
    except Exception as e:
        page_failed = True
        cands = []
        errors.append("страница расписания: " + str(e)[:150])
    if not cands:
        by_mask, cands = True, []
        for k in range(LOOKAHEAD):
            d = today + dt.timedelta(days=k)
            cands.append((MASK.format(root=FILES_ROOT, year=academic_year(d), d=d), "", d))
    files, failed = {}, 0
    for url, text, hint in cands:
        if hint and hint < today:
            continue
        try:
            info = load_file(url, hint, today)
        except urllib.error.HTTPError as e:
            if not (by_mask and e.code == 404):
                failed += 1
                errors.append(f"{url.rsplit('/', 1)[-1]}: HTTP {e.code}")
            continue
        except Exception as e:
            failed += 1
            errors.append(f"{url.rsplit('/', 1)[-1]}: {str(e)[:120]}")
            continue
        if info:
            files[info["date"]] = info
    for old in (prev.get("files") or {}).values():
        if old.get("ok") and old.get("date", "") >= today.isoformat() and old["date"] not in files:
            files[old["date"]] = {**old, "stale": True}
    result = {"updated": now.isoformat(timespec="minutes"), "files": dict(sorted(files.items()))}
    if errors:
        result["errors"] = errors
    fresh = any(not i.get("stale") for i in files.values())
    if not fresh:
        result["updated"] = prev.get("updated", result["updated"])   # свежих данных нет: время не обновляем
    with open("changes.json", "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=1)
    print(json.dumps(result, ensure_ascii=False, indent=1))
    return 1 if (page_failed and not fresh) or (failed and not fresh and not by_mask) else 0


if __name__ == "__main__":
    sys.exit(main())
