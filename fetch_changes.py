"""Скачивает файлы замен с сайта колледжа и сохраняет замены группы в changes.json.
Запускается автоматически GitHub Actions (см. .github/workflows/update.yml)."""
import datetime as dt
import io
import json
import re
import sys
import urllib.request
from zoneinfo import ZoneInfo

from docx import Document

BASE = "http://smolapo.ru/sites/default/files/Studentam/2026-2027/"
FILES = {"today": "izm1.docx", "tomorrow": "izm2.docx"}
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


def main():
    now = dt.datetime.now(TZ)
    prev = load_previous()
    result = {"updated": now.isoformat(timespec="minutes"), "files": {}}
    for key, name in FILES.items():
        url = BASE + name
        info = {"url": url, "ok": False, "date": None, "entries": []}
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            data = urllib.request.urlopen(req, timeout=60).read()
            doc = Document(io.BytesIO(data))
            head = "\n".join(p.text for p in doc.paragraphs[:15])
            if doc.tables:
                head += "\n" + "\n".join(c.text for r in doc.tables[0].rows[:3] for c in r.cells)
            d = find_date(head) or (now.date() + dt.timedelta(days=1 if key == "tomorrow" else 0))
            info.update(ok=True, date=d.isoformat(), entries=parse(doc))
        except Exception as e:  # сайт недоступен или файл другого формата
            old = (prev.get("files") or {}).get(key) or {}
            if old.get("ok"):   # не затираем прошлые замены пустыми данными
                info = {**old, "stale": True}
            info["error"] = str(e)[:200]
        result["files"][key] = info
    if not any(i["ok"] and not i.get("stale") for i in result["files"].values()):
        result["updated"] = prev.get("updated", result["updated"])   # свежих данных нет — время не обновляем
    with open("changes.json", "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=1)
    print(json.dumps(result, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    sys.exit(main())
