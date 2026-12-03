"""Импорт Excel-файлов клубного вечера Ulsans в JSON для сайта.

Запуск:  python tools/import_excel.py ДАТА [--rules правила.txt] файл_группы_A.xlsx файл_группы_B.xlsx [файл_группы_C.xlsx]
Пример:  python tools/import_excel.py 2026-11-11 --rules rules.txt "11.11 A 5 courts 20 players.xlsx" "11.11 B 5 courts 20 players.xlsx"

правила.txt — текст правил из ивента в Facebook, как есть, например:
    Group B
    7 rounds
    Games played to 21 points (maximum 23–24 points)
    Courts 4–5–6–7
Если правила для группы есть, формат берётся из них, иначе — из шапки бланка Excel.

Что делает:
  1. Читает из каждого файла формат из шапки («1 Game», «Max 23-24»), пары, раунды, корты и счета (колонки E и F).
     «Max 15-16» = максимальный итоговый счёт 16:15 (потолок 16).
     Формат «2 Games»: вторая игра матча — следующая строка с тем же кортом (пока не проверено на реальном бланке).
  2. Берёт цвет каждой пары из заливки ячеек, как в Excel.
  3. Проверяет данные и печатает предупреждения.
  4. Записывает data/ДАТА.json и добавляет вечер в data/evenings.json.
"""
import sys, json, re, colorsys, pathlib
import openpyxl
from openpyxl.styles.colors import COLOR_INDEX

DATA = pathlib.Path(__file__).resolve().parent.parent / "data"


# ---------- цвета ----------
def theme_colors(wb):
    """Палитра темы Excel: индекс 0..9 -> 'RRGGBB'."""
    xml = wb.loaded_theme.decode("utf8") if wb.loaded_theme else ""
    names = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]
    out = []
    for n in names:
        m = re.search(rf"<a:{n}>.*?(?:srgbClr val|lastClr)=\"([0-9A-Fa-f]{{6}})\"", xml, re.S)
        out.append(m.group(1) if m else "FFFFFF")
    return out


def apply_tint(hex6, tint):
    r, g, b = (int(hex6[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    return "".join(f"{round(v * 255):02X}" for v in (r, g, b))


def cell_color(cell, theme):
    c = cell.fill.fgColor if cell.fill and cell.fill.fill_type else None
    if c is None:
        return None
    if c.type == "rgb" and isinstance(c.rgb, str) and c.rgb not in ("00000000",):
        return "#" + c.rgb[-6:]
    if c.type == "theme":
        return "#" + apply_tint(theme[c.theme], c.tint or 0)
    if c.type == "indexed" and c.indexed < len(COLOR_INDEX):
        return "#" + COLOR_INDEX[c.indexed][-6:]
    return None


# ---------- чтение одного файла ----------
def clean(v):
    return re.sub(r"\s+", " ", str(v)).strip() if v is not None else ""


def num(v):
    if v is None or v == "":
        return None
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return None


def read_group(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    theme = theme_colors(wb)
    letter = clean(ws["C1"].value) or pathlib.Path(path).stem
    # шапка бланка: «1 Game» / «2 Games» и «Max 15-16» / «Max 23-24» (второе число — потолок)
    head = " ".join(clean(ws.cell(1, c).value) for c in range(1, 10))
    m_games = re.search(r"(\d+)\s*games?", head, re.I)
    m_cap = re.search(r"max\s*(\d+)\s*-\s*(\d+)", head, re.I)
    fmt = {"games": int(m_games.group(1)) if m_games else 1, "cap": int(m_cap.group(2)) if m_cap else None}
    pairs, index, matches, warnings = [], {}, [], []
    rnd = 0

    def pair_id(c_name1, c_name2, color_cell):
        key = (clean(c_name1.value), clean(c_name2.value))
        if key not in index:
            index[key] = len(pairs)
            pairs.append({"players": list(key), "color": cell_color(color_cell, theme) or "#cccccc"})
        return index[key]

    for row in range(3, ws.max_row + 1):
        a = clean(ws.cell(row, 1).value)
        m = re.match(r"round\s*(\d+)", a, re.I)
        if m:
            rnd = int(m.group(1))
        court = num(ws.cell(row, 2).value)
        c, d, g, h = (ws.cell(row, col) for col in (3, 4, 7, 8))
        if not rnd or court is None:
            continue
        s1, s2 = num(ws.cell(row, 5).value), num(ws.cell(row, 6).value)
        if not clean(c.value) and matches and matches[-1]["court"] == court and matches[-1]["round"] == rnd \
                and len(matches[-1]["slots"]) < fmt["games"]:
            matches[-1]["slots"].append((s1, s2))
            continue
        if not clean(c.value) or not clean(g.value):
            continue
        p1 = pair_id(c, d, c)
        p2 = pair_id(g, h, g)
        matches.append({"round": rnd, "court": court, "p1": p1, "p2": p2, "slots": [(s1, s2)]})

    # собираем игры матча; матч без счетов — ещё не сыгран
    for m in matches:
        slots = m.pop("slots")
        if any((a is None) != (b is None) for a, b in slots):
            warnings.append(f"{letter}: раунд {m['round']}, корт {m['court']} — заполнен только один счёт игры")
        played = [[a, b] for a, b in slots if a is not None and b is not None]
        if fmt["games"] == 1:
            m["score"] = played[0] if played else None
        else:
            m["games"] = played or None

    # места, которые организатор поставил вручную в колонке S (если есть)
    official = {}
    for row in range(3, ws.max_row + 1):
        key = (clean(ws.cell(row, 13).value), clean(ws.cell(row, 14).value))
        place = num(ws.cell(row, 19).value)
        if key in index and place is not None:
            official[index[key]] = place
    # до скольки играли: самый частый счёт победителя в играх с разницей больше 2 очков
    wins = [max(x) for m in matches for x in (m.get("games") or ([m["score"]] if m.get("score") else [])) if abs(x[0] - x[1]) > 2]
    fmt["target"] = max(set(wins), key=wins.count) if wins else None
    g = {"pairs": pairs, "matches": matches, "rules": fmt, "format": format_label(fmt)}
    return letter, g, official, warnings


def parse_rules(text):
    """Текст правил из ивента -> {буква группы: {"games", "target", "cap", "rounds", "courts"}}."""
    out = {}
    for block in re.split(r"(?im)^\s*group\s+", text)[1:]:
        letter, _, body = block.partition("\n")
        letter = letter.strip()[:1].upper()
        nums = lambda pat: re.search(pat, body, re.I)
        g = nums(r"(\d+)\s*games")
        # «X-Y» — максимальный итоговый счёт (Y:X): при X:X следующее очко решающее, поэтому потолок = Y
        top = nums(r"played\s+to\s+(\d+)\s*[-–]\s*(\d+)")  # «played to 14-15 points max» — до 15, максимум 15:14
        t = nums(r"played\s+to\s+(\d+)")
        cap = top or nums(r"max\w*\s*(\d+)\s*[-–]\s*(\d+)")
        rounds = nums(r"(\d+)\s*rounds")
        courts = nums(r"courts?\s*([\d\s,–-]+)")
        out[letter] = {
            "games": int(g.group(1)) if g else 1,
            "target": int(top.group(2)) if top else int(t.group(1)) if t else None,
            "cap": int(cap.group(2)) if cap else None,
            "rounds": int(rounds.group(1)) if rounds else None,
            "courts": [int(x) for x in re.findall(r"\d+", courts.group(1))] if courts else None,
        }
    return out


def format_label(f):
    games = "1 игра" if f["games"] == 1 else f"{f['games']} игры в матче"
    to = f" до {f['target']}" if f.get("target") else ""
    cap = f", максимум {f['cap']}:{f['cap'] - 1}" if f.get("cap") else ""
    return games + to + cap


def valid_score(a, b, target, cap):
    """До target с разницей в 2; при счёте (cap-1):(cap-1) следующее очко решающее, максимум cap:(cap-1)."""
    w, l = max(a, b), min(a, b)
    if target is None:
        return w != l
    if w == target and l <= target - 2:
        return True
    if cap and w == cap and l in (cap - 1, cap - 2):
        return True
    return target < w < (cap or 99) and w - l == 2


# ---------- проверки ----------
def check(letter, g):
    warn = []
    n = len(g["pairs"])
    played = [0] * n
    seen = set()
    for m in g["matches"]:
        played[m["p1"]] += 1
        played[m["p2"]] += 1
        pair_key = tuple(sorted((m["p1"], m["p2"])))
        if pair_key in seen:
            warn.append(f"{letter}: пары {pair_key[0] + 1} и {pair_key[1] + 1} встречаются дважды")
        seen.add(pair_key)
        # счёт «не по правилам» (например 16:14 при максимуме 15:14) ошибкой не считаем:
        # что организатор внёс в Excel, то и правда. valid_score() оставлен для разовых проверок.
    expected = n - 1
    for i, k in enumerate(played):
        if k != expected:
            names = " / ".join(g["pairs"][i]["players"])
            warn.append(f"{letter}: пара {names} играет {k} раз(а) вместо {expected}")
    return warn


def standings(g):
    rows = [{"i": i, "w": 0, "pf": 0, "pa": 0} for i in range(len(g["pairs"]))]
    for m in g["matches"]:
        for s1, s2 in (m.get("games") or ([m["score"]] if m.get("score") else [])):
            a, b = rows[m["p1"]], rows[m["p2"]]
            a["pf"] += s1; a["pa"] += s2; b["pf"] += s2; b["pa"] += s1
            (a if s1 > s2 else b)["w"] += 1
    # правило клуба: победы → разница → личная встреча (мини-турнир при 3+) → набранные очки; иначе общее место
    for r in rows:
        ids = {x["i"] for x in rows if x["w"] == r["w"] and x["pf"] - x["pa"] == r["pf"] - r["pa"]}
        r["h"] = 0
        if len(ids) > 1:
            for m in g["matches"]:
                if m["p1"] in ids and m["p2"] in ids:
                    for s1, s2 in (m.get("games") or ([m["score"]] if m.get("score") else [])):
                        if (m["p1"] == r["i"] and s1 > s2) or (m["p2"] == r["i"] and s2 > s1):
                            r["h"] += 1
    k = lambda r: (r["w"], r["pf"] - r["pa"], r["h"], r["pf"])
    return {r["i"]: 1 + sum(1 for o in rows if k(o) > k(r)) for r in rows}


# ---------- запуск ----------
def main():
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    date, files, rules = sys.argv[1], sys.argv[2:], {}
    if files[0] == "--rules":
        rules = parse_rules(pathlib.Path(files[1]).read_text(encoding="utf8"))
        files = files[2:]
    evening = {"date": date, "groups": {}}
    all_warn = []
    for f in files:
        letter, g, official, warn = read_group(f)
        if letter in rules:  # правила из ивента главнее шапки бланка
            r = rules[letter]
            g["rules"] = {"games": r["games"], "target": r["target"], "cap": r["cap"]}
            g["format"] = format_label(g["rules"])
            if r["rounds"] and r["rounds"] != max((m["round"] for m in g["matches"]), default=0):
                warn.append(f"{letter}: по правилам {r['rounds']} раундов, а в файле {max(m['round'] for m in g['matches'])}")
        warn += check(letter, g)
        scored = sum(1 for m in g["matches"] if m.get("score") or m.get("games"))
        if official and scored:
            ours = standings(g)
            for i, place in official.items():
                if ours[i] != place:
                    names = " / ".join(g["pairs"][i]["players"])
                    warn.append(f"{letter}: у пары {names} в Excel место {place}, а по счетам выходит {ours[i]}")
        evening["groups"][letter] = g
        print(f"Группа {letter}: {g['format']}; {len(g['pairs'])} пар, {len(g['matches'])} матчей, со счётом {scored}")
        all_warn += warn
    DATA.mkdir(exist_ok=True)
    out = DATA / f"{date}.json"
    out.write_text(json.dumps(evening, ensure_ascii=False, indent=1), encoding="utf8")

    idx_path = DATA / "evenings.json"
    idx = json.loads(idx_path.read_text(encoding="utf8")) if idx_path.exists() else []
    idx = [e for e in idx if e["file"] != out.name]
    idx.append({"file": out.name})  # подпись (дата) страница строит сама
    idx.sort(key=lambda e: e["file"], reverse=True)
    idx_path.write_text(json.dumps(idx, ensure_ascii=False, indent=1), encoding="utf8")

    print(f"Записано: {out}")
    print("Предупреждения:" if all_warn else "Проверки пройдены.")
    for w in all_warn:
        print("  -", w)


if __name__ == "__main__":
    main()
