#!/usr/bin/env python3
"""Збирає сторінку з Excel: data/klyamka.xlsx -> _site/assets/data.js.

  python3 scripts/build.py              # сайт для GitHub Pages у _site/
  python3 scripts/build.py --check      # лише перевірити таблицю
  python3 scripts/build.py --artifact   # варіант для артефакту Claude у _artifact/

Потрібен openpyxl. Якщо в таблиці помилка, збирання зупиняється й називає аркуш і рядок.
"""
import json
import re
import shutil
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
BOOK = ROOT / "data" / "klyamka.xlsx"
errors = []

# Поки True: сторінка просить пошуковики її не показувати й має позначку «альфа».
# Коли версія готова, змініть на False.
ALPHA = True


def err(sheet, row, text):
    errors.append(f"{sheet}, рядок {row}: {text}")


def rows(wb, name):
    """Рядки аркуша як словники за назвами стовпців; _r - номер рядка."""
    if name not in wb.sheetnames:
        sys.exit(f"Немає аркуша «{name}»")
    ws = wb[name]
    head = [str(c.value or "").strip() for c in ws[1]]
    out = []
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        if any(v not in (None, "") for v in r):
            out.append({"_r": i, **{h: v.strip() if isinstance(v, str) else v for h, v in zip(head, r)}})
    return out


def text(r, key, sheet, need=True):
    v = r.get(key)
    if need and v in (None, ""):
        err(sheet, r["_r"], f"порожньо в «{key}»")
    return "" if v is None else str(v)


def num(r, key, sheet):
    v = r.get(key)
    if v in (None, ""):
        return 0
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        err(sheet, r["_r"], f"у «{key}» має бути число, а там «{v}»")
        return 0
    return int(v) if float(v).is_integer() else v


def yes(r, key, sheet):
    v = r.get(key)
    if v not in (None, "", "так"):
        err(sheet, r["_r"], f"у «{key}» може бути «так» або нічого, а там «{v}»")
    return v == "так"


def many(r, key, sheet, allowed=None):
    out = [x.strip() for x in str(r.get(key) or "").split(",") if x.strip()]
    for x in out:
        if allowed is not None and x not in allowed:
            err(sheet, r["_r"], f"у «{key}» невідомий код «{x}»")
    return out


def link(r, key, sheet):
    v = text(r, key, sheet)
    if v and not v.startswith("https://"):
        err(sheet, r["_r"], "посилання має починатися з https://")
    return v


def read():
    wb = openpyxl.load_workbook(BOOK, data_only=True)
    P, C, V, T = (rows(wb, n) for n in ("Ціни", "Блоки", "Варіанти", "Атаки"))
    G, O, M, A, Z, U = (rows(wb, n) for n in ("Групи", "Організації", "Заходи", "Відповіді", "Шкали", "Посилання"))
    for name, part, keys in (("Ціни", P, ["Код"]), ("Блоки", C, ["Код"]), ("Варіанти", V, ["Блок", "Код"]),
                             ("Атаки", T, ["Код"]), ("Групи", G, ["Вид", "Код"]), ("Організації", O, ["Код"]), ("Заходи", M, ["Захід"])):
        seen = set()
        for r in part:
            k = tuple(r.get(x) for x in keys)
            if k in seen:
                err(name, r["_r"], f"повторюється код {', '.join(map(str, k))}")
            seen.add(k)
            if name in ("Ціни", "Блоки", "Варіанти", "Атаки") and not re.fullmatch(r"[A-Za-z0-9]+", str(k[-1] or "")):
                err(name, r["_r"], f"код «{k[-1]}» має складатися з латинських літер і цифр")

    prices = {str(r["Код"]) for r in P}
    for must in ("hour", "wage", "vps"):
        if must not in prices:
            errors.append(f"Ціни: немає обов’язкового коду «{must}»")
    cubes, orgs = {str(r["Код"]) for r in C}, {str(r["Код"]) for r in O}
    places = {str(r["Код"]) for r in A if r["Питання"] == "де"}
    measures = {str(r["Захід"]) for r in M}
    need = [r for r in G if r["Вид"] == "потреба"]
    gate = [r for r in G if r["Вид"] == "рубіж"]
    layer = [r for r in G if r["Вид"] == "шар"]
    lcode = [str(r["Код"]) for r in layer]

    def buy(r, key, kind):
        out = []
        for x in many(r, key, "Варіанти"):
            m = re.fullmatch(r"(\w+)\s*[×xх*]\s*(ПК|\d+)", x)
            if not m:
                err("Варіанти", r["_r"], f"«{x}» у «{key}» не читається, пишіть як «nas × 1»")
            elif m[1] not in prices:
                err("Варіанти", r["_r"], f"у «{key}» немає такої ціни: «{m[1]}»")
            else:
                out.append([m[1], "pc" if m[2] == "ПК" else int(m[2]), kind])
        return out

    def variant(r):
        s, v = "Варіанти", {}
        v["k"], v["t"], v["d"] = str(r["Код"]), text(r, "Назва", s), text(r, "Опис", s)
        v["e"] = num(r, "Складність (1–3)", s)
        v["h"] = [num(r, k, s) for k in ("Відповідальний: год на місяць", "Техніка: год на місяць", "Техніка: год на місяць на ПК",
                                         "Відповідальний: год на старті", "Техніка: год на старті", "Техніка: год на старті на ПК")]
        v["lic"], v["inf"] = buy(r, "Щорічні покупки", "y"), buy(r, "Разові покупки", "o")
        v["con"] = [num(r, "Консультант: год на старті", s), num(r, "Консультант: год на місяць", s)]
        v["fix"] = r.get("Робота за фіксовану ціну") or 0
        if v["fix"] and v["fix"] not in prices:
            err(s, r["_r"], f"немає такої ціни: «{v['fix']}»")
        if yes(r, "Потрібен сервер", s):
            v["srv"] = 1
        if w := many(r, "Лише де", s, places):
            v["where"] = w
        if yes(r, "Від держави, не підтверджено", s):
            v["q"] = 1
        if yes(r, "Частину ціни треба запитати", s):
            v["ask"] = 1
        if r.get("Примітка"):
            v["nt"] = r["Примітка"]
        ln = []
        for u in U:
            if (u["Блок"], u["Варіант"]) == (r["Блок"], r["Код"]):
                who = {"усі": [], "держава": [1], "бізнес": [0]}.get(u["Для кого"])
                if who is None:
                    err("Посилання", u["_r"], "«Для кого» може бути: усі, держава, бізнес")
                ln.append([text(u, "Текст", "Посилання"), link(u, "Посилання", "Посилання"), *(who or [])])
        if ln:
            v["ln"] = ln
        return v

    CU, X = [], {}
    for r in C:
        s, i = "Блоки", str(r["Код"])
        c = {"id": i, "n": text(r, "Назва", s), "w": text(r, "Навіщо", s), "m": many(r, "Заходи", s)}
        if yes(r, "Вимагає окремий закон", s):
            c["law"] = 1
        if r.get("Лише для організації"):
            c["only"] = many(r, "Лише для організації", s, orgs)[0]
        if w := many(r, "Лише де", s, places):
            c["where"] = w
        c["v"] = [variant(v) for v in V if v["Блок"] == i]
        if not c["v"]:
            err(s, r["_r"], f"для «{i}» немає жодного варіанта")
        CU.append(c)
        if r.get("Шар") not in lcode:
            err(s, r["_r"], f"немає такого шару: «{r.get('Шар')}»")
        for key, part in (("Потреба", need), ("Рубіж", gate)):
            if (r.get(key) or key == "Потреба") and r.get(key) not in [g["Код"] for g in part]:
                err(s, r["_r"], f"немає такого коду в групах: «{r.get(key)}»")
        stops = [str(t["Код"]) for t in T if i in many(t, "Спиняють", "Атаки") + many(t, "Помічають", "Атаки")]
        X[i] = [lcode.index(r["Шар"]) if r.get("Шар") in lcode else 0, many(r, "Спершу потрібні", s, cubes), stops,
                num(r, "Вага в черзі", s), text(r, "Назва англійською", s), text(r, "Опис англійською", s)]
    for r in V:
        if r["Блок"] not in cubes:
            err("Варіанти", r["_r"], f"немає такого блока: «{r['Блок']}»")
    for u in U:
        if not any((v["Блок"], v["Код"]) == (u["Блок"], u["Варіант"]) for v in V):
            err("Посилання", u["_r"], "немає такого варіанта")

    # блоки не можуть чекати одне на одного по колу
    def loop(i, path):
        for d in X.get(i, [0, []])[1]:
            if d in path:
                errors.append("Блоки: залежності йдуть по колу: " + " → ".join(path + [d]))
                return True
            if loop(d, path + [d]):
                return True
        return False
    any(loop(i, [i]) for i in X)

    def scale(name):
        got = {r["Бал"]: text(r, "Що означає", "Шкали") for r in Z if r["Шкала"] == name}
        if sorted(got) != [1, 2, 3, 4]:
            errors.append(f"Шкали: для «{name}» потрібні бали 1, 2, 3, 4")
        return [""] + [got.get(i, "") for i in (1, 2, 3, 4)]

    cards = {"роль": [], "несподіванка": [], "питання": []}
    for r in rows(wb, "Вправа"):
        if r.get("Вид") not in cards:
            err("Вправа", r["_r"], "«Вид» може бути: роль, несподіванка, питання")
            continue
        body = text(r, "Текст", "Вправа")
        cards[r["Вид"]].append(body if r["Вид"] == "питання" else [text(r, "Назва", "Вправа"), *[x for x in body.split("\n") if x.strip()]])

    return {
        "TX": {"r": cards["роль"], "i": cards["несподіванка"], "q": cards["питання"]},
        "PR": {str(r["Код"]): [text(r, "Назва", "Ціни"), num(r, "Ціна, грн", "Ціни"), text(r, "Чим підтверджено", "Ціни"), link(r, "Посилання", "Ціни")] for r in P},
        "CU": CU, "X": X,
        "ORG": [{"id": str(r["Код"]), "t": text(r, "Назва", "Організації"), "d": text(r, "Опис", "Організації"), "acts": num(r, "Актів у Кресленику", "Організації"),
                 "ms": [str(m["Захід"]) for m in M if yes(m, str(r["Код"]), "Заходи")], "s": text(r, "Профіль у Кресленику", "Організації"),
                 "pub": int(yes(r, "Державні ресурси", "Організації"))} for r in O],
        "WH": [[str(r["Код"]), r["Назва"], r["Опис"]] for r in A if r["Питання"] == "де"],
        "ST": [[str(r["Код"]), r["Назва"], r["Опис"], num(r, "Годин на місяць", "Відповіді")] for r in A if r["Питання"] == "штат"],
        "AT": [[str(r["Код"]), text(r, "Коротко", "Атаки"), text(r, "Повністю", "Атаки"), many(r, "Спиняють", "Атаки", cubes), many(r, "Помічають", "Атаки", cubes)] for r in T],
        "WR": [str(r["Код"]) for r in T if yes(r, "Може зашифрувати дані", "Атаки")],
        "RV": {str(r["Код"]): [text(r, "Під ударом", "Атаки"), text(r, "Чому можливо", "Атаки")] for r in T},
        "NG": [[g["Код"], g["Назва"], [str(r["Код"]) for r in C if r.get("Потреба") == g["Код"]], g.get("Підказка") or ""] for g in need],
        "GT": [[g["Назва"], [str(r["Код"]) for r in C if r.get("Рубіж") == g["Код"]]] for g in gate],
        "LY": [g["Назва"] for g in layer], "LE": [g["Назва англійською"] for g in layer],
        "IM": scale("наслідки"), "LK": scale("імовірність"),
    }


ROBOTS = '<meta name="robots" content="noindex, nofollow">\n'
CSP = ("default-src 'none'; script-src 'self'; style-src 'self' 'unsafe-inline'; font-src 'self'; img-src 'self' data:; "
       "connect-src 'self'; base-uri 'none'; form-action 'none'")


def main():
    data = read()
    if errors:
        print("У таблиці є помилки:\n- " + "\n- ".join(dict.fromkeys(errors)), file=sys.stderr)
        sys.exit(1)
    if "--check" in sys.argv:
        print(f"Гаразд: {len(data['CU'])} блоків, {len(data['PR'])} цін, {len(data['AT'])} атак")
        return
    art = "--artifact" in sys.argv
    out = ROOT / ("_artifact" if art else "_site")
    shutil.rmtree(out, ignore_errors=True)
    out.mkdir()
    for d in ("assets", "fonts"):
        shutil.copytree(ROOT / d, out / d)
    page = (ROOT / "index.html").read_text(encoding="utf-8")
    search = re.search(r'<meta name="claude:search"[^>]*>\n', page)[0]
    about = re.search(r'content="([^"]*)"', search)[1]
    if not ALPHA:
        page = re.sub(r"<!--alpha-->.*?<!--/alpha-->", "", page, flags=re.S)
    if not art:
        page = page.replace(search, f'<meta http-equiv="Content-Security-Policy" content="{CSP}">\n{ROBOTS if ALPHA else ""}'
                                    f'<meta name="description" content="{about}">\n<meta property="og:title" content="Клямка: кіберзахист без айтівця">\n'
                                    '<link rel="icon" href="favicon.svg" type="image/svg+xml">\n')
        shutil.copy2(ROOT / "favicon.svg", out)
        (out / "data").mkdir()
        shutil.copy2(BOOK, out / "data")
        (out / ".nojekyll").touch()
    (out / "index.html").write_text(page, encoding="utf-8")
    body = ",\n".join(f"{json.dumps(k)}:{json.dumps(v, ensure_ascii=False, separators=(',', ':'))}" for k, v in data.items())
    (out / "assets" / "data.js").write_text("// Створено з data/klyamka.xlsx. Не редагуйте: змінюйте таблицю.\nconst DATA={\n" + body + "\n};\n", encoding="utf-8")
    print(f"Готово: {out.name}/")


if __name__ == "__main__":
    main()
