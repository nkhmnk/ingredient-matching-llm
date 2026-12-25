"""Узгодженість між першою (еталон) і другою (незалежною) розміткою: Cohen's kappa."""
import sys, json, collections, openpyxl
gold_path, second_path, key_path, out_path = sys.argv[1:5]
key = json.load(open(key_path))
g = openpyxl.load_workbook(gold_path, data_only=True)["Рядки інгредієнтів"]; h = [c.value for c in g[1]]
G = {r[0]: dict(zip(h, r)) for r in g.iter_rows(min_row=2, values_only=True) if r[0]}
s = openpyxl.load_workbook(second_path, data_only=True)["Розмітка"]
def ids(cells):
    out = set()
    for v in cells:
        v = str(v or "").strip()
        if not v or v.upper().startswith("НЕМАЄ"): continue
        out.add(v.split()[0].strip())
    return ";".join(sorted(out)) or "НЕМАЄ"
def gold_ids(v):
    v = str(v or "").strip(); return "НЕМАЄ" if v.upper() == "НЕМАЄ" else ";".join(sorted(x.strip() for x in v.split(";")))
def qn(v):
    try: return None if v in (None, "") else round(float(str(v).replace(",", ".")), 4)
    except ValueError: return str(v)
pairs = []
for r in s.iter_rows(min_row=2, values_only=True):
    if not r[0]: continue
    L = key[r[0]]; gr = G[L]
    pairs.append(dict(A=r[0], L=L, text=r[2], type=gr["Тип складності"],
        p1=gold_ids(gr["Еталон: ID продукту"]), p2=ids(r[3:6]),
        q1=qn(gr["Еталон: кількість"]), u1=str(gr["Еталон: одиниця"] or "").strip(),
        q2=qn(r[6]), u2=(str(r[7] or "").strip() or ("за смаком" if qn(r[6]) is None else "")), note=r[8]))
        # порожня одиниця без кількості = «за смаком» (лише формат запису, не розбіжність)
filled = [p for p in pairs if p["p2"] != "НЕМАЄ" or any(x for x in [p["q2"], p["u2"]])]
def kappa(a, b):
    n = len(a); po = sum(x == y for x, y in zip(a, b)) / n
    ca, cb = collections.Counter(a), collections.Counter(b)
    pe = sum(ca[k] * cb[k] for k in set(ca) | set(cb)) / (n * n)
    return po, pe, (po - pe) / (1 - pe) if pe < 1 else 1.0
po, pe, k = kappa([p["p1"] for p in pairs], [p["p2"] for p in pairs])
qa = [(p["q1"], p["u1"]) == (p["q2"], p["u2"]) for p in pairs]
print(f"Описів: {len(pairs)} (заповнено другою особою: {len(filled)})")
print(f"Продукт: збіг {po*100:.1f}%, Cohen κ = {k:.3f} (очікуваний випадковий збіг {pe*100:.1f}%)")
print(f"Кількість і одиниця: збіг {sum(qa)/len(qa)*100:.1f}%")
by = collections.defaultdict(list)
for p in pairs: by[p["type"]].append(p["p1"] == p["p2"])
for t, v in by.items(): print(f"  {t}: {sum(v)}/{len(v)}")
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Підсумок"
for row in [["Описів", len(pairs)], ["Збіг продукту, %", round(po * 100, 1)], ["Cohen κ (продукт)", round(k, 3)],
            ["Збіг кількості й одиниці, %", round(sum(qa) / len(qa) * 100, 1)]] + [[f"Збіг: {t}", f"{sum(v)}/{len(v)}"] for t, v in by.items()]:
    ws.append(row)
d = wb.create_sheet("Розбіжності"); d.append(["№", "ID", "Рядок", "Тип", "Еталон (1-ша)", "2-га особа", "К-ть/од. (1-ша)", "К-ть/од. (2-га)", "Коментар 2-ї"])
for p in pairs:
    if p["p1"] != p["p2"] or (p["q1"], p["u1"]) != (p["q2"], p["u2"]):
        d.append([p["A"], p["L"], p["text"], p["type"], p["p1"], p["p2"], f"{p['q1']} {p['u1']}", f"{p['q2']} {p['u2']}", p["note"]])
wb.save(out_path); print("збережено", out_path)
