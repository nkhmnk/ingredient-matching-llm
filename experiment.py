# -*- coding: utf-8 -*-
"""
Експеримент до статті
«Автоматизоване зіставлення текстових описів інгредієнтів з довідником
харчових продуктів із застосуванням мовних моделей».

Порівнює чотири методи:
  1. Нечіткий пошук за триграмами (алгоритм як у pg_trgm, PostgreSQL)
  2. Векторний пошук (ембедінги Gemini, косинусна подібність)
  3. Мовна модель Gemini з відбором кандидатів
  4. Каскадний метод: 1 -> 2 -> 3

Запуск:
  python experiment.py                 # основний прогін (лише рядки з «Перевірено = так»)
  python experiment.py --all           # усі рядки, навіть неперевірені (для пробного запуску)
  python experiment.py --models        # показати доступні моделі Gemini
  python experiment.py --limit 20      # пробний запуск на перших 20 рядках
  python experiment.py --llm gemini-3.5-flash-lite   # обрати мовну модель
  python experiment.py --offline --llm gemini-3.5-flash-lite --embed gemini-embedding-2
                                       # відтворити результати з cache.json без ключа

Ключ API: файл gemini_key.txt поруч зі скриптом (один рядок) або змінна GEMINI_API_KEY.
Усі відповіді API зберігаються в cache.json, тому повторний запуск безкоштовний
і дає ті самі результати.
"""
import argparse, json, math, os, random, re, sys, time, unicodedata
from collections import Counter, defaultdict
from datetime import datetime

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))

# ----------------------------- налаштування -----------------------------
CONFIG = {
    "dataset": os.path.join(HERE, "dataset.xlsx"),
    "results": os.path.join(HERE, "results.xlsx"),
    "cache": os.path.join(HERE, "cache.json"),
    "llm_model": None,          # None = обрати автоматично; або, напр., "gemini-2.5-flash"
    "embed_model": None,        # None = обрати автоматично; або "gemini-embedding-001"
    "top_k": 10,                # кількість кандидатів для мовної моделі
    "val_share": 0.30,          # частка валідаційної вибірки
    "seed": 42,
    "llm_pause_sec": 4.0,       # пауза між запитами до LLM (безкоштовний ліміт)
    "thinking_level": "low",    # рівень «міркування» моделі: minimal / low / medium / high
                                # (для простої задачі зіставлення достатньо low; вказати в статті)
    # Ціна за 1 млн токенів у доларах — впиши актуальні з https://ai.google.dev/pricing
    # (на безкоштовному рівні фактична вартість = 0; ці числа потрібні, щоб оцінити
    # вартість для платного рівня у статті)
    "price_llm_input_per_m": 0.0,
    "price_llm_output_per_m": 0.0,
    "price_embed_per_m": 0.0,
}
NONE_ID = "НЕМАЄ"

# ----------------------------- читання даних -----------------------------
def load_dataset(path, only_checked=True, limit=None, dir_sheet="Довідник продуктів"):
    wb = load_workbook(path, data_only=True)
    ws = wb["Рядки інгредієнтів"]
    head = [c.value for c in ws[1]]
    col = {name: i for i, name in enumerate(head)}
    need = ["ID", "Рядок як у рецепті", "Еталон: ID продукту", "Еталон: кількість",
            "Еталон: одиниця", "Тип складності", "Перевірено", "Тип джерела"]
    for n in need:
        if n not in col:
            sys.exit(f"У таблиці немає колонки «{n}»")
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not r[col["ID"]]:
            continue
        checked = str(r[col["Перевірено"]] or "").strip().lower() == "так"
        if only_checked and not checked:
            continue
        gold = str(r[col["Еталон: ID продукту"]] or "").strip()
        gold_set = frozenset() if gold.upper() == NONE_ID else frozenset(x.strip() for x in gold.split(";") if x.strip())
        q = r[col["Еталон: кількість"]]
        rows.append({
            "id": r[col["ID"]], "text": str(r[col["Рядок як у рецепті"]]),
            "gold": gold_set, "gold_q": None if q in (None, "") else float(q),
            "gold_u": str(r[col["Еталон: одиниця"]] or "").strip(),
            "type": str(r[col["Тип складності"]] or "").strip(),
            "source": str(r[col["Тип джерела"]] or "").strip(),
        })
    if limit:
        rows = rows[:limit]
    if dir_sheet not in wb.sheetnames:
        sys.exit(f"У файлі даних немає аркуша «{dir_sheet}»")
    d = wb[dir_sheet]
    directory = []
    for r in d.iter_rows(min_row=2, values_only=True):
        if r[0]:
            syn = [s.strip() for s in str(r[2] or "").split(",") if s.strip()]
            directory.append({"id": str(r[0]).strip(), "name": str(r[1]).strip(), "syn": syn})
    return rows, directory

# ----------------------------- розбір рядка -----------------------------
UNIT_PATTERNS = [  # (регулярний вираз, нормалізована одиниця) — порядок важливий
    (r"столов\w*\s+лож\w*|ст\.?\s*лож\w*|ст\.?\s*л\.?", "ст. л."),
    (r"чайн\w*\s+лож\w*|ч\.?\s*л\.?", "ч. л."),
    (r"склянк\w*|скл\.?|стакан\w*|ст\.?(?=\s|$|;|,)", "склянка"),
    (r"кілограм\w*|кг\.?", "кг"),
    (r"мілілітр\w*|мл\.?", "мл"),
    (r"літр\w*|л\.?(?=\s|$|;|,)", "л"),
    (r"грам\w*|гр\.?|г\.?(?=\s|$|;|,|\))", "г"),
    (r"штук\w*|шт\.?", "шт"),
    (r"пакетик\w*", "пакетик"),
    (r"банк\w*", "банка"),
    (r"пучок|пучк\w*", "пучок"),
    (r"зубчик\w*|зубц\w*", "зубчик"),
]
PINCH = r"дрібк\w*|щіпк\w*|на\s+кінчику\s+ножа"
TO_TASTE = r"на\s+смак|до\s+смаку|за\s+смаком|за\s+бажанням|для\s+\w+"
WORD_NUM = {"одна": 1, "один": 1, "одне": 1, "одну": 1, "два": 2, "дві": 2, "пару": 2, "пара": 2,
            "три": 3, "чотири": 4, "п'ять": 5, "пів": 0.5, "половинка": 0.5, "половина": 0.5}
NUM = r"(\d+(?:[.,]\d+)?(?:\s*/\s*\d+)?|½|¼|¾)"

def _num(s):
    s = s.strip().replace(",", ".")
    if s in ("½", "¼", "¾"):
        return {"½": 0.5, "¼": 0.25, "¾": 0.75}[s]
    if "/" in s:
        a, b = s.split("/")
        return float(a) / float(b)
    return float(s)

def clean(text):
    t = "".join(ch for ch in text if unicodedata.category(ch)[0] != "S" or ch in "½¼¾")  # прибрати емодзі
    t = t.replace("’", "'").replace("ʼ", "'").replace("–", "-").replace("—", "-")
    return re.sub(r"\s+", " ", t).strip()

def parse_line(text):
    """Повертає (назва продукту, кількість, одиниця) за правилами розмітки."""
    t = clean(text).lower()
    # маса в дужках має пріоритет: «1 склянка (160 г)», «(≈150 г)»
    m_par = re.search(r"\(\s*≈?\s*" + NUM + r"\s*(г|гр|грам\w*|кг|мл)\b[^)]*\)", t)
    qty, unit = None, None
    if m_par:
        qty = _num(m_par.group(1)); unit = {"гр": "г"}.get(m_par.group(2), m_par.group(2))
        if unit.startswith("грам"): unit = "г"
    rest = re.sub(r"\([^)]*\)", " ", t)  # дужки з поясненнями прибираємо з назви
    rest = re.sub(r"\d+(?:[.,]\d+)?\s*%", " ", rest)  # жирність «72,5%» — не кількість
    if qty is None:
        # «1 банка 400 г»: якщо далі в рядку є маса, беремо масу
        mm = list(re.finditer(NUM + r"(?:\s*-\s*" + NUM + r")?\s*(г|гр|грам\w*|кг|мл)(?![\w])", rest))
        first = re.search(NUM, rest)
        if mm and first and mm[-1].start() > first.start():
            qty = _num(mm[-1].group(1)); unit = mm[-1].group(3)
            unit = "г" if unit.startswith("г") else unit
    if qty is None:
        m = re.search(NUM + r"(?:\s*-\s*" + NUM + r")?", rest)  # діапазон -> нижня межа
        if m:
            qty = _num(m.group(1))
            after = rest[m.end():].strip()
            unit = None
            for pat, u in UNIT_PATTERNS:
                mu = re.match(r"(?:" + pat + r")", after)
                if mu:
                    unit = u; break
            if unit is None:
                before = rest[:m.start()]
                for pat, u in UNIT_PATTERNS:
                    if re.search(r"(?:" + pat + r")\s*$", before.strip()):
                        unit = u; break
            if unit is None:
                unit = "шт" if qty < 30 else "г"   # «2 яйця» -> шт; «400 картоплі» -> г
        else:
            for w, v in WORD_NUM.items():
                if re.search(r"(?<![\w'])" + re.escape(w) + r"(?![\w'])", rest):
                    qty, unit = float(v), "шт"; break
    if re.search(PINCH, rest):
        qty, unit = (qty if qty else 1.0), "дрібка"
    if qty is None:
        unit = "за смаком"
    # назва: прибрати числа, одиниці, службові слова
    name = rest
    name = re.sub(NUM + r"(?:\s*-\s*" + NUM + r")?", " ", name)
    for pat, _ in UNIT_PATTERNS:
        name = re.sub(r"(?<![\w])(?:" + pat + r")(?![\w])", " ", name)
    name = re.sub(PINCH, " ", name)
    name = re.sub(TO_TASTE, " ", name)
    for w in list(WORD_NUM) + ["близько", "середній", "середня", "середні", "великий", "велика",
                               "великої", "маленька", "невеликі", "≈", "+"]:
        name = re.sub(r"(?<![\w'])" + re.escape(w) + r"(?![\w'])", " ", name)
    name = re.sub(r"[-:;.!?\"«»]+", " ", name)
    name = re.sub(r"\s+", " ", name).strip(" ,")
    return name, qty, unit

def split_parts(name):
    """Розбиває складений рядок на частини («сіль, перець та паприка»). «або/чи» не розбиваємо."""
    parts = re.split(r",|\s+та\s+|\s+і\s+|\s+й\s+", name)
    return [p.strip() for p in parts if len(p.strip()) >= 2]

# ----------------------------- метод 1: триграми (як pg_trgm) -----------------------------
def trigrams(s):
    """pg_trgm: слова з літер/цифр, нижній регістр, кожне доповнюється двома пробілами
    спереду та одним ззаду; результат — множина трисимвольних підрядків."""
    out = set()
    for w in re.findall(r"[\w']+", s.lower()):
        w = "  " + w + " "
        for i in range(len(w) - 2):
            out.add(w[i:i + 3])
    return out

def trgm_sim(a, b):
    ta, tb = trigrams(a), trigrams(b)
    if not ta or not tb:
        return 0.0
    return len(ta & tb) / len(ta | tb)

def best_trgm(part, directory):
    best, bid = 0.0, None
    for d in directory:
        for label in [d["name"]] + d["syn"]:
            s = trgm_sim(part, label)
            if s > best:
                best, bid = s, d["id"]
    return bid, best

# ----------------------------- робота з API та кешем -----------------------------
class Cache:
    def __init__(self, path):
        self.path = path
        self.data = json.load(open(path, encoding="utf-8")) if os.path.exists(path) else {}
    def get(self, k): return self.data.get(k)
    def put(self, k, v):
        self.data[k] = v
        tmp = self.path + ".tmp"
        json.dump(self.data, open(tmp, "w", encoding="utf-8"), ensure_ascii=False)
        os.replace(tmp, self.path)

def read_key():
    p = os.path.join(HERE, "gemini_key.txt")
    if os.path.exists(p):
        return open(p, encoding="utf-8").read().strip()
    return os.environ.get("GEMINI_API_KEY", "").strip()

class GeminiBackend:
    def __init__(self, cache, list_only=False):
        try:
            from google import genai
            from google.genai import types
        except ImportError:
            sys.exit("Не встановлено бібліотеку google-genai. Виконай: pip install google-genai openpyxl")
        key = read_key()
        if not key:
            sys.exit("Не знайдено ключ API. Створи файл gemini_key.txt поруч зі скриптом і встав у нього ключ.")
        self.genai, self.types = genai, types
        self.client = genai.Client(api_key=key)
        self.cache = cache
        if list_only:
            return
        self.llm_model = CONFIG["llm_model"] or self._pick("generateContent")
        self.embed_model = CONFIG["embed_model"] or self._pick("embedContent")
        print(f"Мовна модель: {self.llm_model}\nМодель ембедінгів: {self.embed_model}")

    def list_models(self):
        out = []
        for m in self.client.models.list():
            out.append((m.name.replace("models/", ""), list(getattr(m, "supported_actions", []) or [])))
        return out

    def _pick(self, action):
        names = [n for n, acts in self.list_models() if action in acts]
        if action == "embedContent":
            for pref in ["gemini-embedding-2", "gemini-embedding-001"]:
                if pref in names: return pref
            emb = [n for n in names if "embedding" in n]
            if emb: return sorted(emb)[-1]
            sys.exit("Не знайдено модель ембедінгів. Запусти з --models і впиши назву в CONFIG['embed_model'].")
        bad = ("lite", "image", "tts", "audio", "live", "preview", "exp", "thinking", "robotics", "computer")
        flash = [n for n in names if "flash" in n and n.startswith("gemini") and not any(b in n for b in bad)]
        def ver(n):
            m = re.search(r"gemini-(\d+(?:\.\d+)?)", n)
            return (float(m.group(1)) if m else 0, -len(n))
        if flash: return sorted(flash, key=ver)[-1]
        print("Доступні моделі:", ", ".join(names))
        sys.exit("Не знайдено модель Gemini Flash. Запусти з --models і впиши назву в CONFIG['llm_model'].")

    def _retry(self, fn):
        delay = 10
        for attempt in range(12):
            try:
                return fn()
            except Exception as e:
                msg = str(e)
                if any(c in msg for c in ("429", "RESOURCE_EXHAUSTED", "503", "500", "UNAVAILABLE", "DEADLINE", "imed out", "Timeout",
                                         "getaddrinfo", "ConnectError", "Connection", "connection", "11001", "RemoteProtocol")):
                    why = "денний ліміт" if "PerDay" in msg or "per day" in msg.lower() else \
                          ("ліміт на хвилину" if "429" in msg or "RESOURCE_EXHAUSTED" in msg else
                           ("немає з'єднання з інтернетом" if "getaddrinfo" in msg or "onnect" in msg else "сервер тимчасово недоступний"))
                    print(f"  {why} — чекаю {delay} с… ({msg[:160].strip()})")
                    time.sleep(delay); delay = min(delay * 2, 120); continue
                raise
        raise RuntimeError("Забагато невдалих спроб звернення до API")

    def embed(self, texts):
        """Повертає {текст: (вектор, токени, секунди_на_текст)} з кешем."""
        out, todo = {}, []
        for t in texts:
            c = self.cache.get(f"emb2|{self.embed_model}|{t}")
            if c: out[t] = c
            elif t not in todo: todo.append(t)
        T = self.types
        def call(contents, with_task=True):
            kw = dict(model=self.embed_model, contents=contents)
            if with_task:
                kw["config"] = T.EmbedContentConfig(task_type="SEMANTIC_SIMILARITY")
            try:
                return self._retry(lambda: self.client.models.embed_content(**kw))
            except Exception as e:  # деякі моделі не приймають task_type
                if with_task and ("400" in str(e) or "INVALID" in str(e)):
                    return call(contents, with_task=False)
                raise
        single = self.cache.get(f"embmode|{self.embed_model}") == "single"
        done = 0
        i = 0
        while i < len(todo):
            batch = todo[i:i + (1 if single else 50)]
            t0 = time.time()
            # кожен текст — окремий Content, щоб модель повернула окремий вектор на кожен
            contents = [T.Content(parts=[T.Part(text=t)]) for t in batch]
            res = call(contents if len(batch) > 1 else batch[0])
            embs = list(res.embeddings or [])
            if len(embs) != len(batch):
                if len(batch) == 1:
                    raise RuntimeError("Модель ембедінгів не повернула вектор")
                print("  модель не підтримує пакетні запити — надсилаю по одному тексту")
                single = True
                self.cache.put(f"embmode|{self.embed_model}", "single")
                continue
            dt = (time.time() - t0) / len(batch)
            for t, e in zip(batch, embs):
                rec = {"v": list(e.values), "tok": max(1, len(t) // 3), "sec": dt}
                self.cache.put(f"emb2|{self.embed_model}|{t}", rec); out[t] = rec
            i += len(batch); done += len(batch)
            if done % 50 == 0 or done == len(todo):
                print(f"  ембедінги: {done}/{len(todo)}")
        return out

    def _gen_config(self, with_thinking=True):
        kw = dict(temperature=0, response_mime_type="application/json",
                  http_options=self.types.HttpOptions(timeout=180_000))
        if with_thinking and CONFIG["thinking_level"]:
            if re.search(r"gemini-2\.", self.llm_model):   # моделі 2.x керуються бюджетом токенів
                budget = {"minimal": 0, "low": 512, "medium": 2048, "high": 8192}[CONFIG["thinking_level"]]
                if "pro" in self.llm_model: budget = max(budget, 128)
                kw["thinking_config"] = self.types.ThinkingConfig(thinking_budget=budget)
            else:
                kw["thinking_config"] = self.types.ThinkingConfig(thinking_level=CONFIG["thinking_level"].upper())
        return self.types.GenerateContentConfig(**kw)

    def generate(self, prompt):
        k = f"llm3|{self.llm_model}|think={CONFIG['thinking_level']}|{prompt}"
        c = self.cache.get(k)
        if c: return c
        time.sleep(CONFIG["llm_pause_sec"])
        timing = {}
        def once(cfg):
            t0 = time.time()
            r = self.client.models.generate_content(model=self.llm_model, contents=prompt, config=cfg)
            timing["sec"] = time.time() - t0      # лише час успішного запиту, без очікувань через ліміти
            return r
        try:
            resp = self._retry(lambda: once(self._gen_config(True)))
        except Exception as e:
            if "400" not in str(e) and "INVALID" not in str(e): raise
            print("  модель не приймає налаштування thinking — запит без нього")
            resp = self._retry(lambda: once(self._gen_config(False)))
        um = getattr(resp, "usage_metadata", None)
        rec = {"text": resp.text or "", "sec": timing.get("sec", 0.0),
               "in": getattr(um, "prompt_token_count", 0) or 0,
               "out": (getattr(um, "candidates_token_count", 0) or 0) + (getattr(um, "thoughts_token_count", 0) or 0)}
        self.cache.put(k, rec)
        return rec

class OfflineBackend:
    """Відтворення результатів лише з cache.json — без ключа і без запитів до API."""
    def __init__(self, cache):
        self.cache = cache
        self.llm_model = CONFIG["llm_model"]; self.embed_model = CONFIG["embed_model"]
        if not self.llm_model or not self.embed_model:
            sys.exit("Для --offline вкажи моделі: --llm gemini-3.5-flash-lite --embed gemini-embedding-2")
        print(f"Режим офлайн (лише cache.json)\nМовна модель: {self.llm_model}\nМодель ембедінгів: {self.embed_model}")
    def embed(self, texts):
        out = {}
        for t in texts:
            c = self.cache.get(f"emb2|{self.embed_model}|{t}")
            if not c: sys.exit(f"У cache.json немає вектора для «{t}» — офлайн-відтворення неможливе")
            out[t] = c
        return out
    def generate(self, prompt):
        c = self.cache.get(f"llm3|{self.llm_model}|think={CONFIG['thinking_level']}|{prompt}")
        if not c: sys.exit("У cache.json немає відповіді мовної моделі для одного з рядків — офлайн-відтворення неможливе")
        return c

class MockBackend:
    """Імітація API для перевірки програми без ключа (MOCK=1). Результати не для статті!"""
    llm_model = "MOCK-llm"; embed_model = "MOCK-embed"
    def __init__(self, directory): self.directory = directory
    def embed(self, texts):
        out = {}
        for t in texts:
            v = [0.0] * 256
            for g in trigrams(t): v[hash(g) % 256] += 1
            out[t] = {"v": v, "tok": len(t) // 3, "sec": 0.001}
        return out
    def generate(self, prompt):
        line = re.findall(r"Рядок: (.*)", prompt)[-1]
        name, q, u = parse_line(line)
        bid, s = best_trgm(name, self.directory)
        ids = [bid] if bid and s >= 0.3 else []
        return {"text": json.dumps({"products": ids, "quantity": q, "unit": u}, ensure_ascii=False),
                "sec": 0.001, "in": 300, "out": 30}

def cos(a, b):
    num = sum(x * y for x, y in zip(a, b))
    den = math.sqrt(sum(x * x for x in a)) * math.sqrt(sum(y * y for y in b))
    return num / den if den else 0.0

# ----------------------------- метод 3: запит до мовної моделі -----------------------------
UNITS_LIST = "г, кг, мл, л, шт, ст. л., ч. л., склянка, пакетик, банка, пучок, зубчик, дрібка, за смаком"
PROMPT = """Ти зіставляєш рядок інгредієнта з кулінарного рецепта з довідником харчових продуктів.

Правила:
- Обери з кандидатів продукт(и), про які йдеться в рядку. Якщо в рядку кілька продуктів (напр. «сіль, перець»), поверни всі.
- Якщо названо альтернативи («А або Б»), поверни лише перший варіант, що є серед кандидатів.
- Якщо продукту немає серед кандидатів, не обирай схожий інший продукт — поверни порожній список.
- Кількість: число; для діапазону («3-4») — нижня межа; якщо вказано і побутову одиницю, і масу в дужках — бери масу.
- Одиниця — одна з: {units}. «щіпка», «дрібка», «на кінчику ножа» — «дрібка» з кількістю 1.
  Якщо кількість не вказана («на смак», «для смаження») — quantity: null, unit: «за смаком». «1 ст» без «л.» — склянка.
Відповідай лише JSON: {{"products": ["ID", ...], "quantity": число або null, "unit": "одиниця"}}

Приклади (не з набору даних):
Рядок: 3 ст. л. гречаного борошна
Кандидати: P900 Борошно гречане; P901 Борошно пшеничне; P902 Гречана крупа
Відповідь: {{"products": ["P900"], "quantity": 3, "unit": "ст. л."}}
Рядок: кріп і петрушка - по пучку
Кандидати: P910 Кріп; P911 Петрушка; P912 Селера
Відповідь: {{"products": ["P910", "P911"], "quantity": 1, "unit": "пучок"}}
Рядок: 2 ст.л. меду
Кандидати: P920 Цукор; P921 Сироп кленовий
Відповідь: {{"products": [], "quantity": 2, "unit": "ст. л."}}

Рядок: {line}
Кандидати: {cands}
Відповідь:"""

def parse_llm(text):
    m = re.search(r"\{.*\}", text or "", re.S)
    try:
        j = json.loads(m.group(0)) if m else {}
    except json.JSONDecodeError:
        j = {}
    ids = [str(x).strip() for x in (j.get("products") or []) if str(x).strip()]
    q = j.get("quantity")
    try:
        q = None if q in (None, "") else float(q)
    except (TypeError, ValueError):
        q = None
    u = str(j.get("unit") or "за смаком").strip()
    return frozenset(ids), q, u

# ----------------------------- оцінювання -----------------------------
def qty_ok(row, q, u):
    if row["gold_u"] != u:
        return False
    if row["gold_q"] is None or q is None:
        return row["gold_q"] is None and q is None
    return abs(row["gold_q"] - q) < 1e-6

def split_val_test(rows):
    rnd = random.Random(CONFIG["seed"])
    by = defaultdict(list)
    for r in rows: by[r["type"]].append(r)
    val, test = [], []
    for t in sorted(by):
        g = by[t][:]; rnd.shuffle(g)
        n = round(len(g) * CONFIG["val_share"])
        val += g[:n]; test += g[n:]
    return val, test

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--all", action="store_true", help="використати й неперевірені рядки")
    ap.add_argument("--limit", type=int, default=None)
    ap.add_argument("--models", action="store_true", help="показати доступні моделі")
    ap.add_argument("--llm", default=None, help="назва мовної моделі, напр. gemini-2.5-flash")
    ap.add_argument("--think", default=None, choices=["minimal", "low", "medium", "high"], help="рівень thinking")
    ap.add_argument("--embed", default=None, help="назва моделі ембедінгів, напр. gemini-embedding-2")
    ap.add_argument("--offline", action="store_true", help="лише з cache.json, без ключа й запитів до API")
    ap.add_argument("--dir-sheet", default="Довідник продуктів", help="аркуш довідника, напр. «Довідник розширений»")
    ap.add_argument("--out", default=None, help="файл звіту (типово results.xlsx)")
    ap.add_argument("--price-in", type=float, default=None, help="$ за 1 млн вхідних токенів LLM")
    ap.add_argument("--price-out", type=float, default=None, help="$ за 1 млн вихідних токенів LLM")
    ap.add_argument("--price-emb", type=float, default=None, help="$ за 1 млн токенів ембедінгів")
    args = ap.parse_args()
    if args.price_in is not None: CONFIG["price_llm_input_per_m"] = args.price_in
    if args.price_out is not None: CONFIG["price_llm_output_per_m"] = args.price_out
    if args.price_emb is not None: CONFIG["price_embed_per_m"] = args.price_emb
    if args.llm: CONFIG["llm_model"] = args.llm
    if args.out: CONFIG["results"] = os.path.join(HERE, args.out) if not os.path.isabs(args.out) else args.out
    if args.embed: CONFIG["embed_model"] = args.embed
    if args.think: CONFIG["thinking_level"] = args.think

    mock = os.environ.get("MOCK") == "1"
    rows, directory = load_dataset(CONFIG["dataset"], only_checked=not args.all, limit=args.limit, dir_sheet=args.dir_sheet)
    if not rows:
        sys.exit("Немає рядків із «Перевірено = так». Перевір таблицю або запусти з --all для пробного запуску.")
    print(f"Рядків: {len(rows)}; продуктів у довіднику: {len(directory)}"
          + ("" if not args.all else "  (УВАГА: включено неперевірені рядки)"))

    cache = Cache(CONFIG["cache"])
    if mock: be = MockBackend(directory)
    elif args.offline: be = OfflineBackend(cache)
    else: be = GeminiBackend(cache, list_only=args.models)
    if args.models:
        for n, acts in be.list_models(): print(n, acts)
        return
    dir_by_id = {d["id"]: d for d in directory}

    # --- розбір і частини ---
    for r in rows:
        r["name"], r["q"], r["u"] = parse_line(r["text"])
        r["parts"] = split_parts(r["name"]) or ([r["name"]] if r["name"] else [])

    # --- метод 1: найкращий збіг для кожної частини ---
    for r in rows:
        t0 = time.perf_counter()
        r["m1"] = [best_trgm(p, directory) for p in r["parts"]]
        r["t1"] = time.perf_counter() - t0

    # --- ембедінги (довідник + частини + повні рядки) ---
    labels = [(d["id"], lab) for d in directory for lab in [d["name"]] + d["syn"]]
    texts = [lab for _, lab in labels] + [p for r in rows for p in r["parts"]] + [clean(r["text"]) for r in rows]
    E = be.embed(list(dict.fromkeys(texts)))
    def nearest(text, k=1):
        v = E[text]["v"]
        best = {}
        for did, lab in labels:
            s = cos(v, E[lab]["v"])
            if s > best.get(did, -1): best[did] = s
        return sorted(best.items(), key=lambda x: -x[1])[:k]
    for r in rows:
        t0 = time.perf_counter()
        r["m2"] = [nearest(p)[0] for p in r["parts"]]
        r["t2_local"] = time.perf_counter() - t0
        t0 = time.perf_counter()
        cands = [i for i, _ in nearest(clean(r["text"]), CONFIG["top_k"])]
        for p in r["parts"]:
            for i, _ in nearest(p, 3):
                if i not in cands: cands.append(i)
        r["cands"] = cands
        r["t3_cands"] = time.perf_counter() - t0
        # повнота відбору кандидатів: чи потрапили всі еталонні продукти до списку для LLM
        r["cand_hit"] = bool(r["gold"]) and r["gold"] <= set(cands)
        r["emb_parts_sec"] = sum(E[p]["sec"] for p in r["parts"])
        r["emb_line_sec"] = E[clean(r["text"])]["sec"]
        r["emb_parts_tok"] = sum(E[p]["tok"] for p in r["parts"])
        r["emb_line_tok"] = E[clean(r["text"])]["tok"]

    # --- метод 3: мовна модель (для всіх рядків, з кешем) ---
    for i, r in enumerate(rows, 1):
        cand_s = "; ".join(f"{c} {dir_by_id[c]['name']}" for c in r["cands"])
        rec = be.generate(PROMPT.format(units=UNITS_LIST, line=clean(r["text"]), cands=cand_s))
        r["m3"], r["m3_q"], r["m3_u"] = parse_llm(rec["text"])
        r["m3"] = frozenset(x for x in r["m3"] if x in dir_by_id)
        r["llm"] = rec
        print(f"  мовна модель: {i}/{len(rows)}  ({rec['sec']:.1f} с)", flush=True)

    def pred_from(matches, thr):
        return frozenset(i for i, s in matches if i and s >= thr)

    val, test = split_val_test(rows)
    def acc(rs, key):
        return sum(1 for r in rs if key(r) == r["gold"]) / len(rs) if rs else 0.0

    # --- підбір порогів на валідаційній вибірці ---
    grid = [round(x * 0.05, 2) for x in range(2, 20)]
    tau1 = max(grid, key=lambda t: (acc(val, lambda r: pred_from(r["m1"], t)), -t))
    tau2 = max(grid, key=lambda t: (acc(val, lambda r: pred_from(r["m2"], t)), -t))
    acc3_val = acc(val, lambda r: r["m3"])

    def cascade(r, h1, h2):
        if r["parts"] and all(i and s >= h1 for i, s in r["m1"]):
            return pred_from(r["m1"], h1), r["q"], r["u"], 1
        if r["parts"] and all(i and s >= h2 for i, s in r["m2"]):
            return pred_from(r["m2"], h2), r["q"], r["u"], 2
        return r["m3"], r["m3_q"], r["m3_u"], 3
    # обираємо пороги каскаду: найменша частка звернень до LLM за умови,
    # що точність на валідації не нижча за точність самої LLM мінус 1 в. п.
    best = None
    for h1 in grid:
        for h2 in grid:
            a = acc(val, lambda r: cascade(r, h1, h2)[0])
            share = sum(1 for r in val if cascade(r, h1, h2)[3] == 3) / len(val)
            ok = a >= acc3_val - 0.01
            key = (ok, -share if ok else a, a)
            if best is None or key > best[0]:
                best = (key, h1, h2)
    h1, h2 = best[1], best[2]

    # --- прогнози для всіх рядків ---
    for r in rows:
        r["p1"] = pred_from(r["m1"], tau1); r["p2"] = pred_from(r["m2"], tau2)
        r["p4"], r["p4_q"], r["p4_u"], r["p4_step"] = cascade(r, h1, h2)

    price_in, price_out, price_emb = (CONFIG["price_llm_input_per_m"], CONFIG["price_llm_output_per_m"],
                                      CONFIG["price_embed_per_m"])
    def tstats(xs):
        xs = sorted(x * 1000 for x in xs); m = len(xs)
        if not m: return dict(mean=0, med=0, p95=0, n=0)
        med = xs[m // 2] if m % 2 else (xs[m // 2 - 1] + xs[m // 2]) / 2
        p95 = xs[min(m - 1, math.ceil(0.95 * m) - 1)]
        return dict(mean=sum(xs) / m, med=med, p95=p95, n=m)
    # час обробки одного опису для кожного методу (лише запити й обчислення, без очікувань через ліміти)
    T1 = lambda r: r["t1"]
    T2 = lambda r: r["emb_parts_sec"] + r["t2_local"]
    T3 = lambda r: r["emb_parts_sec"] + r["emb_line_sec"] + r["t3_cands"] + r["llm"]["sec"]
    T4 = lambda r: r["t1"] + ((r["emb_parts_sec"] + r["t2_local"]) if r["p4_step"] >= 2 else 0) + \
                   ((r["emb_line_sec"] + r["t3_cands"] + r["llm"]["sec"]) if r["p4_step"] == 3 else 0)
    def stats(rs):
        n = len(rs)
        res = {}
        llm_cost = lambda r: (r["llm"]["in"] * price_in + r["llm"]["out"] * price_out) / 1e6
        embp = lambda r: r["emb_parts_tok"] * price_emb / 1e6
        embl = lambda r: r["emb_line_tok"] * price_emb / 1e6
        res["1. Нечіткий пошук (триграми)"] = dict(
            acc=acc(rs, lambda r: r["p1"]), qacc=sum(qty_ok(r, r["q"], r["u"]) for r in rs) / n,
            t=tstats([T1(r) for r in rs]), cost=0.0, share=0.0)
        res["2. Векторний пошук"] = dict(
            acc=acc(rs, lambda r: r["p2"]), qacc=sum(qty_ok(r, r["q"], r["u"]) for r in rs) / n,
            t=tstats([T2(r) for r in rs]), cost=sum(embp(r) for r in rs) / n * 1000, share=0.0)
        res["3. Мовна модель з кандидатами"] = dict(
            acc=acc(rs, lambda r: r["m3"]), qacc=sum(qty_ok(r, r["m3_q"], r["m3_u"]) for r in rs) / n,
            t=tstats([T3(r) for r in rs]),
            cost=sum(embp(r) + embl(r) + llm_cost(r) for r in rs) / n * 1000, share=1.0)
        res["4. Каскадний (запропонований)"] = dict(
            acc=acc(rs, lambda r: r["p4"]), qacc=sum(qty_ok(r, r["p4_q"], r["p4_u"]) for r in rs) / n,
            t=tstats([T4(r) for r in rs]),
            cost=sum((embp(r) if r["p4_step"] >= 2 else 0) + ((embl(r) + llm_cost(r)) if r["p4_step"] == 3 else 0)
                     for r in rs) / n * 1000,
            share=sum(1 for r in rs if r["p4_step"] == 3) / n)
        return res

    S = stats(test)
    keys = {"1": "p1", "2": "p2", "3": "m3", "4": "p4"}
    print(f"\nПороги (валідація, {len(val)} рядків): τ1={tau1}, τ2={tau2}; каскад: τ1h={h1}, τ2h={h2}")
    print(f"Тестова вибірка: {len(test)} рядків\n")
    for name, s in S.items():
        print(f"{name:34s} точність {s['acc']*100:5.1f}%  час: медіана {s['t']['med']:7.1f} мс, "
              f"середнє {s['t']['mean']:7.1f} мс  LLM {s['share']*100:5.1f}%")
    hit_t = [r for r in test if r["gold"]]
    print(f"Повнота відбору кандидатів (тест): {sum(r['cand_hit'] for r in hit_t)}/{len(hit_t)}")

    # --- звіт у Excel ---
    wb = Workbook(); H = PatternFill("solid", fgColor="D9E2F3"); B = Font(bold=True)
    def sheet(title, header, data, widths=None):
        ws = wb.create_sheet(title)
        ws.append(header)
        for c in ws[1]: c.font = B; c.fill = H; c.alignment = Alignment(wrap_text=True, vertical="center")
        for row in data: ws.append(row)
        for i, w in enumerate(widths or [], 1): ws.column_dimensions[ws.cell(1, i).column_letter].width = w
        ws.freeze_panes = "A2"; return ws
    info = wb.active; info.title = "Умови експерименту"
    for k, v in [("Дата запуску", datetime.now().strftime("%d.%m.%Y %H:%M")),
                 ("Мовна модель", be.llm_model), ("Рівень thinking", CONFIG["thinking_level"]), ("Модель ембедінгів", be.embed_model),
                 ("Режим", "ІМІТАЦІЯ (MOCK) — НЕ ДЛЯ СТАТТІ" if mock else ("відтворення з cache.json" if args.offline else "реальні запити до Gemini API")),
                 ("Включено неперевірені рядки", "так" if args.all else "ні"),
                 ("Рядків усього", len(rows)), ("Валідаційна вибірка", len(val)), ("Тестова вибірка", len(test)),
                 ("Аркуш довідника", args.dir_sheet), ("Продуктів у довіднику", len(directory)), ("Кандидатів для LLM (k)", CONFIG["top_k"]),
                 ("Поріг τ1 (метод 1)", tau1), ("Поріг τ2 (метод 2)", tau2),
                 ("Поріг каскаду τ1h", h1), ("Поріг каскаду τ2h", h2),
                 ("Точність LLM на валідації", round(acc3_val * 100, 1)),
                 ("Ціни, $ за 1 млн токенів (вхід/вихід/ембедінги)", f"{price_in}/{price_out}/{price_emb}"),
                 ("Середня кількість токенів LLM на опис (вхід/вихід)",
                  f"{sum(r['llm']['in'] for r in rows)/len(rows):.0f}/{sum(r['llm']['out'] for r in rows)/len(rows):.0f}")]:
        info.append([k, v])
    info.column_dimensions["A"].width = 46; info.column_dimensions["B"].width = 40
    def wilson(k, n, z=1.96):
        if not n: return (0, 0)
        p_ = k / n; den = 1 + z * z / n; c = (p_ + z * z / (2 * n)) / den
        h_ = z * math.sqrt(p_ * (1 - p_) / n + z * z / (4 * n * n)) / den
        return round((c - h_) * 100, 1), round((c + h_) * 100, 1)
    sheet("Таблиця 2 — методи",
          ["Метод", "Точність продукту, %", "95% ДІ (Вілсон)", "Час: середнє, мс", "Час: медіана, мс", "Час: 95-й перцентиль, мс",
           "Вимірювань", "Вартість на 1000 описів, $", "Частка звернень до LLM, %"],
          [[n, round(s["acc"] * 100, 1), "%s–%s" % wilson(round(s["acc"] * len(test)), len(test)),
            round(s["t"]["mean"], 1), round(s["t"]["med"], 1), round(s["t"]["p95"], 1), s["t"]["n"],
            round(s["cost"], 4), round(s["share"] * 100, 1)] for n, s in S.items()], [34, 12, 14, 11, 11, 13, 11, 14, 14])
    # повнота відбору кандидатів
    def recall_rows(rs):
        g = [r for r in rs if r["gold"]]
        k = sum(r["cand_hit"] for r in g)
        return [len(g), k, round(k / len(g) * 100, 1) if g else "", "%s–%s" % wilson(k, len(g))]
    sheet("Повнота кандидатів", ["Вибірка", "Описів з продуктом у довіднику", "Еталон серед кандидатів", "Повнота, %", "95% ДІ"],
          [["тест"] + recall_rows(test), ["усі"] + recall_rows(rows)], [12, 22, 20, 12, 14])
    sheet("Кількість та одиниця", ["Метод", "Точність кількості й одиниці, %", "Примітка"],
          [[n, round(s["qacc"] * 100, 1), "правила складено з урахуванням цих даних — показник завищений"
            if not n.startswith("3.") else "визначає мовна модель"] for n, s in S.items()], [34, 18, 60])
    # чутливість до «олії»: результати без рядків, де еталон — олія соняшникова, а в тексті «олія»
    oil = lambda r: "P013" in r["gold"] and "олі" in r["text"].lower()
    t_no = [r for r in test if not oil(r)]
    S_no = stats(t_no)
    sheet("Без рядків з «олія»", ["Метод", "Точність на тесті без «олії», %", "Описів", "Рядків з «олією» вилучено"],
          [[n, round(s["acc"] * 100, 1), len(t_no), len(test) - len(t_no)] for n, s in S_no.items()], [34, 18, 10, 16])
    def by_group(field, order):
        data = []
        for g in order:
            rs = [r for r in test if r[field] == g]
            if not rs: continue
            data.append([g, len(rs)] + [round(acc(rs, lambda r, k=k: r[keys[k]]) * 100, 1) for k in "1234"])
        return data
    types = ["звичайний", "синонім", "описка/розмовна", "неоднозначний", "без кількості", "складений"]
    sheet("Таблиця 3 — типи складності", ["Тип складності", "Рядків у тесті", "Метод 1", "Метод 2", "Метод 3", "Метод 4"],
          by_group("type", types), [22, 12, 10, 10, 10, 10])
    sheet("Тип джерела", ["Тип джерела", "Рядків у тесті", "Метод 1", "Метод 2", "Метод 3", "Метод 4"],
          by_group("source", ["редакційний", "користувацький"]), [22, 12, 10, 10, 10, 10])
    absent = [r for r in test if not r["gold"]]
    if absent:
        sheet("Відсутні продукти", ["Показник", "Метод 1", "Метод 2", "Метод 3", "Метод 4"],
              [["Правильно сказав «НЕМАЄ», %"] + [round(acc(absent, lambda r, k=k: r[keys[k]]) * 100, 1) for k in "1234"],
               ["Рядків", len(absent), "", "", ""]], [32, 10, 10, 10, 10])
    step = Counter(r["p4_step"] for r in test)
    sheet("Каскад — кроки", ["Крок каскаду", "Рядків", "Частка, %", "Точність на кроці, %"],
          [[f"{s}. " + {1: "триграми", 2: "векторний пошук", 3: "мовна модель"}[s], step[s],
            round(step[s] / len(test) * 100, 1),
            round(acc([r for r in test if r["p4_step"] == s], lambda r: r["p4"]) * 100, 1) if step[s] else ""]
           for s in (1, 2, 3)], [24, 10, 10, 18])
    fmt = lambda s: NONE_ID if not s else ";".join(sorted(s))
    sheet("Усі прогнози",
          ["ID", "Вибірка", "Рядок", "Тип", "Джерело", "Еталон", "Метод 1", "Метод 2", "Метод 3", "Метод 4",
           "Крок каскаду", "Розібрана назва", "Кількість (правила)", "Одиниця (правила)", "Кількість (LLM)", "Одиниця (LLM)",
           "Еталон кількість", "Еталон одиниця"],
          [[r["id"], "валідація" if r in val else "тест", r["text"], r["type"], r["source"], fmt(r["gold"]),
            fmt(r["p1"]), fmt(r["p2"]), fmt(r["m3"]), fmt(r["p4"]), r["p4_step"], r["name"], r["q"], r["u"],
            r["m3_q"], r["m3_u"], r["gold_q"], r["gold_u"]] for r in rows],
          [7, 10, 40, 16, 14, 12, 12, 12, 12, 12, 8, 26, 10, 10, 10, 10, 10, 10])
    errs = [[r["id"], r["text"], r["type"], fmt(r["gold"])] + [fmt(r[keys[k]]) for k in "1234"]
            for r in test if any(r[keys[k]] != r["gold"] for k in "1234")]
    sheet("Помилки (тест)", ["ID", "Рядок", "Тип", "Еталон", "Метод 1", "Метод 2", "Метод 3", "Метод 4"],
          errs, [7, 44, 16, 12, 12, 12, 12, 12])
    wb.save(CONFIG["results"])
    print(f"\nЗвіт збережено: {CONFIG['results']}")

if __name__ == "__main__":
    main()
