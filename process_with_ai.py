"""
Pasul 2 (LOCAL, gratis, cu Ollama): citeste whatsapp_chats.json si extrage DOAR perioadele
de cazare cerute de clienti. In cereri.json NU se salveaza numere de telefon, nume, ore,
servicii sau mesaje - doar: un numar anonim de client + data sosirii + data plecarii.

Setup (o data):
    1. Ollama instalat si pornit (ollama.com)
    2. ollama pull qwen2.5:7b

Rulare:
    python process_with_ai.py 10 --fresh   # TEST pe 10 chaturi (arhiveaza cereri.json vechi)
    python process_with_ai.py              # toate; reia de unde a ramas daca il opresti

Optional: alt model ->  $env:OLLAMA_MODEL="qwen2.5:14b"
"""
import json
import os
import re
import sys
import time
import unicodedata
import urllib.error
import urllib.request
from datetime import date, datetime, timedelta

IN = "whatsapp_chats.json"
OUT = "cereri.json"
MODEL = os.environ.get("OLLAMA_MODEL", "qwen2.5:7b")
URL = os.environ.get("OLLAMA_URL", "http://localhost:11434").rstrip("/")
CHUNK_CHARS = 9000      # conversatiile mai lungi se trimit in bucati
NUM_CTX = 8192          # implicit Ollama foloseste doar 2048-4096 si taie tacut din prompt

ARGS = sys.argv[1:]
FRESH = "--fresh" in ARGS
_nums = [a for a in ARGS if a.isdigit()]
LIMIT = int(_nums[0]) if _nums else None

META_RE = re.compile(r"\[(\d{1,2}):(\d{2}),\s*(\d{1,2})/(\d{1,2})/(\d{4})\]")   # [ora, luna/zi/an]
PHONE_RE = re.compile(r"(?:\+|\b00)\d[\d\s.-]{7,}\d|\b07\d{2}[\s.-]?\d{3}[\s.-]?\d{3}\b")


def norm(t: str) -> str:
    return unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode().lower()


# Pre-filtru: conversatiile in care clientul nu pomeneste nicio data/perioada/sarbatoare
# (ex: doar mesajul standard din reclama + ghost) NU merg la model.
CLUE_RE = re.compile(
    r"\d{1,2}\s*[-./]\s*\d{1,2}"
    r"|\d{1,2}\s*(?:ian|feb|mar|apr|mai|iun|iul|aug|sep|oct|noi|dec)"
    r"|ianuarie|februarie|martie|aprilie|iunie|iulie|august|septembrie|octombrie|noiembrie|decembrie"
    r"|weekend|week-end|revelion|anul nou|craciun|paste|sarbatori|vacanta|luna viitoare"
    r"|sfanta maria|inceput de|sfarsit de|jumatate|peste \d+ sapt|saptamana"
    r"|disponibil|liber|rezerv|perioad|nopti|noapte"
)


def has_date_clue(rows):
    return bool(CLUE_RE.search(norm(" ".join(r[3] for r in rows if r[1] == "CLIENT"))))


SYSTEM = """Ești un asistent care citește conversații WhatsApp ale unei cabane de închiriat din România.
Liniile CLIENT sunt mesajele clientului, liniile NOI sunt răspunsurile proprietarului. Fiecare linie începe cu data și ora mesajului: [YYYY-MM-DD HH:MM].

Sarcina ta: extrage DOAR perioadele de cazare (data sosirii și data plecării) cerute de client, indiferent de răspunsul NOI. Nu te interesează serviciile, prețul, numărul de persoane sau altceva.

REGULI:
1. DATA DE ANCORĂ: data din fața mesajului în care apare cererea e „azi". Anul lipsă = prima apariție a acelei date la sau după data mesajului. Expresiile relative („weekendul viitor", „luna viitoare", „peste 2 săptămâni") se calculează față de data mesajului. ATENȚIE: clienții scriu des anul greșit (ex: „26.12.26" într-un mesaj din octombrie 2025 înseamnă 26 decembrie 2025). Ia ziua și luna de la client, iar anul îl alegi tu: prima apariție a acelei date la sau după data mesajului.
2. SĂRBĂTORI fără date (prima apariție la sau după data mesajului):
   - Revelion / Anul Nou: sosire 30 dec, plecare 3 ian (anul următor)
   - Crăciun: sosire 24 dec, plecare 27 dec
   - 1 Mai: sosire 1 mai, plecare 3 mai
   - Sfânta Maria / 15 August: sosire 14 aug, plecare 16 aug
3. FORMATE DE DATE (orice format): „7 9 noiembrie", „6 8 nov", „07-09.11" și „6-8 noiembrie" înseamnă sosire 7 (sau 6), plecare 9 (sau 8) din luna respectivă. „30 oct - 1 nov" = sosire 30 oct, plecare 1 nov. Plecarea e ziua în care pleacă clientul și e ÎNTOTDEAUNA după sosire: dacă luna plecării e mai mică decât luna sosirii (ex: „26.12 până pe 02.01"), plecarea e în anul următor. Dacă se dă sosirea și numărul de nopți, calculează plecarea. O singură noapte/zi: plecare = sosire + 1 zi.
4. PERIOADE VAGI: „început de decembrie" → primele două weekenduri (vineri → duminică) din decembrie. „prima jumătate din iulie" → primele două weekenduri din iulie.
5. MAI MULTE PERIOADE: dacă clientul cere două perioade alternative („6-8 sau 13-15 noiembrie") sau întreabă mai târziu de altă perioadă, returnează fiecare perioadă ca obiect separat. Aceeași perioadă pomenită de mai multe ori = o singură cerere.
6. FĂRĂ PERIOADĂ: dacă nu există nicio perioadă (doar „cât costă noaptea?", salut, mulțumiri, spam) → {"cereri": []}.

Răspunde DOAR cu JSON valid, fără alt text, în formatul:
{"cereri": [{"data_sosire": "YYYY-MM-DD", "data_plecare": "YYYY-MM-DD"}]}

EXEMPLE:

Conversație:
[2025-10-12 14:00] CLIENT: Buna, liber de revelion? Cât e pachetul?
[2025-10-12 14:20] NOI: Bună ziua, da este disponibil
Răspuns:
{"cereri": [{"data_sosire": "2025-12-30", "data_plecare": "2026-01-03"}]}

Conversație:
[2026-09-15 11:30] CLIENT: salut 7 9 noiembrie e liber la ciubar?
Răspuns:
{"cereri": [{"data_sosire": "2026-11-07", "data_plecare": "2026-11-09"}]}

Conversație:
[2026-05-10 16:20] CLIENT: Ne intereseaza weekendul 6-8 noiembrie sau 13-15 noiembrie, aveti liber?
[2026-05-10 16:40] NOI: Bună seara, 6-8 este ocupat, 13-15 este liber
Răspuns:
{"cereri": [{"data_sosire": "2026-11-06", "data_plecare": "2026-11-08"}, {"data_sosire": "2026-11-13", "data_plecare": "2026-11-15"}]}

Conversație:
[2026-03-04 10:00] CLIENT: Aveti ceva liber la inceput de decembrie?
Răspuns:
{"cereri": [{"data_sosire": "2026-12-04", "data_plecare": "2026-12-06"}, {"data_sosire": "2026-12-11", "data_plecare": "2026-12-13"}]}

Conversație:
[2025-11-01 21:24] CLIENT: Buna
[2025-11-01 21:25] CLIENT: Ce preț si daca e disponibila depe 6 ianuarie pîna pe 9 ??
[2025-11-01 21:25] NOI: Bună seara este rezervata
Răspuns:
{"cereri": [{"data_sosire": "2026-01-06", "data_plecare": "2026-01-09"}]}

Conversație:
[2025-10-10 23:20] CLIENT: Salut, pot sa aflu detalii? Aproximativ 10 persoane
[2025-10-10 23:20] CLIENT: De pe 26.12.26 seara pina pe 02.01.26 la amiază
[2025-10-10 23:20] CLIENT: Care va fi prețul?
[2025-10-11 03:57] NOI: Cabana este inchiriata de revelion deja
Răspuns:
{"cereri": [{"data_sosire": "2025-12-26", "data_plecare": "2026-01-02"}]}

Conversație:
[2026-04-02 09:12] CLIENT: Buna ziua, cat e noaptea de cazare si ce facilitati aveti?
Răspuns:
{"cereri": []}
"""


# ---------------------------------------------------------------- transcript
def parse_meta(meta):
    m = META_RE.search(meta or "")
    if not m:
        return None
    h, mi, mo, d, y = map(int, m.groups())
    try:
        return datetime(y, mo, d, h, mi)
    except ValueError:
        return None


def build_transcript(chat):
    rows = []
    for m in chat["mesaje"]:
        dt = parse_meta(m.get("metadate"))
        text = (m.get("text") or "").strip()
        if not dt or not text:
            continue
        who = "CLIENT" if m.get("expeditor") == "Client" else "NOI"
        text = PHONE_RE.sub("[telefon]", text).replace("\n", " ")[:400]
        rows.append((dt, who, f"[{dt:%Y-%m-%d %H:%M}] {who}: {text}", text))
    rows.sort(key=lambda r: r[0])
    return rows


def chunk_rows(rows):
    chunks, cur, size = [], [], 0
    for r in rows:
        if cur and size + len(r[2]) > CHUNK_CHARS:
            chunks.append(cur)
            cur, size = [], 0
        cur.append(r)
        size += len(r[2]) + 1
    if cur:
        chunks.append(cur)
    return chunks


# ---------------------------------------------------------------- Ollama
def check_ollama():
    try:
        with urllib.request.urlopen(f"{URL}/api/tags", timeout=10) as r:
            tags = json.load(r)
    except Exception:
        sys.exit(f"Ollama nu raspunde la {URL}. Deschide aplicatia Ollama "
                 "(sau ruleaza 'ollama serve' intr-un alt terminal) si incearca din nou.")
    names = {m.get("name", "") for m in tags.get("models", [])}
    if MODEL not in names and f"{MODEL}:latest" not in names:
        sys.exit(f"Modelul {MODEL} nu e descarcat. Ruleaza:  ollama pull {MODEL}")


def call_ollama(transcript: str) -> str:
    payload = {
        "model": MODEL,
        "stream": False,
        "format": "json",
        "options": {"temperature": 0, "num_ctx": NUM_CTX, "num_predict": 800},
        "messages": [
            {"role": "system", "content": SYSTEM},
            {"role": "user", "content": "Conversație:\n" + transcript + "\nRăspuns:"},
        ],
    }
    req = urllib.request.Request(f"{URL}/api/chat", data=json.dumps(payload).encode("utf-8"),
                                 headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=900) as r:
        return json.load(r)["message"]["content"]


def ask_model(transcript):
    for attempt in range(3):
        try:
            content = call_ollama(transcript)
            data = json.loads(content[content.index("{"): content.rindex("}") + 1])
            cereri = data.get("cereri", []) if isinstance(data, dict) else []
            return cereri if isinstance(cereri, list) else []
        except (ValueError, KeyError, OSError) as e:
            print(f"   reincerc ({attempt + 1}/3): {e}")
            time.sleep(2 * (attempt + 1))
    return None


# ---------------------------------------------------------------- curatare / reguli
def normalize_request(c, anchor_first: date, anchor_last: date):
    """Valideaza o cerere de la model si corecteaza erorile tipice (anul gresit etc.)."""
    if not isinstance(c, dict):
        return None
    try:
        a = date.fromisoformat(str(c.get("data_sosire") or c.get("sosire")))
        p = date.fromisoformat(str(c.get("data_plecare") or c.get("plecare")))
    except ValueError:
        return None
    # o cerere nu poate fi pentru trecut fata de inceputul conversatiei: modelele mici gresesc anul
    floor = anchor_first - timedelta(days=3)
    for _ in range(2):
        if a >= floor:
            break
        try:
            a, p = a.replace(year=a.year + 1), p.replace(year=p.year + 1)
        except ValueError:
            return None
    # invers: clientii scriu des anul gresit si in sus (26.12.26 in loc de 26.12.25).
    # O cerere la mai mult de ~13 luni dupa ultimul mesaj e aproape sigur o greseala de an.
    ceiling = anchor_last + timedelta(days=400)
    if a > ceiling:
        try:
            a2, p2 = a.replace(year=a.year - 1), p.replace(year=p.year - 1)
        except ValueError:
            return None
        if a2 >= floor:
            a, p = a2, p2
    if a < floor or a > ceiling:
        return None
    if p == a:
        p = a + timedelta(days=1)
    if not 1 <= (p - a).days < 10:     # pastram sarbatorile de 3-5 nopti; aruncam doar absurdul
        return None
    return {"sosire": a.isoformat(), "plecare": p.isoformat()}


# plasa de siguranta: "liber de revelion?" fara nicio data. (regex, sosire (luna, zi), plecare (luna, zi), plecare in anul urmator?)
HOLIDAYS = [
    (re.compile(r"revelion|anul nou"), (12, 30), (1, 3), True),
    (re.compile(r"craciun"), (12, 24), (12, 27), False),
    (re.compile(r"\b1\s*mai\b|\b1mai\b"), (5, 1), (5, 3), False),
    (re.compile(r"sfanta maria|\b15\s*august|\b14\s*august"), (8, 14), (8, 16), False),
]
ASK_RE = re.compile(r"liber|disponibil|rezerv|pret|oferta|cat (?:e|este|costa)|cazare|aveti|loc\b")


def next_occurrence(month, day, frm: date) -> date:
    d = date(frm.year, month, day)
    return d if d >= frm else date(frm.year + 1, month, day)


def holiday_fallback(rows, found):
    """Daca modelul a ratat o sarbatoare numita explicit, o adaugam dupa reguli fixe."""
    have = [date.fromisoformat(f["sosire"]) for f in found]
    out = []
    for dt, who, _line, text in rows:
        if who != "CLIENT":
            continue
        t = norm(text)
        if not ASK_RE.search(t):
            continue
        for rx, (m1, d1), (m2, d2), next_year in HOLIDAYS:
            if not rx.search(t):
                continue
            a = next_occurrence(m1, d1, dt.date())
            p = date(a.year + (1 if next_year else 0), m2, d2)
            if any(abs((h - a).days) <= 7 for h in have):
                continue
            have.append(a)
            out.append({"sosire": a.isoformat(), "plecare": p.isoformat()})
    return out


def extract(rows):
    first, last = rows[0][0].date(), rows[-1][0].date()
    found, seen = [], set()
    for chunk in chunk_rows(rows):
        raw = ask_model("\n".join(r[2] for r in chunk))
        if raw is None:
            return None
        for c in raw:
            n = normalize_request(c, first, last)
            if n and (n["sosire"], n["plecare"]) not in seen:
                seen.add((n["sosire"], n["plecare"]))
                found.append(n)
    return found + holiday_fallback(rows, found)


# ---------------------------------------------------------------- stare / main
def archive_old():
    backup = f"cereri_vechi_{datetime.now():%Y%m%d_%H%M%S}.json"
    os.replace(OUT, backup)
    print(f"cereri.json vechi arhivat ca {backup}")


def load_state():
    if os.path.exists(OUT):
        if FRESH:
            archive_old()
        else:
            data = json.load(open(OUT, encoding="utf-8"))
            if isinstance(data, dict) and "cereri" in data:
                return data
            archive_old()   # format vechi (cu telefoane etc.) -> il punem deoparte
    return {"de_la": None, "pana_la": None, "procesate": [], "cereri": []}


def save(state):
    json.dump(state, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)


def main():
    state = load_state()
    check_ollama()
    chats = json.load(open(IN, encoding="utf-8"))
    done = set(state["procesate"])

    processed = skipped = 0
    t0 = time.time()
    for i, chat in enumerate(chats):
        if i in done:
            continue
        if LIMIT and processed >= LIMIT:
            break
        rows = build_transcript(chat)
        if rows:   # perioada acoperita de mesaje (pentru a sti pana unde avem date complete)
            d0, d1 = rows[0][0].date().isoformat(), rows[-1][0].date().isoformat()
            state["de_la"] = min(filter(None, [state["de_la"], d0]))
            state["pana_la"] = max(filter(None, [state["pana_la"], d1]))
        if not any(r[1] == "CLIENT" for r in rows) or not has_date_clue(rows):
            state["procesate"].append(i)
            skipped += 1
            continue
        cereri = extract(rows)
        if cereri is None:
            print(f"! sar peste chatul {i} (eroare repetata)")
            continue
        state["cereri"] += [{"client": i, **c} for c in cereri]   # "client" = numar anonim, fara telefon
        state["procesate"].append(i)
        processed += 1
        print(f"[{len(state['procesate'])}/{len(chats)}] chat {i}: {len(cereri)} cereri "
              f"({(time.time() - t0) / processed:.0f}s/chat)")
        save(state)

    save(state)
    print(f"Gata. {len(state['procesate'])}/{len(chats)} chaturi procesate "
          f"({skipped} sarite: fara nicio data), {len(state['cereri'])} cereri in {OUT}")


if __name__ == "__main__":
    main()