"""
Converteste baza de date WhatsApp decriptata (msgstore.db) in whatsapp_chats.json,
in ACELASI format ca scraperul -> restul pipeline-ului (process_with_ai.py,
analyze_pricing.py) merge neschimbat.

    python msgstore_to_json.py msgstore.db            # converteste
    python msgstore_to_json.py msgstore.db --schema   # doar listeaza tabelele (depanare)
    python msgstore_to_json.py msgstore.db --all      # fara filtrul de cuvinte-cheie

Tot ce face e local pe calculatorul tau. Implicit pastreaza DOAR chaturile "de business"
(unde apar cuvinte ca disponibil/ocupat/rezervare/avans/sauna/ciubar/pret/nopti...),
ca sa nu ajunga la AI conversatii personale (familie, prieteni).

Pe Windows, daca da eroare la fusul orar:  pip install tzdata
"""
import json
import re
import sqlite3
import sys
import unicodedata
from datetime import datetime

try:
    from zoneinfo import ZoneInfo
    TZ = ZoneInfo("Europe/Bucharest")
except Exception:
    TZ = None  # cade pe ora locala a calculatorului

OUT = "whatsapp_chats.json"
# Cuvinte-cheie pentru chaturile "de business". Textul e normalizat inainte (fara diacritice,
# litere mici), deci "rezervată", "REZERVATA" si "rezervata" se potrivesc toate cu "rezerv".
# Cuvintele din prima lista se potrivesc ca radacina (ex: "rezerv" prinde rezervat/rezervata/
# rezervare/rezervari); cele din a doua lista doar ca si cuvinte intregi.
_STEMS = [
    # disponibilitate / ocupare
    "disponibil", "ocupat", "rezerv", "liber", "libera", "indisponibil",
    # pret / plata
    "pret", "tarif", "oferta", "costa", "avans", "achit", "plata", "platit", "transfer",
    "revolut", "chitanta", "factura",
    # cazare
    "cazare", "cabana", "sejur", "noapte", "nopti", "persoane", "adulti", "copii",
    "camere", "dormitor", "capacitate", "check-in", "checkin", "check in", "sosire",
    "plecare", "airbnb", "booking",
    # servicii
    "sauna", "ciubar", "jacuzzi", "mic dejun", "paine", "vatra",
    # perioade / evenimente
    "weekend", "week-end", "revelion", "anul nou", "craciun", "paste", "sarbatori",
    "vacanta", "luna viitoare", "saptamana viitoare",
]
_WORDS = ["iban", "500", "1000", "lei", "ron", "eur", "euro", "pat", "cost", "ture", "tura"]
BUSINESS_RE = re.compile(
    "|".join(re.escape(s) for s in _STEMS) + "|" +
    "|".join(rf"\b{re.escape(w)}\b" for w in _WORDS))


def norm(t: str) -> str:
    return unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode().lower()


def table_cols(con, table):
    return {r[1] for r in con.execute(f"PRAGMA table_info({table})")}


def fmt_meta(ts_ms: int, autor: str) -> str:
    dt = datetime.fromtimestamp(ts_ms / 1000, TZ) if TZ else datetime.fromtimestamp(ts_ms / 1000)
    return f"[{dt:%H:%M}, {dt.month}/{dt.day}/{dt.year}] {autor}:"


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return
    con = sqlite3.connect(f"file:{sys.argv[1]}?mode=ro", uri=True)

    if "--schema" in sys.argv:
        for (t,) in con.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name"):
            print(f"{t}: {sorted(table_cols(con, t))}")
        return

    mcols = table_cols(con, "message")
    text_col = "text_data" if "text_data" in mcols else "data"

    jid = {r[0]: (r[1], r[2]) for r in con.execute("SELECT _id, user, server FROM jid")}
    lid_to_pn = {}
    try:  # conturile noi folosesc identificatori "lid"; jid_map ii leaga de numarul de telefon
        for lid_id, pn_id in con.execute("SELECT lid_row_id, jid_row_id FROM jid_map"):
            lid_to_pn[lid_id] = pn_id
    except sqlite3.Error:
        pass

    def chat_name(jid_row_id):
        jid_row_id = lid_to_pn.get(jid_row_id, jid_row_id)
        user, server = jid.get(jid_row_id, (None, None))
        if server == "s.whatsapp.net" and user:
            return "+" + user
        if server == "lid" and user:
            return "lid:" + user
        return None  # grupuri, status, broadcast -> ignorate

    rows = con.execute(f"""
        SELECT c.jid_row_id, m.from_me, m.timestamp, m.{text_col}
        FROM message m JOIN chat c ON c._id = m.chat_row_id
        WHERE m.{text_col} IS NOT NULL AND m.{text_col} != ''
        ORDER BY c._id, m.timestamp""")

    chats = {}
    for jid_row_id, from_me, ts, text in rows:
        name = chat_name(jid_row_id)
        if not name:
            continue
        autor = "Eu" if from_me else name
        chats.setdefault(name, []).append({
            "autor": autor,
            "metadate": fmt_meta(ts, autor),
            "text": text,
            "expeditor": "Eu" if from_me else "Client",
        })

    total_chats = len(chats)
    if "--all" not in sys.argv:
        chats = {k: v for k, v in chats.items()
                 if BUSINESS_RE.search(norm(" ".join(m["text"] for m in v)))}

    data = [{"chat_id": k, "mesaje": v} for k, v in chats.items()]
    json.dump(data, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    n_msgs = sum(len(v) for v in chats.values())
    print(f"{total_chats} chaturi individuale in baza; {len(data)} pastrate "
          f"(business), {n_msgs} mesaje -> {OUT}")


if __name__ == "__main__":
    main()