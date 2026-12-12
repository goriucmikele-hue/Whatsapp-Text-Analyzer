"""
Arata conversatia unui client + ce a extras modelul pentru el, ca sa verifici.

    python show_chat.py 3
"""
import json
import re
import sys

import unicodedata

if len(sys.argv) < 2:
    sys.exit("Foloseste:\n  python show_chat.py 3          (arata chatul clientului 3)\n"
             "  python show_chat.py revelion   (cauta clientii care au scris 'revelion')")

chats = json.load(open("whatsapp_chats.json", encoding="utf-8"))

if not sys.argv[1].isdigit():
    # mod cautare: clientii deja procesati ale caror mesaje contin cuvantul cerut
    def norm(t):
        return unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode().lower()
    q = norm(" ".join(sys.argv[1:]))
    state = json.load(open("cereri.json", encoding="utf-8"))
    found = 0
    for idx in sorted(state["procesate"]):
        for m in chats[idx]["mesaje"]:
            if m.get("expeditor") == "Client" and q in norm(m.get("text", "")):
                ext = [f"{c['sosire']} -> {c['plecare']}" for c in state["cereri"] if c["client"] == idx]
                print(f"client {idx}: \"{m['text'][:90]}\"\n   extras: {', '.join(ext) or '(nimic)'}")
                found += 1
                break
    print(f"\n{found} clienti gasiti. Vezi tot chatul cu: python show_chat.py NUMAR")
    sys.exit()

i = int(sys.argv[1])
if i >= len(chats):
    sys.exit(f"Exista doar {len(chats)} chaturi (0-{len(chats) - 1}).")

chat = chats[i]
print(f"=== Chat {i}: {chat['chat_id']} ({len(chat['mesaje'])} mesaje) ===\n")
for m in chat["mesaje"]:
    when = re.search(r"\[(.*?)\]", m.get("metadate", ""))
    who = "CLIENT" if m.get("expeditor") == "Client" else "NOI   "
    print(f"[{when.group(1) if when else '?'}] {who}: {m.get('text', '')}")

try:
    cereri = [c for c in json.load(open("cereri.json", encoding="utf-8"))["cereri"] if c["client"] == i]
except FileNotFoundError:
    cereri = []
print("\n--- Ce a extras modelul ---")
if cereri:
    for c in cereri:
        print(f"  sosire {c['sosire']}  ->  plecare {c['plecare']}")
else:
    print("  (nicio cerere)")
print("\nFormatul orei in chat: [ora, luna/zi/an], adica 11/1/2026 = 1 noiembrie 2026.")