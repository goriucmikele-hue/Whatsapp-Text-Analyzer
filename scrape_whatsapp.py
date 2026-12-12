"""
Extrage conversatiile din WhatsApp Web intr-un JSON (o singura rulare).

Instalare (o data):
    pip install playwright
    playwright install chromium

Rulare:
    python scrape_whatsapp.py 3        # TEST: doar primele 3 chaturi
    python scrape_whatsapp.py          # toate chaturile

La prima rulare se deschide un browser: scanezi QR-ul din telefon.
Sesiunea ramane salvata in ./wa_profile, deci a doua oara nu mai scanezi.
Rezultatul se salveaza progresiv in whatsapp_chats.json (poti opri cu Ctrl+C
si ai ce s-a extras pana atunci). Chaturile deja extrase se sar la reluare.
"""
import json
import os
import random
import re
import sys
import time

from playwright.sync_api import sync_playwright

BIDI = re.compile("[\u202a-\u202e\u2066-\u2069]")
OUT = "whatsapp_chats.json"
PROFILE = "./wa_profile"
LIMIT = int(sys.argv[1]) if len(sys.argv) > 1 else None


BRAVE_CANDIDATES = [
    os.environ.get("BRAVE_PATH", ""),
    r"C:\Program Files\BraveSoftware\Brave-Browser\Application\brave.exe",
    r"C:\Program Files (x86)\BraveSoftware\Brave-Browser\Application\brave.exe",
    os.path.expandvars(r"%LOCALAPPDATA%\BraveSoftware\Brave-Browser\Application\brave.exe"),
    "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
    "/usr/bin/brave-browser",
    "/usr/bin/brave",
]


def find_brave():
    for path in BRAVE_CANDIDATES:
        if path and os.path.exists(path):
            return path
    return None


def pause(a=0.8, b=1.8):
    time.sleep(random.uniform(a, b))


# --- JS rulat in pagina -----------------------------------------------------

JS_VISIBLE_CHAT_TITLES = r"""
() => {
  const pane = document.querySelector('#pane-side');
  if (!pane) return [];
  const clean = t => t.replace(/[\u202a-\u202e\u2066-\u2069]/g, '').trim();
  const out = [];
  pane.querySelectorAll('[role="listitem"], [role="row"]').forEach(row => {
    // titlul chatului = DOAR primul span[title] din rand (restul = previzualizari)
    const s = row.querySelector('span[title]');
    if (!s) return;
    const t = clean(s.getAttribute('title') || '');
    if (t && !out.includes(t)) out.push(t);
  });
  return out;
}
"""

JS_CHAT_POINT = r"""
(title) => {
  const clean = t => t.replace(/[\u202a-\u202e\u2066-\u2069]/g, '').trim();
  const rows = document.querySelectorAll('#pane-side [role="listitem"], #pane-side [role="row"]');
  for (const row of rows) {
    const s = row.querySelector('span[title]');
    if (s && clean(s.getAttribute('title') || '') === title) {
      const r = row.getBoundingClientRect();
      return {x: r.left + r.width / 2, y: r.top + r.height / 2};
    }
  }
  return null;
}
"""

JS_COLLECT_MESSAGES = r"""
() => {
  const res = [];
  document.querySelectorAll('#main [data-pre-plain-text]').forEach(c => {
    const meta = c.getAttribute('data-pre-plain-text') || '';   // "[21:36, 11/1/2026] Autor: "
    const t = c.querySelector('span.selectable-text');
    const text = ((t ? t.innerText : c.innerText) || '').trim();
    const m = meta.match(/^\[(.*?)\]\s*(.*?):\s*$/);
    res.push({autor: m ? m[2] : '', metadate: meta.trim(), text: text});
  });
  return res;
}
"""

JS_SCROLL_CONV_TOP = """
() => {
  const first = document.querySelector('#main [data-pre-plain-text]');
  if (!first) return false;
  let el = first.parentElement;
  while (el && el.scrollHeight <= el.clientHeight + 5) el = el.parentElement;
  if (!el) return false;
  el.scrollTop = 0;
  return true;
}
"""

JS_SCROLL_LIST = """
(step) => {
  const pane = document.querySelector('#pane-side');
  const before = pane.scrollTop;
  pane.scrollTop = before + step;
  return {before, after: pane.scrollTop};
}
"""


def scrape_open_conversation(page):
    """Deruleaza conversatia deschisa pana sus si aduna toate mesajele."""
    seen = {}
    stable = 0
    last_count = -1
    for _ in range(400):  # plafon de siguranta
        for m in page.evaluate(JS_COLLECT_MESSAGES):
            seen[(m["metadate"], m["text"], m["autor"])] = m
        page.evaluate(JS_SCROLL_CONV_TOP)
        pause(0.9, 1.6)
        if len(seen) == last_count:
            stable += 1
            if stable >= 3:
                break
        else:
            stable = 0
            last_count = len(seen)
    return list(seen.values())


def main():
    data = []
    if os.path.exists(OUT):
        data = json.load(open(OUT, encoding="utf-8"))
    done = {d["chat_id"] for d in data}

    with sync_playwright() as p:
        brave = find_brave()
        if brave:
            print(f"Folosesc Brave: {brave}")
        else:
            print("Nu am gasit Brave, folosesc Chromium-ul din Playwright.")
        ctx = p.chromium.launch_persistent_context(
            PROFILE, headless=False, executable_path=brave
        )
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        page.goto("https://web.whatsapp.com")
        print("Astept incarcarea listei de chaturi (scaneaza QR daca e cazul)...")
        page.wait_for_selector("#pane-side", timeout=300_000)
        pause(3, 5)

        new_count = 0
        idle_scrolls = 0
        page.evaluate(JS_SCROLL_LIST, -10_000_000)  # la inceputul listei
        pause()

        while True:
            titles = page.evaluate(JS_VISIBLE_CHAT_TITLES)
            todo = [t for t in titles if t not in done]

            for title in todo:
                if LIMIT and new_count >= LIMIT:
                    break
                try:
                    pt = page.evaluate(JS_CHAT_POINT, title)
                    if not pt:
                        raise RuntimeError("chatul nu mai e vizibil in lista")
                    page.mouse.click(pt["x"], pt["y"])
                    page.wait_for_selector("#main", timeout=15_000)
                    pause(1.5, 2.5)
                    msgs = scrape_open_conversation(page)
                    for m in msgs:
                        autor = BIDI.sub("", m["autor"]).strip()
                        m["expeditor"] = "Client" if autor == title else "Eu"
                    data.append({"chat_id": title, "mesaje": msgs})
                    done.add(title)
                    new_count += 1
                    json.dump(data, open(OUT, "w", encoding="utf-8"),
                              ensure_ascii=False, indent=2)
                    print(f"[{len(done)}] {title}: {len(msgs)} mesaje")
                    pause(2, 4)  # pauza intre chaturi, ca sa nu para bot
                except Exception as e:
                    print(f"  ! eroare la '{title}': {e} (trec mai departe)")
                    done.add(title)

            if LIMIT and new_count >= LIMIT:
                break

            # urmatoarea "pagina" din lista
            pos = page.evaluate(JS_SCROLL_LIST, 500)
            pause(1.0, 1.8)
            if pos["after"] == pos["before"] and not todo:
                idle_scrolls += 1
                if idle_scrolls >= 3:
                    break  # am ajuns la capatul listei
            else:
                idle_scrolls = 0

        ctx.close()
    print(f"Gata. {len(data)} chaturi in {OUT}")


if __name__ == "__main__":
    main()