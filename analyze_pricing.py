"""
Pasul 3: din cereri.json (doar datele cerute) face:
  - un CONTOR de cereri pe fiecare weekend si sarbatoare
  - compararea cu preturile tale din rezervari.csv
  - recomandari de pret + calendar pentru anul urmator
-> raport_preturi.xlsx

    pip install pandas openpyxl python-dateutil
    python analyze_pricing.py

Foile din Excel:
  1. Calendar cereri         - pe luna: weekendurile (cam cand pica) si sarbatorile, cu media pe an
  2. Cereri pe weekend       - cati clienti diferiti au cerut fiecare weekend / sarbatoare
  3. Analiza pe perioade     - pentru fiecare rezervare a ta: pret dat | cereri | pret recomandat | comentariu
  4. Recomandari pe tip      - regula de pret pe tip de zi (weekend pe sezon, Revelion, Craciun etc.)
  5. Calendar <AN>           - pret recomandat pentru fiecare weekend/sarbatoare din anul tinta
  6. Cerere pe noapte        - cate cereri distincte a avut fiecare noapte
  7. Rezumat
"""
import json
import unicodedata
from datetime import date, timedelta

import pandas as pd
from dateutil.easter import EASTER_ORTHODOX, easter
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo

CERERI_IN = "cereri.json"
REZ_IN = "rezervari.csv"
OUT = "raport_preturi.xlsx"

BASE_PRICE = 1600      # lei/noapte, folosit doar cand un tip de zi nu are date
MIN_PRICE = 1200       # nu recomand sub acest pret / noapte
TARGET_YEAR = 2027     # anul pentru care se genereaza calendarul
ROUND_TO = 50

MONTHS_RO = [
    "", "Ianuarie", "Februarie", "Martie", "Aprilie", "Mai", "Iunie",
    "Iulie", "August", "Septembrie", "Octombrie", "Noiembrie", "Decembrie",
]

# (index minim de cerere, ajustare in lei / noapte, nivel). Index = cererea perioadei / cererea
# medie a unui weekend sau a unei sarbatori. Se aplica prima linie care se potriveste. AJUSTEAZA-le.
DELTAS = [
    (3.0, +400, "FOARTE MARE"),
    (2.0, +300, "MARE"),
    (1.5, +200, "PESTE MEDIE"),
    (1.0, +100, "USOR PESTE MEDIE"),
    (0.5, 0, "NORMALA"),
    (0.25, -100, "MICA"),
    (0.0, -200, "FOARTE MICA"),
]


# ---------------------------------------------------------------- tipuri de zi
def day_type(d: date) -> str:
    """Eticheta pentru noaptea de pe data d (noaptea d -> d+1)."""
    md = (d.month, d.day)
    if md >= (12, 30) or md <= (1, 2):
        return "Revelion (30 dec - 2 ian)"
    if (12, 24) <= md <= (12, 26):          # nopti 24, 25, 26 -> plecare 27
        return "Craciun (24-26 dec)"
    if (1, 3) <= md <= (1, 8):
        return "Sarbatori ianuarie (3-8 ian)"
    if md == (1, 24):
        return "Mica Unire"
    pascal = easter(d.year, EASTER_ORTHODOX)
    if pascal - timedelta(days=2) <= d <= pascal:   # vineri, sambata, duminica -> plecare luni
        return "Paste ortodox"
    rusalii = pascal + timedelta(days=49)
    if rusalii - timedelta(days=2) <= d <= rusalii:
        return "Rusalii"
    if (4, 30) <= md <= (5, 2):
        return "1 Mai"
    if (8, 14) <= md <= (8, 15):            # nopti 14, 15 -> plecare 16
        return "15 August"
    if (11, 29) <= md <= (12, 1):
        return "1 Decembrie"
    # alte sarbatori/evenimente (ex: 27 si 31 august pentru Moldova, Valentine's) le poti adauga aici

    season = {12: "iarna", 1: "iarna", 2: "iarna", 3: "primavara", 4: "primavara",
              5: "primavara", 6: "vara", 7: "vara", 8: "vara"}.get(d.month, "toamna")
    kind = "weekend (vi-sa)" if d.weekday() in (4, 5) else "in saptamana"
    return f"{season} - {kind}"


def is_event(t: str) -> bool:
    return not (t.endswith("weekend (vi-sa)") or t.endswith("in saptamana"))


def is_rentable(t: str) -> bool:
    """Weekend sau sarbatoare. In saptamana (fara sarbatoare) nu se da, deci e ignorat."""
    return not t.endswith("in saptamana")


def period_key(d: date):
    """Perioada careia ii apartine noaptea d: o sarbatoare (pe an) sau un weekend (dupa vineri)."""
    t = day_type(d)
    if is_event(t):
        y = d.year - 1 if (t.startswith("Revelion") and d.month == 1) else d.year
        return (t, y)
    if t.endswith("weekend (vi-sa)"):
        return ("weekend", d if d.weekday() == 4 else d - timedelta(days=1))
    return None


def reservation_type(nights):
    labels = [day_type(n) for n in nights]
    events = [l for l in labels if is_event(l)]
    if events:
        return max(set(events), key=events.count)
    wk = [l for l in labels if l.endswith("weekend (vi-sa)")]
    pool = wk or labels
    return max(set(pool), key=pool.count)


def tier(index: float):
    for threshold, delta, label in DELTAS:
        if index >= threshold:
            return delta, label
    return DELTAS[-1][1], DELTAS[-1][2]


def round_price(x: float) -> int:
    return int(round(x / ROUND_TO) * ROUND_TO)


def fmt_period(a: date, p: date) -> str:
    ml = ["", "ian", "feb", "mar", "apr", "mai", "iun", "iul", "aug", "sep", "oct", "noi", "dec"]
    if a.month == p.month:
        return f"{a.day}-{p.day} {ml[a.month]} {a.year}"
    if a.year == p.year:
        return f"{a.day} {ml[a.month]} - {p.day} {ml[p.month]} {a.year}"
    return f"{a.day} {ml[a.month]} {a.year} - {p.day} {ml[p.month]} {p.year}"


MONTHS_SHORT = ["", "ian", "feb", "mar", "apr", "mai", "iun", "iul", "aug", "sep", "oct", "noi", "dec"]
LEVEL_COLORS = {
    "Cerere Scăzută": "E2F0D9",
    "Cerere Moderată": "FFF2CC",
    "Cerere Ridicată": "FCE4D6",
    "Supracerere Extremă": "F4CCCC",
}


def calendar_demand(count: int, holiday: bool):
    # nivelul de cerere + recomandarea, dupa numarul de clienti diferiti (toti anii adunati)
    if holiday:
        if count >= 5:
            return "Supracerere Extremă", "+400 LEI (Vârf de sezon / sărbătoare)"
        if count >= 3:
            return "Cerere Ridicată", "+300 LEI (Pachet sărbătoare)"
        if count >= 1:
            return "Cerere Moderată", "+200 LEI"
        return "Cerere Scăzută", "Preț Bază / Standard"
    if count >= 4:
        return "Cerere Ridicată", "+200 LEI"
    if count >= 2:
        return "Cerere Moderată", "+100 LEI"
    return "Cerere Scăzută", "Preț Bază / Standard"


def fmt_range(a: date, p: date) -> str:
    # sosire-plecare:  6-8 noi   /   30 oct - 1 noi   /   30 dec - 3 ian
    if a.month == p.month:
        return f"{a.day}-{p.day} {MONTHS_SHORT[a.month]}"
    return f"{a.day} {MONTHS_SHORT[a.month]} - {p.day} {MONTHS_SHORT[p.month]}"


def write_guide_sheet(workbook, summary: pd.DataFrame):
    ws = workbook.create_sheet("Ghid", 0)
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:C1")
    title = ws["A1"]
    title.value = "GHID RAPID - RAPORTUL PREȚURILOR"
    title.font = Font(name="Aptos Display", size=16, bold=True, color="FFFFFF")
    title.fill = PatternFill("solid", fgColor="17365D")
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 34

    values = dict(zip(summary["indicator"], summary["valoare"]))
    highlights = [
        ("Perioada analizată", values["Perioada acoperita de mesaje"]),
        ("Clienți care au cerut cazare", values["Clienti cu cel putin o cerere"]),
        ("Perioade cerute în total", values["Cereri totale (perioade distincte)"]),
    ]
    for row, (label, value) in enumerate(highlights, 2):
        ws.cell(row, 1, label).font = Font(bold=True, color="17365D")
        ws.cell(row, 1).fill = PatternFill("solid", fgColor="D9EAF7")
        ws.cell(row, 2, value)
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
        for cell in ws[row]:
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        ws.row_dimensions[row].height = 24

    ws.merge_cells("A6:C6")
    section = ws["A6"]
    section.value = "CE FOAIE SĂ DESCHID?"
    section.font = Font(bold=True, color="FFFFFF", size=12)
    section.fill = PatternFill("solid", fgColor="305496")
    section.alignment = Alignment(vertical="center")
    ws.row_dimensions[6].height = 25

    headers = ["Ce vrei să afli", "Deschide foaia", "Pe scurt"]
    for column, heading in enumerate(headers, 1):
        cell = ws.cell(7, column, heading)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[7].height = 28

    guidance = [
        ("Ce preț să cer pe viitor?", "Recomandari pe tip",
         "Preț recomandat pe noapte, în funcție de sezon sau sărbătoare."),
        (f"Ce preț se potrivește unei date din {TARGET_YEAR}?", f"Calendar {TARGET_YEAR}",
         "Caută data și vezi prețul recomandat pentru noaptea respectivă."),
        ("Care perioade sunt cele mai căutate?", "Calendar cereri",
         "Arată cererea medie și recomandarea pentru weekenduri și sărbători."),
        ("De ce s-a recomandat acest preț?", "Analiza pe perioade",
         "Compară rezervările trecute cu cererea și explică recomandarea."),
        ("Care este situația generală?", "Rezumat",
         "Perioada analizată, numărul de cereri și rezervările analizate."),
    ]
    for row, values_row in enumerate(guidance, 8):
        for column, value in enumerate(values_row, 1):
            cell = ws.cell(row, column, value)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if row % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="F2F6FC")
        ws.row_dimensions[row].height = 38

    ws.merge_cells("A15:C15")
    note = ws["A15"]
    note.value = ("Prețurile sunt recomandări orientative. Pentru o decizie rapidă, începe cu "
                  f"„Calendar {TARGET_YEAR}” sau „Recomandari pe tip”.")
    note.font = Font(italic=True, color="595959")
    note.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[15].height = 32
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 72


def style_report_sheets(workbook):
    for sheet_index, ws in enumerate(workbook.worksheets, 1):
        if ws.title in {"Ghid", "Calendar cereri"}:
            continue
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "A2"
        ws.sheet_view.zoomScale = 90
        ws.sheet_properties.tabColor = "4472C4"
        ws.auto_filter.ref = ws.dimensions
        ws.row_dimensions[1].height = 32
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = "1:1"

        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="17365D")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for column_cells in ws.columns:
            header = str(column_cells[0].value or "")
            normalized_header = header.casefold()
            values = [str(cell.value) for cell in column_cells if cell.value is not None]
            width = min(42, max(12, max((len(value) for value in values), default=0) + 2))
            if "comentariu" in normalized_header:
                width = 58
            elif "sursa" in normalized_header:
                width = 42
            elif normalized_header in {"perioada", "tip_zi", "status"}:
                width = 32
            letter = column_cells[0].column_letter
            ws.column_dimensions[letter].width = width

            for cell in column_cells[1:]:
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                if normalized_header in {"noapte", "sosire", "plecare"}:
                    cell.number_format = "dd.mm.yyyy"
                elif normalized_header.startswith("pret") or "pret_recomandat" in normalized_header:
                    cell.number_format = '#,##0 "lei"'
                elif "index" in normalized_header or "medii" in normalized_header:
                    cell.number_format = "0.00"

        if ws.max_row > 1 and ws.max_column > 0:
            table = Table(displayName=f"RaportTable{sheet_index}", ref=ws.dimensions)
            table.tableStyleInfo = TableStyleInfo(
                name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False,
                showRowStripes=True, showColumnStripes=False)
            ws.add_table(table)


def nth_friday(year: int, month: int, n: int):
    d = date(year, month, 1)
    d += timedelta(days=(4 - d.weekday()) % 7)
    d += timedelta(weeks=n - 1)
    return d if d.month == month else None


def weekend_key(night: date):
    # noaptea de vineri sau sambata -> (anul, luna, al catelea weekend), dupa data vinerii
    friday = night - timedelta(days=night.weekday() - 4)
    return (friday.year, friday.month, (friday.day - 1) // 7 + 1)


def special_event_windows(year: int):
    pascal = easter(year, EASTER_ORTHODOX)
    events = [
        ("Vacanța de iarnă / Bobotează", date(year, 1, 5), date(year, 1, 8)),
        ("Mica Unire", date(year, 1, 24), date(year, 1, 25)),
        ("Valentine's Day", date(year, 2, 14), date(year, 2, 15)),
        ("Dragobete", date(year, 2, 24), date(year, 2, 25)),
        ("Paște ortodox", pascal - timedelta(days=2), pascal + timedelta(days=1)),
        ("1 Mai", date(year, 5, 1), date(year, 5, 3)),
        ("Rusalii", pascal + timedelta(days=49), pascal + timedelta(days=51)),
        ("Sfânta Maria", date(year, 8, 14), date(year, 8, 16)),
        ("Halloween", date(year, 10, 31), date(year, 11, 2)),
        ("Sfântul Andrei", date(year, 11, 30), date(year, 12, 1)),
        ("Ziua Națională", date(year, 12, 1), date(year, 12, 2)),
        ("Moș Nicolae", date(year, 12, 5), date(year, 12, 7)),
        ("Crăciun", date(year, 12, 24), date(year, 12, 27)),
        ("Revelion", date(year, 12, 30), date(year + 1, 1, 3)),
    ]
    if year == 2026:
        events.append((
            "Vacanța de schi - Suceava",
            date(2026, 2, 23),
            date(2026, 3, 2),
        ))
    return events


def overlaps(start: date, end: date, period_start: date, period_end: date) -> bool:
    return start < period_end and period_start < end


def normalized_text(value: str) -> str:
    decomposed = unicodedata.normalize("NFKD", value.casefold())
    return "".join(char for char in decomposed if not unicodedata.combining(char))


# sarbatori mari: nopțile lor se numara DOAR la sarbatoare, nu si la weekend (altfel Revelionul ar umfla "Primul weekend din ianuarie")
MAJOR_EVENTS = {"Crăciun", "Revelion", "Paște ortodox", "Rusalii", "1 Mai", "Sfânta Maria",
                "Vacanța de iarnă / Bobotează"}
# sarbatori a caror data se schimba de la an la an -> se afiseaza cu anul urmator
DATED_EVENTS = {"Paște ortodox", "Rusalii", "Vacanța de schi - Suceava"}


def fmt_avg(x: float):
    return int(x) if float(x).is_integer() else round(x, 1)


def write_calendar_sheet(workbook, requests, reservation_data: pd.DataFrame,
                         data_start: date, data_end: date, obs_hi: date):
    ws = workbook.create_sheet("Calendar cereri", 0)
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A3"
    ws.merge_cells("A1:G1")
    ws["A1"] = "CALENDARUL CERERILOR (MEDIA PE AN)"
    ws["A1"].font = Font(name="Aptos Display", size=16, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="17365D")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32

    headers = ["Perioadă / eveniment", "Cereri (medie/an)", "Ani cu date", "Rezervat (ani)",
               "Blocat (ani)", "Nivel cerere", "Recomandare preț"]
    for column, heading in enumerate(headers, 1):
        cell = ws.cell(2, column, heading)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 32

    reqs = [(date.fromisoformat(r["sosire"]), date.fromisoformat(r["plecare"]), r["client"])
            for r in requests]
    reservations = []
    for reservation_id, row in enumerate(reservation_data.to_dict("records")):
        reservations.append({"id": reservation_id, **row,
                             "start": row["sosire"].date(), "end": row["plecare"].date()})

    years = {a.year for a, _, _ in reqs} | {r["start"].year for r in reservations} \
        | {data_start.year, obs_hi.year}
    lo_year, hi_year = min(years), max(years)

    major_windows = [(s, e) for y in range(lo_year - 1, hi_year + 2)
                     for label, s, e in special_event_windows(y) if label in MAJOR_EVENTS]

    def in_major(night: date) -> bool:
        return any(s <= night < e for s, e in major_windows)

    def in_window(start: date, end: date) -> bool:
        return end > data_start and start < obs_hi      # perioada observata de mesaje

    # ---- weekenduri: clienti / rezervari / blocari pe (an, luna, al catelea weekend)
    weekend_clients, weekend_bookings, weekend_blocked = {}, {}, {}
    for arrival, departure, client in reqs:
        night = arrival
        while night < departure:
            if night.weekday() in (4, 5) and not in_major(night):
                weekend_clients.setdefault(weekend_key(night), set()).add(client)
            night += timedelta(days=1)
    for res in reservations:
        bucket = {"rezervare": weekend_bookings, "blocat": weekend_blocked}.get(res["tip"])
        if bucket is None:
            continue
        night = res["start"]
        while night < res["end"]:
            if night.weekday() in (4, 5) and not in_major(night):
                bucket.setdefault(weekend_key(night), set()).add(res["id"])
            night += timedelta(days=1)

    ordinal = ["", "Primul", "Al doilea", "Al treilea", "Al patrulea", "Al cincilea"]
    rows_by_month = {m: [] for m in range(1, 13)}

    for month in range(1, 13):
        for n in range(1, 6):
            entries = []                      # un element pe an: (clienti, rezervat?, blocat?)
            for year in range(lo_year, hi_year + 1):
                friday = nth_friday(year, month, n)
                if friday is None:
                    continue
                if in_major(friday) and in_major(friday + timedelta(days=1)):
                    continue                  # tot weekendul e sarbatoare mare
                key = (year, month, n)
                c = weekend_clients.get(key, set())
                b = weekend_bookings.get(key, set())
                k = weekend_blocked.get(key, set())
                active = bool(c or b or k)
                if not active and (friday >= data_end or not in_window(friday, friday + timedelta(days=2))):
                    continue                  # nu stim nimic despre acest weekend
                entries.append((len(c), bool(b), bool(k)))
            if not entries:
                continue
            first_day = min((n - 1) * 7 + 3, 29)         # "cam cand pica": vinerea tipica
            rows_by_month[month].append({
                "day": (n - 1) * 7 + 4,
                "label": f"{ordinal[n]} weekend (≈ {first_day}-{first_day + 2})",
                "avg": sum(e[0] for e in entries) / len(entries), "years": len(entries),
                "booked": sum(e[1] for e in entries), "blocked": sum(e[2] for e in entries),
                "holiday": False})

    # ---- sarbatori / evenimente
    events = {}

    def event_year(label, start, end):
        entry = events.setdefault(label, {"years": {}})
        slot = entry["years"].get(start.year)
        if slot is None:
            slot = entry["years"][start.year] = {"start": start, "end": end, "clients": set(),
                                                 "bookings": set(), "blocked": set()}
        else:
            slot["start"], slot["end"] = min(slot["start"], start), max(slot["end"], end)
        return slot

    def fill_slot(slot, start, end):
        for arrival, departure, client in reqs:
            if overlaps(arrival, departure, start, end):
                slot["clients"].add(client)
        for res in reservations:
            if overlaps(res["start"], res["end"], start, end):
                if res["tip"] == "rezervare":
                    slot["bookings"].add(res["id"])
                elif res["tip"] == "blocat":
                    slot["blocked"].add(res["id"])

    for year in range(lo_year - 1, hi_year + 2):
        for label, start, end in special_event_windows(year):
            fill_slot(event_year(label, start, end), start, end)

    variable_events = {
        "vacanta de schi": "Vacanța de schi",
        "saptamana verde": "Săptămâna verde",
        "scoala verde": "Săptămâna verde",
        "scoala altfel": "Școala altfel",
    }
    for res in reservations:
        notes = normalized_text(str(res.get("observatii") or ""))
        for keyword, label in variable_events.items():
            if keyword in notes:
                fill_slot(event_year(label, res["start"], res["end"]), res["start"], res["end"])

    variable_labels = set(variable_events.values())
    for label, entry in events.items():
        used = []
        for year in sorted(entry["years"]):
            e = entry["years"][year]
            active = bool(e["clients"] or e["bookings"] or e["blocked"])
            if not active and (e["start"] >= data_end or not in_window(e["start"], e["end"])):
                continue
            used.append(e)
        if not used:
            continue
        if label in DATED_EVENTS:             # data variaza: o aratam pe cea urmatoare
            ahead = [entry["years"][y] for y in sorted(entry["years"])
                     if entry["years"][y]["start"] >= data_end]
            shown = ahead[0] if ahead else entry["years"][max(entry["years"])]
            title = f"{label} ({shown['start'].year}: {fmt_range(shown['start'], shown['end'])})"
        elif label in variable_labels:
            shown = used[-1]
            title = f"{label} (variază)"
        else:
            shown = used[-1]
            title = f"{label} ({fmt_range(shown['start'], shown['end'])})"
        rows_by_month[shown["start"].month].append({
            "day": shown["start"].day, "label": title,
            "avg": sum(len(e["clients"]) for e in used) / len(used), "years": len(used),
            "booked": sum(bool(e["bookings"]) for e in used),
            "blocked": sum(bool(e["blocked"]) for e in used), "holiday": True})

    # ---- scriere, cronologic in fiecare luna
    row_num = 3
    for month in range(1, 13):
        rows = sorted(rows_by_month[month], key=lambda r: (r["day"], r["label"]))
        if not rows:
            continue
        ws.merge_cells(start_row=row_num, start_column=1, end_row=row_num, end_column=7)
        month_cell = ws.cell(row_num, 1, MONTHS_RO[month].upper())
        month_cell.font = Font(bold=True, color="FFFFFF", size=12)
        month_cell.fill = PatternFill("solid", fgColor="305496")
        month_cell.alignment = Alignment(vertical="center")
        ws.row_dimensions[row_num].height = 23
        row_num += 1

        for r in rows:
            level, price = calendar_demand(r["avg"], r["holiday"])
            values = [r["label"], fmt_avg(r["avg"]), r["years"], r["booked"], r["blocked"],
                      level, price]
            for column, value in enumerate(values, 1):
                cell = ws.cell(row_num, column, value)
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                cell.border = Border(bottom=Side(style="hair", color="D9E2F3"))
            for column in (2, 3, 4, 5):
                ws.cell(row_num, column).alignment = Alignment(horizontal="center", vertical="center")
            if r["holiday"]:
                ws.cell(row_num, 1).font = Font(bold=True)
            ws.cell(row_num, 6).fill = PatternFill("solid", fgColor=LEVEL_COLORS[level])
            ws.row_dimensions[row_num].height = 26
            row_num += 1

    row_num += 1
    ws.merge_cells(start_row=row_num, start_column=1, end_row=row_num, end_column=7)
    note = ws.cell(row_num, 1,
                   "Cereri = clienți diferiți, în medie pe an (ex: 3 în 2025 și 5 în 2026 = 4). "
                   "Weekendurile normale: „≈” arată cam când pică (data exactă se schimbă de la an la an). "
                   "Nopțile din sărbătorile mari (Revelion, Crăciun, Paște, Rusalii, 1 Mai, Sfânta Maria, "
                   "Bobotează) se numără doar la sărbătoare, nu și la weekend. "
                   "Perioadele din viitor fără nicio cerere nu intră în medie. "
                   "„Rezervat/Blocat (ani)” = în câți ani ai avut rezervare/blocare.")
    note.font = Font(italic=True, color="595959")
    note.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[row_num].height = 64

    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 12
    ws.column_dimensions["F"].width = 24
    ws.column_dimensions["G"].width = 40


# ---------------------------------------------------------------- cereri
def load_demand():
    data = json.load(open(CERERI_IN, encoding="utf-8"))
    rows = []
    for c in data["cereri"]:
        a, p = date.fromisoformat(c["sosire"]), date.fromisoformat(c["plecare"])
        d = a
        while d < p:
            rows.append({"noapte": d, "client": c["client"]})
            d += timedelta(days=1)
    return (pd.DataFrame(rows), date.fromisoformat(data["de_la"]),
            date.fromisoformat(data["pana_la"]), data)


def main():
    nights, data_start, data_end, data = load_demand()
    if nights.empty:
        print("Nu exista cereri in cereri.json.")
        return

    # un client care a intrebat de aceeasi noapte de mai multe ori se numara o singura data
    per = nights.drop_duplicates(["noapte", "client"])
    daily = per.groupby("noapte")["client"].nunique().rename("cereri")

    # nopti cu date COMPLETE = intre primul si ultimul mesaj (viitorul inca nu s-a "completat")
    full_range = pd.date_range(data_start, data_end - timedelta(days=1)).date
    hist = daily.reindex(full_range, fill_value=0).rename_axis("noapte").reset_index()
    hist["tip_zi"] = hist["noapte"].map(day_type)
    hist["zi_saptamana"] = hist["noapte"].map(lambda d: d.strftime("%a"))
    cer = dict(zip(hist["noapte"], hist["cereri"]))

    baseline = hist.loc[hist["tip_zi"].map(is_rentable), "cereri"].mean() or 1e-9

    # ------------------------------------------------ 1. COUNTER pe weekend / sarbatoare
    lo = min(data_start, per["noapte"].min()) - timedelta(days=10)
    hi = max(data_end, per["noapte"].max()) + timedelta(days=10)
    periods = {}
    for i in range((hi - lo).days + 1):
        n = lo + timedelta(days=i)
        k = period_key(n)
        if k:
            periods.setdefault(k, {"nights": [], "clients": set()})["nights"].append(n)
    for r in per.itertuples():
        k = period_key(r.noapte)
        if k:
            periods[k]["clients"].add(r.client)

    prow = []
    for (kind, ref), v in periods.items():
        first, last = min(v["nights"]), max(v["nights"])
        a, p = first, last + timedelta(days=1)       # exact noptile care apartin perioadei
        tip = day_type(first) if kind == "weekend" else kind
        if last < data_start:
            continue       # inainte de primul mesaj: nu avem date
        status = "complet" if last < data_end else "in curs (mai pot veni cereri)"
        prow.append({"perioada": fmt_period(a, p), "sosire": a, "plecare": p, "tip": tip, "cereri": len(v["clients"]),
                     "status": status})
    pcount = pd.DataFrame(prow).sort_values("sosire")
    complete = pcount[pcount["status"] == "complet"]
    pbase = complete["cereri"].mean() if len(complete) else pcount["cereri"].mean()
    pbase = pbase or 1e-9
    pcount["index_fata_de_medie"] = (pcount["cereri"] / pbase).round(2)
    pcount["nivel_cerere"] = pcount["index_fata_de_medie"].map(lambda x: tier(x)[1])
    pcount["ajustare_sugerata_lei_noapte"] = pcount["index_fata_de_medie"].map(lambda x: tier(x)[0])

    # ------------------------------------------------ 2. analiza pe perioade (rezervarile tale)
    rez = pd.read_csv(REZ_IN, parse_dates=["sosire", "plecare"])
    rez["de_confirmat"] = rez["de_confirmat"].fillna("")
    out_rows = []
    for r in rez.to_dict("records"):
        a, p = r["sosire"].date(), r["plecare"].date()
        ns = [a + timedelta(days=i) for i in range((p - a).days)]
        inside = [n for n in ns if data_start <= n < data_end]
        complet = len(inside) == len(ns)
        booked = r["tip"] == "rezervare"
        tip_zi = reservation_type(ns)
        pret_noapte = r["pret_total"] / len(ns) if booked and pd.notna(r["pret_total"]) else None

        if inside:
            dem = [max(cer.get(n, 0), 1 if booked else 0) for n in inside]
            cereri_med, cereri_max = sum(dem) / len(dem), max(dem)
            index = cereri_med / baseline
        else:
            cereri_med = cereri_max = index = None

        delta = rec = None
        if booked and pret_noapte is not None:
            if complet and index is not None:
                delta = tier(index)[0]
                rec = max(MIN_PRICE, round_price(pret_noapte + delta))
            else:
                rec = round_price(pret_noapte)   # date incomplete: nu schimb pretul

        if not booked:
            com = (f"Blocat personal, dar {int(cereri_max)} cereri/noapte (max) -> cerere pierduta."
                   if cereri_max and cereri_max >= 3 else "Blocat personal.")
        elif index is None:
            com = "Fara date de cerere pentru aceste nopti (inainte de primul mesaj)."
        elif not complet:
            com = "Cererea pentru aceasta perioada e inca incompleta -> pretul ramane."
        elif delta >= 300:
            com = f"Cerere foarte mare ({cereri_med:.1f}/noapte, index {index:.1f}) -> ai dat prea putin."
        elif delta > 0:
            com = f"Cerere peste medie ({cereri_med:.1f}/noapte) -> poti creste."
        elif delta == 0:
            com = f"Cerere normala ({cereri_med:.1f}/noapte) -> pretul e ok."
        else:
            com = f"Cerere mica ({cereri_med:.1f}/noapte) -> scade ca sa umpli."

        out_rows.append({
            "perioada": fmt_period(a, p), "sosire": a, "tip_zi": tip_zi, "tip": r["tip"], "nopti": len(ns),
            "pret_total_dat": r["pret_total"], "pret_dat_pe_noapte": None if pret_noapte is None else round(pret_noapte),
            "cereri_medii_pe_noapte": None if cereri_med is None else round(cereri_med, 2),
            "cereri_max": cereri_max,
            "index_cerere": None if index is None else round(index, 2),
            "ajustare_lei_noapte": delta, "pret_recomandat_noapte": rec,
            "pret_recomandat_sejur": None if rec is None else rec * len(ns),
            "comentariu": com, "de_confirmat": r["de_confirmat"], "_complet": complet,
        })
    per_period = pd.DataFrame(out_rows).sort_values("sosire")

    # ------------------------------------------------ 3. recomandari pe tip (regula pentru viitor)
    booked_df = per_period[(per_period["tip"] == "rezervare") & per_period["pret_dat_pe_noapte"].notna()]
    seg_rows, seg_price = [], {}
    for t, g in booked_df.groupby("tip_zi"):
        g = g.sort_values("sosire")
        done = g[g["_complet"] & g["pret_recomandat_noapte"].notna() & g["ajustare_lei_noapte"].notna()]
        latest_price = float(g.iloc[-1]["pret_dat_pe_noapte"])
        if len(done):
            rec = float(done.iloc[-1]["pret_recomandat_noapte"]) if is_event(t) \
                else float(done["pret_recomandat_noapte"].mean())
            sursa = "ultima aparitie completa" if is_event(t) else f"media a {len(done)} perioade"
        else:
            rec, sursa = latest_price, "doar date incomplete (pretul curent)"
        if is_event(t) and latest_price > rec:
            rec, sursa = latest_price, sursa + "; pastrez pretul deja dat in sezonul urmator"
        rec = max(MIN_PRICE, round_price(rec))
        seg_price[t] = (rec, sursa)
        seg_rows.append({
            "tip_zi": t, "rezervari": len(g),
            "pret_dat_mediu_pe_noapte": round(g["pret_dat_pe_noapte"].mean()),
            "ultimul_pret_dat": round(latest_price),
            "cereri_medii_pe_noapte": round(done["cereri_medii_pe_noapte"].mean(), 2) if len(done) else None,
            "index_cerere_mediu": round(done["index_cerere"].mean(), 2) if len(done) else None,
            "pret_recomandat_pe_noapte": rec,
            "pret_recomandat_weekend_2_nopti": rec * 2, "sursa": sursa,
        })
    segs = pd.DataFrame(seg_rows).sort_values("pret_recomandat_pe_noapte", ascending=False)

    # ------------------------------------------------ 4. calendar anul tinta: doar weekenduri si sarbatori
    cal, d = [], date(TARGET_YEAR, 1, 1)
    while d.year == TARGET_YEAR:
        t = day_type(d)
        if d.weekday() in (4, 5) or is_event(t):
            price, src = seg_price[t] if t in seg_price else (BASE_PRICE, "fara date -> pret de baza")
            cal.append({"noapte": d, "zi": d.strftime("%a"), "tip_zi": t,
                        "pret_recomandat_noapte": price, "sursa": src})
        d += timedelta(days=1)
    cal = pd.DataFrame(cal)

    summary = pd.DataFrame({
        "indicator": ["Perioada acoperita de mesaje", "Clienti cu cel putin o cerere",
                      "Cereri totale (perioade distincte)",
                      "Cerere medie / noapte de weekend sau sarbatoare (baza indexului)",
                      "Cerere medie / weekend sau sarbatoare (baza counterului)",
                      "Rezervari analizate", "Rezervari cu 'de confirmat'"],
        "valoare": [f"{data_start} - {data_end}", nights["client"].nunique(), len(data["cereri"]),
                    round(baseline, 2), round(pbase, 2), len(booked_df),
                    int((rez["de_confirmat"] != "").sum())],
    })

    obs_hi = max(date.fromisoformat(c["plecare"]) for c in data["cereri"])
    with pd.ExcelWriter(OUT, engine="openpyxl") as xw:
        write_calendar_sheet(xw.book, data["cereri"], rez, data_start, data_end, obs_hi)
        pcount.drop(columns=["sosire", "plecare"]).to_excel(xw, sheet_name="Cereri pe weekend", index=False)
        per_period.drop(columns=["_complet", "sosire"]).to_excel(xw, sheet_name="Analiza pe perioade", index=False)
        segs.to_excel(xw, sheet_name="Recomandari pe tip", index=False)
        cal.to_excel(xw, sheet_name=f"Calendar {TARGET_YEAR}", index=False)
        hist.sort_values("cereri", ascending=False).to_excel(xw, sheet_name="Cerere pe noapte", index=False)
        summary.to_excel(xw, sheet_name="Rezumat", index=False)
        write_guide_sheet(xw.book, summary)
        style_report_sheets(xw.book)

    pd.set_option("display.width", 200)
    print(summary.to_string(index=False))
    print("\nTop perioade dupa numarul de cereri:")
    print(pcount.sort_values("cereri", ascending=False)[["perioada", "tip", "cereri", "nivel_cerere", "status"]]
          .head(12).to_string(index=False))
    print(f"\nRaport salvat in {OUT}")


if __name__ == "__main__":
    main()