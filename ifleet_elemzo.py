#!/usr/bin/env python3
"""
iFleet munkaidő elemző
======================
Használat:
    python ifleet_elemzo.py                    # aktuális mappa összes xlsx-e
    python ifleet_elemzo.py ./adatok           # megadott mappa
    python ifleet_elemzo.py file1.xlsx file2.xlsx  # konkrét fájlok

Kimenet:
    osszesito.xlsx  – minden nap egy sor, pihenő szabálysértésekkel
    riport.txt      – olvasható szöveges összefoglaló
"""

import sys
import os
import glob
import warnings
import pandas as pd
from datetime import timedelta

warnings.filterwarnings("ignore")

# ── Beállítások ────────────────────────────────────────────────────────────────
MIN_PIHENŐ_PERC        = 15    # ennyi alatt nem számít pihenőnek
EU_PIHENŐ_PERC         = 45    # kötelező napi pihenő (vagy 15+30)
EU_MAX_VEZETES_PIHENŐ  = 4.5   # ennyi óra után kötelező szünet (óra)
EU_MAX_NAPI_VEZETES    = 9.0   # napi max vezetési idő (óra)
# ──────────────────────────────────────────────────────────────────────────────


def fmt_dur(minutes):
    if pd.isna(minutes) or minutes < 0:
        return "–"
    h = int(minutes // 60)
    m = int(round(minutes % 60))
    if h == 0:
        return f"{m} perc"
    return f"{h}ó {m}p" if m > 0 else f"{h}ó"


def parse_df(path):
    df = pd.read_excel(path, dtype=str)
    # oszlopnév normalizálás (ékezetek, kis-nagy)
    df.columns = [c.strip().lower()
                    .replace("á","a").replace("é","e").replace("í","i")
                    .replace("ó","o").replace("ö","o").replace("ő","o")
                    .replace("ú","u").replace("ü","u").replace("ű","u")
                  for c in df.columns]

    col_map = {
        "datum":     ["datum", "datam", "date"],
        "gyujtas":   ["gyujtas", "ignition", "ign"],
        "sebesseg":  ["sebesseg", "speed", "sebesség"],
        "tavolsag":  ["tavolsag", "distance", "távolság"],
        "rendszam":  ["rendszam", "vehicle", "rendszám"],
    }

    renamed = {}
    for target, candidates in col_map.items():
        for c in df.columns:
            if any(cand in c for cand in candidates):
                renamed[c] = target
                break
    df = df.rename(columns=renamed)

    required = ["datum", "gyujtas", "tavolsag"]
    for r in required:
        if r not in df.columns:
            raise ValueError(f"Hiányzó oszlop: {r} (fájl: {path})")

    df["datum"]    = pd.to_datetime(df["datum"], errors="coerce")
    df["tavolsag"] = pd.to_numeric(df["tavolsag"].str.replace(",", "."), errors="coerce").fillna(0)
    df["sebesseg"] = pd.to_numeric(df.get("sebesseg", pd.Series(dtype=float))
                                     .astype(str).str.replace(",", "."), errors="coerce").fillna(0)
    df["gyujtas"]  = df["gyujtas"].str.strip().str.lower().map(
        lambda x: True if x in ("be", "on", "1", "true") else False
    )

    df = df.dropna(subset=["datum"]).sort_values("datum").reset_index(drop=True)
    return df


def elemez_nap(df):
    """Egy nap adatait elemzi. Visszaad egy dict-et."""

    moving = df[(df["tavolsag"] > 0) | (df["sebesseg"] > 0)]
    if moving.empty:
        return None

    work_start = moving.iloc[0]["datum"]
    work_end   = moving.iloc[-1]["datum"]
    total_min  = (work_end - work_start).total_seconds() / 60
    total_km   = df["tavolsag"].sum()

    rendszam = df["rendszam"].iloc[0] if "rendszam" in df.columns else "–"

    # ── Megállók azonosítása (munkaidőn belül, mozgás alapján) ───────────────
    # Csak a work_start és work_end közötti sorokat nézzük
    # Pihenő = sebesség=0 ÉS távolság=0, legalább MIN_PIHENŐ_PERC percig
    working = df[(df["datum"] >= work_start) & (df["datum"] <= work_end)].reset_index(drop=True)

    breaks = []
    i = 0
    while i < len(working):
        r = working.iloc[i]
        if r["tavolsag"] == 0 and r["sebesseg"] == 0:
            b_start = r["datum"]
            j = i
            while j < len(working) and working.iloc[j]["tavolsag"] == 0 and working.iloc[j]["sebesseg"] == 0:
                j += 1
            b_end = working.iloc[j]["datum"] if j < len(working) else working.iloc[-1]["datum"]
            dur = (b_end - b_start).total_seconds() / 60
            if dur >= MIN_PIHENŐ_PERC:
                breaks.append({"start": b_start, "end": b_end, "dur_min": dur})
            i = j
        else:
            i += 1

    total_break_min = sum(b["dur_min"] for b in breaks)
    aktiv_min       = total_min - total_break_min

    # ── EU szabályok ellenőrzése ───────────────────────────────────────────
    # Max folyamatos számításhoz minden állást figyelembe veszünk (nem csak 15p+)
    all_stops = []
    i = 0
    while i < len(working):
        r = working.iloc[i]
        if r["tavolsag"] == 0 and r["sebesseg"] == 0:
            s_start = r["datum"]
            j = i
            while j < len(working) and working.iloc[j]["tavolsag"] == 0 and working.iloc[j]["sebesseg"] == 0:
                j += 1
            s_end = working.iloc[j]["datum"] if j < len(working) else working.iloc[-1]["datum"]
            all_stops.append({"start": s_start, "end": s_end, "dur_min": (s_end - s_start).total_seconds() / 60})
            i = j
        else:
            i += 1

    # Csak 15p+ állás szakítja meg a folyamatos számlálót (piros lámpa, rövid megállás nem számít)
    meaningful_stops = [s for s in all_stops if s["dur_min"] >= MIN_PIHENŐ_PERC]
    max_folyamatos_h = 0.0
    seg_start = work_start
    for s in meaningful_stops:
        seg_min = (s["start"] - seg_start).total_seconds() / 60
        max_folyamatos_h = max(max_folyamatos_h, seg_min / 60)
        seg_start = s["end"]
    max_folyamatos_h = max(max_folyamatos_h, (work_end - seg_start).total_seconds() / 3600)

    napi_vezetes_h = aktiv_min / 60
    szabálysértések = []

    # Csak akkor vizsgáljuk az EU szabályokat ha a munkaidő eléri a 4.5 órát
    if total_min / 60 >= EU_MAX_VEZETES_PIHENŐ:
        # 1) Volt-e 45 perces (vagy 15+30) pihenő?
        pihenő_ok = any(b["dur_min"] >= EU_PIHENŐ_PERC for b in breaks)
        if not pihenő_ok:
            breaks_15 = [b for b in breaks if b["dur_min"] >= 15]
            breaks_30 = [b for b in breaks if b["dur_min"] >= 30]
            if breaks_15 and breaks_30:
                for b15 in breaks_15:
                    for b30 in breaks_30:
                        if b15["start"] < b30["start"]:
                            pihenő_ok = True
                            break
        if not pihenő_ok:
            szabálysértések.append("Nincs 45 perces pihenő")

        # 2) Max 4,5 óra folyamatos vezetés?
        if max_folyamatos_h > EU_MAX_VEZETES_PIHENŐ:
            szabálysértések.append(f"Folyamatos vezetés: {max_folyamatos_h:.1f}ó (max {EU_MAX_VEZETES_PIHENŐ}ó)")

        # 3) Napi max 9 óra?
        if napi_vezetes_h > EU_MAX_NAPI_VEZETES:
            szabálysértések.append(f"Napi vezetés: {napi_vezetes_h:.1f}ó (max {EU_MAX_NAPI_VEZETES}ó)")

    total_hour = round(total_min / 60, 2)

    return {
        "rendszam":          rendszam,
        "datum":             work_start.date(),
        "munkakezdés":       work_start.strftime("%H:%M"),
        "munkavégzés":       work_end.strftime("%H:%M"),
        "összes_idő_perc":   round(total_min),
        "összes_idő_óra":    total_hour,
        "aktív_perc":        round(aktiv_min),
        "pihenő_perc":       round(total_break_min),
        "pihenők_száma":     len(breaks),
        "km":                round(total_km, 1),
        "max_folyamatos_ó":  round(max_folyamatos_h, 2),
        "szabályzástól_eltérő": " | ".join(szabálysértések) if szabálysértések else "OK",
        "breaks_detail":     breaks,
    }


def feldolgoz_fajl(path):
    try:
        df = parse_df(path)
    except Exception as e:
        print(f"  [HIBA] {os.path.basename(path)}: {e}")
        return []

    napok = df.groupby(df["datum"].dt.date)
    eredmenyek = []
    for nap, nap_df in napok:
        nap_df = nap_df.reset_index(drop=True)
        res = elemez_nap(nap_df)
        if res:
            res["forras_fajl"] = os.path.basename(path)
            eredmenyek.append(res)
    return eredmenyek


def fajlok_gyujtese(args):
    if not args:
        return sorted(glob.glob("*.xlsx"))
    fajlok = []
    for arg in args:
        if os.path.isdir(arg):
            fajlok += sorted(glob.glob(os.path.join(arg, "*.xlsx")))
        elif os.path.isfile(arg):
            fajlok.append(arg)
        else:
            fajlok += sorted(glob.glob(arg))
    return fajlok


def excel_export(sorok, out_path):
    df = pd.DataFrame(sorok)
    df = df.drop(columns=["breaks_detail"], errors="ignore")
    df.columns = [
        "Rendszám", "Dátum", "Munkakezdés", "Munkavégzés",
        "Összes idő (perc)", "Összes idő (ó)", "Aktív (perc)", "Pihenő (perc)",
        "Pihenők száma", "Km", "Max folyamatos (ó)", "Szabályzástól eltérő", "Forrás fájl"
    ]

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Összesítő")
        ws = writer.sheets["Összesítő"]

        from openpyxl.styles import PatternFill, Font, Alignment
        red_fill   = PatternFill("solid", fgColor="FFCCCC")
        green_fill = PatternFill("solid", fgColor="CCFFCC")
        bold       = Font(bold=True)

        for cell in ws[1]:
            cell.font = bold
            cell.alignment = Alignment(horizontal="center")

        for row in ws.iter_rows(min_row=2):
            szabaly_cell = row[-1]
            if szabaly_cell.value and szabaly_cell.value != "OK":
                for cell in row:
                    cell.fill = red_fill
            else:
                for cell in row:
                    cell.fill = green_fill

        for col in ws.columns:
            max_w = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_w + 3, 40)

    print(f"  → Excel mentve: {out_path}")


def szoveges_riport(sorok, out_path):
    lines = []
    lines.append("=" * 70)
    lines.append("iFLEET MUNKAIDŐ RIPORT")
    lines.append("=" * 70)

    jarművek = {}
    for s in sorok:
        jarművek.setdefault(s["rendszam"], []).append(s)

    ossz_szabálysértés = 0

    for rendszam, napok in sorted(jarművek.items()):
        lines.append(f"\n{'─'*70}")
        lines.append(f"Jármű: {rendszam}")
        lines.append(f"{'─'*70}")

        for n in sorted(napok, key=lambda x: x["datum"]):
            ok = n["szabályzástól_eltérő"] == "OK"
            prefix = "✓" if ok else "✗"
            lines.append(
                f"  {prefix} {n['datum']}  {n['munkakezdés']}–{n['munkavégzés']}  "
                f"({fmt_dur(n['összes_idő_perc'])}, {n['km']} km)"
            )
            if not ok:
                ossz_szabálysértés += 1
                lines.append(f"      ⚠  {n['szabálysértés']}")
                lines.append(f"         Max folyamatos: {n['max_folyamatos_ó']}ó  |  "
                              f"Pihenők: {n['pihenők_száma']} db ({fmt_dur(n['pihenő_perc'])})")

    lines.append(f"\n{'='*70}")
    lines.append(f"Összesen:  {len(sorok)} munkanap elemezve  |  "
                 f"{ossz_szabálysértés} szabálysértés ({ossz_szabálysértés/len(sorok)*100:.0f}%)")
    lines.append("=" * 70)

    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print(f"  → Szöveges riport: {out_path}")
    print("\n".join(lines))


def main():
    args = sys.argv[1:]
    fajlok = fajlok_gyujtese(args)

    if not fajlok:
        print("Nem találtam xlsx fájlt. Használat:")
        print("  python ifleet_elemzo.py [mappa vagy fájlok]")
        sys.exit(1)

    print(f"\niFleet elemző – {len(fajlok)} fájl feldolgozása\n")

    ossz = []
    for f in fajlok:
        print(f"  Feldolgozás: {os.path.basename(f)}")
        ossz += feldolgoz_fajl(f)

    if not ossz:
        print("Nem sikerült adatot kinyerni.")
        sys.exit(1)

    print(f"\n{len(ossz)} munkanap elemezve.\n")

    out_dir = "."
    excel_export(ossz, os.path.join(out_dir, "osszesito.xlsx"))
    szoveges_riport(ossz, os.path.join(out_dir, "riport.txt"))


if __name__ == "__main__":
    main()
