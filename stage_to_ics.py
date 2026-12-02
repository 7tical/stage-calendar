#!/usr/bin/env python3
"""Télécharge le planning de stage (OneDrive) et génère un .ics avec
uniquement les demi-journées « vertes » d'un étudiant dans « Emploi du Temps S1 ».

Usage : python stage_to_ics.py [sortie.ics]
"""
import io
import os
import re
import sys
import datetime as dt
import urllib.parse
import urllib.request
import http.cookiejar

import openpyxl

# ---------- Réglages (surchargeables par variables d'environnement) ----------
STUDENT_NAME = os.environ.get("STUDENT_NAME") or "Paul REVEL"
# Lien de partage OneDrive : gardé secret (donne accès aux données des autres étudiants)
SHARE_LINK = os.environ.get("STAGE_SHARE_LINK", "")
# Afficher les autres étudiants affectés au même poste sur le même créneau
SHOW_PARTNERS = os.environ.get("SHOW_PARTNERS", "") == "1"


def _hm(s):
    h, m = s.split(":")
    return int(h), int(m)


# Horaires des demi-journées (heure locale Europe/Paris), ex. "08:30-12:30"
MORNING = tuple(map(_hm, os.environ.get("MORNING", "08:30-12:30").split("-")))
AFTERNOON = tuple(map(_hm, os.environ.get("AFTERNOON", "13:30-17:30").split("-")))
FIRST_MONDAY = dt.date(2026, 8, 31)   # lundi de la semaine S36
# Codes d'absence (cases NON vertes dans l'Excel)
ABS_CODES = {"AJ", "Au", "C", "E", "F", "J", "M", "Or", "S-m", "S-ex", "V"}
ABS_LABELS = {"AJ": "Absence justifiée", "Au": "Autre", "C": "Cours", "E": "Examen",
              "F": "Férié", "J": "Absence", "M": "Maladie", "Or": "Oral",
              "S-m": "S-m", "S-ex": "S-ex", "V": "Vacances"}
# ------------------------------

UA = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/18.0 Safari/605.1.15"


def download(attempts=4) -> bytes:
    import time
    for i in range(attempts):
        try:
            return _download()
        except (OSError, RuntimeError):
            if i == attempts - 1:
                raise
            time.sleep(5 * (i + 1))


def _download() -> bytes:
    jar = http.cookiejar.CookieJar()
    op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(jar))
    op.addheaders = [("User-Agent", UA)]
    if not SHARE_LINK:
        raise SystemExit("Variable STAGE_SHARE_LINK manquante")
    # Le lien de partage redirige vers .../personal/<id>/_layouts/15/Doc.aspx?sourcedoc={<guid>}
    # et pose le cookie d'accès ; on en déduit l'URL de téléchargement.
    resp = op.open(SHARE_LINK)
    resp.read()
    final = urllib.parse.unquote(resp.geturl())
    m = re.search(r"(https://[^/]+/personal/[^/]+)/_layouts/15/Doc\.aspx\?sourcedoc=\{([0-9a-fA-F-]+)\}", final)
    if not m:
        raise RuntimeError("Redirection OneDrive inattendue : " + final.split("?")[0])
    data = op.open(f"{m.group(1)}/_layouts/15/download.aspx?UniqueId={m.group(2)}").read()
    if data[:2] != b"PK":
        raise RuntimeError("Le téléchargement n'a pas renvoyé un fichier Excel")
    return data


def cell_str(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def extract(wb):
    # ID de l'étudiant (Étudiants S1 : F = nom complet, C = identifiant)
    et = wb["Étudiants S1"]
    sid = None
    names = {}   # ID -> nom complet
    for r in range(5, 62):
        rid = cell_str(et.cell(r, 3).value)
        if rid:
            names[rid] = cell_str(et.cell(r, 6).value)
        if cell_str(et.cell(r, 6).value).lower() == STUDENT_NAME.lower():
            sid = rid
    if not sid:
        raise SystemExit(f"{STUDENT_NAME} introuvable dans « Étudiants S1 »")

    plan = wb["Planning S1"]
    absn = wb["Absences S1"]
    abs_row = next((r for r in range(7, 59) if cell_str(absn.cell(r, 3).value) == sid), None)

    slots = []
    m = 0
    while True:
        top = 3 + m * 28
        week = cell_str(plan.cell(top, 1).value)
        if not week:
            break
        monday = FIRST_MONDAY + dt.timedelta(weeks=m)
        for d in range(5):
            for h in range(2):
                col0 = 3 + d * 8 + h * 4          # colonne C = 3
                postes = []
                partners = []   # (ID, nom) des autres étudiants sur le même poste
                for r in range(top, top + 25):
                    row_ids = [cell_str(plan.cell(r, c).value) for c in range(col0, col0 + 4)]
                    if sid in row_ids:
                        name = cell_str(plan.cell(r, 2).value)
                        if name and name not in postes:
                            postes.append(name)
                        for pid in row_ids:
                            if pid and pid != sid and pid not in [p[0] for p in partners]:
                                partners.append((pid, names.get(pid, pid)))
                postes_s = ", ".join(postes)
                motif = ""
                if abs_row:
                    motif = cell_str(absn.cell(abs_row, 4 + m * 10 + d * 2 + h).value)
                    if motif == "0":
                        motif = ""
                text = (f"{motif} - {postes_s}" if postes_s else motif) if motif else postes_s
                green = bool(text) and text not in ABS_CODES and not text.startswith("J -")
                if green:
                    slots.append((monday + dt.timedelta(days=d), h, week, postes_s, motif, partners))
        m += 1
    return sid, slots


def year(pid):
    return f"{pid[0]}e année" if pid[:1].isdigit() else pid


def esc(s):
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def to_ics(sid, slots):
    now = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    out = [
        "BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//stage-to-ics//FR",
        "CALSCALE:GREGORIAN", "METHOD:PUBLISH",
        "X-WR-CALNAME:Stage", "X-WR-TIMEZONE:Europe/Paris",
        "REFRESH-INTERVAL;VALUE=DURATION:PT6H", "X-PUBLISHED-TTL:PT6H",
        "BEGIN:VTIMEZONE", "TZID:Europe/Paris",
        "BEGIN:DAYLIGHT", "TZOFFSETFROM:+0100", "TZOFFSETTO:+0200", "TZNAME:CEST",
        "DTSTART:19700329T020000", "RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU", "END:DAYLIGHT",
        "BEGIN:STANDARD", "TZOFFSETFROM:+0200", "TZOFFSETTO:+0100", "TZNAME:CET",
        "DTSTART:19701025T030000", "RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU", "END:STANDARD",
        "END:VTIMEZONE",
    ]
    for day, h, week, postes, motif, partners in slots:
        (sh, sm), (eh, em) = MORNING if h == 0 else AFTERNOON
        start = dt.datetime.combine(day, dt.time(sh, sm))
        end = dt.datetime.combine(day, dt.time(eh, em))
        title = f"Stage {postes}" if postes else "Stage"
        desc = f"Semaine S{week} – {'matin' if h == 0 else 'après-midi'}"
        if SHOW_PARTNERS and partners:
            title += " – avec " + ", ".join(n for _, n in partners)
            desc += "\\n\\nAvec :" + "".join(
                f"\\n• {esc(n)} ({year(pid)})" for pid, n in partners)
        if motif:
            desc += f"\\nMotif : {esc(ABS_LABELS.get(motif, motif))}"
        out += [
            "BEGIN:VEVENT",
            f"UID:stage-{sid}-{day:%Y%m%d}-{'am' if h == 0 else 'pm'}@stage-to-ics",
            f"DTSTAMP:{now}",
            f"DTSTART;TZID=Europe/Paris:{start:%Y%m%dT%H%M%S}",
            f"DTEND;TZID=Europe/Paris:{end:%Y%m%dT%H%M%S}",
            f"SUMMARY:{esc(title)}",
            f"DESCRIPTION:{desc}",
            "END:VEVENT",
        ]
    out.append("END:VCALENDAR")
    return "\r\n".join(out) + "\r\n"


def main():
    dest = sys.argv[1] if len(sys.argv) > 1 else "stage.ics"
    src = sys.argv[2] if len(sys.argv) > 2 else None   # fichier local optionnel (tests)
    data = open(src, "rb").read() if src else download()
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    sid, slots = extract(wb)
    with open(dest, "w", encoding="utf-8", newline="") as f:
        f.write(to_ics(sid, slots))
    print(f"{STUDENT_NAME} ({sid}) : {len(slots)} demi-journées de stage → {dest}")
    for day, h, week, postes, motif, partners in slots:
        with_s = (" avec " + ", ".join(n for _, n in partners)) if SHOW_PARTNERS and partners else ""
        print(f"  S{week} {day:%a %d/%m} {'matin' if h == 0 else 'AM   '} {postes} {motif}{with_s}")


if __name__ == "__main__":
    import warnings
    warnings.filterwarnings("ignore")
    main()
