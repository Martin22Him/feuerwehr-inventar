"""Prüfpunkte aus einer importierten Geräte-Prüfregel lesen."""
import re

PUNKT = re.compile(r"^\s*(?:[•*-]\s+|\d+[.)]\s+)(.+)$")
EXTERNE_PRUEFUNG = "Wurde extern überprüft und es wurden keine Mängel festgestellt."


def excel_pruefpunkte(art, hinweise):
    if (art or "").strip().casefold() == "extern":
        return (EXTERNE_PRUEFUNG,)
    hinweise = hinweise or ""
    kleinschrift = hinweise.casefold()
    if "kein separates prüfprotokoll" in kleinschrift:
        return ()
    punkte = tuple(
        treffer[1].strip()
        for zeile in hinweise.splitlines()
        if (treffer := PUNKT.match(zeile)) and treffer[1].strip()
    )
    if punkte:
        return punkte
    if ("tabellenblatt" not in kleinschrift and "extern" not in kleinschrift
            and re.search(r"\b(prüfen|kontrollieren)\b", kleinschrift)):
        return (hinweise.strip(),)
    return ()
