"""Einlesen und Zuordnen der Geräte-Prüfplanung."""
import re
from io import BytesIO
from zipfile import ZipFile

from openpyxl import load_workbook


SPALTEN = {
    "Geräte-ID": "id", "Wehr": "wehr", "Gerät": "name", "Standort": "standort",
    "Interne Nummer": "nummer", "Barcode": "barcode", "Hersteller": "hersteller",
    "Kategorie": "kategorie", "Fachnummer": "fach", "Anzahl": "anzahl",
    "Prüfart (intern / extern)": "art", "Vorgesehene Prüfstelle": "stelle",
    "Prüffrist / Anlass": "frist", "Prüfpunkte / Hinweise": "hinweise",
}


def lies_geraete_import(datei, *, vorlage=True):
    daten = datei.read(5_000_001)
    if not daten:
        raise ValueError("Die übertragene Datei ist leer. Bitte die XLSX-Datei erneut auswählen.")
    if len(daten) > 5_000_000:
        raise ValueError("Die Excel-Datei darf höchstens 5 MB groß sein.")
    with ZipFile(BytesIO(daten)) as archiv:
        if sum(info.file_size for info in archiv.infolist()) > 30_000_000:
            raise ValueError("Die entpackte Excel-Datei ist zu groß.")
    mappe = load_workbook(BytesIO(daten), read_only=True, keep_links=False)
    try:
        if "Geräte und Prüfplanung" not in mappe.sheetnames:
            raise ValueError("Das Tabellenblatt „Geräte und Prüfplanung“ fehlt.")
        blatt = mappe["Geräte und Prüfplanung"]
        zeilen = blatt.iter_rows(max_col=50)
        kopf = [z.value for z in next(zeilen, ())]
        if not {"Gerät", "Standort"} <= set(kopf):
            raise ValueError("Die Spalten „Gerät“ und „Standort“ sind erforderlich.")
        spalten = {i: SPALTEN[titel] for i, titel in enumerate(kopf) if titel in SPALTEN}
        if len(set(spalten.values())) != len(spalten):
            raise ValueError("Die Datei enthält doppelte Spaltenüberschriften.")
        ergebnis = []
        for nr, zellen in enumerate(zeilen, 2):
            if nr > 2001:
                raise ValueError("Die Datei darf höchstens 2.000 Datenzeilen enthalten.")
            werte = {}
            for i, feld in spalten.items():
                if feld == "anzahl" and not vorlage:
                    continue
                zelle = zellen[i]
                if zelle.data_type in ("f", "e"):
                    raise ValueError(f"Zeile {nr}: Bitte feste Werte statt Formeln oder Excel-Fehlern verwenden.")
                werte[feld] = str(zelle.value).strip() if zelle.value is not None else ""
            if not any(werte.values()):
                continue
            if not werte.get("name"):
                raise ValueError(f"Zeile {nr}: Der Gerätename fehlt.")
            if any(len(wert) > 12000 for wert in werte.values()):
                raise ValueError(f"Zeile {nr}: Ein Feld ist zu lang.")
            if vorlage:
                anzahl = werte.get("anzahl") or "1"
                treffer = re.fullmatch(r"([0-9]{1,7})(?:[.,]0{1,2})?", anzahl)
                if not treffer or int(treffer[1]) < 1:
                    raise ValueError(f"Zeile {nr}: Die Anzahl muss eine positive ganze Zahl sein.")
                werte["anzahl"] = int(treffer[1])
            ergebnis.append(dict(werte, zeile=nr))
        if not ergebnis:
            raise ValueError("Die Excel-Datei enthält keine Geräte.")
        return ergebnis
    finally:
        mappe.close()


def pruefregeln(eintrag):
    frist = eintrag.get("frist", "")
    if not frist:
        return []
    # Preserve the wording. Separate additional schedules only at recognizable boundaries.
    teile = re.split(
        r"\n+|(?<=[.;])\s+(?=(?:alle|mindestens alle|halbjährlich|zusätzlich mindestens|bei zweifeln, mindestens)\s)"
        r"|\s+und\s+(?=\d+-Jahres-Wartung)",
        frist, flags=re.IGNORECASE,
    )
    regeln = []
    for teil in teile:
        teil = teil.strip()
        if not teil:
            continue
        art = eintrag.get("art", "")
        if "intern" in teil.casefold():
            art = "intern"
        elif "extern" in teil.casefold():
            art = "extern"
        stelle = eintrag.get("stelle", "")
        if " / " in stelle and art in ("intern", "extern"):
            intern, extern = stelle.split(" / ", 1)
            stelle = intern if art == "intern" else extern
        elif art == "intern" and (eintrag.get("art") != "intern" or "gerätewart" in teil.casefold()):
            stelle = "Gerätewart"
        elif art == "extern" and eintrag.get("art") == "intern":
            stelle = "Externe Stelle"
        if "durch den elektriker" in teil.casefold():
            stelle = "Elektriker"
        regeln.append((art, stelle, teil, eintrag.get("hinweise", "")))
    return regeln


def geraete_merkmale(geraet):
    return tuple(str(geraet.get(feld) or "").strip().casefold()
                 for feld in ("name", "fahrzeug", "fachnummer", "interne_nummer", "barcode"))


def normalisiere_geraete_id(wert):
    """Erkennt Ganzzahl-IDs auch als numerischen Excel-Text mit Null-Nachkommastellen."""
    treffer = re.fullmatch(r"([0-9]{1,19})(?:[.,]0+)?", str(wert or "").strip())
    if not treffer:
        return None
    nummer = treffer[1].lstrip("0")
    return nummer or None
