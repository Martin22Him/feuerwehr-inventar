"""Einlesen und Zuordnen der Geräte-Prüfplanung."""
import re
from datetime import date, datetime
from io import BytesIO
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


SPALTEN = {
    "Geräte-ID": "id", "Wehr": "wehr", "Gerät": "name", "Standort": "standort",
    "Interne Nummer": "nummer", "Barcode": "barcode", "Hersteller": "hersteller",
    "Kategorie": "kategorie", "Fachnummer": "fach", "Anzahl": "anzahl",
    "Prüfart (intern / extern)": "art", "Vorgesehene Prüfstelle": "stelle",
    "Prüffrist / Anlass": "frist", "Prüfpunkte / Hinweise": "hinweise",
    "Import-Schlüssel": "import_schluessel", "Verfallsdatum": "verfallsdatum",
    "Letzte bestandene Prüfung": "letzte_pruefung", "Intervall (Monate)": "intervall",
}

REGELSPALTEN = {
    titel: feld for titel, feld in SPALTEN.items()
    if feld in {"import_schluessel", "art", "stelle", "frist", "hinweise", "intervall", "letzte_pruefung"}
}
DATUMSFELDER = {"verfallsdatum", "letzte_pruefung"}


def excel_datum(wert, zeile, feld):
    if isinstance(wert, datetime):
        return wert.date().isoformat()
    if isinstance(wert, date):
        return wert.isoformat()
    text = str(wert).strip()
    if not text:
        return ""
    for formatierung in ("%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(text, formatierung).date().isoformat()
        except ValueError:
            continue
    raise ValueError(f"{zeile}: {feld} bitte als Excel-Datum, TT.MM.JJJJ oder JJJJ-MM-TT eingeben.")


def lies_zellwert(zelle, feld, zeile):
    if zelle.data_type in ("f", "e"):
        raise ValueError(f"{zeile}: Bitte feste Werte statt Formeln oder Excel-Fehlern verwenden.")
    if zelle.value is None:
        return ""
    if feld in DATUMSFELDER:
        titel = next(t for t, f in SPALTEN.items() if f == feld)
        return excel_datum(zelle.value, zeile, titel)
    text = str(zelle.value).strip()
    if len(text) > 12000:
        raise ValueError(f"{zeile}: Ein Feld ist zu lang.")
    return text


def terminwerte(eintrag, zeile):
    datum = eintrag.get("letzte_pruefung") or None
    if datum and date.fromisoformat(datum) > date.today():
        raise ValueError(f"{zeile}: Die letzte bestandene Prüfung darf nicht in der Zukunft liegen.")
    text = eintrag.get("intervall", "")
    if text and (not re.fullmatch(r"[0-9]{1,4}(?:[.,]0{1,2})?", text)
                 or not 1 <= int(re.split(r"[.,]", text)[0]) <= 1200):
        raise ValueError(f"{zeile}: Das Intervall muss eine ganze Zahl zwischen 1 und 1.200 Monaten sein.")
    return (int(re.split(r"[.,]", text)[0]) if text else None, datum)


def lies_regelblatt(mappe, geraete):
    nach_schluessel = {}
    for geraet in geraete:
        schluessel = geraet.get("import_schluessel", "").casefold()
        if schluessel:
            if schluessel in nach_schluessel:
                raise ValueError(f"Zeile {geraet['zeile']}: Der Import-Schlüssel ist doppelt.")
            nach_schluessel[schluessel] = geraet
    if "Prüfregeln" not in mappe.sheetnames:
        return
    zeilen = mappe["Prüfregeln"].iter_rows(max_col=50)
    kopf = [z.value for z in next(zeilen, ())]
    spalten = {i: REGELSPALTEN[t] for i, t in enumerate(kopf) if t in REGELSPALTEN}
    if not {"import_schluessel", "frist"} <= set(spalten.values()) or len(set(spalten.values())) != len(spalten):
        raise ValueError("Im Blatt „Prüfregeln“ sind eindeutige Spalten „Import-Schlüssel“ und „Prüffrist / Anlass“ erforderlich.")
    for nr, zellen in enumerate(zeilen, 2):
        if nr > 10001:
            raise ValueError("Das Blatt „Prüfregeln“ darf höchstens 10.000 Datenzeilen enthalten.")
        zeile = f"Prüfregeln, Zeile {nr}"
        werte = {feld: lies_zellwert(zellen[i], feld, zeile) for i, feld in spalten.items()}
        if not any(werte.values()):
            continue
        geraet = nach_schluessel.get(werte.get("import_schluessel", "").casefold())
        if geraet is None or not werte.get("frist"):
            raise ValueError(f"{zeile}: Bitte einen passenden Import-Schlüssel und eine Prüffrist oder einen Anlass eintragen.")
        if geraet.get("frist") or geraet.get("intervall") or geraet.get("letzte_pruefung"):
            raise ValueError(f"{zeile}: Prüfregeln entweder im Geräteblatt oder im Blatt „Prüfregeln“ eintragen.")
        regel = tuple(werte.get(feld, "") for feld in ("art", "stelle", "frist", "hinweise"))
        regeln = geraet.setdefault("einzelregeln", [])
        if any(tuple(bisher[:3]) == regel[:3] for bisher in regeln):
            raise ValueError(f"{zeile}: Diese Prüfregel ist für das Gerät bereits vorhanden.")
        if len(regeln) >= 50:
            raise ValueError(f"{zeile}: Pro Gerät sind höchstens 50 Prüfregeln möglich.")
        regeln.append((*regel, *terminwerte(werte, zeile)))


def baue_excel_vorlage():
    mappe = Workbook()
    geraete = mappe.active
    geraete.title = "Geräte und Prüfplanung"
    regeln = mappe.create_sheet("Prüfregeln")
    anleitung = mappe.create_sheet("Anleitung")
    geraete.append(list(SPALTEN))
    regeln.append(list(REGELSPALTEN))
    for blatt in (geraete, regeln):
        blatt.freeze_panes = "A2"
        for zelle in blatt[1]:
            blatt.column_dimensions[zelle.column_letter].width = max(16, len(zelle.value) + 4)
            zelle.fill = PatternFill("solid", fgColor="456DAA")
            zelle.font = Font(bold=True, color="FFFFFF")
        for feld in ("Barcode", "Interne Nummer", "Import-Schlüssel", "Fachnummer"):
            if feld in [z.value for z in blatt[1]]:
                position = [z.value for z in blatt[1]].index(feld) + 1
                blatt.column_dimensions[get_column_letter(position)].number_format = "@"
    anleitung.append(["Geräte-Import aus Excel"])
    for text in (
        "Pro Gerät eine Zeile. Gerätename und Standort eintragen. Derselbe Standortname bündelt Geräte auf einem Fahrzeug. „Lager“ wird als Lagerstandort geführt.",
        "Für neue Fahrzeuge in der Software den Vorlagenmodus wählen. Standortnamen und Nummern in der Datei an die Zielwehr anpassen. Geräte-ID und Wehr können beim Anlegen leer bleiben.",
        "Für ein Bestandsupdate Geräte-ID und Wehr aus dem Geräteexport übernehmen.",
        "Eine Regel kann direkt im Geräteblatt stehen. Intervall und letzte bestandene Prüfung sind optional. Für eine Prüfung nach Benutzung nur den Anlass ausfüllen.",
        "Für mehrere Regeln dem Gerät einen eigenen Import-Schlüssel geben, zum Beispiel LF-01. Im Blatt „Prüfregeln“ je Regel eine Zeile mit demselben Schlüssel ausfüllen. Die Prüffelder im Geräteblatt frei lassen.",
        "Verfallsdatum ist das tatsächliche Aussonderungs- oder Verfallsdatum. Letzte bestandene Prüfung ist das Datum des Prüfnachweises zur jeweiligen Regel.",
        "Datumsformat: Excel-Datum, TT.MM.JJJJ oder JJJJ-MM-TT. Leere Datumsfelder überschreiben keine importierten Bestandsdaten.",
        "Beispiel für zwei Regeln: LF-01, interne Sichtprüfung, 12 Monate; LF-01, externe Belastungsprüfung, 120 Monate. Beide Regeln können unterschiedliche letzte Prüfdaten haben.",
    ):
        anleitung.append([text])
    anleitung["A1"].font = Font(bold=True, size=15)
    anleitung.column_dimensions["A"].width = 125
    for zelle in anleitung["A"]:
        zelle.alignment = Alignment(wrap_text=True, vertical="top")
        anleitung.row_dimensions[zelle.row].height = 36
    datei = BytesIO()
    mappe.save(datei)
    datei.seek(0)
    return datei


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
                werte[feld] = lies_zellwert(zellen[i], feld, f"Zeile {nr}")
            if not any(werte.values()):
                continue
            if not werte.get("name"):
                raise ValueError(f"Zeile {nr}: Der Gerätename fehlt.")
            if vorlage:
                anzahl = werte.get("anzahl") or "1"
                treffer = re.fullmatch(r"([0-9]{1,7})(?:[.,]0{1,2})?", anzahl)
                if not treffer or int(treffer[1]) < 1:
                    raise ValueError(f"Zeile {nr}: Die Anzahl muss eine positive ganze Zahl sein.")
                werte["anzahl"] = int(treffer[1])
            eintrag = dict(werte, zeile=nr)
            if werte.get("intervall") or werte.get("letzte_pruefung"):
                regeln = pruefregeln(eintrag)
                if len(regeln) != 1:
                    raise ValueError(f"Zeile {nr}: Für mehrere Prüfregeln mit eigenen Datumswerten bitte das Blatt „Prüfregeln“ verwenden.")
                eintrag["einzelregeln"] = [(*regeln[0], *terminwerte(eintrag, f"Zeile {nr}"))]
            ergebnis.append(eintrag)
        if not ergebnis:
            raise ValueError("Die Excel-Datei enthält keine Geräte.")
        lies_regelblatt(mappe, ergebnis)
        return ergebnis
    finally:
        mappe.close()


def pruefregeln(eintrag):
    if "einzelregeln" in eintrag:
        return [tuple(regel) for regel in eintrag["einzelregeln"]]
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
