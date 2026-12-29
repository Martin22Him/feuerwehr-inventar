"""Kalenderfristen für Geräteprüfregeln."""
import re
from calendar import monthrange
from datetime import date


def erkenne_intervall(frist):
    """Übernimmt nur eindeutige Fristformulierungen aus bestehenden Regeln."""
    text = frist.strip().casefold()
    if re.search(r"\b(sofern|falls|vorläufig|voraussichtlich)\b", text):
        return None
    match = re.match(r"(?:mindestens\s+)?alle\s+(\d{1,3})\s+(monat(?:e|en)?|jahr(?:e|en)?)\b", text)
    if not match:
        match = re.match(r"(\d{1,3})-jahres-(?:prüfung|wartung|kontrolle)\b", text)
        if match:
            return validiere_monate(int(match[1]) * 12)
        for beginn, monate in (("halbjährlich", 6), ("jährlich", 12), ("monatlich", 1)):
            if re.match(beginn + r"(?:\b|e\b)", text):
                return monate
        return None
    return validiere_monate(int(match[1]) * (12 if match[2].startswith("jahr") else 1))


def validiere_monate(monate):
    return monate if 1 <= monate <= 1200 else None


def iso_pruefdatum(wert):
    if not isinstance(wert, str) or not wert:
        return None
    try:
        ergebnis = date.fromisoformat(wert)
    except ValueError:
        return None
    return ergebnis if ergebnis.isoformat() == wert else None


def regelintervall(regel):
    gespeichert = regel["intervall_monate"]
    return erkenne_intervall(regel["frist"]) if gespeichert is None else validiere_monate(gespeichert)


def naechste_faelligkeit(regel):
    monate = regelintervall(regel)
    zuletzt = iso_pruefdatum(regel["letzte_pruefung"])
    if not monate or not zuletzt:
        return None
    return addiere_kalendermonate(zuletzt, monate)


def addiere_kalendermonate(datum, monate):
    jahr, monat = divmod(datum.year * 12 + datum.month - 1 + monate, 12)
    if jahr > 9999:
        return None
    return date(jahr, monat + 1, min(datum.day, monthrange(jahr, monat + 1)[1]))
