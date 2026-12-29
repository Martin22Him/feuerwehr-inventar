import json
import os
import re
import sqlite3
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta
from functools import wraps
from io import BytesIO
from pathlib import Path
from secrets import token_urlsafe
from time import time
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile, ZipFile

import pandas as pd
from email_validator import EmailNotValidError, validate_email
from flask import Flask, abort, flash, redirect, render_template, request, send_file, session, url_for
from flask_login import (
    LoginManager,
    UserMixin,
    current_user,
    login_required,
    login_user,
    logout_user,
)
from flask_wtf import FlaskForm, CSRFProtect
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
from psycopg import Error as PsycopgError
from werkzeug.security import check_password_hash
from wtforms import PasswordField, StringField, SubmitField
from wtforms.validators import DataRequired

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer

import requests
from geraete_import import (
    baue_excel_vorlage, geraete_merkmale, lies_geraete_import, normalisiere_geraete_id, pruefregeln,
)
from pruefintervalle import (
    addiere_kalendermonate, iso_pruefdatum, naechste_faelligkeit, regelintervall, validiere_monate,
)
from excel_pruefpunkte import EXTERNE_PRUEFUNG, excel_pruefpunkte

app = Flask(__name__)

# WICHTIG: SECRET_KEY nicht mehr fest im Code speichern.
# Lokal vor dem Start setzen, z. B. in PowerShell:
# $env:SECRET_KEY="ein-langer-geheimer-zufaelliger-wert"
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY")
if not app.config["SECRET_KEY"]:
    raise ValueError("SECRET_KEY ist nicht gesetzt. Bitte vor dem Start als Umgebungsvariable setzen.")

app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
csrf = CSRFProtect(app)
# Lokal auf False lassen. Für Render später SESSION_COOKIE_SECURE=true setzen.
app.config["SESSION_COOKIE_SECURE"] = os.environ.get("SESSION_COOKIE_SECURE", "false").lower() == "true"

BASIS_ORDNER = Path(__file__).resolve().parent
DATENBANK = BASIS_ORDNER / "inventar.db"

DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
USING_POSTGRES = bool(DATABASE_URL)


def hole_db_verbindung():
    """
    Lokal ohne DATABASE_URL: SQLite-Datei inventar.db.
    Online mit DATABASE_URL: PostgreSQL, z. B. Neon/Supabase.
    """
    if USING_POSTGRES:
        import psycopg
        from psycopg.rows import dict_row

        return psycopg.connect(DATABASE_URL, row_factory=dict_row)

    verbindung = sqlite3.connect(DATENBANK)
    verbindung.row_factory = sqlite3.Row
    return verbindung


def db_execute(cursor, sql, params=()):
    """
    Einheitliche SQL-Ausführung für SQLite und PostgreSQL.
    Der bestehende Code nutzt ? als Platzhalter.
    Für PostgreSQL werden diese automatisch zu %s umgewandelt.
    """
    if params is None:
        params = ()

    if USING_POSTGRES:
        sql = sql.replace("?", "%s")

    return cursor.execute(sql, params)


def row_get(row, key, index=0):
    """Wert aus sqlite3.Row, Tupel oder psycopg dict_row lesen."""
    if row is None:
        return None

    try:
        return row[key]
    except (KeyError, TypeError, IndexError):
        return row[index]


def lese_dataframe(sql, params=()):
    """SQL-Abfrage als DataFrame, kompatibel mit SQLite und PostgreSQL."""
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()
    db_execute(cursor, sql, params)

    daten = cursor.fetchall()
    spalten = [beschreibung[0] for beschreibung in cursor.description] if cursor.description else []

    verbindung.close()

    if not daten:
        return pd.DataFrame(columns=spalten)

    if USING_POSTGRES:
        return pd.DataFrame(daten)

    return pd.DataFrame([dict(zeile) for zeile in daten])

def lade_alle_kategorien_global():
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, """
        SELECT DISTINCT kategorie
        FROM geraete
        WHERE kategorie IS NOT NULL
          AND kategorie <> ''
        ORDER BY kategorie ASC
    """)

    daten = cursor.fetchall()
    verbindung.close()

    return [eintrag["kategorie"] for eintrag in daten]

login_manager = LoginManager()
login_manager.login_view = "login"
login_manager.login_message = "Bitte melde dich zuerst an."
login_manager.login_message_category = "warning"
login_manager.init_app(app)


class User(UserMixin):
    def __init__(self, id, username, password_hash, role, is_active, wehr_id=None, wehr_name=None):
        self.id = str(id)
        self.username = username
        self.password_hash = password_hash
        self.role = role
        self.active_flag = bool(is_active)
        self.wehr_id = wehr_id
        self.wehr_name = wehr_name

    @property
    def is_active(self):
        return self.active_flag

def lade_user_nach_id(user_id):
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, """
        SELECT 
            u.id,
            u.username,
            u.password_hash,
            u.role,
            u.is_active,
            u.wehr_id,
            w.name AS wehr_name
        FROM users u
        LEFT JOIN wehren w ON u.wehr_id = w.id
        WHERE u.id = ?
    """, (user_id,))

    daten = cursor.fetchone()
    verbindung.close()

    if not daten:
        return None

    return User(
        daten["id"],
        daten["username"],
        daten["password_hash"],
        daten["role"],
        daten["is_active"],
        daten["wehr_id"],
        daten["wehr_name"],
    )


def lade_user_nach_username(username):
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, """
        SELECT 
            u.id,
            u.username,
            u.password_hash,
            u.role,
            u.is_active,
            u.wehr_id,
            w.name AS wehr_name
        FROM users u
        LEFT JOIN wehren w ON u.wehr_id = w.id
        WHERE u.username = ?
    """, (username,))

    daten = cursor.fetchone()
    verbindung.close()

    if not daten:
        return None

    return User(
        daten["id"],
        daten["username"],
        daten["password_hash"],
        daten["role"],
        daten["is_active"],
        daten["wehr_id"],
        daten["wehr_name"],
    )

def initialisiere_datenbank():
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    if not USING_POSTGRES:
        cursor.execute("BEGIN IMMEDIATE")

    if USING_POSTGRES:
        db_execute(cursor, """
            CREATE TABLE IF NOT EXISTS users (
                id SERIAL PRIMARY KEY,
                username TEXT NOT NULL UNIQUE,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL DEFAULT 'user',
                is_active INTEGER NOT NULL DEFAULT 1,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

        db_execute(cursor, """
            CREATE TABLE IF NOT EXISTS geraete (
                id SERIAL PRIMARY KEY,
                interne_nummer TEXT,
                name TEXT,
                kategorie TEXT,
                fahrzeug TEXT,
                fachnummer TEXT,
                pruefdatum TEXT,
                ablaufdatum TEXT,
                anzahl INTEGER,
                bemerkung TEXT,
                hersteller TEXT,
                barcode TEXT,
                pruefstatus TEXT DEFAULT 'frei',
                pruefauftrag_datum TEXT,
                pruefstelle TEXT
            )
        """)

        db_execute(cursor, """
            CREATE TABLE IF NOT EXISTS pruefstellen (
                id SERIAL PRIMARY KEY,
                name TEXT NOT NULL UNIQUE
            )
        """)

        db_execute(cursor, """
            CREATE TABLE IF NOT EXISTS fahrzeuge (
                schluessel TEXT PRIMARY KEY,
                tuev_termin TEXT,
                sp_termin TEXT,
                kennzeichen TEXT,
                schlauchwechsel TEXT
            )
        """)

        db_execute(cursor, """
            CREATE TABLE IF NOT EXISTS pruefhistorie (
                id SERIAL PRIMARY KEY,
                geraet_id INTEGER,
                pruefdatum TEXT,
                ablaufdatum TEXT,
                pruefstelle TEXT,
                bemerkung TEXT
            )
        """)
    else:
        db_execute(cursor, """
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT NOT NULL UNIQUE,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL DEFAULT 'user',
                is_active INTEGER NOT NULL DEFAULT 1,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

        db_execute(cursor, """
            CREATE TABLE IF NOT EXISTS geraete (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                interne_nummer TEXT,
                name TEXT,
                kategorie TEXT,
                fahrzeug TEXT,
                fachnummer TEXT,
                pruefdatum TEXT,
                ablaufdatum TEXT,
                anzahl INTEGER,
                bemerkung TEXT,
                hersteller TEXT,
                barcode TEXT,
                pruefstatus TEXT DEFAULT 'frei',
                pruefauftrag_datum TEXT,
                pruefstelle TEXT
            )
        """)

        db_execute(cursor, """
            CREATE TABLE IF NOT EXISTS pruefstellen (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE
            )
        """)

        db_execute(cursor, """
            CREATE TABLE IF NOT EXISTS fahrzeuge (
                schluessel TEXT PRIMARY KEY,
                tuev_termin TEXT,
                sp_termin TEXT,
                kennzeichen TEXT,
                schlauchwechsel TEXT
            )
        """)

        db_execute(cursor, """
            CREATE TABLE IF NOT EXISTS pruefhistorie (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                geraet_id INTEGER,
                pruefdatum TEXT,
                ablaufdatum TEXT,
                pruefstelle TEXT,
                bemerkung TEXT
            )
        """)

    db_execute(cursor, """
        CREATE TABLE IF NOT EXISTS mitglieder_excel_ids (
            wehr_id BIGINT NOT NULL,
            externe_id TEXT NOT NULL,
            mitglied_id BIGINT NOT NULL UNIQUE,
            PRIMARY KEY (wehr_id, externe_id)
        )
    """)
    db_execute(cursor, """
        CREATE TABLE IF NOT EXISTS wehr_spinde (
            wehr_id BIGINT NOT NULL,
            nummer TEXT NOT NULL,
            PRIMARY KEY (wehr_id, nummer)
        )
    """)
    db_execute(cursor, """
        CREATE TABLE IF NOT EXISTS mitglieder_excel_vorschauen (
            token TEXT PRIMARY KEY,
            benutzer_id BIGINT NOT NULL,
            wehr_id BIGINT NOT NULL,
            ablauf BIGINT NOT NULL,
            daten TEXT NOT NULL
        )
    """)

    db_execute(cursor, """
        CREATE TABLE IF NOT EXISTS geraete_excel_vorschauen (
            token TEXT PRIMARY KEY, benutzer_id BIGINT NOT NULL,
            wehr_id BIGINT NOT NULL, ablauf BIGINT NOT NULL, daten TEXT NOT NULL
        )
    """)
    db_execute(cursor, """
        CREATE TABLE IF NOT EXISTS geraete_pruefregeln (
            geraet_id BIGINT NOT NULL REFERENCES geraete(id) ON DELETE CASCADE,
            position INTEGER NOT NULL, art TEXT NOT NULL, pruefstelle TEXT NOT NULL,
            frist TEXT NOT NULL, hinweise TEXT NOT NULL,
            PRIMARY KEY (geraet_id, position)
        )
    """)

    if USING_POSTGRES:
        db_execute(cursor, "ALTER TABLE geraete ADD COLUMN IF NOT EXISTS verfallsdatum TEXT")
    else:
        db_execute(cursor, "PRAGMA table_info(geraete)")
        if not any(row["name"] == "verfallsdatum" for row in cursor.fetchall()):
            db_execute(cursor, "ALTER TABLE geraete ADD COLUMN verfallsdatum TEXT")

    schema_id_typ = "SERIAL PRIMARY KEY" if USING_POSTGRES else "INTEGER PRIMARY KEY"
    db_execute(cursor, f"""
        CREATE TABLE IF NOT EXISTS pruefschemata (
            id {schema_id_typ}, name TEXT NOT NULL, kategorie TEXT NOT NULL,
            beschreibung TEXT, aktiv INTEGER NOT NULL DEFAULT 1,
            erstellt_am TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)
    db_execute(cursor, f"""
        CREATE TABLE IF NOT EXISTS pruefpunkte (
            id {schema_id_typ}, schema_id INTEGER NOT NULL REFERENCES pruefschemata(id) ON DELETE CASCADE,
            sortierung INTEGER NOT NULL DEFAULT 0, pruefpunkt TEXT NOT NULL,
            hinweis TEXT, pflichtfeld INTEGER NOT NULL DEFAULT 1
        )
    """)
    if USING_POSTGRES:
        db_execute(cursor, "ALTER TABLE pruefschemata ADD COLUMN IF NOT EXISTS excel_wehr_id INTEGER")
    else:
        db_execute(cursor, "PRAGMA table_info(pruefschemata)")
        if not any(row["name"] == "excel_wehr_id" for row in cursor.fetchall()):
            db_execute(cursor, "ALTER TABLE pruefschemata ADD COLUMN excel_wehr_id INTEGER")

    for spalte, typ in (("intervall_monate", "INTEGER"), ("letzte_pruefung", "TEXT")):
        if USING_POSTGRES:
            db_execute(cursor, f"ALTER TABLE geraete_pruefregeln ADD COLUMN IF NOT EXISTS {spalte} {typ}")
        else:
            db_execute(cursor, "PRAGMA table_info(geraete_pruefregeln)")
            if not any(row["name"] == spalte for row in cursor.fetchall()):
                db_execute(cursor, f"ALTER TABLE geraete_pruefregeln ADD COLUMN {spalte} {typ}")

    if USING_POSTGRES:
        db_execute(cursor, """
            DO $$
            BEGIN
                PERFORM pg_advisory_xact_lock(4761205);
                IF EXISTS (
                    SELECT 1 FROM pg_constraint
                    WHERE conrelid = to_regclass('kleidung')
                      AND conname = 'kleidung_status_check'
                      AND position('Vorgesehen' IN pg_get_constraintdef(oid)) = 0
                ) THEN
                    ALTER TABLE kleidung DROP CONSTRAINT kleidung_status_check;
                    ALTER TABLE kleidung ADD CONSTRAINT kleidung_status_check
                        CHECK (status IN ('Verfügbar', 'Ausgegeben', 'Zur Wäsche', 'Vorgesehen'));
                END IF;
            END $$;
        """)

    if USING_POSTGRES:
        db_execute(cursor, """
            DO $$
            BEGIN
                IF to_regclass('kleidungsarten') IS NOT NULL THEN
                    ALTER TABLE kleidungsarten ADD COLUMN IF NOT EXISTS wehr_id INTEGER REFERENCES wehren(id);
                    CREATE UNIQUE INDEX IF NOT EXISTS kleidungsarten_allgemein_name_idx
                        ON kleidungsarten (bezeichnung) WHERE wehr_id IS NULL;
                    CREATE UNIQUE INDEX IF NOT EXISTS kleidungsarten_wehr_name_idx
                        ON kleidungsarten (wehr_id, LOWER(bezeichnung)) WHERE wehr_id IS NOT NULL;
                    ALTER TABLE kleidungsarten DROP CONSTRAINT IF EXISTS kleidungsarten_bezeichnung_unique;
                END IF;
            END $$;
        """)
    else:
        db_execute(cursor, "PRAGMA table_info(kleidungsarten)")
        spalten = {row["name"] for row in cursor.fetchall()}
        if spalten:
            if "wehr_id" not in spalten:
                db_execute(cursor, "ALTER TABLE kleidungsarten ADD COLUMN wehr_id INTEGER REFERENCES wehren(id)")
            db_execute(cursor, """
                CREATE UNIQUE INDEX IF NOT EXISTS kleidungsarten_wehr_name_idx
                ON kleidungsarten (wehr_id, LOWER(bezeichnung)) WHERE wehr_id IS NOT NULL
            """)

    id_typ = "BIGSERIAL" if USING_POSTGRES else "INTEGER"
    db_execute(cursor, f"""
        CREATE TABLE IF NOT EXISTS maengelmeldungen (
            id {id_typ} PRIMARY KEY,
            meldungsschluessel TEXT NOT NULL UNIQUE,
            wehr_id BIGINT NOT NULL,
            geraet_id BIGINT NOT NULL,
            geraet_name TEXT NOT NULL,
            interne_nummer TEXT,
            melder TEXT NOT NULL,
            beschreibung TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'Offen'
                CHECK (status IN ('Offen', 'In Bearbeitung', 'Erledigt')),
            notiz TEXT NOT NULL DEFAULT '',
            bearbeiter TEXT,
            version INTEGER NOT NULL DEFAULT 0,
            erstellt_am TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """)
    db_execute(cursor, """
        CREATE INDEX IF NOT EXISTS maengelmeldungen_wehr_status_idx
        ON maengelmeldungen (wehr_id, status)
    """)
    db_execute(cursor, """
        CREATE TABLE IF NOT EXISTS maengel_empfaenger (
            wehr_id BIGINT NOT NULL,
            email TEXT NOT NULL,
            PRIMARY KEY (wehr_id, email)
        )
    """)
    db_execute(cursor, f"""
        CREATE TABLE IF NOT EXISTS maengel_mailversand (
            id {id_typ} PRIMARY KEY,
            meldung_id BIGINT NOT NULL REFERENCES maengelmeldungen(id),
            email TEXT NOT NULL,
            versuche INTEGER NOT NULL DEFAULT 0,
            gesperrt_bis BIGINT NOT NULL DEFAULT 0,
            gesendet_am BIGINT,
            UNIQUE (meldung_id, email)
        )
    """)

    db_execute(cursor, f"""
        CREATE TABLE IF NOT EXISTS maengel_kommentare (
            id {id_typ} PRIMARY KEY,
            meldung_id BIGINT NOT NULL REFERENCES maengelmeldungen(id) ON DELETE CASCADE,
            autor TEXT NOT NULL,
            text TEXT NOT NULL,
            erstellt_am TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """)
    db_execute(cursor, """
        CREATE INDEX IF NOT EXISTS maengel_kommentare_meldung_idx
        ON maengel_kommentare (meldung_id, id)
    """)

    db_execute(cursor, f"""
        CREATE TABLE IF NOT EXISTS wehrleitungsaufgaben (
            id {id_typ} PRIMARY KEY, wehr_id BIGINT NOT NULL,
            titel TEXT NOT NULL, beschreibung TEXT NOT NULL, erstellt_von TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'Offen' CHECK (status IN ('Offen', 'In Bearbeitung', 'Erledigt')),
            erstellt_am TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """)
    db_execute(cursor, f"""
        CREATE TABLE IF NOT EXISTS aufgaben_kommentare (
            id {id_typ} PRIMARY KEY, aufgabe_id BIGINT NOT NULL REFERENCES wehrleitungsaufgaben(id),
            autor TEXT NOT NULL, text TEXT NOT NULL, erstellt_am TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """)
    db_execute(cursor, f"""
        CREATE TABLE IF NOT EXISTS aufgaben_mailversand (
            id {id_typ} PRIMARY KEY, aufgabe_id BIGINT NOT NULL REFERENCES wehrleitungsaufgaben(id),
            email TEXT NOT NULL, versuche INTEGER NOT NULL DEFAULT 0,
            gesperrt_bis BIGINT NOT NULL DEFAULT 0, gesendet_am BIGINT,
            UNIQUE (aufgabe_id, email)
        )
    """)
    db_execute(cursor, "CREATE INDEX IF NOT EXISTS aufgaben_wehr_idx ON wehrleitungsaufgaben (wehr_id, id)")
    db_execute(cursor, "CREATE INDEX IF NOT EXISTS kommentare_aufgabe_idx ON aufgaben_kommentare (aufgabe_id, id)")

    if USING_POSTGRES:
        db_execute(cursor, "ALTER TABLE users ADD COLUMN IF NOT EXISTS email TEXT")
        db_execute(cursor, """
            ALTER TABLE maengelmeldungen ADD COLUMN IF NOT EXISTS objektart TEXT NOT NULL DEFAULT 'Gerät'
                CHECK (objektart IN ('Gerät', 'Fahrzeug', 'Kleidung'))
        """)
        db_execute(cursor, """
            DO $$
            BEGIN
                IF EXISTS (
                    SELECT 1 FROM pg_constraint
                    WHERE conrelid = 'maengelmeldungen'::regclass
                      AND conname = 'maengelmeldungen_objektart_check'
                      AND position('Kleidung' IN pg_get_constraintdef(oid)) = 0
                ) THEN
                    ALTER TABLE maengelmeldungen DROP CONSTRAINT maengelmeldungen_objektart_check;
                    ALTER TABLE maengelmeldungen ADD CONSTRAINT maengelmeldungen_objektart_check
                        CHECK (objektart IN ('Gerät', 'Fahrzeug', 'Kleidung'));
                END IF;
            END $$;
        """)
    else:
        db_execute(cursor, "PRAGMA table_info(users)")
        if not any(spalte["name"] == "email" for spalte in cursor.fetchall()):
            db_execute(cursor, "ALTER TABLE users ADD COLUMN email TEXT")
        db_execute(cursor, "SELECT sql FROM sqlite_master WHERE name = 'maengelmeldungen'")
        tabellendefinition = cursor.fetchone()["sql"]
        if "'Kleidung'" not in tabellendefinition:
            hat_objektart = "objektart" in tabellendefinition
            if hat_objektart:
                db_execute(cursor, "ALTER TABLE maengelmeldungen RENAME COLUMN objektart TO objektart_alt")
            db_execute(cursor, """
                ALTER TABLE maengelmeldungen ADD COLUMN objektart TEXT NOT NULL DEFAULT 'Gerät'
                    CHECK (objektart IN ('Gerät', 'Fahrzeug', 'Kleidung'))
            """)
            if hat_objektart:
                db_execute(cursor, "UPDATE maengelmeldungen SET objektart = objektart_alt")
                db_execute(cursor, "ALTER TABLE maengelmeldungen DROP COLUMN objektart_alt")

    admin_username = os.environ.get("ADMIN_USERNAME")
    admin_password = os.environ.get("ADMIN_PASSWORD")

    if admin_username and admin_password:
        db_execute(cursor, "SELECT id FROM users WHERE username = ?", (admin_username,))
        admin_vorhanden = cursor.fetchone()

        if not admin_vorhanden:
            from werkzeug.security import generate_password_hash

            db_execute(
                cursor,
                "INSERT INTO users (username, password_hash, role) VALUES (?, ?, ?)",
                (admin_username, generate_password_hash(admin_password), "admin")
            )

    verbindung.commit()
    verbindung.close()


initialisiere_datenbank()

@login_manager.user_loader
def load_user(user_id):
    return lade_user_nach_id(user_id)


GERAETE_ROLLEN = ("admin", "geraetewart")
KLEIDERKAMMER_ROLLEN = ("admin", "kleiderkammerwart")
PRUEFANSICHT_ROLLEN = (*GERAETE_ROLLEN, "wehrleitung", "benutzer", "user")
BENUTZERROLLEN = ("admin", "geraetewart", "kleiderkammerwart", "wehrleitung", "benutzer")


def rollen_required(*rollen, wehr_erforderlich=False):
    def decorator(f):
        @wraps(f)
        def decorated_function(*args, **kwargs):
            if not current_user.is_authenticated:
                return login_manager.unauthorized()

            if current_user.role not in rollen or not current_user.is_active:
                abort(403)

            if wehr_erforderlich and current_user.role != "admin" and not current_user.wehr_id:
                abort(403)

            return f(*args, **kwargs)
        return decorated_function
    return decorator


def admin_required(f):
    return rollen_required("admin")(f)


def geraetewart_required(f):
    return rollen_required(*GERAETE_ROLLEN, wehr_erforderlich=True)(f)


def kleiderkammer_required(f):
    return rollen_required(*KLEIDERKAMMER_ROLLEN, wehr_erforderlich=True)(f)


def lesend_mit_wehrleitung(*rollen):
    def decorator(f):
        @rollen_required(*rollen, "wehrleitung", wehr_erforderlich=True)
        @wraps(f)
        def nur_lesend(*args, **kwargs):
            if current_user.role == "wehrleitung" and request.method not in ("GET", "HEAD"):
                abort(403)
            return f(*args, **kwargs)
        return nur_lesend
    return decorator


def pruefansicht_required(f):
    return rollen_required(*PRUEFANSICHT_ROLLEN, wehr_erforderlich=True)(f)


class LoginForm(FlaskForm):
    username = StringField("Benutzername", validators=[DataRequired()])
    password = PasswordField("Passwort", validators=[DataRequired()])
    submit = SubmitField("Anmelden")

class BenutzerForm(FlaskForm):
    username = StringField("Benutzername", validators=[DataRequired()])
    password = PasswordField("Passwort")
    role = StringField("Rolle", validators=[DataRequired()])
    submit = SubmitField("Speichern")

def lade_geraete_aus_db():
    return lese_dataframe("SELECT * FROM geraete")

def lade_pruefstellen():
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, "SELECT name FROM pruefstellen ORDER BY name ASC")
    daten = cursor.fetchall()

    verbindung.close()

    return [row_get(eintrag, "name", 0) for eintrag in daten]

def lade_fahrzeugdaten(schluessel):
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, "SELECT * FROM fahrzeuge WHERE schluessel = ?", (schluessel,))
    fahrzeugdaten = cursor.fetchone()

    verbindung.close()
    return fahrzeugdaten

def lade_fahrzeuge_fuer_aktuelle_wehr():
    aktive_wehr = get_aktive_wehr_id()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    if aktive_wehr:
        db_execute(cursor, """
            SELECT *
            FROM fahrzeuge
            WHERE wehr_id = ?
              AND aktiv = 1
            ORDER BY name ASC
        """, (aktive_wehr,))
    else:
        db_execute(cursor, """
            SELECT *
            FROM fahrzeuge
            WHERE aktiv = 1
            ORDER BY name ASC
        """)

    fahrzeuge = cursor.fetchall()
    verbindung.close()

    return fahrzeuge

def lade_alle_wehren():
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, """
        SELECT id, name, kuerzel, aktiv
        FROM wehren
        WHERE aktiv = 1
        ORDER BY name ASC
    """)

    wehren = cursor.fetchall()
    verbindung.close()

    return wehren


def get_aktive_wehr_id():
    if not current_user.is_authenticated:
        return None

    if current_user.role == "admin":
        return session.get("aktive_wehr_id")

    return current_user.wehr_id

def wehr_filter_sql(tabellen_alias=""):
    aktive_wehr = get_aktive_wehr_id()

    if not aktive_wehr:
        return "", []

    prefix = f"{tabellen_alias}." if tabellen_alias else ""

    return f" WHERE {prefix}wehr_id = ?", [aktive_wehr]

def get_aktive_wehr_name():
    if not current_user.is_authenticated:
        return ""

    if current_user.role == "admin":
        aktive_id = session.get("aktive_wehr_id")

        if not aktive_id:
            return "Alle Wehren"

        verbindung = hole_db_verbindung()
        cursor = verbindung.cursor()

        db_execute(cursor, "SELECT name FROM wehren WHERE id = ?", (aktive_id,))
        wehr = cursor.fetchone()

        verbindung.close()

        if wehr:
            return wehr["name"]

        return "Alle Wehren"

    return current_user.wehr_name or "Keine Wehr zugeordnet"

def darf_geraet_sehen(geraet):
    if current_user.role == "admin":
        return True

    return str(geraet["wehr_id"]) == str(current_user.wehr_id)

def erstelle_pruefprotokoll_pdf(protokoll_id):
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, """
        SELECT 
            p.*,
            g.name AS geraet_name,
            g.interne_nummer,
            g.barcode,
            g.hersteller,
            g.fahrzeug,
            g.fachnummer,
            g.kategorie,
            w.name AS wehr_name,
            s.name AS schema_name
        FROM pruefprotokolle p
        JOIN geraete g ON p.geraet_id = g.id
        LEFT JOIN wehren w ON p.wehr_id = w.id
        LEFT JOIN pruefschemata s ON p.schema_id = s.id
        WHERE p.id = ?
    """, (protokoll_id,))
    protokoll = cursor.fetchone()

    db_execute(cursor, """
        SELECT *
        FROM pruefpunkt_ergebnisse
        WHERE protokoll_id = ?
        ORDER BY id ASC
    """, (protokoll_id,))
    pruefpunkte = cursor.fetchall()

    verbindung.close()

    ordner = BASIS_ORDNER / "static" / "pruefprotokolle"
    ordner.mkdir(parents=True, exist_ok=True)

    dateiname = f"pruefprotokoll_{protokoll_id}_{protokoll['interne_nummer']}.pdf"
    dateipfad = ordner / dateiname

    doc = SimpleDocTemplate(str(dateipfad), pagesize=A4)
    styles = getSampleStyleSheet()
    elemente = []

    wehr_name = protokoll["wehr_name"] or "Feuerwehr"
    pruefer = protokoll["pruefer"] or "-"
    hersteller = protokoll["hersteller"] or "-"

    elemente.append(
        Paragraph(
             f"<b>Prüfprotokoll – {wehr_name}</b>",
             styles["Title"]
        )
    )

    elemente.append(Spacer(1, 2))
    elemente.append(Paragraph("gemäß DGUV Grundsatz 305-002, aktualisierte Fassung 2021.12", styles["Heading2"]))
    elemente.append(Spacer(1, 6))


    kopf_daten = [
        ["Protokoll-Nr.", str(protokoll_id)],
        ["Gerät", protokoll["geraet_name"]],
        ["Hersteller", hersteller],
        ["Interne Nummer", protokoll["interne_nummer"]],
        ["Barcode", protokoll["barcode"]],
        ["Kategorie", protokoll["kategorie"]],
        ["Fahrzeug", protokoll["fahrzeug"]],
        ["Fachnummer", protokoll["fachnummer"]],
        ["Prüfschema", protokoll["schema_name"]],
        ["Prüfdatum", protokoll["pruefdatum"]],
        ["Nächste Prüfung", protokoll["ablaufdatum"]],
        ["Prüfstelle", protokoll["pruefstelle"]],
        ["Prüfer", pruefer],
        ["Ergebnis", protokoll["ergebnis"]],
    ]

    tabelle_kopf = Table(kopf_daten, colWidths=[130, 350])
    tabelle_kopf.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), colors.lightgrey),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
        ("PADDING", (0, 0), (-1, -1), 6),
    ]))
    elemente.append(tabelle_kopf)
    elemente.append(Spacer(1, 4))

    elemente.append(Paragraph("Prüfpunkte", styles["Heading2"]))

    pruefpunkt_daten = [["Prüfpunkt", "Status", "Bemerkung"]]

    for punkt in pruefpunkte:
        pruefpunkt_daten.append([
            Paragraph(str(punkt["pruefpunkt_text"] or ""), styles["BodyText"]),
            str(punkt["status"] or ""),
            Paragraph(str(punkt["bemerkung"] or ""), styles["BodyText"]),
        ])

    tabelle_punkte = Table(pruefpunkt_daten, colWidths=[260, 100, 120])
    tabelle_punkte.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("PADDING", (0, 0), (-1, -1), 6),
    ]))
    elemente.append(tabelle_punkte)
    elemente.append(Spacer(1, 4))

    elemente.append(Paragraph("Bemerkung", styles["Heading2"]))
    elemente.append(Paragraph(str(protokoll["bemerkung"] or "-"), styles["BodyText"]))
    elemente.append(Spacer(1, 20))

    unterschrift = Table([
        ["Prüfer / Prüfstelle", "Unterschrift"],
        ["", ""]
    ], colWidths=[240, 240], rowHeights=[24, 45])
    unterschrift.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
    ]))
    elemente.append(unterschrift)

    doc.build(elemente)

    storage_pfad = f"protokolle/{protokoll_id}/{dateiname}"
    cloud_url = lade_pdf_zu_supabase_hoch(dateipfad, storage_pfad)

    if cloud_url:
        pdf_url = cloud_url

        try:
            dateipfad.unlink()
        except Exception:
            pass
    else:
         pdf_url = url_for("static", filename=f"pruefprotokolle/{dateiname}")

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()
    db_execute(cursor, """
         UPDATE pruefprotokolle
         SET pdf_url = ?,
             pdf_dateiname = ?
         WHERE id = ?
    """, (pdf_url, dateiname, protokoll_id))
    verbindung.commit()
    verbindung.close()

    return pdf_url

def lade_pdf_zu_supabase_hoch(dateipfad, storage_pfad):
    supabase_url = os.environ.get("SUPABASE_URL")
    supabase_key = os.environ.get("SUPABASE_SERVICE_KEY")
    bucket_name = os.environ.get("SUPABASE_BUCKET", "pruefprotokolle")

    if not supabase_url or not supabase_key:
        return None

    upload_url = f"{supabase_url}/storage/v1/object/{bucket_name}/{storage_pfad}"

    headers = {
        "Authorization": f"Bearer {supabase_key}",
        "apikey": supabase_key,
        "Content-Type": "application/pdf",
        "x-upsert": "true",
    }

    with open(dateipfad, "rb") as datei:
        response = requests.post(upload_url, headers=headers, data=datei)

    if response.status_code not in (200, 201):
        print("Supabase Upload Fehler:", response.status_code, response.text)
        return None

    signed_url_api = f"{supabase_url}/storage/v1/object/sign/{bucket_name}/{storage_pfad}"

    signed_response = requests.post(
        signed_url_api,
        headers={
            "Authorization": f"Bearer {supabase_key}",
            "apikey": supabase_key,
            "Content-Type": "application/json",
        },
        json={"expiresIn": 60 * 60 * 24 * 365}
    )

    if signed_response.status_code != 200:
        print("Supabase Signed URL Fehler:", signed_response.status_code, signed_response.text)
        return None

    daten = signed_response.json()
    signed_url = daten.get("signedURL") or daten.get("signedUrl") or daten.get("signed_url")

    if signed_url and signed_url.startswith("/"):
        signed_url = supabase_url + "/storage/v1" + signed_url

    return signed_url

@app.context_processor
def inject_navigation_context():
    if current_user.is_authenticated:
        wehr_zugriff = current_user.role == "admin" or bool(current_user.wehr_id)
        geraete_bearbeiten = wehr_zugriff and current_user.role in GERAETE_ROLLEN
        wehrleitung_zugriff = wehr_zugriff and current_user.role == "wehrleitung"
        return {
            "geraete_bearbeiten": geraete_bearbeiten,
            "geraete_ansehen": geraete_bearbeiten or wehrleitung_zugriff,
            "wehrleitung_zugriff": wehrleitung_zugriff,
            "kleiderkammer_zugriff": wehr_zugriff and current_user.role in KLEIDERKAMMER_ROLLEN,
            "pruefungen_ansehen": wehr_zugriff and current_user.role in PRUEFANSICHT_ROLLEN,
            "alle_wehren": lade_alle_wehren() if current_user.role == "admin" else [],
            "aktive_wehr_id": get_aktive_wehr_id(),
            "aktive_wehr_name": get_aktive_wehr_name(),
            "nav_fahrzeuge": lade_fahrzeuge_fuer_aktuelle_wehr() if geraete_bearbeiten or wehrleitung_zugriff else [],
        }

    return {
        "alle_wehren": [],
        "aktive_wehr_id": None,
        "aktive_wehr_name": "",
        "nav_fahrzeuge": [],
    }

@app.route("/login", methods=["GET", "POST"])
def login():
    if current_user.is_authenticated:
        return redirect(url_for("startseite"))

    form = LoginForm()

    if form.validate_on_submit():
        username = form.username.data.strip()
        password = form.password.data

        user = lade_user_nach_username(username)

        if user and check_password_hash(user.password_hash, password):
            login_user(user)
            flash("Erfolgreich angemeldet.", "success")
            return redirect(url_for("startseite"))

        flash("Benutzername oder Passwort ist falsch.", "danger")

    return render_template("login.html", form=form)


@app.route("/logout", methods=["POST"])
@login_required
def logout():
    logout_user()
    flash("Du wurdest abgemeldet.", "info")
    return redirect(url_for("login"))

def normalisierte_benutzer_email():
    email = request.form.get("email", "").strip()
    if not email:
        return None
    return validate_email(email, check_deliverability=False, allow_smtputf8=False).normalized


def sperre_maengel_empfaenger_wehr(cursor, role, email, aktiv, wehr_id):
    if USING_POSTGRES and role == "geraetewart" and email and aktiv:
        db_execute(cursor, "SELECT id FROM wehren WHERE id = ? FOR NO KEY UPDATE", (wehr_id,))


def pruefe_maengel_empfaengerlimit(cursor, role, email, aktiv, wehr_id):
    if role != "geraetewart" or not email or not aktiv:
        return
    db_execute(cursor, """
        SELECT COUNT(DISTINCT LOWER(email)) AS anzahl FROM users
        WHERE wehr_id = ? AND role = 'geraetewart'
          AND LOWER(CAST(is_active AS TEXT)) IN ('true', 't', '1') AND email IS NOT NULL
    """, (wehr_id,))
    if cursor.fetchone()["anzahl"] > 4:
        raise ValueError("Für diese Wehr sind bereits vier Empfänger für Mängelmeldungen hinterlegt.")


@app.route("/benutzer")
@login_required
@admin_required
def benutzer_liste():
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, """
        SELECT 
            u.id,
            u.username,
            u.email,
            u.role,
            u.is_active,
            u.created_at,
            w.name AS wehr_name
        FROM users u
        LEFT JOIN wehren w ON u.wehr_id = w.id
        ORDER BY u.username ASC
    """)

    benutzer = cursor.fetchall()
    db_execute(cursor, """
        SELECT e.email, w.name AS wehr_name FROM maengel_empfaenger e
        JOIN wehren w ON w.id = e.wehr_id
        WHERE NOT EXISTS (
            SELECT 1 FROM users u WHERE u.wehr_id = e.wehr_id AND u.role = 'geraetewart'
                AND LOWER(CAST(u.is_active AS TEXT)) IN ('true', 't', '1')
                AND LOWER(u.email) = LOWER(e.email)
        )
        ORDER BY w.name, e.email
    """)
    fruehere_empfaenger = cursor.fetchall()
    verbindung.close()

    return render_template("benutzer.html", benutzer=benutzer, fruehere_empfaenger=fruehere_empfaenger)


@app.route("/benutzer/neu", methods=["GET", "POST"])
@login_required
@admin_required
def benutzer_neu():
    form = BenutzerForm()

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "").strip()
        role = request.form.get("role", "benutzer").strip()
        is_active = 1 if request.form.get("is_active") == "1" else 0
        wehr_id = request.form.get("wehr_id") or None

        if username and password and role in BENUTZERROLLEN and wehr_id:
            from werkzeug.security import generate_password_hash

            verbindung = hole_db_verbindung()
            cursor = verbindung.cursor()

            try:
                email = normalisierte_benutzer_email()
                if role == "wehrleitung" and is_active and not email:
                    raise ValueError("Für eine aktive Wehrleitung ist eine E-Mail-Adresse erforderlich.")
                sperre_maengel_empfaenger_wehr(cursor, role, email, is_active, wehr_id)
                db_execute(cursor, """
                    INSERT INTO users (username, password_hash, role, is_active, wehr_id, email)
                    VALUES (?, ?, ?, ?, ?, ?)
                """, (
                    username,
                    generate_password_hash(password),
                    role,
                    is_active,
                    wehr_id,
                    email,
                ))
                pruefe_maengel_empfaengerlimit(cursor, role, email, is_active, wehr_id)

                verbindung.commit()
                flash("Benutzer wurde angelegt.", "success")
                return redirect(url_for("benutzer_liste"))

            except EmailNotValidError:
                verbindung.rollback()
                flash("Bitte gib eine gültige E-Mail-Adresse ein.", "danger")
            except ValueError as fehler:
                verbindung.rollback()
                flash(str(fehler), "danger")
            except Exception:
                verbindung.rollback()
                flash("Benutzer konnte nicht angelegt werden. Existiert der Name bereits?", "danger")

            finally:
                verbindung.close()
        else:
            flash("Bitte Benutzername, Passwort, gültige Rolle und Wehr angeben.", "danger")

    return render_template(
        "benutzer_neu.html",
        form=form,
        wehren=lade_alle_wehren()
    )


@app.route("/benutzer/<int:id>/bearbeiten", methods=["GET", "POST"])
@login_required
@admin_required
def benutzer_bearbeiten(id):
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, """
        SELECT id, username, role, is_active, wehr_id, created_at, email
        FROM users
        WHERE id = ?
    """, (id,))
    benutzer = cursor.fetchone()

    if not benutzer:
        verbindung.close()
        return "Benutzer nicht gefunden."

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        role = request.form.get("role", "benutzer").strip()
        wehr_id = request.form.get("wehr_id") or None
        is_active = 1 if request.form.get("is_active") == "1" else 0

        if not username:
            verbindung.close()
            flash("Benutzername darf nicht leer sein.", "danger")
            return redirect(url_for("benutzer_bearbeiten", id=id))

        if role not in BENUTZERROLLEN:
            verbindung.close()
            flash("Ungültige Rolle.", "danger")
            return redirect(url_for("benutzer_bearbeiten", id=id))

        if not wehr_id:
            verbindung.close()
            flash("Bitte eine Wehr auswählen.", "danger")
            return redirect(url_for("benutzer_bearbeiten", id=id))

        try:
            email = normalisierte_benutzer_email() if "email" in request.form else benutzer["email"]
            if role == "wehrleitung" and is_active and not email:
                raise ValueError("Für eine aktive Wehrleitung ist eine E-Mail-Adresse erforderlich.")
            sperre_maengel_empfaenger_wehr(cursor, role, email, is_active, wehr_id)
            db_execute(cursor, """
                UPDATE users
                SET username = ?,
                    role = ?,
                    wehr_id = ?,
                    is_active = ?,
                    email = ?
                WHERE id = ?
            """, (
                username,
                role,
                wehr_id,
                is_active,
                email,
                id
            ))
            pruefe_maengel_empfaengerlimit(cursor, role, email, is_active, wehr_id)

            verbindung.commit()
            flash("Benutzer wurde aktualisiert.", "success")
            return redirect(url_for("benutzer_liste"))

        except EmailNotValidError:
            verbindung.rollback()
            flash("Bitte gib eine gültige E-Mail-Adresse ein.", "danger")
        except ValueError as fehler:
            verbindung.rollback()
            flash(str(fehler), "danger")
        except Exception:
            verbindung.rollback()
            flash("Benutzer konnte nicht gespeichert werden. Existiert der Benutzername bereits?", "danger")

        finally:
            verbindung.close()

    verbindung.close()

    return render_template(
        "benutzer_bearbeiten.html",
        benutzer=benutzer,
        wehren=lade_alle_wehren()
    )

@app.route("/benutzer/<int:id>/passwort", methods=["GET", "POST"])
@login_required
@admin_required
def benutzer_passwort(id):
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, "SELECT id, username FROM users WHERE id = ?", (id,))
    benutzer = cursor.fetchone()

    if not benutzer:
        verbindung.close()
        return "Benutzer nicht gefunden."

    if request.method == "POST":
        neues_passwort = request.form.get("password", "").strip()
        passwort_wiederholen = request.form.get("password_wiederholen", "").strip()

        if not neues_passwort:
            flash("Bitte ein neues Passwort eingeben.", "danger")
            verbindung.close()
            return redirect(url_for("benutzer_passwort", id=id))

        if neues_passwort != passwort_wiederholen:
            flash("Die Passwörter stimmen nicht überein.", "danger")
            verbindung.close()
            return redirect(url_for("benutzer_passwort", id=id))

        from werkzeug.security import generate_password_hash

        db_execute(cursor, """
            UPDATE users
            SET password_hash = ?
            WHERE id = ?
        """, (
            generate_password_hash(neues_passwort),
            id
        ))

        verbindung.commit()
        verbindung.close()

        flash("Passwort wurde neu gesetzt.", "success")
        return redirect(url_for("benutzer_liste"))

    verbindung.close()

    return render_template("benutzer_passwort.html", benutzer=benutzer)



def lade_import_schema_katalog(cursor, wehr_id):
    """Index für wortgleiche Prüfpunkte in bestehenden und importierten Schemata."""
    db_execute(cursor, """
        SELECT s.id, s.name, s.kategorie, s.beschreibung, p.pruefpunkt
        FROM pruefschemata s
        JOIN pruefpunkte p ON p.schema_id = s.id
        WHERE s.aktiv = 1 AND (s.excel_wehr_id IS NULL OR s.excel_wehr_id = ?)
        ORDER BY s.id, p.sortierung, p.id
    """, (wehr_id,))
    schemata = {}
    for zeile in cursor.fetchall():
        schema = schemata.setdefault(zeile["id"], (dict(zeile), []))
        schema[1].append(zeile["pruefpunkt"])
    katalog = {}
    for schema, punkte in schemata.values():
        katalog.setdefault((schema["kategorie"], tuple(punkte)), schema)
    return katalog


def sichere_import_schema(cursor, katalog, wehr_id, kategorie, name, punkte):
    if not punkte:
        return None
    kategorie = kategorie or ""
    schluessel = (kategorie, punkte)
    if schluessel not in katalog:
        titel = f"Externer Prüfnachweis – {kategorie or 'Geräte'}" if punkte == (EXTERNE_PRUEFUNG,) else f"{name} – Prüfplanung"
        beschreibung = "Aus den Prüfpunkten der Geräte-Prüfplanung übernommen."
        db_execute(cursor, """
            INSERT INTO pruefschemata (name, kategorie, beschreibung, aktiv, excel_wehr_id)
            VALUES (?, ?, ?, 1, ?) RETURNING id
        """, (titel, kategorie, beschreibung, wehr_id))
        schema_id = cursor.fetchone()["id"]
        params = [(schema_id, nr, punkt) for nr, punkt in enumerate(punkte, 1)]
        sql = "INSERT INTO pruefpunkte (schema_id, sortierung, pruefpunkt, pflichtfeld) VALUES (?, ?, ?, 1)"
        cursor.executemany(sql.replace("?", "%s") if USING_POSTGRES else sql, params)
        katalog[schluessel] = dict(id=schema_id, name=titel, kategorie=kategorie, beschreibung=beschreibung)
    return katalog[schluessel]


def wehr_fuer_pruefschema():
    return None if current_user.role == "admin" else current_user.wehr_id


def pruefschema_zugriff(cursor, schema_id):
    db_execute(cursor, "SELECT excel_wehr_id FROM pruefschemata WHERE id = ?", (schema_id,))
    zeile = cursor.fetchone()
    if not zeile:
        cursor.connection.close()
        abort(404)
    if zeile["excel_wehr_id"] is not None and current_user.role != "admin":
        if str(zeile["excel_wehr_id"]) != str(current_user.wehr_id):
            cursor.connection.close()
            abort(403)


@app.route("/pruefschemata")
@login_required
@lesend_mit_wehrleitung(*GERAETE_ROLLEN)
def pruefschemata_liste():
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, """
        SELECT id, name, kategorie, beschreibung, aktiv, erstellt_am, excel_wehr_id
        FROM pruefschemata
        WHERE excel_wehr_id IS NULL OR excel_wehr_id = ? OR ? = 'admin'
        ORDER BY kategorie ASC, name ASC
    """, (wehr_fuer_pruefschema(), current_user.role))
    schemata = cursor.fetchall()
    verbindung.close()

    return render_template("pruefschemata.html", schemata=schemata)


@app.route("/pruefschemata/neu", methods=["GET", "POST"])
@login_required
@geraetewart_required
def pruefschema_neu():
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        kategorie = request.form.get("kategorie", "").strip()
        beschreibung = request.form.get("beschreibung", "").strip()
        aktiv = 1 if request.form.get("aktiv") == "1" else 0

        if not name or not kategorie:
            flash("Name und Kategorie sind Pflichtfelder.", "danger")
            return redirect(url_for("pruefschema_neu"))

        verbindung = hole_db_verbindung()
        cursor = verbindung.cursor()

        db_execute(cursor, """
            INSERT INTO pruefschemata (name, kategorie, beschreibung, aktiv)
            VALUES (?, ?, ?, ?)
        """, (name, kategorie, beschreibung, aktiv))

        verbindung.commit()
        verbindung.close()

        flash("Prüfschema wurde angelegt.", "success")
        return redirect(url_for("pruefschemata_liste"))

    df = lade_geraete_aus_db()
    kategorien = sorted([k for k in df["kategorie"].dropna().unique() if str(k).strip() != ""])

    return render_template("pruefschema_neu.html", kategorien=kategorien)


@app.route("/pruefschemata/<int:id>")
@login_required
@lesend_mit_wehrleitung(*GERAETE_ROLLEN)
def pruefschema_detail(id):
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()
    pruefschema_zugriff(cursor, id)

    db_execute(cursor, """
        SELECT id, name, kategorie, beschreibung, aktiv, erstellt_am
        FROM pruefschemata
        WHERE id = ?
    """, (id,))
    schema = cursor.fetchone()

    if not schema:
        verbindung.close()
        return "Prüfschema nicht gefunden."

    db_execute(cursor, """
        SELECT id, schema_id, sortierung, pruefpunkt, hinweis, pflichtfeld
        FROM pruefpunkte
        WHERE schema_id = ?
        ORDER BY sortierung ASC, id ASC
    """, (id,))
    pruefpunkte = cursor.fetchall()

    verbindung.close()

    return render_template(
        "pruefschema_detail.html",
        schema=schema,
        pruefpunkte=pruefpunkte
    )


@app.route("/pruefschemata/<int:id>/bearbeiten", methods=["GET", "POST"])
@login_required
@geraetewart_required
def pruefschema_bearbeiten(id):
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()
    pruefschema_zugriff(cursor, id)

    if request.method == "POST":
        name = request.form.get("name", "").strip()
        kategorie = request.form.get("kategorie", "").strip()
        beschreibung = request.form.get("beschreibung", "").strip()
        aktiv = 1 if request.form.get("aktiv") == "1" else 0

        db_execute(cursor, """
            UPDATE pruefschemata
            SET name = ?,
                kategorie = ?,
                beschreibung = ?,
                aktiv = ?
            WHERE id = ?
        """, (name, kategorie, beschreibung, aktiv, id))

        verbindung.commit()
        verbindung.close()

        flash("Prüfschema wurde aktualisiert.", "success")
        return redirect(url_for("pruefschema_detail", id=id))

    db_execute(cursor, """
        SELECT id, name, kategorie, beschreibung, aktiv
        FROM pruefschemata
        WHERE id = ?
    """, (id,))
    schema = cursor.fetchone()
    verbindung.close()

    if not schema:
        return "Prüfschema nicht gefunden."

    df = lade_geraete_aus_db()
    kategorien = sorted([k for k in df["kategorie"].dropna().unique() if str(k).strip() != ""])

    return render_template("pruefschema_bearbeiten.html", schema=schema, kategorien=kategorien)


@app.route("/pruefschemata/<int:schema_id>/pruefpunkt/neu", methods=["GET", "POST"])
@login_required
@geraetewart_required
def pruefpunkt_neu(schema_id):
    if request.method == "POST":
        sortierung = request.form.get("sortierung", "0")
        pruefpunkt = request.form.get("pruefpunkt", "").strip()
        hinweis = request.form.get("hinweis", "").strip()
        pflichtfeld = 1 if request.form.get("pflichtfeld") == "1" else 0

        try:
            sortierung = int(sortierung)
        except ValueError:
            sortierung = 0

        if not pruefpunkt:
            flash("Prüfpunkt ist ein Pflichtfeld.", "danger")
            return redirect(url_for("pruefpunkt_neu", schema_id=schema_id))

        verbindung = hole_db_verbindung()
        cursor = verbindung.cursor()
        pruefschema_zugriff(cursor, schema_id)

        db_execute(cursor, """
            INSERT INTO pruefpunkte (schema_id, sortierung, pruefpunkt, hinweis, pflichtfeld)
            VALUES (?, ?, ?, ?, ?)
        """, (schema_id, sortierung, pruefpunkt, hinweis, pflichtfeld))

        verbindung.commit()
        verbindung.close()

        flash("Prüfpunkt wurde angelegt.", "success")
        return redirect(url_for("pruefschema_detail", id=schema_id))

    verbindung = hole_db_verbindung()
    try:
        pruefschema_zugriff(verbindung.cursor(), schema_id)
    finally:
        verbindung.close()
    return render_template("pruefpunkt_neu.html", schema_id=schema_id)


@app.route("/pruefpunkt/<int:id>/bearbeiten", methods=["GET", "POST"])
@login_required
@geraetewart_required
def pruefpunkt_bearbeiten(id):
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()
    db_execute(cursor, "SELECT schema_id FROM pruefpunkte WHERE id = ?", (id,))
    zuordnung = cursor.fetchone()
    if not zuordnung:
        verbindung.close()
        abort(404)
    pruefschema_zugriff(cursor, zuordnung["schema_id"])

    if request.method == "POST":
        sortierung = request.form.get("sortierung", "0")
        pruefpunkt = request.form.get("pruefpunkt", "").strip()
        hinweis = request.form.get("hinweis", "").strip()
        pflichtfeld = 1 if request.form.get("pflichtfeld") == "1" else 0

        try:
            sortierung = int(sortierung)
        except ValueError:
            sortierung = 0

        db_execute(cursor, """
            UPDATE pruefpunkte
            SET sortierung = ?,
                pruefpunkt = ?,
                hinweis = ?,
                pflichtfeld = ?
            WHERE id = ?
        """, (sortierung, pruefpunkt, hinweis, pflichtfeld, id))

        verbindung.commit()

        db_execute(cursor, "SELECT schema_id FROM pruefpunkte WHERE id = ?", (id,))
        punkt = cursor.fetchone()
        verbindung.close()

        return redirect(url_for("pruefschema_detail", id=punkt["schema_id"]))

    db_execute(cursor, """
        SELECT id, schema_id, sortierung, pruefpunkt, hinweis, pflichtfeld
        FROM pruefpunkte
        WHERE id = ?
    """, (id,))
    punkt = cursor.fetchone()
    verbindung.close()

    if not punkt:
        return "Prüfpunkt nicht gefunden."

    return render_template("pruefpunkt_bearbeiten.html", punkt=punkt)

@app.route("/handbuch")
@login_required
def handbuch():
    return render_template("handbuch.html")


@app.route("/")
@login_required
def startseite():
    aktive_wehr = get_aktive_wehr_id()
    if current_user.role != "admin" and not aktive_wehr:
        return render_template("start.html")

    offene_maengel = None
    if current_user.role in MAENGEL_BEARBEITER_ROLLEN:
        sql = "SELECT COUNT(*) AS anzahl FROM maengelmeldungen m WHERE m.status <> 'Erledigt'"
        offene_maengel = int(lese_dataframe(
            sql + maengel_bearbeitungsfilter() + (" AND m.wehr_id = ?" if aktive_wehr else ""),
            (aktive_wehr,) if aktive_wehr else (),
        ).iloc[0]["anzahl"])

    if current_user.role not in PRUEFANSICHT_ROLLEN:
        return render_template("start.html", offene_maengel=offene_maengel)

    wehr_filter, params = wehr_filter_sql("g")
    aktiv = "LOWER(CAST(g.aktiv AS TEXT)) IN ('true', 't', '1')"
    filter_sql = f"{wehr_filter} AND {aktiv}" if wehr_filter else f" WHERE {aktiv}"
    verbindung = hole_db_verbindung()
    try:
        cursor = verbindung.cursor()
        db_execute(cursor, """
            SELECT g.id, g.name, g.interne_nummer, g.fahrzeug, g.fachnummer,
                   g.verfallsdatum, g.pruefstatus
            FROM geraete g
        """ + filter_sql, params)
        geraete = {r["id"]: dict(r) for r in cursor.fetchall()}
        db_execute(cursor, """
            SELECT r.geraet_id, r.frist, r.intervall_monate, r.letzte_pruefung
            FROM geraete_pruefregeln r JOIN geraete g ON g.id = r.geraet_id
        """ + filter_sql + " ORDER BY r.geraet_id, r.position", params)
        regeln = cursor.fetchall()
    finally:
        verbindung.close()

    fristen = {}
    for regel in regeln:
        if regel["geraet_id"] in geraete and (datum := naechste_faelligkeit(regel)):
            fristen.setdefault(regel["geraet_id"], []).append((datum, "Prüfung", regel["frist"]))
    for geraet in geraete.values():
        if datum := iso_pruefdatum(geraet["verfallsdatum"]):
            fristen.setdefault(geraet["id"], []).append((datum, "Verfall", ""))

    termine = []
    for geraet_id, eintraege in fristen.items():
        datum = min(eintrag[0] for eintrag in eintraege)
        termine.append(dict(geraete[geraet_id], datum=datum,
                            anlaesse=[(art, text) for tag, art, text in eintraege if tag == datum]))
    termine.sort(key=lambda t: (t["datum"], t["id"]))

    heute = date.today()
    vorschau_bis = addiere_kalendermonate(heute, 3)
    ueberfaellig = sum(t["datum"] < heute for t in termine)
    sichtbar = [t for t in termine if t["datum"] <= vorschau_bis]

    return render_template(
        "start.html",
        offene_maengel=offene_maengel,
        anzahl_rot=ueberfaellig,
        anzahl_gelb=len(sichtbar) - ueberfaellig,
        anzahl_gruen=len(termine) - len(sichtbar),
        anzahl_blau=sum(g["pruefstatus"] == "in Prüfung" for g in geraete.values()),
        naechste_pruefungen=sichtbar[:10],
    )


ATEMSCHUTZ_KATEGORIE = "Atemschutzgerät"
ATEMSCHUTZ_TYPEN = {
    "vollmaske": ("Vollmasken", r"vollmasken?"),
    "filter": ("Filter", r"filter"),
    "fluchthaube": ("Fluchthauben", r"fluchthauben?"),
    "lungenautomat": ("Lungenautomaten", r"lungenautomat(?:en)?"),
    "druckgasbehaelter": ("Druckgasbehälter", r"druckgasbeh(?:ä|ae)lter(?:n)?"),
}


def exportiere_geraete_excel(daten):
    spalten = (
        ("Geräte-ID", "id", 12),
        ("Wehr", "wehr_name", 23),
        ("Interne Nummer", "interne_nummer", 18),
        ("Barcode", "barcode", 19),
        ("Gerät", "name", 34),
        ("Hersteller", "hersteller", 20),
        ("Kategorie", "kategorie", 24),
        ("Standort", "fahrzeug", 26),
        ("Fachnummer", "fachnummer", 17),
        ("Anzahl", "anzahl", 10),
        ("Letzte Prüfung", "pruefdatum", 18),
        ("Ablaufdatum", "ablaufdatum", 17),
        ("Verfallsdatum", "verfallsdatum", 17),
        ("Prüfstatus", "pruefstatus", 18),
        ("Bisherige Prüfstelle", "pruefstelle", 24),
        ("Prüfart (intern / extern)", None, 25),
        ("Vorgesehene Prüfstelle", None, 27),
        ("Prüffrist / Anlass", None, 22),
        ("Prüfpunkte / Hinweise", None, 36),
    )
    wehr_namen = {int(wehr["id"]): wehr["name"] for wehr in lade_alle_wehren()}

    mappe = Workbook()
    blatt = mappe.active
    blatt.title = "Geräte und Prüfplanung"
    blatt.append([titel for titel, _, _ in spalten])
    for nummer, (_, feld, breite) in enumerate(spalten, start=1):
        blatt.column_dimensions[get_column_letter(nummer)].width = breite
        kopf = blatt.cell(row=1, column=nummer)
        kopf.fill = PatternFill("solid", fgColor="456DAA" if feld is not None else "27675F")
        kopf.font = Font(bold=True, color="FFFFFF")

    for zeile, geraet in enumerate(daten, start=2):
        for nummer, (_, feld, _) in enumerate(spalten, start=1):
            if feld is None:
                continue
            if feld == "wehr_name":
                wehr_id = geraet.get("wehr_id")
                wert = wehr_namen.get(int(wehr_id)) if pd.notna(wehr_id) else None
            else:
                wert = geraet.get(feld)
            if pd.isna(wert):
                continue
            zelle = blatt.cell(row=zeile, column=nummer)
            if feld in ("id", "anzahl") and isinstance(wert, (int, float)):
                zelle.value = wert
            else:
                # Kennungen und freie Texte als Text speichern, auch wenn sie mit '=' beginnen.
                zelle.value = str(wert)
                zelle.data_type = "s"

    blatt.freeze_panes = "A2"
    blatt.auto_filter.ref = blatt.dimensions
    datei = BytesIO()
    mappe.save(datei)
    datei.seek(0)
    return send_file(
        datei,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="Geraete-Pruefplanung.xlsx",
    )


@app.route("/geraete")
@app.route("/geraete/lager", defaults={"lager": True}, endpoint="geraetelager")
@app.route("/atemschutz", defaults={"atemschutz": True}, endpoint="atemschutz")
@lesend_mit_wehrleitung(*GERAETE_ROLLEN)
def geraete(lager=False, atemschutz=False):
    df = lade_geraete_aus_db()

    aktive_wehr = get_aktive_wehr_id()

    if aktive_wehr and "wehr_id" in df.columns:
        df["wehr_id"] = pd.to_numeric(df["wehr_id"], errors="coerce")
        df = df[df["wehr_id"] == int(aktive_wehr)]

    if "aktiv" in df.columns:
        df = df[df["aktiv"].astype(str).str.lower().isin(["true", "t", "1"])]

    fahrzeug = "Lager" if lager else request.args.get("fahrzeug", "")
    kategorie = ATEMSCHUTZ_KATEGORIE if atemschutz else request.args.get("kategorie", "")
    atemschutz = atemschutz or (not lager and kategorie == ATEMSCHUTZ_KATEGORIE)
    suche = request.args.get("suche", "").strip()
    geraetetyp = request.args.get("typ", "") if atemschutz else ""
    if geraetetyp not in ATEMSCHUTZ_TYPEN:
        geraetetyp = ""

    if atemschutz:
        df = df[df["kategorie"] == ATEMSCHUTZ_KATEGORIE]
    alle_fahrzeuge = sorted(df["fahrzeug"].dropna().unique())
    alle_kategorien = sorted(df["kategorie"].dropna().unique())

    if fahrzeug:
        df = df[df["fahrzeug"] == fahrzeug]
    if kategorie and not atemschutz:
        df = df[df["kategorie"] == kategorie]
    if geraetetyp:
        muster = ATEMSCHUTZ_TYPEN[geraetetyp][1]
        df = df[df["name"].fillna("").str.casefold().str.contains(rf"\b{muster}\b", na=False)]

    if suche:
        suchtext = suche.lower()
        df = df[
            df["interne_nummer"].astype(str).str.lower().str.contains(suchtext, na=False, regex=False) |
            df["name"].astype(str).str.lower().str.contains(suchtext, na=False, regex=False) |
            df["kategorie"].astype(str).str.lower().str.contains(suchtext, na=False, regex=False) |
            df["fahrzeug"].astype(str).str.lower().str.contains(suchtext, na=False, regex=False) |
            df["fachnummer"].astype(str).str.lower().str.contains(suchtext, na=False, regex=False) |
            df["bemerkung"].astype(str).str.lower().str.contains(suchtext, na=False, regex=False) |
            df["hersteller"].astype(str).str.lower().str.contains(suchtext, na=False, regex=False) |
            df["barcode"].astype(str).str.lower().str.contains(suchtext, na=False, regex=False)
        ]

    daten = df.to_dict(orient="records")
    if request.args.get("export") == "xlsx":
        return exportiere_geraete_excel(daten)

    return render_template(
        "geraete.html",
        lager=lager,
        atemschutz=atemschutz,
        atemschutz_typen=ATEMSCHUTZ_TYPEN,
        geraetetyp=geraetetyp,
        daten=daten,
        fahrzeug=fahrzeug,
        kategorie=kategorie,
        suche=suche,
        fahrzeuge=alle_fahrzeuge,
        kategorien=alle_kategorien
    )

@app.route("/geraete/excel/vorlage")
@geraetewart_required
def geraete_excel_vorlage():
    return send_file(baue_excel_vorlage(),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="Geraete-Importvorlage.xlsx")


@app.route("/geraete/excel", methods=["GET", "POST"])
@geraetewart_required
def geraete_excel():
    wehr_id = get_aktive_wehr_id()
    if not wehr_id:
        flash("Bitte zuerst die Zielwehr auswählen.", "danger")
        return redirect(url_for("geraete"))
    db = hole_db_verbindung()
    try:
        cur = db.cursor()
        speichern = request.form.get("aktion") == "speichern"
        if speichern and not USING_POSTGRES:
            cur.execute("BEGIN IMMEDIATE")
        sperre = " FOR UPDATE" if speichern and USING_POSTGRES else ""
        db_execute(cur, "SELECT id, name FROM wehren WHERE id = ? AND aktiv = 1" + sperre, (wehr_id,))
        wehr = cur.fetchone()
        if not wehr:
            abort(404)
        if request.method == "GET":
            return render_template("geraete_excel.html", wehr=wehr)
        db_execute(cur, "SELECT id, name, schluessel, typ FROM fahrzeuge WHERE wehr_id = ? AND aktiv = 1 ORDER BY name, id", (wehr_id,))
        fahrzeuge = [dict(r) for r in cur.fetchall()]
        db_execute(cur, """SELECT id, name, kategorie, fahrzeug, fachnummer, interne_nummer, barcode, aktiv, verfallsdatum
                           FROM geraete WHERE wehr_id = ? ORDER BY id""", (wehr_id,))
        bestand = [dict(r) for r in cur.fetchall()]
        jetzt = int(time())
        db_execute(cur, "DELETE FROM geraete_excel_vorschauen WHERE ablauf < ?", (jetzt,))
        token = request.form.get("token", "")
        if speichern:
            db_execute(cur, """SELECT daten FROM geraete_excel_vorschauen
                               WHERE token = ? AND benutzer_id = ? AND wehr_id = ?""" + sperre,
                       (token, current_user.id, wehr_id))
            gespeichert = cur.fetchone()
            if not gespeichert:
                raise ValueError("Die Vorschau ist abgelaufen. Bitte die Datei erneut hochladen.")
            daten = json.loads(gespeichert["daten"])
            if daten["bestand"] != bestand or daten["fahrzeuge"] != fahrzeuge:
                raise ValueError("Der Bestand hat sich seit der Vorschau geändert. Bitte erneut hochladen.")
            mode, zeilen = daten["modus"], daten["zeilen"]
        else:
            mode = request.form.get("modus")
            datei = request.files.get("datei")
            if mode not in ("update", "vorlage", "verfall"):
                raise ValueError("Bitte einen Importmodus auswählen.")
            if datei is None:
                raise ValueError("Es wurde keine Datei übertragen. Bitte die XLSX-Datei erneut auswählen.")
            zeilen = lies_geraete_import(datei.stream, vorlage=mode == "vorlage")

        aktive_geraete = {str(r["id"]): r for r in bestand if r["aktiv"]}
        ids = Counter(normalisiere_geraete_id(z.get("id")) for z in zeilen)
        vorhandene_namen = {(r["name"] or "").strip().casefold() for r in bestand}
        for z in zeilen:
            z["ziel_id"] = normalisiere_geraete_id(z.get("id"))
            ziel = aktive_geraete.get(z["ziel_id"])
            z["name_abweichend"] = False
            z["hinweis"] = ""
            z["regelvorschau"] = pruefregeln(z)
            if mode == "vorlage":
                z["fehler"] = ""
                z["hinweis"] = "Ähnlicher Gerätename bereits vorhanden." if z["name"].casefold() in vorhandene_namen else ""
                continue
            if not z["ziel_id"]:
                z["fehler"] = "Geräte-ID fehlt oder ist keine positive Ganzzahl."
            elif ids[z["ziel_id"]] != 1:
                z["fehler"] = "Geräte-ID kommt mehrfach in der Excel vor."
            elif not ziel:
                z["fehler"] = "Geräte-ID gehört keinem aktiven Gerät dieser Wehr."
            elif z.get("wehr", "").casefold() != wehr["name"].casefold():
                z["fehler"] = "Die Wehr in der Excel stimmt nicht mit der Zielwehr überein."
            elif mode == "verfall" and not z.get("verfallsdatum"):
                z["fehler"] = "Kein Verfallsdatum in der Excel eingetragen."
            else:
                z["fehler"] = ""
                bestandsname = ziel["name"] or ""
                if bestandsname.strip().casefold() != z["name"].casefold():
                    z["name_abweichend"] = True
                    z["hinweis"] = f"Name im Bestand: {bestandsname or 'ohne Namen'}. Bitte Zeile nur auswählen, wenn die Zuordnung stimmt."
        standorte = sorted({z.get("standort", "").strip() for z in zeilen})
        if not speichern:
            token = token_urlsafe(24)
            daten = json.dumps(dict(modus=mode, zeilen=zeilen, fahrzeuge=fahrzeuge, bestand=bestand), default=str)
            db_execute(cur, """INSERT INTO geraete_excel_vorschauen (token, benutzer_id, wehr_id, ablauf, daten)
                               VALUES (?, ?, ?, ?, ?)""", (token, current_user.id, wehr_id, jetzt + 1800, daten))
            db.commit()
            return render_template("geraete_excel.html", wehr=wehr, zeilen=zeilen, modus=mode,
                                   token=token, standorte=standorte, fahrzeuge=fahrzeuge,
                                   nummern_vorbelegen=request.form.get("nummern_vorbelegen") == "1",
                                   neue_vorlage=any("import_schluessel" in z for z in zeilen))

        gewaehlt = set(request.form.getlist("zeile"))
        auswahl = [z for z in zeilen if str(z["zeile"]) in gewaehlt]
        if not auswahl or len(auswahl) != len(gewaehlt) or any(z["fehler"] for z in auswahl):
            raise ValueError("Bitte gültige Gerätezeilen zur Übernahme auswählen.")
        schema_katalog = lade_import_schema_katalog(cur, wehr_id) if mode != "verfall" else {}
        if mode in ("update", "verfall"):
            for z in auswahl:
                geraet_id = aktive_geraete[z["ziel_id"]]["id"]
                if z.get("verfallsdatum"):
                    db_execute(cur, "UPDATE geraete SET verfallsdatum = ? WHERE id = ? AND wehr_id = ?",
                               (z["verfallsdatum"], geraet_id, wehr_id))
                if mode == "update" and (not z.get("verfallsdatum") or z["regelvorschau"]):
                    speichere_geraete_pruefregeln(cur, geraet_id, z["regelvorschau"])
                    geraet = aktive_geraete[z["ziel_id"]]
                    for regel in z["regelvorschau"]:
                        sichere_import_schema(cur, schema_katalog, wehr_id, geraet["kategorie"], geraet["name"],
                                              excel_pruefpunkte(regel[0], regel[3]))
        else:
            importiere_geraete_vorlage(cur, wehr_id, auswahl, standorte, fahrzeuge, bestand, schema_katalog)
        db_execute(cur, "DELETE FROM geraete_excel_vorschauen WHERE token = ?", (token,))
        db.commit()
        flash(f"{len(auswahl)} Gerätezeilen übernommen.", "success")
        return redirect(url_for("geraete"))
    except (ValueError, KeyError, BadZipFile, InvalidFileException, ParseError) as exc:
        db.rollback()
        flash(str(exc) if isinstance(exc, ValueError) else "Die Excel-Datei konnte nicht gelesen werden.", "danger")
        return redirect(url_for("geraete_excel"))
    except (sqlite3.DatabaseError, PsycopgError):
        db.rollback()
        app.logger.exception("Geräteimport fehlgeschlagen")
        flash("Der Import wurde abgebrochen. Bitte erstelle eine neue Vorschau.", "danger")
        return redirect(url_for("geraete_excel"))
    finally:
        db.close()


def speichere_geraete_pruefregeln(cursor, geraet_id, regeln):
    bisher = {}
    if regeln:
        db_execute(cursor, """SELECT art, pruefstelle, frist, intervall_monate, letzte_pruefung
                              FROM geraete_pruefregeln WHERE geraet_id = ? ORDER BY position""", (geraet_id,))
        for zeile in cursor.fetchall():
            schluessel = (zeile["art"], zeile["pruefstelle"], zeile["frist"])
            bisher.setdefault(schluessel, []).append((zeile["intervall_monate"], zeile["letzte_pruefung"]))
    db_execute(cursor, "DELETE FROM geraete_pruefregeln WHERE geraet_id = ?", (geraet_id,))
    for nr, regel in enumerate(regeln, 1):
        alte_werte = bisher.get(tuple(regel[:3]))
        alt = alte_werte.pop(0) if alte_werte else (None, None)
        eingaben = regel[4:] if len(regel) == 6 else (None, None)
        regel = (*regel[:4], *(neu if neu is not None else vorher for neu, vorher in zip(eingaben, alt)))
        db_execute(cursor, """INSERT INTO geraete_pruefregeln
                            (geraet_id, position, art, pruefstelle, frist, hinweise, intervall_monate, letzte_pruefung)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?)""", (geraet_id, nr, *regel))


def importiere_geraete_vorlage(cur, wehr_id, zeilen, standorte, fahrzeuge, bestand, schema_katalog):
    nach_id = {str(f["id"]): f for f in fahrzeuge}
    nach_name = {f["name"].strip().casefold(): f for f in fahrzeuge if f["name"]}
    belegt = {geraete_merkmale(g) for g in bestand}
    barcodes = {str(g["barcode"]).strip().casefold() for g in bestand if g["barcode"]}
    zuordnung = {}
    neu = []
    for z in zeilen:
        nr = z["zeile"]
        quelle = z.get("standort", "").strip()
        if quelle not in zuordnung:
            index = standorte.index(quelle)
            wahl = request.form.get(f"fahrzeug_{index}", "")
            if wahl in nach_id:
                zuordnung[quelle] = nach_id[wahl]
            elif wahl == "neu":
                name = request.form.get(f"fahrzeugname_{index}", "").strip()
                if not name or len(name) > 120:
                    raise ValueError("Bitte für jeden neuen Standort einen gültigen Namen angeben.")
                fahrzeug = nach_name.get(name.casefold())
                if not fahrzeug:
                    typ = "lager" if name.casefold() == "lager" else "fahrzeug"
                    schluessel = f"import-{wehr_id}-{token_urlsafe(12).lower()}"
                    db_execute(cur, """INSERT INTO fahrzeuge (wehr_id, schluessel, name, typ, aktiv)
                                       VALUES (?, ?, ?, ?, 1) RETURNING id""", (wehr_id, schluessel, name, typ))
                    fahrzeug = {"id": cur.fetchone()["id"], "name": name}
                    nach_name[name.casefold()] = fahrzeug
                zuordnung[quelle] = fahrzeug
            else:
                raise ValueError(f"Bitte den Standort „{quelle or 'ohne Standort'}“ zuordnen.")
        fahrzeug = zuordnung[quelle]
        nummer = request.form.get(f"nummer_{nr}", "").strip()
        barcode = request.form.get(f"barcode_{nr}", "").strip()
        if len(nummer) > 120 or len(barcode) > 120:
            raise ValueError(f"Zeile {nr}: Interne Nummer und Barcode dürfen höchstens 120 Zeichen haben.")
        merkmale = geraete_merkmale(dict(name=z["name"], fahrzeug=fahrzeug["name"], fachnummer=z.get("fach"),
                                          interne_nummer=nummer, barcode=barcode))
        if merkmale in belegt or (barcode and barcode.casefold() in barcodes):
            raise ValueError(f"Zeile {nr}: Gerät oder Barcode ist in dieser Wehr bereits vorhanden.")
        belegt.add(merkmale)
        if barcode:
            barcodes.add(barcode.casefold())
        neu.append((z, fahrzeug, nummer, barcode))
    for z, fahrzeug, nummer, barcode in neu:
        db_execute(cur, """INSERT INTO geraete (wehr_id, fahrzeug_id, fahrzeug, name, fachnummer,
                            interne_nummer, barcode, kategorie, hersteller, anzahl, verfallsdatum)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?) RETURNING id""",
                   (wehr_id, fahrzeug["id"], fahrzeug["name"], z["name"], z.get("fach", ""), nummer,
                    barcode, z.get("kategorie", ""), z.get("hersteller", ""), z["anzahl"], z.get("verfallsdatum") or None))
        regeln = pruefregeln(z)
        speichere_geraete_pruefregeln(cur, cur.fetchone()["id"], regeln)
        for regel in regeln:
            sichere_import_schema(cur, schema_katalog, wehr_id, z.get("kategorie"), z["name"],
                                  excel_pruefpunkte(regel[0], regel[3]))


def lade_geraete_pruefregeln(cursor, geraet_id):
    db_execute(cursor, """SELECT position, art, pruefstelle, frist, hinweise, intervall_monate, letzte_pruefung
                          FROM geraete_pruefregeln WHERE geraet_id = ? ORDER BY position""", (geraet_id,))
    return [dict(row, monate=regelintervall(row), faelligkeit=naechste_faelligkeit(row),
                 zuletzt=iso_pruefdatum(row["letzte_pruefung"])) for row in cursor.fetchall()]


@app.route("/geraet/<int:id>/pruefplanung", methods=["GET", "POST"])
@geraetewart_required
def geraet_pruefplanung(id):
    db = hole_db_verbindung()
    try:
        cur = db.cursor()
        speichern = request.method == "POST"
        if speichern and not USING_POSTGRES:
            cur.execute("BEGIN IMMEDIATE")
        db_execute(cur, "SELECT id, name, wehr_id FROM geraete WHERE id = ?", (id,))
        geraet = cur.fetchone()
        if not geraet:
            abort(404)
        if not darf_geraet_sehen(geraet):
            abort(403)
        if speichern and USING_POSTGRES:
            db_execute(cur, "SELECT id FROM wehren WHERE id = ? FOR UPDATE", (geraet["wehr_id"],))
        regeln = lade_geraete_pruefregeln(cur, id)
        if speichern:
            daten = [request.form.getlist(feld) for feld in
                     ("art", "pruefstelle", "frist", "hinweise", "intervall_monate", "letzte_pruefung")]
            regeln_neu = []
            if len({len(spalte) for spalte in daten}) != 1 or len(daten[0]) > 50:
                abort(400)
            for art, stelle, frist, hinweise, intervall, datum in zip(*daten):
                if any(len(s) > 12000 for s in (art, stelle, frist, hinweise)):
                    abort(400)
                if not frist.strip():
                    continue
                monate = 0 if not intervall else (
                    validiere_monate(int(intervall)) if re.fullmatch(r"[0-9]{1,4}", intervall) else None
                )
                if monate is None or (datum and not iso_pruefdatum(datum)):
                    flash("Bitte ein gültiges Prüfdatum und ein Intervall zwischen 1 und 1.200 Monaten eingeben.", "danger")
                    return redirect(url_for("geraet_pruefplanung", id=id))
                regeln_neu.append((art.strip(), stelle.strip(), frist.strip(), hinweise.strip(), monate, datum or None))
            speichere_geraete_pruefregeln(cur, id, regeln_neu)
            db.commit()
            flash("Prüfplanung gespeichert.", "success")
            return redirect(url_for("geraet_detail", id=id))
        return render_template("geraete_pruefregeln.html", geraet=geraet, regeln=regeln)
    finally:
        db.close()


@app.route("/geraete/ausser-dienst")
@lesend_mit_wehrleitung(*GERAETE_ROLLEN)
def geraete_ausser_dienst():
    df = lade_geraete_aus_db()

    aktive_wehr = get_aktive_wehr_id()

    if aktive_wehr and "wehr_id" in df.columns:
        df["wehr_id"] = pd.to_numeric(df["wehr_id"], errors="coerce")
        df = df[df["wehr_id"] == int(aktive_wehr)]

    if "aktiv" in df.columns:
        df = df[df["aktiv"].astype(str).str.lower().isin(["false", "f", "0"])]

    atemschutz = request.args.get("atemschutz") == "1"
    if atemschutz:
        df = df[df["kategorie"] == ATEMSCHUTZ_KATEGORIE]

    daten = df.to_dict(orient="records")

    return render_template(
        "geraete_ausser_dienst.html",
        daten=daten,
        atemschutz=atemschutz
    )

@app.route("/geraet/<int:id>/loeschen", methods=["GET", "POST"])
@geraetewart_required
def geraet_loeschen(id):
    aktive_wehr = get_aktive_wehr_id()
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()
    sperre = " FOR UPDATE" if USING_POSTGRES and request.method == "POST" else ""
    wehr_filter = " AND wehr_id = ?" if aktive_wehr else ""
    params = (id, aktive_wehr) if aktive_wehr else (id,)
    try:
        if not USING_POSTGRES and request.method == "POST":
            cursor.execute("BEGIN IMMEDIATE")

        db_execute(cursor, """
            SELECT id, name, interne_nummer, pruefstatus FROM geraete
            WHERE id = ? AND LOWER(CAST(aktiv AS TEXT)) IN ('false', 'f', '0')
        """ + wehr_filter + sperre, params)
        geraet = cursor.fetchone()
        if not geraet:
            abort(404)

        tabellen = {"pruefhistorie", "pruefprotokolle"}
        if not USING_POSTGRES:
            db_execute(cursor, """
                SELECT name FROM sqlite_master
                WHERE type = 'table' AND name IN ('pruefhistorie', 'pruefprotokolle')
            """)
            tabellen = {row["name"] for row in cursor.fetchall()}
        laufende_pruefung = geraet["pruefstatus"] == "in Prüfung"
        hat_pruefdaten = False
        for tabelle in sorted(tabellen):
            # Die Namen stammen ausschließlich aus der festen Liste oben.
            db_execute(cursor, f"SELECT 1 FROM {tabelle} WHERE geraet_id = ? LIMIT 1", (id,))
            if cursor.fetchone():
                hat_pruefdaten = True
                break

        if request.method == "GET" or laufende_pruefung or request.form.get("bestaetigen") != "1":
            status = 200
            if request.method == "POST":
                status = 409 if laufende_pruefung else 400
            return render_template(
                "geraet_loeschen.html",
                geraet=geraet,
                laufende_pruefung=laufende_pruefung,
                hat_pruefdaten=hat_pruefdaten,
            ), status

        db_execute(cursor, "DELETE FROM geraete_pruefregeln WHERE geraet_id = ?", (id,))
        db_execute(cursor, "DELETE FROM geraete WHERE id = ?" + wehr_filter, params)
        verbindung.commit()
        flash("Gerät wurde endgültig gelöscht.", "success")
        return redirect(url_for("geraete_ausser_dienst"))
    finally:
        verbindung.close()


@app.route("/prueftermine")
@pruefansicht_required
def prueftermine():
    df = lade_geraete_aus_db()

    aktive_wehr = get_aktive_wehr_id()

    if aktive_wehr and "wehr_id" in df.columns:
        df["wehr_id"] = pd.to_numeric(df["wehr_id"], errors="coerce")
        df = df[df["wehr_id"] == int(aktive_wehr)]

    fahrzeug = request.args.get("fahrzeug", "")
    kategorie = request.args.get("kategorie", "")
    suche = request.args.get("suche", "")

    alle_fahrzeuge = sorted(df["fahrzeug"].dropna().unique())
    alle_kategorien = sorted(df["kategorie"].dropna().unique())

    if fahrzeug:
        df = df[df["fahrzeug"] == fahrzeug]

    if kategorie:
        df = df[df["kategorie"] == kategorie]

    if suche:
        suchtext = suche.lower()
        df = df[
            df["interne_nummer"].astype(str).str.lower().str.contains(suchtext, na=False) |
            df["name"].astype(str).str.lower().str.contains(suchtext, na=False) |
            df["kategorie"].astype(str).str.lower().str.contains(suchtext, na=False) |
            df["fahrzeug"].astype(str).str.lower().str.contains(suchtext, na=False) |
            df["fachnummer"].astype(str).str.lower().str.contains(suchtext, na=False) |
            df["bemerkung"].astype(str).str.lower().str.contains(suchtext, na=False) |
            df["hersteller"].astype(str).str.lower().str.contains(suchtext, na=False) |
            df["barcode"].astype(str).str.lower().str.contains(suchtext, na=False)
        ]

    bestand = {
        int(r["id"]): r for r in df.to_dict(orient="records")
        if str(r["aktiv"]).lower() in ("true", "t", "1")
    }
    heute = date.today()
    demnaechst = heute + timedelta(days=30)

    def terminstatus(datum, verfall=False):
        if datum < heute:
            return ("Abgelaufen" if verfall else "Überfällig", "rot")
        if datum <= demnaechst:
            return ("Läuft bald ab" if verfall else "Demnächst", "gelb")
        return ("Gültig" if verfall else "Geplant", "normal")

    ansicht = request.args.get("ansicht", "pruefungen")
    if ansicht not in ("pruefungen", "verfall", "bisherige"):
        ansicht = "pruefungen"
    faellige_regeln, ohne_pruefdatum, nach_anlass = [], [], []
    verfallsdaten, bisherige_daten = [], []
    if ansicht == "pruefungen" and bestand:
        verbindung = hole_db_verbindung()
        try:
            cursor = verbindung.cursor()
            wehr_filter, params = wehr_filter_sql("g")
            db_execute(cursor, """
                SELECT r.* FROM geraete_pruefregeln r JOIN geraete g ON g.id = r.geraet_id
            """ + wehr_filter, params)
            for regel in cursor.fetchall():
                geraet = bestand.get(regel["geraet_id"])
                if not geraet:
                    continue
                faellig = naechste_faelligkeit(regel)
                zeile = dict(regel, geraet=geraet, faelligkeit=faellig, monate=regelintervall(regel))
                if faellig:
                    zeile["terminstatus"], zeile["statusfarbe"] = terminstatus(faellig)
                    faellige_regeln.append(zeile)
                elif zeile["monate"]:
                    ohne_pruefdatum.append(zeile)
                else:
                    nach_anlass.append(zeile)
        finally:
            verbindung.close()
        faellige_regeln.sort(key=lambda r: (r["faelligkeit"], r["geraet"]["id"], r["position"]))
        for gruppe in (ohne_pruefdatum, nach_anlass):
            gruppe.sort(key=lambda r: (r["geraet"]["name"] or "", r["geraet"]["id"], r["position"]))

    for geraet in bestand.values():
        verfall = iso_pruefdatum(geraet["verfallsdatum"])
        if ansicht == "verfall" and verfall:
            status, farbe = terminstatus(verfall, verfall=True)
            verfallsdaten.append(dict(geraet, datum=verfall, terminstatus=status, statusfarbe=farbe))
        if ansicht == "bisherige" and (geraet["pruefdatum"] or geraet["ablaufdatum"]):
            bisherige_daten.append(geraet)
    verfallsdaten.sort(key=lambda r: (r["datum"], r["id"]))
    bisherige_daten.sort(key=lambda r: (r["name"] or "", r["id"]))

    return render_template(
        "prueftermine.html", ansicht=ansicht, faellige_regeln=faellige_regeln,
        ohne_pruefdatum=ohne_pruefdatum, nach_anlass=nach_anlass,
        verfallsdaten=verfallsdaten, bisherige_daten=bisherige_daten,
        fahrzeug=fahrzeug, kategorie=kategorie, suche=suche,
        fahrzeuge=alle_fahrzeuge, kategorien=alle_kategorien,
    )


@app.route("/fahrzeug/<name>")
@lesend_mit_wehrleitung(*GERAETE_ROLLEN)
def fahrzeug(name):
    aktive_wehr = get_aktive_wehr_id()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    if aktive_wehr:
        db_execute(cursor, """
            SELECT *
            FROM fahrzeuge
            WHERE schluessel = ?
              AND wehr_id = ?
              AND aktiv = 1
        """, (name, aktive_wehr))
    else:
        db_execute(cursor, """
            SELECT *
            FROM fahrzeuge
            WHERE schluessel = ?
              AND aktiv = 1
        """, (name,))

    fahrzeugdaten = cursor.fetchone()

    if not fahrzeugdaten:
        verbindung.close()
        return f"Fahrzeug mit Schlüssel '{name}' nicht gefunden."

    if aktive_wehr:
        db_execute(cursor, """
            SELECT *
            FROM geraete
            WHERE fahrzeug_id = ?
              AND wehr_id = ?
            ORDER BY fachnummer ASC, name ASC
        """, (fahrzeugdaten["id"], aktive_wehr))
    else:
        db_execute(cursor, """
            SELECT *
            FROM geraete
            WHERE fahrzeug_id = ?
            ORDER BY fachnummer ASC, name ASC
        """, (fahrzeugdaten["id"],))

    daten = cursor.fetchall()
    verbindung.close()

    return render_template(
        "fahrzeug.html",
        daten=daten,
        titel=fahrzeugdaten["name"],
        typ=fahrzeugdaten["typ"],
        schluessel=fahrzeugdaten["schluessel"],
        fahrzeugdaten=fahrzeugdaten
    )

@app.route("/fahrzeuge/neu", methods=["GET", "POST"])
@geraetewart_required
def fahrzeug_neu():
    wehren = lade_alle_wehren()
    aktive_wehr = get_aktive_wehr_id()

    if request.method == "POST":
        name = request.form.get("name", "").strip()
        schluessel = request.form.get("schluessel", "").strip().lower()
        typ = request.form.get("typ", "fahrzeug").strip()
        kennzeichen = request.form.get("kennzeichen", "").strip()
        tuev_termin = request.form.get("tuev_termin", "").strip()
        sp_termin = request.form.get("sp_termin", "").strip()
        schlauchwechsel = request.form.get("schlauchwechsel", "").strip()

        if current_user.role == "admin":
            wehr_id = request.form.get("wehr_id") or aktive_wehr

            if not wehr_id:
                flash("Bitte eine Wehr auswählen.", "danger")
                return redirect(url_for("fahrzeug_neu"))
        else:
            wehr_id = current_user.wehr_id

        if not name or not schluessel:
            flash("Name und Schlüssel sind Pflichtfelder.", "danger")
            return redirect(url_for("fahrzeug_neu"))

        verbindung = hole_db_verbindung()
        cursor = verbindung.cursor()

        try:
            db_execute(cursor, """
                INSERT INTO fahrzeuge (
                    wehr_id,
                    schluessel,
                    name,
                    typ,
                    kennzeichen,
                    tuev_termin,
                    sp_termin,
                    schlauchwechsel,
                    aktiv
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, 1)
            """, (
                wehr_id,
                schluessel,
                name,
                typ,
                kennzeichen,
                tuev_termin,
                sp_termin,
                schlauchwechsel
            ))

            verbindung.commit()
            flash("Fahrzeug wurde angelegt.", "success")
            return redirect(url_for("startseite"))

        except Exception:
            verbindung.rollback()
            print("FEHLER fahrzeug_neu:", e)
            flash(f"Fahrzeug konnte nicht angelegt werden: {e}", "danger")

        finally:
            verbindung.close()

    return render_template(
        "fahrzeug_neu.html",
        wehren=wehren,
        aktive_wehr=aktive_wehr
    )

@app.route("/fahrzeuge")
@lesend_mit_wehrleitung(*GERAETE_ROLLEN)
def fahrzeuge_verwalten():
    aktive_wehr = get_aktive_wehr_id()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    if aktive_wehr:
        db_execute(cursor, """
            SELECT 
                f.*,
                w.name AS wehr_name
            FROM fahrzeuge f
            LEFT JOIN wehren w ON f.wehr_id = w.id
            WHERE f.wehr_id = ?
            ORDER BY f.name ASC
        """, (aktive_wehr,))
    else:
        db_execute(cursor, """
            SELECT 
                f.*,
                w.name AS wehr_name
            FROM fahrzeuge f
            LEFT JOIN wehren w ON f.wehr_id = w.id
            ORDER BY w.name ASC, f.name ASC
        """)

    fahrzeuge = cursor.fetchall()
    verbindung.close()

    return render_template("fahrzeuge_verwalten.html", fahrzeuge=fahrzeuge)

@app.route("/mitglieder")
@lesend_mit_wehrleitung(*KLEIDERKAMMER_ROLLEN)
def mitglieder():
    aktive_wehr = get_aktive_wehr_id()
    inaktiv = request.args.get("status") == "inaktiv"
    suche = request.args.get("suche", "").strip()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    sql = """
        SELECT
            m.id,
            m.vorname,
            m.nachname,
            m.spindnummer,
            m.aktiv,
            (SELECT COUNT(*) FROM kleidung k
             WHERE k.mitglied_id = m.id AND k.wehr_id = m.wehr_id
               AND k.aktiv = TRUE AND k.status IN ('Ausgegeben', 'Zur Wäsche')) AS offene_kleidung,
            (SELECT COALESCE(SUM(z.anzahl), 0) FROM dienstgradabzeichen_zuordnung z
             JOIN dienstgradabzeichen_bestand b ON b.id = z.bestand_id
             WHERE z.mitglied_id = m.id AND b.wehr_id = m.wehr_id) AS offene_abzeichen,
            w.name AS wehr_name
        FROM mitglieder m
        LEFT JOIN wehren w ON m.wehr_id = w.id
        WHERE m.aktiv = ?
    """

    params = [not inaktiv]

    if aktive_wehr:
        sql += " AND m.wehr_id = ?"
        params.append(aktive_wehr)

    if suche:
        sql += """
            AND (
                LOWER(m.vorname) LIKE LOWER(?)
                OR LOWER(m.nachname) LIKE LOWER(?)
                OR LOWER(m.vorname || ' ' || m.nachname) LIKE LOWER(?)
                OR LOWER(m.nachname || ' ' || m.vorname) LIKE LOWER(?)
                OR LOWER(COALESCE(m.spindnummer, '')) LIKE LOWER(?)
            )
        """

        suchwert = f"%{suche}%"
        params.extend([
            suchwert,
            suchwert,
            suchwert,
            suchwert,
            suchwert
        ])

    sql += " ORDER BY m.nachname ASC, m.vorname ASC"

    db_execute(cursor, sql, params)
    mitglieder_liste = cursor.fetchall()

    spind_sql = """
        SELECT s.nummer, w.name AS wehr_name
        FROM wehr_spinde s
        JOIN wehren w ON w.id = s.wehr_id
        WHERE NOT EXISTS (
            SELECT 1 FROM mitglieder m
            WHERE m.wehr_id = s.wehr_id AND LOWER(TRIM(m.spindnummer)) = LOWER(s.nummer)
        )
    """
    spind_params = []
    if aktive_wehr:
        spind_sql += " AND s.wehr_id = ?"
        spind_params.append(aktive_wehr)
    if suche:
        spind_sql += " AND LOWER(s.nummer) LIKE LOWER(?)"
        spind_params.append(f"%{suche}%")
    spind_sql += " ORDER BY w.name, s.nummer"
    db_execute(cursor, spind_sql, spind_params)
    freie_spinde = cursor.fetchall()
    verbindung.close()

    return render_template(
        "mitglieder.html",
        mitglieder=mitglieder_liste,
        freie_spinde=freie_spinde if not inaktiv else [],
        inaktiv=inaktiv,
        suche=suche,
    )


MITGLIEDER_EXCEL_SPALTEN = (
    ("ID", "Externe Mitglieder-ID. Als Text formatieren, falls sie führende Nullen enthält. Darf leer bleiben."),
    ("Nachname", "Pflichtfeld bei Mitgliedern."),
    ("Vorname", "Pflichtfeld bei Mitgliedern."),
    ("Geschlecht", "Optional, zum Beispiel Frau oder Mann."),
    ("Spind-Nr.", "Optional bei Mitgliedern. Für einen freien Spind nur diese Spalte ausfüllen."),
    ("Dienstgrad FF", "Optional. Der Export darf ein Datum in Klammern enthalten."),
    ("Wehr", "Optional. Hier kann der Name der Wehr stehen."),
    ("Abteilung", "Optional, zum Beispiel Aktive Abteilung."),
)


def lies_mitglieder_excel(datei):
    # Komprimierte und entpackte Größe begrenzen, bevor Excel-Daten gelesen werden.
    inhalt = datei.stream.read(4 * 1024**2 + 1)
    if len(inhalt) > 4 * 1024**2:
        raise ValueError("Die Excel-Datei darf höchstens 4 MB groß sein.")

    quelle = BytesIO(inhalt)
    try:
        with ZipFile(quelle) as archiv:
            if sum(eintrag.file_size for eintrag in archiv.infolist()) > 32 * 1024**2:
                raise ValueError("Die entpackte Excel-Datei ist zu groß.")
        blattmappe = load_workbook(quelle, read_only=True, data_only=True, keep_links=False)
    except (BadZipFile, InvalidFileException, KeyError, OSError, ParseError) as fehler:
        raise ValueError("Die Datei konnte nicht als Excel-Arbeitsmappe geöffnet werden.") from fehler

    try:
        erwartet = tuple(spalte.casefold() for spalte, _ in MITGLIEDER_EXCEL_SPALTEN)
        blatt = blattmappe["Allgemeine Daten"] if "Allgemeine Daten" in blattmappe.sheetnames else blattmappe.worksheets[0]
        zeilen = blatt.iter_rows(max_col=len(erwartet), values_only=True)
        kopfzeile = next(zeilen, ())
        def normalisieren(zeile):
            return tuple(str(wert).strip().casefold() if wert is not None else "" for wert in zeile)

        nummer = 1
        if normalisieren(kopfzeile) != erwartet:
            kopfzeile = next(zeilen, ())
            nummer = 2
        if normalisieren(kopfzeile) != erwartet:
            raise ValueError("Die Spaltenüberschriften in Zeile 1 oder 2 entsprechen nicht der Anleitung.")

        eintraege = []
        erste_datenzeile = nummer + 1
        for nummer, zeile in enumerate(zeilen, start=erste_datenzeile):
            if nummer - erste_datenzeile >= 5000:
                raise ValueError("Die Vorschau kann bis zu 5.000 Datenzeilen einlesen.")
            werte = tuple(str(wert).strip() if wert is not None else "" for wert in zeile)
            if not any(werte):
                continue

            externe_id, nachname, vorname, geschlecht, spind, dienstgrad, wehr, abteilung = werte
            dienstgrad = re.sub(r"\s*\((?:\d{1,2}\.\d{1,2}\.\d{4}|\d{4})\)$", "", dienstgrad).strip()
            frei = bool(spind and not any(werte[:4] + (dienstgrad, abteilung)))
            hinweise = []
            if not frei:
                if not vorname or not nachname:
                    hinweise.append("Vorname oder Nachname fehlt")
                if not externe_id:
                    hinweise.append("Ohne externe ID")

            eintraege.append({
                "zeile": nummer,
                "name": "Freier Spind" if frei else f"{vorname} {nachname}".strip(),
                "vorname": vorname,
                "nachname": nachname,
                "fehler": not frei and not (vorname and nachname),
                "spind": spind,
                "dienstgrad": dienstgrad,
                "geschlecht": geschlecht,
                "wehr": wehr,
                "abteilung": abteilung,
                "externe_id": externe_id,
                "frei": frei,
                "hinweise": hinweise,
            })
    except (ParseError, KeyError, IndexError, TypeError) as fehler:
        raise ValueError("Die Daten im Excel-Blatt konnten nicht gelesen werden.") from fehler
    finally:
        blattmappe.close()

    if not eintraege:
        raise ValueError("Die Datei enthält keine Mitglieder oder freien Spinde.")

    ids = Counter(eintrag["externe_id"] for eintrag in eintraege if eintrag["externe_id"])
    for eintrag in eintraege:
        if ids[eintrag["externe_id"]] > 1:
            eintrag["hinweise"].append("Externe ID mehrfach vorhanden")
            eintrag["fehler"] = True

    return eintraege


def excel_wehrabweichung(wehr, eintraege):
    namen = {}
    for eintrag in eintraege:
        name = eintrag["wehr"]
        if name:
            namen.setdefault(name.casefold(), name)
    zielnamen = {str(wehr[feld] or "").strip().casefold() for feld in ("name", "kuerzel")}
    abweichend = {key: name for key, name in namen.items() if key not in zielnamen}
    # Ein einzelner Exportname kann für diesen Import ausdrücklich bestätigt werden.
    bestaetigung = next(iter(abweichend.values()), None) if len(namen) == 1 else None
    return abweichend if len(namen) > 1 else {}, bestaetigung


def plane_mitglieder_import(cursor, wehr, eintraege, *, sperren=False):
    sperre = " FOR UPDATE OF m" if sperren and USING_POSTGRES else ""
    db_execute(cursor, """
        SELECT m.id, m.vorname, m.nachname, m.spindnummer, m.dienstgrad_id,
               m.aktiv, x.externe_id, d.bezeichnung_maennlich, d.bezeichnung_weiblich,
               m.geschlecht
        FROM mitglieder m
        LEFT JOIN dienstgrade d ON d.id = m.dienstgrad_id
        LEFT JOIN mitglieder_excel_ids x ON x.mitglied_id = m.id AND x.wehr_id = m.wehr_id
        WHERE m.wehr_id = ?
        ORDER BY m.id
    """ + sperre, (wehr["id"],))
    mitglieder = cursor.fetchall()
    db_execute(cursor, """
        SELECT id, bezeichnung_maennlich, bezeichnung_weiblich
        FROM dienstgrade WHERE aktiv = TRUE
    """)
    dienstgrade = {}
    for grad in cursor.fetchall():
        for bezeichnung in (grad["bezeichnung_maennlich"], grad["bezeichnung_weiblich"]):
            if bezeichnung:
                dienstgrade.setdefault(bezeichnung.strip().casefold(), set()).add(grad["id"])

    ids = {m["externe_id"]: m for m in mitglieder if m["externe_id"]}
    namen = {}
    for m in mitglieder:
        namen.setdefault((m["vorname"].strip().casefold(), m["nachname"].strip().casefold()), []).append(m)
    belegte_spinde = {}
    for m in mitglieder:
        if m["spindnummer"]:
            belegte_spinde.setdefault(str(m["spindnummer"]).strip().casefold(), set()).add(m["id"])
    abweichende_wehren, _ = excel_wehrabweichung(wehr, eintraege)
    spindanzahl = Counter(e["spind"].casefold() for e in eintraege if e["spind"])
    namensanzahl = Counter(
        (e["vorname"].casefold(), e["nachname"].casefold()) for e in eintraege if not e["frei"]
    )
    plan = []
    for e in eintraege:
        hinweise = list(e["hinweise"])
        spind = e["spind"].casefold()
        name = (e["vorname"].casefold(), e["nachname"].casefold())
        grad_ids = dienstgrade.get(e["dienstgrad"].casefold(), set())
        grad_id = next(iter(grad_ids)) if len(grad_ids) == 1 else None
        fehler = e["fehler"]
        if e["wehr"].casefold() in abweichende_wehren:
            hinweise.append(f'Wehr „{e["wehr"]}“ passt nicht zur Zielwehr „{wehr["name"]}“')
            fehler = True
        if spindanzahl[spind] > 1:
            hinweise.append("Spindnummer mehrfach in der Datei")
            fehler = True

        mitglied = ids.get(e["externe_id"])
        zuordnung_offen = False
        aktion = "Spind erfassen" if e["frei"] else "Mitglied anlegen"
        if e["frei"]:
            if spind in belegte_spinde:
                hinweise.append("Spind ist derzeit belegt. Die Verfügbarkeit ergibt sich nach dem Import aus der Zuordnung")
        else:
            if not mitglied and name in namen:
                treffer = namen[name]
                if len(treffer) == 1 and (not treffer[0]["externe_id"] or not e["externe_id"]):
                    mitglied = treffer[0]
                    vorhandener_spind = str(mitglied["spindnummer"] or "").strip().casefold()
                    zuordnung_offen = bool(spind and spind != vorhandener_spind)
                    if zuordnung_offen:
                        hinweise.append("Gleicher Name mit abweichender Spindnummer. Bitte eine Aktion wählen")
                else:
                    hinweise.append("Name bereits vorhanden. Keine eindeutige Zuordnung")
                    fehler = True
            if mitglied:
                aktion = "Externe ID ergänzen" if e["externe_id"] and not mitglied["externe_id"] else "Vorhandenes Mitglied beibehalten"
                if e["dienstgrad"] and (grad_id is None or grad_id != mitglied["dienstgrad_id"]):
                    hinweise.append("Dienstgrad aus Excel weicht ab. Vorhandener Dienstgrad bleibt ohne Auswahl erhalten")
                if spind and str(mitglied["spindnummer"] or "").strip().casefold() != spind:
                    hinweise.append("Spind aus Excel weicht ab. Vorhandener Spind bleibt ohne Auswahl erhalten")
            else:
                if spind in belegte_spinde:
                    hinweise.append("Spind ist bereits belegt")
                    fehler = True
                if namensanzahl[name] > 1 and not e["externe_id"]:
                    hinweise.append("Mehrere Personen mit diesem Namen. Externe ID erforderlich")
                    fehler = True
                if e["dienstgrad"] and grad_id is None:
                    hinweise.append("Dienstgrad konnte nicht eindeutig zugeordnet werden")

        bestand = None
        if mitglied:
            bestand = {
                "name": f'{mitglied["vorname"]} {mitglied["nachname"]}',
                "spind": mitglied["spindnummer"] or "",
                "dienstgrad": dienstgrad_fuer_mitglied(
                    mitglied, (mitglied["geschlecht"] or "").strip().lower()
                ),
                "dienstgrad_id": mitglied["dienstgrad_id"],
                "aktiv": bool(mitglied["aktiv"]),
                "hat_externe_id": bool(mitglied["externe_id"]),
            }
        spind_belegt = bool(belegte_spinde.get(spind, set()) - {mitglied["id"] if mitglied else None})
        abweichend = bestand and (
            zuordnung_offen
            or (e["dienstgrad"] and grad_id != bestand["dienstgrad_id"])
            or (spind and spind != str(bestand["spind"]).strip().casefold())
        )
        plan.append({
            "bestand": bestand,
            "excel_vorauswahl": bool(abweichend and not fehler and bestand["aktiv"] and not bestand["hat_externe_id"]),
            "wahl": bool(fehler or abweichend),
            "wahl_noetig": fehler or zuordnung_offen,
            "spind_belegt": spind_belegt,
            "aktion": aktion,
            "fehler": fehler,
            "hinweise": hinweise,
            "mitglied_id": mitglied["id"] if mitglied else None,
            "dienstgrad_id": grad_id,
        })
    return plan


def waehle_importaktionen(eintraege, plan, formular):
    betroffene_mitglieder = set()
    for eintrag, schritt in zip(eintraege, plan, strict=True):
        zeile = eintrag["zeile"]
        auswahl = formular.get(f"konflikt_{zeile}", "")
        if not schritt["wahl"]:
            auswahl = ""
        if auswahl == "behalten":
            schritt["aktion"] = "Überspringen"
            continue
        if schritt["fehler"] or (schritt["wahl_noetig"] and not auswahl):
            raise ValueError(f"Bitte löse den Konflikt in Excel-Zeile {zeile} oder überspringe die Zeile.")
        if auswahl and auswahl not in ("aktualisieren", "ersetzen"):
            raise ValueError(f"Ungültige Auswahl in Excel-Zeile {zeile}.")
        if auswahl:
            bestand = schritt["bestand"]
            if not bestand or not bestand["aktiv"]:
                raise ValueError(f"Excel-Zeile {zeile}: Das Mitglied kann hier nur beibehalten werden.")
            schritt["spind_aendern"] = formular.get(f"spind_{zeile}") == "1"
            schritt["grad_aendern"] = formular.get(f"grad_{zeile}") == "1"
            if schritt["spind_belegt"] and (auswahl == "ersetzen" or schritt["spind_aendern"]):
                raise ValueError(f"Excel-Zeile {zeile}: Der gewünschte Spind ist bereits belegt.")
            if auswahl == "ersetzen":
                if formular.get(f"ersetzen_{zeile}") != "1":
                    raise ValueError(f"Excel-Zeile {zeile}: Bitte bestätige das Löschen des bisherigen Mitglieds.")
                schritt["aktion"] = "Ersetzen"
            else:
                if schritt["spind_aendern"] and not eintrag["spind"]:
                    raise ValueError(f"Excel-Zeile {zeile}: Die Datei enthält keine Spindnummer.")
                if schritt["grad_aendern"] and not schritt["dienstgrad_id"]:
                    raise ValueError(f"Excel-Zeile {zeile}: Der Dienstgrad ist nicht eindeutig zugeordnet.")
                schritt["aktion"] = "Aktualisieren"

        mitglied_id = schritt["mitglied_id"]
        if mitglied_id:
            if mitglied_id in betroffene_mitglieder:
                raise ValueError(f"Excel-Zeile {zeile}: Dieses Mitglied wurde bereits einer Zeile zugeordnet.")
            betroffene_mitglieder.add(mitglied_id)


def loesche_mitglied_fuer_excel(cursor, wehr_id, mitglied_id):
    # Leere Ausgabeeinträge entfernen, inventarisierte Kleidung zurückbuchen.
    db_execute(cursor, """
        DELETE FROM kleidung
        WHERE wehr_id = ? AND mitglied_id = ? AND aktiv = TRUE AND status IN ('Ausgegeben', 'Vorgesehen')
          AND groesse IS NULL AND hersteller IS NULL AND interne_nummer IS NULL
          AND barcode IS NULL AND bemerkung IS NULL AND waschzaehler = 0
          AND NOT EXISTS (SELECT 1 FROM waesche_historie h WHERE h.kleidung_id = kleidung.id)
    """, (wehr_id, mitglied_id))
    db_execute(cursor, """
        UPDATE kleidung
        SET mitglied_id = NULL,
            status = CASE WHEN status IN ('Ausgegeben', 'Vorgesehen') AND aktiv = TRUE THEN 'Verfügbar' ELSE status END
        WHERE wehr_id = ? AND mitglied_id = ?
    """, (wehr_id, mitglied_id))
    db_execute(cursor, "DELETE FROM dienstgradabzeichen_zuordnung WHERE mitglied_id = ?", (mitglied_id,))
    db_execute(cursor, "DELETE FROM mitglieder_excel_ids WHERE wehr_id = ? AND mitglied_id = ?", (wehr_id, mitglied_id))
    db_execute(cursor, "DELETE FROM mitglieder WHERE wehr_id = ? AND id = ?", (wehr_id, mitglied_id))


def ergaenze_standardkleidung(cursor, wehr_id, mitglied_id):
    db_execute(cursor, """
        INSERT INTO kleidung (wehr_id, kleidungsart_id, mitglied_id, status, waschzaehler, aktiv)
        SELECT DISTINCT m.wehr_id, ka.id, m.id, 'Vorgesehen', 0, TRUE
        FROM mitglieder m
        JOIN wehr_kleidungsstandard wks ON wks.wehr_id = m.wehr_id
        JOIN kleidungsarten ka ON ka.id = wks.kleidungsart_id
        WHERE m.id = ? AND m.wehr_id = ? AND m.aktiv = TRUE AND ka.aktiv = TRUE
          AND (ka.wehr_id IS NULL OR ka.wehr_id = m.wehr_id)
          AND ka.bereich IN ('Einsatzkleidung', 'Ausgehuniform')
          AND NOT EXISTS (
              SELECT 1 FROM kleidung k
              WHERE k.wehr_id = m.wehr_id AND k.mitglied_id = m.id
                AND k.kleidungsart_id = ka.id AND k.aktiv = TRUE
          )
    """, (mitglied_id, wehr_id))
    return cursor.rowcount


def speichere_mitglieder_import(cursor, wehr_id, eintraege, plan):
    neu = 0
    aktualisiert = 0
    ersetzt = 0
    ids = 0
    spinde = 0
    ausstattung = 0
    for e, schritt in zip(eintraege, plan, strict=True):
        mitglied_id = schritt["mitglied_id"]
        aktion = schritt["aktion"]
        if aktion == "Überspringen":
            continue
        externe_id = e["externe_id"]
        if aktion == "Ersetzen":
            if not externe_id:
                db_execute(cursor, "SELECT externe_id FROM mitglieder_excel_ids WHERE mitglied_id = ?", (mitglied_id,))
                bisher = cursor.fetchone()
                externe_id = bisher["externe_id"] if bisher else ""
            loesche_mitglied_fuer_excel(cursor, wehr_id, mitglied_id)
            ersetzt += 1
        if aktion == "Aktualisieren":
            if schritt["spind_aendern"]:
                db_execute(cursor, "UPDATE mitglieder SET spindnummer = ? WHERE id = ? AND wehr_id = ?",
                           (e["spind"], mitglied_id, wehr_id))
            if schritt["grad_aendern"] and schritt["dienstgrad_id"] != schritt["bestand"]["dienstgrad_id"]:
                db_execute(cursor, "DELETE FROM dienstgradabzeichen_zuordnung WHERE mitglied_id = ?", (mitglied_id,))
                db_execute(cursor, "UPDATE mitglieder SET dienstgrad_id = ? WHERE id = ? AND wehr_id = ?",
                           (schritt["dienstgrad_id"], mitglied_id, wehr_id))
            aktualisiert += 1

        if aktion in ("Mitglied anlegen", "Ersetzen"):
            db_execute(cursor, """
                INSERT INTO mitglieder
                    (wehr_id, vorname, nachname, geschlecht, spindnummer, dienstgrad_id, aktiv, bemerkung)
                VALUES (?, ?, ?, ?, ?, ?, TRUE, '')
                RETURNING id
            """, (wehr_id, e["vorname"], e["nachname"], e["geschlecht"] or None,
                  e["spind"] or None, schritt["dienstgrad_id"]))
            mitglied_id = cursor.fetchone()["id"]
            neu += aktion == "Mitglied anlegen"

        if mitglied_id:
            ausstattung += ergaenze_standardkleidung(cursor, wehr_id, mitglied_id)

        if externe_id and (
            aktion in ("Mitglied anlegen", "Ersetzen", "Externe ID ergänzen")
            or (aktion == "Aktualisieren" and not schritt["bestand"]["hat_externe_id"])
        ):
            db_execute(cursor, """
                INSERT INTO mitglieder_excel_ids (wehr_id, externe_id, mitglied_id)
                VALUES (?, ?, ?)
            """, (wehr_id, externe_id, mitglied_id))
            ids += 1

        if e["spind"] and (
            aktion in ("Mitglied anlegen", "Spind erfassen", "Ersetzen") or schritt.get("spind_aendern")
        ):
            db_execute(cursor, """
                INSERT INTO wehr_spinde (wehr_id, nummer)
                VALUES (?, ?)
                ON CONFLICT (wehr_id, nummer) DO NOTHING
            """, (wehr_id, e["spind"]))
            spinde += cursor.rowcount

    return (f"{neu} Mitglieder angelegt, {aktualisiert} aktualisiert, {ersetzt} ersetzt, "
            f"{ids} externe IDs zugeordnet, {spinde} Spinde erfasst, "
            f"{ausstattung} Standardeinträge angelegt.")


@app.route("/mitglieder/excel", methods=["GET", "POST"])
@kleiderkammer_required
def mitglieder_excel():
    vorschau = None
    fehler = None
    meldung = session.pop("mitglieder_import_meldung", None)
    token = None
    wehr_id = get_aktive_wehr_id()
    zielwehr = None
    excel_wehr = None
    if request.method == "POST":
        verbindung = hole_db_verbindung()
        cursor = verbindung.cursor()
        try:
            uebernehmen = request.form.get("aktion") == "uebernehmen"
            if not wehr_id:
                raise ValueError("Bitte zuerst die Zielwehr oben auswählen.")

            if uebernehmen and not USING_POSTGRES:
                cursor.execute("BEGIN IMMEDIATE")
            sperre = " FOR UPDATE" if uebernehmen and USING_POSTGRES else ""
            db_execute(cursor, "SELECT id, name, kuerzel FROM wehren WHERE id = ?" + sperre, (wehr_id,))
            wehr = cursor.fetchone()
            if not wehr:
                raise ValueError("Die gewählte Wehr wurde nicht gefunden.")

            zielwehr = dict(wehr)
            jetzt = int(time())
            db_execute(cursor, "DELETE FROM mitglieder_excel_vorschauen WHERE ablauf < ?", (jetzt,))
            if uebernehmen:
                db_execute(cursor, """
                    SELECT daten FROM mitglieder_excel_vorschauen
                    WHERE token = ? AND benutzer_id = ? AND wehr_id = ?
                """ + sperre, (request.form.get("vorschau_token", ""), current_user.id, wehr_id))
                gespeichert = cursor.fetchone()
                if not gespeichert:
                    raise ValueError("Die Vorschau ist abgelaufen. Bitte die Datei erneut auswählen.")
                daten = json.loads(gespeichert["daten"])
                if not isinstance(daten, dict) or daten.get("zielwehr") != zielwehr:
                    raise ValueError("Bitte eine neue Vorschau für die gewählte Zielwehr erstellen.")
                eintraege, alter_plan = daten["eintraege"], daten["plan"]
                _, excel_wehr = excel_wehrabweichung(wehr, eintraege)
                plan = plane_mitglieder_import(cursor, wehr, eintraege, sperren=True)
                if plan != alter_plan:
                    raise ValueError("Die Daten haben sich geändert. Bitte eine neue Vorschau erstellen.")
                token = request.form.get("vorschau_token")
                vorschau = [dict(e, **p) for e, p in zip(eintraege, plan, strict=True)]
                if excel_wehr and request.form.get("wehr_bestaetigen") != "1":
                    raise ValueError("Bitte bestätige, dass der Excel-Name zur angezeigten Zielwehr gehört.")
                waehle_importaktionen(eintraege, plan, request.form)
                ergebnis = speichere_mitglieder_import(cursor, wehr_id, eintraege, plan)
                db_execute(cursor, "DELETE FROM mitglieder_excel_vorschauen WHERE token = ?",
                           (request.form.get("vorschau_token"),))
                verbindung.commit()
                session["mitglieder_import_meldung"] = ergebnis
                return redirect(url_for("mitglieder_excel"))

            datei = request.files.get("excel_datei")
            if not datei or not datei.filename.lower().endswith(".xlsx"):
                raise ValueError("Bitte eine Excel-Datei im Format .xlsx auswählen.")
            eintraege = lies_mitglieder_excel(datei)
            _, excel_wehr = excel_wehrabweichung(wehr, eintraege)
            plan = plane_mitglieder_import(cursor, wehr, eintraege)
            token = token_urlsafe(24)
            db_execute(cursor, """
                INSERT INTO mitglieder_excel_vorschauen (token, benutzer_id, wehr_id, ablauf, daten)
                VALUES (?, ?, ?, ?, ?)
            """, (token, current_user.id, wehr_id, jetzt + 1800, json.dumps({
                "eintraege": eintraege, "plan": plan, "zielwehr": zielwehr
            })))
            verbindung.commit()
            vorschau = [dict(e, **p) for e, p in zip(eintraege, plan, strict=True)]
        except ValueError as meldung_fehler:
            verbindung.rollback()
            fehler = str(meldung_fehler)
        except (sqlite3.DatabaseError, PsycopgError):
            verbindung.rollback()
            app.logger.exception("Mitgliederimport konnte nicht abgeschlossen werden")
            fehler = "Die Übernahme konnte nicht abgeschlossen werden. Es wurden keine Mitglieder oder Spinde geändert."
        finally:
            verbindung.close()

    return render_template(
        "mitglieder_excel.html",
        spalten=MITGLIEDER_EXCEL_SPALTEN,
        vorschau=vorschau,
        token=token,
        wehr_id=wehr_id,
        zielwehr=zielwehr,
        excel_wehr=excel_wehr,
        meldung=meldung,
        fehler=fehler,
    ), 400 if fehler else 200


@app.route("/mitglieder/neu")
@kleiderkammer_required
def mitglied_neu():
    return redirect(url_for("mitglieder_excel"))


def abzeichen_stueckzahl(paarzahl):
    paarzahl = paarzahl.strip()
    if not paarzahl.isascii() or not paarzahl.isdecimal() or len(paarzahl) > 10:
        raise ValueError("Bitte eine ganze, nicht negative Paarzahl eingeben.")
    paare = int(paarzahl)
    if paare > 1073741823:
        raise ValueError("Die eingegebene Paarzahl ist zu groß.")
    return paare * 2


def dienstgrad_fuer_mitglied(grad, geschlecht):
    maennlich = (grad["bezeichnung_maennlich"] or "").strip()
    weiblich = (grad["bezeichnung_weiblich"] or "").strip()
    if geschlecht in {"weiblich", "w", "frau", "f", "female"}:
        return weiblich or maennlich
    if geschlecht in {"männlich", "maennlich", "m", "mann", "male"}:
        return maennlich or weiblich
    return " / ".join(dict.fromkeys(filter(None, (maennlich, weiblich))))



@app.route("/mitglieder/<int:id>/dienstgrad", methods=["POST"])
@kleiderkammer_required
def mitglied_dienstgrad_speichern(id):
    aktive_wehr = get_aktive_wehr_id()
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()
    sperre = " FOR UPDATE" if USING_POSTGRES else ""

    try:
        if not USING_POSTGRES:
            cursor.execute("BEGIN IMMEDIATE")

        wehr_filter = " AND wehr_id = ?" if aktive_wehr else ""
        params = (id, aktive_wehr) if aktive_wehr else (id,)
        db_execute(cursor, """
            SELECT wehr_id, dienstgrad_id FROM mitglieder
            WHERE id = ? AND aktiv = TRUE
        """ + wehr_filter + sperre, params)
        mitglied = cursor.fetchone()
        if not mitglied:
            abort(404)

        dienstgrad_id = request.form.get("dienstgrad_id", type=int)
        anzahl = abzeichen_stueckzahl(request.form.get("paare", ""))
        wehr_id = mitglied["wehr_id"]

        # Dieselben Bestandszeilen sperren wie beim Ändern des Gesamtbestands.
        db_execute(cursor, """
            SELECT id, dienstgrad_id, gesamtbestand
            FROM dienstgradabzeichen_bestand
            WHERE wehr_id = ?
            ORDER BY id
        """ + sperre, (wehr_id,))
        bestaende = {row["dienstgrad_id"]: row for row in cursor.fetchall()}
        bestand = bestaende.get(dienstgrad_id)

        db_execute(cursor, """
            SELECT id FROM dienstgrade WHERE id = ? AND aktiv = TRUE
        """, (dienstgrad_id,))
        if not cursor.fetchone():
            raise ValueError("Bitte einen aktiven Dienstgrad auswählen.")
        if anzahl and bestand is None:
            raise ValueError("Für diesen Dienstgrad ist kein Abzeichenbestand der Wehr hinterlegt.")

        if bestand is not None:
            db_execute(cursor, """
                SELECT
                    COALESCE(SUM(CASE WHEN mitglied_id = ? THEN anzahl ELSE 0 END), 0) AS bisher,
                    COALESCE(SUM(CASE WHEN mitglied_id <> ? THEN anzahl ELSE 0 END), 0) AS andere
                FROM dienstgradabzeichen_zuordnung
                WHERE bestand_id = ?
            """, (id, id, bestand["id"]))
            ausgabe = cursor.fetchone()
            # Ein vorhandenes Einzelstück bei unveränderter Ausgabe beibehalten.
            if dienstgrad_id == mitglied["dienstgrad_id"] and anzahl == ausgabe["bisher"] // 2 * 2:
                anzahl = ausgabe["bisher"]
            if anzahl and anzahl > bestand["gesamtbestand"] - ausgabe["andere"]:
                raise ValueError("Der verfügbare Bestand reicht für diese Ausgabe nicht aus.")

        db_execute(cursor, """
            DELETE FROM dienstgradabzeichen_zuordnung
            WHERE mitglied_id = ?
              AND bestand_id IN (SELECT id FROM dienstgradabzeichen_bestand WHERE wehr_id = ?)
        """, (id, wehr_id))
        if anzahl:
            db_execute(cursor, """
                INSERT INTO dienstgradabzeichen_zuordnung (mitglied_id, bestand_id, anzahl)
                VALUES (?, ?, ?)
            """, (id, bestand["id"], anzahl))

        db_execute(cursor, "UPDATE mitglieder SET dienstgrad_id = ? WHERE id = ?", (dienstgrad_id, id))
        verbindung.commit()
        flash("Dienstgrad und Abzeichenausgabe wurden gespeichert.", "success")
    except ValueError as fehler:
        flash(str(fehler), "danger")
    finally:
        verbindung.close()

    return redirect(url_for("mitglied_detail", id=id, bereich=request.args.get("bereich")))


@app.route("/mitglieder/<int:id>/status", methods=["POST"])
@kleiderkammer_required
def mitglied_status_speichern(id):
    aktive_wehr = get_aktive_wehr_id()
    aktion = request.form.get("aktion")
    if aktion not in ("spindwechsel", "spind_freigeben", "austritt"):
        abort(400)

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()
    sperre = " FOR UPDATE" if USING_POSTGRES else ""
    wehr_filter = " AND wehr_id = ?" if aktive_wehr else ""
    params = (id, aktive_wehr) if aktive_wehr else (id,)
    try:
        if not USING_POSTGRES:
            cursor.execute("BEGIN IMMEDIATE")

        db_execute(cursor, "SELECT wehr_id FROM mitglieder WHERE id = ?" + wehr_filter, params)
        ziel = cursor.fetchone()
        if not ziel:
            abort(404)
        wehr_id = ziel["wehr_id"]

        # Spindwechsel und Excel-Import derselben Wehr nacheinander durchführen.
        db_execute(cursor, "SELECT id FROM wehren WHERE id = ?" + sperre, (wehr_id,))
        if not cursor.fetchone():
            abort(404)
        db_execute(cursor, """
            SELECT spindnummer, aktiv FROM mitglieder WHERE id = ? AND wehr_id = ?
        """ + sperre, (id, wehr_id))
        mitglied = cursor.fetchone()
        if not mitglied:
            abort(404)
        bisher = mitglied["spindnummer"]
        if (bisher or "") != request.form.get("bisheriger_spind", ""):
            raise ValueError("Die Spindzuordnung hat sich geändert. Bitte prüfe die aktuelle Zuordnung.")
        spind = bisher
        aktiv = bool(mitglied["aktiv"])

        if aktion == "spindwechsel":
            if not aktiv:
                raise ValueError("Für inaktive Mitglieder kann kein neuer Spind belegt werden.")
            db_execute(cursor, """
                SELECT s.nummer FROM wehr_spinde s
                WHERE s.wehr_id = ? AND s.nummer = ?
                  AND NOT EXISTS (
                      SELECT 1 FROM mitglieder m
                      WHERE m.wehr_id = s.wehr_id
                        AND LOWER(TRIM(m.spindnummer)) = LOWER(TRIM(s.nummer))
                  )
            """, (wehr_id, request.form.get("spindnummer", "")))
            zielspind = cursor.fetchone()
            if not zielspind:
                raise ValueError("Der gewählte Spind ist nicht mehr frei.")
            spind = zielspind["nummer"]
            meldung = "Spindwechsel gespeichert."
        elif aktion == "spind_freigeben":
            spind = None
            meldung = "Der Spind wurde freigegeben."
        else:
            aktiv = False
            if request.form.get("spind_freigeben") == "1":
                spind = None
            meldung = "Mitglied inaktiv gesetzt. Offene Rückgaben bleiben sichtbar."

        if bisher and bisher != spind:
            db_execute(cursor, """
                INSERT INTO wehr_spinde (wehr_id, nummer)
                SELECT ?, ?
                WHERE NOT EXISTS (
                    SELECT 1 FROM wehr_spinde
                    WHERE wehr_id = ? AND LOWER(TRIM(nummer)) = LOWER(TRIM(?))
                )
                ON CONFLICT (wehr_id, nummer) DO NOTHING
            """, (wehr_id, bisher.strip(), wehr_id, bisher))
        db_execute(cursor, """
            UPDATE mitglieder SET aktiv = ?, spindnummer = ? WHERE id = ? AND wehr_id = ?
        """, (aktiv, spind, id, wehr_id))
        verbindung.commit()
        flash(meldung, "success")
    except ValueError as fehler:
        flash(str(fehler), "danger")
    finally:
        verbindung.close()

    return redirect(url_for("mitglied_detail", id=id, bereich=request.form.get("bereich")))


@app.route("/mitglieder/<int:id>/abzeichen-zurueck", methods=["POST"])
@kleiderkammer_required
def mitglied_abzeichen_zurueckgeben(id):
    aktive_wehr = get_aktive_wehr_id()
    bestand_id = request.form.get("bestand_id", type=int)
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()
    sperre = " FOR UPDATE" if USING_POSTGRES else ""
    wehr_filter = " AND wehr_id = ?" if aktive_wehr else ""
    params = (id, aktive_wehr) if aktive_wehr else (id,)
    try:
        if not USING_POSTGRES:
            cursor.execute("BEGIN IMMEDIATE")
        db_execute(cursor, """
            SELECT wehr_id FROM mitglieder WHERE id = ? AND aktiv = FALSE
        """ + wehr_filter + sperre, params)
        mitglied = cursor.fetchone()
        if not mitglied:
            abort(404)
        db_execute(cursor, """
            SELECT id FROM dienstgradabzeichen_bestand WHERE id = ? AND wehr_id = ?
        """ + sperre, (bestand_id, mitglied["wehr_id"]))
        if not cursor.fetchone():
            abort(404)
        db_execute(cursor, """
            SELECT anzahl FROM dienstgradabzeichen_zuordnung WHERE mitglied_id = ? AND bestand_id = ?
        """, (id, bestand_id))
        ausgabe = cursor.fetchone()
        if not ausgabe or not ausgabe["anzahl"]:
            raise ValueError("Für dieses Abzeichen ist keine Rückgabe mehr offen.")

        bisher = ausgabe["anzahl"]
        if request.form.get("anzahl_bisher", type=int) != bisher:
            raise ValueError("Die offene Stückzahl hat sich geändert. Bitte prüfe die Rückgabe erneut.")
        if request.form.get("komplett") == "1":
            anz = bisher
        else:
            anz = abzeichen_stueckzahl(request.form.get("paare", ""))
        if not 0 < anz <= bisher:
            raise ValueError("Bitte eine gültige Anzahl ausgegebener Paare zurückbuchen.")
        if anz == bisher:
            db_execute(cursor, """
                DELETE FROM dienstgradabzeichen_zuordnung WHERE mitglied_id = ? AND bestand_id = ?
            """, (id, bestand_id))
        else:
            db_execute(cursor, """
                UPDATE dienstgradabzeichen_zuordnung SET anzahl = ?
                WHERE mitglied_id = ? AND bestand_id = ?
            """, (bisher - anz, id, bestand_id))
        verbindung.commit()
        flash("Dienstgradabzeichen wurden zurückgebucht.", "success")
    except ValueError as fehler:
        flash(str(fehler), "danger")
    finally:
        verbindung.close()

    return redirect(url_for("mitglied_detail", id=id, bereich=request.form.get("bereich")))


@app.route("/mitglieder/<int:id>")
@lesend_mit_wehrleitung(*KLEIDERKAMMER_ROLLEN)
def mitglied_detail(id):
    aktive_wehr = get_aktive_wehr_id()
    bereich = request.args.get("bereich", "Einsatzkleidung")

    if bereich not in ["Einsatzkleidung", "Ausgehuniform"]:
        bereich = "Einsatzkleidung"

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    # ---------------------------------------------------------
    # Mitglied + Dienstgrad laden
    # ---------------------------------------------------------
    if aktive_wehr:
        db_execute(cursor, """
            SELECT
                m.id,
                m.wehr_id,
                m.vorname,
                m.nachname,
                m.spindnummer,
                m.aktiv,
                m.bemerkung,
                m.geschlecht,
                m.dienstgrad_id,

                d.bezeichnung_maennlich,
                d.bezeichnung_weiblich,
                d.sortierung AS dienstgrad_sortierung,
                d.bild_datei,

                w.name AS wehr_name

            FROM mitglieder m

            LEFT JOIN wehren w
                ON m.wehr_id = w.id

            LEFT JOIN dienstgrade d
                ON m.dienstgrad_id = d.id

            WHERE m.id = ?
              AND m.wehr_id = ?
        """, (
            id,
            aktive_wehr
        ))
    else:
        db_execute(cursor, """
            SELECT
                m.id,
                m.wehr_id,
                m.vorname,
                m.nachname,
                m.spindnummer,
                m.aktiv,
                m.bemerkung,
                m.geschlecht,
                m.dienstgrad_id,

                d.bezeichnung_maennlich,
                d.bezeichnung_weiblich,
                d.sortierung AS dienstgrad_sortierung,
                d.bild_datei,

                w.name AS wehr_name

            FROM mitglieder m

            LEFT JOIN wehren w
                ON m.wehr_id = w.id

            LEFT JOIN dienstgrade d
                ON m.dienstgrad_id = d.id

            WHERE m.id = ?
        """, (id,))

    mitglied = cursor.fetchone()

    if not mitglied:
        verbindung.close()
        abort(404)

    # ---------------------------------------------------------
    # Angezeigte Dienstgradbezeichnung bestimmen
    # ---------------------------------------------------------
    geschlecht = (mitglied["geschlecht"] or "").strip().lower()
    dienstgrad_bezeichnung = dienstgrad_fuer_mitglied(mitglied, geschlecht)

    # ---------------------------------------------------------
    # Dienstgradabzeichen des Mitglieds laden
    # ---------------------------------------------------------
    dienstgradabzeichen = None

    if mitglied["dienstgrad_id"]:
        db_execute(cursor, """
            SELECT
                dab.id AS bestand_id,
                dab.gesamtbestand,

                COALESCE(daz.anzahl, 0) AS anzahl_mitglied,

                COALESCE((
                    SELECT SUM(daz2.anzahl)
                    FROM dienstgradabzeichen_zuordnung daz2
                    WHERE daz2.bestand_id = dab.id
                ), 0) AS ausgegeben_gesamt

            FROM dienstgradabzeichen_bestand dab

            LEFT JOIN dienstgradabzeichen_zuordnung daz
                ON daz.bestand_id = dab.id
               AND daz.mitglied_id = ?

            WHERE dab.wehr_id = ?
              AND dab.dienstgrad_id = ?
        """, (
            id,
            mitglied["wehr_id"],
            mitglied["dienstgrad_id"]
        ))

        dienstgradabzeichen = cursor.fetchone()

    # ---------------------------------------------------------
    # Kleidung des Mitglieds laden
    # ---------------------------------------------------------
    db_execute(cursor, """
        SELECT
            k.id,
            k.groesse,
            k.hersteller,
            k.interne_nummer,
            k.barcode,
            k.status,
            k.waschzaehler,
            k.bemerkung,
            k.aktiv,
            ka.bezeichnung,
            ka.bereich,
            ka.sortierung,

            CASE
                WHEN k.groesse IS NULL
                 AND k.hersteller IS NULL
                 AND k.interne_nummer IS NULL
                 AND k.barcode IS NULL
                 AND k.bemerkung IS NULL
                 AND k.waschzaehler = 0
                 AND k.aktiv = TRUE
                 AND k.status IN ('Ausgegeben', 'Vorgesehen')
                 AND NOT EXISTS (
                     SELECT 1
                     FROM waesche_historie wh
                     WHERE wh.kleidung_id = k.id
                 )
                THEN TRUE
                ELSE FALSE
            END AS darf_entfernt_werden

        FROM kleidung k

        JOIN kleidungsarten ka
            ON k.kleidungsart_id = ka.id

        WHERE k.mitglied_id = ?
          AND k.wehr_id = ?
          AND ka.bereich = ?

        ORDER BY
            ka.sortierung ASC,
            ka.bezeichnung ASC
    """, (
        id,
        mitglied["wehr_id"],
        bereich
    ))

    kleidung_liste = cursor.fetchall()
    if not mitglied["aktiv"]:
        kleidung_liste = [
            k for k in kleidung_liste if k["aktiv"] and k["status"] in ("Ausgegeben", "Zur Wäsche")
        ]

    freie_spinde = []
    offene_abzeichen = []
    offene_kleidung = []
    if mitglied["aktiv"]:
        db_execute(cursor, """
            SELECT s.nummer FROM wehr_spinde s
            WHERE s.wehr_id = ? AND NOT EXISTS (
                SELECT 1 FROM mitglieder m WHERE m.wehr_id = s.wehr_id
                    AND LOWER(TRIM(m.spindnummer)) = LOWER(TRIM(s.nummer))
            )
            ORDER BY s.nummer
        """, (mitglied["wehr_id"],))
        freie_spinde = cursor.fetchall()
    else:
        db_execute(cursor, """
            SELECT ka.bereich, COUNT(*) AS anzahl FROM kleidung k
            JOIN kleidungsarten ka ON ka.id = k.kleidungsart_id
            WHERE k.mitglied_id = ? AND k.wehr_id = ? AND k.aktiv = TRUE
                AND k.status IN ('Ausgegeben', 'Zur Wäsche')
            GROUP BY ka.bereich
            ORDER BY ka.bereich
        """, (id, mitglied["wehr_id"]))
        offene_kleidung = cursor.fetchall()
        db_execute(cursor, """
            SELECT b.id AS bestand_id, z.anzahl, d.bezeichnung_maennlich, d.bezeichnung_weiblich
            FROM dienstgradabzeichen_zuordnung z
            JOIN dienstgradabzeichen_bestand b ON b.id = z.bestand_id
            JOIN dienstgrade d ON d.id = b.dienstgrad_id
            WHERE z.mitglied_id = ? AND b.wehr_id = ? AND z.anzahl > 0
            ORDER BY d.sortierung, b.id
        """, (id, mitglied["wehr_id"]))
        offene_abzeichen = [
            dict(abzeichen, bezeichnung=dienstgrad_fuer_mitglied(abzeichen, geschlecht))
            for abzeichen in cursor.fetchall()
        ]

    kann_dienstgrad_bearbeiten = mitglied["aktiv"]
    dienstgrade = []
    if kann_dienstgrad_bearbeiten:
        db_execute(cursor, """
            SELECT id, bezeichnung_maennlich, bezeichnung_weiblich
            FROM dienstgrade
            WHERE aktiv = TRUE
            ORDER BY sortierung, id
        """)
        dienstgrade = [
            {"id": grad["id"], "bezeichnung": dienstgrad_fuer_mitglied(grad, geschlecht)}
            for grad in cursor.fetchall()
        ]

    verbindung.close()

    return render_template(
        "mitglied_detail.html",
        mitglied=mitglied,
        kleidung=kleidung_liste,
        bereich=bereich,
        dienstgrad_bezeichnung=dienstgrad_bezeichnung,
        dienstgradabzeichen=dienstgradabzeichen,
        dienstgrade=dienstgrade,
        freie_spinde=freie_spinde,
        offene_kleidung=offene_kleidung,
        offene_abzeichen=offene_abzeichen,
        kann_dienstgrad_bearbeiten=kann_dienstgrad_bearbeiten,
    )

@app.route("/mitglieder/<int:id>/kleidung/hinzufuegen", methods=["GET", "POST"])
@kleiderkammer_required
def mitglied_kleidung_hinzufuegen(id):
    aktive_wehr = get_aktive_wehr_id()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    # ---------------------------------------------------------
    # Mitglied laden
    # ---------------------------------------------------------
    if aktive_wehr:
        db_execute(cursor, """
            SELECT
                m.id,
                m.wehr_id,
                m.vorname,
                m.nachname,
                m.spindnummer
            FROM mitglieder m
            WHERE m.id = ?
              AND m.wehr_id = ?
              AND m.aktiv = TRUE
        """, (
            id,
            aktive_wehr
        ))
    else:
        db_execute(cursor, """
            SELECT
                m.id,
                m.wehr_id,
                m.vorname,
                m.nachname,
                m.spindnummer
            FROM mitglieder m
            WHERE m.id = ?
              AND m.aktiv = TRUE
        """, (id,))

    mitglied = cursor.fetchone()

    if not mitglied:
        verbindung.close()
        abort(404)

    kleidungsarten = lade_kleidungsarten(cursor, mitglied["wehr_id"])

    # ---------------------------------------------------------
    # Neue Kleidungsart beim Mitglied hinzufügen
    # ---------------------------------------------------------
    if request.method == "POST":
        kleidungsart_id = request.form.get(
            "kleidungsart_id",
            ""
        ).strip()

        if not kleidungsart_id:
            verbindung.close()

            flash(
                "Bitte eine Kleidungsart auswählen.",
                "danger"
            )

            return redirect(url_for(
                "mitglied_kleidung_hinzufuegen",
                id=id
            ))

        try:
            kleidungsart_id = int(kleidungsart_id)
        except ValueError:
            verbindung.close()

            flash(
                "Ungültige Kleidungsart.",
                "danger"
            )

            return redirect(url_for(
                "mitglied_kleidung_hinzufuegen",
                id=id
            ))

        # Prüfen, ob die Kleidungsart tatsächlich existiert
        db_execute(cursor, """
            SELECT
                id,
                bezeichnung,
                bereich
            FROM kleidungsarten
            WHERE id = ? AND aktiv = TRUE AND (wehr_id IS NULL OR wehr_id = ?)
        """, (kleidungsart_id, mitglied["wehr_id"]))

        kleidungsart = cursor.fetchone()

        if not kleidungsart:
            verbindung.close()
            abort(404)

        try:
            db_execute(cursor, """
                INSERT INTO kleidung (
                    wehr_id,
                    kleidungsart_id,
                    mitglied_id,
                    status,
                    waschzaehler,
                    aktiv
                )
                VALUES (
                    ?, ?, ?, 'Vorgesehen', 0, TRUE
                )
            """, (
                mitglied["wehr_id"],
                kleidungsart_id,
                mitglied["id"]
            ))

            verbindung.commit()

            flash(
                f"{kleidungsart['bezeichnung']} wurde dem Mitglied hinzugefügt.",
                "success"
            )

            return redirect(url_for(
                "mitglied_detail",
                id=mitglied["id"],
                bereich=kleidungsart["bereich"]
            ))

        except Exception as e:
            verbindung.rollback()

            print(
                "FEHLER mitglied_kleidung_hinzufuegen:",
                e
            )

            flash(
                "Kleidungsstück konnte nicht hinzugefügt werden.",
                "danger"
            )

        finally:
            verbindung.close()

    else:
        verbindung.close()

    return render_template(
        "mitglied_kleidung_hinzufuegen.html",
        mitglied=mitglied,
        kleidungsarten=kleidungsarten
    )

@app.route("/kleidung/<int:id>/eintrag-entfernen", methods=["POST"])
@kleiderkammer_required
def kleidung_eintrag_entfernen(id):
    aktive_wehr = get_aktive_wehr_id()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    try:
        # Kleidungsstück laden
        if aktive_wehr:
            db_execute(cursor, """
                SELECT
                    k.id,
                    k.wehr_id,
                    k.mitglied_id,
                    k.groesse,
                    k.hersteller,
                    k.interne_nummer,
                    k.barcode,
                    k.status,
                    k.waschzaehler,
                    k.bemerkung,
                    ka.bezeichnung,
                    ka.bereich
                FROM kleidung k
                JOIN kleidungsarten ka
                    ON k.kleidungsart_id = ka.id
                WHERE k.id = ?
                  AND k.wehr_id = ?
                  AND k.aktiv = TRUE
            """, (
                id,
                aktive_wehr
            ))
        else:
            db_execute(cursor, """
                SELECT
                    k.id,
                    k.wehr_id,
                    k.mitglied_id,
                    k.groesse,
                    k.hersteller,
                    k.interne_nummer,
                    k.barcode,
                    k.status,
                    k.waschzaehler,
                    k.bemerkung,
                    ka.bezeichnung,
                    ka.bereich
                FROM kleidung k
                JOIN kleidungsarten ka
                    ON k.kleidungsart_id = ka.id
                WHERE k.id = ?
                  AND k.aktiv = TRUE
            """, (id,))

        kleidungsstueck = cursor.fetchone()

        if not kleidungsstueck:
            abort(404)

        mitglied_id = kleidungsstueck["mitglied_id"]
        bereich = kleidungsstueck["bereich"]

        # Nur Einträge entfernen, die einem Mitglied zugeordnet sind
        if not mitglied_id:
            flash(
                "Dieser Eintrag ist keinem Mitglied zugeordnet.",
                "danger"
            )
            return redirect(url_for("kleidung"))

        # -----------------------------------------------------
        # Prüfen, ob bereits Inventardaten vorhanden sind
        # -----------------------------------------------------
        hat_inventardaten = any([
            kleidungsstueck["groesse"],
            kleidungsstueck["hersteller"],
            kleidungsstueck["interne_nummer"],
            kleidungsstueck["barcode"],
            kleidungsstueck["bemerkung"]
        ])

        if hat_inventardaten:
            flash(
                "Der Eintrag kann nicht entfernt werden, "
                "weil bereits Daten zum Kleidungsstück eingetragen wurden.",
                "danger"
            )

            return redirect(url_for(
                "mitglied_detail",
                id=mitglied_id,
                bereich=bereich
            ))

        # -----------------------------------------------------
        # Waschzähler prüfen
        # -----------------------------------------------------
        if kleidungsstueck["waschzaehler"] > 0:
            flash(
                "Der Eintrag kann nicht entfernt werden, "
                "weil bereits Waschvorgänge dokumentiert wurden.",
                "danger"
            )

            return redirect(url_for(
                "mitglied_detail",
                id=mitglied_id,
                bereich=bereich
            ))

        # -----------------------------------------------------
        # Wäschehistorie zusätzlich direkt prüfen
        # -----------------------------------------------------
        db_execute(cursor, """
            SELECT COUNT(*) AS anzahl
            FROM waesche_historie
            WHERE kleidung_id = ?
        """, (id,))

        historie = cursor.fetchone()

        if historie["anzahl"] > 0:
            flash(
                "Der Eintrag kann nicht entfernt werden, "
                "weil bereits eine Wäschehistorie vorhanden ist.",
                "danger"
            )

            return redirect(url_for(
                "mitglied_detail",
                id=mitglied_id,
                bereich=bereich
            ))

        # -----------------------------------------------------
        # Status prüfen
        # -----------------------------------------------------
        if kleidungsstueck["status"] not in ("Ausgegeben", "Vorgesehen"):
            flash(
                "Der Eintrag kann in seinem aktuellen Status "
                "nicht entfernt werden.",
                "danger"
            )

            return redirect(url_for(
                "mitglied_detail",
                id=mitglied_id,
                bereich=bereich
            ))

        # -----------------------------------------------------
        # Wirklich löschen
        # -----------------------------------------------------
        db_execute(cursor, """
            DELETE FROM kleidung
            WHERE id = ? AND mitglied_id = ? AND aktiv = TRUE AND status = ?
              AND groesse IS NULL AND hersteller IS NULL AND interne_nummer IS NULL
              AND barcode IS NULL AND bemerkung IS NULL AND waschzaehler = 0
              AND NOT EXISTS (SELECT 1 FROM waesche_historie h WHERE h.kleidung_id = kleidung.id)
        """, (id, mitglied_id, kleidungsstueck["status"]))

        if cursor.rowcount != 1:
            flash("Der Eintrag wurde inzwischen geändert.", "danger")
            return redirect(url_for("mitglied_detail", id=mitglied_id, bereich=bereich))

        verbindung.commit()

        flash(
            f"{kleidungsstueck['bezeichnung']} wurde beim Mitglied entfernt.",
            "success"
        )

        return redirect(url_for(
            "mitglied_detail",
            id=mitglied_id,
            bereich=bereich
        ))

    except Exception as e:
        verbindung.rollback()

        print("FEHLER kleidung_eintrag_entfernen:", e)

        flash(
            "Der Eintrag konnte nicht entfernt werden.",
            "danger"
        )

        return redirect(url_for("mitglieder"))

    finally:
        verbindung.close()

@app.route("/kleidung/<int:id>/bearbeiten", methods=["GET", "POST"])
@kleiderkammer_required
def kleidung_bearbeiten(id):
    aktive_wehr = get_aktive_wehr_id()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    if aktive_wehr:
        db_execute(cursor, """
            SELECT
                k.*,
                ka.bezeichnung,
                ka.bereich,
                m.vorname,
                m.nachname
            FROM kleidung k
            JOIN kleidungsarten ka
                ON k.kleidungsart_id = ka.id
            LEFT JOIN mitglieder m
                ON k.mitglied_id = m.id
            WHERE k.id = ?
              AND k.wehr_id = ?
        """, (id, aktive_wehr))
    else:
        db_execute(cursor, """
            SELECT
                k.*,
                ka.bezeichnung,
                ka.bereich,
                m.vorname,
                m.nachname
            FROM kleidung k
            JOIN kleidungsarten ka
                ON k.kleidungsart_id = ka.id
            LEFT JOIN mitglieder m
                ON k.mitglied_id = m.id
            WHERE k.id = ?
        """, (id,))

    kleidungsstueck = cursor.fetchone()

    if not kleidungsstueck:
        verbindung.close()
        abort(404)

    if request.method == "POST":
        groesse = request.form.get("groesse", "").strip()
        hersteller = request.form.get("hersteller", "").strip()
        interne_nummer = request.form.get("interne_nummer", "").strip()
        barcode = request.form.get("barcode", "").strip()
        bemerkung = request.form.get("bemerkung", "").strip()

        try:
            db_execute(cursor, """
                UPDATE kleidung
                SET groesse = ?,
                    hersteller = ?,
                    interne_nummer = ?,
                    barcode = ?,
                    bemerkung = ?
                WHERE id = ?
            """, (
                groesse or None,
                hersteller or None,
                interne_nummer or None,
                barcode or None,
                bemerkung or None,
                id
            ))

            verbindung.commit()

            flash("Kleidungsstück wurde aktualisiert.", "success")

            mitglied_id = kleidungsstueck["mitglied_id"]
            bereich = kleidungsstueck["bereich"]

            if mitglied_id:
                return redirect(url_for(
                    "mitglied_detail",
                    id=mitglied_id,
                    bereich=bereich
                ))

            return redirect(url_for("kleidung"))

        except Exception as e:
            verbindung.rollback()

            print("FEHLER kleidung_bearbeiten:", e)

            flash(
                "Kleidungsstück konnte nicht gespeichert werden. "
                "Barcode oder interne Nummer ist möglicherweise bereits vergeben.",
                "danger"
            )

        finally:
            verbindung.close()

    # Wäschehistorie laden
    db_execute(cursor, """
        SELECT
            id,
            zur_waesche_am,
            zurueck_am,
            bemerkung
        FROM waesche_historie
        WHERE kleidung_id = ?
        ORDER BY zur_waesche_am DESC
    """, (id,))

    waesche_historie = cursor.fetchall()
    
    verbindung.close()

    return render_template(
        "kleidung_bearbeiten.html",
        kleidungsstueck=kleidungsstueck,
        waesche_historie=waesche_historie
    )

def lade_kleidungsarten(cursor, wehr_id):
    sql = """
        SELECT ka.id, ka.bezeichnung, ka.bereich, w.name AS wehr_name
        FROM kleidungsarten ka LEFT JOIN wehren w ON w.id = ka.wehr_id
        WHERE ka.aktiv = TRUE
    """
    if wehr_id is not None:
        sql += " AND (ka.wehr_id IS NULL OR ka.wehr_id = ?)"
    db_execute(cursor, sql + " ORDER BY ka.bereich, ka.sortierung, ka.bezeichnung, ka.id",
               (wehr_id,) if wehr_id is not None else ())
    return cursor.fetchall()


@app.route("/kleidung/neu", methods=["GET", "POST"])
@kleiderkammer_required
def kleidung_neu():
    aktive_wehr = get_aktive_wehr_id()

    if current_user.role == "admin":
        wehren = lade_alle_wehren()
    else:
        wehren = []

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    kleidungsarten = lade_kleidungsarten(cursor, None if current_user.role == "admin" else aktive_wehr)

    if request.method == "POST":
        kleidungsart_id = request.form.get("kleidungsart_id", "").strip()
        groesse = request.form.get("groesse", "").strip()
        hersteller = request.form.get("hersteller", "").strip()
        interne_nummer = request.form.get("interne_nummer", "").strip()
        barcode = request.form.get("barcode", "").strip()
        bemerkung = request.form.get("bemerkung", "").strip()

        if current_user.role == "admin":
            wehr_id = request.form.get("wehr_id") or aktive_wehr

            if not wehr_id:
                verbindung.close()
                flash("Bitte eine Wehr auswählen.", "danger")
                return redirect(url_for("kleidung_neu"))
        else:
            wehr_id = current_user.wehr_id

        if not kleidungsart_id:
            verbindung.close()
            flash("Bitte eine Kleidungsart auswählen.", "danger")
            return redirect(url_for("kleidung_neu"))

        try:
            kleidungsart_id = int(kleidungsart_id)
        except ValueError:
            verbindung.close()
            flash("Ungültige Kleidungsart.", "danger")
            return redirect(url_for("kleidung_neu"))

        db_execute(cursor, """
            SELECT id FROM kleidungsarten
            WHERE id = ? AND aktiv = TRUE AND (wehr_id IS NULL OR wehr_id = ?)
        """, (kleidungsart_id, wehr_id))
        if not cursor.fetchone():
            verbindung.close()
            flash("Diese Kleidungsart ist für die ausgewählte Wehr nicht verfügbar.", "danger")
            return redirect(url_for("kleidung_neu"))

        try:
            db_execute(cursor, """
                INSERT INTO kleidung (
                    wehr_id,
                    kleidungsart_id,
                    mitglied_id,
                    groesse,
                    hersteller,
                    interne_nummer,
                    barcode,
                    status,
                    waschzaehler,
                    bemerkung,
                    aktiv
                )
                VALUES (
                    ?, ?, NULL, ?, ?, ?, ?,
                    'Verfügbar', 0, ?, TRUE
                )
            """, (
                wehr_id,
                kleidungsart_id,
                groesse or None,
                hersteller or None,
                interne_nummer or None,
                barcode or None,
                bemerkung or None
            ))

            verbindung.commit()

            flash("Kleidungsstück wurde angelegt.", "success")

            return redirect(url_for("kleidung"))

        except Exception as e:
            verbindung.rollback()

            print("FEHLER kleidung_neu:", e)

            flash(
                "Kleidungsstück konnte nicht angelegt werden. "
                "Barcode oder interne Nummer ist möglicherweise bereits vergeben.",
                "danger"
            )

        finally:
            verbindung.close()

    else:
        verbindung.close()

    return render_template(
        "kleidung_neu.html",
        kleidungsarten=kleidungsarten,
        wehren=wehren,
        aktive_wehr=aktive_wehr
    )

@app.route("/kleidung/<int:id>/ausgeben", methods=["GET", "POST"])
@kleiderkammer_required
def kleidung_ausgeben(id):
    aktive_wehr = get_aktive_wehr_id()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    # Kleidungsstück laden
    if aktive_wehr:
        db_execute(cursor, """
            SELECT
                k.id,
                k.wehr_id,
                k.mitglied_id,
                k.status,
                k.aktiv,
                k.groesse,
                k.hersteller,
                k.interne_nummer,
                k.barcode,
                ka.bezeichnung,
                ka.bereich
            FROM kleidung k
            JOIN kleidungsarten ka
                ON k.kleidungsart_id = ka.id
            WHERE k.id = ?
              AND k.wehr_id = ?
        """, (id, aktive_wehr))
    else:
        db_execute(cursor, """
            SELECT
                k.id,
                k.wehr_id,
                k.mitglied_id,
                k.status,
                k.aktiv,
                k.groesse,
                k.hersteller,
                k.interne_nummer,
                k.barcode,
                ka.bezeichnung,
                ka.bereich
            FROM kleidung k
            JOIN kleidungsarten ka
                ON k.kleidungsart_id = ka.id
            WHERE k.id = ?
        """, (id,))

    kleidungsstueck = cursor.fetchone()

    if not kleidungsstueck:
        verbindung.close()
        abort(404)

    # Nur verfügbare aktive Kleidung darf ausgegeben werden
    if not kleidungsstueck["aktiv"]:
        verbindung.close()
        flash("Dieses Kleidungsstück ist außer Dienst.", "danger")
        return redirect(url_for("kleidung"))

    if kleidungsstueck["status"] != "Verfügbar":
        verbindung.close()
        flash("Dieses Kleidungsstück ist nicht verfügbar.", "danger")
        return redirect(url_for("kleidung"))

    if kleidungsstueck["mitglied_id"]:
        verbindung.close()
        flash("Dieses Kleidungsstück ist bereits einem Mitglied zugeordnet.", "danger")
        return redirect(url_for("kleidung"))

    # Nur aktive Mitglieder derselben Wehr laden
    db_execute(cursor, """
        SELECT
            id,
            vorname,
            nachname,
            spindnummer
        FROM mitglieder
        WHERE wehr_id = ?
          AND aktiv = TRUE
        ORDER BY nachname ASC, vorname ASC
    """, (kleidungsstueck["wehr_id"],))

    mitglieder = cursor.fetchall()

    if request.method == "POST":
        mitglied_id = request.form.get("mitglied_id", "").strip()

        if not mitglied_id:
            verbindung.close()
            flash("Bitte ein Mitglied auswählen.", "danger")
            return redirect(url_for("kleidung_ausgeben", id=id))

        try:
            mitglied_id = int(mitglied_id)
        except ValueError:
            verbindung.close()
            flash("Ungültiges Mitglied.", "danger")
            return redirect(url_for("kleidung_ausgeben", id=id))

        # Mitglied erneut kontrollieren
        db_execute(cursor, """
            SELECT
                id,
                wehr_id,
                aktiv
            FROM mitglieder
            WHERE id = ?
              AND wehr_id = ?
              AND aktiv = TRUE
        """, (
            mitglied_id,
            kleidungsstueck["wehr_id"]
        ))

        mitglied = cursor.fetchone()

        if not mitglied:
            verbindung.close()
            flash(
                "Das ausgewählte Mitglied gehört nicht zu dieser Wehr "
                "oder ist nicht aktiv.",
                "danger"
            )
            return redirect(url_for("kleidung_ausgeben", id=id))

        try:
            sperre = " FOR UPDATE" if USING_POSTGRES else ""
            db_execute(cursor, """
                SELECT id FROM mitglieder WHERE id = ? AND wehr_id = ? AND aktiv = TRUE
            """ + sperre, (mitglied_id, kleidungsstueck["wehr_id"]))
            if not cursor.fetchone():
                flash("Das ausgewählte Mitglied ist nicht mehr verfügbar.", "danger")
                return redirect(url_for("kleidung"))

            db_execute(cursor, """
                UPDATE kleidung
                SET mitglied_id = ?,
                    status = 'Ausgegeben'
                WHERE id = ?
                  AND wehr_id = ?
                  AND aktiv = TRUE
                  AND status = 'Verfügbar'
                  AND mitglied_id IS NULL
            """, (
                mitglied_id,
                id,
                kleidungsstueck["wehr_id"]
            ))

            if cursor.rowcount != 1:
                flash("Das Kleidungsstück ist nicht mehr verfügbar.", "danger")
                return redirect(url_for("kleidung"))

            db_execute(cursor, """
                DELETE FROM kleidung
                WHERE id = (
                    SELECT MIN(k.id) FROM kleidung k
                    WHERE k.wehr_id = ? AND k.mitglied_id = ? AND k.aktiv = TRUE
                      AND k.kleidungsart_id = (SELECT kleidungsart_id FROM kleidung WHERE id = ?)
                      AND k.status = 'Vorgesehen' AND k.waschzaehler = 0
                      AND k.groesse IS NULL AND k.hersteller IS NULL
                      AND k.interne_nummer IS NULL AND k.barcode IS NULL AND k.bemerkung IS NULL
                      AND NOT EXISTS (SELECT 1 FROM waesche_historie h WHERE h.kleidung_id = k.id)
                ) AND status = 'Vorgesehen'
            """, (kleidungsstueck["wehr_id"], mitglied_id, id))
            verbindung.commit()

            flash(
                "Kleidungsstück wurde dem Mitglied ausgegeben.",
                "success"
            )

            return redirect(url_for(
                "mitglied_detail",
                id=mitglied_id,
                bereich=kleidungsstueck["bereich"]
            ))

        except Exception as e:
            verbindung.rollback()

            print("FEHLER kleidung_ausgeben:", e)

            flash(
                "Das Kleidungsstück konnte nicht ausgegeben werden.",
                "danger"
            )

        finally:
            verbindung.close()

    else:
        verbindung.close()

    return render_template(
        "kleidung_ausgeben.html",
        kleidungsstueck=kleidungsstueck,
        mitglieder=mitglieder
    )

@app.route("/kleidung/<int:id>/zurueckgeben", methods=["GET", "POST"])
@kleiderkammer_required
def kleidung_zurueckgeben(id):
    aktive_wehr = get_aktive_wehr_id()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    if aktive_wehr:
        db_execute(cursor, """
            SELECT
                k.id,
                k.wehr_id,
                k.mitglied_id,
                k.status,
                k.aktiv,
                k.groesse,
                k.hersteller,
                k.interne_nummer,
                k.barcode,
                ka.bezeichnung,
                ka.bereich,
                m.vorname,
                m.nachname,
                m.spindnummer
            FROM kleidung k
            JOIN kleidungsarten ka
                ON k.kleidungsart_id = ka.id
            LEFT JOIN mitglieder m
                ON k.mitglied_id = m.id
            WHERE k.id = ?
              AND k.wehr_id = ?
        """, (id, aktive_wehr))
    else:
        db_execute(cursor, """
            SELECT
                k.id,
                k.wehr_id,
                k.mitglied_id,
                k.status,
                k.aktiv,
                k.groesse,
                k.hersteller,
                k.interne_nummer,
                k.barcode,
                ka.bezeichnung,
                ka.bereich,
                m.vorname,
                m.nachname,
                m.spindnummer
            FROM kleidung k
            JOIN kleidungsarten ka
                ON k.kleidungsart_id = ka.id
            LEFT JOIN mitglieder m
                ON k.mitglied_id = m.id
            WHERE k.id = ?
        """, (id,))

    kleidungsstueck = cursor.fetchone()

    if not kleidungsstueck:
        verbindung.close()
        abort(404)

    if not kleidungsstueck["aktiv"]:
        verbindung.close()
        flash("Dieses Kleidungsstück ist außer Dienst.", "danger")
        return redirect(url_for("kleidung"))

    if kleidungsstueck["status"] != "Ausgegeben":
        verbindung.close()
        flash(
            "Nur ausgegebene Kleidungsstücke können zurückgegeben werden.",
            "danger"
        )
        return redirect(url_for("kleidung"))

    if not kleidungsstueck["mitglied_id"]:
        verbindung.close()
        flash(
            "Dieses Kleidungsstück ist keinem Mitglied zugeordnet.",
            "danger"
        )
        return redirect(url_for("kleidung"))

    if request.method == "POST":
        mitglied_id = kleidungsstueck["mitglied_id"]

        try:
            db_execute(cursor, """
                UPDATE kleidung
                SET mitglied_id = NULL,
                    status = 'Verfügbar'
                WHERE id = ?
                  AND wehr_id = ?
                  AND aktiv = TRUE
                  AND status = 'Ausgegeben'
                  AND mitglied_id = ?
            """, (
                id,
                kleidungsstueck["wehr_id"],
                mitglied_id
            ))

            if cursor.rowcount != 1:
                flash("Das Kleidungsstück wurde bereits geändert.", "danger")
                return redirect(url_for("kleidung"))

            verbindung.commit()

            flash(
                "Kleidungsstück wurde zurückgegeben und ist wieder verfügbar.",
                "success"
            )

            if request.args.get("von") == "mitglied":
                return redirect(url_for("mitglied_detail", id=mitglied_id, bereich=kleidungsstueck["bereich"]))
            return redirect(url_for("kleidung"))

        except Exception as e:
            verbindung.rollback()

            print("FEHLER kleidung_zurueckgeben:", e)

            flash(
                "Kleidungsstück konnte nicht zurückgegeben werden.",
                "danger"
            )

        finally:
            verbindung.close()

    else:
        verbindung.close()

    return render_template(
        "kleidung_zurueckgeben.html",
        kleidungsstueck=kleidungsstueck
    )

@app.route("/kleidung/<int:id>/ausgabe-bestaetigen", methods=["POST"])
@kleiderkammer_required
def kleidung_ausgabe_bestaetigen(id):
    aktive_wehr = get_aktive_wehr_id()
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()
    try:
        wehr_filter = " AND wehr_id = ?" if aktive_wehr else ""
        params = (id, aktive_wehr) if aktive_wehr else (id,)
        db_execute(cursor, """
            UPDATE kleidung SET status = 'Ausgegeben'
            WHERE id = ? AND aktiv = TRUE AND status = 'Vorgesehen'
              AND EXISTS (
                  SELECT 1 FROM mitglieder m
                  WHERE m.id = kleidung.mitglied_id AND m.wehr_id = kleidung.wehr_id
                    AND m.aktiv = TRUE
              )
        """ + wehr_filter + " RETURNING mitglied_id", params)
        ausgabe = cursor.fetchone()
        if not ausgabe:
            abort(404)
        verbindung.commit()
    finally:
        verbindung.close()

    flash("Kleidungsstück als ausgegeben erfasst.", "success")
    return redirect(url_for("mitglied_detail", id=ausgabe["mitglied_id"], bereich=request.form.get("bereich")))


WAESCHE_KLEIDUNGSARTEN = {
    "einsatzjacke th", "einsatzjacke brand", "einsatzhose th", "einsatzhose brand",
}


@app.template_global()
def waesche_erlaubt(bezeichnung, bereich):
    return bereich == "Einsatzkleidung" and (bezeichnung or "").strip().casefold() in WAESCHE_KLEIDUNGSARTEN


@app.route("/kleidung/<int:id>/waesche", methods=["GET", "POST"])
@kleiderkammer_required
def kleidung_zur_waesche(id):
    aktive_wehr = get_aktive_wehr_id()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    if aktive_wehr:
        db_execute(cursor, """
            SELECT
                k.id,
                k.wehr_id,
                k.mitglied_id,
                k.status,
                k.aktiv,
                k.groesse,
                k.hersteller,
                k.interne_nummer,
                k.barcode,
                ka.bezeichnung,
                ka.bereich,
                m.vorname,
                m.nachname,
                m.spindnummer
            FROM kleidung k
            JOIN kleidungsarten ka
                ON k.kleidungsart_id = ka.id
            LEFT JOIN mitglieder m
                ON k.mitglied_id = m.id
            WHERE k.id = ?
              AND k.wehr_id = ?
        """, (id, aktive_wehr))
    else:
        db_execute(cursor, """
            SELECT
                k.id,
                k.wehr_id,
                k.mitglied_id,
                k.status,
                k.aktiv,
                k.groesse,
                k.hersteller,
                k.interne_nummer,
                k.barcode,
                ka.bezeichnung,
                ka.bereich,
                m.vorname,
                m.nachname,
                m.spindnummer
            FROM kleidung k
            JOIN kleidungsarten ka
                ON k.kleidungsart_id = ka.id
            LEFT JOIN mitglieder m
                ON k.mitglied_id = m.id
            WHERE k.id = ?
        """, (id,))

    kleidungsstueck = cursor.fetchone()

    if not kleidungsstueck:
        verbindung.close()
        abort(404)

    if not waesche_erlaubt(kleidungsstueck["bezeichnung"], kleidungsstueck["bereich"]):
        verbindung.close()
        abort(403)

    if not kleidungsstueck["aktiv"]:
        verbindung.close()
        flash("Dieses Kleidungsstück ist außer Dienst.", "danger")
        return redirect(url_for("kleidung"))

    if kleidungsstueck["status"] != "Ausgegeben":
        verbindung.close()
        flash(
            "Nur ausgegebene Kleidungsstücke können zur Wäsche gegeben werden.",
            "danger"
        )
        return redirect(url_for("kleidung"))

    if not kleidungsstueck["mitglied_id"]:
        verbindung.close()
        flash(
            "Das Kleidungsstück ist keinem Mitglied zugeordnet.",
            "danger"
        )
        return redirect(url_for("kleidung"))

    if request.method == "POST":
        bemerkung = request.form.get("bemerkung", "").strip()

        try:
            db_execute(cursor, """
                UPDATE kleidung
                SET status = 'Zur Wäsche'
                WHERE id = ?
                  AND wehr_id = ?
                  AND aktiv = TRUE
                  AND status = 'Ausgegeben'
                  AND mitglied_id IS NOT NULL
            """, (
                id,
                kleidungsstueck["wehr_id"]
            ))

            if cursor.rowcount != 1:
                return redirect(url_for("kleidung"))

            db_execute(cursor, """
                INSERT INTO waesche_historie (
                    kleidung_id,
                    zur_waesche_am,
                    bemerkung
                )
                VALUES (
                    ?,
                    CURRENT_TIMESTAMP,
                    ?
                )
            """, (
                id,
                bemerkung or None
            ))

            verbindung.commit()

            flash(
                "Kleidungsstück wurde zur Wäsche gegeben.",
                "success"
            )

            return redirect(url_for("kleidung"))

        except Exception as e:
            verbindung.rollback()

            print("FEHLER kleidung_zur_waesche:", e)

            flash(
                "Kleidungsstück konnte nicht zur Wäsche gegeben werden.",
                "danger"
            )

        finally:
            verbindung.close()

    else:
        verbindung.close()

    return render_template(
        "kleidung_waesche.html",
        kleidungsstueck=kleidungsstueck
    )

@app.route("/kleidung/<int:id>/waesche/zurueck", methods=["GET", "POST"])
@kleiderkammer_required
def kleidung_aus_waesche_zurueck(id):
    aktive_wehr = get_aktive_wehr_id()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    if aktive_wehr:
        db_execute(cursor, """
            SELECT
                k.id,
                k.wehr_id,
                k.mitglied_id,
                k.status,
                k.aktiv,
                k.waschzaehler,
                k.groesse,
                k.interne_nummer,
                k.barcode,
                ka.bezeichnung,
                ka.bereich,
                m.vorname,
                m.nachname,
                m.spindnummer
            FROM kleidung k
            JOIN kleidungsarten ka
                ON k.kleidungsart_id = ka.id
            LEFT JOIN mitglieder m
                ON k.mitglied_id = m.id
            WHERE k.id = ?
              AND k.wehr_id = ?
        """, (id, aktive_wehr))
    else:
        db_execute(cursor, """
            SELECT
                k.id,
                k.wehr_id,
                k.mitglied_id,
                k.status,
                k.aktiv,
                k.waschzaehler,
                k.groesse,
                k.interne_nummer,
                k.barcode,
                ka.bezeichnung,
                ka.bereich,
                m.vorname,
                m.nachname,
                m.spindnummer
            FROM kleidung k
            JOIN kleidungsarten ka
                ON k.kleidungsart_id = ka.id
            LEFT JOIN mitglieder m
                ON k.mitglied_id = m.id
            WHERE k.id = ?
        """, (id,))

    kleidungsstueck = cursor.fetchone()

    if not kleidungsstueck:
        verbindung.close()
        abort(404)

    if not kleidungsstueck["aktiv"]:
        verbindung.close()
        flash("Dieses Kleidungsstück ist außer Dienst.", "danger")
        return redirect(url_for("kleidung"))

    if kleidungsstueck["status"] != "Zur Wäsche":
        verbindung.close()
        flash(
            "Dieses Kleidungsstück befindet sich nicht in der Wäsche.",
            "danger"
        )
        return redirect(url_for("kleidung"))

    zaehlen = waesche_erlaubt(kleidungsstueck["bezeichnung"], kleidungsstueck["bereich"])
    if request.method == "POST":
        try:
            db_execute(cursor, """
                UPDATE kleidung
                SET status = CASE WHEN mitglied_id IS NULL THEN 'Verfügbar' ELSE 'Ausgegeben' END,
                    waschzaehler = waschzaehler + ?
                WHERE id = ?
                  AND wehr_id = ?
                  AND aktiv = TRUE
                  AND status = 'Zur Wäsche'
            """, (
                int(zaehlen),
                id,
                kleidungsstueck["wehr_id"]
            ))

            if cursor.rowcount != 1:
                return redirect(url_for("kleidung"))

            db_execute(cursor, """
                UPDATE waesche_historie
                SET zurueck_am = CURRENT_TIMESTAMP
                WHERE id = (
                    SELECT id
                    FROM waesche_historie
                    WHERE kleidung_id = ?
                      AND zurueck_am IS NULL
                    ORDER BY zur_waesche_am DESC
                    LIMIT 1
                )
            """, (id,))

            verbindung.commit()

            flash(
                "Kleidungsstück ist aus der Wäsche zurück.",
                "success"
            )

            if not kleidungsstueck["mitglied_id"]:
                return redirect(url_for("kleidung"))

            return redirect(url_for(
                "mitglied_detail",
                id=kleidungsstueck["mitglied_id"],
                bereich=kleidungsstueck["bereich"]
            ))

        except Exception as e:
            verbindung.rollback()

            print("FEHLER kleidung_aus_waesche_zurueck:", e)

            flash(
                "Rückkehr aus der Wäsche konnte nicht gespeichert werden.",
                "danger"
            )

        finally:
            verbindung.close()

    else:
        verbindung.close()

    return render_template(
        "kleidung_waesche_zurueck.html",
        kleidungsstueck=kleidungsstueck
    )

@app.route("/kleidung")
@lesend_mit_wehrleitung(*KLEIDERKAMMER_ROLLEN)
def kleidung():
    aktive_wehr = get_aktive_wehr_id()

    suche = request.args.get("suche", "").strip()
    bereich = request.args.get("bereich", "").strip()
    kleidungsart_id = request.args.get("kleidungsart_id", "").strip()
    status = request.args.get("status", "").strip()

    erlaubte_bereiche = [
        "Einsatzkleidung",
        "Ausgehuniform"
    ]

    erlaubte_status = [
        "Vorgesehen",
        "Verfügbar",
        "Ausgegeben",
        "Zur Wäsche"
    ]

    if bereich not in erlaubte_bereiche:
        bereich = ""

    if status not in erlaubte_status:
        status = ""

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    sql = """
        SELECT
            k.id,
            k.wehr_id,
            k.groesse,
            k.hersteller,
            k.interne_nummer,
            k.barcode,
            k.status,
            k.waschzaehler,
            k.aktiv,

            ka.id AS kleidungsart_id,
            ka.bezeichnung,
            ka.bereich,
            ka.sortierung,

            m.id AS mitglied_id,
            m.vorname,
            m.nachname,
            m.spindnummer,

            w.name AS wehr_name

        FROM kleidung k

        JOIN kleidungsarten ka
            ON k.kleidungsart_id = ka.id

        LEFT JOIN mitglieder m
            ON k.mitglied_id = m.id

        LEFT JOIN wehren w
            ON k.wehr_id = w.id

        WHERE k.aktiv = TRUE
    """

    params = []

    # Aktuelle Wehr berücksichtigen
    if aktive_wehr:
        sql += " AND k.wehr_id = ?"
        params.append(aktive_wehr)

    # Bereich filtern
    if bereich:
        sql += " AND ka.bereich = ?"
        params.append(bereich)

    # Kleidungsart filtern
    if kleidungsart_id:
        try:
            kleidungsart_id_int = int(kleidungsart_id)

            sql += " AND ka.id = ?"
            params.append(kleidungsart_id_int)

        except ValueError:
            kleidungsart_id = ""

    # Status filtern
    if status:
        sql += " AND k.status = ?"
        params.append(status)

    # Suche
    if suche:
        suchwert = f"%{suche}%"

        sql += """
            AND (
                LOWER(ka.bezeichnung) LIKE LOWER(?)
                OR LOWER(COALESCE(k.groesse, '')) LIKE LOWER(?)
                OR LOWER(COALESCE(k.hersteller, '')) LIKE LOWER(?)
                OR LOWER(COALESCE(k.interne_nummer, '')) LIKE LOWER(?)
                OR LOWER(COALESCE(k.barcode, '')) LIKE LOWER(?)
                OR LOWER(COALESCE(m.vorname, '')) LIKE LOWER(?)
                OR LOWER(COALESCE(m.nachname, '')) LIKE LOWER(?)
                OR LOWER(
                    COALESCE(m.vorname, '') || ' ' ||
                    COALESCE(m.nachname, '')
                ) LIKE LOWER(?)
            )
        """

        params.extend([
            suchwert,
            suchwert,
            suchwert,
            suchwert,
            suchwert,
            suchwert,
            suchwert,
            suchwert
        ])

    sql += """
        ORDER BY
            ka.bereich ASC,
            ka.sortierung ASC,
            ka.bezeichnung ASC,
            k.groesse ASC,
            k.id ASC
    """

    db_execute(cursor, sql, params)
    kleidung_liste = cursor.fetchall()

    kleidungsarten = lade_kleidungsarten(cursor, aktive_wehr)

    verbindung.close()

    return render_template(
        "kleidung.html",
        kleidung=kleidung_liste,
        kleidungsarten=kleidungsarten,
        suche=suche,
        bereich=bereich,
        kleidungsart_id=kleidungsart_id,
        status=status,
        aktive_wehr=aktive_wehr
    )

@app.route("/kleidung/dienstgradabzeichen", methods=["GET", "POST"])
@lesend_mit_wehrleitung(*KLEIDERKAMMER_ROLLEN)
def dienstgradabzeichen():
    aktive_wehr = get_aktive_wehr_id()

    if not aktive_wehr:
        flash("Bitte zuerst eine Wehr auswählen.", "danger")
        return redirect(url_for("kleidung"))

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    # ---------------------------------------------------------
    # Bestände speichern
    # ---------------------------------------------------------
    if request.method == "POST":

        try:
            if not USING_POSTGRES:
                cursor.execute("BEGIN IMMEDIATE")
            sperre = " FOR UPDATE" if USING_POSTGRES else ""
            # Dieselbe Reihenfolge wie beim Abzeichentausch verwenden.
            db_execute(cursor, """
                SELECT
                    id,
                    gesamtbestand
                FROM dienstgradabzeichen_bestand
                WHERE wehr_id = ?
                ORDER BY id
            """ + sperre, (aktive_wehr,))

            vorhandene_bestaende = cursor.fetchall()

            for bestand in vorhandene_bestaende:
                bestand_id = bestand["id"]

                feldname = f"bestand_{bestand_id}"
                wert = request.form.get(feldname, "").strip()

                # Falls ein Feld fehlt, vorhandenen Wert beibehalten
                if wert == "":
                    continue

                # Die Eingabe ändert nur die Anzahl vollständiger Paare.
                neuer_bestand = abzeichen_stueckzahl(wert) + bestand["gesamtbestand"] % 2

                # Bereits ausgegebene Abzeichen ermitteln
                db_execute(cursor, """
                    SELECT
                        COALESCE(SUM(anzahl), 0) AS ausgegeben
                    FROM dienstgradabzeichen_zuordnung
                    WHERE bestand_id = ?
                """, (bestand_id,))

                ausgegeben = cursor.fetchone()["ausgegeben"]

                # Bestand darf nicht kleiner als bereits ausgegeben sein
                if neuer_bestand < ausgegeben:
                    raise ValueError(
                        f"Der Gesamtbestand kann nicht auf "
                        f"{neuer_bestand // 2} Paar gesetzt werden, weil bereits "
                        f"{ausgegeben} Abzeichen ausgegeben sind."
                    )

                db_execute(cursor, """
                    UPDATE dienstgradabzeichen_bestand
                    SET gesamtbestand = ?
                    WHERE id = ?
                      AND wehr_id = ?
                """, (
                    neuer_bestand,
                    bestand_id,
                    aktive_wehr
                ))

            verbindung.commit()

            flash(
                "Die Bestände der Dienstgradabzeichen wurden gespeichert.",
                "success"
            )

            verbindung.close()

            return redirect(url_for("dienstgradabzeichen"))

        except ValueError as e:
            verbindung.rollback()

            flash(str(e), "danger")

        except Exception as e:
            verbindung.rollback()

            print("FEHLER dienstgradabzeichen speichern:", e)

            flash(
                "Die Bestände konnten nicht gespeichert werden.",
                "danger"
            )

    # ---------------------------------------------------------
    # Bestände anzeigen
    # ---------------------------------------------------------

    db_execute(cursor, """
        SELECT
            dab.id AS bestand_id,
            dab.wehr_id,
            dab.dienstgrad_id,
            dab.gesamtbestand,

            d.bezeichnung_maennlich,
            d.bezeichnung_weiblich,
            d.sortierung,
            d.bild_datei,

            COALESCE(SUM(daz.anzahl), 0) AS ausgegeben,

            dab.gesamtbestand
                - COALESCE(SUM(daz.anzahl), 0)
                AS verfuegbar

        FROM dienstgradabzeichen_bestand dab

        JOIN dienstgrade d
            ON dab.dienstgrad_id = d.id

        LEFT JOIN dienstgradabzeichen_zuordnung daz
            ON daz.bestand_id = dab.id

        WHERE dab.wehr_id = ?
          AND d.aktiv = TRUE

        GROUP BY
            dab.id,
            dab.wehr_id,
            dab.dienstgrad_id,
            dab.gesamtbestand,
            d.bezeichnung_maennlich,
            d.bezeichnung_weiblich,
            d.sortierung,
            d.bild_datei

        ORDER BY
            d.sortierung ASC
    """, (aktive_wehr,))

    bestaende = cursor.fetchall()

    verbindung.close()

    return render_template(
        "dienstgradabzeichen.html",
        bestaende=bestaende
    )

@app.route("/kleidung/arten", methods=["GET", "POST"])
@kleiderkammer_required
def kleidungsarten_verwalten():
    aktive_wehr = get_aktive_wehr_id()

    # Ohne ausgewählte Wehr kann keine Standardausstattung
    # verwaltet werden.
    if not aktive_wehr:
        flash("Bitte zuerst eine Wehr auswählen.", "danger")
        return redirect(url_for("kleidung"))

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    # ---------------------------------------------------------
    # Standardausstattung speichern
    # ---------------------------------------------------------
    if request.method == "POST":

        ausgewaehlte_ids = request.form.getlist("standard_kleidungsarten")

        try:
            ausgewaehlte_ids = [
                int(kleidungsart_id)
                for kleidungsart_id in ausgewaehlte_ids
            ]
        except ValueError:
            verbindung.close()

            flash(
                "Die Standardausstattung konnte nicht gespeichert werden.",
                "danger"
            )

            return redirect(url_for("kleidungsarten_verwalten"))

        try:
            # Bisherige Standardausstattung dieser Wehr entfernen
            db_execute(cursor, """
                DELETE FROM wehr_kleidungsstandard
                WHERE wehr_id = ?
            """, (aktive_wehr,))

            # Neue Auswahl speichern
            for kleidungsart_id in ausgewaehlte_ids:

                # Nur aktive und tatsächlich vorhandene
                # Kleidungsarten übernehmen
                db_execute(cursor, """
                    SELECT id
                    FROM kleidungsarten
                    WHERE id = ? AND aktiv = TRUE AND (wehr_id IS NULL OR wehr_id = ?)
                """, (kleidungsart_id, aktive_wehr))

                kleidungsart = cursor.fetchone()

                if kleidungsart:
                    db_execute(cursor, """
                        INSERT INTO wehr_kleidungsstandard (
                            wehr_id,
                            kleidungsart_id
                        )
                        VALUES (?, ?)
                    """, (
                        aktive_wehr,
                        kleidungsart_id
                    ))

            verbindung.commit()

            flash(
                "Standardausstattung wurde gespeichert.",
                "success"
            )

        except Exception as e:
            verbindung.rollback()

            print("FEHLER kleidungsarten_verwalten:", e)

            flash(
                "Standardausstattung konnte nicht gespeichert werden.",
                "danger"
            )

        finally:
            verbindung.close()

        return redirect(url_for("kleidungsarten_verwalten"))

    # ---------------------------------------------------------
    # Kleidungsarten laden
    # ---------------------------------------------------------
    db_execute(cursor, """
        SELECT
            ka.id,
            ka.bezeichnung,
            ka.bereich,
            ka.sortierung,

            CASE
                WHEN wks.id IS NOT NULL THEN TRUE
                ELSE FALSE
            END AS ist_wehr_standard

        FROM kleidungsarten ka

        LEFT JOIN wehr_kleidungsstandard wks
            ON wks.kleidungsart_id = ka.id
           AND wks.wehr_id = ?

        WHERE ka.aktiv = TRUE AND (ka.wehr_id IS NULL OR ka.wehr_id = ?)

        ORDER BY
            ka.bereich ASC,
            ka.sortierung ASC,
            ka.bezeichnung ASC
    """, (aktive_wehr, aktive_wehr))

    kleidungsarten = cursor.fetchall()

    verbindung.close()

    return render_template(
        "kleidungsarten_verwalten.html",
        kleidungsarten=kleidungsarten,
        aktive_wehr=aktive_wehr
    )

@app.route("/kleidung/arten/neu", methods=["GET", "POST"])
@kleiderkammer_required
def kleidungsart_neu():
    aktive_wehr = get_aktive_wehr_id()
    if not aktive_wehr:
        flash("Bitte zuerst eine Wehr auswählen.", "danger")
        return redirect(url_for("kleidung"))

    bezeichnung = request.form.get("bezeichnung", "").strip()
    bereich = request.form.get("bereich", "").strip()
    als_standard = request.form.get("als_standard") == "1"
    if request.method == "POST":
        if request.form.get("wehr_id", type=int) != int(aktive_wehr):
            flash("Die ausgewählte Wehr hat sich geändert. Bitte prüfe die Wehr und speichere erneut.", "danger")
        elif not 1 <= len(bezeichnung) <= 150:
            flash("Bitte eine Bezeichnung mit höchstens 150 Zeichen eingeben.", "danger")
        elif bereich not in ("Einsatzkleidung", "Ausgehuniform"):
            flash("Bitte einen gültigen Bereich auswählen.", "danger")
        else:
            verbindung = hole_db_verbindung()
            cursor = verbindung.cursor()
            try:
                db_execute(cursor, """
                    INSERT INTO kleidungsarten (bezeichnung, bereich, sortierung, ist_standard, aktiv, wehr_id)
                    SELECT ?, ?, COALESCE((
                        SELECT MAX(sortierung) FROM kleidungsarten
                        WHERE bereich = ? AND (wehr_id IS NULL OR wehr_id = ?)
                    ), 0) + 1, FALSE, TRUE, ?
                    WHERE NOT EXISTS (
                        SELECT 1 FROM kleidungsarten
                        WHERE LOWER(bezeichnung) = LOWER(?) AND (wehr_id IS NULL OR wehr_id = ?)
                    )
                    ON CONFLICT DO NOTHING
                    RETURNING id
                """, (bezeichnung, bereich, bereich, aktive_wehr, aktive_wehr, bezeichnung, aktive_wehr))
                neue_art = cursor.fetchone()
                if not neue_art:
                    flash("Eine Kleidungsart mit dieser Bezeichnung existiert bereits.", "danger")
                else:
                    if als_standard:
                        db_execute(cursor, """
                            INSERT INTO wehr_kleidungsstandard (wehr_id, kleidungsart_id) VALUES (?, ?)
                        """, (aktive_wehr, neue_art["id"]))
                    verbindung.commit()
                    flash(f"Kleidungsart „{bezeichnung}“ wurde angelegt.", "success")
                    return redirect(url_for("kleidungsarten_verwalten"))
            except (sqlite3.DatabaseError, PsycopgError):
                verbindung.rollback()
                app.logger.exception("Kleidungsart konnte nicht angelegt werden")
                flash("Kleidungsart konnte nicht angelegt werden.", "danger")
            finally:
                verbindung.close()

    return render_template("kleidungsart_neu.html", bezeichnung=bezeichnung, bereich=bereich,
                           als_standard=als_standard)


@app.route("/kleidung/<int:id>/aussondern", methods=["GET", "POST"])
@kleiderkammer_required
def kleidung_aussondern(id):
    aktive_wehr = get_aktive_wehr_id()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    # ---------------------------------------------------------
    # Kleidungsstück laden
    # ---------------------------------------------------------
    if aktive_wehr:
        db_execute(cursor, """
            SELECT
                k.id,
                k.wehr_id,
                k.mitglied_id,
                k.groesse,
                k.hersteller,
                k.interne_nummer,
                k.barcode,
                k.status,
                k.waschzaehler,
                k.bemerkung,
                k.aktiv,
                ka.bezeichnung,
                ka.bereich,
                m.vorname,
                m.nachname
            FROM kleidung k
            JOIN kleidungsarten ka
                ON k.kleidungsart_id = ka.id
            LEFT JOIN mitglieder m
                ON k.mitglied_id = m.id
            WHERE k.id = ?
              AND k.wehr_id = ?
              AND k.aktiv = TRUE
        """, (
            id,
            aktive_wehr
        ))
    else:
        db_execute(cursor, """
            SELECT
                k.id,
                k.wehr_id,
                k.mitglied_id,
                k.groesse,
                k.hersteller,
                k.interne_nummer,
                k.barcode,
                k.status,
                k.waschzaehler,
                k.bemerkung,
                k.aktiv,
                ka.bezeichnung,
                ka.bereich,
                m.vorname,
                m.nachname
            FROM kleidung k
            JOIN kleidungsarten ka
                ON k.kleidungsart_id = ka.id
            LEFT JOIN mitglieder m
                ON k.mitglied_id = m.id
            WHERE k.id = ?
              AND k.aktiv = TRUE
        """, (id,))

    kleidungsstueck = cursor.fetchone()

    if not kleidungsstueck:
        verbindung.close()
        abort(404)

    # ---------------------------------------------------------
    # Kleidungsstück darf nicht während eines Waschvorgangs
    # ausgesondert werden
    # ---------------------------------------------------------
    if kleidungsstueck["status"] == "Zur Wäsche":
        verbindung.close()

        flash(
            "Das Kleidungsstück kann nicht ausgesondert werden, "
            "solange es sich in der Wäsche befindet.",
            "danger"
        )

        if kleidungsstueck["mitglied_id"]:
            return redirect(url_for(
                "mitglied_detail",
                id=kleidungsstueck["mitglied_id"],
                bereich=kleidungsstueck["bereich"]
            ))

        return redirect(url_for("kleidung"))

    # ---------------------------------------------------------
    # Aussondern
    # ---------------------------------------------------------
    if request.method == "POST":
        aussonderungsgrund = request.form.get(
            "aussonderungsgrund",
            ""
        ).strip()

        if not aussonderungsgrund:
            verbindung.close()

            flash(
                "Bitte einen Aussonderungsgrund angeben.",
                "danger"
            )

            return redirect(url_for(
                "kleidung_aussondern",
                id=id
            ))

        mitglied_id = kleidungsstueck["mitglied_id"]
        bereich = kleidungsstueck["bereich"]

        try:
            db_execute(cursor, """
                UPDATE kleidung
                SET aktiv = FALSE,
                    ausgesondert_am = CURRENT_TIMESTAMP,
                    aussonderungsgrund = ?,
                    mitglied_id = NULL
                WHERE id = ?
                  AND aktiv = TRUE
            """, (
                aussonderungsgrund,
                id
            ))

            verbindung.commit()

            flash(
                f"{kleidungsstueck['bezeichnung']} wurde ausgesondert.",
                "success"
            )

            if mitglied_id:
                return redirect(url_for(
                    "mitglied_detail",
                    id=mitglied_id,
                    bereich=bereich
                ))

            return redirect(url_for("kleidung"))

        except Exception as e:
            verbindung.rollback()

            print("FEHLER kleidung_aussondern:", e)

            flash(
                "Das Kleidungsstück konnte nicht ausgesondert werden.",
                "danger"
            )

        finally:
            verbindung.close()

    else:
        verbindung.close()

    return render_template(
        "kleidung_aussondern.html",
        kleidungsstueck=kleidungsstueck
    )

@app.route("/kleidung/ausgesondert")
@lesend_mit_wehrleitung(*KLEIDERKAMMER_ROLLEN)
def kleidung_ausgesondert():
    aktive_wehr = get_aktive_wehr_id()

    suche = request.args.get("suche", "").strip()
    bereich = request.args.get("bereich", "").strip()

    erlaubte_bereiche = [
        "Einsatzkleidung",
        "Ausgehuniform"
    ]

    if bereich not in erlaubte_bereiche:
        bereich = ""

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    # ---------------------------------------------------------
    # Ausgesonderte Kleidung laden
    # ---------------------------------------------------------
    sql = """
        SELECT
            k.id,
            k.wehr_id,
            k.groesse,
            k.hersteller,
            k.interne_nummer,
            k.barcode,
            k.waschzaehler,
            k.bemerkung,
            k.ausgesondert_am,
            k.aussonderungsgrund,
            ka.bezeichnung,
            ka.bereich,
            ka.sortierung,
            w.name AS wehr_name
        FROM kleidung k

        JOIN kleidungsarten ka
            ON k.kleidungsart_id = ka.id

        LEFT JOIN wehren w
            ON k.wehr_id = w.id

        WHERE k.aktiv = FALSE
          AND k.ausgesondert_am IS NOT NULL
    """

    params = []

    # ---------------------------------------------------------
    # Wehrfilter
    # ---------------------------------------------------------
    if aktive_wehr:
        sql += " AND k.wehr_id = ?"
        params.append(aktive_wehr)

    # ---------------------------------------------------------
    # Bereichsfilter
    # ---------------------------------------------------------
    if bereich:
        sql += " AND ka.bereich = ?"
        params.append(bereich)

    # ---------------------------------------------------------
    # Suche
    # ---------------------------------------------------------
    if suche:
        suchwert = f"%{suche}%"

        sql += """
            AND (
                LOWER(ka.bezeichnung) LIKE LOWER(?)
                OR LOWER(COALESCE(k.groesse, '')) LIKE LOWER(?)
                OR LOWER(COALESCE(k.hersteller, '')) LIKE LOWER(?)
                OR LOWER(COALESCE(k.interne_nummer, '')) LIKE LOWER(?)
                OR LOWER(COALESCE(k.barcode, '')) LIKE LOWER(?)
                OR LOWER(COALESCE(k.aussonderungsgrund, '')) LIKE LOWER(?)
            )
        """

        params.extend([
            suchwert,
            suchwert,
            suchwert,
            suchwert,
            suchwert,
            suchwert
        ])

    # Neueste Aussonderung zuerst
    sql += """
        ORDER BY
            k.ausgesondert_am DESC,
            ka.bereich ASC,
            ka.sortierung ASC,
            ka.bezeichnung ASC
    """

    db_execute(cursor, sql, params)
    ausgesonderte_kleidung = cursor.fetchall()

    verbindung.close()

    return render_template(
        "kleidung_ausgesondert.html",
        kleidung=ausgesonderte_kleidung,
        suche=suche,
        bereich=bereich
    )

@app.route("/geraet/neu", methods=["GET", "POST"])
@login_required
@geraetewart_required
def geraet_neu():
    fahrzeug_datensaetze = lade_fahrzeuge_fuer_aktuelle_wehr()
    fahrzeuge = [fahrzeug["name"] for fahrzeug in fahrzeug_datensaetze]

    df = lade_geraete_aus_db()
    aktive_wehr = get_aktive_wehr_id()

    if aktive_wehr and "wehr_id" in df.columns:
        df["wehr_id"] = pd.to_numeric(df["wehr_id"], errors="coerce")
        df = df[df["wehr_id"] == int(aktive_wehr)]

    kategorien = lade_alle_kategorien_global()

    fachnummern = {}

    for fahrzeug in fahrzeuge:
        fahrzeug_fachnummern = []

        if not df.empty and "fahrzeug" in df.columns and "fachnummer" in df.columns:
            fahrzeug_df = df[df["fahrzeug"] == fahrzeug]

            fahrzeug_fachnummern = sorted([
                str(f).strip()
                for f in fahrzeug_df["fachnummer"].dropna().unique()
                if str(f).strip() != ""
            ])

        if not fahrzeug_fachnummern:
            if fahrzeug == "Lager":
                fahrzeug_fachnummern = ["Regal"]

            elif "Anhänger" in fahrzeug or fahrzeug in ["SA", "TSA", "BoA"]:
                fahrzeug_fachnummern = ["Front", "Heck", "Dach"]

            else:
                fahrzeug_fachnummern = [
                    "G1", "G2", "G3", "G4", "G5", "G6", "G7", "GR"
                    "Dach", "Mannschaftsraum", "Gruppenführerplatz"
                ]

        fachnummern[fahrzeug] = fahrzeug_fachnummern

    wehren = lade_alle_wehren()

    if request.method == "POST":
        interne_nummer = request.form.get("interne_nummer", "")
        name = request.form.get("name", "")
        kategorie = request.form.get("kategorie", "")
        fahrzeug = request.form.get("fahrzeug", "")
        fachnummer = request.form.get("fachnummer", "")
        pruefdatum = request.form.get("pruefdatum", "")
        ablaufdatum = request.form.get("ablaufdatum", "")
        verfallsdatum = request.form.get("verfallsdatum", "").strip()
        if verfallsdatum and not iso_pruefdatum(verfallsdatum):
            flash("Bitte ein gültiges Verfallsdatum eingeben.", "danger")
            return redirect(url_for("geraet_neu"))
        anzahl = request.form.get("anzahl", "1")
        bemerkung = request.form.get("bemerkung", "")
        hersteller = request.form.get("hersteller", "")
        barcode = request.form.get("barcode", "")

        if current_user.role == "admin":
            wehr_id = request.form.get("wehr_id") or aktive_wehr

            if not wehr_id:
                flash("Bitte eine Wehr auswählen.", "danger")
                return redirect(url_for("geraet_neu"))
        else:
            wehr_id = current_user.wehr_id

        try:
            anzahl = int(anzahl)
        except ValueError:
            anzahl = 1

        verbindung = hole_db_verbindung()
        cursor = verbindung.cursor()

        db_execute(cursor, """
            SELECT id
            FROM fahrzeuge
            WHERE name = ?
              AND wehr_id = ?
              AND aktiv = 1
        """, (fahrzeug, wehr_id))

        fahrzeug_datensatz = cursor.fetchone()

        if not fahrzeug_datensatz:
            verbindung.close()
            flash("Das ausgewählte Fahrzeug wurde nicht gefunden.", "danger")
            return redirect(url_for("geraet_neu"))

        fahrzeug_id = fahrzeug_datensatz["id"]

        db_execute(cursor, """
            INSERT INTO geraete (
                interne_nummer,
                name,
                kategorie,
                fahrzeug,
                fachnummer,
                pruefdatum,
                ablaufdatum,
                verfallsdatum,
                anzahl,
                bemerkung,
                hersteller,
                barcode,
                wehr_id,
                fahrzeug_id
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            interne_nummer,
            name,
            kategorie,
            fahrzeug,
            fachnummer,
            pruefdatum,
            ablaufdatum,
            verfallsdatum or None,
            anzahl,
            bemerkung,
            hersteller,
            barcode,
            wehr_id,
            fahrzeug_id
        ))

        verbindung.commit()
        verbindung.close()

        flash("Gerät wurde angelegt.", "success")
        return redirect(url_for("geraete"))

    return render_template(
        "geraet_neu.html",
        fahrzeuge=fahrzeuge,
        kategorien=kategorien,
        fachnummern=fachnummern,
        wehren=wehren,
        aktive_wehr=aktive_wehr
    )

@app.route("/geraet/<int:id>/bearbeiten", methods=["GET", "POST"])
@login_required
@geraetewart_required
def geraet_bearbeiten(id):
    filter_suche = request.args.get("suche", "")
    filter_fahrzeug = request.args.get("fahrzeug", "")
    filter_kategorie = request.args.get("kategorie", "")
    
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, "SELECT * FROM geraete WHERE id = ?", (id,))
    geraet = cursor.fetchone()

    if geraet is None:
        verbindung.close()
        return f"Gerät mit ID {id} nicht gefunden."

    if not darf_geraet_sehen(geraet):
        verbindung.close()
        abort(403)

    fahrzeug_datensaetze = lade_fahrzeuge_fuer_aktuelle_wehr()
    fahrzeuge = [fahrzeug["name"] for fahrzeug in fahrzeug_datensaetze]

    df = lade_geraete_aus_db()
    aktive_wehr = get_aktive_wehr_id()

    if aktive_wehr and "wehr_id" in df.columns:
        df["wehr_id"] = pd.to_numeric(df["wehr_id"], errors="coerce")
        df = df[df["wehr_id"] == int(aktive_wehr)]

    kategorien = lade_alle_kategorien_global()

    fachnummern = {}

    for fahrzeug in fahrzeuge:
        fahrzeug_fachnummern = []

        if not df.empty and "fahrzeug" in df.columns and "fachnummer" in df.columns:
            fahrzeug_df = df[df["fahrzeug"] == fahrzeug]

            fahrzeug_fachnummern = sorted([
                str(f).strip()
                for f in fahrzeug_df["fachnummer"].dropna().unique()
                if str(f).strip() != ""
            ])

        if not fahrzeug_fachnummern:
            if fahrzeug == "Lager":
                fahrzeug_fachnummern = ["Regal"]
            elif "Anhänger" in fahrzeug or fahrzeug in ["SA", "TSA", "BoA"]:
                fahrzeug_fachnummern = ["Front", "Heck", "Dach"]
            else:
                fahrzeug_fachnummern = [
                    "G1", "G2", "G3", "G4", "G5", "G6", "G7",
                    "Dach", "Mannschaftsraum", "Gruppenführerplatz"
                ]

        fachnummern[fahrzeug] = fahrzeug_fachnummern

    if request.method == "POST":
        interne_nummer = request.form.get("interne_nummer", "")
        name = request.form.get("name", "")
        kategorie = request.form.get("kategorie", "")
        fahrzeug = request.form.get("fahrzeug", "")
        fachnummer = request.form.get("fachnummer", "")
        pruefdatum = request.form.get("pruefdatum", geraet["pruefdatum"])
        ablaufdatum = request.form.get("ablaufdatum", geraet["ablaufdatum"])
        verfallsdatum = request.form.get("verfallsdatum", geraet["verfallsdatum"] or "").strip()
        if verfallsdatum and not iso_pruefdatum(verfallsdatum):
            verbindung.close()
            flash("Bitte ein gültiges Verfallsdatum eingeben.", "danger")
            return redirect(url_for("geraet_bearbeiten", id=id))
        anzahl = request.form.get("anzahl", "1")
        bemerkung = request.form.get("bemerkung", "")
        hersteller = request.form.get("hersteller", "")
        barcode = request.form.get("barcode", "")

        try:
            anzahl = int(anzahl)
        except ValueError:
            anzahl = 1

        if current_user.role == "admin":
            wehr_id = geraet["wehr_id"]
        else:
            wehr_id = current_user.wehr_id

        db_execute(cursor, """
            SELECT id
            FROM fahrzeuge
            WHERE name = ?
              AND wehr_id = ?
              AND aktiv = 1
        """, (fahrzeug, wehr_id))

        fahrzeug_datensatz = cursor.fetchone()

        if not fahrzeug_datensatz:
            verbindung.close()
            flash("Das ausgewählte Fahrzeug wurde nicht gefunden.", "danger")
            return redirect(url_for("geraet_bearbeiten", id=id))

        fahrzeug_id = fahrzeug_datensatz["id"]

        db_execute(cursor, """
            UPDATE geraete
            SET interne_nummer = ?,
                name = ?,
                kategorie = ?,
                fahrzeug = ?,
                fahrzeug_id = ?,
                fachnummer = ?,
                pruefdatum = ?,
                ablaufdatum = ?,
                verfallsdatum = ?,
                anzahl = ?,
                bemerkung = ?,
                hersteller = ?,
                barcode = ?
            WHERE id = ?
        """, (
            interne_nummer,
            name,
            kategorie,
            fahrzeug,
            fahrzeug_id,
            fachnummer,
            pruefdatum,
            ablaufdatum,
            verfallsdatum or None,
            anzahl,
            bemerkung,
            hersteller,
            barcode,
            id
        ))

        verbindung.commit()
        verbindung.close()

        flash("Gerät wurde aktualisiert.", "success")
        return redirect(url_for(
            "geraete",
            suche=filter_suche,
            fahrzeug=filter_fahrzeug,
            kategorie=filter_kategorie
        ))

    verbindung.close()

    return render_template(
        "geraet_bearbeiten.html",
        geraet=geraet,
        fahrzeuge=fahrzeuge,
        kategorien=kategorien,
        fachnummern=fachnummern
    )

@app.route("/geraet/<int:id>/status_wechseln", methods=["POST"])
@login_required
@geraetewart_required
def geraet_status_wechseln(id):
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, """
        SELECT *
        FROM geraete
        WHERE id = ?
    """, (id,))

    geraet = cursor.fetchone()

    if geraet is None:
        verbindung.close()
        return f"Gerät mit ID {id} nicht gefunden.", 404

    if not darf_geraet_sehen(geraet):
        verbindung.close()
        abort(403)

    neuer_status = not bool(geraet["aktiv"])

    db_execute(cursor, """
        UPDATE geraete
        SET aktiv = ?
        WHERE id = ?
    """, (neuer_status, id))

    verbindung.commit()
    verbindung.close()

    if neuer_status:
        flash("Gerät wurde wieder in Dienst genommen.", "success")
    else:
        flash("Gerät wurde außer Dienst genommen.", "success")

    return redirect(url_for("geraet_bearbeiten", id=id))

MAENGEL_MELDER_ROLLEN = (*PRUEFANSICHT_ROLLEN, "kleiderkammerwart")
MAENGEL_BEARBEITER_ROLLEN = (*GERAETE_ROLLEN, "kleiderkammerwart", "wehrleitung")


def maengel_bearbeitungsfilter():
    if current_user.role == "kleiderkammerwart":
        return " AND m.objektart = 'Kleidung'"
    if current_user.role == "geraetewart":
        return " AND m.objektart IN ('Gerät', 'Fahrzeug')"
    return ""


MAENGEL_STATUS = ("Offen", "In Bearbeitung", "Erledigt")
maengel_versand_pool = ThreadPoolExecutor(max_workers=2)


def maengel_versand_konfiguriert():
    return all(os.environ.get(name, "").strip() for name in (
        "RESEND_API_KEY", "MAENGEL_MAIL_ABSENDER", "MAENGEL_APP_URL",
    ))


def maengel_mails_senden(meldung_id):
    pruefsoftware_mails_senden("maengel", meldung_id)


def aufgaben_mails_senden(aufgabe_id):
    pruefsoftware_mails_senden("aufgaben", aufgabe_id)


def pruefsoftware_mails_senden(art, objekt_id):
    if not maengel_versand_konfiguriert():
        return

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()
    try:
        app_url = os.environ["MAENGEL_APP_URL"].strip().rstrip("/")
        if art == "maengel":
            tabelle = "maengel_mailversand"
            subject = "Neue Mängelmeldung in der Feuerwehr-Inventarsoftware"
            link = f"{app_url}/maengel/{objekt_id}"
            db_execute(cursor, """
                SELECT v.id, v.email, m.geraet_name, m.interne_nummer, m.objektart, m.beschreibung
                FROM maengel_mailversand v JOIN maengelmeldungen m ON m.id = v.meldung_id
                WHERE v.meldung_id = ? AND v.gesendet_am IS NULL
                  AND EXISTS (
                      SELECT 1 FROM users u WHERE u.wehr_id = m.wehr_id
                        AND LOWER(TRIM(u.email)) = LOWER(TRIM(v.email))
                        AND LOWER(CAST(u.is_active AS TEXT)) IN ('true', 't', '1')
                        AND (u.role = 'wehrleitung' OR u.role = CASE WHEN m.objektart = 'Kleidung'
                            THEN 'kleiderkammerwart' ELSE 'geraetewart' END)
                  )
                ORDER BY v.id
            """, (objekt_id,))
        else:
            tabelle = "aufgaben_mailversand"
            subject = "Neue Aufgabe für die Wehrleitung"
            link = f"{app_url}/wehrleitung/aufgaben/{objekt_id}"
            db_execute(cursor, """
                SELECT v.id, v.email, a.titel, a.beschreibung
                FROM aufgaben_mailversand v JOIN wehrleitungsaufgaben a ON a.id = v.aufgabe_id
                WHERE v.aufgabe_id = ? AND v.gesendet_am IS NULL
                  AND EXISTS (
                      SELECT 1 FROM users u WHERE u.wehr_id = a.wehr_id AND u.role = 'wehrleitung'
                        AND LOWER(TRIM(u.email)) = LOWER(TRIM(v.email))
                        AND LOWER(CAST(u.is_active AS TEXT)) IN ('true', 't', '1')
                  )
                ORDER BY v.id
            """, (objekt_id,))
        jobs = cursor.fetchall()
        verbindung.commit()
        for job in jobs:
            jetzt = int(time())
            sperre = jetzt + 120
            db_execute(cursor, f"""
                UPDATE {tabelle}
                SET gesperrt_bis = ?, versuche = versuche + 1
                WHERE id = ? AND gesendet_am IS NULL AND gesperrt_bis <= ?
            """, (sperre, job["id"], jetzt))
            beansprucht = cursor.rowcount == 1
            verbindung.commit()
            if not beansprucht:
                continue

            if art == "maengel":
                text = (
                    f"Ein Mangel wurde gemeldet: {job['objektart']} {job['geraet_name']}.\n"
                    f"Kennung: {job['interne_nummer'] or '–'}\n\n"
                    f"Beschreibung:\n{job['beschreibung']}\n\nMeldung öffnen: {link}"
                )
            else:
                text = f"Neue Aufgabe: {job['titel']}\n\n{job['beschreibung']}\n\nAufgabe öffnen: {link}"
            try:
                antwort = requests.post(
                    "https://api.resend.com/emails",
                    headers={
                        "Authorization": f"Bearer {os.environ['RESEND_API_KEY'].strip()}",
                        "Idempotency-Key": f"feuerwehr-{art}-mail-{job['id']}",
                    },
                    json={
                        "from": os.environ["MAENGEL_MAIL_ABSENDER"].strip(),
                        "to": [job["email"]],
                        "subject": subject,
                        "text": text,
                    },
                    timeout=(3, 10),
                )
                gesendet = 200 <= antwort.status_code < 300
            except requests.RequestException:
                gesendet = False

            db_execute(cursor, f"""
                UPDATE {tabelle}
                SET gesendet_am = ?, gesperrt_bis = 0
                WHERE id = ? AND gesperrt_bis = ?
            """, (int(time()) if gesendet else None, job["id"], sperre))
            verbindung.commit()
    except (sqlite3.DatabaseError, PsycopgError):
        verbindung.rollback()
        app.logger.exception("E-Mail-Versand für %s %s fehlgeschlagen", art, objekt_id)
    finally:
        verbindung.close()


def speichere_mangel(verbindung, cursor, schluessel, wehr_id, objekt_id, name, kennung, beschreibung, objektart):
    db_execute(cursor, """
        INSERT INTO maengelmeldungen
            (meldungsschluessel, wehr_id, geraet_id, geraet_name, interne_nummer, melder, beschreibung, objektart)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT (meldungsschluessel) DO NOTHING RETURNING id
    """, (schluessel, wehr_id, objekt_id, name or objektart, kennung,
          current_user.username, beschreibung, objektart))
    neu = cursor.fetchone()
    if not neu:
        flash("Diese Mängelmeldung wurde bereits gespeichert.", "success")
        return

    meldung_id = neu["id"]
    rolle = "kleiderkammerwart" if objektart == "Kleidung" else "geraetewart"
    limit = "" if objektart == "Kleidung" else " LIMIT 4"
    db_execute(cursor, """
        INSERT INTO maengel_mailversand (meldung_id, email)
        SELECT ?, MIN(email) FROM users
        WHERE wehr_id = ? AND role = ?
          AND LOWER(CAST(is_active AS TEXT)) IN ('true', 't', '1')
          AND email IS NOT NULL AND TRIM(email) <> ''
        GROUP BY LOWER(email)
        ORDER BY LOWER(email)
    """ + limit, (meldung_id, wehr_id, rolle))
    hat_empfaenger = cursor.rowcount > 0
    db_execute(cursor, """
        INSERT INTO maengel_mailversand (meldung_id, email)
        SELECT ?, MIN(TRIM(u.email)) FROM users u
        WHERE u.wehr_id = ? AND u.role = 'wehrleitung'
          AND LOWER(CAST(u.is_active AS TEXT)) IN ('true', 't', '1')
          AND u.email IS NOT NULL AND TRIM(u.email) <> ''
          AND NOT EXISTS (
              SELECT 1 FROM maengel_mailversand v
              WHERE v.meldung_id = ? AND LOWER(TRIM(v.email)) = LOWER(TRIM(u.email))
          )
        GROUP BY LOWER(TRIM(u.email))
    """, (meldung_id, wehr_id, meldung_id))
    hat_empfaenger = hat_empfaenger or cursor.rowcount > 0
    verbindung.commit()
    if hat_empfaenger and maengel_versand_konfiguriert():
        maengel_versand_pool.submit(maengel_mails_senden, meldung_id)
    flash("Deine Mängelmeldung wurde gespeichert.", "success")


AUFGABEN_STATUS = ("Offen", "In Bearbeitung", "Erledigt")


@app.route("/wehrleitung", methods=["GET", "POST"])
@rollen_required("wehrleitung", wehr_erforderlich=True)
def wehrleitung():
    wehr_id = current_user.wehr_id
    titel = ""
    beschreibung = ""
    fehler = None
    verbindung = hole_db_verbindung()
    try:
        cursor = verbindung.cursor()
        if request.method == "POST":
            titel = request.form.get("titel", "").strip()
            beschreibung = request.form.get("beschreibung", "").strip()
            if not (1 <= len(titel) <= 160 and 1 <= len(beschreibung) <= 4000):
                fehler = "Bitte gib einen Titel und eine Beschreibung ein."
            else:
                db_execute(cursor, """
                    INSERT INTO wehrleitungsaufgaben (wehr_id, titel, beschreibung, erstellt_von)
                    VALUES (?, ?, ?, ?) RETURNING id
                """, (wehr_id, titel, beschreibung, current_user.username))
                aufgabe_id = cursor.fetchone()["id"]
                db_execute(cursor, """
                    INSERT INTO aufgaben_mailversand (aufgabe_id, email)
                    SELECT ?, MIN(TRIM(email)) FROM users
                    WHERE wehr_id = ? AND role = 'wehrleitung'
                      AND LOWER(CAST(is_active AS TEXT)) IN ('true', 't', '1')
                      AND email IS NOT NULL AND TRIM(email) <> ''
                    GROUP BY LOWER(TRIM(email))
                """, (aufgabe_id, wehr_id))
                hat_empfaenger = cursor.rowcount > 0
                verbindung.commit()
                if hat_empfaenger and maengel_versand_konfiguriert():
                    maengel_versand_pool.submit(aufgaben_mails_senden, aufgabe_id)
                return redirect(url_for("wehrleitung_aufgabe", id=aufgabe_id))
        db_execute(cursor, """
            SELECT id, titel, status, erstellt_am FROM wehrleitungsaufgaben
            WHERE wehr_id = ?
            ORDER BY CASE status WHEN 'Erledigt' THEN 1 ELSE 0 END, id DESC
        """, (wehr_id,))
        aufgaben = cursor.fetchall()
    finally:
        verbindung.close()
    return render_template("wehrleitung.html", aufgaben=aufgaben, titel=titel,
                           beschreibung=beschreibung, fehler=fehler), 400 if fehler else 200


@app.route("/wehrleitung/aufgaben/<int:id>", methods=["GET", "POST"])
@rollen_required("wehrleitung", wehr_erforderlich=True)
def wehrleitung_aufgabe(id):
    wehr_id = current_user.wehr_id
    verbindung = hole_db_verbindung()
    try:
        cursor = verbindung.cursor()
        db_execute(cursor, "SELECT * FROM wehrleitungsaufgaben WHERE id = ? AND wehr_id = ?", (id, wehr_id))
        aufgabe = cursor.fetchone()
        if not aufgabe:
            abort(404)
        if request.method == "POST":
            aktion = request.form.get("aktion")
            if aktion == "status":
                status = request.form.get("status")
                if status not in AUFGABEN_STATUS:
                    abort(400)
                db_execute(cursor, "UPDATE wehrleitungsaufgaben SET status = ? WHERE id = ? AND wehr_id = ?",
                           (status, id, wehr_id))
            elif aktion == "kommentar":
                text = request.form.get("kommentar", "").strip()
                if not 1 <= len(text) <= 2000:
                    abort(400)
                db_execute(cursor, """
                    INSERT INTO aufgaben_kommentare (aufgabe_id, autor, text) VALUES (?, ?, ?)
                """, (id, current_user.username, text))
            elif aktion == "mail_wiederholen" and maengel_versand_konfiguriert():
                maengel_versand_pool.submit(aufgaben_mails_senden, id)
            else:
                abort(400)
            verbindung.commit()
            return redirect(url_for("wehrleitung_aufgabe", id=id))
        db_execute(cursor, """
            SELECT autor, text, erstellt_am FROM aufgaben_kommentare
            WHERE aufgabe_id = ? ORDER BY id
        """, (id,))
        kommentare = cursor.fetchall()
        db_execute(cursor, """
            SELECT COUNT(*) AS gesamt, COUNT(gesendet_am) AS gesendet
            FROM aufgaben_mailversand WHERE aufgabe_id = ?
        """, (id,))
        mails = cursor.fetchone()
        return render_template("wehrleitung_aufgabe.html", aufgabe=aufgabe, kommentare=kommentare,
                               statuswerte=AUFGABEN_STATUS, mails=mails,
                               versand_konfiguriert=maengel_versand_konfiguriert())
    finally:
        verbindung.close()


@app.route("/maengel/melden")
@rollen_required(*MAENGEL_MELDER_ROLLEN, wehr_erforderlich=True)
def mangel_geraet_auswaehlen():
    kategorie = request.args.get("kategorie")
    if kategorie == "kleidung":
        return redirect(url_for("kleidung_mangel_melden"))

    geraet_id = request.args.get("geraet_id", type=int)
    fahrzeug_id = request.args.get("fahrzeug_id", type=int)
    suche = request.args.get("suche", "").strip()
    daten = []
    if kategorie in ("geraet", "fahrzeug") or geraet_id or fahrzeug_id:
        if current_user.role not in PRUEFANSICHT_ROLLEN:
            abort(403)
        if fahrzeug_id:
            return redirect(url_for("fahrzeug_mangel_melden", id=fahrzeug_id))
        if geraet_id:
            return redirect(url_for("mangel_melden", id=geraet_id, suche=suche or None))

        aktive_wehr = get_aktive_wehr_id()
        filter_wehr = " AND g.wehr_id = ?" if aktive_wehr else ""
        params = (aktive_wehr,) if aktive_wehr else ()
        if kategorie == "fahrzeug":
            daten = lese_dataframe("""
                SELECT g.id, g.name, g.kennzeichen AS kennung, w.name AS wehr_name
                FROM fahrzeuge g JOIN wehren w ON w.id = g.wehr_id
                WHERE LOWER(CAST(g.aktiv AS TEXT)) IN ('true', 't', '1')
            """ + filter_wehr + " ORDER BY g.name, g.id", params).to_dict(orient="records")
        elif suche:
            verbindung = hole_db_verbindung()
            cursor = verbindung.cursor()
            try:
                db_execute(cursor, """
                    SELECT g.id, g.name, g.interne_nummer, g.barcode, g.fahrzeug, w.name AS wehr_name
                    FROM geraete g LEFT JOIN wehren w ON w.id = g.wehr_id
                    WHERE LOWER(CAST(g.aktiv AS TEXT)) IN ('true', 't', '1')
                """ + filter_wehr + " ORDER BY g.name, g.interne_nummer, g.id", params)
                suchwoerter = suche.casefold().split()
                for geraet in cursor:
                    suchtext = " ".join(
                        str(geraet[feld] if geraet[feld] is not None else "").casefold()
                        for feld in ("name", "interne_nummer", "barcode")
                    )
                    if all(wort in suchtext for wort in suchwoerter):
                        daten.append(geraet)
            finally:
                verbindung.close()

    return render_template("mangel_melden.html", kategorie=kategorie, daten=daten, suche=suche)


@app.route("/maengel/melden/kleidung", methods=["GET", "POST"])
@rollen_required(*MAENGEL_MELDER_ROLLEN, wehr_erforderlich=True)
def kleidung_mangel_melden():
    aktive_wehr = get_aktive_wehr_id()
    schluessel = request.form.get("meldungsschluessel") or token_urlsafe(24)
    auswahl = request.form.get("kleidungsart_id", "").strip()
    freitext = request.form.get("kleidungsstueck", "").strip()
    kleidungsgruppen = {}
    if aktive_wehr:
        kleidungsarten = lese_dataframe("""
            SELECT id, bezeichnung, bereich FROM kleidungsarten
            WHERE aktiv = TRUE AND (wehr_id IS NULL OR wehr_id = ?)
            ORDER BY CASE WHEN bereich = 'Einsatzkleidung' THEN 0 ELSE 1 END,
                     bereich, sortierung, bezeichnung, id
        """, (aktive_wehr,)).to_dict(orient="records")
        for art in kleidungsarten:
            kleidungsgruppen.setdefault(art["bereich"], []).append(art)
    auswahl_namen = {
        str(art["id"]): art["bezeichnung"]
        for gruppe in kleidungsgruppen.values() for art in gruppe
    }
    name = auswahl_namen.get(auswahl) if auswahl else freitext
    kennung = request.form.get("kennung", "").strip()
    beschreibung = request.form.get("beschreibung", "").strip()
    fehler = None
    if request.method == "POST":
        if not aktive_wehr or request.form.get("wehr_id", type=int) != int(aktive_wehr):
            fehler = "Bitte wähle die Wehr und prüfe das Formular erneut."
        elif not re.fullmatch(r"[A-Za-z0-9_-]{32}", schluessel):
            abort(400)
        elif auswahl and auswahl not in auswahl_namen:
            fehler = "Diese Kleidungsart ist nicht mehr verfügbar. Bitte wähle erneut."
        elif not (name or kennung) or len(freitext) > 150 or len(kennung) > 100 or not 1 <= len(beschreibung) <= 2000:
            fehler = "Bitte gib das Kleidungsstück oder seine Kennung an und beschreibe den Mangel in höchstens 2.000 Zeichen."
        else:
            verbindung = hole_db_verbindung()
            try:
                speichere_mangel(verbindung, verbindung.cursor(), schluessel, aktive_wehr, 0,
                                 name or "Kleidungsstück", kennung or None, beschreibung, "Kleidung")
            finally:
                verbindung.close()
            return redirect(url_for("kleidung_mangel_melden"))

    return render_template(
        "mangel_melden.html", kategorie="kleidung", wehr_id=aktive_wehr, meldungsschluessel=schluessel,
        kleidungsgruppen=kleidungsgruppen, kleidungsart_id=auswahl,
        kleidungsstueck=freitext, kennung=kennung, beschreibung=beschreibung, fehler=fehler,
    ), 400 if fehler else 200


@app.route("/geraet/<int:id>/mangel", methods=["GET", "POST"])
@app.route("/fahrzeug/<int:id>/mangel", methods=["GET", "POST"],
           defaults={"fahrzeug": True}, endpoint="fahrzeug_mangel_melden")
@pruefansicht_required
def mangel_melden(id, fahrzeug=False):
    objektart = "Fahrzeug" if fahrzeug else "Gerät"
    endpoint = "fahrzeug_mangel_melden" if fahrzeug else "mangel_melden"
    aktive_wehr = get_aktive_wehr_id()
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()
    suche = request.args.get("suche", "").strip()
    beschreibung = request.form.get("beschreibung", "").strip()
    fehler = None
    meldungsschluessel = request.form.get("meldungsschluessel") or token_urlsafe(24)
    try:
        wehr_filter = " AND wehr_id = ?" if aktive_wehr else ""
        params = (id, aktive_wehr) if aktive_wehr else (id,)
        quelle = (
            "SELECT id, name, kennzeichen AS kennung, wehr_id FROM fahrzeuge" if fahrzeug
            else "SELECT id, name, interne_nummer AS kennung, wehr_id FROM geraete"
        )
        db_execute(cursor, quelle + """
            WHERE id = ? AND LOWER(CAST(aktiv AS TEXT)) IN ('true', 't', '1')
        """ + wehr_filter, params)
        objekt = cursor.fetchone()
        if not objekt:
            abort(404)
        if request.method == "POST":
            if not re.fullmatch(r"[A-Za-z0-9_-]{32}", meldungsschluessel):
                abort(400)
            if not 1 <= len(beschreibung) <= 2000:
                fehler = "Bitte beschreibe den Mangel in höchstens 2.000 Zeichen."
            else:
                speichere_mangel(verbindung, cursor, meldungsschluessel, objekt["wehr_id"],
                                 id, objekt["name"], objekt["kennung"], beschreibung, objektart)
                return redirect(url_for(endpoint, id=id, suche=suche or None))
    finally:
        verbindung.close()
    return render_template(
        "mangel_melden.html", objekt=objekt, objektart=objektart, beschreibung=beschreibung,
        meldungsschluessel=meldungsschluessel, fehler=fehler, suche=suche
    ), 400 if fehler else 200


@app.route("/maengel")
@rollen_required(*MAENGEL_BEARBEITER_ROLLEN, wehr_erforderlich=True)
def maengel_liste():
    aktive_wehr = get_aktive_wehr_id()
    erledigt = request.args.get("status") == "erledigt"
    sql = """
        SELECT m.id, m.objektart, m.geraet_name, m.interne_nummer, m.status, m.erstellt_am, w.name AS wehr_name
        FROM maengelmeldungen m JOIN wehren w ON w.id = m.wehr_id
    """
    sql += " WHERE m.status = 'Erledigt'" if erledigt else " WHERE m.status <> 'Erledigt'"
    sql += maengel_bearbeitungsfilter()
    if aktive_wehr:
        sql += " AND m.wehr_id = ?"
    daten = lese_dataframe(sql + " ORDER BY m.id DESC", (aktive_wehr,) if aktive_wehr else ())
    return render_template(
        "maengel_liste.html", meldungen=daten.to_dict(orient="records"), erledigt=erledigt
    )


@app.route("/maengel/<int:id>", methods=["GET", "POST"])
@rollen_required(*MAENGEL_BEARBEITER_ROLLEN, wehr_erforderlich=True)
def mangel_detail(id):
    aktive_wehr = get_aktive_wehr_id()
    wehr_filter = " AND m.wehr_id = ?" if aktive_wehr else ""
    params = (id, aktive_wehr) if aktive_wehr else (id,)
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()
    fehler = None
    try:
        db_execute(cursor, """
            SELECT m.*, w.name AS wehr_name, g.id AS vorhandenes_geraet, f.schluessel AS vorhandenes_fahrzeug
            FROM maengelmeldungen m JOIN wehren w ON w.id = m.wehr_id
            LEFT JOIN geraete g ON m.objektart = 'Gerät' AND g.id = m.geraet_id AND g.wehr_id = m.wehr_id
            LEFT JOIN fahrzeuge f ON m.objektart = 'Fahrzeug' AND f.id = m.geraet_id AND f.wehr_id = m.wehr_id
            WHERE m.id = ?
        """ + wehr_filter + maengel_bearbeitungsfilter(), params)
        meldung = cursor.fetchone()
        if not meldung:
            abort(404)
        if request.method == "POST":
            aktion = request.form.get("aktion")
            if aktion == "mail_wiederholen":
                if maengel_versand_konfiguriert():
                    maengel_versand_pool.submit(maengel_mails_senden, id)
                    flash("Der Versand offener E-Mails wurde angestoßen.", "success")
                else:
                    flash("Der E-Mail-Versand ist noch nicht eingerichtet.", "danger")
                return redirect(url_for("mangel_detail", id=id))
            if aktion == "kommentar":
                kommentar = request.form.get("kommentar", "").strip()
                if not 1 <= len(kommentar) <= 2000:
                    flash("Bitte gib einen Kommentar mit höchstens 2.000 Zeichen ein.", "danger")
                else:
                    db_execute(cursor, """
                        INSERT INTO maengel_kommentare (meldung_id, autor, text) VALUES (?, ?, ?)
                    """, (id, current_user.username, kommentar))
                    verbindung.commit()
                    flash("Kommentar gespeichert.", "success")
                return redirect(url_for("mangel_detail", id=id))
            if aktion != "speichern":
                abort(400)
            status = request.form.get("status")
            notiz = request.form.get("notiz", "").strip()
            if status not in MAENGEL_STATUS or len(notiz) > 2000:
                fehler = "Bitte wähle einen gültigen Status und gib höchstens 2.000 Zeichen ein."
            elif request.form.get("version", type=int) != meldung["version"]:
                fehler = "Die Meldung wurde inzwischen geändert. Prüfe den aktuellen Stand."
            else:
                objekt_id = meldung["geraet_id"]
                if meldung["objektart"] == "Kleidung" and "kleidung_id" in request.form:
                    objekt_id = request.form.get("kleidung_id", type=int)
                    if objekt_id is None or objekt_id < 0:
                        fehler = "Bitte wähle ein Kleidungsstück aus der Liste."
                    elif objekt_id:
                        db_execute(cursor, """
                            SELECT id FROM kleidung WHERE id = ? AND wehr_id = ?
                              AND ((aktiv = TRUE AND status <> 'Vorgesehen') OR id = ?)
                        """, (objekt_id, meldung["wehr_id"], meldung["geraet_id"]))
                        if not cursor.fetchone():
                            fehler = "Das Kleidungsstück gehört nicht zu dieser Wehr oder ist nicht verfügbar."
                if not fehler:
                    db_execute(cursor, """
                        UPDATE maengelmeldungen
                        SET status = ?, notiz = ?, bearbeiter = ?, geraet_id = ?, version = version + 1
                        WHERE id = ? AND wehr_id = ? AND version = ?
                    """, (status, notiz, current_user.username, objekt_id,
                          id, meldung["wehr_id"], meldung["version"]))
                    if cursor.rowcount == 1:
                        verbindung.commit()
                        flash("Mängelmeldung gespeichert.", "success")
                    return redirect(url_for("mangel_detail", id=id))
        kleidungsbestand = []
        if meldung["objektart"] == "Kleidung":
            db_execute(cursor, """
                SELECT k.id, ka.bezeichnung, k.interne_nummer, k.barcode, k.groesse, k.status
                FROM kleidung k JOIN kleidungsarten ka ON ka.id = k.kleidungsart_id
                WHERE k.wehr_id = ? AND ((k.aktiv = TRUE AND k.status <> 'Vorgesehen') OR k.id = ?)
                ORDER BY ka.bezeichnung, k.interne_nummer, k.id
            """, (meldung["wehr_id"], meldung["geraet_id"]))
            kleidungsbestand = cursor.fetchall()
        db_execute(cursor, """
            SELECT COUNT(*) AS gesamt, COUNT(gesendet_am) AS gesendet
            FROM maengel_mailversand WHERE meldung_id = ?
        """, (id,))
        mails = cursor.fetchone()
        db_execute(cursor, """
            SELECT autor, text, erstellt_am FROM maengel_kommentare
            WHERE meldung_id = ? ORDER BY id
        """, (id,))
        kommentare = cursor.fetchall()
    finally:
        verbindung.close()
    return render_template(
        "mangel_detail.html", meldung=meldung, statuswerte=MAENGEL_STATUS, mails=mails,
        versand_konfiguriert=maengel_versand_konfiguriert(), fehler=fehler,
        fahrzeugdetails_verlinken=bool(aktive_wehr), kleidungsbestand=kleidungsbestand,
        kommentare=kommentare,
    ), 409 if fehler else 200


@app.route("/maengel/empfaenger")
@admin_required
def maengel_empfaenger():
    return redirect(url_for("benutzer_liste"))


@app.route("/geraet/<int:id>")
@pruefansicht_required
def geraet_detail(id):
    filter_suche = request.args.get("suche", "")
    filter_fahrzeug = request.args.get("fahrzeug", "")
    filter_kategorie = request.args.get("kategorie", "")
    
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, "SELECT * FROM geraete WHERE id = ?", (id,))
    geraet = cursor.fetchone()

    if geraet is None:
        verbindung.close()
        return f"Gerät mit ID {id} nicht gefunden."

    if not darf_geraet_sehen(geraet):
        verbindung.close()
        abort(403)

    db_execute(cursor, """
        SELECT *
        FROM pruefhistorie
        WHERE geraet_id = ?
        ORDER BY pruefdatum DESC, id DESC
    """, (id,))
    historie = cursor.fetchall()

    db_execute(cursor, """
        SELECT 
            p.id,
            p.pruefdatum,
            p.ablaufdatum,
            p.pruefstelle,
            p.ergebnis,
            p.bemerkung,
            p.pdf_url,
            p.pdf_dateiname,
            s.name AS schema_name
        FROM pruefprotokolle p
        LEFT JOIN pruefschemata s ON p.schema_id = s.id
        WHERE p.geraet_id = ?
        ORDER BY p.pruefdatum DESC, p.id DESC
    """, (id,))
    protokolle = cursor.fetchall()
    pruefregeln_geraet = lade_geraete_pruefregeln(cursor, id)

    verbindung.close()

    return render_template(
        "geraet_detail.html",
        pruefregeln=pruefregeln_geraet,
        verfallsdatum=iso_pruefdatum(geraet["verfallsdatum"]),
        geraet=geraet,
        historie=historie,
        protokolle=protokolle,
        suche=filter_suche,
        fahrzeug=filter_fahrzeug,
        kategorie=filter_kategorie
    )

@app.route("/pruefauftrag")
@pruefansicht_required
def pruefauftrag():
    aktive_wehr = get_aktive_wehr_id()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    if aktive_wehr:
        db_execute(cursor, """
            SELECT *
            FROM geraete
            WHERE pruefstatus = ?
              AND wehr_id = ?
            ORDER BY pruefauftrag_datum DESC, name ASC
        """, ("in Prüfung", aktive_wehr))
    else:
        db_execute(cursor, """
            SELECT *
            FROM geraete
            WHERE pruefstatus = ?
            ORDER BY pruefauftrag_datum DESC, name ASC
        """, ("in Prüfung",))

    daten = cursor.fetchall()
    verbindung.close()

    return render_template("pruefauftrag.html", daten=daten)


@app.route("/geraet/<int:id>/in_pruefung")
@login_required
@geraetewart_required
def geraet_in_pruefung(id):
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, """
        SELECT *
        FROM geraete
        WHERE id = ?
    """, (id,))

    geraet = cursor.fetchone()

    if geraet is None:
        verbindung.close()
        return f"Gerät mit ID {id} nicht gefunden."

    if not darf_geraet_sehen(geraet):
        verbindung.close()
        abort(403)

    heute = datetime.now().strftime("%Y-%m-%d")

    db_execute(cursor, """
        UPDATE geraete
        SET pruefstatus = 'in Prüfung',
            pruefauftrag_datum = ?
        WHERE id = ?
    """, (heute, id))

    verbindung.commit()
    verbindung.close()

    return redirect(url_for("prueftermine"))

@app.route("/geraet/<int:id>/pruefung_abschliessen", methods=["GET", "POST"])
@login_required
@geraetewart_required
def geraet_pruefung_abschliessen(id):
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, "SELECT * FROM geraete WHERE id = ?", (id,))
    geraet = cursor.fetchone()

    if geraet is None:
        verbindung.close()
        return f"Gerät mit ID {id} nicht gefunden."

    if not darf_geraet_sehen(geraet):
        verbindung.close()
        abort(403)

    if request.method == "POST":
        if USING_POSTGRES:
            db_execute(cursor, "SELECT id FROM wehren WHERE id = ? FOR UPDATE", (geraet["wehr_id"],))
        else:
            cursor.execute("BEGIN IMMEDIATE")

    regeln = lade_geraete_pruefregeln(cursor, id)
    standard_regel = str(regeln[0]["position"]) if len(regeln) == 1 and request.method == "GET" else ""
    gewaehlte_regel = request.values.get("regel", standard_regel)
    ausdruecklich_allgemein = gewaehlte_regel == "allgemein"
    if ausdruecklich_allgemein:
        gewaehlte_regel = ""
    regel = next((r for r in regeln if str(r["position"]) == gewaehlte_regel), None)
    if gewaehlte_regel and not regel:
        verbindung.close()
        abort(400)

    punkte_aus_excel = excel_pruefpunkte(regel["art"], regel["hinweise"]) if regel else ()
    punkte_stand = json.dumps(punkte_aus_excel, ensure_ascii=False)
    schemata = []
    schema = None
    ausgewaehltes_schema_id = None
    pruefpunkte = []
    if punkte_aus_excel:
        pruefpunkte = [dict(id=f"excel_{nr}", pruefpunkt=punkt, hinweis="", pflichtfeld=1)
                       for nr, punkt in enumerate(punkte_aus_excel, 1)]
    else:
        db_execute(cursor, """
            SELECT * FROM pruefschemata
            WHERE kategorie = ? AND aktiv = 1 AND excel_wehr_id IS NULL
            ORDER BY name, id
        """, (geraet["kategorie"],))
        schemata = cursor.fetchall()
        ausgewaehltes_schema_id = request.values.get("schema_id")
        if not ausgewaehltes_schema_id and len(schemata) == 1:
            ausgewaehltes_schema_id = str(schemata[0]["id"])
        schema = next((s for s in schemata if str(s["id"]) == ausgewaehltes_schema_id), None)
        if schema:
            db_execute(cursor, """
                SELECT * FROM pruefpunkte
                WHERE schema_id = ? ORDER BY sortierung, id
            """, (schema["id"],))
            pruefpunkte = cursor.fetchall()

    if request.method == "POST":
        pruefdatum = request.form.get("pruefdatum", "")
        ablaufdatum = request.form.get("ablaufdatum", "")
        pruefstelle = request.form.get("pruefstelle", "")
        bemerkung = request.form.get("bemerkung", "")
        ergebnis = request.form.get("ergebnis", "bestanden")
        schema_id = schema["id"] if schema else None

        if regeln and not (regel or ausdruecklich_allgemein):
            verbindung.close()
            flash("Bitte zuerst die passende Prüfregel auswählen.", "danger")
            return redirect(url_for("geraet_pruefung_abschliessen", id=id))

        formular_ids = {punkt["id"]: punkt["id"] for punkt in pruefpunkte}
        if punkte_aus_excel:
            if request.form.get("punkte_stand") != punkte_stand or any(
                request.form.get(f"punkt_status_{p['id']}") not in
                ("bestanden", "nicht_bestanden", "nicht_zutreffend") for p in pruefpunkte
            ):
                verbindung.close()
                flash("Bitte die aktuellen Prüfpunkte laden und bewerten.", "danger")
                return redirect(url_for("geraet_pruefung_abschliessen", id=id, regel=gewaehlte_regel))
            if ergebnis == "bestanden" and any(
                request.form.get(f"punkt_status_{p['id']}") == "nicht_bestanden" for p in pruefpunkte
            ):
                verbindung.close()
                flash("Das Gesamtergebnis muss zu den bewerteten Prüfpunkten passen.", "danger")
                return redirect(url_for("geraet_pruefung_abschliessen", id=id, regel=gewaehlte_regel))
            katalog = lade_import_schema_katalog(cursor, geraet["wehr_id"])
            schema_id = sichere_import_schema(cursor, katalog, geraet["wehr_id"], geraet["kategorie"],
                                              geraet["name"], punkte_aus_excel)["id"]
            db_execute(cursor, """
                SELECT * FROM pruefpunkte WHERE schema_id = ? ORDER BY sortierung, id
            """, (schema_id,))
            gespeicherte_punkte = cursor.fetchall()
            formular_ids = {p["id"]: f"excel_{nr}" for nr, p in enumerate(gespeicherte_punkte, 1)}
            pruefpunkte = gespeicherte_punkte

        if regel:
            datum = iso_pruefdatum(pruefdatum)
            if (not datum or datum > date.today()
                    or request.form.get("regelfrist") != regel["frist"]):
                verbindung.close()
                flash("Bitte die Prüfregel erneut auswählen und ein gültiges Prüfdatum angeben.", "danger")
                return redirect(url_for("geraet_pruefung_abschliessen", id=id))
            ablaufdatum = None
            pruefstelle = pruefstelle or regel["pruefstelle"]
            bemerkung = f"Prüfregel: {regel['frist']}" + (f"\n{bemerkung}" if bemerkung else "")
            if ergebnis == "bestanden" and (not regel["letzte_pruefung"] or pruefdatum >= regel["letzte_pruefung"]):
                ablauf = naechste_faelligkeit(dict(regel, letzte_pruefung=pruefdatum))
                ablaufdatum = ablauf.isoformat() if ablauf else None
                db_execute(cursor, """UPDATE geraete_pruefregeln SET letzte_pruefung = ?
                                      WHERE geraet_id = ? AND position = ?""",
                           (pruefdatum, id, regel["position"]))

        if schemata and not schema_id:
            verbindung.close()
            flash("Bitte ein Prüfschema auswählen.", "danger")
            return redirect(url_for("geraet_pruefung_abschliessen", id=id))

        if schema_id is not None and USING_POSTGRES:
            db_execute(cursor, "SELECT id FROM pruefschemata WHERE id = ? FOR KEY SHARE", (schema_id,))
            if not cursor.fetchone():
                verbindung.close()
                flash("Das Prüfschema wurde inzwischen gelöscht. Bitte die Prüfung neu öffnen.", "danger")
                return redirect(url_for("geraet_pruefung_abschliessen", id=id, regel=request.form.get("regel", "")))

        db_execute(cursor, """
            INSERT INTO pruefprotokolle (
                geraet_id,
                schema_id,
                pruefdatum,
                ablaufdatum,
                pruefstelle,
                ergebnis,
                bemerkung,
                pruefer,
                wehr_id
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            id,
            schema_id,
            pruefdatum,
            ablaufdatum,
            pruefstelle,
            ergebnis,
            bemerkung,
            current_user.username,
            geraet["wehr_id"]
        ))

        if USING_POSTGRES:
            db_execute(cursor, "SELECT LASTVAL() AS id")
            protokoll_id = cursor.fetchone()["id"]
        else:
            protokoll_id = cursor.lastrowid

        for punkt in pruefpunkte:
            punkt_id = punkt["id"]
            formular_id = formular_ids[punkt_id]
            status = request.form.get(f"punkt_status_{formular_id}", "nicht_geprueft")
            punkt_bemerkung = request.form.get(f"punkt_bemerkung_{formular_id}", "")

            db_execute(cursor, """
                INSERT INTO pruefpunkt_ergebnisse (
                    protokoll_id,
                    pruefpunkt_id,
                    pruefpunkt_text,
                    status,
                    bemerkung
                )
                VALUES (?, ?, ?, ?, ?)
            """, (
                protokoll_id,
                punkt_id,
                punkt["pruefpunkt"],
                status,
                punkt_bemerkung
            ))

        db_execute(cursor, """
            INSERT INTO pruefhistorie (
                geraet_id,
                pruefdatum,
                ablaufdatum,
                pruefstelle,
                bemerkung
            )
            VALUES (?, ?, ?, ?, ?)
        """, (
            id,
            pruefdatum,
            ablaufdatum,
            pruefstelle,
            bemerkung
        ))

        if regel:
            db_execute(cursor, "UPDATE geraete SET pruefstatus = 'frei' WHERE id = ?", (id,))
        else:
            db_execute(cursor, """
                UPDATE geraete
                SET pruefstatus = 'frei',
                    pruefdatum = ?,
                    ablaufdatum = ?,
                    pruefstelle = ?
                WHERE id = ?
            """, (
                pruefdatum,
                ablaufdatum,
                pruefstelle,
                id
            ))

        verbindung.commit()
        verbindung.close()

        erstelle_pruefprotokoll_pdf(protokoll_id)

        flash("Prüfung wurde abgeschlossen und das Prüfprotokoll wurde gespeichert.", "success")
        return redirect(url_for("geraet_detail", id=id))

    verbindung.close()

    pruefstellen = lade_pruefstellen()

    return render_template(
        "pruefung_abschliessen.html",
        geraet=geraet,
        pruefstellen=pruefstellen,
        schemata=schemata,
        schema=schema,
        pruefpunkte=pruefpunkte,
        ausgewaehltes_schema_id=ausgewaehltes_schema_id,
        regeln=regeln,
        aktive_regel=regel,
        ausdruecklich_allgemein=ausdruecklich_allgemein,
        punkte_aus_excel=punkte_aus_excel,
        punkte_stand=punkte_stand,
    )

@app.route("/pruefprotokoll/<int:id>")
@pruefansicht_required
def pruefprotokoll_detail(id):
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, """
        SELECT 
             p.*,
             g.name AS geraet_name,
             g.wehr_id AS geraet_wehr_id,
             g.interne_nummer,
             g.barcode,
             g.hersteller,
             g.fahrzeug,
             g.fachnummer,
             g.kategorie,
             w.name AS wehr_name,
             s.name AS schema_name,
             p.pruefer
         FROM pruefprotokolle p
         JOIN geraete g ON p.geraet_id = g.id
         LEFT JOIN wehren w ON p.wehr_id = w.id
         LEFT JOIN pruefschemata s ON p.schema_id = s.id
         WHERE p.id = ?
    """, (id,))
    protokoll = cursor.fetchone()

    if not protokoll:
        verbindung.close()
        return "Prüfprotokoll nicht gefunden."

    if not darf_geraet_sehen({"wehr_id": protokoll["geraet_wehr_id"]}):
        verbindung.close()
        abort(403)

    db_execute(cursor, """
        SELECT *
        FROM pruefpunkt_ergebnisse
        WHERE protokoll_id = ?
        ORDER BY id ASC
    """, (id,))
    pruefpunkte = cursor.fetchall()

    verbindung.close()

    return render_template(
        "pruefprotokoll_detail.html",
        protokoll=protokoll,
        pruefpunkte=pruefpunkte
    )

@app.route("/pruefprotokoll/<int:id>/pdf")
@pruefansicht_required
def pruefprotokoll_pdf_oeffnen(id):
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, """
        SELECT p.pdf_dateiname, g.wehr_id
        FROM pruefprotokolle p
        JOIN geraete g ON g.id = p.geraet_id
        WHERE p.id = ?
    """, (id,))
    protokoll = cursor.fetchone()

    verbindung.close()

    if not protokoll or not protokoll["pdf_dateiname"]:
        return "Kein PDF vorhanden."

    if not darf_geraet_sehen(protokoll):
        abort(403)

    supabase_url = os.environ.get("SUPABASE_URL")
    supabase_key = os.environ.get("SUPABASE_SERVICE_KEY")
    bucket_name = os.environ.get("SUPABASE_BUCKET", "pruefprotokolle")

    if not supabase_url or not supabase_key:
        return "Supabase ist nicht eingerichtet."

    storage_pfad = f"protokolle/{id}/{protokoll['pdf_dateiname']}"

    signed_url_api = f"{supabase_url}/storage/v1/object/sign/{bucket_name}/{storage_pfad}"

    response = requests.post(
        signed_url_api,
        headers={
            "Authorization": f"Bearer {supabase_key}",
            "apikey": supabase_key,
            "Content-Type": "application/json",
        },
        json={"expiresIn": 60 * 10}
    )

    if response.status_code != 200:
        return f"PDF konnte nicht geöffnet werden: {response.text}"

    daten = response.json()
    signed_url = daten.get("signedURL") or daten.get("signedUrl") or daten.get("signed_url")

    if signed_url and signed_url.startswith("/"):
        signed_url = supabase_url + "/storage/v1" + signed_url

    return redirect(signed_url)

@app.route("/barcode_suche")
@lesend_mit_wehrleitung(*GERAETE_ROLLEN)
def barcode_suche():
    barcode = request.args.get("barcode", "").strip()
    aktive_wehr = get_aktive_wehr_id()

    gefundenes_geraet = None

    if barcode:
        verbindung = hole_db_verbindung()
        cursor = verbindung.cursor()

        if aktive_wehr:
            db_execute(cursor, """
                SELECT *
                FROM geraete
                WHERE barcode = ?
                  AND wehr_id = ?
            """, (barcode, aktive_wehr))
        else:
            db_execute(cursor, """
                SELECT *
                FROM geraete
                WHERE barcode = ?
            """, (barcode,))

        gefundenes_geraet = cursor.fetchone()
        verbindung.close()

    return render_template("barcode_suche.html", barcode=barcode, geraet=gefundenes_geraet)

@app.route("/barcode_sammeln", methods=["GET", "POST"])
@geraetewart_required
def barcode_sammeln():
    if "barcode_liste" not in session:
        session["barcode_liste"] = []

    fehlermeldung = ""
    gefundenes_geraet = None
    aktive_wehr = get_aktive_wehr_id()

    if request.method == "POST":
        barcode = request.form.get("barcode", "").strip()

        if barcode:
            verbindung = hole_db_verbindung()
            cursor = verbindung.cursor()

            if aktive_wehr:
                db_execute(cursor, """
                    SELECT *
                    FROM geraete
                    WHERE barcode = ?
                      AND wehr_id = ?
                """, (barcode, aktive_wehr))
            else:
                db_execute(cursor, """
                    SELECT *
                    FROM geraete
                    WHERE barcode = ?
                """, (barcode,))

            geraet = cursor.fetchone()
            verbindung.close()

            if geraet:
                gefundenes_geraet = dict(geraet)

                vorhandene_ids = [eintrag["id"] for eintrag in session["barcode_liste"]]

                if geraet["id"] not in vorhandene_ids:
                    session["barcode_liste"].append({
                        "id": geraet["id"],
                        "interne_nummer": geraet["interne_nummer"],
                        "name": geraet["name"],
                        "fahrzeug": geraet["fahrzeug"],
                        "fachnummer": geraet["fachnummer"],
                        "pruefstatus": geraet["pruefstatus"],
                        "barcode": geraet["barcode"],
                        "wehr_id": geraet["wehr_id"]
                    })
                    session.modified = True
                else:
                    fehlermeldung = "Gerät ist bereits in der Sammelliste."
            else:
                fehlermeldung = "Kein Gerät zu diesem Barcode in der aktuellen Wehr gefunden."

    pruefstellen = lade_pruefstellen()

    return render_template(
        "barcode_sammeln.html",
        daten=session["barcode_liste"],
        fehlermeldung=fehlermeldung,
        gefundenes_geraet=gefundenes_geraet,
        pruefstellen=pruefstellen
    )

@app.route("/barcode_sammeln/loeschen/<int:id>")
@geraetewart_required
def barcode_sammeln_loeschen(id):
    if "barcode_liste" in session:
        session["barcode_liste"] = [
            eintrag for eintrag in session["barcode_liste"]
            if eintrag["id"] != id
        ]
        session.modified = True

    return redirect(url_for("barcode_sammeln"))


@app.route("/barcode_sammeln/alle_in_pruefung", methods=["POST"])
@geraetewart_required
def barcode_sammeln_alle_in_pruefung():
    if "barcode_liste" not in session or not session["barcode_liste"]:
        return redirect(url_for("barcode_sammeln"))

    pruefstelle = request.form.get("pruefstelle", "").strip()
    aktive_wehr = get_aktive_wehr_id()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    heute = datetime.now().strftime("%Y-%m-%d")

    for eintrag in session["barcode_liste"]:
        if aktive_wehr:
            db_execute(cursor, """
                UPDATE geraete
                SET pruefstatus = 'in Prüfung',
                    pruefauftrag_datum = ?,
                    pruefstelle = ?
                WHERE id = ?
                  AND wehr_id = ?
            """, (heute, pruefstelle, eintrag["id"], aktive_wehr))
        else:
            db_execute(cursor, """
                UPDATE geraete
                SET pruefstatus = 'in Prüfung',
                    pruefauftrag_datum = ?,
                    pruefstelle = ?
                WHERE id = ?
            """, (heute, pruefstelle, eintrag["id"]))

    verbindung.commit()
    verbindung.close()

    session["barcode_liste"] = []
    session.modified = True

    return redirect(url_for("pruefauftrag"))


@app.route("/barcode_sammeln/leeren")
@geraetewart_required
def barcode_sammeln_leeren():
    session["barcode_liste"] = []
    session.modified = True
    return redirect(url_for("barcode_sammeln"))

@app.route("/pruefstellen/<int:id>/loeschen", defaults={"typ": "stelle"}, methods=["GET", "POST"],
           endpoint="pruefstelle_loeschen")
@app.route("/pruefschemata/<int:id>/loeschen", defaults={"typ": "schema"}, methods=["GET", "POST"],
           endpoint="pruefschema_loeschen")
@geraetewart_required
def pruefverwaltung_loeschen(id, typ):
    ist_schema = typ == "schema"
    if not ist_schema and current_user.role != "admin":
        abort(403)

    db = hole_db_verbindung()
    try:
        cursor = db.cursor()
        speichern = request.method == "POST"
        if speichern and not USING_POSTGRES:
            cursor.execute("BEGIN IMMEDIATE")
        sperre = " FOR UPDATE" if speichern and USING_POSTGRES else ""
        if ist_schema:
            db_execute(cursor, "SELECT name, excel_wehr_id FROM pruefschemata WHERE id = ?" + sperre, (id,))
        else:
            db_execute(cursor, "SELECT name FROM pruefstellen WHERE id = ?" + sperre, (id,))
        eintrag = cursor.fetchone()
        if not eintrag:
            abort(404)
        if ist_schema and current_user.role != "admin":
            if eintrag["excel_wehr_id"] is None or str(eintrag["excel_wehr_id"]) != str(current_user.wehr_id):
                abort(403)

        verwendet = False
        if ist_schema:
            db_execute(cursor, "SELECT 1 FROM pruefprotokolle WHERE schema_id = ? LIMIT 1", (id,))
            verwendet = cursor.fetchone() is not None
        if speichern and request.form.get("bestaetigen") == "1" and not verwendet:
            if ist_schema:
                db_execute(cursor, "DELETE FROM pruefpunkte WHERE schema_id = ?", (id,))
                db_execute(cursor, "DELETE FROM pruefschemata WHERE id = ?", (id,))
                flash("Das Prüfschema wurde gelöscht.", "success")
            else:
                db_execute(cursor, "DELETE FROM pruefstellen WHERE id = ?", (id,))
                flash("Die Prüfstelle wurde aus der Auswahlliste gelöscht.", "success")
            db.commit()
            return redirect(url_for("pruefschemata_liste" if ist_schema else "pruefstellen_verwalten"))
        status = 200
        if speichern:
            status = 409 if verwendet else 400
        return render_template("pruefverwaltung_loeschen.html", eintrag=eintrag, id=id,
                               ist_schema=ist_schema, verwendet=verwendet), status
    finally:
        db.close()


@app.route("/pruefstellen", methods=["GET", "POST"])
@login_required
@lesend_mit_wehrleitung(*GERAETE_ROLLEN)
def pruefstellen_verwalten():
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    fehlermeldung = ""

    if request.method == "POST":
        neue_pruefstelle = request.form.get("name", "").strip()

        if neue_pruefstelle:
            try:
                db_execute(cursor, "INSERT INTO pruefstellen (name) VALUES (?)", (neue_pruefstelle,))
                verbindung.commit()
            except Exception:
                verbindung.rollback()
                fehlermeldung = "Diese Prüfstelle existiert bereits."

    db_execute(cursor, "SELECT * FROM pruefstellen ORDER BY name ASC")
    pruefstellen = cursor.fetchall()

    verbindung.close()

    return render_template(
        "pruefstellen.html",
        pruefstellen=pruefstellen,
        fehlermeldung=fehlermeldung
    )

@app.route("/fahrzeug/<schluessel>/bearbeiten", methods=["GET", "POST"])
@geraetewart_required
def fahrzeug_bearbeiten(schluessel):
    aktive_wehr = get_aktive_wehr_id()

    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    if aktive_wehr:
        db_execute(cursor, """
            SELECT *
            FROM fahrzeuge
            WHERE schluessel = ?
              AND wehr_id = ?
        """, (schluessel, aktive_wehr))
    else:
        db_execute(cursor, """
            SELECT *
            FROM fahrzeuge
            WHERE schluessel = ?
        """, (schluessel,))

    fahrzeug = cursor.fetchone()

    if not fahrzeug:
        verbindung.close()
        return "Fahrzeug nicht gefunden."

    if request.method == "POST":
        name = request.form.get("name", "").strip()
        neuer_schluessel = request.form.get("schluessel", "").strip().lower()
        typ = request.form.get("typ", "fahrzeug").strip()
        kennzeichen = request.form.get("kennzeichen", "").strip()
        tuev_termin = request.form.get("tuev_termin", "").strip()
        sp_termin = request.form.get("sp_termin", "").strip()
        schlauchwechsel = request.form.get("schlauchwechsel", "").strip()
        aktiv = 1 if request.form.get("aktiv") == "1" else 0

        if not name or not neuer_schluessel:
            verbindung.close()
            flash("Name und Schlüssel sind Pflichtfelder.", "danger")
            return redirect(url_for("fahrzeug_bearbeiten", schluessel=schluessel))

        db_execute(cursor, """
            UPDATE fahrzeuge
            SET name = ?,
                schluessel = ?,
                typ = ?,
                kennzeichen = ?,
                tuev_termin = ?,
                sp_termin = ?,
                schlauchwechsel = ?,
                aktiv = ?
            WHERE id = ?
        """, (
            name,
            neuer_schluessel,
            typ,
            kennzeichen,
            tuev_termin,
            sp_termin,
            schlauchwechsel,
            aktiv,
            fahrzeug["id"]
        ))

        db_execute(cursor, """
            UPDATE geraete
            SET fahrzeug = ?
            WHERE fahrzeug_id = ?
        """, (
            name,
            fahrzeug["id"]
        ))

        verbindung.commit()
        verbindung.close()

        flash("Fahrzeug wurde aktualisiert.", "success")
        return redirect(url_for("fahrzeuge_verwalten"))

    verbindung.close()

    return render_template(
         "fahrzeug_bearbeiten.html",
          fahrzeug=fahrzeug
    )

@app.route("/wehr/wechseln/<int:wehr_id>")
@login_required
@admin_required
def wehr_wechseln(wehr_id):
    session["aktive_wehr_id"] = wehr_id
    flash("Wehr wurde gewechselt.", "success")
    return redirect(url_for("startseite"))


@app.route("/wehr/alle")
@login_required
@admin_required
def wehr_alle():
    session.pop("aktive_wehr_id", None)
    flash("Alle Wehren werden angezeigt.", "success")
    return redirect(url_for("startseite"))

@app.route("/wehren")
@login_required
@admin_required
def wehren_liste():
    verbindung = hole_db_verbindung()
    cursor = verbindung.cursor()

    db_execute(cursor, """
        SELECT id, name, kuerzel, aktiv, erstellt_am
        FROM wehren
        ORDER BY name ASC
    """)
    wehren = cursor.fetchall()

    verbindung.close()

    return render_template("wehren.html", wehren=wehren)


@app.route("/wehren/neu", methods=["GET", "POST"])
@login_required
@admin_required
def wehr_neu():
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        kuerzel = request.form.get("kuerzel", "").strip().lower()
        aktiv = 1 if request.form.get("aktiv") == "1" else 0

        if not name or not kuerzel:
            flash("Name und Kürzel sind Pflichtfelder.", "danger")
            return redirect(url_for("wehr_neu"))

        verbindung = hole_db_verbindung()
        cursor = verbindung.cursor()

        try:
            db_execute(cursor, """
                INSERT INTO wehren (name, kuerzel, aktiv)
                VALUES (?, ?, ?)
            """, (name, kuerzel, aktiv))
            verbindung.commit()
            flash("Wehr wurde angelegt.", "success")
            return redirect(url_for("wehren_liste"))
        except Exception:
            verbindung.rollback()
            flash("Wehr konnte nicht angelegt werden. Kürzel oder Name existiert vermutlich bereits.", "danger")
        finally:
            verbindung.close()

    return render_template("wehr_neu.html")

if __name__ == "__main__":
    app.run(debug=True)




