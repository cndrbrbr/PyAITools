#!/usr/bin/env python3
"""Eine abc-Jahresdatei erstellen und CATS-Buchungen übernehmen."""

import argparse
from calendar import isleap
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from decimal import Decimal
from hashlib import sha256
from io import BytesIO
import os
from pathlib import Path
import posixpath
import re
import sys
from tempfile import NamedTemporaryFile
from textwrap import wrap
from xml.etree import ElementTree
from xml.sax.saxutils import escape
from zipfile import BadZipFile, ZipFile

try:
    from openpyxl import load_workbook
    from pypdf import PdfReader
    from pypdf.errors import PyPdfError
except ImportError as error:
    raise SystemExit('Bitte Abhängigkeiten installieren: python -m pip install "pypdf>=5" openpyxl') from error


ORDNER = Path(__file__).resolve().parent
MONATE = (
    "Januar", "Februar", "März", "April", "Mai", "Juni",
    "Juli", "August", "September", "Oktober", "November", "Dezember",
)
DATUM = r"\d{2}\.\d{2}\.\d{4}"
STUNDEN = r"-?\d+(?:\.\d{3})*,\d{2}-?"
ZEITRAUM = re.compile(rf"Arbeitszeitblatt:\s*({DATUM})\s+bis\s+({DATUM})")
PERSON = re.compile(r"Personalnummer:\s*(\d+)")
TAGESSUMME = re.compile(rf"({DATUM})\s+({STUNDEN})")
BUCHUNG = re.compile(rf"({DATUM})\s+\S+.*?\s{{2,}}({STUNDEN})\s{{2,}}\S")
XML_NS = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REL_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
ZELLE = re.compile(rb'<c r="(?P<spalte>[A-Z]+)(?P<zeile>\d+)"[^<>]*?(?:/>|>.*?</c>)', re.DOTALL)
ZEILE = re.compile(rb'<row r="(\d+)"[^<>]*?(?:/>|>.*?</row>)', re.DOTALL)
WERT = re.compile(rb"<v(?:/>|>.*?</v>)", re.DOTALL)
STIL = re.compile(rb'\bs="(\d+)"')
STILABSCHNITT = re.compile(rb'(<cellXfs count=")(\d+)(">)(.*?)(</cellXfs>)', re.DOTALL)
STILELEMENT = re.compile(rb'<xf\b[^<>]*?(?:/>|>.*?</xf>)', re.DOTALL)
FUELLUNG = re.compile(rb'\bfillId="(\d+)"')
SEKUNDEN_PRO_TAG = Decimal(86400)
HINWEIS = "Uhrzeiten und Pause rekonstruiert"
SICHTBARE_SPALTEN = frozenset(bytes((spalte,)) for spalte in b"BCDEFGHIJ")


def datum(text):
    return datetime.strptime(text, "%d.%m.%Y").date()


def stunden(text):
    if text.endswith("-"):
        text = "-" + text[:-1]
    return Decimal(text.replace(".", "").replace(",", "."))


def lese_pdf(pfad):
    summen = {}
    buchungen = defaultdict(Decimal)
    projekte = defaultdict(list)
    zeitraeume = set()
    personen = set()
    with pfad.open("rb") as datei:
        for seite in PdfReader(datei).pages:
            text = seite.extract_text(extraction_mode="layout")
            zeitraum = ZEITRAUM.search(text)
            person = PERSON.search(text)
            if not zeitraum or not person or "Arbeitstag" not in text or "Stunden" not in text:
                raise ValueError("unbekanntes CATS-Layout oder fehlender PDF-Text")
            zeitraeume.add(tuple(map(datum, zeitraum.groups())))
            personen.add(int(person[1]))
            zeilen = text.splitlines()
            kopf = next(zeile for zeile in zeilen if "Arbeitstag" in zeile)
            psp, name, titel, kurz = (
                kopf.index(spalte)
                for spalte in ("PSP-Element", "PSP-Bezeichnung", "Techn. Projekttitel", "Kurztext")
            )
            laufendes_projekt = None
            for rohzeile in zeilen[zeilen.index(kopf) + 1:]:
                if "Datum, Unterschrift" in rohzeile:
                    break
                zeile = rohzeile.strip()
                if treffer := TAGESSUMME.fullmatch(zeile):
                    tag, summe = datum(treffer[1]), stunden(treffer[2])
                    if tag in summen:
                        raise ValueError(f"mehrere Tagessummen für {tag:%d.%m.%Y}")
                    summen[tag] = summe
                    laufendes_projekt = None
                elif treffer := BUCHUNG.match(zeile):
                    tag = datum(treffer[1])
                    buchungen[tag] += stunden(treffer[2])
                    laufendes_projekt = [
                        rohzeile[name:titel].strip(),
                        rohzeile[titel:kurz].strip(),
                        rohzeile[psp:name].strip(),
                    ]
                    projekte[tag].append(laufendes_projekt)
                elif re.match(DATUM, zeile):
                    raise ValueError("unbekannte Buchungszeile im CATS-Nachweis")
                elif laufendes_projekt and not rohzeile[:name].strip():
                    for index, (links, rechts) in enumerate(((name, titel), (titel, kurz))):
                        fortsetzung = rohzeile[links:rechts].strip()
                        if fortsetzung:
                            laufendes_projekt[index] = " ".join(
                                teil for teil in (laufendes_projekt[index], fortsetzung) if teil
                            )

    if len(zeitraeume) != 1 or len(personen) != 1 or not summen:
        raise ValueError("kein eindeutiger Zeitraum, keine eindeutige Person oder keine Tagessummen")
    (beginn, ende), = zeitraeume
    if not all(beginn <= tag <= ende for tag in summen):
        raise ValueError("Tagessumme außerhalb des angegebenen Zeitraums")
    if summen != buchungen:
        raise ValueError("Tagessummen weichen von den Einzelbuchungen ab")
    tage = {
        tag: (summe, tuple(dict.fromkeys(next(filter(None, projekt), "Ohne Projektbezeichnung")
                                        for projekt in projekte[tag])))
        for tag, summe in summen.items()
    }
    return personen.pop(), tage


def lese_excel(inhalt):
    buch = load_workbook(BytesIO(inhalt), read_only=True, data_only=True)
    try:
        jahr = int(buch["Voreinstellungen"]["C8"].value)
        person = buch["Voreinstellungen"]["C7"].value
        zeilen = {}
        for monat, name in enumerate(MONATE, 1):
            blatt = buch[name]
            if blatt["B8"].value != "Datum" or str(blatt["I8"].value).strip().lower() != "persönliche bemerkungen":
                raise ValueError(f"{name}: erwartete Spalten Datum und persönliche Bemerkungen fehlen")
            for nr, werte in enumerate(blatt.iter_rows(min_row=9, max_col=9, values_only=True), 9):
                tag = werte[1]
                if isinstance(tag, datetime) and (tag.year, tag.month) == (jahr, monat):
                    zeilen[tag.date()] = (name, f"I{nr}", werte[8])
        tage_im_jahr = (datetime(jahr + 1, 1, 1) - datetime(jahr, 1, 1)).days
        if len(zeilen) != tage_im_jahr:
            raise ValueError(f"Excel enthält keinen vollständigen Kalender für {jahr}. Bitte in Excel prüfen und speichern.")
        return jahr, int(person) if person not in (None, "") else None, zeilen
    finally:
        buch.close()


def blattpfade(archiv):
    beziehungen = ElementTree.fromstring(archiv.read("xl/_rels/workbook.xml.rels"))
    ziele = {element.attrib["Id"]: element.attrib["Target"] for element in beziehungen}
    buch = ElementTree.fromstring(archiv.read("xl/workbook.xml"))
    pfade = {}
    for blatt in buch.findall("x:sheets/x:sheet", XML_NS):
        ziel = ziele[blatt.attrib[REL_ID]]
        pfade[blatt.attrib["name"]] = (
            ziel.lstrip("/") if ziel.startswith("/") else posixpath.normpath(f"xl/{ziel}")
        )
    return pfade


def zip_aendern(original, ersetzungen):
    ergebnis = BytesIO()
    with ZipFile(BytesIO(original)) as quelle, ZipFile(ergebnis, "w") as ziel:
        for teil in quelle.infolist():
            inhalt = ersetzungen.get(teil.filename)
            ziel.writestr(teil, quelle.read(teil) if inhalt is None else inhalt)
    return ergebnis.getvalue()


class Zellstile:
    def __init__(self, xml):
        self.xml = xml
        self.abschnitt = STILABSCHNITT.search(xml)
        if self.abschnitt is None:
            raise ValueError("Zellstile der Vorlage fehlen.")
        self.stile = STILELEMENT.findall(self.abschnitt[4])
        if len(self.stile) != int(self.abschnitt[2]) or b"".join(self.stile) != self.abschnitt[4]:
            raise ValueError("Zellstile der Vorlage sind nicht eindeutig lesbar.")
        self.nummern = {stil: nr for nr, stil in reversed(list(enumerate(self.stile)))}

    def nummer(self, stil):
        if stil not in self.nummern:
            self.nummern[stil] = len(self.stile)
            self.stile.append(stil)
        return self.nummern[stil]

    def fuellung(self, nr):
        return FUELLUNG.search(self.stile[nr])[1]

    def mit_fuellung(self, nr, farbe):
        stil = self.stile[nr]
        if self.fuellung(nr) == farbe:
            return nr
        return self.nummer(FUELLUNG.sub(b'fillId="' + farbe + b'"', stil, count=1))

    def mit_zeilenumbruch(self, nr):
        stil = self.stile[nr]
        stil, anzahl = re.subn(
            rb'<alignment\b[^<>]*/>',
            lambda m: re.sub(rb'\s(?:horizontal|vertical|wrapText)="[^"]*"', b"", m[0][:-2])
            + b' horizontal="left" vertical="center" wrapText="1"/>',
            stil,
            count=1,
        )
        if anzahl != 1:
            raise ValueError("Das Format der persönlichen Bemerkungen ist unbekannt.")
        return self.nummer(stil)

    def speichern(self):
        m = self.abschnitt
        return self.xml[:m.start()] + m[1] + str(len(self.stile)).encode() + m[3] + b"".join(self.stile) + m[5] + self.xml[m.end():]


def ersetze_wert(zelle, wert, text=False):
    kopf, rest = zelle.split(b">", 1)
    if text:
        kopf = re.sub(rb'\s+t="[^"]*"', b"", kopf) + b' t="str"'
    ersetzt, anzahl = WERT.subn(lambda _: b"<v>" + wert + b"</v>", rest, count=1)
    if anzahl != 1:
        raise ValueError("Erwarteter Excel-Zellwert fehlt.")
    return kopf + b">" + ersetzt


def wochenende(tag):
    return tag.weekday() >= 5


def erstelle_jahr(vorlage, zieljahr):
    vorlagenjahr, _, kalender = lese_excel(vorlage)
    if isleap(vorlagenjahr) != isleap(zieljahr):
        raise ValueError("Für dieses Jahr ist eine Vorlage mit derselben Anzahl Februartage erforderlich.")
    if vorlagenjahr == zieljahr:
        return vorlage
    ersetzungen = {}
    with ZipFile(BytesIO(vorlage)) as zipdatei:
        pfade = blattpfade(zipdatei)
        stile = Zellstile(zipdatei.read("xl/styles.xml"))
        alter_jahrgang = str(vorlagenjahr).encode()
        neuer_jahrgang = str(zieljahr).encode()
        einstellungen = zipdatei.read(pfade["Voreinstellungen"])

        def jahr_setzen(treffer):
            if (treffer["spalte"], treffer["zeile"]) == (b"C", b"8"):
                return ersetze_wert(treffer[0], neuer_jahrgang)
            return treffer[0]

        ersetzungen[pfade["Voreinstellungen"]] = ZELLE.sub(jahr_setzen, einstellungen)
        for name in MONATE:
            alte_tage = {
                int(adresse[1:]): tag for tag, (blatt, adresse, _) in kalender.items() if blatt == name
            }
            xml = zipdatei.read(pfade[name])
            farben = defaultdict(Counter)
            for zelle in ZELLE.finditer(xml):
                spalte, zeile = zelle["spalte"], int(zelle["zeile"])
                stil = STIL.search(zelle[0].split(b">", 1)[0])
                if zeile in alte_tage and spalte in SICHTBARE_SPALTEN and stil:
                    farben[spalte, wochenende(alte_tage[zeile])][stile.fuellung(int(stil[1]))] += 1
            farbprofile = {schluessel: werte.most_common(1)[0][0] for schluessel, werte in farben.items()}

            def datum_setzen(treffer):
                spalte, zeile = treffer["spalte"], int(treffer["zeile"])
                zelle = treffer[0]
                if (spalte, zeile) == (b"B", 2):
                    return zelle.replace(alter_jahrgang + b"</v>", neuer_jahrgang + b"</v>")
                if zeile not in alte_tage or (spalte, True) not in farbprofile:
                    return zelle
                alt = alte_tage[zeile]
                neu = alt.replace(year=zieljahr)
                if spalte == b"B":
                    gefunden = WERT.search(zelle)
                    excel_datum = int(gefunden[0][3:-4]) + (neu - alt).days
                    zelle = ersetze_wert(zelle, str(excel_datum).encode())
                if wochenende(alt) != wochenende(neu):
                    farbe = farbprofile[spalte, wochenende(neu)]
                    zelle = STIL.sub(
                        lambda m: b's="' + str(stile.mit_fuellung(int(m[1]), farbe)).encode() + b'"',
                        zelle,
                        count=1,
                    )
                return zelle

            ersetzungen[pfade[name]] = ZELLE.sub(datum_setzen, xml)
        ersetzungen["xl/styles.xml"] = stile.speichern()
    return zip_aendern(vorlage, ersetzungen)


def lese_cats(ordner, jahr, personalnummer):
    vorschlaege = defaultdict(dict)
    personen = set()
    for pfad in sorted(ordner.iterdir()):
        if not pfad.is_file() or pfad.suffix.lower() != ".pdf":
            continue
        try:
            person, daten = lese_pdf(pfad)
        except (OSError, ValueError, PyPdfError) as error:
            raise ValueError(f"{pfad.name}: {error}") from error
        passende_tage = {tag: eintrag for tag, eintrag in daten.items() if tag.year == jahr}
        print(f"{pfad.name}: {len(passende_tage)} Tagessummen für {jahr}.")
        if not passende_tage:
            continue
        if personalnummer is not None and person != personalnummer:
            raise ValueError(f"{pfad.name}: Personalnummer weicht von der Vorlage ab.")
        personen.add(person)
        for tag, eintrag in passende_tage.items():
            vorschlaege[tag][pfad.name] = eintrag
    if len(personen) > 1:
        raise ValueError("Die CATS-Nachweise für das Zieljahr gehören mehreren Personen.")
    tage = {}
    for tag, quellen in sorted(vorschlaege.items()):
        werte = {(summe, frozenset(projekte)) for summe, projekte in quellen.values()}
        if len(werte) != 1:
            raise ValueError(f"{tag:%d.%m.%Y}: widersprüchliche Buchungen in {', '.join(quellen)}.")
        tage[tag] = next(iter(quellen.values()))
    return tage


def pausenminuten(stunden):
    if stunden > 9:
        return 45
    if stunden > 6:
        return 30
    return 0


def excel_zahl(wert):
    return format(wert, ".17g").encode("ascii")


def tageswerte(tag, stunden, letzter_abend, startwert):
    if stunden <= 0:
        raise ValueError(f"{tag:%d.%m.%Y}: keine positive Tagesarbeitszeit.")
    pause = Decimal(60 * pausenminuten(stunden))
    netto = stunden * 3600
    # Gleichverteilte Minuten von 08:00 bis 09:00 und reproduzierbar je Datum.
    streuwert = sha256(f"{startwert}/{tag.isoformat()}".encode()).digest()
    start = Decimal((480 + int.from_bytes(streuwert, "big") % 61) * 60)
    ende = start + netto + pause
    if ende >= SEKUNDEN_PRO_TAG:
        raise ValueError(f"{tag:%d.%m.%Y}: berechnetes Ende liegt am Folgetag.")
    ruhe = (SEKUNDEN_PRO_TAG - letzter_abend + start) / 3600 if letzter_abend else None
    hinweis = ""
    if stunden > 10:
        hinweis = "unzulässig, Höchstarbeitszeit 10 Stunden"
    elif ruhe is not None and ruhe < 11:
        hinweis = "Beginn unzulässig, Ruhezeit unterschritten"
    werte = {
        b"C": start / SEKUNDEN_PRO_TAG, b"D": ende / SEKUNDEN_PRO_TAG,
        b"E": pause / SEKUNDEN_PRO_TAG, b"F": pause / SEKUNDEN_PRO_TAG,
        b"G": netto / SEKUNDEN_PRO_TAG, b"H": hinweis,
        b"L": (netto + pause) / SEKUNDEN_PRO_TAG, b"M": (netto + pause) / 3600,
        b"N": pause / 3600, b"O": pause / 3600, b"P": pause / 3600,
        b"Q": pause / SEKUNDEN_PRO_TAG, b"R": ruhe if ruhe is not None else "n.r.",
    }
    return ende, werte


def schreibe_monat(xml, belegung, stile, startwert):
    letzter_abend = None
    letzter_tag = None
    offen = set(belegung)

    def zeile_fuellen(treffer):
        nonlocal letzter_abend, letzter_tag
        nr = int(treffer[1])
        if nr not in belegung:
            return treffer[0]
        offen.remove(nr)
        tag, (summe, projekte) = belegung[nr]
        vorher = letzter_abend if letzter_tag == tag - timedelta(days=1) and nr != 9 else None
        letzter_abend, werte = tageswerte(tag, summe, vorher, startwert)
        letzter_tag = tag
        bemerkung = "\n".join((HINWEIS, *projekte))

        def zelle_fuellen(zelltreffer):
            spalte, zelle = zelltreffer["spalte"], zelltreffer[0]
            if spalte == b"I":
                if not zelle.endswith(b"/>"):
                    raise ValueError(f"{tag:%d.%m.%Y}: persönliche Bemerkungen sind bereits belegt.")
                kopf = STIL.sub(
                    lambda m: b's="' + str(stile.mit_zeilenumbruch(int(m[1]))).encode() + b'"',
                    zelle[:-2],
                    count=1,
                )
                return kopf + b' t="inlineStr"><is><t xml:space="preserve">' + escape(bemerkung).encode() + b"</t></is></c>"
            if spalte not in werte or (spalte == b"R" and nr == 9):
                return zelle
            wert = werte[spalte]
            if spalte in (b"C", b"D", b"F"):
                if not zelle.endswith(b"/>"):
                    raise ValueError(f"{tag:%d.%m.%Y}: Uhrzeiten sind bereits belegt.")
                return zelle[:-2] + b"><v>" + excel_zahl(wert) + b"</v></c>"
            if spalte == b"H" and zelle.endswith(b"/>"):
                return zelle if not wert else (
                    zelle[:-2] + b' t="inlineStr"><is><t>' + escape(wert).encode() + b"</t></is></c>"
                )
            if isinstance(wert, str):
                return ersetze_wert(zelle, escape(wert).encode(), text=True)
            return ersetze_wert(zelle, excel_zahl(wert))

        zeile = ZELLE.sub(zelle_fuellen, treffer[0])
        kopf, inhalt = zeile.split(b">", 1)
        kopf = re.sub(rb'\s(?:ht|customHeight)="[^"]*"', b"", kopf)
        textzeilen = sum(max(1, len(wrap(zeile, width=48))) for zeile in bemerkung.splitlines())
        hoehe = str(min(409, 15 * textzeilen + 2)).encode()
        return kopf + b' ht="' + hoehe + b'" customHeight="1">' + inhalt

    xml = ZEILE.sub(zeile_fuellen, xml)
    if offen:
        raise ValueError(f"Tageszeilen fehlen in der Vorlage: {sorted(offen)}.")
    # Die Vorlagenformeln behalten und Gleitkommaeffekte an Zeitgrenzen vermeiden.
    xml = re.sub(
        rb'(<f(?: [^>]*)?>)(D\d+-C\d+-Q\d+)(</f>)',
        rb'\1ROUND((\2)*86400,0)/86400\3',
        xml,
    )
    return re.sub(rb'(<f(?: [^>]*)?>)(L\d+\*24)(</f>)', rb'\1ROUND(\2,8)\3', xml)


def uebernehme(jahresdatei, pdf_ordner, startwert):
    jahr, personalnummer, kalender = lese_excel(jahresdatei)
    tage = lese_cats(pdf_ordner, jahr, personalnummer)
    monate = defaultdict(dict)
    for tag, eintrag in tage.items():
        name, adresse, bereits = kalender[tag]
        if bereits not in (None, ""):
            raise ValueError(f"{name}!{adresse} enthält bereits Bemerkungen.")
        monate[name][int(adresse[1:])] = tag, eintrag
    with ZipFile(BytesIO(jahresdatei)) as archiv:
        pfade = blattpfade(archiv)
        stile = Zellstile(archiv.read("xl/styles.xml"))
        teile = {
            pfade[name]: schreibe_monat(archiv.read(pfade[name]), eintraege, stile, startwert)
            for name, eintraege in monate.items()
        }
        teile["xl/styles.xml"] = stile.speichern()
    ergebnis = zip_aendern(jahresdatei, teile)
    _, _, eingetragen = lese_excel(ergebnis)
    if any(not eingetragen[tag][2] or not eingetragen[tag][2].startswith(HINWEIS) for tag in tage):
        raise ValueError("Kontrolle der gespeicherten Tagesbuchungen fehlgeschlagen.")
    return ergebnis, len(tage), sum(summe for summe, _ in tage.values())


def speichere(pfad, inhalt, ersetzen):
    if pfad.exists() and pfad.read_bytes() == inhalt:
        return
    temporaer = None
    try:
        with NamedTemporaryFile(dir=pfad.parent, suffix=".xlsx", delete=False) as datei:
            temporaer = Path(datei.name)
            datei.write(inhalt)
        if ersetzen:
            os.replace(temporaer, pfad)
        else:
            try:
                os.link(temporaer, pfad)
            except FileExistsError as error:
                raise ValueError(f"{pfad.name} existiert bereits. Zum Neugenerieren --ersetzen verwenden.") from error
    finally:
        if temporaer is not None:
            temporaer.unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--jahr", type=int, default=2026)
    parser.add_argument("--vorlage", type=Path, default=ORDNER / "abc Arbeitszeittool 2027 - Kopie.xlsx")
    parser.add_argument("--ausgabe", type=Path, help="Standard: abc Arbeitszeittool <Jahr> - CATS.xlsx")
    parser.add_argument("--pdf-ordner", type=Path, default=ORDNER)
    parser.add_argument("--startwert", type=int, default=2026, help="Startwert für die reproduzierbare Streuung")
    parser.add_argument("--ersetzen", action="store_true", help="Eine bestehende Ausgabedatei neu erzeugen")
    args = parser.parse_args()
    ausgabe = (args.ausgabe or ORDNER / f"abc Arbeitszeittool {args.jahr} - CATS.xlsx").resolve()
    try:
        if ausgabe == args.vorlage.resolve():
            raise ValueError("Vorlage und Ausgabedatei müssen unterschiedliche Dateien sein.")
        jahresdatei = erstelle_jahr(args.vorlage.read_bytes(), args.jahr)
        ergebnis, tage, stunden = uebernehme(jahresdatei, args.pdf_ordner, args.startwert)
        speichere(ausgabe, ergebnis, args.ersetzen)
        print(f"{ausgabe.name}: {tage} Tage mit insgesamt {stunden} CATS-Stunden.")
        return 0
    except PermissionError as error:
        print(f"Dateizugriff verweigert. Bitte gegebenenfalls Excel schließen. ({error})", file=sys.stderr)
    except (OSError, ValueError, TypeError, KeyError, BadZipFile) as error:
        print(f"Import fehlgeschlagen: {error}", file=sys.stderr)
    return 1


if __name__ == "__main__":
    sys.exit(main())
