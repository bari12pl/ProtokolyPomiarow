# -*- coding: utf-8 -*-
"""Protokoły Pomiarów – program do protokołów z pomiarów elektrycznych (wzorowany na PROTON+)."""
import os, sys, json, copy, sqlite3, shutil, datetime, html, re, urllib.request, webbrowser, tempfile, subprocess, threading

from PySide6.QtCore import Qt, QDate, QSize, QSizeF, QRectF, QMarginsF, QObject, Signal, QTimer, QByteArray, QBuffer, QIODevice, QUrl
from PySide6.QtGui import (QAction, QPaintEngine, QColor, QBrush, QFont, QTextDocument, QPageLayout, QPageSize, QKeySequence,
                           QGuiApplication, QIcon, QImage, QPixmap, QPainter)
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout, QFormLayout, QSplitter,
    QTableWidget, QTableWidgetItem, QHeaderView, QAbstractItemView, QPushButton, QToolButton, QLabel, QLineEdit,
    QComboBox, QDateEdit, QTextEdit, QPlainTextEdit, QTreeWidget, QTreeWidgetItem, QStackedWidget, QDialog,
    QDialogButtonBox, QMessageBox, QTabWidget, QMenu, QListWidget, QListWidgetItem, QGroupBox, QFileDialog,
    QInputDialog, QDoubleSpinBox, QSpinBox, QCheckBox, QStyle, QToolBar, QSizePolicy, QFrame, QProgressDialog, QAbstractItemDelegate, QScrollArea)
from PySide6.QtPrintSupport import QPrinter, QPrintPreviewDialog

REPO = "bari12pl/ProtokolyPomiarow"
INSTALATOR = "Protokoly_Pomiarow_Instalator.exe"

def _numer_budowania():
    for d in (getattr(sys, "_MEIPASS", ""), os.path.dirname(os.path.abspath(__file__))):
        try:
            with open(os.path.join(d, "wersja.txt"), encoding="utf-8-sig") as f:
                return int(f.read().strip())
        except Exception:
            pass
    return 0

BUDOWA = _numer_budowania()
WERSJA_PLIKU = "1.82"   # jeden numer wersji: w nazwie pliku, w programie i na GitHubie
WERSJA = WERSJA_PLIKU


def wersja_krotka(tekst):
    """'v1.8' -> (1, 8). Stare wydania z samym numerem budowania (np. 'v6') traktujemy jako starsze."""
    liczby = [int(x) for x in re.findall(r"\d+", tekst or "")]
    return tuple(liczby) if len(liczby) >= 2 else (0,)
APP = "Protokoły Pomiarów"

# ============================================================ USTAWIENIA / BAZA
def katalog_ustawien():
    d = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "ProtokolyPomiarow")
    os.makedirs(d, exist_ok=True)
    return d

def plik_ustawien():
    return os.path.join(katalog_ustawien(), "ustawienia.json")

def wczytaj_ustawienia():
    try:
        with open(plik_ustawien(), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}

def zapisz_ustawienia(u):
    with open(plik_ustawien(), "w", encoding="utf-8") as f:
        json.dump(u, f, ensure_ascii=False, indent=1)

def folder_onedrive():
    for k in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
        p = os.environ.get(k)
        if p and os.path.isdir(p):
            return p
    p = os.path.join(os.path.expanduser("~"), "OneDrive")
    return p if os.path.isdir(p) else None


def domyslna_baza():
    dok = os.path.join(os.path.expanduser("~"), "Documents")
    if not os.path.isdir(dok):
        dok = os.path.expanduser("~")
    d = os.path.join(dok, "ProtokolyPomiarow")
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, "protokoly.db")

SCHEMAT = """
CREATE TABLE IF NOT EXISTS zleceniodawcy(id INTEGER PRIMARY KEY, nazwa TEXT, ulica TEXT, kod TEXT, poczta TEXT,
    telefon TEXT, email TEXT, nip TEXT);
CREATE TABLE IF NOT EXISTS obiekty(id INTEGER PRIMARY KEY, zlec_id INTEGER, nazwa TEXT, lokalizacja TEXT, uwagi TEXT);
CREATE TABLE IF NOT EXISTS zabezpieczenia(id INTEGER PRIMARY KEY, rodzaj TEXT, nazwa TEXT, producent TEXT, charakterystyka TEXT);
CREATE TABLE IF NOT EXISTS zab_ia(zab_id INTEGER, i_n REAL, ta REAL, ia REAL);
CREATE TABLE IF NOT EXISTS mierniki(id INTEGER PRIMARY KEY, typ TEXT, nazwa TEXT, numer TEXT, wazny_do TEXT, aktywny INTEGER DEFAULT 1);
CREATE TABLE IF NOT EXISTS wykonawcy(id INTEGER PRIMARY KEY, nazwisko TEXT, funkcja TEXT, swiad_e TEXT, swiad_d TEXT, aktywny INTEGER DEFAULT 1);
CREATE TABLE IF NOT EXISTS obwody(id INTEGER PRIMARY KEY, nazwa TEXT, ulubione INTEGER DEFAULT 0);
CREATE TABLE IF NOT EXISTS uwagi_obwodow(id INTEGER PRIMARY KEY, tekst TEXT);
CREATE TABLE IF NOT EXISTS orzeczenia(id INTEGER PRIMARY KEY, tekst TEXT);
CREATE TABLE IF NOT EXISTS rodzaje(id INTEGER PRIMARY KEY, nazwa TEXT);
CREATE TABLE IF NOT EXISTS szablony(id INTEGER PRIMARY KEY, tytul TEXT, tresc TEXT);
CREATE TABLE IF NOT EXISTS protokoly(id INTEGER PRIMARY KEY, numer TEXT, nr INTEGER, rok INTEGER, data_prot TEXT, data_bad TEXT,
    rodzaj TEXT, zlec_id INTEGER, zlec_nazwa TEXT, zlec_adres TEXT, obiekt_id INTEGER, obiekt_nazwa TEXT, lokalizacja TEXT,
    orzeczenie TEXT, uwagi TEXT, nastepne TEXT, status TEXT DEFAULT 'Normalny', utworzyl TEXT, zmieniono TEXT);
CREATE TABLE IF NOT EXISTS prot_mierniki(prot_id INTEGER, miernik_id INTEGER, poz INTEGER);
CREATE TABLE IF NOT EXISTS prot_wykonawcy(prot_id INTEGER, wykonawca_id INTEGER, poz INTEGER);
CREATE TABLE IF NOT EXISTS prot_dokumenty(id INTEGER PRIMARY KEY, prot_id INTEGER, tytul TEXT, tresc TEXT, poz INTEGER);
CREATE TABLE IF NOT EXISTS wezly(id INTEGER PRIMARY KEY, prot_id INTEGER, parent_id INTEGER, typ TEXT, nazwa TEXT,
    rodzaj TEXT, poz INTEGER, params TEXT);
CREATE TABLE IF NOT EXISTS wiersze(id INTEGER PRIMARY KEY, wezel_id INTEGER, poz INTEGER, rodzaj TEXT, dane TEXT);
CREATE TABLE IF NOT EXISTS zest_pozycje(id INTEGER PRIMARY KEY, nazwa TEXT, tryb TEXT, ilosc REAL, cena REAL, poz INTEGER);
CREATE TABLE IF NOT EXISTS meta(klucz TEXT PRIMARY KEY, wartosc TEXT);
"""

AKTY = """Akty prawne i dokumenty normalizacyjne

- Ustawa z dnia 07.07.1994 r. Prawo budowlane z późniejszymi zmianami
- Ustawa z dnia 10.04.1997 r. Prawo energetyczne z późniejszymi zmianami
- Rozporządzenie Ministra Infrastruktury z dnia 12 kwietnia 2002 r. w sprawie warunków technicznych, jakim powinny odpowiadać budynki i ich usytuowanie
- Rozporządzenie Ministra Klimatu i Środowiska z dnia 1 lipca 2022 r. w sprawie szczegółowych zasad stwierdzania posiadania kwalifikacji przez osoby zajmujące się eksploatacją urządzeń, instalacji i sieci
- PN-HD 60364 – Instalacje elektryczne niskiego napięcia (norma wieloarkuszowa)
- PN-HD 60364-6:2016-07 Instalacje elektryczne niskiego napięcia – Część 6: Sprawdzanie
- PN-HD 60364-4-41:2017-09 Ochrona dla zapewnienia bezpieczeństwa – Ochrona przed porażeniem elektrycznym
- PN-EN 61557 – Sprzęt do badania, pomiarów lub monitorowania środków ochrony (norma wieloarkuszowa)
- PN-EN 62305 – Ochrona odgromowa (norma wieloarkuszowa)

(Sprawdź aktualność wydań i uzupełnij według potrzeb – Kartoteki → Szablony.)"""


# Rodzaje dokumentów dodatkowych (normy) – do czego się odnoszą
NORMY_OGOLNE_2026_V1 = """- Ustawa z dnia 7 lipca 1994 r. – Prawo budowlane (Dz. U. z 2026 r. poz. 524 z późn. zm.) – art. 62 (kontrole okresowe obiektów budowlanych)
- Ustawa z dnia 10 kwietnia 1997 r. – Prawo energetyczne (Dz. U. z 2026 r. poz. 43 z późn. zm.)
- Rozporządzenie Ministra Finansów i Gospodarki z dnia 20 listopada 2026 r. w sprawie warunków technicznych, jakim powinny odpowiadać budynki i ich usytuowanie, oraz warunków technicznych użytkowania budynków mieszkalnych (Dz. U. z 2026 r. poz. 1579)
- Rozporządzenie Ministra Klimatu i Środowiska z dnia 1 lipca 2022 r. w sprawie szczegółowych zasad stwierdzania posiadania kwalifikacji przez osoby zajmujące się eksploatacją urządzeń, instalacji i sieci (Dz. U. z 2022 r. poz. 1392)
- PN-HD 60364-1:2010 Instalacje elektryczne niskiego napięcia – Część 1: Wymagania podstawowe, ustalanie ogólnych charakterystyk, definicje
- PN-HD 60364-6:2016-07 Instalacje elektryczne niskiego napięcia – Część 6: Sprawdzanie
- PN-EN 61557-1 Bezpieczeństwo elektryczne w niskonapięciowych sieciach elektroenergetycznych o napięciach przemiennych do 1000 V i stałych do 1500 V – Urządzenia przeznaczone do sprawdzania, pomiarów lub monitorowania środków ochronnych – Część 1: Wymagania ogólne"""

RODZ_DOK = [("Ogólne (wszystkie pomiary)", ""),
            ("SWZ – samoczynne wyłączenie zasilania", "SWZ"),
            ("RI – rezystancja izolacji", "RI-"),
            ("RCD – wyłączniki różnicowoprądowe", "RCD"),
            ("Ciągłość przewodów ochronnych i uziemienia", "POCHR,UZIOM"),
            ("Instalacja piorunochronna", "ODGR"),
            ("Oględziny", "OGL")]


def kody_dok(etykieta):
    return [k for k in dict(RODZ_DOK).get(etykieta or "", "").split(",") if k]


def _klucz_pozycji(linia):
    """Klucz pozycji z listy norm – ten sam dla „PN-EN 61557-3 … Część 3” i „PN-EN 61557-3 Część 3: …” (rok pomijany)."""
    t = linia.strip().lstrip("-–•").strip()
    m = re.match(r"(PN(?:-[A-Z]+)+(?: IEC)? ?[\d]+(?:-[\d]+)*)", t)
    if m:
        return m.group(1).replace(" ", "")
    return re.sub(r"\s+", " ", t.lower())[:90]


def _filtruj_sekcje(tresc, typy_w_protokole):
    """Sekcje zaczynające się od „### Tytuł [SWZ]” zostają tylko, gdy w protokole jest taki pomiar.
    Sekcja bez kodów w nawiasie drukuje się zawsze."""
    out, wlacz = [], True
    for l in tresc.split("\n"):
        if l.startswith("### "):
            m = re.search(r"\[([^\]]+)\]\s*$", l)
            kody = [k.strip() for k in m.group(1).split(",")] if m else []
            wlacz = not kody or any(t.startswith(k) for t in typy_w_protokole for k in kody)
            if wlacz:
                out.append("### " + (l[4:m.start()] if m else l[4:]).strip())
            continue
        if wlacz:
            out.append(l)
    return "\n".join(out)


def dokumenty_do_druku(dok, typy_w_protokole):
    """Dla każdego dokumentu: (dokument, treść do druku albo None, powód pominięcia).
    Pomija dokumenty dla pomiarów, których nie ma w protokole, i pozycje, które już wydrukował wcześniejszy dokument."""
    byly = set()
    wynik = []
    for d in dok:
        d = dict(d)
        kody = kody_dok(d.get("typy"))
        if kody and not any(t.startswith(k) for t in typy_w_protokole for k in kody):
            wynik.append((d, None, "brak takiego pomiaru w protokole")); continue
        tresc = _filtruj_sekcje(d.get("tresc") or "", typy_w_protokole)
        if not tresc.strip():
            wynik.append((d, None, "dokument jest pusty")); continue
        if tresc.startswith(d.get("tytul") or "\0"):
            tresc = tresc[len(d["tytul"]):].lstrip()
        bloki, blok = [], []
        for l in tresc.split("\n"):
            if not l.strip():
                if blok:
                    bloki.append(blok); blok = []
            else:
                blok.append(l)
        if blok:
            bloki.append(blok)
        jest_lista = any(l.lstrip().startswith(("-", "–", "•")) for b in bloki for l in b)
        if not jest_lista:  # zwykły tekst (np. własny dokument) – drukuj w całości
            wynik.append((d, tresc, "")); continue
        nowe_bloki, dodane = [], set()
        for b in bloki:
            nb = []
            for l in b:
                if l.lstrip().startswith(("-", "–", "•")):
                    k = _klucz_pozycji(l)
                    if k in byly or k in dodane:
                        continue
                    dodane.add(k)
                nb.append(l)
            byla_lista = any(l.lstrip().startswith(("-", "–", "•")) for l in b)
            if not byla_lista or any(l.lstrip().startswith(("-", "–", "•")) for l in nb):
                nowe_bloki.append(nb)  # zwykły tekst (opis) zostaje; blok listy tylko gdy coś w nim zostało
        byly |= dodane
        if not nowe_bloki:
            wynik.append((d, None, "wszystkie pozycje są już w dokumencie wyżej")); continue
        wynik.append((d, "\n\n".join("\n".join(b) for b in nowe_bloki), ""))
    return wynik


OPISY_BADAN = [
 ('Opis badania – rezystancja izolacji', 'RI – rezystancja izolacji', """Pomiar wykonano przy odłączonym zasilaniu, w warunkach zbliżonych do warunków normalnej pracy instalacji. Rezystancję izolacji zmierzono między przewodami czynnymi oraz między przewodami czynnymi a przewodem ochronnym połączonym z układem uziemiającym. Na czas pomiaru przewody czynne mogą być połączone ze sobą.

Wymagania według PN-HD 60364-6:2016-07 (napięcie probiercze d.c. – najmniejsza dopuszczalna rezystancja izolacji):
SELV i PELV: 250 V – 0,5 MΩ
do 500 V, w tym FELV: 500 V – 1,0 MΩ
powyżej 500 V: 1000 V – 1,0 MΩ

Ocena jest pozytywna, jeżeli każda zmierzona wartość jest nie mniejsza od wymaganej rezystancji Rw. Zwrócono również uwagę na wyraźne różnice między wynikami poszczególnych obwodów, które mogą świadczyć o pogorszeniu stanu izolacji."""),
 ('Opis badania – samoczynne wyłączenie zasilania', 'SWZ – samoczynne wyłączenie zasilania', """Urządzenie ochronne powinno samoczynnie wyłączyć zasilanie obwodu w przypadku zwarcia między przewodem liniowym a częścią przewodzącą dostępną lub przewodem ochronnym, w czasie wystarczająco krótkim, aby nie wystąpiło niebezpieczeństwo porażenia. Pomiary impedancji pętli zwarcia wykonano w warunkach zbliżonych do warunków normalnej pracy instalacji.

W układzie TN samoczynne wyłączenie jest zapewnione, jeżeli spełniony jest warunek PN-HD 60364-4-41:2017-09: Zs · Ia ≤ U0, gdzie Zs – impedancja pętli zwarcia, Ia – prąd zapewniający zadziałanie urządzenia wyłączającego w wymaganym czasie, U0 – napięcie znamionowe względem ziemi. W protokole wartość dopuszczalną wyznaczono jako Zs = U0 / (Wk · Ia), a ocena jest pozytywna, jeżeli zmierzona impedancja Zsz nie jest większa od Zs.

Maksymalne czasy wyłączenia w obwodach odbiorczych układu TN (prąd przemienny):
50 V < U0 ≤ 120 V: 0,8 s
120 V < U0 ≤ 230 V: 0,4 s
230 V < U0 ≤ 400 V: 0,2 s
U0 > 400 V: 0,1 s
W obwodach rozdzielczych dopuszcza się czas wyłączenia nie dłuższy niż 5 s.

W układzie TT, przy zabezpieczeniu wyłącznikiem różnicowoprądowym, wymagany jest warunek RA · IΔn ≤ 50 V, gdzie RA – suma rezystancji uziomu i przewodu ochronnego części przewodzących dostępnych."""),
 ('Opis badania – wyłączniki różnicowoprądowe', 'RCD – wyłączniki różnicowoprądowe', """Sprawdzono działanie wyłączników różnicowoprądowych przyciskiem TEST oraz miernikiem, mierząc prąd zadziałania IA i czas zadziałania tA przy znamionowym prądzie różnicowym IΔn.

Ocena jest pozytywna, jeżeli prąd zadziałania mieści się w granicach 0,5 · IΔn ≤ IA ≤ IΔn, a czas zadziałania nie przekracza 300 ms (dla wyłączników selektywnych typu S – 500 ms)."""),
 ('Opis badania – ciągłość przewodów i uziemienia', 'Ciągłość przewodów ochronnych i uziemienia', """Ciągłość przewodów ochronnych oraz połączeń wyrównawczych głównych i dodatkowych sprawdzono miernikiem małych rezystancji (PN-EN 61557-4). Ocena jest pozytywna, jeżeli zmierzona rezystancja nie przekracza wartości dopuszczalnej.

Rezystancję uziemienia zmierzono miernikiem rezystancji uziemień (PN-EN 61557-5). Wynik przeliczono z uwzględnieniem współczynnika sezonowych zmian rezystywności gruntu kr: Ru = Ruz · kr. Ocena jest pozytywna, jeżeli Ru nie jest większa od wymaganej rezystancji Rw."""),
 ('Opis badania – instalacja piorunochronna', 'Instalacja piorunochronna', """Wykonano oględziny instalacji piorunochronnej w celu oceny jej stanu technicznego: sprawdzono zwody, przewody odprowadzające, połączenia i złącza kontrolne oraz stopień skorodowania elementów, zwłaszcza na poziomie gruntu.

Sprawdzono ciągłość połączeń, ze szczególnym uwzględnieniem części instalacji niewidocznych podczas oględzin. Zmierzono rezystancję uziemienia na złączach kontrolnych, a wynik przeliczono z uwzględnieniem współczynnika sezonowych zmian rezystywności gruntu kr: Ru = Ruz · kr. Ocena jest pozytywna, jeżeli zachowana jest ciągłość połączeń, a Ru nie jest większa od wymaganej rezystancji Rw.

Badanie wykonano z uwzględnieniem wymagań norm serii PN-EN 62305."""),
 ('Opis badania – oględziny', 'Oględziny', """Oględziny wykonano przed próbami i pomiarami, zgodnie z PN-HD 60364-6:2016-07. Sprawdzono w szczególności: sposób ochrony przed porażeniem prądem elektrycznym, dobór i oznaczenie przewodów (barwy żył N i PE), dobór zabezpieczeń do przekrojów przewodów, stan osprzętu, obudów i aparatury, oznaczenie obwodów w rozdzielnicach, obecność połączeń wyrównawczych oraz dostęp do urządzeń w celu obsługi i konserwacji."""),
]

KODY_OPISOW = {"RI – rezystancja izolacji": "RI", "SWZ – samoczynne wyłączenie zasilania": "SWZ",
               "RCD – wyłączniki różnicowoprądowe": "RCD", "Ciągłość przewodów ochronnych i uziemienia": "POCHR, UZIOM",
               "Instalacja piorunochronna": "ODGR", "Oględziny": "OGL"}
TYTUL_OGOLNY = "Akty prawne, normy i opisy badań"


def szablon_ogolny():
    """Akty i normy + opisy badań w sekcjach „### … [KOD]” – na wydruku tylko opisy pomiarów obecnych w protokole."""
    ogolne = next(t for tyt, r_, d_, t in NORMY_2026 if tyt == "Akty prawne i normy – ogólne")
    sekcje = ["### " + tyt + " [" + KODY_OPISOW[rodz] + "]\n" + opis for tyt, rodz, opis in OPISY_BADAN]
    return ogolne + "\n\nOPISY BADAŃ\n\n" + "\n\n".join(sekcje)


def szablony_pomiarow():
    """Jeden szablon na rodzaj pomiaru: opis badania + normy (z NORMY_2026 i OPISY_BADAN)."""
    nazwy = {"SWZ – samoczynne wyłączenie zasilania": "SWZ", "RI – rezystancja izolacji": "RI", "RCD – wyłączniki różnicowoprądowe": "RCD",
             "Ciągłość przewodów ochronnych i uziemienia": "Ciągłość przewodów i uziemienia", "Instalacja piorunochronna": "Instalacja piorunochronna",
             "Oględziny": "Oględziny"}
    normy = {r: t for tyt, r, d_, t in NORMY_2026 if r != "Ogólne (wszystkie pomiary)"}
    out = []
    for tyt, rodz, opis in OPISY_BADAN:
        out.append((f"{nazwy.get(rodz, rodz)} – opis badania i normy", rodz, opis + ("\n\nNORMY\n" + normy[rodz] if rodz in normy else "")))
    return out


NORMY_OGOLNE_2026_V2 = """AKTY PRAWNE
- Ustawa z dnia 7 lipca 1994 r. – Prawo budowlane (Dz. U. z 2026 r. poz. 524 z późn. zm.) – art. 62 (kontrole okresowe obiektów budowlanych)
- Ustawa z dnia 10 kwietnia 1997 r. – Prawo energetyczne (Dz. U. z 2026 r. poz. 43 z późn. zm.)
- Rozporządzenie Ministra Finansów i Gospodarki z dnia 20 listopada 2026 r. w sprawie warunków technicznych, jakim powinny odpowiadać budynki i ich usytuowanie, oraz warunków technicznych użytkowania budynków mieszkalnych (Dz. U. z 2026 r. poz. 1579)
- Rozporządzenie Ministra Klimatu i Środowiska z dnia 1 lipca 2022 r. w sprawie szczegółowych zasad stwierdzania posiadania kwalifikacji przez osoby zajmujące się eksploatacją urządzeń, instalacji i sieci (Dz. U. z 2022 r. poz. 1392)

NORMY – INSTALACJE ELEKTRYCZNE NISKIEGO NAPIĘCIA (PN-HD 60364)
- PN-HD 60364-1:2010 Część 1: Wymagania podstawowe, ustalanie ogólnych charakterystyk, definicje
- PN-HD 60364-4-41:2017-09 Część 4-41: Ochrona dla zapewnienia bezpieczeństwa – Ochrona przed porażeniem elektrycznym
- PN-HD 60364-4-42:2011 Część 4-42: Ochrona dla zapewnienia bezpieczeństwa – Ochrona przed skutkami oddziaływania cieplnego
- PN-HD 60364-4-43 Część 4-43: Ochrona dla zapewnienia bezpieczeństwa – Ochrona przed prądem przetężeniowym
- PN-HD 60364-4-442:2012 Część 4-442: Ochrona dla zapewnienia bezpieczeństwa – Ochrona instalacji niskiego napięcia przed przepięciami dorywczymi
- PN-HD 60364-4-443 Część 4-443: Ochrona dla zapewnienia bezpieczeństwa – Ochrona przed zaburzeniami napięciowymi i elektromagnetycznymi – Ochrona przed przepięciami atmosferycznymi lub łączeniowymi
- PN-HD 60364-5-51:2011 Część 5-51: Dobór i montaż wyposażenia elektrycznego – Postanowienia ogólne
- PN-HD 60364-5-52:2011 Część 5-52: Dobór i montaż wyposażenia elektrycznego – Oprzewodowanie
- PN-HD 60364-5-53 Część 5-53: Dobór i montaż wyposażenia elektrycznego – Aparatura rozdzielcza i sterownicza
- PN-HD 60364-5-54:2011 Część 5-54: Dobór i montaż wyposażenia elektrycznego – Układy uziemiające i przewody ochronne
- PN-HD 60364-5-56 Część 5-56: Dobór i montaż wyposażenia elektrycznego – Instalacje bezpieczeństwa
- PN-HD 60364-6:2016-07 Część 6: Sprawdzanie
- PN-HD 60364-7-701 Część 7-701: Wymagania dotyczące specjalnych instalacji lub lokalizacji – Pomieszczenia wyposażone w wannę lub prysznic

NORMY – PRZYRZĄDY POMIAROWE (PN-EN 61557)
- PN-EN 61557-1 Część 1: Wymagania ogólne
- PN-EN 61557-2 Część 2: Rezystancja izolacji
- PN-EN 61557-3 Część 3: Impedancja pętli zwarcia
- PN-EN 61557-4 Część 4: Rezystancja przewodów uziemiających, ochronnych i wyrównawczych
- PN-EN 61557-5 Część 5: Rezystancja uziemienia
- PN-EN 61557-6 Część 6: Skuteczność zabezpieczeń różnicowoprądowych (RCD) w sieciach TT, TN i IT
- PN-EN 61557-10 Część 10: Wielofunkcyjne urządzenia pomiarowe do sprawdzania, pomiarów lub monitorowania środków ochronnych

NORMY – APARATURA I OZNACZENIA
- PN-EN 61140 Ochrona przed porażeniem prądem elektrycznym – Wspólne aspekty instalacji i urządzeń
- PN-EN 60445:2010 Zasady podstawowe i bezpieczeństwa przy współdziałaniu człowieka z maszyną, znakowanie i identyfikacja – Identyfikacja zacisków urządzeń i zakończeń przewodów
- PN-HD 308 S2:2007 Identyfikacja żył w kablach i przewodach oraz w przewodach sznurowych
- PN-EN 60898-1 Wyłączniki do zabezpieczeń przetężeniowych instalacji domowych i podobnych
- PN-EN 60269-1 Bezpieczniki topikowe niskonapięciowe – Część 1: Wymagania ogólne
- PN-EN 61008-1 Wyłączniki różnicowoprądowe bez wbudowanego zabezpieczenia nadprądowego (RCCB)
- PN-EN 61009-1 Wyłączniki różnicowoprądowe z wbudowanym zabezpieczeniem nadprądowym (RCBO)

NORMY – OCHRONA ODGROMOWA
- PN-EN 62305-1:2011 Ochrona odgromowa – Część 1: Zasady ogólne
- PN-EN 62305-2:2012 Ochrona odgromowa – Część 2: Zarządzanie ryzykiem
- PN-EN 62305-3:2011 Ochrona odgromowa – Część 3: Uszkodzenia fizyczne obiektów i zagrożenie życia
- PN-EN 62305-4:2011 Ochrona odgromowa – Część 4: Urządzenia elektryczne i elektroniczne w obiektach
- PN-EN IEC 62305-1…4:2025 (nowe wydania – gdy instalacja była projektowana według nich)"""

NORMY_2026 = [
 ("Akty prawne i normy – ogólne", "Ogólne (wszystkie pomiary)", True, """AKTY PRAWNE
- Ustawa z dnia 7 lipca 1994 r. – Prawo budowlane (Dz. U. z 2026 r. poz. 524 z późn. zm.) – art. 62 (kontrole okresowe obiektów budowlanych)
- Ustawa z dnia 10 kwietnia 1997 r. – Prawo energetyczne (Dz. U. z 2026 r. poz. 43 z późn. zm.)
- Rozporządzenie Ministra Finansów i Gospodarki z dnia 20 listopada 2026 r. w sprawie warunków technicznych, jakim powinny odpowiadać budynki i ich usytuowanie, oraz warunków technicznych użytkowania budynków mieszkalnych (Dz. U. z 2026 r. poz. 1579)
- Rozporządzenie Ministra Klimatu i Środowiska z dnia 1 lipca 2022 r. w sprawie szczegółowych zasad stwierdzania posiadania kwalifikacji przez osoby zajmujące się eksploatacją urządzeń, instalacji i sieci (Dz. U. z 2022 r. poz. 1392)
- Rozporządzenie Ministra Energii z dnia 28 sierpnia 2019 r. w sprawie bezpieczeństwa i higieny pracy przy urządzeniach energetycznych (Dz. U. z 2021 r. poz. 1210)
- Rozporządzenie Ministra Pracy i Polityki Socjalnej z dnia 26 września 1997 r. w sprawie ogólnych przepisów bezpieczeństwa i higieny pracy (z późn. zm.)
- Rozporządzenie Ministra Pracy i Polityki Socjalnej z dnia 28 maja 1996 r. w sprawie rodzajów prac wymagających szczególnej sprawności psychofizycznej (Dz. U. z 1996 r. nr 62 poz. 287)
- Ustawa z dnia 11 maja 2001 r. – Prawo o miarach (z późn. zm.)
- Rozporządzenie Ministra Klimatu i Środowiska z dnia 24 lipca 2023 r. w sprawie warunków technicznych, jakim powinny odpowiadać bazy i stacje paliw płynnych, bazy i stacje gazu płynnego, rurociągi przesyłowe dalekosiężne służące do transportu ropy naftowej i produktów naftowych i ich usytuowanie (Dz. U. z 2023 r. poz. 1707) – dotyczy stacji paliw

NORMY – INSTALACJE ELEKTRYCZNE NISKIEGO NAPIĘCIA (PN-HD 60364)
- PN-HD 60364-1:2010 Część 1: Wymagania podstawowe, ustalanie ogólnych charakterystyk, definicje
- PN-HD 60364-4-41:2017-09 Część 4-41: Ochrona dla zapewnienia bezpieczeństwa – Ochrona przed porażeniem elektrycznym
- PN-HD 60364-4-42:2011 Część 4-42: Ochrona dla zapewnienia bezpieczeństwa – Ochrona przed skutkami oddziaływania cieplnego
- PN-HD 60364-4-43 Część 4-43: Ochrona dla zapewnienia bezpieczeństwa – Ochrona przed prądem przetężeniowym
- PN-HD 60364-4-442:2012 Część 4-442: Ochrona dla zapewnienia bezpieczeństwa – Ochrona instalacji niskiego napięcia przed przepięciami dorywczymi
- PN-HD 60364-4-443 Część 4-443: Ochrona dla zapewnienia bezpieczeństwa – Ochrona przed zaburzeniami napięciowymi i elektromagnetycznymi – Ochrona przed przepięciami atmosferycznymi lub łączeniowymi
- PN-HD 60364-5-51:2011 Część 5-51: Dobór i montaż wyposażenia elektrycznego – Postanowienia ogólne
- PN-HD 60364-5-52:2011 Część 5-52: Dobór i montaż wyposażenia elektrycznego – Oprzewodowanie
- PN-HD 60364-5-53 Część 5-53: Dobór i montaż wyposażenia elektrycznego – Aparatura rozdzielcza i sterownicza
- PN-HD 60364-5-54:2011 Część 5-54: Dobór i montaż wyposażenia elektrycznego – Układy uziemiające i przewody ochronne
- PN-HD 60364-5-56 Część 5-56: Dobór i montaż wyposażenia elektrycznego – Instalacje bezpieczeństwa
- PN-HD 60364-6:2016-07 Część 6: Sprawdzanie
- PN-HD 60364-7-701 Część 7-701: Wymagania dotyczące specjalnych instalacji lub lokalizacji – Pomieszczenia wyposażone w wannę lub prysznic

NORMY – PRZYRZĄDY POMIAROWE (PN-EN 61557)
- PN-EN 61557-1 Część 1: Wymagania ogólne
- PN-EN 61557-2 Część 2: Rezystancja izolacji
- PN-EN 61557-3 Część 3: Impedancja pętli zwarcia
- PN-EN 61557-4 Część 4: Rezystancja przewodów uziemiających, ochronnych i wyrównawczych
- PN-EN 61557-5 Część 5: Rezystancja uziemienia
- PN-EN 61557-6 Część 6: Skuteczność zabezpieczeń różnicowoprądowych (RCD) w sieciach TT, TN i IT
- PN-EN 61557-10 Część 10: Wielofunkcyjne urządzenia pomiarowe do sprawdzania, pomiarów lub monitorowania środków ochronnych

NORMY – APARATURA I OZNACZENIA
- PN-IEC 60050-195:2001 Międzynarodowy słownik terminologiczny elektryki – Uziemienia i ochrona przeciwporażeniowa
- PN-IEC 60050-826:2007 Międzynarodowy słownik terminologiczny elektryki – Instalacje elektryczne
- PN-EN 61140:2016-07 Ochrona przed porażeniem prądem elektrycznym – Wspólne aspekty instalacji i urządzeń
- PN-EN 60038:2012 Napięcia znormalizowane CENELEC
- PN-EN 60445:2022-04 Zasady podstawowe i bezpieczeństwa przy współdziałaniu człowieka z maszyną, oznaczanie i identyfikacja – Identyfikacja zacisków urządzeń i zakończeń przewodów
- PN-EN 60529 Stopnie ochrony zapewniane przez obudowy (Kod IP)
- PN-EN 60073 Zasady podstawowe i bezpieczeństwa przy współdziałaniu człowieka z maszyną, oznaczanie i identyfikacja – Zasady kodowania wskaźników i elementów manipulacyjnych
- PN-EN 61558-2 Bezpieczeństwo transformatorów, dławików, zasilaczy (norma wieloarkuszowa)
- PN-HD 308 S2:2007 Identyfikacja żył w kablach i przewodach oraz w przewodach sznurowych
- PN-EN 60898-1 Wyłączniki do zabezpieczeń przetężeniowych instalacji domowych i podobnych
- PN-EN 60269-1 Bezpieczniki topikowe niskonapięciowe – Część 1: Wymagania ogólne
- PN-EN 61008-1 Wyłączniki różnicowoprądowe bez wbudowanego zabezpieczenia nadprądowego (RCCB)
- PN-EN 61009-1 Wyłączniki różnicowoprądowe z wbudowanym zabezpieczeniem nadprądowym (RCBO)

NORMY – BADANIA, NARZĘDZIA, OŚWIETLENIE
- PN-E-04700:1998/Az1:2000 Urządzenia i układy elektryczne w obiektach elektroenergetycznych – Wytyczne przeprowadzania pomontażowych badań odbiorczych
- PN-EN 62841-1:2015-11 Narzędzia ręczne o napędzie elektrycznym – Bezpieczeństwo użytkowania – Część 1: Wymagania ogólne
- PN-88/E-08400-10 Narzędzia ręczne o napędzie elektrycznym – Badania kontrolne w czasie eksploatacji
- PN-EN 12464-1:2022-01 Światło i oświetlenie – Oświetlenie miejsc pracy – Część 1: Miejsca pracy we wnętrzach
- PN-EN 1838:2013-11 Zastosowanie oświetlenia – Oświetlenie awaryjne

NORMY – OCHRONA ODGROMOWA
- PN-EN 62305-1:2011 Ochrona odgromowa – Część 1: Zasady ogólne
- PN-EN 62305-2:2012 Ochrona odgromowa – Część 2: Zarządzanie ryzykiem
- PN-EN 62305-3:2011 Ochrona odgromowa – Część 3: Uszkodzenia fizyczne obiektów i zagrożenie życia
- PN-EN 62305-4:2011 Ochrona odgromowa – Część 4: Urządzenia elektryczne i elektroniczne w obiektach
- PN-EN IEC 62305-1…4:2025 (nowe wydania – gdy instalacja była projektowana według nich)"""),
 ("Normy – SWZ (samoczynne wyłączenie zasilania)", "SWZ – samoczynne wyłączenie zasilania", False, """- PN-HD 60364-4-41:2017-09 Instalacje elektryczne niskiego napięcia – Część 4-41: Ochrona dla zapewnienia bezpieczeństwa – Ochrona przed porażeniem elektrycznym
- PN-HD 60364-6:2016-07 Instalacje elektryczne niskiego napięcia – Część 6: Sprawdzanie (pomiar impedancji pętli zwarcia)
- PN-EN 61557-3 … Część 3: Impedancja pętli zwarcia
- PN-EN 60898-1 Sprzęt elektroinstalacyjny – Wyłączniki do zabezpieczeń przetężeniowych instalacji domowych i podobnych
- PN-EN 60269-1 Bezpieczniki topikowe niskonapięciowe – Część 1: Wymagania ogólne"""),
 ("Normy – RI (rezystancja izolacji)", "RI – rezystancja izolacji", False, """- PN-HD 60364-6:2016-07 Instalacje elektryczne niskiego napięcia – Część 6: Sprawdzanie (rezystancja izolacji instalacji elektrycznej)
- PN-HD 60364-4-41:2017-09 Instalacje elektryczne niskiego napięcia – Część 4-41: Ochrona dla zapewnienia bezpieczeństwa – Ochrona przed porażeniem elektrycznym
- PN-EN 61557-2 … Część 2: Rezystancja izolacji"""),
 ("Normy – RCD (wyłączniki różnicowoprądowe)", "RCD – wyłączniki różnicowoprądowe", False, """- PN-HD 60364-4-41:2017-09 Instalacje elektryczne niskiego napięcia – Część 4-41: Ochrona dla zapewnienia bezpieczeństwa – Ochrona przed porażeniem elektrycznym
- PN-HD 60364-6:2016-07 Instalacje elektryczne niskiego napięcia – Część 6: Sprawdzanie (sprawdzanie skuteczności wyłączników RCD)
- PN-EN 61557-6 … Część 6: Skuteczność zabezpieczeń różnicowoprądowych (RCD) w sieciach TT, TN i IT
- PN-EN 61008-1 Wyłączniki różnicowoprądowe bez wbudowanego zabezpieczenia nadprądowego (RCCB)
- PN-EN 61009-1 Wyłączniki różnicowoprądowe z wbudowanym zabezpieczeniem nadprądowym (RCBO)"""),
 ("Normy – ciągłość przewodów ochronnych i uziemienia", "Ciągłość przewodów ochronnych i uziemienia", False, """- PN-HD 60364-5-54:2011 Instalacje elektryczne niskiego napięcia – Część 5-54: Dobór i montaż wyposażenia elektrycznego – Układy uziemiające i przewody ochronne
- PN-HD 60364-6:2016-07 Instalacje elektryczne niskiego napięcia – Część 6: Sprawdzanie (ciągłość przewodów, rezystancja uziemienia)
- PN-EN 61557-4 … Część 4: Rezystancja przewodów uziemiających, ochronnych i wyrównawczych
- PN-EN 61557-5 … Część 5: Rezystancja uziemienia"""),
 ("Normy – instalacja piorunochronna", "Instalacja piorunochronna", False, """- PN-EN 62305-1:2011 Ochrona odgromowa – Część 1: Zasady ogólne
- PN-EN 62305-2:2012 Ochrona odgromowa – Część 2: Zarządzanie ryzykiem
- PN-EN 62305-3:2011 Ochrona odgromowa – Część 3: Uszkodzenia fizyczne obiektów i zagrożenie życia
- PN-EN 62305-4:2011 Ochrona odgromowa – Część 4: Urządzenia elektryczne i elektroniczne w obiektach
- (nowe wydania PN-EN IEC 62305-1…4:2025 – gdy instalacja była projektowana według nich)
- PN-EN 61557-5 … Część 5: Rezystancja uziemienia"""),
 ("Normy – oględziny", "Oględziny", False, """- PN-HD 60364-6:2016-07 Instalacje elektryczne niskiego napięcia – Część 6: Sprawdzanie (oględziny)
- PN-HD 60364-4-41:2017-09 Instalacje elektryczne niskiego napięcia – Część 4-41: Ochrona przed porażeniem elektrycznym
- PN-HD 60364-5-51:2011 Instalacje elektryczne w obiektach budowlanych – Część 5-51: Dobór i montaż wyposażenia elektrycznego – Postanowienia ogólne"""),
]


class Baza:
    def __init__(self, sciezka):
        self.sciezka = sciezka
        nowa = not os.path.exists(sciezka)
        self.c = sqlite3.connect(sciezka)
        self.c.row_factory = sqlite3.Row
        self.c.executescript(SCHEMAT)
        if nowa or not self.q1("SELECT 1 FROM rodzaje LIMIT 1"):
            self.dane_startowe()
        self.migracja()
        self.c.commit()

    def kolumny(self, tab):
        return [r["name"] for r in self.q(f"PRAGMA table_info({tab})")]

    def migracja(self):
        c = self.c
        if "typy" not in self.kolumny("obwody"):
            c.execute("ALTER TABLE obwody ADD COLUMN typy TEXT")
        if "domyslny" not in self.kolumny("wykonawcy"):
            c.execute("ALTER TABLE wykonawcy ADD COLUMN domyslny INTEGER DEFAULT 0")
        if "pieczatka" not in self.kolumny("wykonawcy"):
            c.execute("ALTER TABLE wykonawcy ADD COLUMN pieczatka BLOB")
        if "opcje_druku" not in self.kolumny("protokoly"):
            c.execute("ALTER TABLE protokoly ADD COLUMN opcje_druku TEXT")
        if "wydrukowano" not in self.kolumny("protokoly"):
            c.execute("ALTER TABLE protokoly ADD COLUMN wydrukowano TEXT")  # „2026-12-21 16:05|druk” albo „…|PDF”
        c.execute("CREATE TABLE IF NOT EXISTS wyk_mierniki(wyk_id INTEGER, miernik_id INTEGER)")
        c.execute("CREATE TABLE IF NOT EXISTS ceny_grup(grupa TEXT PRIMARY KEY, cena REAL)")
        c.execute("CREATE TABLE IF NOT EXISTS wzory(id INTEGER PRIMARY KEY, nazwa TEXT, tresc TEXT)")
        if not self.q1("SELECT 1 FROM meta WHERE klucz='zest_odgr'"):
            if not self.q1("SELECT 1 FROM zest_pozycje WHERE tryb='Pomiary ODGR (każdy obwód)'"):
                c.execute("UPDATE zest_pozycje SET poz=poz+1 WHERE poz>=1")
                c.execute("INSERT INTO zest_pozycje(nazwa,tryb,ilosc,cena,poz) VALUES(?,?,0,0,1)",
                          ("Pomiary instalacji odgromowej – złącza kontrolne", "Pomiary ODGR (każdy obwód)"))
            c.execute("INSERT INTO meta VALUES('zest_odgr','1')")
        c.execute("CREATE TABLE IF NOT EXISTS uwagi_obwodow(id INTEGER PRIMARY KEY, tekst TEXT)")
        if not self.q1("SELECT 1 FROM uwagi_obwodow LIMIT 1"):
            for _uw in (
                "Podłączyć uziemienie w gnieździe",
                "Brak przewodu ochronnego PE",
                "Zbyt wysoka impedancja pętli zwarcia – sprawdzić połączenia",
                "Uszkodzona izolacja przewodu",
                "Brak ciągłości przewodu ochronnego PE",
                "Wyłącznik różnicowoprądowy nie wyzwala w wymaganym czasie",
                "Nieczytelny lub brak opisu obwodów w rozdzielnicy",
            ):
                c.execute("INSERT INTO uwagi_obwodow(tekst) VALUES(?)", (_uw,))
        for r in self.q("SELECT id, nazwa FROM obwody WHERE typy IS NULL"):
            c.execute("UPDATE obwody SET typy=? WHERE id=?", (domyslne_typy_obwodu(r["nazwa"]), r["id"]))
        for n, t in OBWODY_START:
            if not self.q1("SELECT 1 FROM obwody WHERE nazwa=?", (n,)):
                c.execute("INSERT INTO obwody(nazwa, typy) VALUES(?,?)", (n, t))
        for seria, prod, chary in KATALOG_NADPR:
            for ch in chary:
                nazwa = f"{seria} {ch}"
                if not self.q1("SELECT 1 FROM zabezpieczenia WHERE nazwa=? OR nazwa=?", (nazwa, seria + ch)):
                    zid = c.execute("INSERT INTO zabezpieczenia(rodzaj,nazwa,producent,charakterystyka) VALUES('N',?,?,?)",
                                    (nazwa, prod, ch)).lastrowid
                    self.ustaw_charakterystyke(zid, ch, commit=False)
        for tab in ("szablony", "prot_dokumenty"):
            if "typy" not in self.kolumny(tab):
                c.execute(f"ALTER TABLE {tab} ADD COLUMN typy TEXT")
        if "domyslny" not in self.kolumny("szablony"):
            c.execute("ALTER TABLE szablony ADD COLUMN domyslny INTEGER DEFAULT 0")
        if not self.q1("SELECT 1 FROM meta WHERE klucz='normy_2026'"):
            # stary, ogólny szablon zostaje (jeśli go zmieniałeś) – ale nie jest już domyślny
            for tyt, rodz, dom, tresc in NORMY_2026:
                if not self.q1("SELECT 1 FROM szablony WHERE tytul=?", (tyt,)):
                    c.execute("INSERT INTO szablony(tytul,tresc,typy,domyslny) VALUES(?,?,?,?)", (tyt, tresc, rodz, 1 if dom else 0))
            # stary ogólny szablon (z nieaktualnymi warunkami technicznymi z 2002 r.) – usuwany, jeśli nie był zmieniany
            c.execute("DELETE FROM szablony WHERE tytul='Akty prawne i dokumenty normalizacyjne' AND tresc=?", (AKTY,))
            c.execute("INSERT INTO meta VALUES('normy_2026','1')")
        if not self.q1("SELECT 1 FROM meta WHERE klucz='normy_ogolne_v2'"):
            # pełna lista ogólnych aktów i norm – podmień, jeśli szablon nie był zmieniany; inaczej dodaj obok
            pelna = next(t for tyt, r_, d_, t in NORMY_2026 if tyt == "Akty prawne i normy – ogólne")
            r = self.q1("SELECT id, tresc FROM szablony WHERE tytul='Akty prawne i normy – ogólne'")
            if r and (r["tresc"] or "").strip() == NORMY_OGOLNE_2026_V1.strip():
                c.execute("UPDATE szablony SET tresc=? WHERE id=?", (pelna, r["id"]))
            elif r and (r["tresc"] or "").strip() == pelna.strip():
                pass  # nowa baza – szablon już jest pełny
            elif not self.q1("SELECT 1 FROM szablony WHERE tytul='Akty prawne i normy – pełna lista'"):
                c.execute("INSERT INTO szablony(tytul,tresc,typy,domyslny) VALUES(?,?,?,0)",
                          ("Akty prawne i normy – pełna lista", pelna, "Ogólne (wszystkie pomiary)"))
            c.execute("INSERT INTO meta VALUES('normy_ogolne_v2','1')")
        if not self.q1("SELECT 1 FROM meta WHERE klucz='normy_ogolne_v3'"):
            pelna = next(t for tyt, r_, d_, t in NORMY_2026 if tyt == "Akty prawne i normy – ogólne")
            zmieniono = False
            for tyt in ("Akty prawne i normy – ogólne", "Akty prawne i normy – pełna lista"):
                r = self.q1("SELECT id, tresc FROM szablony WHERE tytul=?", (tyt,))
                if r and (r["tresc"] or "").strip() == NORMY_OGOLNE_2026_V2.strip():
                    c.execute("UPDATE szablony SET tresc=? WHERE id=?", (pelna, r["id"])); zmieniono = True
                elif r and (r["tresc"] or "").strip() == pelna.strip():
                    zmieniono = True
            if not zmieniono and not self.q1("SELECT 1 FROM szablony WHERE tytul='Akty prawne i normy – pełna lista'"):
                c.execute("INSERT INTO szablony(tytul,tresc,typy,domyslny) VALUES(?,?,?,0)",
                          ("Akty prawne i normy – pełna lista", pelna, "Ogólne (wszystkie pomiary)"))
            # opisy badań – domyślne, bo drukują się tylko przy pomiarach, których dotyczą
            for tyt, rodz, tresc in OPISY_BADAN:
                if not self.q1("SELECT 1 FROM szablony WHERE tytul=?", (tyt,)):
                    c.execute("INSERT INTO szablony(tytul,tresc,typy,domyslny) VALUES(?,?,?,1)", (tyt, tresc, rodz))
            c.execute("INSERT INTO meta VALUES('normy_ogolne_v3','1')")
        if not self.q1("SELECT 1 FROM meta WHERE klucz='szablony_v4'"):
            # opis badania i normy danego pomiaru w jednym szablonie
            stare = {}
            for tyt, rodz, d_, tresc in NORMY_2026:
                if rodz != "Ogólne (wszystkie pomiary)":
                    stare[tyt] = tresc
            for tyt, rodz, tresc in OPISY_BADAN:
                stare[tyt] = tresc
            nowe_po_rodz = {r: (t, tr) for t, r, tr in szablony_pomiarow()}
            for tyt, rodz, tresc in szablony_pomiarow():
                if not self.q1("SELECT 1 FROM szablony WHERE tytul=?", (tyt,)):
                    c.execute("INSERT INTO szablony(tytul,tresc,typy,domyslny) VALUES(?,?,?,1)", (tyt, tresc, rodz))
            for tyt, tresc in stare.items():
                r = self.q1("SELECT id, tresc FROM szablony WHERE tytul=?", (tyt,))
                if r and (r["tresc"] or "").strip() == tresc.strip():
                    c.execute("DELETE FROM szablony WHERE id=?", (r["id"],))
                elif r:
                    c.execute("UPDATE szablony SET domyslny=0 WHERE id=?", (r["id"],))  # zmieniony – zostaje, ale nie domyślny
            # w protokołach: niezmieniony „Opis badania – X” → „X – opis badania i normy”, niezmienione „Normy – X” usuń
            for d in self.q("SELECT id, tytul, tresc, typy FROM prot_dokumenty"):
                if d["tytul"] in stare and (d["tresc"] or "").strip() == stare[d["tytul"]].strip():
                    if d["tytul"].startswith("Opis badania") and d["typy"] in nowe_po_rodz:
                        t, tr = nowe_po_rodz[d["typy"]]
                        c.execute("UPDATE prot_dokumenty SET tytul=?, tresc=? WHERE id=?", (t, tr, d["id"]))
                    else:
                        c.execute("DELETE FROM prot_dokumenty WHERE id=?", (d["id"],))
            c.execute("INSERT INTO meta VALUES('szablony_v4','1')")
        if not self.q1("SELECT 1 FROM meta WHERE klucz='szablony_v5'"):
            # jeden dokument: akty, normy i opisy badań (opisy drukują się tylko przy pomiarach z protokołu)
            ogolne = next(t for tyt, r_, d_, t in NORMY_2026 if tyt == "Akty prawne i normy – ogólne")
            stare = {"Akty prawne i normy – ogólne": ogolne}
            stare.update({t: tr for t, r_, tr in szablony_pomiarow()})
            nowy = szablon_ogolny()
            if not self.q1("SELECT 1 FROM szablony WHERE tytul=?", (TYTUL_OGOLNY,)):
                c.execute("INSERT INTO szablony(tytul,tresc,typy,domyslny) VALUES(?,?,?,1)", (TYTUL_OGOLNY, nowy, "Ogólne (wszystkie pomiary)"))
            for tyt, tresc in stare.items():
                r = self.q1("SELECT id, tresc FROM szablony WHERE tytul=?", (tyt,))
                if r and (r["tresc"] or "").strip() == tresc.strip():
                    c.execute("DELETE FROM szablony WHERE id=?", (r["id"],))
                elif r:
                    c.execute("UPDATE szablony SET domyslny=0 WHERE id=?", (r["id"],))
            for pid in [x["prot_id"] for x in self.q("SELECT DISTINCT prot_id FROM prot_dokumenty")]:
                docs = self.q("SELECT id, tytul, tresc FROM prot_dokumenty WHERE prot_id=? ORDER BY poz", (pid,))
                bez_zmian = [d for d in docs if d["tytul"] in stare and (d["tresc"] or "").strip() == stare[d["tytul"]].strip()]
                if not bez_zmian:
                    continue
                pierwszy = bez_zmian[0]
                c.execute("UPDATE prot_dokumenty SET tytul=?, tresc=?, typy=? WHERE id=?",
                          (TYTUL_OGOLNY, nowy, "Ogólne (wszystkie pomiary)", pierwszy["id"]))
                for d in bez_zmian[1:]:
                    c.execute("DELETE FROM prot_dokumenty WHERE id=?", (d["id"],))
            c.execute("INSERT INTO meta VALUES('szablony_v5','1')")
        self.synchronizuj_szablony()
        if not self.q1("SELECT 1 FROM meta WHERE klucz='nazwy_v3'"):
            # ujednolicenie nazw: "S301B", "S201-B" -> "S301 B", "S201 B"; F&F po Legrandzie
            for z in self.q("SELECT id, nazwa FROM zabezpieczenia WHERE rodzaj='N'"):
                n = z["nazwa"] or ""
                m = re.match(r"^(.*?\S)(?:-| )?\(F&F\) ([A-Z])$", n)
                if m:
                    nowa = f"{m.group(1)}-FF {m.group(2)}"
                else:
                    m = re.match(r"^(.*?[0-9A-Za-z])-?([ABCDKZ])$", n)
                    nowa = f"{m.group(1)} {m.group(2)}" if m and not n.endswith(" " + m.group(2)) else n
                if nowa != n:
                    if self.q1("SELECT 1 FROM zabezpieczenia WHERE nazwa=? AND id<>?", (nowa, z["id"])):
                        c.execute("DELETE FROM zab_ia WHERE zab_id=?", (z["id"],)); c.execute("DELETE FROM zabezpieczenia WHERE id=?", (z["id"],))
                    else:
                        c.execute("UPDATE zabezpieczenia SET nazwa=? WHERE id=?", (nowa, z["id"]))
            c.execute("INSERT INTO meta VALUES('nazwy_v3','1')")
        # wkładki topikowe z gotową tabelą Ia (In: {ta: Ia}); wartości przepisane z kartoteki PROTON+
        for nazwa, prod, tab in WKLADKI:
            r = self.q1("SELECT id FROM zabezpieczenia WHERE nazwa=?", (nazwa,))
            zid = r["id"] if r else c.execute("INSERT INTO zabezpieczenia(rodzaj,nazwa,producent,charakterystyka) VALUES('N',?,?,'gG')",
                                              (nazwa, prod)).lastrowid
            for i_n, wart in tab.items():
                for ta, ia in wart.items():
                    if not self.q1("SELECT 1 FROM zab_ia WHERE zab_id=? AND i_n=? AND ta=?", (zid, i_n, ta)):
                        c.execute("INSERT INTO zab_ia VALUES(?,?,?,?)", (zid, i_n, ta, ia))
        if not self.q1("SELECT 1 FROM meta WHERE klucz='ia_v2'"):
            # uzupełnij tabele Ia o nowe prądy In (1–4 A) dla zabezpieczeń z charakterystyką
            for z in self.q("SELECT id, charakterystyka FROM zabezpieczenia WHERE rodzaj='N'"):
                mn = KROTNOSC.get(z["charakterystyka"] or "")
                if mn:
                    for i_n in IN_LISTA:
                        if not self.q1("SELECT 1 FROM zab_ia WHERE zab_id=? AND i_n=?", (z["id"], i_n)):
                            for ta in TA_LISTA:
                                c.execute("INSERT INTO zab_ia VALUES(?,?,?,?)", (z["id"], i_n, ta, mn * i_n))
            c.execute("INSERT INTO meta VALUES('ia_v2','1')")
        for nazwa, prod in KATALOG_RCD:
            if not self.q1("SELECT 1 FROM zabezpieczenia WHERE nazwa=?", (nazwa,)):
                c.execute("INSERT INTO zabezpieczenia(rodzaj,nazwa,producent) VALUES('R',?,?)", (nazwa, prod))
        if not self.q1("SELECT 1 FROM meta WHERE klucz='domyslny_wyk'"):
            c.execute("INSERT INTO meta VALUES('domyslny_wyk','1')")
            r = self.q1("SELECT id FROM wykonawcy WHERE nazwisko='Grzegorz Warecki'")
            if r and not self.q1("SELECT 1 FROM wykonawcy WHERE domyslny=1"):
                c.execute("UPDATE wykonawcy SET domyslny=1 WHERE id=?", (r["id"],))
                if not self.q1("SELECT 1 FROM wyk_mierniki WHERE wyk_id=?", (r["id"],)):
                    for m in self.q("SELECT id FROM mierniki"):
                        c.execute("INSERT INTO wyk_mierniki VALUES(?,?)", (r["id"], m["id"]))

    def synchronizuj_szablony(self):
        """Przy każdym uruchomieniu: wbudowane akty, normy i opisy w najnowszej wersji programu.
        Podmienia tylko szablony, których nie zmieniałeś ręcznie (porównuje z tym, co program sam wpisał ostatnio).
        Gotowych protokołów nie rusza – mają normy z dnia pomiaru."""
        import hashlib
        h = lambda t: hashlib.sha1((t or "").strip().encode("utf-8")).hexdigest()
        c = self.c
        wbudowane = [(TYTUL_OGOLNY, "Ogólne (wszystkie pomiary)", szablon_ogolny())]
        for tyt, rodz, tresc in wbudowane:
            klucz = "szablon_" + tyt
            zap = self.q1("SELECT wartosc FROM meta WHERE klucz=?", (klucz,))
            zap = zap["wartosc"] if zap else None
            r = self.q1("SELECT id, tresc FROM szablony WHERE tytul=?", (tyt,))
            if r is None:
                if zap is None:  # nigdy nie było – dodaj; jeśli sam usunąłeś, nie wraca
                    c.execute("INSERT INTO szablony(tytul,tresc,typy,domyslny) VALUES(?,?,?,1)", (tyt, tresc, rodz))
                    c.execute("INSERT OR REPLACE INTO meta VALUES(?,?)", (klucz, h(tresc)))
                continue
            teraz = h(r["tresc"])
            if zap is None:
                if teraz == h(tresc):
                    c.execute("INSERT OR REPLACE INTO meta VALUES(?,?)", (klucz, teraz))
                continue  # inna treść bez zapisu – traktuj jako Twoją wersję
            if teraz == zap and h(tresc) != zap:
                c.execute("UPDATE szablony SET tresc=?, typy=? WHERE id=?", (tresc, rodz, r["id"]))
                c.execute("INSERT OR REPLACE INTO meta VALUES(?,?)", (klucz, h(tresc)))

    def q(self, sql, a=()):
        return self.c.execute(sql, a).fetchall()

    def q1(self, sql, a=()):
        return self.c.execute(sql, a).fetchone()

    def x(self, sql, a=()):
        cur = self.c.execute(sql, a)
        self.c.commit()
        return cur.lastrowid

    def dane_startowe(self):
        for r in ["z badań okresowych", "z badań odbiorczych", "z badań po remoncie"]:
            self.c.execute("INSERT INTO rodzaje(nazwa) VALUES(?)", (r,))
        for o in ["Łazienka", "Kuchnia", "Pokój 1", "Pokój 2", "Pokój 3", "Przedpokój", "Pomieszczenie gospodarcze",
                  "Oświetlenie", "Oświetlenie zewnętrzne", "Gniazda", "Gniazdo 01", "Gniazdo 02", "Gniazdo 03",
                  "Gniazdo 04", "Piwnica oświetlenie", "Strych oświetlenie", "Złącze kontrolne 01", "Złącze kontrolne 02"]:
            self.c.execute("INSERT INTO obwody(nazwa) VALUES(?)", (o,))
        for t in ["W myśl obowiązujących przepisów badana instalacja nadaje się do eksploatacji.",
                  "W myśl obowiązujących przepisów badana instalacja nadaje się do eksploatacji po usunięciu usterek.",
                  "W myśl obowiązujących przepisów badana instalacja nadaje się do eksploatacji po usunięciu usterek. "
                  "Jednocześnie zaznacza się, że pomiarów dokonano w miejscach wskazanych przez lokatora.",
                  "Badana instalacja nie nadaje się do eksploatacji.",
                  "Instalacja aluminiowa. Zalecana wymiana.",
                  "Instalacja aluminiowa przegrzana. Zalecona wymiana."]:
            self.c.execute("INSERT INTO orzeczenia(tekst) VALUES(?)", (t,))
        for n in ["Grzegorz Warecki", "Waldemar Kawaler", "Kamil Roszak"]:
            self.c.execute("INSERT INTO wykonawcy(nazwisko) VALUES(?)", (n,))
        for t, n, s in [("Miernik impedancji pętli zwarcia", "Sonel MZC-304", "E11310"),
                        ("Miernik rezystancji izolacji", "Sonel MIC-5000", "461130"),
                        ("Miernik wielofunkcyjny", "Sonel MPI-525", "A93475"),
                        ("Miernik rezystancji uziemienia", "Sonel MRU-10", "E60917")]:
            self.c.execute("INSERT INTO mierniki(typ,nazwa,numer) VALUES(?,?,?)", (t, n, s))
        for n, p, ch in [("S301B", "Legrand", "B"), ("S301C", "Legrand", "C"), ("S201-B", "ABB", "B"),
                         ("S201-C", "ABB", "C"), ("S202-B", "ABB", "B"), ("S202-C", "ABB", "C"), ("S203-B", "ABB", "B"),
                         ("S203-C", "ABB", "C"), ("S203M-B", "ABB", "B"), ("5SL-B", "Siemens", "B"),
                         ("5SL-C", "Siemens", "C"), ("BM6-B", "Schrack", "B"), ("BM6-C", "Schrack", "C")]:
            zid = self.c.execute("INSERT INTO zabezpieczenia(rodzaj,nazwa,producent,charakterystyka) VALUES('N',?,?,?)",
                                 (n, p, ch)).lastrowid
            self.ustaw_charakterystyke(zid, ch, commit=False)
        for n, p in [("P304 40-30-AC", "Legrand"), ("F202 AC-25/0,03", "ABB"), ("BOFI-A", "Schrack")]:
            self.c.execute("INSERT INTO zabezpieczenia(rodzaj,nazwa,producent) VALUES('R',?,?)", (n, p))
        self.c.execute("INSERT INTO szablony(tytul,tresc) VALUES(?,?)", ("Akty prawne i dokumenty normalizacyjne", AKTY))
        for i, (n, t, il, c) in enumerate([("Pomiary instalacji elektrycznej – pomieszczenia", "Pomieszczenia (każde raz)", 0, 0),
                                           ("Koszt dojazdu", "Ilość ręczna", 1, 0),
                                           ("Opracowanie wyników", "Ilość ręczna", 1, 0)]):
            self.c.execute("INSERT INTO zest_pozycje(nazwa,tryb,ilosc,cena,poz) VALUES(?,?,?,?,?)", (n, t, il, c, i))

    def ustaw_charakterystyke(self, zid, ch, commit=True):
        mn = KROTNOSC.get(ch)
        if not mn:
            return
        self.c.execute("DELETE FROM zab_ia WHERE zab_id=?", (zid,))
        for i_n in IN_LISTA:
            for ta in TA_LISTA:
                self.c.execute("INSERT INTO zab_ia VALUES(?,?,?,?)", (zid, i_n, ta, mn * i_n))
        if commit:
            self.c.commit()

    def ia(self, zab_nazwa, i_n, ta):
        r = self.q1("""SELECT ia FROM zab_ia z JOIN zabezpieczenia b ON b.id=z.zab_id
                       WHERE b.nazwa=? AND z.i_n=? AND z.ta=?""", (zab_nazwa, i_n, ta))
        return r["ia"] if r else None

    def nastepny_numer(self, rok):
        r = self.q1("SELECT MAX(nr) m FROM protokoly WHERE rok=?", (rok,))
        return (r["m"] or 0) + 1


IN_LISTA = [1, 2, 3, 4, 6, 8, 10, 13, 16, 20, 25, 32, 35, 40, 50, 63, 80, 100, 125, 160, 200, 250]
# wkładki topikowe: nazwa, producent, {In: {ta: Ia}}
WKLADKI = [
    ("BiWTS", "", {2: {0.2: 11.3, 0.4: 9.3, 5: 5.59}, 4: {0.2: 24.38, 0.4: 19.5, 5: 12}, 6: {0.2: 42.5, 0.4: 34.3, 5: 18.3},
                   10: {0.2: 51.8, 0.4: 43.7, 5: 28.1}, 16: {0.2: 86.9, 0.4: 72.2, 5: 45.4}, 20: {0.2: 113.9, 0.4: 95.3, 5: 60},
                   25: {0.2: 152.6, 0.4: 124.1, 5: 73.6}, 35: {0.2: 233.5, 0.4: 187.8, 5: 106.2},
                   50: {0.2: 350.3, 0.4: 275.3, 5: 149.7}, 63: {0.2: 501, 0.4: 407.1, 5: 217.2}}),
    ("BiWTZ", "", {6: {0.2: 37.2, 0.4: 32, 5: 20.9}, 10: {0.2: 66.4, 0.4: 57.3, 5: 38}, 16: {0.2: 126.8, 0.4: 102.8, 5: 59.5},
                   20: {0.2: 166.4, 0.4: 134, 5: 80.8}, 25: {0.2: 222.9, 0.4: 180, 5: 103.8}, 35: {0.2: 441.1, 0.4: 359.4, 5: 198.6},
                   50: {0.2: 624.7, 0.4: 527.9, 5: 280.6}, 63: {0.2: 797, 0.4: 653.5, 5: 354.2}}),
    ("ETI BiWts/gF", "Etipolam", {2: {0.2: 11, 0.4: 9, 5: 5}, 4: {0.2: 24, 0.4: 21, 5: 12}, 6: {0.2: 44, 0.4: 37, 5: 18},
                   10: {0.2: 51, 0.4: 43, 5: 26}, 16: {0.2: 90, 0.4: 72, 5: 49}, 20: {0.2: 115, 0.4: 99, 5: 60},
                   25: {0.2: 152, 0.4: 124, 5: 73}, 35: {0.2: 233, 0.4: 187, 5: 102}, 50: {0.2: 350, 0.4: 295, 5: 153},
                   63: {0.2: 504, 0.4: 415, 5: 201}, 80: {0.2: 700, 0.4: 540, 5: 250}, 100: {0.2: 890, 0.4: 700, 5: 340},
                   125: {0.2: 1400, 0.4: 1100, 5: 510}, 160: {0.2: 1500, 0.4: 1350, 5: 620}, 200: {0.2: 2150, 0.4: 1650, 5: 830}}),
    ("ETI BiWtz/gG", "Etipolam", {2: {0.2: 19, 0.4: 16, 5: 9}, 4: {0.2: 39, 0.4: 32, 5: 17}, 6: {0.2: 62, 0.4: 53, 5: 28},
                   10: {0.2: 98, 0.4: 83, 5: 46}, 16: {0.2: 192, 0.4: 148, 5: 84}, 20: {0.2: 226, 0.4: 195, 5: 104},
                   25: {0.2: 315, 0.4: 255, 5: 131}, 32: {0.2: 398, 0.4: 325, 5: 175}, 35: {0.2: 441, 0.4: 359, 5: 198},
                   40: {0.2: 492, 0.4: 405, 5: 205}, 50: {0.2: 694, 0.4: 565, 5: 298}, 63: {0.2: 820, 0.4: 653, 5: 354},
                   80: {0.2: 1000, 0.4: 840, 5: 435}}),
]
# krotność prądu Ia względem In (górna granica zadziałania wyzwalacza elektromagnetycznego)
KROTNOSC = {"A": 3, "B": 5, "C": 10, "D": 20, "K": 14, "L": 5, "Z": 3}  # L – dawna charakterystyka (3,5–5·In)

KATALOG_NADPR = [
    ("S191", "ABB/Elester", "ABCDL"),
    ("S201", "ABB", "ABCDKZ"),
    ("S202", "ABB", "ABCDKZ"),
    ("S203", "ABB", "ABCDKZ"),
    ("S201M", "ABB", "ABCDKZ"),
    ("S203M", "ABB", "ABCDKZ"),
    ("SH201", "ABB", "ABCD"),
    ("S301", "Legrand", "ABCDLZ"),
    ("S303", "Legrand", "ABCDLZ"),
    ("RX3", "Legrand", "ABCD"),
    ("TX3", "Legrand", "ABCD"),
    ("DX3", "Legrand", "ABCD"),
    ("iC60N", "Schneider", "ABCDKZ"),
    ("Easy9", "Schneider", "ABCD"),
    ("C120N", "Schneider", "ABCD"),
    ("PL4", "Eaton", "ABCD"),
    ("PL6", "Eaton", "ABCD"),
    ("PL7", "Eaton", "ABCD"),
    ("FAZ", "Eaton", "ABCDKZ"),
    ("5SL6", "Siemens", "ABCD"),
    ("5SY4", "Siemens", "ABCD"),
    ("5SY6", "Siemens", "ABCD"),
    ("5SJ6", "Siemens", "ABCD"),
    ("MBN", "Hager", "B"),
    ("MCN", "Hager", "C"),
    ("BM6", "Schrack", "ABCD"),
    ("BMS0", "Schrack", "ABCD"),
    ("FB1", "Elektro-Plast", "ABCD"),
    ("FB2", "Elektro-Plast", "ABCD"),
    ("FB3", "Elektro-Plast", "ABCD"),
    ("NB1", "CHINT", "ABCD"),
    ("NXB-63", "CHINT", "ABCD"),
    ("S190", "Elester", "ABCDL"),
    ("S192", "Elester", "ABCDL"),
    ("S193", "Elester", "ABCDL"),
    ("S194", "ABB/Elester", "ABCDL"),
    ("S204", "ABB", "ABCDKZ"),
    ("S801", "ABB", "ABCD"),
    ("S302", "Legrand", "ABCD"),
    ("S304", "Legrand", "ABCD"),
    ("S311", "Legrand/Fael", "ABCDL"),
    ("MPN", "Legrand", "ABCD"),
    ("P301", "Legrand", "ABCDL"),
    ("K60N", "Schneider", "ABCD"),
    ("iK60N", "Schneider", "ABCD"),
    ("Resi9", "Schneider", "ABCD"),
    ("Domae", "Schneider", "ABCD"),
    ("PLS4", "Moeller/Eaton", "ABCD"),
    ("PLS6", "Moeller/Eaton", "ABCD"),
    ("PLSM", "Moeller/Eaton", "ABCD"),
    ("HN", "Eaton", "ABCD"),
    ("5SL3", "Siemens", "ABCD"),
    ("5SL4", "Siemens", "ABCD"),
    ("5SY8", "Siemens", "ABCD"),
    ("5SX2", "Siemens", "ABCD"),
    ("NBN", "Hager", "B"),
    ("NCN", "Hager", "C"),
    ("MBS", "Hager", "B"),
    ("MCS", "Hager", "C"),
    ("AMPARO", "Schrack", "ABCD"),
    ("BMS6", "Schrack", "ABCD"),
    ("BR", "Schrack", "ABCD"),
    ("ETIMAT 6", "ETI", "ABCD"),
    ("ETIMAT 10", "ETI", "ABCDKZ"),
    ("Ex9BN", "Noark", "ABCD"),
    ("TDZ47", "Tracon", "ABCD"),
    ("S301-FF", "F&F", "ABCD"),
    ("NOARK Ex9B", "Noark", "ABCD"),
    ("OMEGA", "Spamel", "ABCD"),
    ("EPP", "Elektro-Plast", "ABCD"),
    ("SN", "ABB", "ABCD"),
    ("MCB", "inny producent", "ABCD"),
    ("MDN", "Hager", "D"),
]
KATALOG_RCD = [("P304 25-30-AC", "Legrand"), ("P304 40-30-AC", "Legrand"), ("P302 25-30-AC", "Legrand"),
               ("P302 40-30-A", "Legrand"), ("F202 AC-25/0,03", "ABB"), ("F204 AC-40/0,03", "ABB"),
               ("F202 A-25/0,03", "ABB"), ("F204 A-40/0,03", "ABB"), ("iID 2P 25A 30mA AC", "Schneider"),
               ("iID 4P 40A 30mA AC", "Schneider"), ("PF6-25/2/003", "Eaton"), ("PF6-40/4/003", "Eaton"),
               ("PF7-40/4/003-A", "Eaton"), ("5SV3312-6", "Siemens"), ("5SV3344-6", "Siemens"),
               ("CDA225D", "Hager"), ("CDA440D", "Hager"), ("BC025230", "Schrack"), ("BC040430", "Schrack")]

OBWODY_START = [("Gniazdo 05", "SWZ,RCD"), ("Gniazdo 06", "SWZ,RCD"), ("Kuchenka elektryczna", ""),
                ("WLZ", "RI-TNS,RI-TNC,RI-TT,SWZ"), ("Rozdzielnica główna", ""), ("Złącze kontrolne 03", "ODGR,UZIOM"),
                ("Szyna wyrównawcza", "POCHR"), ("Instalacja wodna", "POCHR"), ("Instalacja gazowa", "POCHR"),
                ("Uziom fundamentowy", "UZIOM")]

def domyslne_typy_obwodu(n):
    n = (n or "").lower()
    if n.startswith("gniazdo"):
        return "SWZ,RCD"
    if n.startswith("złącze kontrolne"):
        return "ODGR,UZIOM"
    if n in ("łazienka", "kuchnia", "przedpokój", "pomieszczenie gospodarcze") or n.startswith("pokój"):
        return "GRUPA"
    if n in ("oświetlenie", "oświetlenie zewnętrzne", "piwnica oświetlenie", "strych oświetlenie", "gniazda"):
        return "RI-TNS,RI-TNC,RI-TT,SWZ"
    return ""
TA_LISTA = [0.1, 0.2, 0.4, 1, 4, 5]

# ============================================================ DEFINICJE TABEL POMIARÓW
def num(v):
    if v is None:
        return None
    s = str(v).strip().replace(",", ".").replace(">", "").replace("<", "").strip()
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None

def fmt(v, d=2):
    if v is None or v == "":
        return ""
    if isinstance(v, (int, float)):
        if abs(v - round(v)) < 1e-9 and d <= 2 and abs(v) >= 10:
            return str(int(round(v)))
        s = f"{v:.{d}f}".rstrip("0").rstrip(".") if d else str(int(round(v)))
        return s.replace(".", ",")
    return str(v)

# typ kolumny: t=tekst, n=liczba, obw=nazwa obwodu (wybór), zab=zabezpieczenie nadprądowe (wybór), rcd=RCD (wybór),
# l:<a|b|c>=lista, c=wyliczana
# współczynnik kr (sezonowe zmiany rezystywności gruntu) – lista jak w PROTON+: (wartość, opis)
KR_UZIOMU = [
    ("1,4", "Uziom poziomy, Grunt suchy"), ("2,2", "Uziom poziomy, Grunt wilgotny"), ("3,0", "Uziom poziomy, Grunt mokry"),
    ("1,2", "Pionowy od 2.5 do 5m, Grunt suchy"), ("1,6", "Pionowy od 2.5 do 5m, Grunt wilgotny"),
    ("2,0", "Pionowy od 2.5 do 5m, Grunt mokry"),
    ("1,1", "Pionowy ponad 5m, Grunt suchy"), ("1,2", "Pionowy ponad 5m, Grunt wilgotny"), ("1,3", "Pionowy ponad 5m, Grunt mokry"),
    ("1,3", "Kratowy SE < 900m², ro < 200Ω, Grunt suchy"), ("1,8", "Kratowy SE < 900m², ro < 200Ω, Grunt wilgotny"),
    ("2,4", "Kratowy SE < 900m², ro < 200Ω, Grunt mokry"),
    ("1,1", "Kratowy SE ≥ 900m², ro < 200Ω, Grunt suchy"), ("1,3", "Kratowy SE ≥ 900m², ro < 200Ω, Grunt wilgotny"),
    ("1,4", "Kratowy SE ≥ 900m², ro < 200Ω, Grunt mokry"),
    ("1,0", "Wewnątrz budynku lub sprawdzanie ciągłości"),
]

def _wartosc_z_opisu(v):
    """„kr = 1,6, Typ uziomu: …” albo „1,6 – …” → „1,6”."""
    m = re.match(r"\s*(?:kr\s*=\s*)?(\d+(?:[.,]\d+)?)", v or "")
    return m.group(1).replace(".", ",") if m else v


TYPY = {
    "SWZ": dict(
        skrot="SWZ", tytul="Badanie skuteczności ochrony przeciwporażeniowej przez samoczynne wyłączenie zasilania",
        params=[("ukl", "Układ sieci", ["TNS", "TNC", "TNCS", "TT", "IT"], "TNCS"), ("U0", "U0 [V]", None, "230"),
                ("UL", "UL [V]", ["50", "25"], "50"), ("Wk", "Wk", None, "1")],
        kol=[("nazwa", "Nazwa obwodu", "obw"), ("typ", "Typ zabezp.", "zab"), ("In", "In [A]", "n"), ("Ia", "Ia [A]", "n"),
             ("ta", "ta [s]", "n"), ("Zsz", "Zsz [Ω]", "n"), ("Zs", "Zs [Ω]", "c"), ("ocena", "Ocena", "oc"), ("uw", "Uwagi", "t")],
        legenda="Lp – liczba porządkowa, Typ zabezp. – typ zastosowanego zabezpieczenia, In – prąd znamionowy zabezpieczenia, "
                "Ia – prąd zapewniający samoczynne wyłączenie w wymaganym czasie, ta – maksymalny czas wyłączenia, "
                "Zsz – zmierzona impedancja pętli zwarcia, Zs – dopuszczalna impedancja pętli zwarcia (Zs = U0 / (Wk·Ia)), "
                "Ocena – ocena jest pozytywna, jeżeli zmierzona impedancja pętli zwarcia jest mniejsza lub równa wartości dopuszczalnej."),
    "RI-TNS": dict(
        skrot="RI-TNS", tytul="Badanie stanu rezystancji izolacji w obwodach instalacji elektrycznej TNS",
        params=[("ukl", "Układ sieci", ["TNS", "TNC", "TNCS", "TT", "IT"], "TNS"), ("T", "T [°C]", None, "20"),
                ("Up", "Uprób [V]", ["50", "100", "250", "500", "1000", "2500", "5000"], "500")],
        kol=[("nazwa", "Nazwa obwodu", "obw")] + [(k, k + " [MΩ]", "n") for k in
             ["RL1-L2", "RL2-L3", "RL3-L1", "RL1-PE", "RL2-PE", "RL3-PE", "RL1-N", "RL2-N", "RL3-N", "RN-PE"]] +
            [("Rw", "Rw [MΩ]", "c"), ("ocena", "Ocena", "oc"), ("uw", "Uwagi", "t")],
        legenda="Lp – liczba porządkowa, RL1-L2 … RN-PE – zmierzone rezystancje izolacji między przewodami, "
                "Rw – minimalna wymagana wartość rezystancji izolacji, Ocena – ocena jest pozytywna, jeżeli wszystkie "
                "zmierzone wartości rezystancji izolacji są większe lub równe wartości wymaganej."),
    "RI-TNC": dict(
        skrot="RI-TNC", tytul="Badanie stanu rezystancji izolacji w obwodach instalacji elektrycznej TNC",
        params=[("ukl", "Układ sieci", ["TNC", "TNCS"], "TNC"), ("T", "T [°C]", None, "20"),
                ("Up", "Uprób [V]", ["50", "100", "250", "500", "1000", "2500", "5000"], "500")],
        kol=[("nazwa", "Nazwa obwodu", "obw")] + [(k, k + " [MΩ]", "n") for k in
             ["RL1-L2", "RL2-L3", "RL3-L1", "RL1-PEN", "RL2-PEN", "RL3-PEN"]] +
            [("Rw", "Rw [MΩ]", "c"), ("ocena", "Ocena", "oc"), ("uw", "Uwagi", "t")],
        legenda="Lp – liczba porządkowa, RL1-L2 … RL3-PEN – zmierzone rezystancje izolacji między przewodami, "
                "Rw – minimalna wymagana wartość rezystancji izolacji, Ocena – ocena jest pozytywna, jeżeli wszystkie "
                "zmierzone wartości rezystancji izolacji są większe lub równe wartości wymaganej."),
    "RI-TT": dict(
        skrot="RI-TT", tytul="Badanie stanu rezystancji izolacji w obwodach instalacji elektrycznej TT",
        params=[("ukl", "Układ sieci", ["TT"], "TT"), ("T", "T [°C]", None, "20"),
                ("Up", "Uprób [V]", ["50", "100", "250", "500", "1000", "2500", "5000"], "500")],
        kol=[("nazwa", "Nazwa obwodu", "obw")] + [(k, k + " [MΩ]", "n") for k in
             ["RL1-L2", "RL2-L3", "RL3-L1", "RL1-PE", "RL2-PE", "RL3-PE", "RL1-N", "RL2-N", "RL3-N", "RN-PE"]] +
            [("Rw", "Rw [MΩ]", "c"), ("ocena", "Ocena", "oc"), ("uw", "Uwagi", "t")],
        legenda="Lp – liczba porządkowa, RL1-L2 … RN-PE – zmierzone rezystancje izolacji między przewodami, "
                "Rw – minimalna wymagana wartość rezystancji izolacji, Ocena – ocena jest pozytywna, jeżeli wszystkie "
                "zmierzone wartości rezystancji izolacji są większe lub równe wartości wymaganej."),
    "RCD": dict(
        skrot="RCD", tytul="Badanie wyłączników różnicowoprądowych",
        params=[("ukl", "Układ sieci", ["TNS", "TNC", "TNCS", "TT", "IT"], "TNCS"), ("UL", "UL [V]", ["50", "25"], "50")],
        kol=[("nazwa", "Nazwa obwodu", "obw"), ("typ", "Typ wyłącznika", "rcd"), ("rodz", "Rodzaj", "l:AC|A|F|B|AC-S|A-S"),
             ("In", "IΔn [mA]", "n"), ("IA", "IA [mA]", "n"), ("tA", "tA [ms]", "n"), ("tAd", "tA dop. [ms]", "c"),
             ("ocena", "Ocena", "oc"), ("uw", "Uwagi", "t")],
        legenda="Lp – liczba porządkowa, IΔn – znamionowy prąd różnicowy, IA – zmierzony prąd zadziałania, "
                "tA – zmierzony czas zadziałania, tA dop. – dopuszczalny czas zadziałania (300 ms, typ selektywny S: 500 ms), "
                "Ocena – ocena jest pozytywna, jeżeli 0,5·IΔn ≤ IA ≤ IΔn oraz tA ≤ tA dop."),
    "ODGR": dict(
        skrot="ODGR", tytul="Badanie urządzeń piorunochronnych i uziomów",
        params=[("kr", "kr", KR_UZIOMU, "1,0"),
                ("pog", "Pogoda", ["Słonecznie", "Pochmurnie", "Deszczowo", "Po opadach", "Mróz"], "Słonecznie")],
        kol=[("nazwa", "Nazwa obwodu", "obw"), ("Ruz", "Ruz [Ω]", "n"), ("kr", "kr [-]", "c"), ("Ru", "Ru [Ω]", "c"),
             ("ciag", "Ciągłość [Tak/Nie]", "l:Tak|Nie"), ("Rw", "Rw [Ω]", "n"), ("ocena", "Ocena", "oc"), ("uw", "Uwagi", "t")],
        legenda="Lp – liczba porządkowa, Ruz – zmierzona rezystancja uziemienia, kr – współczynnik sezonowych zmian "
                "rezystywności gruntu, Ru – rezystancja uziemienia przeliczona z uwzględnieniem współczynnika kr, "
                "Ciągłość – ciągłość przewodów, Rw – wymagana rezystancja uziemienia, Ocena – ocena jest pozytywna, jeżeli "
                "wyznaczona rezystancja jest mniejsza lub równa wartości wymaganej i zachowana jest ciągłość."),
    "UZIOM": dict(
        skrot="UZIOM", tytul="Badanie rezystancji uziemienia",
        params=[("kr", "kr", KR_UZIOMU, "1,0"),
                ("pog", "Pogoda", ["Słonecznie", "Pochmurnie", "Deszczowo", "Po opadach", "Mróz"], "Słonecznie")],
        kol=[("nazwa", "Nazwa obwodu", "obw"), ("Ruz", "Ruz [Ω]", "n"), ("kr", "kr [-]", "c"), ("Ru", "Ru [Ω]", "c"),
             ("Rw", "Rw [Ω]", "n"), ("ocena", "Ocena", "oc"), ("uw", "Uwagi", "t")],
        legenda="Lp – liczba porządkowa, Ruz – zmierzona rezystancja uziemienia, kr – współczynnik sezonowych zmian, "
                "Ru = Ruz·kr, Rw – wymagana rezystancja uziemienia, Ocena – ocena jest pozytywna, jeżeli Ru ≤ Rw."),
    "POCHR": dict(
        skrot="POCHR", tytul="Sprawdzenie ciągłości przewodów ochronnych i połączeń wyrównawczych",
        params=[],
        kol=[("nazwa", "Nazwa obwodu / element", "obw"), ("R", "R [Ω]", "n"), ("Rd", "R dop. [Ω]", "n"),
             ("ocena", "Ocena", "oc"), ("uw", "Uwagi", "t")],
        legenda="Lp – liczba porządkowa, R – zmierzona rezystancja, R dop. – wartość dopuszczalna, "
                "Ocena – ocena jest pozytywna, jeżeli R ≤ R dop."),
    "OGL": dict(
        skrot="OGL", tytul="Oględziny instalacji elektrycznej",
        params=[],
        kol=[("nazwa", "Co sprawdzono", "obw"), ("wynik", "Wynik", "l:Tak|Nie"), ("ocena", "Ocena", "oc"), ("uw", "Uwagi", "t")],
        legenda="Ocena – „Tak” oznacza wynik pozytywny oględzin."),
}
OPCJE_OCENY = ["Tak", "Nie", "Pozytywna", "Negatywna", "Nie dotyczy", "Brak wymogu", "Uwagi"]
OCENY_RECZNE = set(OPCJE_OCENY)
OCENY_NEGATYWNE = {"Nie", "Negatywna", "Uwagi"}


def _ustaw_ocene_auto(d, auto_val):
    if d.get("_ocena_reczna"):
        return
    d["ocena"] = auto_val


# ============================================================ DODATKOWE RODZAJE POMIARÓW
# Kolumny: (klucz, nagłówek, rodzaj) – t=tekst, n=liczba, obw=nazwa (wybór z listy), zab/rcd=zabezpieczenie,
# l:a|b=lista, c=wyliczana, oc=ocena. "licz" – funkcja wyliczająca i oceniająca wiersz (zwraca "Tak"/"Nie"/"").
def _n(d, k):
    return num(d.get(k))


def _wynik_listy(d, k, dobre):
    v = d.get(k) or ""
    return "" if not v else ("Tak" if v in dobre else "Nie")


def _r_le(d, k, kd):
    a, b = _n(d, k), _n(d, kd)
    return "" if a is None or b is None else ("Tak" if a <= b else "Nie")


def _r_ge(d, k, kw):
    a, b = _n(d, k), _n(d, kw)
    return "" if a is None or b is None else ("Tak" if a >= b else "Nie")


def _wszystkie(*oceny):
    o = [x for x in oceny if x]
    return "" if not o else ("Nie" if "Nie" in o else "Tak")


def _min_pom_ge(d, klucze, kw):
    v = [_n(d, k) for k in klucze if _n(d, k) is not None]
    w = _n(d, kw)
    return "" if not v or w is None else ("Tak" if min(v) >= w else "Nie")


def _licz_swzl(p, d):
    un, zl = num(p.get("Un")) or 230, _n(d, "Zl")
    d["Ik"] = round(un / zl, 1) if zl else None
    ia = _n(d, "Ia")
    return "" if d["Ik"] is None or ia is None else ("Tak" if d["Ik"] >= ia else "Nie")


def _licz_odbrcd(p, d):
    ul, i = num(p.get("UL")) or 50, _n(d, "In")
    d["RAd"] = round(ul / (i / 1000.0), 1) if i else None
    a = "" if _n(d, "UB") is None else ("Tak" if _n(d, "UB") <= ul else "Nie")
    b = "" if _n(d, "RA") is None or d["RAd"] is None else ("Tak" if _n(d, "RA") <= d["RAd"] else "Nie")
    return _wszystkie(a, b)


def _licz_ro(p, d):
    a, r = _n(d, "a"), _n(d, "R")
    d["ro"] = round(2 * 3.14159265 * a * r, 1) if a is not None and r is not None else None
    return None


def _licz_osw(p, d):
    e, emin = _n(d, "Esr"), _n(d, "Emin")
    d["Uo"] = round(emin / e, 2) if e and emin is not None else None
    a = _r_ge(d, "Esr", "Ew")
    b = "" if d["Uo"] is None or _n(d, "Uow") is None else ("Tak" if d["Uo"] >= _n(d, "Uow") else "Nie")
    return _wszystkie(a, b)


def _licz_oswe(p, d):
    emin, emax = _n(d, "Emin"), _n(d, "Emax")
    d["st"] = round(emax / emin, 1) if emin and emax is not None else None
    a = _r_ge(d, "Emin", "Ew")
    b = "" if d["st"] is None else ("Tak" if d["st"] <= 40 else "Nie")
    return _wszystkie(a, b)


def _licz_oswl(p, d):
    return _wszystkie(_r_ge(d, "L", "Lw"), _r_ge(d, "Uo", "Uow"))


def _licz_pat(p, d):
    kl = d.get("kl") or "I"
    riso, rpe, ip = _n(d, "Riso"), _n(d, "Rpe"), _n(d, "Iu")
    a = "" if riso is None else ("Tak" if riso >= (2.0 if kl == "II" else 1.0) else "Nie")
    b = "" if rpe is None or kl != "I" else ("Tak" if rpe <= 0.3 else "Nie")
    c = "" if ip is None else ("Tak" if ip <= (0.5 if kl == "II" else 3.5) else "Nie")
    return _wszystkie(a, b, c, _wynik_listy(d, "ogl", ("Tak",)))


def _licz_enarz(p, d):
    return _wszystkie(_r_ge(d, "Riso", "Risow"), _r_le(d, "Rpe", "Rped"), _wynik_listy(d, "ogl", ("Tak",)))


def _licz_pv(p, d):
    a = _min_pom_ge(d, ["Risop", "Risom"], "Risow")
    return _wszystkie(a, _wynik_listy(d, "pol", ("Prawidłowa",)))


def _licz_kable(p, d):
    return _min_pom_ge(d, [k for k in RI_PARY], "Rw")


def _licz_riurz(p, d):
    return _min_pom_ge(d, ["RUV", "RVW", "RWU", "RUPE", "RVPE", "RWPE"], "Rw")


def _licz_kablester(p, d):
    return _min_pom_ge(d, ["Rzz", "Rze"], "Rw")


def _licz_pnk(p, d):
    return _wynik_listy(d, "wyn", ("Pozytywny",))


def _licz_wyl(p, d):
    return _r_le(d, "t", "td")


def _licz_uk(p, d):
    return _r_le(d, "U", "Ud")


def _licz_r(p, d):
    return _r_le(d, "R", "Rd")


def _licz_podl(p, d):
    r = _n(d, "R")
    if r is None:
        return ""
    lo, hi = _n(d, "Rmin"), _n(d, "Rmax")
    if lo is None and hi is None:
        return ""
    return "Tak" if (lo is None or r >= lo) and (hi is None or r <= hi) else "Nie"


def _licz_ppe(p, d):
    return _wszystkie(_r_le(d, "I", "Id"), _wynik_listy(d, "ogl", ("Tak",)))


def _licz_lan(p, d):
    return _wszystkie(_wynik_listy(d, "mapa", ("OK",)), _wynik_listy(d, "test", ("Pass",)))


def _licz_jpg(p, d):
    t, t0 = _n(d, "Tmax"), _n(d, "Tref")
    d["dT"] = round(t - t0, 1) if t is not None and t0 is not None else None
    return "" if d["dT"] is None or _n(d, "dTd") is None else ("Tak" if d["dT"] <= _n(d, "dTd") else "Nie")


def _licz_bkr(p, d):
    c, cn = _n(d, "C"), _n(d, "Cn")
    d["odch"] = round((c - cn) / cn * 100, 1) if c is not None and cn else None
    od = _n(d, "odchd")
    return "" if d["odch"] is None or od is None else ("Tak" if abs(d["odch"]) <= od else "Nie")


def _licz_spd(p, d):
    return _wynik_listy(d, "stan", ("Sprawny",))


def _licz_elv(p, d):
    return _wszystkie(_r_le(d, "U", "Ud"), _r_ge(d, "Riso", "Risow"))


def _licz_iso(p, d):
    return _wszystkie(_r_ge(d, "Riso", "Risow"), _wynik_listy(d, "obud", ("Bez uszkodzeń",)))


def _licz_wynik(p, d):
    return _wynik_listy(d, "wynik", ("Tak", "Pozytywny", "Sprawny"))


RI_PARY = ["RL1-L2", "RL2-L3", "RL3-L1", "RL1-PE", "RL2-PE", "RL3-PE", "RL1-N", "RL2-N", "RL3-N", "RN-PE"]
OC = ("ocena", "Ocena", "oc")
UW = ("uw", "Uwagi", "t")
UP = ("Up", "Uprób [V]", ["250", "500", "1000", "2500", "5000"], "500")

TYPY_DODATKOWE = {
    "SWZL": dict(tytul="Badanie impedancji linii", params=[("Un", "Un [V]", ["230", "400"], "400")],
                 kol=[("nazwa", "Nazwa obwodu", "obw"), ("typ", "Typ zabezp.", "zab"), ("In", "In [A]", "n"), ("Ia", "Ia [A]", "n"),
                      ("Zl", "Zl [Ω]", "n"), ("Ik", "Ik [A]", "c"), OC, UW], licz=_licz_swzl,
                 legenda="Zl – zmierzona impedancja linii, Ik = Un / Zl – spodziewany prąd zwarciowy, Ia – prąd zadziałania zabezpieczenia. "
                         "Ocena pozytywna, jeżeli Ik ≥ Ia."),
    "ODBRCD": dict(tytul="Badanie urządzeń chronionych wyłącznikami różnicowoprądowymi",
                   params=[("ukl", "Układ sieci", ["TT", "TNS", "TNCS"], "TT"), ("UL", "UL [V]", ["50", "25"], "50")],
                   kol=[("nazwa", "Nazwa obwodu / urządzenia", "obw"), ("typ", "Typ wyłącznika", "rcd"), ("In", "IΔn [mA]", "n"),
                        ("UB", "UB [V]", "n"), ("RA", "RA [Ω]", "n"), ("RAd", "RA dop. [Ω]", "c"), OC, UW], licz=_licz_odbrcd,
                   legenda="IΔn – znamionowy prąd różnicowy, UB – zmierzone napięcie dotykowe przy IΔn, RA – rezystancja uziemienia części "
                           "przewodzących dostępnych, RA dop. = UL / IΔn. Ocena pozytywna, jeżeli UB ≤ UL i RA ≤ RA dop."),
    "RI-ZWAR": dict(tytul="Badanie stanu rezystancji izolacji (przewody czynne zwarte)",
                    params=[("ukl", "Układ sieci", ["TNS", "TNC", "TNCS", "TT", "IT"], "TNS"), ("T", "T [°C]", None, "20"), UP],
                    kol=[("nazwa", "Nazwa obwodu", "obw"), ("Riso", "R L+N–PE [MΩ]", "n"), ("Rw", "Rw [MΩ]", "c"), OC, UW],
                    legenda="R L+N–PE – rezystancja izolacji między połączonymi przewodami czynnymi a przewodem ochronnym, "
                            "Rw – wymagana rezystancja izolacji. Ocena pozytywna, jeżeli R ≥ Rw."),
    "KABLE": dict(tytul="Badanie linii kablowych", params=[("T", "T [°C]", None, "20"), UP], filtruj_puste=True, kopiuj=["Rw"],
                  kol=[("nazwa", "Nazwa linii", "obw"), ("kabel", "Typ kabla", "t"), ("dl", "Długość [m]", "t")] +
                      [(k, k + " [MΩ]", "n") for k in RI_PARY] + [("Rw", "Rw [MΩ]", "n"), OC, UW], licz=_licz_kable,
                  legenda="RL1-L2 … RN-PE – zmierzone rezystancje izolacji między żyłami, Rw – wymagana rezystancja izolacji linii. "
                          "Ocena pozytywna, jeżeli wszystkie zmierzone wartości są ≥ Rw."),
    "KABLESTER": dict(tytul="Badanie kabli sterowniczych", params=[("T", "T [°C]", None, "20"), UP], kopiuj=["Rw"],
                      kol=[("nazwa", "Nazwa kabla", "obw"), ("kabel", "Typ kabla", "t"), ("zyly", "Liczba żył", "t"),
                           ("Rzz", "R żyła–żyła min. [MΩ]", "n"), ("Rze", "R żyła–ekran/PE min. [MΩ]", "n"), ("Rw", "Rw [MΩ]", "n"), OC, UW],
                      licz=_licz_kablester,
                      legenda="Najmniejsze zmierzone rezystancje izolacji między żyłami oraz między żyłami a ekranem/PE, Rw – wymagana wartość. "
                              "Ocena pozytywna, jeżeli obie wartości są ≥ Rw."),
    "PNK": dict(tytul="Próba napięciowa kabla", params=[("Unp", "Napięcie próby [kV]", None, ""), ("tp", "Czas próby [min]", None, "")],
                kol=[("nazwa", "Nazwa linii", "obw"), ("kabel", "Typ kabla", "t"), ("I1", "Iupł L1 [mA]", "n"), ("I2", "Iupł L2 [mA]", "n"),
                     ("I3", "Iupł L3 [mA]", "n"), ("wyn", "Wynik próby", "l:Pozytywny|Negatywny"), OC, UW], licz=_licz_pnk,
                legenda="Iupł – prąd upływu podczas próby napięciowej. Ocena pozytywna, jeżeli izolacja wytrzymała próbę bez przeskoku i przebicia."),
    "RIURZ": dict(tytul="Badanie stanu rezystancji izolacji urządzeń elektroenergetycznych", params=[("T", "T [°C]", None, "20"), UP],
                  kopiuj=["Rw"],
                  kol=[("nazwa", "Nazwa urządzenia", "obw"), ("urz", "Typ / moc", "t"), ("RUV", "R U–V [MΩ]", "n"), ("RVW", "R V–W [MΩ]", "n"),
                       ("RWU", "R W–U [MΩ]", "n"), ("RUPE", "R U–PE [MΩ]", "n"), ("RVPE", "R V–PE [MΩ]", "n"), ("RWPE", "R W–PE [MΩ]", "n"),
                       ("Rw", "Rw [MΩ]", "n"), OC, UW], licz=_licz_riurz, filtruj_puste=True,
                  legenda="R U–V … R W–PE – rezystancje izolacji uzwojeń względem siebie i względem obudowy (PE), Rw – wymagana wartość. "
                          "Ocena pozytywna, jeżeli wszystkie wartości są ≥ Rw."),
    "Ro": dict(tytul="Badanie rezystywności gruntu", params=[("met", "Metoda", ["Wennera"], "Wennera"),
                                                              ("pog", "Pogoda", ["Słonecznie", "Pochmurnie", "Deszczowo", "Po opadach", "Mróz"], "Słonecznie")],
               kol=[("nazwa", "Miejsce pomiaru", "obw"), ("a", "Rozstaw a [m]", "n"), ("R", "R [Ω]", "n"), ("ro", "ρ [Ωm]", "c"), UW],
               licz=_licz_ro, legenda="a – odległość między elektrodami, R – zmierzona rezystancja, ρ = 2·π·a·R – rezystywność gruntu (metoda Wennera)."),
    "OSW": dict(tytul="Badanie natężenia oświetlenia", params=[], kopiuj=["Ew", "Uow"],
                kol=[("nazwa", "Pomieszczenie / strefa", "obw"), ("zad", "Rodzaj zadania", "t"), ("Ew", "Em wym. [lx]", "n"),
                     ("Esr", "Eśr [lx]", "n"), ("Emin", "Emin [lx]", "n"), ("Uo", "Uo [-]", "c"), ("Uow", "Uo wym. [-]", "n"), OC, UW],
                licz=_licz_osw, legenda="Em wym. – wymagane eksploatacyjne natężenie oświetlenia (PN-EN 12464-1), Eśr – zmierzone średnie natężenie, "
                                       "Emin – najmniejsze zmierzone, Uo = Emin / Eśr – równomierność. Ocena pozytywna, jeżeli Eśr ≥ Em wym. i Uo ≥ Uo wym."),
    "OSWE": dict(tytul="Badanie natężenia oświetlenia dróg ewakuacyjnych", params=[], kopiuj=["Ew"],
                 kol=[("nazwa", "Droga ewakuacyjna", "obw"), ("Emin", "Emin na osi [lx]", "n"), ("Emax", "Emax [lx]", "n"),
                      ("st", "Emax/Emin [-]", "c"), ("Ew", "Emin wym. [lx]", "n"), OC, UW], licz=_licz_oswe,
                 legenda="Emin – najmniejsze natężenie na osi drogi ewakuacyjnej, Emin wym. – wartość wymagana (PN-EN 1838: 1 lx), "
                         "Emax/Emin – równomierność (nie więcej niż 40). Ocena pozytywna, jeżeli oba warunki są spełnione."),
    "OSWL": dict(tytul="Badanie luminancji dróg", params=[], kopiuj=["Lw", "Uow"],
                 kol=[("nazwa", "Odcinek drogi", "obw"), ("L", "Lśr [cd/m²]", "n"), ("Lw", "L wym. [cd/m²]", "n"), ("Uo", "Uo [-]", "n"),
                      ("Uow", "Uo wym. [-]", "n"), OC, UW], licz=_licz_oswl,
                 legenda="Lśr – zmierzona średnia luminancja, Uo – równomierność ogólna. Ocena pozytywna, jeżeli wartości są nie mniejsze od wymaganych."),
    "OSWT": dict(tytul="Badanie czasu działania lamp oświetlenia awaryjnego", params=[], kopiuj=["tw"],
                 kol=[("nazwa", "Oprawa / miejsce", "obw"), ("opr", "Typ oprawy", "t"), ("tw", "t wym. [min]", "n"), ("t", "t zmierzony [min]", "n"), OC, UW],
                 licz=lambda p, d: _r_ge(d, "t", "tw"),
                 legenda="t – zmierzony czas świecenia oprawy przy zasilaniu awaryjnym, t wym. – czas wymagany (najczęściej 60 min). Ocena pozytywna, jeżeli t ≥ t wym."),
    "PAT": dict(tytul="Badanie urządzeń przenośnych", params=[],
                kol=[("nazwa", "Urządzenie", "obw"), ("nr", "Nr ewid.", "t"), ("kl", "Klasa ochr.", "l:I|II|III"), ("ogl", "Oględziny", "l:Tak|Nie"),
                     ("Rpe", "Rpe [Ω]", "n"), ("Riso", "Riso [MΩ]", "n"), ("Iu", "Iupł [mA]", "n"), OC, UW], licz=_licz_pat,
                legenda="Rpe – rezystancja przewodu ochronnego (klasa I: ≤ 0,3 Ω), Riso – rezystancja izolacji (klasa I: ≥ 1 MΩ, klasa II: ≥ 2 MΩ), "
                        "Iupł – prąd upływu (klasa I: ≤ 3,5 mA, klasa II: ≤ 0,5 mA). Ocena pozytywna, jeżeli oględziny i wszystkie pomiary są pozytywne."),
    "ENARZ": dict(tytul="Badanie narzędzi ręcznych o napędzie elektrycznym", params=[], kopiuj=["Risow", "Rped"],
                  kol=[("nazwa", "Narzędzie", "obw"), ("nr", "Nr ewid.", "t"), ("kl", "Klasa ochr.", "l:I|II|III"), ("ogl", "Oględziny", "l:Tak|Nie"),
                       ("Riso", "Riso [MΩ]", "n"), ("Risow", "Riso wym. [MΩ]", "n"), ("Rpe", "Rpe [Ω]", "n"), ("Rped", "Rpe dop. [Ω]", "n"), OC, UW],
                  licz=_licz_enarz,
                  legenda="Badanie według PN-88/E-08400-10. Riso – rezystancja izolacji, Rpe – rezystancja przewodu ochronnego, wartości wymagane "
                          "wpisane w tabeli. Ocena pozytywna, jeżeli oględziny i pomiary spełniają wymagania."),
    "SPAW": dict(tytul="Badanie spawarek elektrycznych", params=[],
                 kol=[("nazwa", "Spawarka", "obw"), ("nr", "Nr ewid.", "t"), ("ogl", "Oględziny", "l:Tak|Nie"), ("Rwe", "Riso wej.–obud. [MΩ]", "n"),
                      ("Rwy", "Riso wyj.–obud. [MΩ]", "n"), ("Rww", "Riso wej.–wyj. [MΩ]", "n"), ("Rpe", "Rpe [Ω]", "n"), ("U0", "U0 bieg jałowy [V]", "n"), OC, UW],
                 legenda="Riso – rezystancje izolacji obwodów spawarki, Rpe – rezystancja przewodu ochronnego, U0 – napięcie biegu jałowego. Ocenę wybiera wykonujący pomiar."),
    "PV": dict(tytul="Badanie instalacji fotowoltaicznych", params=[UP], kopiuj=["Risow"],
               kol=[("nazwa", "Łańcuch / falownik", "obw"), ("mod", "Liczba modułów", "t"), ("pol", "Polaryzacja", "l:Prawidłowa|Błędna"),
                    ("Uoc", "Uoc [V]", "n"), ("Isc", "Isc [A]", "n"), ("Risop", "Riso + [MΩ]", "n"), ("Risom", "Riso − [MΩ]", "n"),
                    ("Risow", "Riso wym. [MΩ]", "n"), OC, UW], licz=_licz_pv,
               legenda="Badanie według PN-EN 62446-1. Uoc – napięcie obwodu otwartego, Isc – prąd zwarcia łańcucha, Riso + / Riso − – rezystancja izolacji "
                       "biegunów względem ziemi. Ocena pozytywna, jeżeli polaryzacja jest prawidłowa, a Riso ≥ Riso wym."),
    "TR": dict(tytul="Badanie transformatorów", params=[("T", "T [°C]", None, "20"), UP],
               kol=[("nazwa", "Transformator", "obw"), ("dane", "Moc / napięcia", "t"), ("Rgd", "Riso GN–DN [MΩ]", "n"), ("Rgm", "Riso GN–masa [MΩ]", "n"),
                    ("Rdm", "Riso DN–masa [MΩ]", "n"), ("prz", "Przekładnia", "t"), OC, UW],
               legenda="Riso – rezystancje izolacji między uzwojeniami górnego (GN) i dolnego (DN) napięcia oraz względem masy. Ocenę wybiera wykonujący pomiar."),
    "USZK": dict(tytul="Ochrona przy uszkodzeniu", params=[],
                 kol=[("nazwa", "Obwód / urządzenie", "obw"), ("srod", "Środek ochrony", "l:Samoczynne wyłączenie|Izolacja podwójna|Separacja|SELV/PELV|Inny"),
                      ("wyn", "Wynik sprawdzenia", "t"), OC, UW],
                 legenda="Sprawdzenie zastosowanego środka ochrony przy uszkodzeniu (PN-HD 60364-4-41). Ocenę wybiera wykonujący pomiar."),
    "DOK": dict(tytul="Dokument tekstowy", params=[], kol=[("nazwa", "Treść", "t")], legenda=""),
    "SPR": dict(tytul="Sprawdzenie instalacji elektrycznej", params=[],
                kol=[("nazwa", "Co sprawdzono", "obw"), ("wynik", "Wynik", "l:Tak|Nie|Nie dotyczy"), OC, UW],
                licz=lambda p, d: "" if not d.get("wynik") else ("Nie dotyczy" if d["wynik"] == "Nie dotyczy" else _wynik_listy(d, "wynik", ("Tak",))),
                legenda="Ocena „Tak” oznacza wynik pozytywny sprawdzenia."),
    "STYCZ": dict(tytul="Badanie styczników i przekaźników", params=[],
                  kol=[("nazwa", "Aparat", "obw"), ("typ_a", "Typ", "t"), ("Uc", "U cewki [V]", "t"), ("Uz", "U zadziałania [V]", "n"),
                       ("Uo", "U odpadania [V]", "n"), ("wynik", "Działanie", "l:Tak|Nie"), OC, UW], licz=_licz_wynik,
                  legenda="Uz – napięcie zadziałania, Uo – napięcie odpadania. Ocena pozytywna, jeżeli aparat działa prawidłowo."),
    "WYL": dict(tytul="Badanie wyłączników", params=[], kopiuj=["td"],
                kol=[("nazwa", "Wyłącznik", "obw"), ("typ", "Typ", "zab"), ("In", "In [A]", "n"), ("Ip", "I próby [A]", "n"),
                     ("t", "t zadziałania [s]", "n"), ("td", "t dop. [s]", "n"), OC, UW], licz=_licz_wyl,
                legenda="Ip – prąd próby, t – zmierzony czas zadziałania, t dop. – czas dopuszczalny z charakterystyki. Ocena pozytywna, jeżeli t ≤ t dop."),
    "RLO": dict(tytul="Badanie ciągłości przewodu i pomiar małych rezystancji", params=[], kopiuj=["Rd"],
                kol=[("nazwa", "Przewód / połączenie", "obw"), ("R", "R [Ω]", "n"), ("Rd", "R dop. [Ω]", "n"), OC, UW], licz=_licz_r,
                legenda="R – zmierzona rezystancja (PN-EN 61557-4), R dop. – wartość dopuszczalna. Ocena pozytywna, jeżeli R ≤ R dop."),
    "PODL": dict(tytul="Badanie elektrostatyczne podłóg i ścian", params=[UP], kopiuj=["Rmin", "Rmax"],
                 kol=[("nazwa", "Miejsce pomiaru", "obw"), ("R", "R [kΩ]", "n"), ("Rmin", "R wym. min [kΩ]", "n"), ("Rmax", "R wym. max [kΩ]", "n"), OC, UW],
                 licz=_licz_podl,
                 legenda="R – zmierzona rezystancja podłogi lub ściany. Ocena pozytywna, jeżeli R mieści się w wymaganym przedziale "
                         "(np. stanowisko nieprzewodzące: ≥ 50 kΩ przy napięciu do 500 V, ≥ 100 kΩ powyżej 500 V)."),
    "U-KROK": dict(tytul="Badanie napięcia rażenia krokowego", params=[], kopiuj=["Ud"],
                   kol=[("nazwa", "Miejsce pomiaru", "obw"), ("U", "Uk [V]", "n"), ("Ud", "Uk dop. [V]", "n"), OC, UW], licz=_licz_uk,
                   legenda="Uk – zmierzone (przeliczone) napięcie rażenia krokowego, Uk dop. – wartość dopuszczalna. Ocena pozytywna, jeżeli Uk ≤ Uk dop."),
    "U-DOT": dict(tytul="Badanie napięcia rażenia dotykowego", params=[], kopiuj=["Ud"],
                  kol=[("nazwa", "Miejsce pomiaru", "obw"), ("U", "Ud [V]", "n"), ("Ud", "Ud dop. [V]", "n"), OC, UW], licz=_licz_uk,
                  legenda="Ud – zmierzone (przeliczone) napięcie rażenia dotykowego, Ud dop. – wartość dopuszczalna. Ocena pozytywna, jeżeli Ud ≤ Ud dop."),
    "RWEZY": dict(tytul="Badanie rezystancji węży nalewczych", params=[], kopiuj=["Rd"],
                  kol=[("nazwa", "Wąż", "obw"), ("dl", "Długość [m]", "t"), ("R", "R [Ω]", "n"), ("Rd", "R dop. [Ω]", "n"), OC, UW], licz=_licz_r,
                  legenda="R – zmierzona rezystancja węża między końcówkami, R dop. – wartość dopuszczalna. Ocena pozytywna, jeżeli R ≤ R dop."),
    "PPE": dict(tytul="Badanie sprzętu ochronnego", params=[], kopiuj=["Id"],
                kol=[("nazwa", "Sprzęt", "obw"), ("nr", "Nr", "t"), ("ogl", "Oględziny", "l:Tak|Nie"), ("Up", "U próby [kV]", "n"),
                     ("I", "I upływu [mA]", "n"), ("Id", "I dop. [mA]", "n"), ("nast", "Następne badanie", "t"), OC, UW], licz=_licz_ppe,
                legenda="Próba napięciowa sprzętu ochronnego (rękawice, obuwie, drążki itp.). Ocena pozytywna, jeżeli oględziny są pozytywne, "
                        "a prąd upływu nie przekracza wartości dopuszczalnej."),
    "AKU": dict(tytul="Badanie akumulatorów", params=[],
                kol=[("nazwa", "Bateria / ogniwo", "obw"), ("Un", "U znam. [V]", "n"), ("U", "U zmierzone [V]", "n"), ("Rw", "R wewn. [mΩ]", "n"),
                     ("gest", "Gęstość elektrolitu", "t"), OC, UW],
                legenda="U – zmierzone napięcie, R wewn. – rezystancja wewnętrzna. Ocenę wybiera wykonujący pomiar."),
    "LAN": dict(tytul="Badanie instalacji strukturalnych LAN", params=[("kat", "Kategoria", ["5e", "6", "6A", "7", "7A"], "6")],
                kol=[("nazwa", "Gniazdo / port", "obw"), ("dl", "Długość [m]", "n"), ("mapa", "Mapa połączeń", "l:OK|Błąd"),
                     ("test", "Wynik testu", "l:Pass|Fail"), OC, UW], licz=_licz_lan,
                legenda="Mapa połączeń – poprawność połączenia par, Wynik testu – wynik testera okablowania dla wybranej kategorii. Ocena pozytywna, jeżeli oba wyniki są pozytywne."),
    "JPG": dict(tytul="Wyniki badania termowizyjnego", params=[], kopiuj=["dTd"],
                kol=[("nazwa", "Element", "obw"), ("Tmax", "T max [°C]", "n"), ("Tref", "T odniesienia [°C]", "n"), ("dT", "ΔT [K]", "c"),
                     ("dTd", "ΔT dop. [K]", "n"), OC, UW], licz=_licz_jpg,
                legenda="T max – najwyższa temperatura elementu, T odniesienia – temperatura elementu porównawczego, ΔT – przyrost temperatury. "
                        "Ocena pozytywna, jeżeli ΔT ≤ ΔT dop."),
    "BKR": dict(tytul="Badanie baterii kondensatorów", params=[], kopiuj=["odchd"],
                kol=[("nazwa", "Kondensator / stopień", "obw"), ("Q", "Q [kvar]", "n"), ("Cn", "C znam. [µF]", "n"), ("C", "C zmierz. [µF]", "n"),
                     ("odch", "Odchyłka [%]", "c"), ("odchd", "Odchyłka dop. [%]", "n"), OC, UW], licz=_licz_bkr,
                legenda="C – zmierzona pojemność, odchyłka = (C − C znam.) / C znam. · 100%. Ocena pozytywna, jeżeli odchyłka mieści się w dopuszczalnej."),
    "SPD": dict(tytul="Badanie ochronników przepięć", params=[],
                kol=[("nazwa", "Miejsce zainstalowania", "obw"), ("typ_a", "Typ SPD", "t"), ("kl", "Typ (klasa)", "l:T1|T2|T3|T1+T2"),
                     ("Uc", "Uc [V]", "t"), ("stan", "Stan / wskaźnik", "l:Sprawny|Uszkodzony"), OC, UW], licz=_licz_spd,
                legenda="Sprawdzenie ochronników przepięć (PN-HD 60364-5-53). Ocena pozytywna, jeżeli ochronnik jest sprawny."),
    "ELV": dict(tytul="Bardzo niskie napięcie", params=[], kopiuj=["Ud", "Risow"],
                kol=[("nazwa", "Obwód", "obw"), ("rodz", "Rodzaj", "l:SELV|PELV|FELV"), ("U", "U [V]", "n"), ("Ud", "U dop. [V]", "n"),
                     ("Riso", "Riso [MΩ]", "n"), ("Risow", "Riso wym. [MΩ]", "n"), OC, UW], licz=_licz_elv,
                legenda="U – zmierzone napięcie obwodu, Riso – rezystancja izolacji (SELV/PELV: ≥ 0,5 MΩ przy 250 V). "
                        "Ocena pozytywna, jeżeli U ≤ U dop. i Riso ≥ Riso wym."),
    "ISO": dict(tytul="Izolacja ochronna", params=[UP], kopiuj=["Risow"],
                kol=[("nazwa", "Urządzenie", "obw"), ("obud", "Obudowa", "l:Bez uszkodzeń|Uszkodzona"), ("Riso", "Riso [MΩ]", "n"),
                     ("Risow", "Riso wym. [MΩ]", "n"), OC, UW], licz=_licz_iso,
                legenda="Sprawdzenie izolacji podwójnej lub wzmocnionej. Ocena pozytywna, jeżeli obudowa jest bez uszkodzeń, a Riso ≥ Riso wym."),
    "SEP": dict(tytul="Separacja elektryczna", params=[UP], kopiuj=["Ud", "Risow"],
                kol=[("nazwa", "Obwód", "obw"), ("tr", "Źródło separacji", "t"), ("U", "U wtórne [V]", "n"), ("Ud", "U dop. [V]", "n"),
                     ("Riso", "Riso [MΩ]", "n"), ("Risow", "Riso wym. [MΩ]", "n"), OC, UW], licz=_licz_elv,
                legenda="Sprawdzenie separacji elektrycznej (PN-HD 60364-4-41): napięcie obwodu separowanego nie większe niż 500 V oraz rezystancja "
                        "izolacji nie mniejsza od wymaganej. Ocena pozytywna, jeżeli oba warunki są spełnione."),
}
for _k, _v in TYPY_DODATKOWE.items():
    _v.setdefault("skrot", "RI-PODL" if _k == "PODL" else _k)
    TYPY[_k] = _v

# RI-TNS / RI-TNC / RI-TT: układ jest już w skrócie – nie powtarzaj go na końcu nazwy (drzewo, wydruk, strona tytułowa)
for _k in ("RI-TNS", "RI-TNC", "RI-TT"):
    _u = _k.split("-", 1)[1]
    if TYPY[_k]["tytul"].endswith(" " + _u):
        TYPY[_k]["tytul"] = TYPY[_k]["tytul"][:-len(_u) - 1]

KOLEJNOSC_TYPOW = ["OGL", "SWZ", "SWZL", "ODBRCD", "RCD", "RI-TNS", "RI-TNC", "RI-TT", "RI-ZWAR", "KABLE", "KABLESTER", "PNK", "RIURZ",
                   "UZIOM", "ODGR", "Ro", "OSW", "OSWE", "OSWL", "OSWT", "PAT", "ENARZ", "SPAW", "PV", "TR", "POCHR", "USZK", "DOK",
                   "SPR", "STYCZ", "WYL", "RLO", "PODL", "U-KROK", "U-DOT", "RWEZY", "PPE", "AKU", "LAN", "JPG", "BKR", "SPD", "ELV", "ISO", "SEP"]
MENU_POMIAROW = [
    (None, ["OGL"]),
    ("Badanie skuteczności ochrony przeciwporażeniowej", ["SWZ", "SWZL", "ODBRCD"]),
    (None, ["RCD"]),
    ("Badanie stanu rezystancji izolacji", ["RI-TNS", "RI-TNC", "RI-TT", "RI-ZWAR", "KABLE", "KABLESTER", "PNK", "RIURZ"]),
    ("Badanie uziemień", ["UZIOM", "ODGR", "Ro"]),
    ("Badanie natężenia oświetlenia", ["OSW", "OSWE", "OSWL", "OSWT"]),
    ("Badanie urządzeń elektrycznych", ["PAT", "ENARZ", "SPAW"]),
    (None, ["PV"]),
    (None, ["TR"]),
    (None, ["POCHR"]),
    (None, ["USZK"]),
    (None, ["DOK"]),
    ("Więcej protokołów", ["SPR", "STYCZ", "WYL", "RLO", "PODL", "U-KROK", "U-DOT", "RWEZY", "PPE", "AKU", "LAN", "JPG", "BKR",
                           "SPD", "ELV", "ISO", "SEP"]),
]


def oblicz(typ, params, d):
    """Uzupełnia pola wyliczane w słowniku d (wiersz pomiaru)."""
    p = params or {}
    t_def = TYPY.get(typ, {})
    if "licz" in t_def:
        wynik = t_def["licz"](p, d)
        if wynik is not None:
            _ustaw_ocene_auto(d, wynik)
        return d
    if typ in TYPY_DODATKOWE and not typ.startswith("RI-"):
        return d  # ocena wybierana ręcznie
    if typ == "SWZ":
        ia, u0, wk = num(d.get("Ia")), num(p.get("U0")), num(p.get("Wk")) or 1
        d["Zs"] = round(u0 / (ia * wk), 2) if ia and u0 else None
        z = num(d.get("Zsz"))
        _ustaw_ocene_auto(d, "" if z is None or d["Zs"] is None else ("Tak" if z <= d["Zs"] else "Nie"))
    elif typ.startswith("RI-"):
        up = num(p.get("Up")) or 500
        d["Rw"] = 0.5 if up <= 250 else 1.0
        vals = [num(d.get(k[0])) for k in TYPY[typ]["kol"] if k[2] == "n"]
        vals = [v for v in vals if v is not None]
        _ustaw_ocene_auto(d, "" if not vals else ("Tak" if min(vals) >= d["Rw"] else "Nie"))
    elif typ == "RCD":
        r = str(d.get("rodz") or "")
        d["tAd"] = 500 if "S" in r.upper() else 300
        i_n, ia, ta = num(d.get("In")), num(d.get("IA")), num(d.get("tA"))
        if i_n is None or (ia is None and ta is None):
            _ustaw_ocene_auto(d, "")
        else:
            ok = (ia is None or 0.5 * i_n <= ia <= i_n) and (ta is None or ta <= d["tAd"])
            _ustaw_ocene_auto(d, "Tak" if ok else "Nie")
    elif typ in ("ODGR", "UZIOM"):
        kr = num(p.get("kr")) or 1.0
        d["kr"] = f"{kr:.1f}".replace(".", ",")  # jak w PROTON+: 1,0 / 1,6
        ruz = num(d.get("Ruz"))
        d["Ru"] = round(ruz * kr, 2) if ruz is not None else None
        rw = num(d.get("Rw"))
        if d["Ru"] is None and rw is not None:
            _ustaw_ocene_auto(d, "Nie")  # złącze / uziom bez pomiaru = ocena negatywna (jak w PROTON+)
        elif d["Ru"] is None or rw is None:
            _ustaw_ocene_auto(d, "")
        else:
            ok = d["Ru"] <= rw and (typ == "UZIOM" or d.get("ciag", "Tak") != "Nie")
            _ustaw_ocene_auto(d, "Tak" if ok else "Nie")
    elif typ == "POCHR":
        r, rd = num(d.get("R")), num(d.get("Rd"))
        _ustaw_ocene_auto(d, "" if r is None or rd is None else ("Tak" if r <= rd else "Nie"))
    elif typ == "OGL":
        _ustaw_ocene_auto(d, d.get("wynik") or "")
    return d


RW_START = {"ODGR": 30, "UZIOM": 10}


def rw_domyslne(typ):
    """Wymagana rezystancja Rw dla nowego wiersza: ostatnio wpisana w programie, na start jak w PROTON+."""
    v = wczytaj_ustawienia().get("rw_" + typ)
    v = v if isinstance(v, (int, float)) else RW_START.get(typ, 10)
    return int(v) if float(v).is_integer() else v

OPISY_KOLUMN = {
    "Lp": "Liczba porządkowa", "nazwa": "Nazwa badanego obwodu", "typ": "Typ zabezpieczenia nadprądowego",
    "In": "Prąd znamionowy zabezpieczenia", "Ia": "Prąd zapewniający samoczynne wyłączenie w wymaganym czasie",
    "ta": "Maksymalny czas wyłączenia", "Zsz": "Zmierzona impedancja pętli zwarcia",
    "Zs": "Dopuszczalna impedancja pętli zwarcia: Zs = U0 / (Wk · Ia)", "ocena": "Ocena wyniku pomiaru",
    "uw": "Uwagi do pomiaru", "rodz": "Rodzaj wyłącznika (AC, A, F, B; S – selektywny)", "IA": "Zmierzony prąd zadziałania",
    "tA": "Zmierzony czas zadziałania", "tAd": "Dopuszczalny czas zadziałania", "Ruz": "Zmierzona rezystancja uziemienia",
    "kr": "Współczynnik sezonowych zmian rezystywności gruntu", "Ru": "Rezystancja uziemienia po przeliczeniu: Ru = Ruz · kr",
    "ciag": "Ciągłość przewodów", "R": "Zmierzona rezystancja przewodu ochronnego / połączenia wyrównawczego",
    "Rd": "Dopuszczalna rezystancja", "wynik": "Wynik oględzin",
    ("RCD", "typ"): "Typ wyłącznika różnicowoprądowego", ("RCD", "In"): "Znamionowy prąd różnicowy IΔn",
    ("ODGR", "Rw"): "Wymagana (dopuszczalna) rezystancja uziemienia", ("UZIOM", "Rw"): "Wymagana (dopuszczalna) rezystancja uziemienia",
    ("OGL", "nazwa"): "Co sprawdzono podczas oględzin", ("POCHR", "nazwa"): "Nazwa obwodu lub elementu",
}


def opis_kolumny(typ, k, etykieta):
    if (typ, k) in OPISY_KOLUMN:
        return OPISY_KOLUMN[(typ, k)]
    if k.startswith("RL") or k == "RN-PE":
        return "Rezystancja izolacji " + k
    if k == "Rw":
        return "Minimalna wymagana rezystancja izolacji"
    return OPISY_KOLUMN.get(k, etykieta)


def naglowek_2_linie(etykieta):
    return etykieta.replace(" [", "\n[")


class DymkiNaglowkow(QObject):
    """Dla wszystkich tabel w programie: dymek z pełną nazwą kolumny, gdy nagłówek nie ma własnego opisu."""
    def eventFilter(self, obj, ev):
        from PySide6.QtCore import QEvent
        from PySide6.QtWidgets import QToolTip
        if ev.type() == QEvent.Wheel:
            from PySide6.QtWidgets import QAbstractSpinBox
            if isinstance(obj, (QComboBox, QAbstractSpinBox)) and not obj.hasFocus():
                ev.ignore(); return True
        if ev.type() in (QEvent.Show, QEvent.Hide) and isinstance(obj, QDialog) and _pamietaj_okno(obj):
            klucz = "okno_" + type(obj).__name__ + "|" + obj.windowTitle()
            if ev.type() == QEvent.Show and not obj.property("_geo_ok"):
                obj.setProperty("_geo_ok", True)
                g = wczytaj_ustawienia().get("okna", {}).get(klucz)
                if g:
                    from PySide6.QtCore import QByteArray
                    obj.restoreGeometry(QByteArray.fromBase64(g.encode()))
                    msh = obj.minimumSizeHint()
                    if obj.width() < msh.width() or obj.height() < msh.height():
                        obj.resize(max(obj.width(), msh.width()), max(obj.height(), msh.height()))
                    _na_ekranie(obj)
            elif ev.type() == QEvent.Hide and obj.property("_geo_ok"):
                u = wczytaj_ustawienia()
                u.setdefault("okna", {})[klucz] = bytes(obj.saveGeometry().toBase64()).decode()
                zapisz_ustawienia(u)
        if ev.type() == QEvent.Show:
            if isinstance(obj, QDialogButtonBox):
                _spolszcz_przyciski(obj)
            elif isinstance(obj, QTableWidget) and not obj.property("_szer_ok"):
                obj.setProperty("_szer_ok", True)
                _kolumny_wg_naglowkow(obj)
        if ev.type() == QEvent.ToolTip:
            hv = obj.parent()
            if isinstance(hv, QHeaderView) and hv.model() is not None:
                poz = ev.pos()
                i = hv.logicalIndexAt(poz.x() if hv.orientation() == Qt.Horizontal else poz.y())
                if i >= 0:
                    tip = hv.model().headerData(i, hv.orientation(), Qt.ToolTipRole)
                    if not tip:
                        tip = hv.model().headerData(i, hv.orientation(), Qt.DisplayRole)
                    if tip:
                        QToolTip.showText(ev.globalPos(), str(tip).replace("\n", " "), obj)
                        return True
        return False

PRZYCISKI_PL = {"Close": "Zamknij", "Cancel": "Anuluj", "Yes": "Tak", "No": "Nie", "Save": "Zapisz",
                "Apply": "Zastosuj", "Discard": "Odrzuć", "Open": "Otwórz", "Reset": "Przywróć", "Help": "Pomoc",
                "&Yes": "&Tak", "&No": "&Nie", "&Cancel": "&Anuluj", "&Close": "&Zamknij", "&Save": "&Zapisz"}


def _pamietaj_okno(d):
    """Okna programu zapamiętują rozmiar i położenie; krótkie okienka (komunikaty, wybór pliku) – nie."""
    from PySide6.QtWidgets import QInputDialog, QFileDialog, QColorDialog, QFontDialog, QProgressDialog
    return not isinstance(d, (QMessageBox, QInputDialog, QFileDialog, QColorDialog, QFontDialog, QProgressDialog))


def _na_ekranie(okno):
    """Gdy zapamiętane miejsce jest poza ekranem (np. odłączony drugi monitor) – przenieś na główny ekran."""
    ekr = QGuiApplication.screenAt(okno.geometry().center())
    if ekr is None:
        g = QGuiApplication.primaryScreen().availableGeometry()
        okno.resize(min(okno.width(), g.width()), min(okno.height(), g.height()))
        okno.move(g.center() - okno.rect().center())


def _spolszcz_przyciski(bb):
    """Standardowe przyciski Qt (Close, Cancel, Yes…) po polsku – także gdy brak plików tłumaczeń Qt."""
    for b in bb.buttons():
        t = b.text()
        if t in PRZYCISKI_PL:
            b.setText(PRZYCISKI_PL[t])


def _kolumny_wg_naglowkow(t):
    """Kolumna nie węższa niż jej nagłówek (żeby nie ucinało „Następne badanie” itp.)."""
    hv = t.horizontalHeader()
    fm = hv.fontMetrics()
    for i in range(t.columnCount()):
        if hv.isSectionHidden(i) or hv.sectionResizeMode(i) in (QHeaderView.Stretch, QHeaderView.ResizeToContents):
            continue
        it = t.horizontalHeaderItem(i)
        txt = it.text() if it else ""
        w = max((fm.horizontalAdvance(x) for x in txt.split("\n")), default=0) + 24
        if txt and hv.sectionSize(i) < w:
            hv.resizeSection(i, w)


# ============================================================ POMOCNICZE WIDŻETY
def q2s(qd):
    return qd.toString("yyyy-MM-dd")

def s2q(s):
    d = QDate.fromString(s or "", "yyyy-MM-dd")
    return d if d.isValid() else QDate.currentDate()

def fmt_data(s):
    d = QDate.fromString(s or "", "yyyy-MM-dd")
    return d.toString("dd.MM.yyyy") if d.isValid() else (s or "")

def btn(tekst, slot=None, ikona=None):
    b = QPushButton(tekst)
    if ikona is not None:
        b.setIcon(QApplication.style().standardIcon(ikona))
    if slot:
        b.clicked.connect(slot)
    return b

def pytaj(rodzic, tekst):
    return QMessageBox.question(rodzic, APP, tekst) == QMessageBox.Yes


class Wybor(QDialog):
    """Okienko wyboru z listy z wyszukiwaniem (i opcjonalnym dodawaniem do kartoteki)."""
    def __init__(self, rodzic, tytul, kolumny, wiersze, dodaj=None, wiele=False):
        super().__init__(rodzic)
        self.setWindowTitle(tytul)
        self.resize(760, 520)
        self.wiersze, self.dodaj = wiersze, dodaj
        lay = QVBoxLayout(self)
        self.szukaj = QLineEdit(); self.szukaj.setPlaceholderText("Szukaj…")
        self.szukaj.textChanged.connect(self.filtruj)
        lay.addWidget(self.szukaj)
        self.t = QTableWidget(0, len(kolumny))
        self.t.setHorizontalHeaderLabels(kolumny)
        self.t.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.t.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.t.setSelectionMode(QAbstractItemView.ExtendedSelection if wiele else QAbstractItemView.SingleSelection)
        self.t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.t.doubleClicked.connect(self.accept)
        lay.addWidget(self.t)
        dol = QHBoxLayout()
        if dodaj:
            dol.addWidget(btn("Dodaj nowy…", self.nowy))
        dol.addStretch()
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept); bb.rejected.connect(self.reject)
        dol.addWidget(bb)
        lay.addLayout(dol)
        self.wypelnij()
        self.szukaj.setFocus()

    def wypelnij(self):
        self.t.setRowCount(len(self.wiersze))
        for i, (klucz, wart) in enumerate(self.wiersze):
            for j, v in enumerate(wart):
                it = QTableWidgetItem("" if v is None else str(v))
                it.setData(Qt.UserRole, klucz)
                self.t.setItem(i, j, it)
        if self.wiersze:
            self.t.selectRow(0)

    def filtruj(self, s):
        s = s.lower()
        for i in range(self.t.rowCount()):
            txt = " ".join((self.t.item(i, j).text() if self.t.item(i, j) else "") for j in range(self.t.columnCount()))
            self.t.setRowHidden(i, s not in txt.lower())

    def nowy(self):
        r = self.dodaj(self)
        if r:
            self.wiersze = r
            self.wypelnij()
            self.t.selectRow(len(self.wiersze) - 1)

    def wybrane(self):
        rows = sorted({i.row() for i in self.t.selectedIndexes()})
        return [self.t.item(r, 0).data(Qt.UserRole) for r in rows if not self.t.isRowHidden(r)]


class EdytorFormularza(QDialog):
    """Prosty formularz pól (etykieta, klucz, rodzaj)."""
    def __init__(self, rodzic, tytul, pola, wartosci=None):
        super().__init__(rodzic)
        self.setWindowTitle(tytul)
        self.setMinimumWidth(520)
        self.pola = pola
        w = wartosci or {}
        f = QFormLayout(self)
        self.ed = {}
        for etyk, klucz, rodz in pola:
            if rodz == "txt":
                e = QPlainTextEdit(w.get(klucz) or ""); e.setMinimumHeight(220)
            elif rodz == "data":
                # pusta data = „brak” (np. miernik bez wpisanej daty wzorcowania) – przycisk „Usuń datę”
                e = QDateEdit(); e.setCalendarPopup(True); e.setDisplayFormat("dd.MM.yyyy")
                e.setMinimumDate(QDate(1900, 1, 1)); e.setSpecialValueText("— brak —")
                d0 = QDate.fromString(w.get(klucz) or "", "yyyy-MM-dd")
                e.setDate(d0 if d0.isValid() else e.minimumDate())
                hb = QWidget(); hl = QHBoxLayout(hb); hl.setContentsMargins(0, 0, 0, 0); hl.addWidget(e, 1)
                hl.addWidget(btn("Usuń datę", lambda _=False, e=e: e.setDate(e.minimumDate()), QStyle.SP_DialogResetButton))
                self.ed[klucz] = e
                f.addRow(etyk, hb)
                continue
            elif isinstance(rodz, list):
                e = QComboBox(); e.setEditable(True); e.addItems(rodz); e.setCurrentText(w.get(klucz) or "")
            else:
                e = QLineEdit(w.get(klucz) or "")
            self.ed[klucz] = e
            f.addRow(etyk, e)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept); bb.rejected.connect(self.reject)
        f.addRow(bb)

    def wynik(self):
        r = {}
        for etyk, klucz, rodz in self.pola:
            e = self.ed[klucz]
            if isinstance(e, QPlainTextEdit):
                r[klucz] = e.toPlainText()
            elif isinstance(e, QDateEdit):
                r[klucz] = "" if e.date() == e.minimumDate() else q2s(e.date())
            elif isinstance(e, QComboBox):
                r[klucz] = e.currentText()
            else:
                r[klucz] = e.text().strip()
        return r

# ============================================================ NAZWY OBWODÓW
def typy_do_wyboru():
    return ["GRUPA"] + KOLEJNOSC_TYPOW


class DialogObwodu(QDialog):
    def __init__(self, rodzic, nazwa="", typy="", domyslny_typ=None):
        super().__init__(rodzic)
        self.setWindowTitle("Nazwa obwodu")
        lay = QVBoxLayout(self)
        f = QFormLayout(); self.nazwa = QLineEdit(nazwa); f.addRow("Nazwa", self.nazwa); lay.addLayout(f)
        g = QGroupBox("Dotyczy pomiarów (nic nie zaznaczone = wszystkie)"); gl = QGridLayout(g)
        wyb = [t for t in (typy or "").split(",") if t]
        if not typy and domyslny_typ:
            wyb = [domyslny_typ]
        self.cb = {}
        for i, t in enumerate(typy_do_wyboru()):
            c = QCheckBox("Grupa (np. Łazienka)" if t == "GRUPA" else t); c.setChecked(t in wyb)
            gl.addWidget(c, i // 4, i % 4); self.cb[t] = c
        lay.addWidget(g)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept); bb.rejected.connect(self.reject); lay.addWidget(bb)

    def wynik(self):
        return self.nazwa.text().strip(), ",".join(t for t, c in self.cb.items() if c.isChecked())


class OknoObwodow(QDialog):
    """Kartoteka nazw obwodów; z parametrem typ – okno wyboru filtrowane wg rodzaju pomiaru."""
    def __init__(self, rodzic, db, typ=None, wiele=False):
        super().__init__(rodzic)
        self.db, self.typ = db, typ
        self.setWindowTitle("Nazwy badanych obwodów" + (" – grupy" if typ == "GRUPA" else f" – {typ}" if typ else ""))
        self.resize(720, 600)
        lay = QVBoxLayout(self)
        h = QHBoxLayout()
        self.sz = QLineEdit(); self.sz.setPlaceholderText("Szukaj…"); self.sz.textChanged.connect(self.odswiez); h.addWidget(self.sz)
        h.addWidget(QLabel("Pokaż:"))
        self.filtr = QComboBox()
        opcje = []
        if typ:
            opcje.append(("grupy" if typ == "GRUPA" else f"tylko {typ}", typ))
        opcje.append(("wszystkie nazwy", "*"))
        opcje += [(f"tylko {t}", t) for t in typy_do_wyboru() if t != typ and t != "GRUPA"]
        if typ != "GRUPA":
            opcje.append(("grupy", "GRUPA"))
        opcje.append(("bez przypisania", ""))
        for etyk, kl in opcje:
            self.filtr.addItem(etyk, kl)
        self.filtr.currentIndexChanged.connect(self.odswiez)
        h.addWidget(self.filtr)
        lay.addLayout(h)
        self.t = QTableWidget(0, 2); self.t.setHorizontalHeaderLabels(["Nazwa obwodu", "Dotyczy pomiarów"])
        self.t.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch); self.t.setColumnWidth(1, 240)
        self.t.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.t.setSelectionMode(QAbstractItemView.ExtendedSelection if (wiele or not typ) else QAbstractItemView.SingleSelection)
        self.t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.t.doubleClicked.connect(self.accept if typ else self.edytuj)
        lay.addWidget(self.t)
        if wiele:
            lay.addWidget(QLabel("Możesz zaznaczyć kilka nazw naraz (Ctrl lub Shift + klik) – każda doda osobny wiersz."))
        h = QHBoxLayout()
        h.addWidget(btn("Dodaj nowy…", self.dodaj, QStyle.SP_FileIcon)); h.addWidget(btn("Edytuj…", self.edytuj))
        h.addWidget(btn("Usuń", self.usun, QStyle.SP_TrashIcon)); h.addStretch()
        if typ:
            bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel); bb.accepted.connect(self.accept); bb.rejected.connect(self.reject)
        else:
            bb = QDialogButtonBox(QDialogButtonBox.Close); bb.rejected.connect(self.reject)
        h.addWidget(bb); lay.addLayout(h)
        self.odswiez()
        if typ and typ != "GRUPA" and self.t.rowCount() == 0:
            # brak nazw przypisanych do tego pomiaru – pokaż wszystkie, żeby było z czego wybrać
            self.filtr.setCurrentIndex(self.filtr.findData("*"))
        self.sz.setFocus()

    def odswiez(self, *_):
        s = self.sz.text().lower()
        pok = []
        for r in self.db.q("SELECT * FROM obwody ORDER BY nazwa COLLATE NOCASE"):
            typy = [t for t in (r["typy"] or "").split(",") if t]
            if s and s not in (r["nazwa"] or "").lower():
                continue
            f = self.filtr.currentData()
            if f == "":
                if typy:
                    continue
            elif f != "*" and f not in typy:
                continue
            pok.append((r, typy))
        self.t.setRowCount(len(pok))
        for i, (r, typy) in enumerate(pok):
            a = QTableWidgetItem(r["nazwa"]); a.setData(Qt.UserRole, r["id"])
            b = QTableWidgetItem(", ".join("grupa" if t == "GRUPA" else t for t in typy) or "wszystkie")
            b.setForeground(QBrush(QColor("#666")))
            self.t.setItem(i, 0, a); self.t.setItem(i, 1, b)
        if pok:
            self.t.selectRow(0)

    def akt(self):
        r = self.t.currentRow()
        return self.t.item(r, 0).data(Qt.UserRole) if r >= 0 and self.t.item(r, 0) else None

    def dodaj(self):
        d = DialogObwodu(self, self.sz.text().strip(), "", self.typ)
        if d.exec():
            n, t = d.wynik()
            if n:
                self.db.x("INSERT INTO obwody(nazwa,typy) VALUES(?,?)", (n, t))
                self.sz.clear(); self.odswiez()
                for i in range(self.t.rowCount()):
                    if self.t.item(i, 0).text() == n:
                        self.t.selectRow(i); break

    def zaznaczone_id(self):
        rows = sorted({x.row() for x in self.t.selectedIndexes()})
        return [self.t.item(r, 0).data(Qt.UserRole) for r in rows]

    def edytuj(self, *_):
        ids = self.zaznaczone_id()
        if len(ids) > 1:
            return self.edytuj_hurtem(ids)
        o = self.akt()
        if not o:
            return
        r = self.db.q1("SELECT * FROM obwody WHERE id=?", (o,))
        d = DialogObwodu(self, r["nazwa"], r["typy"] or "")
        if d.exec():
            n, t = d.wynik()
            self.db.x("UPDATE obwody SET nazwa=?, typy=? WHERE id=?", (n, t, o)); self.odswiez()

    def edytuj_hurtem(self, ids):
        d = QDialog(self); d.setWindowTitle(f"Zmiana przypisania – {len(ids)} nazw")
        lay = QVBoxLayout(d)
        lay.addWidget(QLabel("Przy każdym pomiarze kliknij, aż pokaże się to, co chcesz:\n"
                             "☑ dodaj do wszystkich zaznaczonych   ☐ usuń ze wszystkich   ▪ bez zmian"))
        g = QGridLayout(); cb = {}
        for i, t in enumerate(typy_do_wyboru()):
            c = QCheckBox("Grupa (np. Łazienka)" if t == "GRUPA" else t); c.setTristate(True); c.setCheckState(Qt.PartiallyChecked)
            g.addWidget(c, i // 4, i % 4); cb[t] = c
        lay.addLayout(g)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel); bb.accepted.connect(d.accept); bb.rejected.connect(d.reject)
        lay.addWidget(bb)
        if not d.exec():
            return
        for o in ids:
            r = self.db.q1("SELECT typy FROM obwody WHERE id=?", (o,))
            typy = [t for t in (r["typy"] or "").split(",") if t]
            for t, c in cb.items():
                if c.checkState() == Qt.Checked and t not in typy:
                    typy.append(t)
                elif c.checkState() == Qt.Unchecked and t in typy:
                    typy.remove(t)
            typy = [t for t in typy_do_wyboru() if t in typy]
            self.db.c.execute("UPDATE obwody SET typy=? WHERE id=?", (",".join(typy), o))
        self.db.c.commit(); self.odswiez()

    def usun(self):
        ids = self.zaznaczone_id()
        if ids and pytaj(self, f"Usunąć zaznaczone nazwy z listy ({len(ids)})? (Wpisane już pomiary zostają.)"):
            for o in ids:
                self.db.c.execute("DELETE FROM obwody WHERE id=?", (o,))
            self.db.c.commit(); self.odswiez()

    def wybrane(self):
        rows = sorted({x.row() for x in self.t.selectedIndexes()})
        return [self.t.item(r, 0).text() for r in rows]


# ============================================================ KARTOTEKI
KARTOTEKI = {
    "mierniki": ("Mierniki", "mierniki", [("Typ", "typ", ["Miernik impedancji pętli zwarcia", "Miernik rezystancji izolacji",
                 "Miernik wielofunkcyjny", "Miernik rezystancji uziemienia", "Miernik RCD", "Luksomierz"]),
                 ("Nazwa miernika", "nazwa", "s"), ("Numer seryjny", "numer", "s"), ("Ważne wzorcowanie do", "wazny_do", "data")]),
    "wykonawcy": ("Wykonawcy pomiarów", "wykonawcy", [("Imię i nazwisko", "nazwisko", "s"), ("Funkcja", "funkcja", "s"),
                  ("Świadectwo E (eksploatacja)", "swiad_e", "s"), ("Świadectwo D (dozór)", "swiad_d", "s")]),
    "obwody": ("Nazwy obwodów", "obwody", [("Nazwa obwodu", "nazwa", "s")]),
    "orzeczenia": ("Orzeczenia", "orzeczenia", [("Orzeczenie", "tekst", "s")]),
    "uwagi_obwodow": ("Kartoteka uwag do pomiarów", "uwagi_obwodow", [("Treść uwagi", "tekst", "s")]),
    "rodzaje": ("Rodzaje protokołów", "rodzaje", [("Rodzaj", "nazwa", "s")]),
    "szablony": ("Szablony dokumentów (normy)", "szablony", [("Tytuł", "tytul", "s"), ("Dotyczy pomiarów", "typy", [r for r, _ in RODZ_DOK]), ("Treść", "tresc", "txt")]),
}

POLA_WYK = [("Imię i nazwisko", "nazwisko", "s"), ("Funkcja", "funkcja", "s"),
            ("Świadectwo E (eksploatacja)", "swiad_e", "s"), ("Świadectwo D (dozór)", "swiad_d", "s")]


class EdycjaWykonawcy(QDialog):
    def __init__(self, rodzic, db, wid=None):
        super().__init__(rodzic)
        self.db, self.wid = db, wid
        self.setWindowTitle("Wykonawca pomiarów")
        self.resize(640, 560)
        r = dict(db.q1("SELECT * FROM wykonawcy WHERE id=?", (wid,))) if wid else {}
        lay = QVBoxLayout(self); f = QFormLayout()
        self.ed = {}
        for etyk, k, _ in POLA_WYK:
            e = QLineEdit(r.get(k) or ""); self.ed[k] = e; f.addRow(etyk, e)
        self.dom = QCheckBox("Domyślny pomiarowiec – dodawany automatycznie do każdego nowego protokołu")
        self.dom.setChecked(bool(r.get("domyslny")))
        f.addRow(self.dom)
        lay.addLayout(f)
        g = QGroupBox("Pieczątka (obraz z pliku: skan lub zdjęcie, najlepiej PNG z przezroczystym tłem)"); gl = QHBoxLayout(g)
        self.pieczatka = r.get("pieczatka")
        self.podglad_p = QLabel(); self.podglad_p.setFixedSize(260, 110); self.podglad_p.setAlignment(Qt.AlignCenter)
        self.podglad_p.setStyleSheet("border:1px solid #bbb; background:white")
        gl.addWidget(self.podglad_p)
        v = QVBoxLayout(); v.addWidget(btn("Wybierz plik…", self.wybierz_pieczatke)); v.addWidget(btn("Usuń pieczątkę", self.usun_pieczatke)); v.addStretch()
        gl.addLayout(v); gl.addStretch()
        lay.addWidget(g)
        self.pokaz_pieczatke()
        lay.addWidget(QLabel("<b>Mierniki tego pomiarowca</b> (dodawane do protokołu razem z nim):"))
        self.lm = QListWidget()
        mam = {x["miernik_id"] for x in db.q("SELECT miernik_id FROM wyk_mierniki WHERE wyk_id=?", (wid,))} if wid else set()
        for m in db.q("SELECT * FROM mierniki ORDER BY typ"):
            it = QListWidgetItem(f'{m["nazwa"]}  –  {m["typ"]}  (nr {m["numer"]})')
            it.setData(Qt.UserRole, m["id"]); it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked if m["id"] in mam else Qt.Unchecked)
            self.lm.addItem(it)
        lay.addWidget(self.lm)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.zapisz); bb.rejected.connect(self.reject); lay.addWidget(bb)

    def pokaz_pieczatke(self):
        if self.pieczatka:
            im = QImage.fromData(bytes(self.pieczatka))
            self.podglad_p.setPixmap(QPixmap.fromImage(im).scaled(250, 100, Qt.KeepAspectRatio, Qt.SmoothTransformation))
        else:
            self.podglad_p.setPixmap(QPixmap()); self.podglad_p.setText("brak pieczątki")

    def wybierz_pieczatke(self):
        p, _ = QFileDialog.getOpenFileName(self, "Wybierz plik z pieczątką", os.path.expanduser("~"),
                                           "Obrazy (*.png *.jpg *.jpeg *.bmp *.gif *.tif *.tiff)")
        if not p:
            return
        im = QImage(p)
        if im.isNull():
            QMessageBox.warning(self, APP, "Nie udało się wczytać obrazu."); return
        if im.width() > 1200:
            im = im.scaledToWidth(1200, Qt.SmoothTransformation)
        ba = QByteArray(); buf = QBuffer(ba); buf.open(QIODevice.WriteOnly); im.save(buf, "PNG")
        self.pieczatka = bytes(ba); self.pokaz_pieczatke()

    def usun_pieczatke(self):
        self.pieczatka = None; self.pokaz_pieczatke()

    def zapisz(self):
        w = {k: e.text().strip() for k, e in self.ed.items()}
        if not w["nazwisko"]:
            QMessageBox.warning(self, APP, "Wpisz imię i nazwisko."); return
        if self.wid:
            self.db.x("UPDATE wykonawcy SET nazwisko=?,funkcja=?,swiad_e=?,swiad_d=?,domyslny=? WHERE id=?",
                      (w["nazwisko"], w["funkcja"], w["swiad_e"], w["swiad_d"], int(self.dom.isChecked()), self.wid))
        else:
            self.wid = self.db.x("INSERT INTO wykonawcy(nazwisko,funkcja,swiad_e,swiad_d,domyslny) VALUES(?,?,?,?,?)",
                                 (w["nazwisko"], w["funkcja"], w["swiad_e"], w["swiad_d"], int(self.dom.isChecked())))
        self.db.c.execute("UPDATE wykonawcy SET pieczatka=? WHERE id=?", (self.pieczatka, self.wid))
        self.db.c.execute("DELETE FROM wyk_mierniki WHERE wyk_id=?", (self.wid,))
        for i in range(self.lm.count()):
            it = self.lm.item(i)
            if it.checkState() == Qt.Checked:
                self.db.c.execute("INSERT INTO wyk_mierniki VALUES(?,?)", (self.wid, it.data(Qt.UserRole)))
        self.db.c.commit()
        self.accept()


class OknoWykonawcow(QDialog):
    def __init__(self, rodzic, db):
        super().__init__(rodzic)
        self.db = db
        self.setWindowTitle("Wykonawcy pomiarów")
        self.resize(900, 480)
        lay = QVBoxLayout(self)
        h = QHBoxLayout()
        h.addWidget(btn("Dodaj", self.dodaj, QStyle.SP_FileIcon)); h.addWidget(btn("Edytuj", self.edytuj))
        h.addWidget(btn("Usuń", self.usun, QStyle.SP_TrashIcon)); h.addStretch(); lay.addLayout(h)
        self.t = QTableWidget(0, 4); self.t.setHorizontalHeaderLabels(["Imię i nazwisko", "Funkcja", "Domyślny", "Mierniki"])
        self.t.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch); self.t.setColumnWidth(0, 220)
        self.t.setSelectionBehavior(QAbstractItemView.SelectRows); self.t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.t.doubleClicked.connect(self.edytuj)
        lay.addWidget(self.t)
        lay.addWidget(QLabel("Domyślny pomiarowiec i jego mierniki dodają się same do każdego nowego protokołu."))
        bb = QDialogButtonBox(QDialogButtonBox.Close); bb.rejected.connect(self.reject); lay.addWidget(bb)
        self.odswiez()

    def odswiez(self):
        rows = self.db.q("SELECT * FROM wykonawcy ORDER BY nazwisko COLLATE NOCASE")
        self.t.setRowCount(len(rows))
        for i, r in enumerate(rows):
            m = ", ".join(x["nazwa"] for x in self.db.q("SELECT m.nazwa FROM wyk_mierniki w JOIN mierniki m ON m.id=w.miernik_id WHERE w.wyk_id=?", (r["id"],)))
            for j, v in enumerate([r["nazwisko"], r["funkcja"], "✔ tak" if r["domyslny"] else "", m]):
                it = QTableWidgetItem(v or ""); it.setData(Qt.UserRole, r["id"]); self.t.setItem(i, j, it)

    def akt(self):
        r = self.t.currentRow()
        return self.t.item(r, 0).data(Qt.UserRole) if r >= 0 and self.t.item(r, 0) else None

    def dodaj(self):
        if EdycjaWykonawcy(self, self.db).exec():
            self.odswiez()

    def edytuj(self, *_):
        w = self.akt()
        if w and EdycjaWykonawcy(self, self.db, w).exec():
            self.odswiez()

    def usun(self):
        w = self.akt()
        if w and pytaj(self, "Usunąć wykonawcę z kartoteki? (Protokoły zostają.)"):
            self.db.x("DELETE FROM wyk_mierniki WHERE wyk_id=?", (w,)); self.db.x("DELETE FROM wykonawcy WHERE id=?", (w,)); self.odswiez()


class OknoKartoteki(QDialog):
    def __init__(self, rodzic, db, klucz):
        super().__init__(rodzic)
        self.db = db
        self.tytul, self.tab, self.pola = KARTOTEKI[klucz]
        self.setWindowTitle(self.tytul)
        self.resize(900, 560)
        lay = QVBoxLayout(self)
        gora = QHBoxLayout()
        gora.addWidget(btn("Dodaj", self.dodaj, QStyle.SP_FileIcon))
        gora.addWidget(btn("Edytuj", self.edytuj, QStyle.SP_FileDialogDetailedView))
        gora.addWidget(btn("Usuń", self.usun, QStyle.SP_TrashIcon))
        if self.tab == "szablony":
            gora.addWidget(btn("Przywróć wbudowane szablony", self.przywroc, QStyle.SP_BrowserReload))
        gora.addStretch()
        self.sz = QLineEdit(); self.sz.setPlaceholderText("Szukaj…"); self.sz.textChanged.connect(self.filtr)
        gora.addWidget(self.sz)
        lay.addLayout(gora)
        widoczne = [p for p in self.pola if p[2] != "txt"]
        self.widoczne = widoczne
        self.t = QTableWidget(0, len(widoczne))
        self.t.setHorizontalHeaderLabels([p[0] for p in widoczne])
        self.t.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.t.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.t.doubleClicked.connect(self.edytuj)
        lay.addWidget(self.t)
        bb = QDialogButtonBox(QDialogButtonBox.Close); bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self.odswiez()

    def odswiez(self):
        rows = self.db.q(f"SELECT * FROM {self.tab} ORDER BY " + self.widoczne[0][1] + " COLLATE NOCASE")
        self.t.setRowCount(len(rows))
        for i, r in enumerate(rows):
            for j, p in enumerate(self.widoczne):
                it = QTableWidgetItem(r[p[1]] or "")
                it.setData(Qt.UserRole, r["id"])
                self.t.setItem(i, j, it)
        self.filtr(self.sz.text())

    def filtr(self, s):
        s = s.lower()
        for i in range(self.t.rowCount()):
            txt = " ".join(self.t.item(i, j).text() for j in range(self.t.columnCount()))
            self.t.setRowHidden(i, s not in txt.lower())

    def akt_id(self):
        r = self.t.currentRow()
        return self.t.item(r, 0).data(Qt.UserRole) if r >= 0 else None

    def dodaj(self):
        d = EdytorFormularza(self, "Dodaj – " + self.tytul, self.pola)
        if d.exec():
            w = d.wynik()
            k = list(w)
            self.db.x(f"INSERT INTO {self.tab}({','.join(k)}) VALUES({','.join('?' * len(k))})", [w[x] for x in k])
            self.odswiez()

    def edytuj(self):
        i = self.akt_id()
        if i is None:
            return
        r = dict(self.db.q1(f"SELECT * FROM {self.tab} WHERE id=?", (i,)))
        d = EdytorFormularza(self, "Edycja – " + self.tytul, self.pola, r)
        if d.exec():
            w = d.wynik()
            self.db.x(f"UPDATE {self.tab} SET {','.join(k + '=?' for k in w)} WHERE id=?", list(w.values()) + [i])
            self.odswiez()

    def przywroc(self):
        """Dodaje z powrotem wbudowane akty, normy i opisy badań (te, których brakuje). Twoich szablonów nie rusza."""
        import hashlib
        tresc = szablon_ogolny()
        r = self.db.q1("SELECT id FROM szablony WHERE tytul=?", (TYTUL_OGOLNY,))
        if r:
            if not pytaj(self, f"Szablon „{TYTUL_OGOLNY}” już jest. Podmienić jego treść na wbudowaną (aktualną)?"):
                return
            self.db.x("UPDATE szablony SET tresc=?, typy=?, domyslny=1 WHERE id=?", (tresc, "Ogólne (wszystkie pomiary)", r["id"]))
        else:
            self.db.x("INSERT INTO szablony(tytul,tresc,typy,domyslny) VALUES(?,?,?,1)", (TYTUL_OGOLNY, tresc, "Ogólne (wszystkie pomiary)"))
        self.db.x("INSERT OR REPLACE INTO meta VALUES(?,?)",
                  ("szablon_" + TYTUL_OGOLNY, hashlib.sha1(tresc.strip().encode("utf-8")).hexdigest()))
        self.odswiez()
        QMessageBox.information(self, APP, f"Przywrócono szablon „{TYTUL_OGOLNY}” (akty prawne, normy i opisy badań).\n"
                                "Nowe protokoły dostaną go automatycznie. W gotowym protokole: Dokumenty dodatkowe → Dodaj z szablonu…")

    def usun(self):
        i = self.akt_id()
        if i is not None and pytaj(self, "Usunąć zaznaczoną pozycję z kartoteki?"):
            self.db.x(f"DELETE FROM {self.tab} WHERE id=?", (i,))
            self.odswiez()


POLA_ZLEC = [("Nazwa", "nazwa", "s"), ("Ulica i nr", "ulica", "s"), ("Kod pocztowy", "kod", "s"), ("Poczta", "poczta", "s"),
             ("Telefon", "telefon", "s"), ("E-mail", "email", "s"), ("NIP", "nip", "s")]
POLA_OBIEKT = [("Nazwa obiektu", "nazwa", "s"), ("Lokalizacja (adres)", "lokalizacja", "s"), ("Uwagi", "uwagi", "s")]

def adres_zlec(r):
    if not r:
        return ""
    a = r["ulica"] or ""
    b = " ".join(x for x in [r["kod"] or "", r["poczta"] or ""] if x)
    return ", ".join(x for x in [a, b] if x)


class OknoZleceniodawcy(QDialog):
    """Zleceniodawcy (góra) i ich obiekty (dół). W trybie wyboru zwraca (zlec_id, obiekt_id)."""
    def __init__(self, rodzic, db, wybor=False):
        super().__init__(rodzic)
        self.db, self.wybor_tryb = db, wybor
        self.setWindowTitle("Zleceniodawcy i obiekty")
        self.resize(1100, 700)
        lay = QVBoxLayout(self)
        sp = QSplitter(Qt.Vertical)
        g = QWidget(); gl = QVBoxLayout(g); gl.setContentsMargins(0, 0, 0, 0)
        h = QHBoxLayout()
        h.addWidget(QLabel("<b>Zleceniodawcy</b>"))
        h.addWidget(btn("Dodaj", self.dodaj_z, QStyle.SP_FileIcon)); h.addWidget(btn("Edytuj", self.edytuj_z))
        h.addWidget(btn("Usuń", self.usun_z, QStyle.SP_TrashIcon)); h.addStretch()
        self.sz = QLineEdit(); self.sz.setPlaceholderText("Szukaj zleceniodawcy…"); self.sz.textChanged.connect(self.odswiez_z)
        h.addWidget(self.sz)
        gl.addLayout(h)
        self.tz = QTableWidget(0, 6)
        self.tz.setHorizontalHeaderLabels(["Nazwa firmy", "Ulica", "Kod", "Poczta", "Telefon", "E-mail"])
        self.tz.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tz.setSelectionBehavior(QAbstractItemView.SelectRows); self.tz.setSelectionMode(QAbstractItemView.SingleSelection)
        self.tz.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.tz.itemSelectionChanged.connect(self.odswiez_o)
        self.tz.doubleClicked.connect(self.edytuj_z)
        gl.addWidget(self.tz)
        sp.addWidget(g)
        d = QWidget(); dl = QVBoxLayout(d); dl.setContentsMargins(0, 0, 0, 0)
        h = QHBoxLayout()
        h.addWidget(QLabel("<b>Obiekty wybranego zleceniodawcy</b>"))
        h.addWidget(btn("Dodaj", self.dodaj_o, QStyle.SP_FileIcon)); h.addWidget(btn("Edytuj", self.edytuj_o))
        h.addWidget(btn("Usuń", self.usun_o, QStyle.SP_TrashIcon)); h.addStretch()
        dl.addLayout(h)
        self.to = QTableWidget(0, 4)
        self.to.setHorizontalHeaderLabels(["Nazwa obiektu", "Lokalizacja", "Ostatnie badanie", "Następne badanie"])
        self.to.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.to.setSelectionBehavior(QAbstractItemView.SelectRows); self.to.setSelectionMode(QAbstractItemView.SingleSelection)
        self.to.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.to.doubleClicked.connect(self.accept if wybor else self.edytuj_o)
        dl.addWidget(self.to)
        sp.addWidget(d)
        lay.addWidget(sp)
        if wybor:
            bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
            bb.button(QDialogButtonBox.Ok).setText("Wybierz")
            bb.accepted.connect(self.accept); bb.rejected.connect(self.reject)
            lay.addWidget(QLabel("Zaznacz zleceniodawcę i obiekt, potem „Wybierz”. Obiekt możesz pominąć."))
        else:
            bb = QDialogButtonBox(QDialogButtonBox.Close); bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self.odswiez_z()

    def zid(self):
        r = self.tz.currentRow()
        return self.tz.item(r, 0).data(Qt.UserRole) if r >= 0 and self.tz.item(r, 0) else None

    def oid(self):
        r = self.to.currentRow()
        return self.to.item(r, 0).data(Qt.UserRole) if r >= 0 and self.to.item(r, 0) else None

    def odswiez_z(self, *_):
        s = "%" + self.sz.text() + "%"
        rows = self.db.q("SELECT * FROM zleceniodawcy WHERE nazwa LIKE ? OR ulica LIKE ? ORDER BY nazwa COLLATE NOCASE", (s, s))
        self.tz.setRowCount(len(rows))
        for i, r in enumerate(rows):
            for j, k in enumerate(["nazwa", "ulica", "kod", "poczta", "telefon", "email"]):
                it = QTableWidgetItem(r[k] or ""); it.setData(Qt.UserRole, r["id"]); self.tz.setItem(i, j, it)
        if rows:
            self.tz.selectRow(0)
        self.odswiez_o()

    def odswiez_o(self):
        z = self.zid()
        rows = self.db.q("SELECT * FROM obiekty WHERE zlec_id=? ORDER BY nazwa COLLATE NOCASE", (z,)) if z else []
        self.to.setRowCount(len(rows))
        for i, r in enumerate(rows):
            ost = self.db.q1("SELECT MAX(data_bad) d, MAX(nastepne) n FROM protokoly WHERE obiekt_id=?", (r["id"],))
            for j, v in enumerate([r["nazwa"], r["lokalizacja"], ost["d"] or "", ost["n"] or ""]):
                it = QTableWidgetItem(v or ""); it.setData(Qt.UserRole, r["id"]); self.to.setItem(i, j, it)

    def dodaj_z(self):
        d = EdytorFormularza(self, "Nowy zleceniodawca", POLA_ZLEC)
        if d.exec():
            w = d.wynik()
            self.db.x("INSERT INTO zleceniodawcy(nazwa,ulica,kod,poczta,telefon,email,nip) VALUES(?,?,?,?,?,?,?)",
                      [w[k] for k in ["nazwa", "ulica", "kod", "poczta", "telefon", "email", "nip"]])
            self.sz.clear(); self.odswiez_z()

    def edytuj_z(self):
        z = self.zid()
        if not z:
            return
        d = EdytorFormularza(self, "Edycja zleceniodawcy", POLA_ZLEC, dict(self.db.q1("SELECT * FROM zleceniodawcy WHERE id=?", (z,))))
        if d.exec():
            w = d.wynik()
            self.db.x("UPDATE zleceniodawcy SET nazwa=?,ulica=?,kod=?,poczta=?,telefon=?,email=?,nip=? WHERE id=?",
                      [w[k] for k in ["nazwa", "ulica", "kod", "poczta", "telefon", "email", "nip"]] + [z])
            self.odswiez_z()

    def usun_z(self):
        z = self.zid()
        if z and pytaj(self, "Usunąć zleceniodawcę razem z jego obiektami? (Protokoły zostają.)"):
            self.db.x("DELETE FROM obiekty WHERE zlec_id=?", (z,)); self.db.x("DELETE FROM zleceniodawcy WHERE id=?", (z,))
            self.odswiez_z()

    def dodaj_o(self):
        z = self.zid()
        if not z:
            QMessageBox.information(self, APP, "Najpierw zaznacz zleceniodawcę."); return
        d = EdytorFormularza(self, "Nowy obiekt", POLA_OBIEKT)
        if d.exec():
            w = d.wynik()
            if not w["lokalizacja"]:
                w["lokalizacja"] = w["nazwa"]
            self.db.x("INSERT INTO obiekty(zlec_id,nazwa,lokalizacja,uwagi) VALUES(?,?,?,?)", (z, w["nazwa"], w["lokalizacja"], w["uwagi"]))
            self.odswiez_o(); self.to.selectRow(self.to.rowCount() - 1)

    def edytuj_o(self):
        o = self.oid()
        if not o:
            return
        d = EdytorFormularza(self, "Edycja obiektu", POLA_OBIEKT, dict(self.db.q1("SELECT * FROM obiekty WHERE id=?", (o,))))
        if d.exec():
            w = d.wynik()
            self.db.x("UPDATE obiekty SET nazwa=?,lokalizacja=?,uwagi=? WHERE id=?", (w["nazwa"], w["lokalizacja"], w["uwagi"], o))
            self.odswiez_o()

    def usun_o(self):
        o = self.oid()
        if o and pytaj(self, "Usunąć obiekt?"):
            self.db.x("DELETE FROM obiekty WHERE id=?", (o,)); self.odswiez_o()


class EdycjaZabezpieczenia(QDialog):
    def __init__(self, rodzic, db, zid=None, rodzaj="N"):
        super().__init__(rodzic)
        self.db, self.zid, self.rodzaj = db, zid, rodzaj
        self.setWindowTitle("Edycja zabezpieczenia")
        self.resize(800, 580)
        r = db.q1("SELECT * FROM zabezpieczenia WHERE id=?", (zid,)) if zid else None
        lay = QVBoxLayout(self)
        f = QFormLayout()
        self.nazwa = QLineEdit(r["nazwa"] if r else ""); self.prod = QLineEdit(r["producent"] if r else "")
        f.addRow("Nazwa zabezpieczenia", self.nazwa); f.addRow("Producent", self.prod)
        lay.addLayout(f)
        if rodzaj == "N":
            h = QHBoxLayout()
            h.addWidget(QLabel("Tabela prądów Ia [A] dla In (wiersze) i czasu ta (kolumny):"))
            h.addStretch()
            h.addWidget(QLabel("Ustaw typ charakterystyki:"))
            self.ch = QComboBox(); self.ch.addItems([""] + list(KROTNOSC))
            if r and r["charakterystyka"]:
                if self.ch.findText(r["charakterystyka"]) < 0:
                    self.ch.addItem(r["charakterystyka"])
                self.ch.setCurrentText(r["charakterystyka"])
            self.ch.activated.connect(self.ustaw)
            h.addWidget(self.ch)
            lay.addLayout(h)
            mapa = {}
            if zid:
                for x in db.q("SELECT * FROM zab_ia WHERE zab_id=?", (zid,)):
                    mapa[(x["i_n"], x["ta"])] = x["ia"]
            # tylko wiersze In, które mają wartości (nowe zabezpieczenie: typowe prądy do wypełnienia)
            ins = sorted({k[0] for k in mapa}) or [float(i) for i in IN_LISTA]
            self.t = QTableWidget(0, len(TA_LISTA))
            self.t.setHorizontalHeaderLabels([fmt(t) + " s" for t in TA_LISTA])
            for i_n in ins:
                self._wiersz(i_n, {ta: mapa.get((i_n, float(ta))) for ta in TA_LISTA})
            lay.addWidget(self.t)
            h = QHBoxLayout()
            h.addWidget(btn("Dodaj prąd In…", self.dodaj_in, QStyle.SP_FileIcon))
            h.addWidget(btn("Usuń zaznaczony wiersz", self.usun_in, QStyle.SP_TrashIcon))
            h.addWidget(btn("Usuń puste wiersze", self.usun_puste)); h.addStretch()
            lay.addLayout(h)
            lay.addWidget(QLabel("Puste pole = brak tej wartości. Dla wkładek topikowych wpisz Ia z charakterystyki producenta."))
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.zapisz); bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def _ins(self):
        return [self.t.verticalHeaderItem(i).data(Qt.UserRole) for i in range(self.t.rowCount())]

    def _wiersz(self, i_n, wart=None):
        ins = self._ins()
        poz = next((k for k, v in enumerate(ins) if v > i_n), len(ins))
        self.t.insertRow(poz)
        hd = QTableWidgetItem(f"In {fmt(i_n)} A"); hd.setData(Qt.UserRole, float(i_n))
        self.t.setVerticalHeaderItem(poz, hd)
        for j, ta in enumerate(TA_LISTA):
            v = (wart or {}).get(ta)
            self.t.setItem(poz, j, QTableWidgetItem(fmt(v) if v is not None else ""))
        return poz

    def dodaj_in(self):
        v, ok = QInputDialog.getDouble(self, "Dodaj prąd", "Prąd znamionowy In [A]:", 16, 0.1, 10000, 1)
        if not ok:
            return
        if float(v) in self._ins():
            QMessageBox.information(self, APP, "Ten prąd już jest w tabeli."); return
        mn = KROTNOSC.get(self.ch.currentText())
        poz = self._wiersz(float(v), {ta: mn * v for ta in TA_LISTA} if mn else None)
        self.t.setCurrentCell(poz, 0)

    def usun_in(self):
        r = self.t.currentRow()
        if r >= 0:
            self.t.removeRow(r)

    def usun_puste(self):
        for i in range(self.t.rowCount() - 1, -1, -1):
            if all(not self.t.item(i, j).text().strip() for j in range(self.t.columnCount())):
                self.t.removeRow(i)

    def ustaw(self):
        mn = KROTNOSC.get(self.ch.currentText())
        if not mn:
            return
        if self.t.rowCount() == 0:
            for i_n in IN_LISTA:
                self._wiersz(float(i_n))
        for i, i_n in enumerate(self._ins()):
            for j in range(len(TA_LISTA)):
                self.t.item(i, j).setText(fmt(mn * i_n))

    def zapisz(self):
        if not self.nazwa.text().strip():
            QMessageBox.warning(self, APP, "Wpisz nazwę zabezpieczenia."); return
        ch = self.ch.currentText() if self.rodzaj == "N" else ""
        if self.zid:
            self.db.x("UPDATE zabezpieczenia SET nazwa=?,producent=?,charakterystyka=? WHERE id=?",
                      (self.nazwa.text().strip(), self.prod.text().strip(), ch, self.zid))
        else:
            self.zid = self.db.x("INSERT INTO zabezpieczenia(rodzaj,nazwa,producent,charakterystyka) VALUES(?,?,?,?)",
                                 (self.rodzaj, self.nazwa.text().strip(), self.prod.text().strip(), ch))
        if self.rodzaj == "N":
            self.db.c.execute("DELETE FROM zab_ia WHERE zab_id=?", (self.zid,))
            for i, i_n in enumerate(self._ins()):
                for j, ta in enumerate(TA_LISTA):
                    v = num(self.t.item(i, j).text())
                    if v is not None:
                        self.db.c.execute("INSERT INTO zab_ia VALUES(?,?,?,?)", (self.zid, i_n, ta, v))
            self.db.c.commit()
        self.accept()


class OknoZabezpieczen(QDialog):
    """Kartoteka zabezpieczeń; w trybie wyboru dla SWZ zwraca (nazwa, In, ta, Ia)."""
    def __init__(self, rodzic, db, wybor=None):
        super().__init__(rodzic)
        self.db, self.wybor = db, wybor  # wybor: None | 'N' | 'R'
        self.setWindowTitle("Zabezpieczenia")
        self.resize(1000, 600)
        self.wynik = None
        lay = QVBoxLayout(self)
        self.tabs = QTabWidget()
        self.tabele = {}
        for rodz, nazwa in [("N", "Nadprądowe"), ("R", "Różnicowoprądowe")]:
            w = QWidget(); wl = QHBoxLayout(w)
            lewa = QVBoxLayout()
            sz = QLineEdit(); sz.setPlaceholderText("Szukaj…")
            t = QTableWidget(0, 2); t.setHorizontalHeaderLabels(["Nazwa zabezpieczenia", "Producent"])
            t.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
            t.setSelectionBehavior(QAbstractItemView.SelectRows); t.setSelectionMode(QAbstractItemView.SingleSelection)
            t.setEditTriggers(QAbstractItemView.NoEditTriggers)
            sz.textChanged.connect(lambda s, t=t: [t.setRowHidden(i, s.lower() not in (t.item(i, 0).text() + " " + t.item(i, 1).text()).lower()) for i in range(t.rowCount())])
            lewa.addWidget(sz); lewa.addWidget(t)
            h = QHBoxLayout()
            h.addWidget(btn("Dodaj", lambda _=0, r=rodz: self.dodaj(r), QStyle.SP_FileIcon))
            h.addWidget(btn("Edytuj", lambda _=0, r=rodz: self.edytuj(r)))
            h.addWidget(btn("Kopiuj", lambda _=0, r=rodz: self.kopiuj(r)))
            h.addWidget(btn("Usuń", lambda _=0, r=rodz: self.usun(r), QStyle.SP_TrashIcon))
            lewa.addLayout(h)
            wl.addLayout(lewa, 3)
            self.tabele[rodz] = t
            if rodz == "N" and wybor == "N":
                prawa = QVBoxLayout()
                prawa.addWidget(QLabel("Prąd In [A]")); self.lin = QListWidget(); prawa.addWidget(self.lin)
                prawa.addWidget(QLabel("Czas ta [s]")); self.lta = QListWidget(); prawa.addWidget(self.lta)
                self.lia = QLabel("Ia = –"); prawa.addWidget(self.lia)
                g = QGroupBox("Wartości ręczne"); gl = QFormLayout(g)
                self.r_in = QLineEdit(); self.r_ia = QLineEdit(); self.r_ta = QLineEdit()
                gl.addRow("In [A]", self.r_in); gl.addRow("Ia [A]", self.r_ia); gl.addRow("ta [s]", self.r_ta)
                prawa.addWidget(g)
                wl.addLayout(prawa, 1)
                t.itemSelectionChanged.connect(self.zmiana_zab)
                self.lin.currentRowChanged.connect(self.pokaz_ia); self.lta.currentRowChanged.connect(self.pokaz_ia)
            t.doubleClicked.connect(self.accept if wybor == rodz else (lambda _=0, r=rodz: self.edytuj(r)))
            self.tabs.addTab(w, nazwa)
        lay.addWidget(self.tabs)
        if wybor:
            self.tabs.setCurrentIndex(0 if wybor == "N" else 1)
            bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
            bb.accepted.connect(self.accept); bb.rejected.connect(self.reject)
        else:
            bb = QDialogButtonBox(QDialogButtonBox.Close); bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self.odswiez()

    def odswiez(self):
        ust = wczytaj_ustawienia()
        ost_n = ust.get("ost_zab_N", {}).get("nazwa")
        ost_r = ust.get("ost_zab_R")
        for rodz, t in self.tabele.items():
            rows = self.db.q("SELECT * FROM zabezpieczenia WHERE rodzaj=? ORDER BY nazwa COLLATE NOCASE", (rodz,))
            t.setRowCount(len(rows))
            cel = ost_n if rodz == "N" else ost_r
            wyb_wiersz = 0
            for i, r in enumerate(rows):
                if cel and r["nazwa"] == cel:
                    wyb_wiersz = i
                for j, k in enumerate(["nazwa", "producent"]):
                    it = QTableWidgetItem(r[k] or ""); it.setData(Qt.UserRole, r["id"]); t.setItem(i, j, it)
            if rows:
                t.selectRow(wyb_wiersz)
                t.scrollToItem(t.item(wyb_wiersz, 0), QAbstractItemView.PositionAtCenter)

    def akt(self, rodz):
        t = self.tabele[rodz]; r = t.currentRow()
        return t.item(r, 0).data(Qt.UserRole) if r >= 0 and t.item(r, 0) else None

    def zmiana_zab(self):
        z = self.akt("N")
        self.lin.clear(); self.lta.clear()
        if not z:
            return
        ins = sorted({x["i_n"] for x in self.db.q("SELECT i_n FROM zab_ia WHERE zab_id=?", (z,))})
        tas = sorted({x["ta"] for x in self.db.q("SELECT ta FROM zab_ia WHERE zab_id=?", (z,))})
        self.lin.addItems([fmt(i) for i in ins]); self.lta.addItems([fmt(t) for t in tas])
        ost = wczytaj_ustawienia().get("ost_zab_N", {})
        dom_in = ost.get("In") if ost.get("In") in ins else (16.0 if 16.0 in ins else None)
        dom_ta = ost.get("ta") if ost.get("ta") in tas else (0.4 if 0.4 in tas else None)
        if dom_in is not None:
            self.lin.setCurrentRow(ins.index(dom_in))
        if dom_ta is not None:
            self.lta.setCurrentRow(tas.index(dom_ta))

    def wybrane_in_ta(self):
        i = self.lin.currentItem(); t = self.lta.currentItem()
        return (num(i.text()) if i else None, num(t.text()) if t else None)

    def pokaz_ia(self):
        z = self.akt("N")
        i_n, ta = self.wybrane_in_ta()
        if z and i_n is not None and ta is not None:
            r = self.db.q1("SELECT ia FROM zab_ia WHERE zab_id=? AND i_n=? AND ta=?", (z, i_n, ta))
            self.lia.setText("Ia = " + (fmt(r["ia"]) + " A" if r else "–"))

    def accept(self):
        if self.wybor == "N":
            z = self.akt("N")
            if num(self.r_in.text()) is not None and num(self.r_ia.text()) is not None:
                nazwa = self.db.q1("SELECT nazwa FROM zabezpieczenia WHERE id=?", (z,))["nazwa"] if z else "—"
                self.wynik = (nazwa, num(self.r_in.text()), num(self.r_ta.text()), num(self.r_ia.text()))
            elif z:
                i_n, ta = self.wybrane_in_ta()
                r = self.db.q1("SELECT ia FROM zab_ia WHERE zab_id=? AND i_n=? AND ta=?", (z, i_n, ta))
                self.wynik = (self.db.q1("SELECT nazwa FROM zabezpieczenia WHERE id=?", (z,))["nazwa"], i_n, ta, r["ia"] if r else None)
            else:
                return
            u = wczytaj_ustawienia()
            u["ost_zab_N"] = {"nazwa": self.wynik[0], "In": self.wynik[1], "ta": self.wynik[2], "Ia": self.wynik[3]}
            zapisz_ustawienia(u)
        elif self.wybor == "R":
            z = self.akt("R")
            if not z:
                return
            self.wynik = self.db.q1("SELECT nazwa FROM zabezpieczenia WHERE id=?", (z,))["nazwa"]
            u = wczytaj_ustawienia()
            u["ost_zab_R"] = self.wynik
            zapisz_ustawienia(u)
        super().accept()

    def dodaj(self, rodz):
        if EdycjaZabezpieczenia(self, self.db, None, rodz).exec():
            self.odswiez()

    def edytuj(self, rodz):
        z = self.akt(rodz)
        if z and EdycjaZabezpieczenia(self, self.db, z, rodz).exec():
            self.odswiez()

    def kopiuj(self, rodz):
        z = self.akt(rodz)
        if not z:
            return
        r = self.db.q1("SELECT * FROM zabezpieczenia WHERE id=?", (z,))
        nz = self.db.x("INSERT INTO zabezpieczenia(rodzaj,nazwa,producent,charakterystyka) VALUES(?,?,?,?)",
                       (r["rodzaj"], r["nazwa"] + " (kopia)", r["producent"], r["charakterystyka"]))
        self.db.x("INSERT INTO zab_ia SELECT ?,i_n,ta,ia FROM zab_ia WHERE zab_id=?", (nz, z))
        self.odswiez()

    def usun(self, rodz):
        z = self.akt(rodz)
        if z and pytaj(self, "Usunąć zabezpieczenie z kartoteki?"):
            self.db.x("DELETE FROM zab_ia WHERE zab_id=?", (z,)); self.db.x("DELETE FROM zabezpieczenia WHERE id=?", (z,))
            self.odswiez()

# ============================================================ EDYCJA PROTOKOŁU
class PanelNaglowek(QWidget):
    def __init__(self, ed):
        super().__init__()
        self.ed, db = ed, ed.db
        lay = QVBoxLayout(self)
        g = QGroupBox("Identyfikacja"); gl = QGridLayout(g)
        self.numer = QLineEdit(); self.numer.setMaximumWidth(140)
        self.dprot = QDateEdit(); self.dprot.setCalendarPopup(True); self.dprot.setDisplayFormat("dd.MM.yyyy")
        self.dbad = QDateEdit(); self.dbad.setCalendarPopup(True); self.dbad.setDisplayFormat("dd.MM.yyyy")
        self.rodzaj = QComboBox(); self.rodzaj.setEditable(True)
        self.rodzaj.addItems([r["nazwa"] for r in db.q("SELECT nazwa FROM rodzaje ORDER BY id")])
        gl.addWidget(QLabel("Numer protokołu"), 0, 0); gl.addWidget(self.numer, 0, 1)
        gl.addWidget(QLabel("Data protokołu"), 0, 2); gl.addWidget(self.dprot, 0, 3)
        gl.addWidget(QLabel("Data badania"), 0, 4); gl.addWidget(self.dbad, 0, 5)
        self.utworzyl = QComboBox(); self.utworzyl.setEditable(True)
        self.utworzyl.addItems([r["nazwisko"] for r in db.q("SELECT nazwisko FROM wykonawcy ORDER BY nazwisko")])
        gl.addWidget(QLabel("Rodzaj protokołu"), 1, 0); gl.addWidget(self.rodzaj, 1, 1, 1, 3)
        gl.addWidget(QLabel("Utworzony przez"), 1, 4); gl.addWidget(self.utworzyl, 1, 5)
        lay.addWidget(g)
        g = QGroupBox("Zleceniodawca i obiekt"); gl = QGridLayout(g)
        self.zn = QLineEdit(); self.za = QLineEdit(); self.on = QLineEdit(); self.ol = QLineEdit()
        gl.addWidget(QLabel("Zleceniodawca – nazwa"), 0, 0); gl.addWidget(self.zn, 0, 1)
        gl.addWidget(QLabel("Adres"), 1, 0); gl.addWidget(self.za, 1, 1)
        gl.addWidget(QLabel("Obiekt – nazwa"), 2, 0); gl.addWidget(self.on, 2, 1)
        gl.addWidget(QLabel("Lokalizacja"), 3, 0); gl.addWidget(self.ol, 3, 1)
        b = btn("Wybierz z kartoteki…", self.wybierz_zlec); b.setMinimumHeight(60)
        gl.addWidget(b, 0, 2, 4, 1)
        lay.addWidget(g)
        g = QGroupBox("Przyrządy pomiarowe"); gl = QVBoxLayout(g)
        h = QHBoxLayout(); h.addWidget(btn("Dodaj wybrane…", self.dodaj_mierniki, QStyle.SP_FileIcon))
        h.addWidget(btn("Usuń", self.usun_miernik, QStyle.SP_TrashIcon)); h.addStretch(); gl.addLayout(h)
        self.tm = QTableWidget(0, 4); self.tm.setHorizontalHeaderLabels(["Typ", "Nazwa miernika", "Numer seryjny", "Wzorcowanie do"])
        hdr_m = self.tm.horizontalHeader()
        hdr_m.setSectionResizeMode(QHeaderView.Interactive)
        hdr_m.setSectionResizeMode(0, QHeaderView.Stretch)
        hdr_m.setSectionResizeMode(1, QHeaderView.Stretch)
        self.tm.setColumnWidth(2, 150)
        self.tm.setColumnWidth(3, 130)
        self.tm.setSelectionBehavior(QAbstractItemView.SelectRows); self.tm.setEditTriggers(QAbstractItemView.NoEditTriggers)
        gl.addWidget(self.tm)
        lay.addWidget(g)
        self.zid, self.oid = None, None
        self.mierniki = []

    def laduj(self, p):
        self.numer.setText(p["numer"] or ""); self.dprot.setDate(s2q(p["data_prot"])); self.dbad.setDate(s2q(p["data_bad"]))
        self.rodzaj.setCurrentText(p["rodzaj"] or ""); self.utworzyl.setCurrentText(p["utworzyl"] or ""); self.zn.setText(p["zlec_nazwa"] or ""); self.za.setText(p["zlec_adres"] or "")
        self.on.setText(p["obiekt_nazwa"] or ""); self.ol.setText(p["lokalizacja"] or "")
        self.zid, self.oid = p["zlec_id"], p["obiekt_id"]
        self.mierniki = [r["miernik_id"] for r in self.ed.db.q("SELECT miernik_id FROM prot_mierniki WHERE prot_id=? ORDER BY poz", (p["id"],))]
        self.pokaz_mierniki()

    def pokaz_mierniki(self):
        self.tm.setRowCount(0)
        for mid in self.mierniki:
            r = self.ed.db.q1("SELECT * FROM mierniki WHERE id=?", (mid,))
            if not r:
                continue
            i = self.tm.rowCount(); self.tm.insertRow(i)
            for j, k in enumerate(["typ", "nazwa", "numer", "wazny_do"]):
                self.tm.setItem(i, j, QTableWidgetItem(r[k] or ""))

    def wybierz_zlec(self):
        d = OknoZleceniodawcy(self, self.ed.db, wybor=True)
        if d.exec():
            z, o = d.zid(), d.oid()
            if z:
                r = self.ed.db.q1("SELECT * FROM zleceniodawcy WHERE id=?", (z,))
                self.zid = z; self.zn.setText(r["nazwa"] or ""); self.za.setText(adres_zlec(r))
            if o:
                r = self.ed.db.q1("SELECT * FROM obiekty WHERE id=?", (o,))
                self.oid = o; self.on.setText(r["nazwa"] or ""); self.ol.setText(r["lokalizacja"] or "")
            self.ed.zmieniono()

    def dodaj_mierniki(self):
        rows = self.ed.db.q("SELECT * FROM mierniki ORDER BY typ")
        d = Wybor(self, "Mierniki", ["Typ", "Nazwa miernika", "Numer seryjny"],
                  [(r["id"], (r["typ"], r["nazwa"], r["numer"])) for r in rows], wiele=True)
        if d.exec():
            for m in d.wybrane():
                if m not in self.mierniki:
                    self.mierniki.append(m)
            self.pokaz_mierniki(); self.ed.zmieniono()

    def usun_miernik(self):
        r = self.tm.currentRow()
        if r >= 0:
            del self.mierniki[r]; self.pokaz_mierniki(); self.ed.zmieniono()

    def zapisz(self, pid):
        db = self.ed.db
        db.c.execute("""UPDATE protokoly SET numer=?,data_prot=?,data_bad=?,rodzaj=?,utworzyl=?,zlec_id=?,zlec_nazwa=?,zlec_adres=?,
                        obiekt_id=?,obiekt_nazwa=?,lokalizacja=? WHERE id=?""",
                     (self.numer.text().strip(), q2s(self.dprot.date()), q2s(self.dbad.date()), self.rodzaj.currentText(),
                      self.utworzyl.currentText().strip(), self.zid, self.zn.text(), self.za.text(), self.oid, self.on.text(), self.ol.text(), pid))
        m = re.match(r"\s*(\d+)\s*/\s*(\d{4})", self.numer.text())
        if m:
            db.c.execute("UPDATE protokoly SET nr=?, rok=? WHERE id=?", (int(m.group(1)), int(m.group(2)), pid))
        db.c.execute("DELETE FROM prot_mierniki WHERE prot_id=?", (pid,))
        for i, mid in enumerate(self.mierniki):
            db.c.execute("INSERT INTO prot_mierniki VALUES(?,?,?)", (pid, mid, i))


class PanelPomieszczenie(QWidget):
    def __init__(self, ed):
        super().__init__()
        self.ed = ed
        lay = QFormLayout(self)
        self.nazwa = QLineEdit(); self.rodz = QComboBox(); self.rodz.addItems(["Pomieszczenie", "Punkt"])
        lay.addRow(QLabel("<b>Pomieszczenie / punkt</b>"))
        lay.addRow("Nazwa", self.nazwa); lay.addRow("Typ", self.rodz)
        lay.addRow(QLabel("Pod pomieszczeniem dodajesz tabele pomiarów przyciskiem „Dodaj wyniki”.\n"
                          "W zestawieniu możesz liczyć pomieszczenia lub punkty – każde raz, bez względu na liczbę pomiarów."))
        self.nazwa.textEdited.connect(self.zmiana); self.rodz.activated.connect(self.zmiana)
        self.w = None

    def laduj(self, w):
        self.w = w
        self.nazwa.setText(w["nazwa"]); self.rodz.setCurrentText(w.get("rodzaj") or "Pomieszczenie")

    def zmiana(self, *_):
        if self.w is not None:
            self.w["nazwa"] = self.nazwa.text(); self.w["rodzaj"] = self.rodz.currentText()
            self.ed.odswiez_etykiety(); self.ed.zmieniono()


class DelegatOceny(QAbstractItemDelegate):
    """Rozwijana lista wyboru oceny w kolumnie Ocena (Tak, Nie, Pozytywna, Negatywna, Nie dotyczy, Brak wymogu, Uwagi)."""
    def __init__(self, parent=None):
        super().__init__(parent)
        from PySide6.QtWidgets import QStyledItemDelegate
        self._base = QStyledItemDelegate(parent)

    def paint(self, painter, option, index):
        self._base.paint(painter, option, index)

    def sizeHint(self, option, index):
        return self._base.sizeHint(option, index)

    def createEditor(self, parent, option, index):
        cb = QComboBox(parent)
        cb.addItems(OPCJE_OCENY)
        cb.textActivated.connect(lambda _t, c=cb: self._zatwierdz(c))
        return cb

    def _zatwierdz(self, cb):
        self.commitData.emit(cb)
        self.closeEditor.emit(cb, QAbstractItemDelegate.NoHint)

    def setEditorData(self, editor, index):
        val = index.data(Qt.EditRole) or ""
        idx = editor.findText(val)
        editor.setCurrentIndex(idx if idx >= 0 else 0)
        QTimer.singleShot(0, editor.showPopup)

    def setModelData(self, editor, model, index):
        model.setData(index, editor.currentText(), Qt.EditRole)

    def updateEditorGeometry(self, editor, option, index):
        editor.setGeometry(option.rect)


class DialogUwagWiersza(QDialog):
    """Okno edycji uwag do wiersza pomiarowego z kartoteką i zestawieniem uwag."""
    def __init__(self, parent, db, tekst="", obwod="", wszystkie_uwagi=None):
        super().__init__(parent)
        self.db = db
        self.wszystkie_uwagi = wszystkie_uwagi or []
        tyt = f"Uwagi do pomiarów – {obwod}" if obwod else "Uwagi do pomiarów"
        self.setWindowTitle(tyt)
        self.resize(520, 220)
        lay = QVBoxLayout(self)

        tb = QHBoxLayout()
        tb.setSpacing(6)
        b_kart = btn("Kartoteka uwag", self.otworz_kartoteke, QStyle.SP_FileDialogListView)
        b_zest = btn("Zestawienie uwag", self.otworz_zestawienie, QStyle.SP_FileDialogContentsView)
        tb.addWidget(b_kart)
        tb.addWidget(b_zest)
        tb.addStretch()
        lay.addLayout(tb)

        self.ed = QPlainTextEdit()
        self.ed.setPlainText(tekst or "")
        self.ed.setPlaceholderText("Wpisz treść uwagi lub wybierz z Kartoteki uwag…")
        lay.addWidget(self.ed, 1)

        bb = QHBoxLayout()
        bb.addStretch()
        b_ok = QPushButton("OK")
        b_ok.setDefault(True)
        b_ok.setMinimumWidth(90)
        b_ok.clicked.connect(self.accept)
        b_anuluj = QPushButton("Anuluj")
        b_anuluj.setMinimumWidth(90)
        b_anuluj.clicked.connect(self.reject)
        bb.addWidget(b_ok)
        bb.addWidget(b_anuluj)
        lay.addLayout(bb)

    def otworz_kartoteke(self):
        rows = self.db.q("SELECT * FROM uwagi_obwodow ORDER BY id")
        def dodaj(okno):
            t, ok = QInputDialog.getText(okno, "Nowa uwaga w kartotece", "Treść uwagi:")
            if ok and t.strip():
                self.db.x("INSERT INTO uwagi_obwodow(tekst) VALUES(?)", (t.strip(),))
            return [(x["tekst"], (x["tekst"],)) for x in self.db.q("SELECT * FROM uwagi_obwodow ORDER BY id")]
        d = Wybor(self, "Kartoteka uwag", ["Treść uwagi"], [(r["tekst"], (r["tekst"],)) for r in rows], dodaj)
        if d.exec() and d.wybrane():
            wyb = d.wybrane()[0]
            akt = self.ed.toPlainText().strip()
            self.ed.setPlainText((akt + "; " + wyb) if akt else wyb)

    def otworz_zestawienie(self):
        d = QDialog(self)
        d.setWindowTitle("Zestawienie uwag w protokole")
        d.resize(620, 380)
        l = QVBoxLayout(d)
        txt = QPlainTextEdit()
        txt.setReadOnly(True)
        if self.wszystkie_uwagi:
            txt.setPlainText("\n".join(self.wszystkie_uwagi))
        else:
            txt.setPlainText("Brak wpisanych uwag w wierszach pomiarowych.")
        l.addWidget(txt)
        bb = QDialogButtonBox(QDialogButtonBox.Close)
        bb.rejected.connect(d.reject)
        l.addWidget(bb)
        d.exec()

    def wynik(self):
        return self.ed.toPlainText().strip()


class TabelaPomiarow(QTableWidget):
    """Po wpisaniu wartości Enter przechodzi do tej samej kolumny w następnym pomiarze."""
    def __init__(self, panel):
        super().__init__()
        self.panel = panel

    def resizeEvent(self, ev):
        super().resizeEvent(ev)
        if hasattr(self.panel, "_dopasuj_kolumny"):
            self.panel._dopasuj_kolumny(z_resize=True)

    def closeEditor(self, editor, hint):
        r, c = self.currentRow(), self.currentColumn()
        super().closeEditor(editor, hint)
        if hint in (QAbstractItemDelegate.SubmitModelCache, QAbstractItemDelegate.EditNextItem) and self.panel.enter_w_dol.isChecked():
            QTimer.singleShot(0, lambda: self.panel.nastepny(r, c))

    def contextMenuEvent(self, ev):
        it = self.itemAt(ev.pos())
        if it:
            r = it.row()
            zazn_rows = {x.row() for x in self.selectedIndexes()}
            if r not in zazn_rows:
                self.setCurrentCell(r, it.column())
        self.panel.pokaz_menu_kontekstowe(ev.globalPos())


class KreatorWierszy(QDialog):
    def __init__(self, panel):
        super().__init__(panel)
        self.panel, db, typ = panel, panel.ed.db, panel.w["typ"]
        self.setWindowTitle(f"Kreator wierszy – {typ}")
        self.resize(820, 620)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Zaznacz grupy (pomieszczenia) i obwody. Dla każdej grupy powstaną wiersze z zaznaczonymi obwodami.\n"
                             "Wyniki pomiarów wpisujesz potem sam w tabeli (Enter przechodzi w dół)."))
        h = QHBoxLayout()
        g1 = QGroupBox("Grupy"); l1 = QVBoxLayout(g1)
        self.lg = QListWidget()
        it = QListWidgetItem("(bez grupy)"); it.setFlags(it.flags() | Qt.ItemIsUserCheckable); it.setCheckState(Qt.Unchecked); self.lg.addItem(it)
        for r in db.q("SELECT nazwa, typy FROM obwody ORDER BY nazwa COLLATE NOCASE"):
            if "GRUPA" in (r["typy"] or "").split(","):
                it = QListWidgetItem(r["nazwa"]); it.setFlags(it.flags() | Qt.ItemIsUserCheckable); it.setCheckState(Qt.Unchecked); self.lg.addItem(it)
        l1.addWidget(self.lg); h.addWidget(g1)
        g2 = QGroupBox("Obwody w każdej grupie"); l2 = QVBoxLayout(g2)
        self.lo = QListWidget()
        for r in db.q("SELECT nazwa, typy FROM obwody ORDER BY nazwa COLLATE NOCASE"):
            t = [x for x in (r["typy"] or "").split(",") if x]
            if "GRUPA" in t or (t and typ not in t):
                continue
            it = QListWidgetItem(r["nazwa"]); it.setFlags(it.flags() | Qt.ItemIsUserCheckable); it.setCheckState(Qt.Unchecked); self.lo.addItem(it)
        l2.addWidget(self.lo); h.addWidget(g2)
        lay.addLayout(h)
        self.zab = None
        if typ == "SWZ":
            hz = QHBoxLayout()
            self.lz = QLabel("Zabezpieczenie: (nie wybrano – możesz uzupełnić później)")
            hz.addWidget(self.lz); hz.addWidget(btn("Wybierz zabezpieczenie…", self.wybierz_zab)); hz.addStretch()
            lay.addLayout(hz)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText("Utwórz wiersze")
        bb.accepted.connect(self.accept); bb.rejected.connect(self.reject); lay.addWidget(bb)

    def wybierz_zab(self):
        d = OknoZabezpieczen(self, self.panel.ed.db, wybor="N")
        if d.exec() and d.wynik:
            self.zab = d.wynik
            n, i_n, ta, ia = d.wynik
            self.lz.setText(f"Zabezpieczenie: {n}, In {fmt(i_n)} A, ta {fmt(ta)} s, Ia {fmt(ia)} A")

    def zaznaczone(self, lw):
        return [lw.item(i).text() for i in range(lw.count()) if lw.item(i).checkState() == Qt.Checked]


class PanelTabeli(QWidget):
    def __init__(self, ed):
        super().__init__()
        self.ed = ed
        self.w = None
        lay = QVBoxLayout(self)
        self.tytul = QLabel(); f = self.tytul.font(); f.setBold(True); f.setPointSize(f.pointSize() + 1); self.tytul.setFont(f)
        lay.addWidget(self.tytul)

        # Wiersz parametrów tabeli + opcja przejścia Enterem po prawej stronie
        par_row = QHBoxLayout()
        par_row.setSpacing(6)
        self.par_box = QHBoxLayout()
        self.par_box.setSpacing(6)
        par_row.addLayout(self.par_box)
        par_row.addStretch(1)
        self.enter_w_dol = QCheckBox("Enter → następny wiersz"); self.enter_w_dol.setChecked(True)
        self.enter_w_dol.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Fixed)
        par_row.addWidget(self.enter_w_dol)
        lay.addLayout(par_row)

        # Kompaktowy pasek narzędzi wierszy tabeli (bez dublowania przycisków z drzewa)
        tb = QHBoxLayout()
        tb.setSpacing(4)
        for tekst, slot, ik in [("Pomiar", self.dodaj_pomiar, QStyle.SP_FileIcon),
                                ("Grupa", self.dodaj_grupe, QStyle.SP_DirIcon),
                                ("Kopiuj", self.kopiuj, None),
                                ("Usuń", self.usun, QStyle.SP_TrashIcon),
                                ("↑", lambda: self.przesun(-1), None),
                                ("↓", lambda: self.przesun(1), None),
                                ("Kreator…", self.kreator, QStyle.SP_FileDialogNewFolder)]:
            b = btn(tekst, slot, ik)
            if tekst in ("↑", "↓"):
                b.setFixedWidth(30)
                b.setToolTip("Przesuń zaznaczony wiersz w górę" if tekst == "↑" else "Przesuń zaznaczony wiersz w dół")
            tb.addWidget(b)

        self.b_ogl_tak = btn("Wszystkie: Tak", self.ustaw_ogl_tak, QStyle.SP_DialogApplyButton)
        self.b_ogl_tak.setToolTip("Ustaw wynik „Tak” dla zaznaczonych lub wszystkich punktów oględzin w tabeli")

        self.b_uwagi = btn("Uwagi", self.edytuj_uwagi_wiersza, QStyle.SP_MessageBoxInformation)
        self.b_uwagi.setToolTip("Dodaj lub edytuj uwagi do zaznaczonego wiersza pomiarowego (Kartoteka uwag / Zestawienie uwag)")

        for b_spec in (self.b_ogl_tak, self.b_uwagi):
            tb.addWidget(b_spec)
        tb.addStretch()
        lay.addLayout(tb)

        self.t = TabelaPomiarow(self)
        self.t.verticalHeader().setVisible(False)
        self.t.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.t.setEditTriggers(QAbstractItemView.EditKeyPressed | QAbstractItemView.AnyKeyPressed)
        self._ostatni_klik = None
        self._klik_cel = None
        self._timer_klik = QTimer(self)
        self._timer_klik.setSingleShot(True)
        self._timer_klik.timeout.connect(self._wykonaj_edycje_po_kliku)
        self._schowek_wierszy = []
        self._schowek_wyciety = False
        self.t.cellChanged.connect(self.zmiana_komorki)
        self.t.cellClicked.connect(self.klik_komorki)
        self.t.cellDoubleClicked.connect(self.dwuklik)
        from PySide6.QtGui import QShortcut
        for klaw, funkcja in [
            ("F2", self.edytuj_nazwe_klawiszem),
            ("F6", self.kreator),
            ("F8", self.usun),
            ("Ctrl+D", self.kopiuj),
            ("Ctrl+C", self.kopiuj_wiersze),
            ("Ctrl+X", self.wytnij_wiersze),
            ("Ctrl+V", self.wklej_wiersze),
        ]:
            sc = QShortcut(QKeySequence(klaw), self.t)
            sc.setContext(Qt.WidgetShortcut)
            sc.activated.connect(funkcja)
        self.t.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.t.horizontalHeader().setMinimumSectionSize(34)
        self._dopasowuje_kolumny = False
        self._reczna_szerokosc = False
        self._ost_szer_widoku = 0
        self.t.horizontalHeader().sectionResized.connect(self._on_section_resized)
        lay.addWidget(self.t, 1)
        lbl_info = QLabel("1 klik zaznacza, ponowny klik na zaznaczoną nazwę pozwala ją edytować, szybki dwuklik wchodzi do wyboru. "
                          "PPM na wierszu otwiera menu (Powiel Ctrl+D, Kreator F6, Usuń F8).")
        lbl_info.setWordWrap(True)
        lbl_info.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Minimum)
        lbl_info.setStyleSheet("color: #555;")
        lay.addWidget(lbl_info)
        self.par_ed = {}
        self.blok = False

    def _on_section_resized(self, idx, old_w, new_w):
        if not self._dopasowuje_kolumny and not self.blok:
            self._reczna_szerokosc = True

    def _dopasuj_kolumny(self, z_resize=False):
        if self.w is None or self.t.columnCount() == 0 or self._dopasowuje_kolumny:
            return
        avail = self.t.viewport().width()
        if avail <= 50:
            return
        d = TYPY[self.w["typ"]]
        kol = d["kol"]
        n_cols = len(kol) + 1
        if self.t.columnCount() != n_cols:
            return

        idx_nazwa = None
        idx_uw = None
        for j, k in enumerate(kol, 1):
            if k[0] == "nazwa":
                idx_nazwa = j
            elif k[0] == "uw":
                idx_uw = j

        self._dopasowuje_kolumny = True
        try:
            # Jeśli użytkownik sam przeciągnął granicę kolumny, przy zmianie okna skalujemy proporcjonalnie tylko kolumny elastyczne
            if z_resize and self._reczna_szerokosc and self._ost_szer_widoku > 0:
                delta = avail - self._ost_szer_widoku
                if delta != 0 and idx_nazwa is not None:
                    if idx_uw is not None:
                        d_naz = int(round(delta * 0.7))
                        d_uw = delta - d_naz
                        nw = max(120, self.t.columnWidth(idx_nazwa) + d_naz)
                        uw = max(80, self.t.columnWidth(idx_uw) + d_uw)
                        self.t.setColumnWidth(idx_nazwa, nw)
                        self.t.setColumnWidth(idx_uw, uw)
                    else:
                        nw = max(120, self.t.columnWidth(idx_nazwa) + delta)
                        self.t.setColumnWidth(idx_nazwa, nw)
                self._ost_szer_widoku = avail
                return

            jest_ri_duzo = len(kol) >= 12
            fixed_widths = {0: 38}
            for j, k in enumerate(kol, 1):
                kid = k[0]
                if kid in ("nazwa", "uw"):
                    continue
                if kid == "typ":
                    fixed_widths[j] = 125
                elif kid in ("rodz", "ciag", "wynik"):
                    fixed_widths[j] = 74
                else:
                    fixed_widths[j] = 64 if jest_ri_duzo else 74

            min_nazwa = 160
            min_uw = 110 if idx_uw is not None else 0
            suma_stalych = sum(fixed_widths.values())
            suma_min = suma_stalych + min_nazwa + min_uw

            if avail > suma_min:
                extra = avail - suma_min
                if idx_nazwa is not None and idx_uw is not None:
                    extra_naz = int(round(extra * 0.68))
                    extra_uw = extra - extra_naz
                    w_nazwa = min_nazwa + extra_naz
                    w_uw = min_uw + extra_uw
                elif idx_nazwa is not None:
                    w_nazwa = min_nazwa + extra
                    w_uw = 0
                else:
                    w_nazwa = min_nazwa
                    w_uw = min_uw + extra
            else:
                w_nazwa = min_nazwa
                w_uw = min_uw

            fmh = self.t.horizontalHeader().fontMetrics()
            for c_idx in list(fixed_widths):
                hi = self.t.horizontalHeaderItem(c_idx)
                if hi:
                    potrz = max(fmh.horizontalAdvance(x) for x in hi.text().split("\n")) + 16
                    fixed_widths[c_idx] = max(fixed_widths[c_idx], potrz)
            for c_idx, cw in fixed_widths.items():
                self.t.setColumnWidth(c_idx, cw)
            if idx_nazwa is not None:
                self.t.setColumnWidth(idx_nazwa, w_nazwa)
            if idx_uw is not None:
                self.t.setColumnWidth(idx_uw, w_uw)
            self._ost_szer_widoku = avail
        finally:
            self._dopasowuje_kolumny = False

    def laduj(self, w):
        self.w = w
        typ = w["typ"]
        d = TYPY[typ]
        self.tytul.setText(f'{typ} – {d["tytul"]}')
        jest_ri = typ.startswith("RI-")
        jest_swz = (typ == "SWZ")
        jest_ogl = (typ == "OGL")
        self.b_ogl_tak.setVisible(jest_ogl)
        while self.par_box.count():
            it = self.par_box.takeAt(0)
            if it.widget():
                it.widget().hide(); it.widget().deleteLater()  # ukryj od razu – inaczej stare pola mogły na chwilę nachodzić na nowe
        self.par_ed = {}
        w.setdefault("params", {})
        for k, etyk, opcje, dom in d["params"]:
            lbl_p = QLabel(etyk)
            lbl_p.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Fixed)
            self.par_box.addWidget(lbl_p)
            e = QComboBox(); e.setEditable(True)
            z_opisem = bool(opcje) and isinstance(opcje[0], tuple)
            if z_opisem:
                # lista z opisem (np. kr: „kr = 1,6, Typ uziomu: Pionowy…”), a w polu zostaje sama wartość
                for v_, op_ in opcje:
                    e.addItem(f"kr = {v_}, Typ uziomu: {op_}" if k == "kr" else f"{v_} – {op_}", v_)
                e.view().setMinimumWidth(max(e.fontMetrics().horizontalAdvance(e.itemText(i)) for i in range(e.count())) + 40)
                e.activated.connect(lambda i, e=e: e.setEditText(e.itemData(i)))
            elif opcje:
                e.addItems(opcje)
            e.setCurrentIndex(-1)
            e.setEditText(str(w["params"].get(k, dom)))
            w["params"].setdefault(k, dom)
            e.currentTextChanged.connect(lambda v, k=k, z=z_opisem: self.zmiana_param(k, _wartosc_z_opisu(v) if z else v))
            dl = max([len(str(x[0] if isinstance(x, tuple) else x)) for x in (opcje or [])] + [len(str(w["params"].get(k, dom))), 3])
            e.setMinimumWidth(e.fontMetrics().horizontalAdvance("W" * min(dl, 12)) + 34)  # tekst + strzałka, przy każdej czcionce
            e.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
            self.par_box.addWidget(e)
            self.par_ed[k] = e
        kol = d["kol"]
        self._reczna_szerokosc = False
        self._ost_szer_widoku = 0
        self.t.blockSignals(True)
        self.t.clear()
        self.t.setColumnCount(len(kol) + 1)
        for j, (kk, et) in enumerate([("Lp", "Lp")] + [(k[0], k[1]) for k in kol]):
            hi = QTableWidgetItem(naglowek_2_linie(et)); hi.setToolTip(opis_kolumny(typ, kk, et))
            self.t.setHorizontalHeaderItem(j, hi)
        for j, (k, h, rodz) in enumerate(kol, 1):
            if rodz == "oc":
                self.t.setItemDelegateForColumn(j, DelegatOceny(self.t))
            else:
                self.t.setItemDelegateForColumn(j, None)
        self.t.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.t.blockSignals(False)
        self._dopasuj_kolumny(z_resize=False)
        self.wypelnij()
        QTimer.singleShot(0, lambda: self._dopasuj_kolumny(z_resize=False))

    def zmiana_param(self, k, v):
        if self.w is None:
            return
        self.w["params"][k] = v
        self.przelicz(); self.ed.zmieniono()

    def przelicz(self):
        for r in self.w["wiersze"]:
            if r["rodzaj"] == "P":
                oblicz(self.w["typ"], self.w["params"], r["dane"])
        self.wypelnij()

    def wypelnij(self):
        d = TYPY[self.w["typ"]]; kol = d["kol"]
        self.blok = True
        self.t.clearSpans()
        self.t.setRowCount(len(self.w["wiersze"]))
        lp = 0
        w_grupie = False
        for i, r in enumerate(self.w["wiersze"]):
            if r["rodzaj"] == "G":
                w_grupie = True
                # cały wiersz grupy scalony w jedną szarą komórkę – 1 klik wchodzi w edycję, dwuklik otwiera listę grup
                g = QTableWidgetItem("   " + r["dane"].get("nazwa", ""))
                g.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable)
                g.setBackground(QColor("#E7E6E6"))
                f = g.font(); f.setItalic(True); f.setBold(True); g.setFont(f)
                self.t.setItem(i, 0, g)
                for j in range(1, len(kol) + 1):
                    x = QTableWidgetItem(""); x.setFlags(Qt.ItemIsEnabled); x.setBackground(QColor("#E7E6E6")); self.t.setItem(i, j, x)
                self.t.setSpan(i, 0, 1, len(kol) + 1)
                continue
            lp += 1
            oblicz(self.w["typ"], self.w["params"], r["dane"])
            nie = r["dane"].get("ocena") in OCENY_NEGATYWNE
            # ocena pozytywna, ale jest uwaga – cały wiersz na jasnopomarańczowo (jak w „Uwagi z pomiarów”)
            z_uwaga = not nie and bool((r["dane"].get("uw") or "").strip())
            it = QTableWidgetItem(str(lp)); it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            if z_uwaga:
                it.setBackground(QColor(TLO_UWAGI))
            self.t.setItem(i, 0, it)
            for j, (k, h, rodz) in enumerate(kol, 1):
                v = r["dane"].get(k)
                x = QTableWidgetItem(fmt(v) if isinstance(v, (int, float)) else ("" if v is None else str(v)))
                if k == "nazwa" and w_grupie:
                    x.setText("     " + x.text())  # wcięcie obwodu pod grupą
                if rodz == "c" or rodz in ("zab", "rcd") and False:
                    x.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable); x.setBackground(QColor("#F2F2F2"))
                if rodz != "t" and k != "nazwa":
                    x.setTextAlignment(Qt.AlignCenter)
                if nie:
                    x.setForeground(QBrush(QColor("#C00000")))
                elif z_uwaga:
                    x.setBackground(QColor(TLO_UWAGI))
                    if k == "uw":
                        x.setToolTip(r["dane"].get("uw"))
                self.t.setItem(i, j, x)
        self.blok = False

    def zmiana_komorki(self, i, j):
        if self.blok or self.w is None:
            return
        r = self.w["wiersze"][i]
        if r["rodzaj"] == "G":
            if j == 0:
                r["dane"]["nazwa"] = self.t.item(i, j).text().strip()
                self.ed.zmieniono()
                QTimer.singleShot(0, self.wypelnij)
            return
        if j == 0:
            return
        k, h, rodz = TYPY[self.w["typ"]]["kol"][j - 1]
        if rodz == "c":
            return
        tekst = self.t.item(i, j).text().strip()
        if rodz == "oc":
            dop = [o for o in OPCJE_OCENY if o.lower() == tekst.lower()]
            tekst = dop[0] if dop else tekst
            r["dane"][k] = tekst
            r["dane"]["_ocena_reczna"] = bool(tekst)
            if not tekst:
                oblicz(self.w["typ"], self.w["params"], r["dane"])
            self.wypelnij(); self.ed.zmieniono()
            return
        if rodz.startswith("l:"):
            opcje = rodz[2:].split("|")
            dop = [o for o in opcje if o.lower() == tekst.lower()]
            tekst = dop[0] if dop else tekst
        r["dane"][k] = tekst
        if k == "Rw" and self.w["typ"] in ("ODGR", "UZIOM") and num(tekst) is not None:
            u = wczytaj_ustawienia(); u["rw_" + self.w["typ"]] = num(tekst); zapisz_ustawienia(u)
        if self.w["typ"] == "SWZ" and k in ("In", "ta") and r["dane"].get("typ"):
            ia = self.ed.db.ia(r["dane"]["typ"], num(r["dane"].get("In")), num(r["dane"].get("ta")))
            if ia is not None:
                r["dane"]["Ia"] = ia
        oblicz(self.w["typ"], self.w["params"], r["dane"])
        self.wypelnij(); self.ed.zmieniono()

    def klik_komorki(self, i, j):
        self._timer_klik.stop()
        if self.blok or self.w is None or i < 0 or i >= len(self.w["wiersze"]):
            return
        if QApplication.keyboardModifiers() & (Qt.ControlModifier | Qt.ShiftModifier):
            self._ostatni_klik = (i, j)
            return
        r = self.w["wiersze"][i]
        jest_nazwa = (r["rodzaj"] == "G" and j == 0) or (r["rodzaj"] == "P" and j == 1)
        if jest_nazwa and self._ostatni_klik == (i, j):
            # Ponowne kliknięcie w już zaznaczoną nazwę -> po 280 ms uruchom edycję tekstu
            self._klik_cel = (i, j)
            self._timer_klik.start(280)
        else:
            # Pierwsze kliknięcie: tylko zaznacza komórkę i zapamiętuje pozycję
            self._klik_cel = None
        self._ostatni_klik = (i, j)

    def _wykonaj_edycje_po_kliku(self):
        if not self._klik_cel or self.blok or self.w is None:
            return
        i, j = self._klik_cel
        self._klik_cel = None
        if i < 0 or i >= len(self.w["wiersze"]):
            return
        r = self.w["wiersze"][i]
        if r["rodzaj"] == "G" and j == 0:
            it = self.t.item(i, 0)
            if it:
                self.blok = True
                it.setText(r["dane"].get("nazwa", ""))
                self.blok = False
                self.t.editItem(it)
            return
        if r["rodzaj"] == "P" and j == 1:
            it = self.t.item(i, 1)
            if it:
                self.blok = True
                it.setText(r["dane"].get("nazwa", ""))
                self.blok = False
                self.t.editItem(it)

    def edytuj_nazwe_klawiszem(self):
        i = self.wiersz_akt()
        if self.w is None or i < 0 or i >= len(self.w["wiersze"]):
            return
        r = self.w["wiersze"][i]
        if r["rodzaj"] == "G":
            t, ok = QInputDialog.getText(self, "Nazwa grupy", "Nazwa grupy (np. Łazienka):", text=r["dane"].get("nazwa", ""))
            if ok and t.strip():
                r["dane"]["nazwa"] = t.strip()
                self.wypelnij(); self.ed.zmieniono()
        elif r["rodzaj"] == "P":
            it = self.t.item(i, 1)
            if it:
                self.blok = True
                it.setText(r["dane"].get("nazwa", ""))
                self.blok = False
                self.t.editItem(it)

    def _zaznaczone_indeksy(self):
        if self.w is None:
            return []
        rows = sorted({x.row() for x in self.t.selectedIndexes() if 0 <= x.row() < len(self.w["wiersze"])})
        if not rows:
            i = self.wiersz_akt()
            if 0 <= i < len(self.w["wiersze"]):
                rows = [i]
        return rows

    def kopiuj_wiersze(self):
        rows = self._zaznaczone_indeksy()
        if not rows:
            return
        self._schowek_wierszy = [copy.deepcopy(self.w["wiersze"][i]) for i in rows]
        self._schowek_wyciety = False

    def wytnij_wiersze(self):
        rows = self._zaznaczone_indeksy()
        if not rows:
            return
        self._schowek_wierszy = [copy.deepcopy(self.w["wiersze"][i]) for i in rows]
        self._schowek_wyciety = True
        for i in reversed(rows):
            del self.w["wiersze"][i]
        self.wypelnij(); self.ed.zmieniono()

    def wklej_wiersze(self):
        if not self._schowek_wierszy or self.w is None:
            return
        i = self.wiersz_akt()
        poz = i + 1 if i >= 0 else len(self.w["wiersze"])
        kopie = [copy.deepcopy(x) for x in self._schowek_wierszy]
        self.w["wiersze"][poz:poz] = kopie
        if self._schowek_wyciety:
            self._schowek_wyciety = False
        self.wypelnij()
        self.t.setCurrentCell(poz, 1)
        self.ed.zmieniono()

    def _zbierz_zestawienie_uwag(self):
        wynik = []
        for w, sciezka in self.ed.wszystkie_tabele():
            typ = w["typ"]
            lp = 0
            for r in w["wiersze"]:
                if r["rodzaj"] != "P":
                    continue
                lp += 1
                uw = (r["dane"].get("uw") or "").strip()
                if uw:
                    wynik.append(f'{sciezka}{typ} – poz. {lp} ({r["dane"].get("nazwa", "")}): {uw}')
        return wynik

    def edytuj_uwagi_wiersza(self):
        rows = self._zaznaczone_indeksy()
        if not rows:
            QMessageBox.information(self, APP, "Zaznacz wiersz pomiarowy w tabeli.")
            return
        pom_rows = [idx for idx in rows if self.w["wiersze"][idx]["rodzaj"] == "P"]
        if not pom_rows:
            QMessageBox.information(self, APP, "Zaznacz wiersz pomiarowy (nie nagłówek grupy).")
            return
        r = self.w["wiersze"][pom_rows[0]]
        akt = r["dane"].get("uw", "")
        obw = r["dane"].get("nazwa", "")
        dlg = DialogUwagWiersza(self, self.ed.db, akt, obw, self._zbierz_zestawienie_uwag())
        if dlg.exec():
            txt = dlg.wynik()
            for idx in pom_rows:
                self.w["wiersze"][idx]["dane"]["uw"] = txt
            self.wypelnij(); self.ed.zmieniono()

    def usun_uwagi_wiersza(self):
        rows = self._zaznaczone_indeksy()
        if not rows:
            return
        zm = False
        for idx in rows:
            if self.w["wiersze"][idx]["rodzaj"] == "P" and self.w["wiersze"][idx]["dane"].get("uw"):
                self.w["wiersze"][idx]["dane"]["uw"] = ""
                zm = True
        if zm:
            self.wypelnij(); self.ed.zmieniono()

    def przeksztalc_w_pomiarowe(self):
        rows = self._zaznaczone_indeksy()
        zm = False
        for idx in rows:
            r = self.w["wiersze"][idx]
            if r["rodzaj"] == "G":
                r["rodzaj"] = "P"
                oblicz(self.w["typ"], self.w["params"], r["dane"])
                zm = True
        if zm:
            self.wypelnij(); self.ed.zmieniono()

    def przeksztalc_w_opisowe(self):
        rows = self._zaznaczone_indeksy()
        zm = False
        for idx in rows:
            r = self.w["wiersze"][idx]
            if r["rodzaj"] == "P":
                nazwa = r["dane"].get("nazwa", "")
                r["rodzaj"] = "G"
                r["dane"] = {"nazwa": nazwa}
                zm = True
        if zm:
            self.wypelnij(); self.ed.zmieniono()

    def utworz_grupe_z_zaznaczonych(self):
        rows = self._zaznaczone_indeksy()
        if not rows:
            return
        d = OknoObwodow(self, self.ed.db, "GRUPA")
        if d.exec() and d.wybrane():
            nazwa_grupy = d.wybrane()[0]
        else:
            t, ok = QInputDialog.getText(self, "Nowa grupa", "Nazwa grupy (np. Łazienka):")
            if not ok or not t.strip():
                return
            nazwa_grupy = t.strip()
        pierwszy = rows[0]
        self.w["wiersze"].insert(pierwszy, {"rodzaj": "G", "dane": {"nazwa": nazwa_grupy}})
        self.wypelnij()
        self.t.setCurrentCell(pierwszy, 0)
        self.ed.zmieniono()

    def ustaw_wartosc_specjalna(self, znak):
        rows = self._zaznaczone_indeksy()
        if not rows:
            return
        kol_idx = self.t.currentColumn()
        if kol_idx <= 0:
            return
        k, _, rodz = TYPY[self.w["typ"]]["kol"][kol_idx - 1]
        if rodz in ("c", "obw", "zab", "rcd"):
            return
        for idx in rows:
            r = self.w["wiersze"][idx]
            if r["rodzaj"] == "P":
                r["dane"][k] = znak
                oblicz(self.w["typ"], self.w["params"], r["dane"])
        self.wypelnij(); self.ed.zmieniono()

    def pokaz_menu_kontekstowe(self, pos):
        if self.w is None:
            return
        m = QMenu(self)
        st = self.style()
        rows = self._zaznaczone_indeksy()
        ma_wiersze = len(rows) > 0
        ma_pomiary = any(self.w["wiersze"][i]["rodzaj"] == "P" for i in rows)
        ma_grupy = any(self.w["wiersze"][i]["rodzaj"] == "G" for i in rows)
        ma_uwagi = any(self.w["wiersze"][i]["rodzaj"] == "P" and bool(self.w["wiersze"][i]["dane"].get("uw")) for i in rows)

        m.addAction(st.standardIcon(QStyle.SP_FileIcon), "Dodaj pomiar poniżej", self.dodaj_pomiar)
        m.addAction(st.standardIcon(QStyle.SP_DirIcon), "Dodaj opis grupy pomiarów poniżej", self.dodaj_grupe)
        m.addSeparator()

        a_pow = m.addAction("Powiel	Ctrl + D", self.kopiuj)
        a_pow.setEnabled(ma_wiersze)
        m.addAction("Kreator	F6", self.kreator)

        a_kop = m.addAction("Kopiuj	Ctrl + C", self.kopiuj_wiersze)
        a_kop.setEnabled(ma_wiersze)
        a_wyt = m.addAction("Wytnij	Ctrl + X", self.wytnij_wiersze)
        a_wyt.setEnabled(ma_wiersze)
        a_wkl = m.addAction("Wklej	Ctrl + V", self.wklej_wiersze)
        a_wkl.setEnabled(bool(self._schowek_wierszy))
        m.addSeparator()

        a_uw = m.addAction(st.standardIcon(QStyle.SP_MessageBoxInformation), "Uwagi", self.edytuj_uwagi_wiersza)
        a_uw.setEnabled(ma_pomiary)
        a_uuw = m.addAction("Usuń uwagi", self.usun_uwagi_wiersza)
        a_uuw.setEnabled(ma_uwagi)
        m.addSeparator()

        a_na_pom = m.addAction("Przekształć w linie pomiarowe", self.przeksztalc_w_pomiarowe)
        a_na_pom.setEnabled(ma_grupy)
        a_na_opis = m.addAction("Przekształć w linie opisowe", self.przeksztalc_w_opisowe)
        a_na_opis.setEnabled(ma_pomiary)
        m.addSeparator()

        a_gr = m.addAction("Utwórz grupę z zaznaczonych obwodów", self.utworz_grupe_z_zaznaczonych)
        a_gr.setEnabled(ma_pomiary)

        m_spec = m.addMenu("Wartości specjalne")
        m_spec.setEnabled(ma_pomiary)
        for etyk, znak in [
            ("Brak pomiaru / nie dotyczy (—)", "—"),
            ("Powyżej zakresu (> 1000)", "> 1000"),
            ("Powyżej zakresu (> 2000)", "> 2000"),
            ("Poniżej zakresu (< 0,01)", "< 0,01"),
            ("Wyczyść komórkę", ""),
        ]:
            m_spec.addAction(etyk, lambda _=0, z=znak: self.ustaw_wartosc_specjalna(z))

        m.addSeparator()
        a_usun = m.addAction(st.standardIcon(QStyle.SP_TrashIcon), "Usuń	F8", self.usun)
        a_usun.setEnabled(ma_wiersze)

        m.exec(pos)

    def dwuklik(self, i, j):
        self._timer_klik.stop()
        self._klik_cel = None
        self._ostatni_klik = (i, j)
        if self.w is None:
            return
        r = self.w["wiersze"][i]
        if r["rodzaj"] == "G":
            d = OknoObwodow(self, self.ed.db, "GRUPA")
            if d.exec() and d.wybrane():
                r["dane"]["nazwa"] = d.wybrane()[0]
                self.wypelnij(); self.ed.zmieniono()
            return
        if j == 0:
            return
        k, h, rodz = TYPY[self.w["typ"]]["kol"][j - 1]
        db = self.ed.db
        if rodz == "obw":
            d = OknoObwodow(self, db, self.w["typ"])
            if d.exec() and d.wybrane():
                r["dane"]["nazwa"] = d.wybrane()[0]
                self.wypelnij(); self.ed.zmieniono()
            return
        if rodz == "zab":
            d = OknoZabezpieczen(self, db, wybor="N")
            if d.exec() and d.wynik:
                nazwa, i_n, ta, ia = d.wynik
                r["dane"].update({"typ": nazwa, "In": i_n, "ta": ta, "Ia": ia})
                oblicz(self.w["typ"], self.w["params"], r["dane"]); self.wypelnij(); self.ed.zmieniono()
            return
        if rodz == "rcd":
            d = OknoZabezpieczen(self, db, wybor="R")
            if d.exec() and d.wynik:
                r["dane"]["typ"] = d.wynik; self.wypelnij(); self.ed.zmieniono()
            return
        if rodz == "oc":
            it = self.t.item(i, j)
            if it:
                self.t.editItem(it)
            return
        if rodz.startswith("l:"):
            opcje = rodz[2:].split("|")
            v, ok = QInputDialog.getItem(self, h, h, opcje, max(0, opcje.index(r["dane"].get(k))) if r["dane"].get(k) in opcje else 0, False)
            if ok:
                r["dane"][k] = v; oblicz(self.w["typ"], self.w["params"], r["dane"]); self.wypelnij(); self.ed.zmieniono()
            return
        if rodz in ("n", "t"):
            it = self.t.item(i, j)
            if it and (it.flags() & Qt.ItemIsEditable):
                self.t.editItem(it)

    def wiersz_akt(self):
        return self.t.currentRow()

    def nastepny(self, r, c):
        """Przejdź do tej samej kolumny w następnym wierszu pomiaru i otwórz edycję."""
        w = self.w["wiersze"]
        for i in range(r + 1, len(w)):
            if w[i]["rodzaj"] == "P":
                self.t.setCurrentCell(i, c)
                it = self.t.item(i, c)
                if it and it.flags() & Qt.ItemIsEditable:
                    self.t.editItem(it)
                return

    def kreator(self):
        d = KreatorWierszy(self)
        if not d.exec():
            return
        grupy, obw = d.zaznaczone(d.lg), d.zaznaczone(d.lo)
        if not obw:
            QMessageBox.information(self, APP, "Nie zaznaczono żadnego obwodu."); return
        if not grupy:
            grupy = ["(bez grupy)"]
        nowe = []
        for g in grupy:
            if g != "(bez grupy)":
                nowe.append({"rodzaj": "G", "dane": {"nazwa": g}})
            for o in obw:
                dane = {"nazwa": o}
                if d.zab:
                    n, i_n, ta, ia = d.zab
                    dane.update({"typ": n, "In": i_n, "ta": ta, "Ia": ia})
                if self.w["typ"] in ("ODGR", "UZIOM"):
                    dane["Rw"] = rw_domyslne(self.w["typ"])
                nowe.append({"rodzaj": "P", "dane": dane})
        i = self.wiersz_akt()
        poz = i + 1 if i >= 0 else len(self.w["wiersze"])
        self.w["wiersze"][poz:poz] = nowe
        self.wypelnij(); self.ed.zmieniono(); self.ed.odswiez_etykiety()
        # ustaw kursor na pierwszej kolumnie z wynikiem do wpisania
        kol = TYPY[self.w["typ"]]["kol"]
        cel = next((j for j, k in enumerate(kol, 1) if k[2] == "n" and k[0] not in ("In", "Ia", "ta")), 2)
        pierwszy = next(j for j in range(poz, poz + len(nowe)) if self.w["wiersze"][j]["rodzaj"] == "P")
        self.t.setCurrentCell(pierwszy, cel); self.t.setFocus()

    def _docelowe_indeksy_wierszy(self, wymus_wszystkie=False):
        wiersze = self.w["wiersze"]
        if not wymus_wszystkie:
            zazn = sorted({x.row() for x in self.t.selectedIndexes() if 0 <= x.row() < len(wiersze) and wiersze[x.row()]["rodzaj"] == "P"})
            if len(zazn) > 1:
                return zazn
        return [i for i, r in enumerate(wiersze) if r["rodzaj"] == "P"]

    def ustaw_ogl_tak(self):
        if self.w is None or self.w["typ"] != "OGL":
            return
        indeksy = self._docelowe_indeksy_wierszy()
        if not indeksy:
            QMessageBox.information(self, APP, "Brak punktów oględzin do ustawienia."); return
        for i in indeksy:
            self.w["wiersze"][i]["dane"]["wynik"] = "Tak"
            oblicz("OGL", self.w["params"], self.w["wiersze"][i]["dane"])
        self.wypelnij(); self.ed.zmieniono()

    def nowy_wiersz(self, rodzaj):
        d = {}
        i = self.wiersz_akt()
        # domyślne wartości z poprzedniego pomiaru (typ zabezpieczenia, In, ta…)
        if rodzaj == "P":
            prev = [r for r in self.w["wiersze"][: (i + 1 if i >= 0 else len(self.w["wiersze"]))] if r["rodzaj"] == "P"]
            if prev:
                for k in ("typ", "In", "Ia", "ta", "rodz", "Rd", "Rw", "ciag") + tuple(TYPY[self.w["typ"]].get("kopiuj", [])):
                    if k in prev[-1]["dane"]:
                        d[k] = prev[-1]["dane"][k]
            elif self.w["typ"] == "SWZ":
                ost = wczytaj_ustawienia().get("ost_zab_N")
                if ost:
                    d.update({"typ": ost["nazwa"], "In": ost["In"], "ta": ost["ta"], "Ia": ost["Ia"]})
            elif self.w["typ"] == "RCD":
                ost_r = wczytaj_ustawienia().get("ost_zab_R")
                if ost_r:
                    d["typ"] = ost_r
        if rodzaj == "P" and self.w["typ"] in ("ODGR", "UZIOM") and "Rw" not in d:
            d["Rw"] = rw_domyslne(self.w["typ"])  # ostatnio wpisana wartość (na start ODGR 30 Ω jak w PROTON+)
        if rodzaj == "P" and self.w["typ"] == "ODGR" and not d.get("ciag"):
            d["ciag"] = "Tak"  # ciągłość domyślnie „Tak” (jak w PROTON+), zmieniasz na „Nie”, gdy jej brak
        poz = i + 1 if i >= 0 else len(self.w["wiersze"])
        self.w["wiersze"].insert(poz, {"rodzaj": rodzaj, "dane": d})
        self.wypelnij(); self.t.setCurrentCell(poz, 1); self.ed.zmieniono()
        return poz

    def dodaj_pomiar(self):
        d = OknoObwodow(self, self.ed.db, self.w["typ"], wiele=True)
        if not d.exec():
            return
        for n in (d.wybrane() or [""]):
            poz = self.nowy_wiersz("P")
            self.w["wiersze"][poz]["dane"]["nazwa"] = n
        self.wypelnij(); self.t.setCurrentCell(poz, 2)

    def dodaj_grupe(self):
        d = OknoObwodow(self, self.ed.db, "GRUPA")
        if d.exec() and d.wybrane():
            poz = self.nowy_wiersz("G")
            self.w["wiersze"][poz]["dane"]["nazwa"] = d.wybrane()[0]
            self.wypelnij()

    def kopiuj(self):
        i = self.wiersz_akt()
        if i >= 0:
            import copy
            self.w["wiersze"].insert(i + 1, copy.deepcopy(self.w["wiersze"][i]))
            self.wypelnij(); self.t.setCurrentCell(i + 1, 1); self.ed.zmieniono()

    def usun(self):
        rows = sorted({x.row() for x in self.t.selectedIndexes()}, reverse=True)
        if rows and pytaj(self, f"Usunąć zaznaczone wiersze ({len(rows)})?"):
            for i in rows:
                del self.w["wiersze"][i]
            self.wypelnij(); self.ed.zmieniono()

    def przesun(self, o):
        i = self.wiersz_akt(); j = i + o
        if 0 <= i < len(self.w["wiersze"]) and 0 <= j < len(self.w["wiersze"]):
            w = self.w["wiersze"]; w[i], w[j] = w[j], w[i]
            self.wypelnij(); self.t.setCurrentCell(j, self.t.currentColumn()); self.ed.zmieniono()


def jest_html(t):
    return bool(t) and t.lstrip().lower().startswith(("<!doctype html", "<html"))


def html_do_wydruku(t):
    """Treść pola (zwykły tekst albo HTML z edytora) jako fragment HTML do wydruku – z zachowaniem czcionek i kolorów."""
    if not (t or "").strip():
        return ""
    if not jest_html(t):
        return e(t).replace("\n", "<br>")
    m = re.search(r"<body[^>]*>(.*)</body>", t, re.S | re.I)
    srodek = m.group(1) if m else t
    # pomiń domyślne marginesy akapitów z edytora (-qt-…) – zostaw style tekstu
    srodek = re.sub(r"-qt-[a-z-]+:[^;\"]*;?", "", srodek)
    return srodek


class EdytorTekstu(QWidget):
    """Pole tekstowe z paskiem formatowania: czcionka, wielkość, pogrubienie, kursywa, podkreślenie, kolor, wyrównanie, lista."""
    def __init__(self, wysokosc=None):
        super().__init__()
        from PySide6.QtWidgets import QFontComboBox
        from PySide6.QtGui import QTextCharFormat, QTextListFormat
        self._QTextCharFormat, self._QTextListFormat = QTextCharFormat, QTextListFormat
        lay = QVBoxLayout(self); lay.setContentsMargins(0, 0, 0, 0); lay.setSpacing(2)
        tb = QToolBar(); tb.setIconSize(QSize(16, 16))
        tb.setStyleSheet("QToolBar{border:0; spacing:2px} QToolButton{padding:2px 6px}")
        self.f_nazwa = QFontComboBox(); self.f_nazwa.setMaximumWidth(190); self.f_nazwa.setToolTip("Czcionka")
        self.f_nazwa.setCurrentFont(QFont("Arial"))
        self.f_wielk = QComboBox(); self.f_wielk.setEditable(True); self.f_wielk.setMaximumWidth(60); self.f_wielk.setToolTip("Wielkość czcionki")
        self.f_wielk.addItems([str(x) for x in (7, 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28)]); self.f_wielk.setCurrentText("9")
        tb.addWidget(self.f_nazwa); tb.addWidget(self.f_wielk); tb.addSeparator()

        def akcja(tekst, podp, slot, styl=None, spr=True):
            a = QAction(tekst, self); a.setToolTip(podp); a.setCheckable(spr); a.triggered.connect(slot)
            if styl:
                f = a.font(); styl(f); a.setFont(f)
            tb.addAction(a); return a
        self.a_b = akcja("B", "Pogrubienie (Ctrl+B)", self.pogrub, lambda f: f.setBold(True))
        self.a_i = akcja("I", "Kursywa (Ctrl+I)", self.kursywa, lambda f: f.setItalic(True))
        self.a_u = akcja("U", "Podkreślenie (Ctrl+U)", self.podkresl, lambda f: f.setUnderline(True))
        self.a_b.setShortcut(QKeySequence("Ctrl+B")); self.a_i.setShortcut(QKeySequence("Ctrl+I")); self.a_u.setShortcut(QKeySequence("Ctrl+U"))
        for a in (self.a_b, self.a_i, self.a_u):
            a.setShortcutContext(Qt.WidgetWithChildrenShortcut)
        tb.addSeparator()
        akcja("Kolor", "Kolor tekstu", self.kolor, spr=False)
        akcja("Czarny", "Przywróć czarny kolor", lambda: self._ustaw_kolor(QColor("black")), spr=False)
        tb.addSeparator()
        akcja("⯇", "Wyrównaj do lewej", lambda: self.tekst.setAlignment(Qt.AlignLeft), spr=False)
        akcja("≡", "Wyśrodkuj", lambda: self.tekst.setAlignment(Qt.AlignHCenter), spr=False)
        akcja("⯈", "Wyrównaj do prawej", lambda: self.tekst.setAlignment(Qt.AlignRight), spr=False)
        akcja("•", "Lista z punktorami", self.lista, spr=False)
        akcja("Wyczyść format", "Usuń formatowanie zaznaczonego tekstu", self.wyczysc, spr=False)
        lay.addWidget(tb)
        self.tekst = QTextEdit(); self.tekst.setAcceptRichText(True)
        self.tekst.document().setDefaultFont(QFont("Arial", 9))
        if wysokosc:
            self.tekst.setMaximumHeight(wysokosc)
        lay.addWidget(self.tekst)
        self.textChanged = self.tekst.textChanged
        self.f_nazwa.currentFontChanged.connect(lambda f: self._scal(lambda fm: fm.setFontFamilies([f.family()])))
        self.f_wielk.currentTextChanged.connect(self._wielkosc)
        self.tekst.currentCharFormatChanged.connect(self._pokaz_format)

    def _scal(self, zmiana):
        fm = self._QTextCharFormat(); zmiana(fm)
        self.tekst.mergeCurrentCharFormat(fm); self.tekst.setFocus()

    def _wielkosc(self, t):
        v = num(t)
        if v and v > 0:
            self._scal(lambda fm: fm.setFontPointSize(v))

    def pogrub(self):
        self._scal(lambda fm: fm.setFontWeight(QFont.Bold if self.a_b.isChecked() else QFont.Normal))

    def kursywa(self):
        self._scal(lambda fm: fm.setFontItalic(self.a_i.isChecked()))

    def podkresl(self):
        self._scal(lambda fm: fm.setFontUnderline(self.a_u.isChecked()))

    def kolor(self):
        from PySide6.QtWidgets import QColorDialog
        c = QColorDialog.getColor(self.tekst.textColor(), self, "Kolor tekstu")
        if c.isValid():
            self._ustaw_kolor(c)

    def _ustaw_kolor(self, c):
        self._scal(lambda fm: fm.setForeground(QBrush(c)))

    def lista(self):
        k = self.tekst.textCursor()
        if k.currentList():
            fmt_b = k.blockFormat(); fmt_b.setIndent(0); k.setBlockFormat(fmt_b)
            k.currentList().remove(k.block())
        else:
            k.createList(self._QTextListFormat.ListDisc)

    def wyczysc(self):
        k = self.tekst.textCursor()
        fm = self._QTextCharFormat(); fm.setFont(QFont("Arial", 9))
        k.setCharFormat(fm); self.tekst.setCurrentCharFormat(fm)

    def _pokaz_format(self, fm):
        for w in (self.f_nazwa, self.f_wielk):
            w.blockSignals(True)
        fam = fm.fontFamilies() if hasattr(fm, "fontFamilies") else None
        if fam:
            self.f_nazwa.setCurrentFont(QFont(fam[0] if isinstance(fam, (list, tuple)) else str(fam)))
        if fm.fontPointSize() > 0:
            self.f_wielk.setCurrentText(fmt(fm.fontPointSize()))
        for w in (self.f_nazwa, self.f_wielk):
            w.blockSignals(False)
        self.a_b.setChecked(fm.fontWeight() >= QFont.Bold)
        self.a_i.setChecked(fm.fontItalic()); self.a_u.setChecked(fm.fontUnderline())

    # --- wartość pola
    def ustaw(self, t):
        self.tekst.blockSignals(True)
        if jest_html(t):
            self.tekst.setHtml(t)
        else:
            self.tekst.setPlainText(t or "")
        self.tekst.blockSignals(False)

    def wartosc(self):
        if not self.tekst.toPlainText().strip():
            return ""
        return self.tekst.toHtml()

    def toPlainText(self):
        return self.tekst.toPlainText()


NAGLOWEK_USTEREK = "Pomiary z oceną negatywną:"
NAGLOWEK_UWAG = "Wyniki wymagające uwagi:"
KOLOR_NEG = "#C00000"      # ocena negatywna
KOLOR_UWAGI = "#C65911"    # ocena pozytywna, ale z uwagą
TLO_UWAGI = "#FCE4D6"      # tło wiersza w tabeli: ocena „Tak”, ale jest uwaga


def powod_oceny(typ, params, d):
    """Krótki opis, dlaczego pomiar ma ocenę negatywną (wartość zmierzona i dopuszczalna)."""
    p = params or {}
    if typ == "SWZ":
        z, zs = num(d.get("Zsz")), d.get("Zs")
        if z is not None and zs is not None and z > zs:
            return f"Zsz = {fmt(z)} Ω > Zs = {fmt(zs)} Ω"
    elif typ.startswith("RI-"):
        rw = d.get("Rw")
        pom = [(k[0], num(d.get(k[0]))) for k in TYPY[typ]["kol"] if k[2] == "n" and num(d.get(k[0])) is not None]
        if pom and rw is not None:
            k, v = min(pom, key=lambda x: x[1])
            if v < rw:
                return f"{k} = {fmt(v)} MΩ < Rw = {fmt(rw)} MΩ"
    elif typ == "RCD":
        cz = []
        i_n, ia, ta = num(d.get("In")), num(d.get("IA")), num(d.get("tA"))
        if i_n is not None and ia is not None and not (0.5 * i_n <= ia <= i_n):
            cz.append(f"IA = {fmt(ia)} mA (wymagane {fmt(0.5 * i_n)}–{fmt(i_n)} mA)")
        if ta is not None and d.get("tAd") is not None and ta > d["tAd"]:
            cz.append(f"tA = {fmt(ta)} ms > {fmt(d['tAd'])} ms")
        return ", ".join(cz)
    elif typ in ("ODGR", "UZIOM"):
        cz = []
        ru, rw = d.get("Ru"), num(d.get("Rw"))
        if ru is not None and rw is not None and ru > rw:
            cz.append(f"Ru = {fmt(ru)} Ω > Rw = {fmt(rw)} Ω")
        if typ == "ODGR" and d.get("ciag") == "Nie":
            cz.append("brak ciągłości")
        if ru is None and rw is not None:
            cz.append("brak pomiaru rezystancji")
        return ", ".join(cz)
    elif typ == "POCHR":
        r, rd = num(d.get("R")), num(d.get("Rd"))
        if r is not None and rd is not None and r > rd:
            return f"R = {fmt(r)} Ω > R dop. = {fmt(rd)} Ω"
    elif typ == "OGL":
        if d.get("wynik") == "Nie":
            return "wynik oględzin: Nie"
    return ""


class PanelUwagi(QWidget):
    def __init__(self, ed):
        super().__init__()
        self.ed = ed
        lay = QVBoxLayout(self)
        h = QHBoxLayout(); h.addWidget(QLabel("<b>Orzeczenie</b>")); h.addWidget(btn("Wybierz z listy…", self.wybierz_orz)); h.addStretch()
        lay.addLayout(h)
        self.orz = EdytorTekstu(wysokosc=110); lay.addWidget(self.orz)
        h = QHBoxLayout(); h.addWidget(QLabel("<b>Uwagi do pomiarów</b>"))
        bg = btn("Generuj uwagi z pomiarów", self.generuj)
        bg.setToolTip("Wypisuje pomiary z oceną negatywną (na czerwono) i pomiary z oceną „Tak”, które mają uwagę (na pomarańczowo).\n"
                      "Ponowne kliknięcie podmienia wygenerowaną listę – Twój tekst nad nią zostaje.")
        h.addWidget(bg); h.addStretch()
        lay.addLayout(h)
        self.uw = EdytorTekstu(); lay.addWidget(self.uw)
        dol = QHBoxLayout()
        g = QGroupBox("Data następnych badań"); gl = QFormLayout(g)
        self.nast = QDateEdit(); self.nast.setCalendarPopup(True); self.nast.setDisplayFormat("dd.MM.yyyy")
        self.lata = QSpinBox(); self.lata.setRange(1, 10); self.lata.setValue(5); self.lata.setSuffix(" lat")
        b = btn("Ustaw od daty badania", self.ustaw_nast)
        gl.addRow("Nie później niż", self.nast); gl.addRow("Okres", self.lata); gl.addRow(b)
        dol.addWidget(g, 1)
        g = QGroupBox("Wykonawcy pomiarów"); gl = QVBoxLayout(g)
        h = QHBoxLayout(); h.addWidget(btn("Dodaj wybrane…", self.dodaj_wyk, QStyle.SP_FileIcon))
        h.addWidget(btn("Usuń", self.usun_wyk, QStyle.SP_TrashIcon)); h.addStretch(); gl.addLayout(h)
        self.lw = QListWidget(); gl.addWidget(self.lw)
        dol.addWidget(g, 2)
        lay.addLayout(dol)
        self.wyk = []
        for e in (self.orz, self.uw):
            e.textChanged.connect(ed.zmieniono)
        self.nast.dateChanged.connect(ed.zmieniono)

    def laduj(self, p):
        self.orz.ustaw(p["orzeczenie"] or ""); self.uw.ustaw(p["uwagi"] or "")
        if p["nastepne"]:
            self.nast.setDate(s2q(p["nastepne"]))
        else:
            self.nast.setDate(s2q(p["data_bad"]).addYears(5))
        self.wyk = [r["wykonawca_id"] for r in self.ed.db.q("SELECT wykonawca_id FROM prot_wykonawcy WHERE prot_id=? ORDER BY poz", (p["id"],))]
        if not self.wyk:
            # protokół bez pomiarowca (np. utworzony w starszej wersji) – wstaw domyślnego i jego mierniki
            self.wyk = [r["id"] for r in self.ed.db.q("SELECT id FROM wykonawcy WHERE domyslny=1 ORDER BY nazwisko")]
            for w in self.wyk:
                for m in self.ed.db.q("SELECT miernik_id FROM wyk_mierniki WHERE wyk_id=?", (w,)):
                    if m["miernik_id"] not in self.ed.p_nag.mierniki:
                        self.ed.p_nag.mierniki.append(m["miernik_id"])
            if self.wyk:
                self.ed.p_nag.pokaz_mierniki()
                self._dodano_dom = True
        self.pokaz_wyk()

    def pokaz_wyk(self):
        self.lw.clear()
        for w in self.wyk:
            r = self.ed.db.q1("SELECT nazwisko FROM wykonawcy WHERE id=?", (w,))
            if r:
                self.lw.addItem(r["nazwisko"])

    def ustaw_nast(self):
        self.nast.setDate(self.ed.p_nag.dbad.date().addYears(self.lata.value()))

    def wybierz_orz(self):
        rows = self.ed.db.q("SELECT * FROM orzeczenia ORDER BY id")
        def dodaj(okno):
            t, ok = QInputDialog.getMultiLineText(okno, "Nowe orzeczenie", "Treść:")
            if ok and t.strip():
                self.ed.db.x("INSERT INTO orzeczenia(tekst) VALUES(?)", (t.strip(),))
            return [(x["tekst"], (x["tekst"],)) for x in self.ed.db.q("SELECT * FROM orzeczenia ORDER BY id")]
        d = Wybor(self, "Orzeczenia", ["Opis"], [(r["tekst"], (r["tekst"],)) for r in rows], dodaj)
        if d.exec() and d.wybrane():
            self.orz.ustaw(d.wybrane()[0]); self.ed.zmieniono()

    def generuj(self):
        """Lista pomiarów z oceną negatywną (na czerwono) oraz pomiarów z oceną pozytywną, które mają uwagę (na pomarańczowo).
        Ponowne użycie podmienia wcześniej wygenerowaną część – tekst wpisany ręcznie powyżej zostaje."""
        sekcje = []  # (tytuł tabeli, [(linia, negatywna?)]) – w kolejności pomieszczeń i obwodów
        for w, sciezka in self.ed.wszystkie_tabele():
            typ = w["typ"]
            linie, lp = [], 0
            akt_grupa = ""
            for r in w["wiersze"]:
                if r["rodzaj"] == "G":
                    akt_grupa = (r["dane"].get("nazwa") or "").strip()
                    continue
                if r["rodzaj"] != "P":
                    continue
                lp += 1
                o = oblicz(typ, w["params"], r["dane"]).get("ocena")
                obw = (r["dane"].get("nazwa") or "").strip()
                pelna_nazwa = f"{akt_grupa} – {obw}" if akt_grupa else obw
                uw_w = (r["dane"].get("uw") or "").strip()
                if o in OCENY_NEGATYWNE:
                    powod = powod_oceny(typ, w["params"], r["dane"])
                    linie.append((f"- {lp}. {pelna_nazwa}" + (f": {powod}" if powod else "") + f" – ocena: {o}" +
                                  (f" ({uw_w})" if uw_w else ""), True))
                elif uw_w:
                    linie.append((f"- {lp}. {pelna_nazwa}: {uw_w}" + (f" (ocena: {o})" if o else ""), False))
            if linie:
                sekcje.append((f'{sciezka}{typ} – {TYPY[typ]["tytul"]}', linie))
        neg = poz = sekcje  # dla sprawdzenia „nic nie ma”
        doc = self.uw.tekst.document()
        from PySide6.QtGui import QTextCursor, QTextCharFormat
        stary = doc.find(NAGLOWEK_UWAG)
        if stary.isNull():
            stary = doc.find(NAGLOWEK_USTEREK)  # lista z wersji 1.40
        if not neg and not poz:
            if not stary.isNull():
                stary.movePosition(QTextCursor.StartOfBlock)
                stary.movePosition(QTextCursor.End, QTextCursor.KeepAnchor); stary.removeSelectedText()
                QMessageBox.information(self, APP, "Brak pomiarów z oceną negatywną i z uwagami – usunięto wcześniej wygenerowaną listę.")
            else:
                QMessageBox.information(self, APP, "Brak pomiarów z oceną negatywną i pomiarów z uwagami.")
            return
        k = QTextCursor(doc)
        if not stary.isNull():
            k = stary; k.movePosition(QTextCursor.StartOfBlock)
            k.movePosition(QTextCursor.End, QTextCursor.KeepAnchor); k.removeSelectedText()
        else:
            k.movePosition(QTextCursor.End)
            if doc.toPlainText().strip():
                k.insertBlock(); k.insertBlock()
        zwykly = QTextCharFormat(); zwykly.setFont(QFont("Arial", 9)); zwykly.setForeground(QBrush(QColor("black")))
        gruby = QTextCharFormat(zwykly); gruby.setFontWeight(QFont.Bold)
        czerw = QTextCharFormat(zwykly); czerw.setForeground(QBrush(QColor(KOLOR_NEG)))
        czerw_g = QTextCharFormat(czerw); czerw_g.setFontWeight(QFont.Bold)
        pom = QTextCharFormat(zwykly); pom.setForeground(QBrush(QColor(KOLOR_UWAGI)))
        pom_g = QTextCharFormat(pom); pom_g.setFontWeight(QFont.Bold)
        k.insertText(NAGLOWEK_UWAG, gruby)
        k.insertText("  (", zwykly); k.insertText("ocena negatywna", czerw_g); k.insertText(", ", zwykly)
        k.insertText("ocena pozytywna z uwagą", pom_g); k.insertText(")", zwykly)
        # każde pomieszczenie / tabela razem: najpierw nagłówek, potem jej obwody po kolei
        for tytul, linie in sekcje:
            k.insertBlock(); k.insertText(tytul, gruby)
            for l, ujemna in linie:
                k.insertBlock(); k.insertText(l, czerw if ujemna else pom)
        self.ed.zmieniono()

    def dodaj_wyk(self):
        rows = self.ed.db.q("SELECT * FROM wykonawcy WHERE aktywny=1 ORDER BY nazwisko")
        d = Wybor(self, "Wykonawcy pomiarów", ["Imię i nazwisko", "Funkcja"], [(r["id"], (r["nazwisko"], r["funkcja"])) for r in rows], wiele=True)
        if d.exec():
            for w in d.wybrane():
                if w not in self.wyk:
                    self.wyk.append(w)
                    for m in self.ed.db.q("SELECT miernik_id FROM wyk_mierniki WHERE wyk_id=?", (w,)):
                        if m["miernik_id"] not in self.ed.p_nag.mierniki:
                            self.ed.p_nag.mierniki.append(m["miernik_id"])
            self.ed.p_nag.pokaz_mierniki()
            self.pokaz_wyk(); self.ed.zmieniono()

    def usun_wyk(self):
        r = self.lw.currentRow()
        if r >= 0:
            del self.wyk[r]; self.pokaz_wyk(); self.ed.zmieniono()

    def zapisz(self, pid):
        db = self.ed.db
        db.c.execute("UPDATE protokoly SET orzeczenie=?,uwagi=?,nastepne=? WHERE id=?",
                     (self.orz.wartosc(), self.uw.wartosc(), q2s(self.nast.date()), pid))
        db.c.execute("DELETE FROM prot_wykonawcy WHERE prot_id=?", (pid,))
        for i, w in enumerate(self.wyk):
            db.c.execute("INSERT INTO prot_wykonawcy VALUES(?,?,?)", (pid, w, i))


def tekst_z_pliku(p):
    """Tekst z pliku .txt lub .docx (same akapity)."""
    if p.lower().endswith(".docx"):
        import zipfile
        with zipfile.ZipFile(p) as z:
            x = z.read("word/document.xml").decode("utf-8")
        akap = []
        for par in re.findall(r"<w:p[ >].*?</w:p>", x, re.S):
            t = "".join(re.findall(r"<w:t[^>]*>(.*?)</w:t>", par, re.S))
            akap.append(html.unescape(t))
        return "\n".join(akap).strip()
    for kod in ("utf-8-sig", "cp1250", "latin-1"):
        try:
            with open(p, encoding=kod) as f:
                return f.read().strip()
        except UnicodeDecodeError:
            continue
    return ""


class DialogDomyslnychDok(QDialog):
    """Które szablony trafiają automatycznie do każdego nowego protokołu."""
    def __init__(self, rodzic, db):
        super().__init__(rodzic)
        self.db = db
        self.setWindowTitle("Dokumenty domyślne dla nowych protokołów")
        self.resize(560, 420)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Zaznacz dokumenty (normy), które mają być dodawane do <b>każdego nowego protokołu</b>:"))
        self.l = QListWidget()
        for r in db.q("SELECT * FROM szablony ORDER BY id"):
            it = QListWidgetItem(r["tytul"] + (f"   [{r['typy']}]" if r["typy"] else ""))
            it.setData(Qt.UserRole, r["id"]); it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked if r["domyslny"] else Qt.Unchecked)
            self.l.addItem(it)
        lay.addWidget(self.l)
        h = QHBoxLayout()
        h.addWidget(btn("Dodaj nowy szablon z pliku…", self.z_pliku, QStyle.SP_DialogOpenButton)); h.addStretch()
        lay.addLayout(h)
        lay.addWidget(QLabel("Szablony edytujesz w menu Kartoteki → Szablony."))
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.zapisz); bb.rejected.connect(self.reject); lay.addWidget(bb)

    def z_pliku(self):
        p, _ = QFileDialog.getOpenFileName(self, "Wybierz plik z treścią", os.path.expanduser("~"), "Tekst lub Word (*.txt *.docx)")
        if not p:
            return
        tresc = tekst_z_pliku(p)
        tyt = os.path.splitext(os.path.basename(p))[0]
        nid = self.db.x("INSERT INTO szablony(tytul,tresc,typy,domyslny) VALUES(?,?,?,1)", (tyt, tresc, RODZ_DOK[0][0]))
        it = QListWidgetItem(tyt); it.setData(Qt.UserRole, nid); it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
        it.setCheckState(Qt.Checked); self.l.addItem(it)

    def zapisz(self):
        for i in range(self.l.count()):
            it = self.l.item(i)
            self.db.c.execute("UPDATE szablony SET domyslny=? WHERE id=?", (1 if it.checkState() == Qt.Checked else 0, it.data(Qt.UserRole)))
        self.db.c.commit()
        self.accept()


class PanelDokumenty(QWidget):
    def __init__(self, ed):
        super().__init__()
        self.ed = ed
        lay = QVBoxLayout(self)
        h = QHBoxLayout()
        h.addWidget(btn("Dodaj z szablonu…", self.z_szablonu, QStyle.SP_FileIcon))
        h.addWidget(btn("Dobierz normy i opisy do pomiarów", self.dobierz))
        h.addWidget(btn("Wczytaj z pliku…", self.z_pliku, QStyle.SP_DialogOpenButton))
        h.addWidget(btn("Dodaj pusty", self.pusty))
        h.addWidget(btn("Usuń", self.usun, QStyle.SP_TrashIcon)); h.addStretch()
        lay.addLayout(h)
        h = QHBoxLayout()
        h.addWidget(btn("W górę", lambda: self.przesun(-1), QStyle.SP_ArrowUp)); h.addWidget(btn("W dół", lambda: self.przesun(1), QStyle.SP_ArrowDown))
        h.addWidget(btn("Zapisz jako szablon", self.jako_szablon))
        h.addWidget(btn("Odśwież z szablonu", self.odswiez_z_szablonu, QStyle.SP_BrowserReload))
        h.addWidget(btn("Domyślne dla nowych protokołów…", self.domyslne))
        h.addStretch()
        lay.addLayout(h)
        sp = QSplitter(Qt.Horizontal)
        self.lista = QListWidget(); self.lista.currentRowChanged.connect(self.pokaz)
        self.lista.setMinimumWidth(200)  # żeby tytuły dokumentów nie były ucięte
        sp.addWidget(self.lista)
        p = QWidget(); pl = QVBoxLayout(p); pl.setContentsMargins(0, 0, 0, 0)
        self.tyt = QLineEdit(); self.tres = QPlainTextEdit()
        self.rodz = QComboBox(); self.rodz.addItems([r for r, _ in RODZ_DOK])
        pl.addWidget(QLabel("Tytuł")); pl.addWidget(self.tyt)
        self.rodz.setVisible(False)  # ustawiane w Kartoteki → Szablony, w protokole tylko informacja
        self.l_rodz = QLabel(); self.l_rodz.setStyleSheet("color:#555"); self.l_rodz.setWordWrap(True)
        pl.addWidget(self.l_rodz)
        pl.addWidget(QLabel("<i>Pozycja, która jest już w dokumencie wyżej, nie drukuje się drugi raz. "
                            "Przy jakim pomiarze drukuje się dokument, ustawiasz w Kartoteki → Szablony.</i>", wordWrap=True))
        pl.addWidget(QLabel("Treść (gdzie się drukuje – ustawisz w „Opcje wydruku…”)")); pl.addWidget(self.tres)
        sp.addWidget(p); sp.setSizes([280, 720]); sp.setStretchFactor(1, 1)
        lay.addWidget(sp)
        self.dok = []
        self.tyt.textEdited.connect(self.zmiana); self.tres.textChanged.connect(self.zmiana)
        self.rodz.currentTextChanged.connect(self.zmiana)
        self.akt = -1

    def laduj(self, pid):
        self.dok = [dict(tytul=r["tytul"], tresc=r["tresc"], typy=r["typy"] or "")
                    for r in self.ed.db.q("SELECT * FROM prot_dokumenty WHERE prot_id=? ORDER BY poz", (pid,))]
        self.odswiez()

    def _typy_w_protokole(self):
        if not hasattr(self.ed, "korzen"):
            return set()
        return {t["typ"] for t, _ in self.ed.wszystkie_tabele() if any(r["rodzaj"] == "P" for r in t["wiersze"])}

    def _etykiety(self):
        """Tytuł + czego dotyczy; wyszarzone, jeśli dokument nie wydrukuje się (i dlaczego)."""
        stan = dokumenty_do_druku(self.dok, self._typy_w_protokole())
        for i, (d, tr, powod) in enumerate(stan):
            it = self.lista.item(i)
            if it is None:
                continue
            kody = kody_dok(self.dok[i].get("typy"))
            tekst = self.dok[i]["tytul"] + (f"   [{', '.join(k.rstrip('-') for k in kody)}]" if kody else "   [ogólne]")
            if tr is None:
                tekst += f"   – nie drukuje się: {powod}"
                it.setForeground(QBrush(QColor("#999")))
            else:
                it.setForeground(QBrush(QColor("black")))
            it.setText(tekst)

    def showEvent(self, ev):
        super().showEvent(ev)
        self._etykiety()

    def odswiez(self, wybierz=0):
        self.lista.blockSignals(True); self.lista.clear()
        for d in self.dok:
            self.lista.addItem(d["tytul"])
        self._etykiety()
        self.lista.blockSignals(False)
        self.akt = -1
        if self.dok:
            wybierz = max(0, min(wybierz, len(self.dok) - 1))
            self.lista.setCurrentRow(wybierz); self.pokaz(wybierz)
        else:
            self.tyt.clear(); self.tres.clear()

    def pokaz(self, i):
        self.akt = -1
        if 0 <= i < len(self.dok):
            d = self.dok[i]
            self.tyt.setText(d["tytul"])
            self.rodz.blockSignals(True); self.rodz.setCurrentText(d.get("typy") or RODZ_DOK[0][0]); self.rodz.blockSignals(False)
            kody = kody_dok(d.get("typy"))
            self.l_rodz.setText("Drukuje się zawsze (dokument ogólny)." if not kody else
                                f"Drukuje się tylko, gdy w protokole jest pomiar: {d.get('typy')}.")
            self.tres.blockSignals(True); self.tres.setPlainText(d["tresc"]); self.tres.blockSignals(False)
            self.akt = i

    def zmiana(self, *_):
        if 0 <= self.akt < len(self.dok):
            d = self.dok[self.akt]
            d["tytul"] = self.tyt.text(); d["tresc"] = self.tres.toPlainText(); d["typy"] = self.rodz.currentText()
            self._etykiety(); self.ed.zmieniono()

    def _dodaj(self, nowe):
        if nowe:
            self.dok.extend(nowe); self.odswiez(len(self.dok) - 1); self.ed.zmieniono()

    def z_szablonu(self):
        rows = self.ed.db.q("SELECT * FROM szablony ORDER BY id")
        d = Wybor(self, "Szablony – zaznacz jeden lub kilka (Ctrl+klik)", ["Tytuł", "Dotyczy pomiarów"],
                  [(r["id"], (r["tytul"], r["typy"] or "")) for r in rows], wiele=True)
        if d.exec() and d.wybrane():
            nowe = []
            for sid in d.wybrane():
                r = self.ed.db.q1("SELECT * FROM szablony WHERE id=?", (sid,))
                nowe.append(dict(tytul=r["tytul"], tresc=r["tresc"], typy=r["typy"] or ""))
            self._dodaj(nowe)

    def dobierz(self):
        """Dodaje szablony norm dla rodzajów pomiarów, które są w protokole (bez powtórzeń)."""
        typy = self._typy_w_protokole()
        mam = {d["tytul"] for d in self.dok}
        nowe = []
        for r in self.ed.db.q("SELECT * FROM szablony ORDER BY id"):
            k = kody_dok(r["typy"])
            if r["tytul"] in mam:
                continue
            if (not k and r["domyslny"]) or any(t.startswith(x) for t in typy for x in k):
                kand = dict(tytul=r["tytul"], tresc=r["tresc"], typy=r["typy"] or "")
                # pomiń, jeśli wszystkie jego pozycje są już w dokumentach protokołu (np. w pełnej liście ogólnej)
                if dokumenty_do_druku(self.dok + nowe + [kand], typy)[-1][1] is None:
                    continue
                nowe.append(kand)
        if not nowe:
            QMessageBox.information(self, APP, "Nic do dodania – pasujące normy są już w dokumentach tego protokołu "
                                    "(albo w protokole nie ma jeszcze wyników)."); return
        self._dodaj(nowe)

    def odswiez_z_szablonu(self):
        i = self.lista.currentRow()
        if i < 0:
            return
        d = self.dok[i]
        r = self.ed.db.q1("SELECT * FROM szablony WHERE tytul=?", (d["tytul"],))
        if not r:
            QMessageBox.information(self, APP, f"W Kartoteki → Szablony nie ma szablonu o nazwie „{d['tytul']}”."); return
        if (r["tresc"] or "") == (d["tresc"] or "") and (r["typy"] or "") == (d.get("typy") or ""):
            QMessageBox.information(self, APP, "Ten dokument jest już taki sam jak szablon."); return
        if pytaj(self, f"Podmienić treść dokumentu „{d['tytul']}” na aktualną z szablonu?"):
            d["tresc"], d["typy"] = r["tresc"] or "", r["typy"] or ""
            self.odswiez(i); self.ed.zmieniono()

    def z_pliku(self):
        p, _ = QFileDialog.getOpenFileName(self, "Wybierz plik z treścią", os.path.expanduser("~"), "Tekst lub Word (*.txt *.docx)")
        if p:
            self._dodaj([dict(tytul=os.path.splitext(os.path.basename(p))[0], tresc=tekst_z_pliku(p), typy=RODZ_DOK[0][0])])

    def pusty(self):
        self._dodaj([dict(tytul="Nowy dokument dodatkowy", tresc="", typy=RODZ_DOK[0][0])])

    def usun(self):
        i = self.lista.currentRow()
        if i >= 0 and pytaj(self, "Usunąć dokument z protokołu?"):
            del self.dok[i]; self.odswiez(i); self.ed.zmieniono()

    def przesun(self, o):
        i = self.lista.currentRow(); j = i + o
        if 0 <= i < len(self.dok) and 0 <= j < len(self.dok):
            self.dok[i], self.dok[j] = self.dok[j], self.dok[i]; self.odswiez(j); self.ed.zmieniono()

    def jako_szablon(self):
        i = self.lista.currentRow()
        if i < 0:
            return
        d = self.dok[i]; db = self.ed.db
        r = db.q1("SELECT id FROM szablony WHERE tytul=?", (d["tytul"],))
        if r:
            if not pytaj(self, f"Szablon „{d['tytul']}” już jest. Zastąpić jego treść?"):
                return
            db.x("UPDATE szablony SET tresc=?, typy=? WHERE id=?", (d["tresc"], d["typy"], r["id"]))
        else:
            db.x("INSERT INTO szablony(tytul,tresc,typy,domyslny) VALUES(?,?,?,0)", (d["tytul"], d["tresc"], d["typy"]))
        QMessageBox.information(self, APP, "Zapisano w Kartoteki → Szablony.")

    def domyslne(self):
        DialogDomyslnychDok(self, self.ed.db).exec()

    def uzupelnij_domyslne(self, pid):
        """Raz na protokół: dokłada brakujące dokumenty domyślne (akty i opisy badań) – także w starych protokołach.
        Dokument, który potem sam usuniesz, już nie wraca. Opisy drukują się tylko przy pomiarach, których dotyczą."""
        p = self.ed.db.q1("SELECT opcje_druku FROM protokoly WHERE id=?", (pid,))
        try:
            op = json.loads(p["opcje_druku"] or "{}") if p else {}
        except Exception:
            op = {}
        if op.get("dok_domyslne_ok"):
            return False
        mam = {d["tytul"] for d in self.dok}
        nowe = [dict(tytul=r["tytul"], tresc=r["tresc"], typy=r["typy"] or "")
                for r in self.ed.db.q("SELECT * FROM szablony WHERE domyslny=1 ORDER BY id") if r["tytul"] not in mam]
        if nowe:
            self.dok.extend(nowe); self.odswiez()
        return bool(nowe)

    def zapisz(self, pid):
        self.ed.db.c.execute("DELETE FROM prot_dokumenty WHERE prot_id=?", (pid,))
        for i, d in enumerate(self.dok):
            self.ed.db.c.execute("INSERT INTO prot_dokumenty(prot_id,tytul,tresc,poz,typy) VALUES(?,?,?,?,?)",
                                 (pid, d["tytul"], d["tresc"], i, d.get("typy", "")))
        p = self.ed.db.q1("SELECT opcje_druku FROM protokoly WHERE id=?", (pid,))
        try:
            op = json.loads(p["opcje_druku"] or "{}") if p else {}
        except Exception:
            op = {}
        if not op.get("dok_domyslne_ok"):
            op["dok_domyslne_ok"] = True
            self.ed.db.c.execute("UPDATE protokoly SET opcje_druku=? WHERE id=?", (json.dumps(op), pid))


def wczytaj_drzewo(db, pid):
    """Zwraca listę węzłów (słowniki) z dziećmi i wierszami."""
    wez = {r["id"]: dict(id=r["id"], parent=r["parent_id"], typ=r["typ"], nazwa=r["nazwa"] or "", rodzaj=r["rodzaj"],
                         poz=r["poz"], params=json.loads(r["params"] or "{}"), dzieci=[], wiersze=[])
           for r in db.q("SELECT * FROM wezly WHERE prot_id=? ORDER BY poz", (pid,))}
    for w in wez.values():
        if w["typ"] != "OBIEKT":
            w["wiersze"] = [dict(rodzaj=r["rodzaj"], dane=json.loads(r["dane"] or "{}"))
                            for r in db.q("SELECT * FROM wiersze WHERE wezel_id=? ORDER BY poz", (w["id"],))]
    korzen = []
    for w in sorted(wez.values(), key=lambda x: x["poz"]):
        if w["parent"] and w["parent"] in wez:
            wez[w["parent"]]["dzieci"].append(w)
        else:
            korzen.append(w)
    return korzen


def zapisz_drzewo(db, pid, korzen):
    ids = [r["id"] for r in db.q("SELECT id FROM wezly WHERE prot_id=?", (pid,))]
    for i in ids:
        db.c.execute("DELETE FROM wiersze WHERE wezel_id=?", (i,))
    db.c.execute("DELETE FROM wezly WHERE prot_id=?", (pid,))

    def zap(w, parent, poz):
        nid = db.c.execute("INSERT INTO wezly(prot_id,parent_id,typ,nazwa,rodzaj,poz,params) VALUES(?,?,?,?,?,?,?)",
                           (pid, parent, w["typ"], w.get("nazwa", ""), w.get("rodzaj"), poz, json.dumps(w.get("params", {}), ensure_ascii=False))).lastrowid
        for j, r in enumerate(w.get("wiersze", [])):
            db.c.execute("INSERT INTO wiersze(wezel_id,poz,rodzaj,dane) VALUES(?,?,?,?)", (nid, j, r["rodzaj"], json.dumps(r["dane"], ensure_ascii=False)))
        for j, d in enumerate(w.get("dzieci", [])):
            zap(d, nid, j)
    for i, w in enumerate(korzen):
        zap(w, None, i)


def _idx(lst, w):
    """Indeks węzła na liście wg tożsamości (dwa jednakowe węzły to nadal różne węzły)."""
    for i, x in enumerate(lst):
        if x is w:
            return i
    return -1


def _klucz_naturalny(t):
    return [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", (t or "").lower())]


class DrzewoProtokolu(QTreeWidget):
    """Drzewo z przenoszeniem elementów myszką (przeciągnij i upuść), edycją 1 klikiem i menu PPM."""
    def __init__(self, ed):
        super().__init__()
        self.ed = ed
        self.setHeaderHidden(True)
        self.setMinimumWidth(24)
        self.setDragDropMode(QAbstractItemView.InternalMove)
        self.setDefaultDropAction(Qt.MoveAction)
        self.setDropIndicatorShown(True)
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.setToolTip("Kilka elementów naraz: Ctrl+klik (pojedynczo) albo Shift+klik (zakres).\n"
                        "Kliknij nazwę pomieszczenia ponownie, aby ją edytować, przeciągnij myszką lub użyj PPM.")
        self._ostatni_it = None
        self._timer_edycji = QTimer(self)
        self._timer_edycji.setSingleShot(True)
        self._timer_edycji.timeout.connect(self._uruchom_edycje_inline)
        self.itemClicked.connect(self._klik_w_wezel)
        self.itemDoubleClicked.connect(lambda *_: self._timer_edycji.stop())
        self.itemChanged.connect(self._zatwierdz_nazwe_inline)

    def _klik_w_wezel(self, it, col):
        k = it.data(0, Qt.UserRole)
        if k and k[0] == "W" and self.ed.mapa.get(k[1], {}).get("typ") == "OBIEKT":
            if self._ostatni_it is it:
                self._timer_edycji.start(320)
            else:
                self._timer_edycji.stop()
        else:
            self._timer_edycji.stop()
        self._ostatni_it = it

    def _uruchom_edycje_inline(self):
        it = self.currentItem()
        if not it:
            return
        k = it.data(0, Qt.UserRole)
        if k and k[0] == "W":
            w = self.ed.mapa.get(k[1])
            if w and w["typ"] == "OBIEKT":
                self.blockSignals(True)
                it.setText(0, w["nazwa"])
                self.blockSignals(False)
                self.editItem(it, 0)

    def _zatwierdz_nazwe_inline(self, it, col):
        k = it.data(0, Qt.UserRole)
        if k and k[0] == "W":
            w = self.ed.mapa.get(k[1])
            nowa = it.text(0).strip()
            if w and w["typ"] == "OBIEKT" and nowa and nowa != w["nazwa"]:
                w["nazwa"] = nowa
                self.ed.zmieniono()
                if self.ed.stos.currentWidget() is self.ed.p_pom and self.ed.p_pom.w is w:
                    self.ed.p_pom.laduj(w)
            self.ed.odswiez_etykiety()

    def dropEvent(self, ev):
        cel = self.itemAt(ev.position().toPoint()) if hasattr(ev, "position") else self.itemAt(ev.pos())
        poz = self.dropIndicatorPosition()
        ev.ignore()  # sami przebudowujemy strukturę, Qt niczego nie przesuwa
        if cel:
            kc = cel.data(0, Qt.UserRole)
            ws = self.ed.wybrane()
            # przebudowa drzewa dopiero po zakończeniu przeciągania
            QTimer.singleShot(0, lambda: self.ed.przenies_wiele(ws, kc, poz))

    def contextMenuEvent(self, ev):
        it = self.itemAt(ev.pos())
        if it and not it.isSelected():
            self.setCurrentItem(it)
        kc = it.data(0, Qt.UserRole) if it else ("WYN", None)
        ws = self.ed.wybrane()
        ma_schowek = bool(self.ed.schowek_drzewa)

        m = QMenu(self)
        st = self.style()

        # Dodawanie
        m_dod = m.addMenu(st.standardIcon(QStyle.SP_FileDialogNewFolder), "Dodaj")
        m_dod.addAction(st.standardIcon(QStyle.SP_DirHomeIcon), "Pomieszczenie / punkt (np. Mieszkanie 01)…", self.ed.dodaj_obiekt)
        menu_wzorow(m_dod, self.ed.db, self.ed.wstaw_wzor)
        m_dod.addSeparator()
        for grupa, typy in MENU_POMIAROW:
            if grupa is None:
                t = typy[0]
                m_dod.addAction(f'{t} – {TYPY[t]["tytul"]}', lambda t=t: self.ed.dodaj_tabele(t))
            else:
                sm = m_dod.addMenu(grupa)
                for t in typy:
                    sm.addAction(f'{t} – {TYPY[t]["tytul"]}', lambda t=t: self.ed.dodaj_tabele(t))

        if ws:
            m.addSeparator()
            a_cut = m.addAction("Wytnij	Ctrl+X", self.ed.wytnij_wezel)
            a_copy = m.addAction("Kopiuj	Ctrl+C", self.ed.kopiuj_wezel)
            a_paste = m.addAction("Wklej	Ctrl+V", lambda: self.ed.wklej_wezel(kc))
            a_paste.setEnabled(ma_schowek)
            m.addAction("Duplikuj	Ctrl+D", self.ed.duplikuj_wezel)
            m.addSeparator()
            if len(ws) == 1 and ws[0]["typ"] == "OBIEKT":
                m.addAction("Zmień nazwę…	F2", self.ed.zmien_nazwe)
                m.addAction(st.standardIcon(QStyle.SP_DirLinkIcon), "Zapisz jako wzór…", lambda: self.ed.zapisz_wzor(ws[0]))
            if all(w["typ"] != "OBIEKT" for w in ws):
                m.addAction("Przenieś do…", self.ed.przenies_do)
            m.addAction(st.standardIcon(QStyle.SP_ArrowUp), "W górę	Ctrl+↑", lambda: self.ed.przesun(-1))
            m.addAction(st.standardIcon(QStyle.SP_ArrowDown), "W dół	Ctrl+↓", lambda: self.ed.przesun(1))
            m.addSeparator()
            m.addAction(st.standardIcon(QStyle.SP_TrashIcon), "Usuń	Del", self.ed.usun_wezel)
        elif kc and kc[0] in ("WYN", "W"):
            m.addSeparator()
            a_paste = m.addAction("Wklej	Ctrl+V", lambda: self.ed.wklej_wezel(kc))
            a_paste.setEnabled(ma_schowek)

        m.exec(ev.globalPos())


class EdycjaProtokolu(QWidget):
    def __init__(self, glowne, db, pid):
        super().__init__()
        self.gl, self.db, self.pid = glowne, db, pid
        self.zmiany = False
        lay = QVBoxLayout(self)
        self.schowek_drzewa = []  # lista skopiowanych/wyciętych węzłów drzewa
        self.schowek_wyciety = False

        tb = QHBoxLayout()
        tb.addWidget(btn("Zapisz", self.zapisz, QStyle.SP_DialogSaveButton))
        self.bdod = QPushButton("Dodaj wyniki ▾"); self.bdod.setIcon(self.style().standardIcon(QStyle.SP_FileDialogNewFolder))
        m = QMenu(self)
        m.addAction(self.style().standardIcon(QStyle.SP_DirHomeIcon), "Obiekt – pomieszczenie / punkt (np. Mieszkanie 01)", self.dodaj_obiekt)
        menu_wzorow(m, self.db, self.wstaw_wzor)
        m.addSeparator()
        for grupa, typy in MENU_POMIAROW:
            if grupa is None:
                t = typy[0]; m.addAction(f'{t} – {TYPY[t]["tytul"]}', lambda t=t: self.dodaj_tabele(t))
            else:
                sm = m.addMenu(grupa)
                for t in typy:
                    sm.addAction(f'{t} – {TYPY[t]["tytul"]}', lambda t=t: self.dodaj_tabele(t))
        self.bdod.setMenu(m)
        tb.addWidget(self.bdod)

        tb.addWidget(btn("Opcje wydruku…", self.opcje_wydruku))
        tb.addWidget(btn("Podgląd wydruku", self.podglad, QStyle.SP_FileDialogContentsView))
        tb.addStretch()
        tb.addWidget(btn("Zamknij", self.zamknij, QStyle.SP_DialogCloseButton))
        lay.addLayout(tb)

        self.sp = QSplitter(Qt.Horizontal)
        self.sp.setChildrenCollapsible(False)
        self.sp.setHandleWidth(8)
        self.sp.setStyleSheet("""
            QSplitter::handle:horizontal {
                background: #E2E5EA;
                border-left: 1px solid #C8CDD5;
                border-right: 1px solid #C8CDD5;
            }
            QSplitter::handle:horizontal:hover {
                background: #CFD6E2;
            }
        """)

        # Lewy panel: kompaktowy pasek narzędzi (nie blokuje zwężania w lewo jak w PROTON+) + drzewo
        lewy_panel = QWidget()
        lewy_panel.setMinimumWidth(24)
        lewy_lay = QVBoxLayout(lewy_panel)
        lewy_lay.setContentsMargins(0, 0, 0, 0)
        lewy_lay.setSpacing(2)

        tb_drzewo = QToolBar()
        tb_drzewo.setIconSize(QSize(16, 16))
        tb_drzewo.setStyleSheet("QToolBar { border: 0px; spacing: 1px; padding: 0px; } QToolButton { padding: 2px 4px; }")
        tb_drzewo.setMinimumWidth(0)
        tb_drzewo.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)

        self.a_nazwa = tb_drzewo.addAction("Nazwa", self.zmien_nazwe)
        self.a_nazwa.setToolTip("Zmień nazwę pomieszczenia (F2 lub kliknij ponownie)")
        self.a_duplikuj = tb_drzewo.addAction("Duplikuj", self.duplikuj_wezel)
        self.a_duplikuj.setToolTip("Duplikuj zaznaczony element drzewa (Ctrl+D)")
        self.a_przenies = tb_drzewo.addAction("Przenieś…", self.przenies_do)
        self.a_przenies.setToolTip("Przenieś zaznaczone tabele do innego pomieszczenia")
        self.a_gora = tb_drzewo.addAction("↑", lambda: self.przesun(-1))
        self.a_gora.setToolTip("Przesuń element w górę (Ctrl+↑)")
        self.a_dol = tb_drzewo.addAction("↓", lambda: self.przesun(1))
        self.a_dol.setToolTip("Przesuń element w dół (Ctrl+↓)")
        self.a_usun = tb_drzewo.addAction("Usuń", self.usun_wezel)
        self.a_usun.setToolTip("Usuń zaznaczony element drzewa (Delete)")
        self.b_sortuj = QToolButton()
        self.b_sortuj.setText("Sortuj ▾")
        self.b_sortuj.setPopupMode(QToolButton.InstantPopup)
        ms = QMenu(self)
        a1 = ms.addAction("Od A do Z", lambda: self.sortuj_pomieszczenia(False, True))
        a2 = ms.addAction("Od Z do A", lambda: self.sortuj_pomieszczenia(True, True))
        for a_ in (a1, a2):
            a_.setToolTip("Pomieszczenia alfabetycznie (Mieszkanie 1, 2, 10), a w każdym pomiary alfabetycznie: ODGR, RCD, RI, SWZ")
        ms.setToolTipsVisible(True)
        self.b_sortuj.setMenu(ms)
        self.a_sortuj = tb_drzewo.addWidget(self.b_sortuj)

        lewy_lay.addWidget(tb_drzewo)

        self.drzewo = DrzewoProtokolu(self)
        self.drzewo.currentItemChanged.connect(self.wybor_wezla)
        self.drzewo.itemSelectionChanged.connect(self.aktualizuj_pasek_narzedzi)
        from PySide6.QtGui import QShortcut
        for klaw, f in [
            ("Ctrl+Up", lambda: self.przesun(-1)),
            ("Ctrl+Down", lambda: self.przesun(1)),
            ("Ctrl+Right", self.do_pomieszczenia_wyzej),
            ("Ctrl+Left", self.na_poziom_glowny),
            ("Ctrl+X", self.wytnij_wezel),
            ("Ctrl+C", self.kopiuj_wezel),
            ("Ctrl+V", self.wklej_wezel),
            ("Ctrl+D", self.duplikuj_wezel),
            ("F2", self.zmien_nazwe),
            ("Delete", self.usun_wezel),
        ]:
            sc = QShortcut(QKeySequence(klaw), self.drzewo); sc.setContext(Qt.WidgetShortcut); sc.activated.connect(f)
        lewy_lay.addWidget(self.drzewo)
        self.sp.addWidget(lewy_panel)
        self.stos = QStackedWidget()
        self.p_nag = PanelNaglowek(self); self.p_pom = PanelPomieszczenie(self); self.p_tab = PanelTabeli(self)
        self.p_uw = PanelUwagi(self); self.p_dok = PanelDokumenty(self)
        self.p_wyn = QWidget()
        lw = QVBoxLayout(self.p_wyn)
        lw.setContentsMargins(16, 16, 16, 16)
        lbl_w = QLabel("<b>Wyniki pomiarów</b><br><br>"
                       "Użyj <b>„Dodaj wyniki ▾”</b> na górnym pasku, aby dodać pomieszczenia (np. <i>Mieszkanie 01</i>) "
                       "oraz tabele pomiarów (SWZ, RI-TNS, OGL…).")
        lbl_w.setWordWrap(True)
        lw.addWidget(lbl_w)
        lw.addStretch()
        for w in (self.p_nag, self.p_wyn, self.p_pom, self.p_tab, self.p_uw, self.p_dok):
            self.stos.addWidget(w)
        self.sp.addWidget(self.stos)
        self.sp.setStretchFactor(0, 0)
        self.sp.setStretchFactor(1, 1)
        ust_sp = wczytaj_ustawienia().get("splitter_edytor")
        if isinstance(ust_sp, list) and len(ust_sp) == 2 and ust_sp[0] >= 20 and ust_sp[1] > 50:
            self.sp.setSizes(ust_sp)
        else:
            self.sp.setSizes([360, 1070])
        self.sp.splitterMoved.connect(self._zapisz_szerokosc_drzewa)
        lay.addWidget(self.sp)
        p = db.q1("SELECT * FROM protokoly WHERE id=?", (pid,))
        self.p_nag.laduj(p); self.p_uw.laduj(p); self.p_dok.laduj(pid)
        self.korzen = wczytaj_drzewo(db, pid)
        self.buduj_drzewo()
        self.zmiany = False
        if self.p_dok.uzupelnij_domyslne(pid):
            self.zmiany = True
        if getattr(self.p_uw, "_dodano_dom", False):
            self.zmiany = True
        for e in (self.p_nag.numer, self.p_nag.zn, self.p_nag.za, self.p_nag.on, self.p_nag.ol):
            e.textEdited.connect(self.zmieniono)
        self.p_nag.dprot.dateChanged.connect(self.zmieniono); self.p_nag.dbad.dateChanged.connect(self.zmieniono)
        self.p_nag.rodzaj.currentTextChanged.connect(self.zmieniono)
        self.p_nag.utworzyl.currentTextChanged.connect(self.zmieniono)

    def tytul_karty(self):
        return f"Edycja #{self.p_nag.numer.text()} {self.p_nag.on.text()}" + (" *" if self.zmiany else "")

    def zmieniono(self, *_):
        if not self.zmiany:
            self.zmiany = True
            self.gl.odswiez_tytul(self)

    def etykieta(self, w):
        if w["typ"] == "OBIEKT":
            return w["nazwa"] + ("  (punkt)" if w.get("rodzaj") == "Punkt" else "")
        n = sum(1 for r in w["wiersze"] if r["rodzaj"] == "P")
        return f'{w["typ"]} – {TYPY[w["typ"]]["tytul"]}  [{n}]'

    def buduj_drzewo(self, zaznacz=None):
        self.drzewo.blockSignals(True)
        self.drzewo.clear()
        self.i_nag = QTreeWidgetItem(["Nagłówek"]); self.i_nag.setData(0, Qt.UserRole, ("NAG", None))
        self.i_wyn = QTreeWidgetItem(["Wyniki pomiarów"]); self.i_wyn.setData(0, Qt.UserRole, ("WYN", None))
        self.i_uw = QTreeWidgetItem(["Uwagi oraz wnioski"]); self.i_uw.setData(0, Qt.UserRole, ("UW", None))
        self.i_dok = QTreeWidgetItem(["Dokumenty dodatkowe"]); self.i_dok.setData(0, Qt.UserRole, ("DOK", None))
        self.drzewo.addTopLevelItems([self.i_nag, self.i_wyn, self.i_uw, self.i_dok])
        self.mapa = {}
        zazn = zaznacz if isinstance(zaznacz, list) else ([zaznacz] if zaznacz else [])
        cele = []

        def dodaj(rodzic, w):
            it = QTreeWidgetItem([self.etykieta(w)]); it.setToolTip(0, self.etykieta(w))
            it.setData(0, Qt.UserRole, ("W", id(w)))
            if w["typ"] == "OBIEKT":
                f = it.font(0); f.setBold(True); it.setFont(0, f)
                it.setFlags(it.flags() | Qt.ItemIsEditable)
            self.mapa[id(w)] = w
            rodzic.addChild(it)
            if _idx(zazn, w) >= 0:
                cele.append(it)
            for d in w["dzieci"]:
                dodaj(it, d)
        for w in self.korzen:
            dodaj(self.i_wyn, w)
        self.drzewo.expandAll()
        self.drzewo.blockSignals(False)
        self.drzewo.setCurrentItem(cele[0] if cele else self.i_nag)
        for it in cele[1:]:
            it.setSelected(True)
        self.wybor_wezla(self.drzewo.currentItem(), None)

    def odswiez_etykiety(self):
        def idz(it):
            k = it.data(0, Qt.UserRole)
            if k and k[0] == "W":
                it.setText(0, self.etykieta(self.mapa[k[1]]))
            for i in range(it.childCount()):
                idz(it.child(i))
        idz(self.i_wyn)

    def akt_wezel(self):
        it = self.drzewo.currentItem()
        if not it:
            return None
        k = it.data(0, Qt.UserRole)
        return self.mapa.get(k[1]) if k and k[0] == "W" else None

    def _zapisz_szerokosc_drzewa(self, *_):
        sizes = self.sp.sizes()
        if len(sizes) == 2 and sizes[0] >= 20 and sizes[1] > 50:
            u = wczytaj_ustawienia()
            u["splitter_edytor"] = sizes
            zapisz_ustawienia(u)

    def _rysuj_kropki_uchwytu(self):
        h = self.sp.handle(1)
        if not h or getattr(h, "_ma_kropki", False):
            return
        h._ma_kropki = True
        orig_paint = h.paintEvent
        def paint_z_kropkami(ev, h=h, orig=orig_paint):
            orig(ev)
            p = QPainter(h)
            p.setPen(Qt.NoPen)
            p.setBrush(QColor("#2B4C7E"))
            cx = h.width() // 2
            cy = h.height() // 2
            for dy in (-6, 0, 6):
                p.drawEllipse(cx - 1, cy + dy - 1, 3, 3)
            p.end()
        h.paintEvent = paint_z_kropkami
        def dbl_uchwyt(ev, sp=self.sp):
            s = sp.sizes()
            sp.setSizes([360, max(300, sum(s) - 360)] if s[0] < 80 else [28, max(300, sum(s) - 28)])
            self._zapisz_szerokosc_drzewa()
        h.mouseDoubleClickEvent = dbl_uchwyt

    def showEvent(self, ev):
        super().showEvent(ev)
        self._rysuj_kropki_uchwytu()
        ust_sp = wczytaj_ustawienia().get("splitter_edytor")
        if isinstance(ust_sp, list) and len(ust_sp) == 2 and ust_sp[0] >= 20 and ust_sp[1] > 50:
            QTimer.singleShot(0, lambda s=ust_sp: self.sp.setSizes(s))

    def aktualizuj_pasek_narzedzi(self):
        """Pokazuje na pasku drzewa tylko przyciski przypisane do aktualnie zaznaczonego elementu i ukrywa pozostałe."""
        ws = self.wybrane()
        ma_wybor = len(ws) > 0
        tylko_jeden_obiekt = (len(ws) == 1 and ws[0]["typ"] == "OBIEKT")
        tylko_tabele = (ma_wybor and all(w["typ"] != "OBIEKT" for w in ws))
        ma_elementy_do_sortowania = len(self.korzen) > 0

        self.a_nazwa.setVisible(tylko_jeden_obiekt)
        self.a_duplikuj.setVisible(ma_wybor)
        self.a_usun.setVisible(ma_wybor)
        self.a_gora.setVisible(ma_wybor)
        self.a_dol.setVisible(ma_wybor)
        self.a_przenies.setVisible(tylko_tabele)
        self.a_sortuj.setVisible(ma_elementy_do_sortowania)

    def wybor_wezla(self, it, _prev=None):
        self.odswiez_etykiety()
        self.aktualizuj_pasek_narzedzi()
        if not it:
            return
        k = it.data(0, Qt.UserRole)
        if k[0] == "NAG":
            self.stos.setCurrentWidget(self.p_nag)
        elif k[0] == "WYN":
            self.stos.setCurrentWidget(self.p_wyn)
        elif k[0] == "UW":
            self.stos.setCurrentWidget(self.p_uw)
        elif k[0] == "DOK":
            self.stos.setCurrentWidget(self.p_dok)
        else:
            w = self.mapa[k[1]]
            if w["typ"] == "OBIEKT":
                self.p_pom.laduj(w); self.stos.setCurrentWidget(self.p_pom)
            else:
                self.p_tab.laduj(w); self.stos.setCurrentWidget(self.p_tab)

    def rodzic_listy(self, w):
        """Zwraca listę, w której leży węzeł w."""
        if _idx(self.korzen, w) >= 0:
            return self.korzen
        for o in self.korzen:
            if _idx(o["dzieci"], w) >= 0:
                return o["dzieci"]
        return None

    def rodzic_obiekt(self, w):
        return next((o for o in self.korzen if _idx(o["dzieci"], w) >= 0), None)

    def _wyjmij(self, w):
        lst = self.rodzic_listy(w)
        del lst[_idx(lst, w)]

    def wybrane(self):
        """Zaznaczone elementy w kolejności z drzewa (bez tabel, których pomieszczenie też jest zaznaczone)."""
        out = []
        def idz(it):
            k = it.data(0, Qt.UserRole)
            if k and k[0] == "W" and it.isSelected():
                out.append(self.mapa[k[1]])
                return  # dzieci jadą razem z pomieszczeniem
            for i in range(it.childCount()):
                idz(it.child(i))
        idz(self.i_wyn)
        if not out:
            w = self.akt_wezel()
            out = [w] if w else []
        return out

    def przenies_wiele(self, ws, kc, poz):
        if not ws or not kc:
            return
        if kc[0] == "WYN":
            for w in ws:
                self._wyjmij(w); self.korzen.append(w)
            self.zmieniono(); self.buduj_drzewo(ws); return
        if kc[0] != "W":
            return
        c = self.mapa[kc[1]]
        if _idx(ws, c) >= 0 or _idx(ws, self.rodzic_obiekt(c) or {}) >= 0:
            return  # nie można upuścić na samego siebie
        nad = poz == QAbstractItemView.AboveItem
        obiekty = [w for w in ws if w["typ"] == "OBIEKT"]
        tabele = [w for w in ws if w["typ"] != "OBIEKT"]
        for w in ws:
            self._wyjmij(w)
        if tabele:
            if c["typ"] == "OBIEKT" and poz == QAbstractItemView.OnItem:
                c["dzieci"].extend(tabele)
            else:
                lst = self.rodzic_listy(c); i = _idx(lst, c) + (0 if nad else 1)
                lst[i:i] = tabele
        if obiekty:
            # pomieszczenia tylko na głównym poziomie – obok celu albo obok pomieszczenia, w którym jest cel
            k = self.rodzic_obiekt(c) or c
            i = _idx(self.korzen, k) + (0 if nad else 1)
            self.korzen[i:i] = obiekty
        self.zmieniono(); self.buduj_drzewo(ws)

    def do_pomieszczenia_wyzej(self):
        """Ctrl+→ : tabele z głównego poziomu trafiają na koniec najbliższego pomieszczenia nad nimi."""
        ws = [w for w in self.wybrane() if w["typ"] != "OBIEKT" and _idx(self.korzen, w) >= 0]
        zm = False
        for w in ws:
            i = _idx(self.korzen, w)
            cel = next((o for o in reversed(self.korzen[:i]) if o["typ"] == "OBIEKT"), None)
            if cel:
                self._wyjmij(w); cel["dzieci"].append(w); zm = True
        if zm:
            self.zmieniono(); self.buduj_drzewo(ws)

    def na_poziom_glowny(self):
        """Ctrl+← : tabele wychodzą z pomieszczenia i stają zaraz pod nim."""
        ws = [w for w in self.wybrane() if self.rodzic_obiekt(w)]
        for w in reversed(ws):
            o = self.rodzic_obiekt(w)
            self._wyjmij(w); self.korzen.insert(_idx(self.korzen, o) + 1, w)
        if ws:
            self.zmieniono(); self.buduj_drzewo(ws)

    def przenies_do(self):
        ws = [w for w in self.wybrane() if w["typ"] != "OBIEKT"]
        if not ws:
            QMessageBox.information(self, APP, "Zaznacz w drzewie tabele pomiarów (np. SWZ), które chcesz przenieść.\n"
                                    "Kilka naraz: Ctrl+klik albo Shift+klik."); return
        obiekty = [o for o in self.korzen if o["typ"] == "OBIEKT"]
        nazwy = ["(główny poziom – bez pomieszczenia)"] + [o["nazwa"] for o in obiekty]
        opis = "zaznaczoną tabelę" if len(ws) == 1 else f"zaznaczone tabele ({len(ws)})"
        v, ok = QInputDialog.getItem(self, "Przenieś do", f"Przenieś {opis} do:", nazwy, 0, False)
        if not ok:
            return
        for w in ws:
            self._wyjmij(w)
        if nazwy.index(v) == 0:
            self.korzen.extend(ws)
        else:
            obiekty[nazwy.index(v) - 1]["dzieci"].extend(ws)
        self.zmieniono(); self.buduj_drzewo(ws)

    def sortuj_pomieszczenia(self, odwrotnie=False, z_pomiarami=False):
        """Alfabetycznie po polsku (A, Ą, B, C, Ć…), bez względu na wielkość liter, liczby rosnąco (2 przed 10).
        z_pomiarami – od razu także pomiary alfabetycznie po skrócie: w każdym pomieszczeniu i te bez pomieszczenia
        (np. ODGR dodany bezpośrednio do protokołu)."""

        def uloz(lista):
            ob = sorted([o for o in lista if o["typ"] == "OBIEKT"], key=lambda o: klucz_alfabetu(o["nazwa"]), reverse=odwrotnie)
            tb = [t for t in lista if t["typ"] != "OBIEKT"]
            if z_pomiarami:
                # pomiary alfabetycznie po skrócie: ODGR, RCD, RI-TNS, SWZ, UZIOM
                tb.sort(key=lambda t: klucz_alfabetu((TYPY.get(t["typ"], {}).get("skrot") or t["typ"]) + " " + (t.get("nazwa") or "")),
                        reverse=odwrotnie)
            io, it_ = iter(ob), iter(tb)
            lista[:] = [next(io) if x["typ"] == "OBIEKT" else next(it_) for x in lista]
            for o in ob:
                uloz(o["dzieci"])
        uloz(self.korzen)
        self.zmieniono(); self.buduj_drzewo()

    def sortuj_pomiary_az(self):
        def nazwa(t):
            return (TYPY.get(t["typ"], {}).get("skrot") or t["typ"]) + " " + (t.get("nazwa") or "")
        for o in self.korzen:
            if o["typ"] == "OBIEKT":
                o["dzieci"].sort(key=lambda t: klucz_alfabetu(nazwa(t)))
        self.zmieniono(); self.buduj_drzewo()

    def sortuj_pomiary(self):
        kol = {t: i for i, t in enumerate(KOLEJNOSC_TYPOW)}
        for o in self.korzen:
            if o["typ"] == "OBIEKT":
                o["dzieci"].sort(key=lambda t: kol.get(t["typ"], 99))
        self.zmieniono(); self.buduj_drzewo()

    def dodaj_obiekt(self):
        t, ok = QInputDialog.getText(self, "Pomieszczenie / punkt", "Nazwa (np. ADM, Mieszkanie 01, Rozdzielnica RG):")
        if not ok or not t.strip():
            return
        w = dict(typ="OBIEKT", nazwa=t.strip(), rodzaj="Pomieszczenie", params={}, dzieci=[], wiersze=[])
        akt = self.akt_wezel()
        if akt and _idx(self.korzen, akt) >= 0:
            self.korzen.insert(_idx(self.korzen, akt) + 1, w)
        elif akt:
            rodz = self.rodzic_obiekt(akt)
            self.korzen.insert(_idx(self.korzen, rodz) + 1 if rodz else len(self.korzen), w)
        else:
            self.korzen.append(w)
        self.zmieniono(); self.buduj_drzewo(w)

    def zapisz_wzor(self, o):
        dom = grupa_pomieszczenia(o["nazwa"])
        n, ok = QInputDialog.getText(self, "Zapisz jako wzór", "Nazwa wzoru (np. Mieszkanie 2-pokojowe):", text=dom)
        if not ok or not n.strip():
            return
        wz = obiekt_do_wzoru(o)
        ist = self.db.q1("SELECT id FROM wzory WHERE nazwa=?", (n.strip(),))
        if ist:
            if not pytaj(self, f"Wzór „{n.strip()}” już jest. Zastąpić go układem z „{o['nazwa']}”?"):
                return
            self.db.x("UPDATE wzory SET tresc=? WHERE id=?", (json.dumps(wz, ensure_ascii=False), ist["id"]))
        else:
            self.db.x("INSERT INTO wzory(nazwa, tresc) VALUES(?,?)", (n.strip(), json.dumps(wz, ensure_ascii=False)))
        ile = sum(1 for t in wz["tabele"] for r in t["wiersze"] if r["rodzaj"] == "P")
        QMessageBox.information(self, APP, f"Zapisano wzór „{n.strip()}”: pomiary {len(wz['tabele'])}, obwody {ile} (bez wyników).\n\n"
                                "Wstawisz go: Dodaj → Pomieszczenie z wzoru. Edycja: Kartoteki → Wzory pomieszczeń.")

    def wstaw_wzor(self, wid):
        r = self.db.q1("SELECT * FROM wzory WHERE id=?", (wid,))
        if not r:
            return
        # podpowiedź nazwy: kolejny numer, np. „Mieszkanie 03”, gdy są już 01 i 02
        baza = re.sub(r"\s*\d+[a-zA-Z]?$", "", r["nazwa"]).strip() or r["nazwa"]
        nr = [m.group(1) for o in self.korzen if o["typ"] == "OBIEKT"
              for m in [re.match(re.escape(baza) + r"\s*(\d+)", o["nazwa"] or "")] if m]
        podp = f"{baza} {max(int(x) for x in nr) + 1:0{max(len(x) for x in nr)}d}" if nr else baza  # „01” → „02”
        n, ok = QInputDialog.getText(self, "Pomieszczenie z wzoru", f"Nazwa pomieszczenia (wzór „{r['nazwa']}”):", text=podp)
        if not ok or not n.strip():
            return
        w = wzor_do_obiektu(json.loads(r["tresc"] or "{}"), n.strip())
        akt = self.akt_wezel()
        if akt and _idx(self.korzen, akt) >= 0:
            self.korzen.insert(_idx(self.korzen, akt) + 1, w)
        elif akt:
            rodz = self.rodzic_obiekt(akt)
            self.korzen.insert(_idx(self.korzen, rodz) + 1 if rodz else len(self.korzen), w)
        else:
            self.korzen.append(w)
        self.zmieniono(); self.buduj_drzewo(w)

    def dodaj_tabele(self, typ):
        w = dict(typ=typ, nazwa="", params={k: dom for k, e, o, dom in TYPY[typ]["params"]}, dzieci=[], wiersze=[])
        akt = self.akt_wezel()
        if akt and akt["typ"] == "OBIEKT":
            # skopiuj parametry z ostatniej tabeli tego typu
            akt["dzieci"].append(w)
        elif akt:
            lst = self.rodzic_listy(akt); lst.insert(_idx(lst, akt) + 1, w)
        else:
            self.korzen.append(w)
        for _, tab in self.wszystkie_tabele():
            pass
        poprz = [t for t, _ in self.wszystkie_tabele() if t["typ"] == typ and t is not w]
        if poprz:
            w["params"] = dict(poprz[-1]["params"])
        self.zmieniono(); self.buduj_drzewo(w)

    @staticmethod
    def _klonuj_wezel(w, dopisek_kopia=False):
        klon = copy.deepcopy(w)
        klon.pop("id", None)
        for d in klon.get("dzieci", []):
            d.pop("id", None)
            for r in d.get("wiersze", []):
                r.pop("id", None)
        for r in klon.get("wiersze", []):
            r.pop("id", None)
        if dopisek_kopia and klon.get("typ") == "OBIEKT":
            # Inteligentne numerowanie: np. "Mieszkanie 01" -> "Mieszkanie 02" lub "(kopia)"
            m = re.match(r"^(.*?)(\d+)$", klon["nazwa"].strip())
            if m:
                pref, num = m.group(1), m.group(2)
                klon["nazwa"] = f"{pref}{str(int(num) + 1).zfill(len(num))}"
            else:
                klon["nazwa"] = klon["nazwa"].strip() + " (kopia)"
        return klon

    def wytnij_wezel(self):
        ws = self.wybrane()
        if not ws:
            return
        self.schowek_drzewa = [copy.deepcopy(w) for w in ws]
        self.schowek_wyciety = True
        for w in ws:
            self._wyjmij(w)
        self.zmieniono()
        self.buduj_drzewo()

    def kopiuj_wezel(self):
        ws = self.wybrane()
        if not ws:
            return
        self.schowek_drzewa = [copy.deepcopy(w) for w in ws]
        self.schowek_wyciety = False

    def wklej_wezel(self, kc=None):
        if not self.schowek_drzewa:
            return
        dopisek = not self.schowek_wyciety
        nowe = [self._klonuj_wezel(w, dopisek_kopia=dopisek) for w in self.schowek_drzewa]
        if kc is None:
            it = self.drzewo.currentItem()
            kc = it.data(0, Qt.UserRole) if it else ("WYN", None)

        cel = self.mapa.get(kc[1]) if (kc and kc[0] == "W") else None
        if cel is None:
            self.korzen.extend(nowe)
        elif cel["typ"] == "OBIEKT":
            # Jeśli wklejamy tabele na pomieszczenie -> wpadają do środka pomieszczenia;
            # jeśli pomieszczenia -> wstawiają się zaraz pod tym pomieszczeniem
            idx_pom = _idx(self.korzen, cel)
            for w in nowe:
                if w["typ"] == "OBIEKT":
                    idx_pom += 1
                    self.korzen.insert(idx_pom, w)
                else:
                    cel["dzieci"].append(w)
        else:
            # Cel to tabela – wstawiamy zaraz za nią (a jeśli wklejamy pomieszczenie, na poziom główny pod rodzicem)
            lst = self.rodzic_listy(cel)
            idx_cel = _idx(lst, cel)
            rodz_ob = self.rodzic_obiekt(cel)
            idx_gl = _idx(self.korzen, rodz_ob) if rodz_ob else idx_cel
            for w in nowe:
                if w["typ"] == "OBIEKT":
                    idx_gl += 1
                    self.korzen.insert(idx_gl, w)
                else:
                    idx_cel += 1
                    lst.insert(idx_cel, w)

        if self.schowek_wyciety:
            self.schowek_wyciety = False
            self.schowek_drzewa = [copy.deepcopy(w) for w in nowe]

        self.zmieniono()
        self.buduj_drzewo(nowe)

    def duplikuj_wezel(self):
        ws = self.wybrane()
        if not ws:
            return
        nowe = []
        for w in ws:
            klon = self._klonuj_wezel(w, dopisek_kopia=True)
            lst = self.rodzic_listy(w)
            lst.insert(_idx(lst, w) + 1, klon)
            nowe.append(klon)
        self.zmieniono()
        self.buduj_drzewo(nowe)

    def zmien_nazwe(self):
        w = self.akt_wezel()
        if w and w["typ"] == "OBIEKT":
            t, ok = QInputDialog.getText(self, "Zmień nazwę", "Nazwa:", text=w["nazwa"])
            if ok and t.strip():
                w["nazwa"] = t.strip(); self.zmieniono(); self.buduj_drzewo(w)

    def usun_wezel(self):
        ws = self.wybrane()
        if not ws:
            return
        txt = "Usunąć zaznaczony element razem z jego wynikami?" if len(ws) == 1 else \
              f"Usunąć zaznaczone elementy ({len(ws)}) razem z ich wynikami?"
        if not pytaj(self, txt):
            return
        for w in ws:
            self._wyjmij(w)
        self.zmieniono(); self.buduj_drzewo()

    def przesun(self, o):
        ws = self.wybrane()
        if not ws:
            return
        zm = False
        for w in (ws if o < 0 else list(reversed(ws))):
            lst = self.rodzic_listy(w); i = _idx(lst, w); j = i + o
            if 0 <= j < len(lst) and _idx(ws, lst[j]) < 0:
                lst[i], lst[j] = lst[j], lst[i]; zm = True
        if zm:
            self.zmieniono(); self.buduj_drzewo(ws)

    def wszystkie_tabele(self):
        out = []
        for w in self.korzen:
            if w["typ"] == "OBIEKT":
                for d in w["dzieci"]:
                    out.append((d, w["nazwa"] + " / "))
            else:
                out.append((w, ""))
        return out

    def _sciezka_do_wezla(self, cel, lista=None, sciezka=()):
        if lista is None:
            lista = self.korzen
        for idx, w in enumerate(lista):
            if w is cel:
                return sciezka + (idx,)
            pod = self._sciezka_do_wezla(cel, w.get("dzieci", []), sciezka + (idx,))
            if pod is not None:
                return pod
        return None

    def _wezel_ze_sciezki(self, sciezka):
        lista = self.korzen
        w = None
        for idx in sciezka:
            if 0 <= idx < len(lista):
                w = lista[idx]
                lista = w.get("dzieci", [])
            else:
                return None
        return w

    def zapisz(self):
        akt_it = self.drzewo.currentItem()
        akt_rola = akt_it.data(0, Qt.UserRole) if akt_it else None
        akt_w = self.akt_wezel()
        sciezka = self._sciezka_do_wezla(akt_w) if akt_w is not None else None
        tab_r = self.p_tab.t.currentRow() if akt_w and akt_w.get("typ") != "OBIEKT" else -1
        tab_c = self.p_tab.t.currentColumn() if akt_w and akt_w.get("typ") != "OBIEKT" else -1

        self.p_nag.zapisz(self.pid); self.p_uw.zapisz(self.pid); self.p_dok.zapisz(self.pid)
        zapisz_drzewo(self.db, self.pid, self.korzen)
        _akt_p = self.db.q1("SELECT utworzyl FROM protokoly WHERE id=?", (self.pid,))
        if _akt_p and not (_akt_p["utworzyl"] or "").strip():
            _u_now = (wczytaj_ustawienia().get("uzytkownik") or "").strip()
            if not _u_now and self.p_uw.wyk:
                _w_row = self.db.q1("SELECT nazwisko FROM wykonawcy WHERE id=?", (self.p_uw.wyk[0],))
                if _w_row:
                    _u_now = _w_row["nazwisko"] or ""
            if _u_now:
                self.db.c.execute("UPDATE protokoly SET utworzyl=? WHERE id=?", (_u_now, self.pid))
        self.db.c.execute("UPDATE protokoly SET zmieniono=? WHERE id=?", (datetime.datetime.now().isoformat(timespec="seconds"), self.pid))
        self.db.c.commit()
        self.korzen = wczytaj_drzewo(self.db, self.pid)

        cel_w = self._wezel_ze_sciezki(sciezka) if sciezka is not None else None
        self.buduj_drzewo(cel_w)
        if cel_w is None and akt_rola:
            mapa_stat = {"NAG": self.i_nag, "WYN": self.i_wyn, "UW": self.i_uw, "DOK": self.i_dok}
            if akt_rola[0] in mapa_stat:
                self.drzewo.setCurrentItem(mapa_stat[akt_rola[0]])
                self.wybor_wezla(self.drzewo.currentItem(), None)
        elif cel_w is not None and cel_w.get("typ") != "OBIEKT" and tab_r >= 0 and tab_c >= 0:
            if tab_r < self.p_tab.t.rowCount() and tab_c < self.p_tab.t.columnCount():
                self.p_tab.t.setCurrentCell(tab_r, tab_c)

        self.zmiany = False
        self.gl.odswiez_tytul(self); self.gl.lista.odswiez()
        return True

    def opcje_wydruku(self):
        okno_opcji_druku(self, self.db, self.pid)

    def podglad(self):
        if self.zmiany:
            self.zapisz()
        podglad_wydruku(self, self.db, [self.pid])

    def zamknij(self):
        self.gl.zamknij_karte(self)

    def czy_mozna_zamknac(self):
        if not self.zmiany:
            return True
        m = QMessageBox(QMessageBox.Question, APP, "Zapisać zmiany w protokole?", QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel, self)
        u = wczytaj_ustawienia()
        chk = QCheckBox("Zrób kopię zapasową bazy")
        chk.setToolTip("Zapamiętywane – tak samo jak „Twórz kopię zapasową bazy przy zamykaniu programu” w Opcjach")
        chk.setChecked(bool(u.get("autokopia_zamykanie", True)))
        m.setCheckBox(chk)
        r = m.exec()
        if chk.isChecked() != bool(u.get("autokopia_zamykanie", True)):
            u["autokopia_zamykanie"] = chk.isChecked(); zapisz_ustawienia(u)
            if hasattr(self.gl, "ust"):
                self.gl.ust["autokopia_zamykanie"] = chk.isChecked()
        if r == QMessageBox.Cancel:
            return False
        if r == QMessageBox.Yes:
            self.zapisz()
        if chk.isChecked() and hasattr(self.gl, "auto_kopia"):
            try:
                self.gl.auto_kopia()
            except Exception:
                pass
        return True

# ============================================================ WYDRUK
def e(s):
    return html.escape("" if s is None else str(s))

def kropki(tekst, gruby=False):
    """Dopełnia wiersz spisu treści kropkami aż do numeru strony (jak w PROTON+)."""
    from PySide6.QtGui import QFontMetricsF
    f = QFont("Arial", 9); f.setBold(gruby)
    fm = QFontMetricsF(f, _urzadzenie_96dpi())
    szer = OBSZAR_MM[0] / 25.4 * DPI - 36 - 40   # szerokość kolumny z tekstem minus zapas (żeby kropki nie zawijały)
    w = fm.horizontalAdvance(tekst + " ") % szer
    kr = fm.horizontalAdvance(" .")
    n = max(0, int((szer - w) / kr) - 1)
    return tekst + " " + " ." * n


_URZ = None


def _urzadzenie_96dpi():
    global _URZ
    if _URZ is None:
        _URZ = QImage(1, 1, QImage.Format_RGB32)
        _URZ.setDotsPerMeterX(round(DPI / 0.0254)); _URZ.setDotsPerMeterY(round(DPI / 0.0254))
    return _URZ


UKLADY_SIECI = {"TNS": "TN-S", "TNC": "TN-C", "TNCS": "TN-C-S", "TT": "TT", "IT": "IT"}
OPISY_WARUNKOW = {  # jak w „Warunkach pomiarów” PROTON+
    "ukl": "Układ sieci: {}", "U0": "Napięcie względem ziemi Uo={}[V]", "UL": "Napięcie dotykowe dopuszczalne UL={}[V]",
    "Wk": "Współczynnik korekcyjny dla pętli zwarcia wk={}", "Up": "Napięcie probiercze: {}[V]",
    "pog": "Pogoda podczas pomiarów: {}", "kr": "Współczynnik: kr={}",
    "T": "Temperatura: {}[°C]", "Un": "Napięcie znamionowe Un={}[V]", "Unp": "Napięcie próby: {}[kV]",
    "tp": "Czas próby: {}[min]", "met": "Metoda pomiaru: {}", "kat": "Kategoria: {}",
}
KOLEJNOSC_WARUNKOW = ["ukl", "U0", "Wk", "Up", "pog", "kr"]  # jak w PROTON+


POMIN_W_WARUNKACH = {"T", "UL"}  # jak w PROTON+: bez temperatury i napięcia dotykowego


def warunki_pomiarow(tabele):
    """Parametry wszystkich tabel zebrane raz (bez powtórzeń) – rozdział „Warunki pomiarów”."""
    wart, kol = {}, []
    for _, t in tabele:
        for k, etyk, op_, dom in TYPY[t["typ"]]["params"]:
            if k in POMIN_W_WARUNKACH:
                continue
            v = str(t["params"].get(k, dom) or "").strip()
            if not v:
                continue
            if k == "ukl":
                v = UKLADY_SIECI.get(v, v)
            if k not in wart:
                wart[k] = []; kol.append((k, etyk))
            if v not in wart[k]:
                wart[k].append(v)
    kol.sort(key=lambda x: KOLEJNOSC_WARUNKOW.index(x[0]) if x[0] in KOLEJNOSC_WARUNKOW else len(KOLEJNOSC_WARUNKOW))
    return [OPISY_WARUNKOW.get(k, etyk + ": {}").format(", ".join(wart[k])) for k, etyk in kol]


def tytul_druku(typ, *_):
    """Tytuł pomiaru na wydruku ze skrótem z przodu, jak w drzewie: „SWZ – Badanie skuteczności…”, „RI-TNS – …”."""
    d = TYPY[typ]
    return f'{d.get("skrot") or typ} – {d["tytul"]}'


def html_protokolu(db, pid, strony=None):
    strony = strony or {}
    A = lambda k: f'<a name="P{pid}_{k}"></a>'
    nr = lambda k: str(strony.get(f"P{pid}_{k}", "\u00a0\u00a0"))
    p = db.q1("SELECT * FROM protokoly WHERE id=?", (pid,))
    korzen = wczytaj_drzewo(db, pid)
    tabele = []
    for w in korzen:
        if w["typ"] == "OBIEKT":
            for d in w["dzieci"]:
                tabele.append((w, d))
        else:
            tabele.append((None, w))
    typy_uzyte = []
    for o, t in tabele:
        if t["typ"] not in typy_uzyte and any(r["rodzaj"] == "P" for r in t["wiersze"]):
            typy_uzyte.append(t["typ"])
    wyk_r = db.q("""SELECT w.id, w.nazwisko, w.pieczatka IS NOT NULL AS ma FROM prot_wykonawcy p JOIN wykonawcy w ON w.id=p.wykonawca_id
                     WHERE p.prot_id=? ORDER BY p.poz""", (pid,))
    wyk = [r["nazwisko"] for r in wyk_r]
    pieczatki = "".join(f'<img src="pieczatka_{r["id"]}" width="190">&nbsp;&nbsp;&nbsp;' for r in wyk_r if r["ma"]) \
        if czy_drukuj(opcje_druku(p, db), "pieczatki") else ""
    mier = db.q("""SELECT m.* FROM prot_mierniki p JOIN mierniki m ON m.id=p.miernik_id WHERE p.prot_id=? ORDER BY p.poz""", (pid,))
    dok = [dict(d, tresc=tr) for d, tr, _ in dokumenty_do_druku(db.q("SELECT * FROM prot_dokumenty WHERE prot_id=? ORDER BY poz", (pid,)), typy_uzyte) if tr is not None]
    css = """<style>
      body{font-family:Arial; font-size:9.5pt}
      h1{font-size:22pt; text-align:center; margin:0}
      h2{font-size:12pt; margin-top:14px; margin-bottom:4px}
      h3{font-size:10.5pt; margin-top:10px; margin-bottom:3px}
      table.t{border-collapse:collapse; width:100%}
      table.t td, table.t th{border:1px solid #000; padding:2px 4px; font-size:8.5pt}
      table.t th{background:#E8E8E8}
      .g td{background:#F2F2F2; font-style:italic}
      .leg{font-size:7pt; color:#333}
      .nie{color:#C00000; font-weight:bold}
      table.m td, table.m th{font-size:7pt; padding:1px 2px}
    </style>"""
    op = opcje_druku(p, db)
    D = lambda k: czy_drukuj(op, k)
    h = [f"<html><head>{css}</head><body>"]
    cos_jest = [False]  # czy coś już wydrukowano – podział strony ma sens dopiero po czymś

    def podzial(nowa):
        wynik = ' style="page-break-before:always"' if nowa and cos_jest[0] else ""
        cos_jest[0] = True
        return wynik
    # --- strona tytułowa
    if D("tytul"):
        cos_jest[0] = True
        h.append("<br><br><br>")
        h.append('<h1>Protokół z pomiarów elektrycznych' + (f'<br>nr {e(p["numer"])}' if D("nr_tytul") else "") + '</h1><br><br>')
        # rodzaje pomiarów jako tabelka: skrót | opis – równe zawijanie i odstęp między pozycjami
        h.append('<table style="margin-left:40px" cellspacing="0" cellpadding="4">' +
                 "".join(f'<tr><td valign="top" style="font-size:14pt; white-space:nowrap; padding-right:16px; padding-bottom:6px">'
                         f'<span style="font-size:14pt; font-weight:bold">{e(TYPY[t].get("skrot") or t)}</span></td>'
                         f'<td valign="top" style="padding-bottom:6px"><span style="font-size:14pt">{e(TYPY[t]["tytul"])}</span></td></tr>' for t in typy_uzyte) +
                 "</table><br>")
        h.append('<p style="font-size:16pt; margin-left:40px">Zleceniodawca</p>')
        h.append(f'<p align="center"><span style="font-size:17pt; font-weight:bold">{e(p["zlec_nazwa"])}<br>{e(p["zlec_adres"])}</span></p><br>')
        h.append('<p style="font-size:16pt; margin-left:40px">Obiekt</p>')
        h.append(f'<p align="center"><span style="font-size:17pt; font-weight:bold">{e(p["obiekt_nazwa"])}<br>{e(p["lokalizacja"])}</span></p><br>')
        h.append(f'<table style="font-size:16pt; margin-left:40px" cellpadding="3"><tr><td width="330">Data wykonywania pomiarów:</td>'
                 f'<td>{e(fmt_data(p["data_bad"]))}</td></tr><tr><td>Rodzaj pomiarów:</td><td>{e(p["rodzaj"])}</td></tr></table><br><br>')
        h.append(f'<p style="font-size:16pt; margin-left:40px">Data następnych pomiarów<br>&nbsp;&nbsp;Nie później niż {e(fmt_data(p["nastepne"]))}</p><br>')
        h.append(f'<p style="font-size:16pt; margin-left:40px">Pomiary wykonali<br>' + "<br>".join(e(x) for x in wyk) + "</p>")
        if pieczatki:
            h.append(f'<p style="margin-left:40px">{pieczatki}</p>')
    # --- plan wyników (kolejność, nagłówki, nowe strony) – wspólny dla spisu treści i wydruku
    tab = [(o, t) for o, t in tabele if t["wiersze"]]
    if op["kolejnosc"] == "rodzaje":
        kol_typ = {t: i for i, t in enumerate(KOLEJNOSC_TYPOW)}
        tab = sorted(tab, key=lambda x: kol_typ.get(x[1]["typ"], 99))  # stabilne – pomieszczenia zostają po kolei
    idx_o = {}
    plan, spis = [], []
    ost_o, ost_typ = object(), None
    for n, (o, t) in enumerate(tab):
        oi = idx_o.setdefault(id(o), len(idx_o)) if o is not None else None
        tytul = tytul_druku(t["typ"], [t["params"].get("ukl")])
        nag = []  # (poziom h2/h3, tekst, klucz, nowa_strona)
        if op["kolejnosc"] == "rodzaje":
            if t["typ"] != ost_typ:
                k = "t_" + t["typ"]
                nag.append(("h2", tytul, k, op["strona_typ"] and n > 0)); spis.append((1, tytul, k))
                ost_o = object()
            if o is not None and o is not ost_o:
                k = f"ot_{t['typ']}_{oi}"
                nag.append(("h3", o["nazwa"], k, op["strona_pom"] and n > 0 and not nag)); spis.append((2, o["nazwa"], k))
        else:
            if o is not None and o is not ost_o:
                k = f"o_{oi}"
                nag.append(("h2", o["nazwa"], k, op["strona_pom"] and n > 0)); spis.append((1, o["nazwa"], k))
                k = f"o_{oi}_{n}"
                nag.append(("h3", tytul, k, False)); spis.append((2, tytul, k))
            else:
                k = f"x_{n}"
                nag.append(("h3", tytul, k, op["strona_typ"] and n > 0)); spis.append((2 if o is not None else 1, tytul, k))
        ost_o, ost_typ = o, t["typ"]
        plan.append((o, t, nag))
    # --- numery rozdziałów: tylko części, które się drukują
    na_pocz = op.get("dok_miejsce") == "poczatek"
    if not D("dok"):
        dok = []
    war = warunki_pomiarow(tabele) if D("war") else []
    kolej = [k for k in ("nag", "war", "uw") if (D(k) and (k != "war" or war)) or (k == "nag" and D("mier"))]
    kolej += [f"d_{i}" for i in range(len(dok))] if na_pocz else []
    kolej += ["wyn"] if D("wyn") and plan else []
    kolej += [] if na_pocz else [f"d_{i}" for i in range(len(dok))]
    numery = {k: i + 1 for i, k in enumerate(kolej)}
    NR = (lambda k: f"{numery[k]}. ") if D("num_rozdz") else (lambda k: "")
    nazwy = {"nag": "Nagłówek", "war": "Warunki pomiarów", "uw": "Uwagi oraz wnioski", "wyn": "Wyniki pomiarów"}
    nazwy.update({f"d_{i}": d["tytul"] for i, d in enumerate(dok)})
    wc = "\u00a0" * 5
    poz = []
    for k in kolej:
        poz.append((NR(k) + nazwy[k], k, 0))
        if k == "wyn":
            poz += [(wc * lv + ("– " if lv == 2 or op["kolejnosc"] == "rodzaje" and lv == 1 else "") + tx, kk, lv) for lv, tx, kk in spis]
    # --- nagłówek protokołu (data dokumentu, numer) na początku drugiej części
    glowka = [f'<p style="text-align:right">Data dokumentu: {e(fmt_data(p["data_prot"]))}</p>',
              f'<h1 style="font-size:15pt">Protokół nr {e(p["numer"])}</h1><p style="text-align:center">{e(p["rodzaj"])}</p>']
    if D("spis") or kolej:
        h.append(f'<p{podzial(True)}></p>' if D("tytul") else "")
        if D("glowka"):
            h.extend(glowka)

    def dokumenty_html():
        out = []
        for i, d in enumerate(dok):
            nowa = op.get("dok_strona") or (i == 0 and op.get("nowa_dok", True))
            out.append("<h2" + podzial(nowa) + ">" + A("d_" + str(i)) + NR(f"d_{i}") + e(d["tytul"]) + "</h2>")
            tresc = d["tresc"] or ""
            if tresc.startswith(d["tytul"]):
                tresc = tresc[len(d["tytul"]):].lstrip()
            akap = []
            for l in tresc.split("\n"):
                if l.startswith("### "):
                    akap.append("<br><b>" + e(l[4:]) + "</b>")
                else:
                    akap.append(e(l))
            out.append("<p>" + "<br>".join(akap) + "</p>")
        return out
    if D("spis") and poz:
        wiersze_spisu = []
        for t, k, lv in poz:
            gruby = lv == 1 and op["kolejnosc"] != "rodzaje"
            wiersze_spisu.append(("<tr><td style='font-weight:bold'>" if gruby else "<tr><td>") + e(kropki(t, gruby)) +
                                 f"</td><td width='36' align='right'>{nr(k)}</td></tr>")
        h.append(f"<h2{podzial(False)}>Spis treści</h2>"
                 "<table width='100%' cellpadding='1' cellspacing='0'>" + "".join(wiersze_spisu) + "</table>")
    if "nag" in numery:
        h.append(f"<h2{podzial(op.get('nowa_nag'))}>{A('nag')}{NR('nag')}Nagłówek</h2>")
        if D("nag"):
            h.append('<table cellpadding="2">'
                     f'<tr><td width="170"><b>Zleceniodawca:</b></td><td>{e(p["zlec_nazwa"])}, {e(p["zlec_adres"])}</td></tr>'
                     f'<tr><td><b>Obiekt:</b></td><td>{e(p["obiekt_nazwa"])}, {e(p["lokalizacja"])}</td></tr>'
                     f'<tr><td><b>Data badania:</b></td><td>{e(fmt_data(p["data_bad"]))}</td></tr></table>')
        if mier and D("mier"):
            h.append(f'<h3{podzial(op.get("nowa_mier"))}>Przyrządy pomiarowe</h3><table class="t" width="100%" cellspacing="0"><tr><th>Typ</th><th>Nazwa miernika</th><th>Numer seryjny</th></tr>' +
                     "".join(f'<tr><td>{e(m["typ"])}</td><td>{e(m["nazwa"])}</td><td>{e(m["numer"])}</td></tr>' for m in mier) + "</table>")
    if "war" in numery:
        h.append(f"<h2{podzial(op.get('nowa_war'))}>{A('war')}{NR('war')}Warunki pomiarów</h2>")
        h.append('<p style="margin-left:20px">' + "<br>".join(e(x) for x in war) + "</p>")
    if "uw" in numery:
        h.append(f"<h2{podzial(op.get('nowa_uw'))}>{A('uw')}{NR('uw')}Uwagi oraz wnioski</h2>")
        h.append("<p><b>Orzeczenie:</b></p>" + (html_do_wydruku(p["orzeczenie"]) if jest_html(p["orzeczenie"]) else "<p>" + html_do_wydruku(p["orzeczenie"]) + "</p>"))
        if (p["uwagi"] or "").strip():
            h.append("<p><b>Uwagi do pomiarów:</b></p>" + (html_do_wydruku(p["uwagi"]) if jest_html(p["uwagi"]) else "<p>" + html_do_wydruku(p["uwagi"]) + "</p>"))
        h.append(f'<p><b>Data następnych badań:</b> nie później niż {e(fmt_data(p["nastepne"]))}</p>')
        h.append("<p><b>Wykonawcy pomiarów:</b> " + ", ".join(e(x) for x in wyk) + "</p>")
        if pieczatki:
            h.append(f"<p>{pieczatki}</p>")
    # --- wyniki
    if na_pocz:
        h.extend(dokumenty_html())
    if "wyn" in numery:
        h.append(f'<h2{podzial(op.get("nowa_wyn", True))}>{A("wyn")}{NR("wyn")}Wyniki pomiarów</h2>')
    for o, t, nag in (plan if "wyn" in numery else []):
        d = TYPY[t["typ"]]
        for poz_, tekst, klucz, nowa in nag:
            styl = ' style="page-break-before:always"' if nowa else (' style="font-size:11.5pt"' if poz_ == "h2" else "")
            cos_jest[0] = True
            h.append(f"<{poz_}{styl}>{A(klucz)}{e(tekst)}</{poz_}>")
        par = ", ".join(f"{etyk}: {e(t['params'].get(k, dom))}" for k, etyk, op_, dom in d["params"]) if D("par") else ""
        if par:
            h.append(f'<p style="font-size:8pt">{par}</p>')
        kol = [k for k in d["kol"] if k[0] != "uw"]
        if t["typ"].startswith("RI-") or d.get("filtruj_puste"):
            # drukuj tylko te pary przewodów, które coś mają (jak „Kreator tabeli” w PROTON+)
            uzyte = {k for r in t["wiersze"] if r["rodzaj"] == "P" for k, v in r["dane"].items() if num(v) is not None}
            kol = [k for k in kol if not (k[2] == "n" and k[0] not in uzyte)]
        maly = len(kol) > 9
        h.append(('<table class="t m" width="100%" cellspacing="0">' if maly else '<table class="t" width="100%" cellspacing="0">') + "<tr><th>Lp</th>" +
                 "".join(("<th width='22%'>" if k[0] == "nazwa" else "<th>") + e(k[1]).replace(" [", "<br>[") + "</th>" for k in kol) + "</tr>")
        lp = 0
        w_gr = False
        uwagi_wierszy = []
        for r in t["wiersze"]:
            if r["rodzaj"] == "G":
                h.append(f'<tr class="g"><td colspan="{len(kol) + 1}"><b><i>&nbsp;&nbsp;{e(r["dane"].get("nazwa", ""))}</i></b></td></tr>')
                w_gr = True
                continue
            lp += 1
            dd = oblicz(t["typ"], t["params"], dict(r["dane"]))
            if dd.get("uw"):
                uwagi_wierszy.append(f'{lp}. {dd.get("nazwa", "")}: {dd["uw"]}')
            cells = []
            for k, hh, rodz in kol:
                v = dd.get(k)
                s = fmt(v) if isinstance(v, (int, float)) else ("" if v is None else str(v))
                if rodz not in ("obw", "t"):
                    s = s.replace(".", ",")
                cl = ' class="nie"' if k == "ocena" and s in OCENY_NEGATYWNE else ""
                al = "" if k == "nazwa" else ' align="center"'
                cells.append(f"<td{al}{cl}>{'&nbsp;&nbsp;&nbsp;&nbsp;' if k == 'nazwa' and w_gr else ''}{e(s)}</td>")
            h.append(f'<tr><td align="center">{lp}</td>' + "".join(cells) + "</tr>")
        h.append("</table>")
        if d.get("legenda") and D("leg"):
            h.append(f'<p class="leg">Legenda: {e(d["legenda"])}</p>')
        if uwagi_wierszy and D("uwt"):
            h.append('<p style="font-size:8pt"><b>Uwagi:</b> ' + "; ".join(e(x) for x in uwagi_wierszy) + "</p>")
    # --- dokumenty dodatkowe
    if not na_pocz:
        h.extend(dokumenty_html())
    h.append("</body></html>")
    return "".join(h)


# Części wydruku: (klucz, nazwa, drukować domyślnie, od nowej strony domyślnie albo None, gdy nie dotyczy)
CZESCI_DRUKU = [
    ("tytul", "Strona tytułowa", True, None),
    ("nr_tytul", "Numer protokołu na stronie tytułowej („nr 1/2026”)", True, None),
    ("glowka", "Tytuł „Protokół nr …” z datą dokumentu (na 2. stronie)", True, None),
    ("spis", "Spis treści", True, None),
    ("nag", "Nagłówek (zleceniodawca, obiekt, data)", True, False),
    ("mier", "Przyrządy pomiarowe", True, False),
    ("war", "Warunki pomiarów (układ sieci, napięcia… – raz, osobny rozdział)", True, False),
    ("uw", "Uwagi oraz wnioski (orzeczenie)", True, False),
    ("pieczatki", "Pieczątki pomiarowców", True, None),
    ("wyn", "Wyniki pomiarów", True, True),
    ("par", "Parametry pod każdą tabelą („Układ sieci: TNS, U0 [V]: 230…”)", False, None),
    ("leg", "Legenda pod tabelami wyników", True, None),
    ("uwt", "Uwagi pod tabelami wyników", True, None),
    ("dok", "Dokumenty dodatkowe (akty prawne, normy, opisy)", True, True),
    ("num_rozdz", "Numeracja rozdziałów (1., 2., 3. …)", True, None),
    ("num_stron", "Numery stron („Strona 1 z 10”)", True, None),
]

DRUK_DOMYSLNY = {"kolejnosc": "pomieszczenia", "strona_pom": False, "strona_typ": False, "pieczatki": True,
                 "dok_miejsce": "koniec", "dok_strona": False}
for _cz in CZESCI_DRUKU:
    DRUK_DOMYSLNY.setdefault(_cz[0] if _cz[0] == "pieczatki" else "druk_" + _cz[0], _cz[2])
    if _cz[3] is not None:
        DRUK_DOMYSLNY["nowa_" + _cz[0]] = _cz[3]


def czy_drukuj(op, k):
    return bool(op.get("pieczatki" if k == "pieczatki" else "druk_" + k, True))


def druk_programu(db):
    """Domyślne ustawienia wydruku z Opcji programu (dla wszystkich protokołów)."""
    op = dict(DRUK_DOMYSLNY)
    if db is not None:
        r = db.q1("SELECT wartosc FROM meta WHERE klucz='druk_domyslny'")
        try:
            op.update(json.loads(r["wartosc"]) if r and r["wartosc"] else {})
        except Exception:
            pass
    op.pop("dok_domyslne_ok", None)
    return op


def opcje_druku(p, db=None):
    """Ustawienia wydruku protokołu = domyślne z Opcji programu + to, co zmieniono w tym protokole."""
    op = druk_programu(db)
    try:
        op.update(json.loads(p["opcje_druku"] or "{}"))
    except Exception:
        pass
    return op


def zmiany_wzgledem_programu(op, db):
    """Do protokołu zapisuje się tylko to, czym różni się od domyślnych – reszta idzie za Opcjami programu."""
    dom = druk_programu(db)
    return {k: v for k, v in op.items() if dom.get(k) != v or k == "dok_domyslne_ok"}


class SiatkaCzesciDruku(QTableWidget):
    """Tabelka: część wydruku | Drukuj | Od nowej strony."""
    def __init__(self, op):
        super().__init__(len(CZESCI_DRUKU), 3)
        self.setHorizontalHeaderLabels(["Część wydruku", "Drukuj", "Od nowej strony"])
        hh = self.horizontalHeader()
        hh.setSectionResizeMode(0, QHeaderView.Stretch)
        for j, sz in ((1, 70), (2, 120)):
            hh.setSectionResizeMode(j, QHeaderView.Fixed); self.setColumnWidth(j, sz)
        self.verticalHeader().setVisible(False)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.setSelectionMode(QAbstractItemView.NoSelection)
        for i, (k, n, d, ns) in enumerate(CZESCI_DRUKU):
            self.setItem(i, 0, QTableWidgetItem(n))
            for j, wart in ((1, czy_drukuj(op, k)), (2, op.get("nowa_" + k) if ns is not None else None)):
                it = QTableWidgetItem()
                if wart is None:
                    it.setFlags(Qt.ItemIsEnabled); it.setText("—"); it.setTextAlignment(Qt.AlignCenter)
                else:
                    it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsUserCheckable)
                    it.setCheckState(Qt.Checked if wart else Qt.Unchecked)
                self.setItem(i, j, it)
        self.resizeRowsToContents()
        self.setFixedHeight(self.verticalHeader().length() + self.horizontalHeader().sizeHint().height() + 6)

    def wynik(self):
        w = {}
        for i, (k, n, d, ns) in enumerate(CZESCI_DRUKU):
            w["pieczatki" if k == "pieczatki" else "druk_" + k] = self.item(i, 1).checkState() == Qt.Checked
            if ns is not None:
                w["nowa_" + k] = self.item(i, 2).checkState() == Qt.Checked
        return w

    def ustaw(self, op):
        for i, (k, n, d, ns) in enumerate(CZESCI_DRUKU):
            self.item(i, 1).setCheckState(Qt.Checked if czy_drukuj(op, k) else Qt.Unchecked)
            if ns is not None:
                self.item(i, 2).setCheckState(Qt.Checked if op.get("nowa_" + k) else Qt.Unchecked)


UKLADY_DRUKU = [
    ("Pomieszczenia jedno pod drugim (ciągiem, bez dzielenia stron)", "pomieszczenia", False, False),
    ("Każde pomieszczenie od nowej strony – jego pomiary razem (np. SWZ i RI na jednej stronie)", "pomieszczenia", True, False),
    ("Każde pomieszczenie od nowej strony – każdy pomiar na osobnej stronie (SWZ – strona, RI – następna)", "pomieszczenia", True, True),
    ("Wg rodzaju pomiaru: najpierw SWZ wszystkich pomieszczeń, potem RI itd. (ciągiem)", "rodzaje", False, False),
    ("Wg rodzaju pomiaru: każdy rodzaj od nowej strony", "rodzaje", False, True),
    ("Wg rodzaju pomiaru: każdy rodzaj i każde pomieszczenie od nowej strony", "rodzaje", True, True),
]


class DialogOpcjiDruku(QDialog):
    def __init__(self, rodzic, op, db=None, programu=False):
        super().__init__(rodzic)
        from PySide6.QtWidgets import QRadioButton
        self.db = db
        self.setWindowTitle("Wydruk – domyślne dla wszystkich protokołów" if programu else "Opcje wydruku tego protokołu")
        self.resize(720, 820)
        zew = QVBoxLayout(self)
        sc = QScrollArea(); sc.setWidgetResizable(True); wn = QWidget(); sc.setWidget(wn); zew.addWidget(sc)
        lay = QVBoxLayout(wn)
        sc.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        if programu:
            lay.addWidget(QLabel("<b>Te ustawienia obowiązują we wszystkich protokołach.</b> W pojedynczym protokole możesz je "
                                 "zmienić (Edycja protokołu → Opcje wydruku) – zmiana dotyczy wtedy tylko tego protokołu.",
                                 wordWrap=True))
        else:
            lay.addWidget(QLabel("Zmiany dotyczą <b>tylko tego protokołu</b>. Domyślne dla wszystkich ustawiasz w "
                                 "Narzędzia → Opcje programu → Wydruk.", wordWrap=True))
        g0 = QGroupBox("Co drukować i od nowej strony"); g0l = QVBoxLayout(g0)
        self.siatka = SiatkaCzesciDruku(op); g0l.addWidget(self.siatka)
        lay.addWidget(g0)
        g = QGroupBox("Układ wyników na wydruku – wybierz jeden"); gl = QVBoxLayout(g)
        self.rb = []
        akt = (op["kolejnosc"], op["strona_pom"], op["strona_typ"])
        for opis, k, sp, st in UKLADY_DRUKU:
            r = QRadioButton(opis); r.setChecked((k, sp, st) == akt); gl.addWidget(r); self.rb.append(r)
        if not any(r.isChecked() for r in self.rb):
            self.rb[0].setChecked(True)
        lay.addWidget(g)
        g2 = QGroupBox("Dokumenty dodatkowe (normy) – gdzie drukować"); g2l = QVBoxLayout(g2)
        self.d_pocz = QRadioButton("Na początku – po nagłówku i uwagach, przed wynikami pomiarów")
        self.d_kon = QRadioButton("Na końcu protokołu – po wynikach pomiarów")
        (self.d_pocz if op.get("dok_miejsce") == "poczatek" else self.d_kon).setChecked(True)
        self.d_str = QCheckBox("Każdy dokument od nowej strony (inaczej jeden pod drugim)"); self.d_str.setChecked(op.get("dok_strona", False))
        for w in (self.d_pocz, self.d_kon, self.d_str):
            g2l.addWidget(w)
        lay.addWidget(g2)
        self.dom = QCheckBox("Ustaw to wszystko jako domyślne dla wszystkich protokołów")
        if not programu:
            lay.addWidget(self.dom)
            lay.addWidget(btn("Przywróć domyślne z Opcji programu", self.przywroc, QStyle.SP_BrowserReload))
        lay.addWidget(QLabel("Spis treści pokazuje pomieszczenia i pomiary z numerami stron według wybranego układu."))
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel); bb.accepted.connect(self.accept); bb.rejected.connect(self.reject)
        zew.addWidget(bb)

    def przywroc(self):
        op = druk_programu(self.db)
        self.siatka.ustaw(op)
        for r, (opis, k, sp, st) in zip(self.rb, UKLADY_DRUKU):
            r.setChecked((k, sp, st) == (op["kolejnosc"], op["strona_pom"], op["strona_typ"]))
        (self.d_pocz if op.get("dok_miejsce") == "poczatek" else self.d_kon).setChecked(True)
        self.d_str.setChecked(op.get("dok_strona", False))

    def wynik(self):
        i = next(i for i, r in enumerate(self.rb) if r.isChecked())
        _, k, sp, st = UKLADY_DRUKU[i]
        w = {"kolejnosc": k, "strona_pom": sp, "strona_typ": st,
             "dok_miejsce": "poczatek" if self.d_pocz.isChecked() else "koniec", "dok_strona": self.d_str.isChecked()}
        w.update(self.siatka.wynik())
        return w


# Układ strony A4: marginesy 15 mm, na dole 8 mm na numer strony. Dokument układany w jednostkach 96 dpi.
DPI = 96.0
OBSZAR_MM = (180.0, 259.0)
STOPKA_MM = 8.0


def _nowy_doc(db):
    doc = QTextDocument()
    img = QImage(1, 1, QImage.Format_RGB32)
    img.setDotsPerMeterX(round(DPI / 0.0254)); img.setDotsPerMeterY(round(DPI / 0.0254))
    doc._urz = img
    doc.documentLayout().setPaintDevice(img)
    doc.setDefaultFont(QFont("Arial", 9))
    doc.setDocumentMargin(0)
    doc.setPageSize(QSizeF(OBSZAR_MM[0] / 25.4 * DPI, OBSZAR_MM[1] / 25.4 * DPI))
    for r in db.q("SELECT id, pieczatka FROM wykonawcy WHERE pieczatka IS NOT NULL"):
        im = QImage.fromData(bytes(r["pieczatka"]))
        if not im.isNull():
            doc.addResource(QTextDocument.ImageResource, QUrl(f"pieczatka_{r['id']}"), im)
    return doc


def _strony_kotwic(doc):
    wynik = {}
    wys = doc.pageSize().height()
    lay = doc.documentLayout()
    b = doc.begin()
    while b.isValid():
        it = b.begin()
        while not it.atEnd():
            fr = it.fragment()
            if fr.isValid():
                for n in fr.charFormat().anchorNames():
                    wynik.setdefault(n, int(lay.blockBoundingRect(b).top() // wys) + 1)
            it += 1
        b = b.next()
    return wynik


def dokument(db, pids):
    """Dwa przebiegi: najpierw układ strony, potem spis treści z numerami stron."""
    sklej = lambda strony: '<p style="page-break-before:always"></p>'.join(html_protokolu(db, p, strony) for p in pids)
    doc = _nowy_doc(db)
    doc.setHtml(sklej({}))
    strony = _strony_kotwic(doc)
    doc = _nowy_doc(db)
    doc.setHtml(sklej(strony))
    doc._num_stron = czy_drukuj(opcje_druku(db.q1("SELECT opcje_druku FROM protokoly WHERE id=?", (pids[0],)), db), "num_stron") if pids else True
    return doc


def rysuj(doc, printer):
    p = QPainter(printer)
    skala = printer.resolution() / DPI
    ps = doc.pageSize(); n = doc.pageCount()
    stopka = STOPKA_MM / 25.4 * DPI
    f = QFont("Arial"); f.setPixelSize(11)
    for i in range(n):
        if i:
            printer.newPage()
        p.save(); p.scale(skala, skala); p.translate(0, -i * ps.height())
        doc.drawContents(p, QRectF(0, i * ps.height(), ps.width(), ps.height()))
        p.restore()
        if not getattr(doc, "_num_stron", True):
            continue
        p.save(); p.scale(skala, skala); p.setFont(f); p.setPen(QColor("#444"))
        p.drawText(QRectF(0, ps.height() + stopka * 0.35, ps.width(), stopka * 0.6), Qt.AlignRight | Qt.AlignVCenter, f"Strona {i + 1} z {n}")
        p.restore()
    p.end()


def drukarka():
    pr = QPrinter(QPrinter.HighResolution)
    pr.setPageLayout(QPageLayout(QPageSize(QPageSize.A4), QPageLayout.Portrait, QMarginsF(15, 15, 15, 15), QPageLayout.Millimeter))
    return pr


def oznacz_wydruk(db, pids, jak):
    """Zapisuje przy protokole datę ostatniego wydruku / zapisu PDF – widać ją na liście protokołów."""
    teraz = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    for pid in pids:
        db.c.execute("UPDATE protokoly SET wydrukowano=? WHERE id=?", (f"{teraz}|{jak}", pid))
    db.c.commit()
    for w in QApplication.topLevelWidgets():
        lista = getattr(w, "lista", None)
        if lista is not None and hasattr(lista, "odswiez"):
            lista.odswiez()


def ikona_drukarki(kolor="#2E7D32"):
    """Mała ikonka drukarki (rysowana – bez plików graficznych)."""
    if not hasattr(ikona_drukarki, "_c"):
        ikona_drukarki._c = {}
    if kolor not in ikona_drukarki._c:
        from PySide6.QtGui import QPixmap, QPainter, QPen
        px = QPixmap(32, 32); px.fill(Qt.transparent)
        p = QPainter(px); p.setRenderHint(QPainter.Antialiasing)
        c = QColor(kolor)
        p.setPen(QPen(c, 2)); p.setBrush(QColor("white"))
        p.drawRect(9, 3, 14, 10)                      # kartka u góry
        p.setBrush(c); p.drawRoundedRect(3, 12, 26, 11, 3, 3)   # korpus
        p.setBrush(QColor("white")); p.drawRect(9, 19, 14, 10)  # wydruk
        p.setPen(QPen(c, 1.5)); p.drawLine(12, 23, 20, 23); p.drawLine(12, 26, 18, 26)
        p.end()
        ikona_drukarki._c[kolor] = QIcon(px)
    return ikona_drukarki._c[kolor]


def opis_wydruku(w):
    if not w:
        return ""
    data, _, jak = w.partition("|")
    try:
        d = datetime.datetime.strptime(data, "%Y-%m-%d %H:%M")
        data = d.strftime("%d.%m.%Y %H:%M")
    except ValueError:
        pass
    return f"{data} ({jak})" if jak else data


def okno_opcji_druku(rodzic, db, pid):
    """Opcje wydruku jednego protokołu (z edycji protokołu albo prosto z podglądu). Zwraca True, gdy zmieniono."""
    p = db.q1("SELECT * FROM protokoly WHERE id=?", (pid,))
    d = DialogOpcjiDruku(rodzic, opcje_druku(p, db), db)
    if not d.exec():
        return False
    wyn = d.wynik()
    dd = druk_programu(db)
    if d.dom.isChecked():
        dd.update(wyn)
    else:
        # miejsce druku norm zawsze zapamiętywane dla następnych protokołów
        dd.update({k: wyn[k] for k in ("dok_miejsce", "dok_strona")})
    db.x("INSERT OR REPLACE INTO meta VALUES('druk_domyslny', ?)", (json.dumps(dd),))
    nowe = zmiany_wzgledem_programu(wyn, db)
    if opcje_druku(p).get("dok_domyslne_ok"):
        nowe["dok_domyslne_ok"] = True  # zachowaj znacznik „dokumenty domyślne już dodane”
    db.x("UPDATE protokoly SET opcje_druku=? WHERE id=?", (json.dumps(nowe), pid))
    return True


def podglad_wydruku(rodzic, db, pids):
    if not kontrola_przed_wydrukiem(rodzic, db, pids):
        return
    doc = [dokument(db, pids)]
    pr = drukarka()
    dlg = QPrintPreviewDialog(pr, rodzic)
    dlg.setWindowTitle("Podgląd wydruku")
    dlg.resize(1100, 900)
    def maluj(p):
        rysuj(doc[0], p)
        e = p.paintEngine()
        if e is not None and e.type() != QPaintEngine.Picture:  # „Picture” = rysowanie samego podglądu, nie wydruk
            oznacz_wydruk(db, pids, "PDF" if p.outputFormat() == QPrinter.PdfFormat else "druk")
    dlg.paintRequested.connect(maluj)
    tb = dlg.findChild(QToolBar)
    if tb:
        def opcje():
            # zmień, co się drukuje – podgląd od razu się odświeża
            if okno_opcji_druku(dlg, db, pids[0]):
                doc[0] = dokument(db, pids)
                from PySide6.QtPrintSupport import QPrintPreviewWidget
                w = dlg.findChild(QPrintPreviewWidget)
                if w:
                    w.updatePreview()
        a0 = QAction("Opcje wydruku…", dlg)
        a0.setToolTip("Co drukować, od nowej strony, numeracja – zmiana dotyczy tego protokołu; podgląd odświeży się sam")
        a0.triggered.connect(opcje)
        a = QAction("Zapisz PDF", dlg)
        a.triggered.connect(lambda: zapisz_pdf(dlg, db, pids))
        tb.addSeparator(); tb.addAction(a0); tb.addAction(a)
    dlg.exec()


def zapisz_pdf(rodzic, db, pids, sciezka=None):
    if not sciezka and not isinstance(rodzic, QPrintPreviewDialog) and not kontrola_przed_wydrukiem(rodzic, db, pids):
        return
    if not sciezka:
        p = db.q1("SELECT numer, obiekt_nazwa, lokalizacja FROM protokoly WHERE id=?", (pids[0],))
        miejsce = re.sub(r"\s+", " ", (p["lokalizacja"] or p["obiekt_nazwa"] or "").strip())  # lokalizacja (adres); bez niej nazwa obiektu
        nazwa = re.sub(r'[\\/:*?"<>|]', "_", f'Protokol {p["numer"]} {miejsce}'.strip()).rstrip(" .") + ".pdf"
        sciezka, _ = QFileDialog.getSaveFileName(rodzic, "Zapisz PDF", os.path.join(os.path.expanduser("~"), "Documents", nazwa), "PDF (*.pdf)")
        if not sciezka:
            return
    pr = drukarka()
    pr.setOutputFormat(QPrinter.PdfFormat)
    pr.setOutputFileName(sciezka)
    rysuj(dokument(db, pids), pr)
    oznacz_wydruk(db, pids, "PDF")
    return sciezka

# ============================================================ ZESTAWIENIE
TRYB_GRUPY = "Pomieszczenia wg nazwy (osobne ceny)"
TYPY_OSOBNO = {"ODGR"}  # liczone osobną pozycją (za złącze), nie jako pomieszczenie
PREFIKS_GRUPY = "Pomieszczenia o nazwie: "


def grupa_pomieszczenia(nazwa):
    """„Mieszkanie 01”, „Mieszkanie 12” → „Mieszkanie”; „ADM” → „ADM”; „Lokal 3A” → „Lokal”."""
    n = (nazwa or "").strip()
    g = re.sub(r"(?:\s*(?:nr\.?|#)\s*|[\s\-_./]+)?\d+[a-zA-Z]?$", "", n).strip(" .-_/")
    return g or n


def klucz_grupy(g):
    """Wielkość liter i odstępy nie mają znaczenia: „mieszkanie” = „Mieszkanie”, „Adm” = „ADM”."""
    return re.sub(r"\s+", " ", (g or "").strip()).casefold()


def grupy_pomieszczen(db, pids):
    """{grupa: liczba pomieszczeń z pomiarami}. Nazwy różniące się tylko wielkością liter to jedna grupa –
    wyświetlana tak, jak napisano ją pierwszy raz (albo jak zapisano jej cenę)."""
    ceny = {klucz_grupy(r["grupa"]): r["grupa"] for r in db.q("SELECT grupa FROM ceny_grup")}
    wynik, pisownia = {}, {}
    for pid in pids:
        for o in wczytaj_drzewo(db, pid):
            if o["typ"] == "OBIEKT" and any(t["typ"] not in TYPY_OSOBNO and any(r["rodzaj"] == "P" for r in t["wiersze"]) for t in o["dzieci"]):
                g = grupa_pomieszczenia(o["nazwa"])
                k = klucz_grupy(g)
                g = pisownia.setdefault(k, ceny.get(k, g))
                wynik[g] = wynik.get(g, 0) + 1
    return wynik


def cena_grupy(db, g):
    k = klucz_grupy(g)
    for r in db.q("SELECT grupa, cena FROM ceny_grup"):
        if klucz_grupy(r["grupa"]) == k:
            return r["cena"]
    return None


def zapisz_cene_grupy(db, g, cena, zatwierdz=True):
    k = klucz_grupy(g)
    for r in db.q("SELECT grupa FROM ceny_grup"):
        if klucz_grupy(r["grupa"]) == k and r["grupa"] != g:
            db.c.execute("DELETE FROM ceny_grup WHERE grupa=?", (r["grupa"],))
    db.c.execute("INSERT OR REPLACE INTO ceny_grup(grupa, cena) VALUES(?,?)", (g, cena))
    if zatwierdz:
        db.c.commit()


def tryby_liczenia(dodatkowe=()):
    t = [TRYB_GRUPY, "Pomieszczenia (każde raz)", "Punkty (każdy raz)", "Pomieszczenia i punkty (każde raz)", "Protokoły (każdy raz)"]
    t += [f"Pomieszczenia z pomiarem {x}" for x in KOLEJNOSC_TYPOW]
    t += [f"Pomiary {x} (każdy obwód)" for x in KOLEJNOSC_TYPOW]
    t += ["Ilość ręczna"]
    return list(dodatkowe) + t


def policz(db, pids, tryb):
    wynik = 0
    for pid in pids:
        korzen = wczytaj_drzewo(db, pid)
        obiekty = [w for w in korzen if w["typ"] == "OBIEKT"]
        tabele = [d for w in obiekty for d in w["dzieci"]] + [w for w in korzen if w["typ"] != "OBIEKT"]
        ma_pomiar = lambda t: any(r["rodzaj"] == "P" for r in t["wiersze"])
        if tryb.startswith(PREFIKS_GRUPY):
            g = tryb[len(PREFIKS_GRUPY):]
            wynik += sum(1 for o in obiekty if klucz_grupy(grupa_pomieszczenia(o["nazwa"])) == klucz_grupy(g)
                         and any(t["typ"] not in TYPY_OSOBNO and ma_pomiar(t) for t in o["dzieci"]))
        elif tryb == "Protokoły (każdy raz)":
            wynik += 1
        elif tryb in ("Pomieszczenia (każde raz)", "Punkty (każdy raz)", "Pomieszczenia i punkty (każde raz)"):
            for o in obiekty:
                rz = o.get("rodzaj") or "Pomieszczenie"
                if not any(ma_pomiar(t) for t in o["dzieci"]):
                    continue
                if tryb.startswith("Pomieszczenia i") or (tryb.startswith("Pomieszczenia") and rz == "Pomieszczenie") or \
                        (tryb.startswith("Punkty") and rz == "Punkt"):
                    wynik += 1
        elif tryb.startswith("Pomieszczenia z pomiarem "):
            typ = tryb.split()[-1]
            wynik += sum(1 for o in obiekty if any(t["typ"] == typ and ma_pomiar(t) for t in o["dzieci"]))
        elif tryb.startswith("Pomiary "):
            typ = tryb.split()[1]
            wynik += sum(1 for t in tabele if t["typ"] == typ for r in t["wiersze"] if r["rodzaj"] == "P")
    return wynik


ODGR_NAZWA = "Pomiary instalacji odgromowej – złącza kontrolne"
ODGR_TRYB = "Pomiary ODGR (każdy obwód)"


def klucz_alfabetu(tekst):
    """Sortowanie po polsku: A, Ą, B, C, Ć… bez względu na wielkość liter; liczby w nazwach rosnąco (2 przed 10)."""
    from PySide6.QtCore import QCollator, QLocale
    if not hasattr(klucz_alfabetu, "_k"):
        k = QCollator(QLocale(QLocale.Polish, QLocale.Poland)); k.setCaseSensitivity(Qt.CaseInsensitive); k.setNumericMode(True)
        klucz_alfabetu._k = k
    return klucz_alfabetu._k.sortKey(tekst or "")


class OknoZestawienia(QWidget):
    """Zestawienie cen. Wszystko zapisuje się samo: ceny (osobno dla każdej nazwy pomieszczeń – Mieszkanie, ADM, Lokal…),
    pozycje dodane ręcznie, ODGR i ustawienie sortowania. Po ponownym uruchomieniu programu jest tak, jak zostawiłeś."""
    def __init__(self, glowne, db, pids):
        super().__init__()
        self.gl, self.db, self.pids = glowne, db, pids
        self.blok = True
        lay = QVBoxLayout(self)
        h = QHBoxLayout()
        h.addWidget(btn("Przelicz", self.przelicz, QStyle.SP_BrowserReload))
        h.addWidget(btn("Dodaj pozycję", self.dodaj, QStyle.SP_FileIcon))
        h.addWidget(btn("Dodaj ODGR", self.dodaj_odgr, QStyle.SP_FileIcon))
        h.addWidget(btn("Usuń pozycję", self.usun, QStyle.SP_TrashIcon))
        b_g = btn("↑", lambda: self.przesun(-1)); b_g.setToolTip("Przesuń zaznaczoną pozycję wyżej"); h.addWidget(b_g)
        b_d = btn("↓", lambda: self.przesun(1)); b_d.setToolTip("Przesuń zaznaczoną pozycję niżej"); h.addWidget(b_d)
        self.az = QCheckBox("Sortuj alfabetycznie")
        self.az.setChecked(bool(wczytaj_ustawienia().get("zest_az", True)))
        self.az.setToolTip("Pozycje w kolejności alfabetycznej (A–Z). Wyłącz, żeby zostawić własną kolejność.")
        h.addWidget(self.az)
        h.addWidget(btn("Kopiuj do schowka", self.kopiuj))
        self.podzial = QCheckBox("Wydruk z podziałem na adresy")
        self.podzial.setToolTip("Na wydruku osobna tabelka i kwota dla każdego adresu (protokołu), a na końcu suma całości.")
        self.podzial.setChecked(bool(wczytaj_ustawienia().get("zest_podzial", False)) and len(pids) > 1)
        self.podzial.setVisible(len(pids) > 1)
        self.podzial.toggled.connect(lambda v: (lambda u: (u.__setitem__("zest_podzial", bool(v)), zapisz_ustawienia(u)))(wczytaj_ustawienia()))
        h.addWidget(self.podzial)
        h.addWidget(btn("Podgląd wydruku", self.drukuj, QStyle.SP_FileDialogContentsView))
        h.addStretch()
        h.addWidget(btn("Zamknij", self.zamknij, QStyle.SP_DialogCloseButton))
        lay.addLayout(h)
        prot = [db.q1("SELECT numer, zlec_nazwa, obiekt_nazwa, lokalizacja FROM protokoly WHERE id=?", (p,)) for p in pids]
        self.prot = prot
        self.opis = "Zestawienie dotyczy następujących protokołów:\n" + "\n".join(
            "  – " + ",  ".join(x for x in (r["numer"], r["lokalizacja"], r["zlec_nazwa"], r["obiekt_nazwa"]) if x) for r in prot)
        l = QLabel(self.opis); lay.addWidget(l)
        self.t = QTableWidget(0, 5)
        self.t.setHorizontalHeaderLabels(["Rodzaj czynności", "Co liczyć", "Ilość", "Cena [zł]", "Wartość [zł]"])
        self.t.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.t.setColumnWidth(1, 340)
        self.t.cellChanged.connect(self.zmiana)
        lay.addWidget(self.t)
        self.suma = QLabel(); f = self.suma.font(); f.setBold(True); f.setPointSize(f.pointSize() + 2); self.suma.setFont(f)
        self.suma.setAlignment(Qt.AlignRight)
        lay.addWidget(self.suma)
        lay.addWidget(QLabel("Każda nazwa obiektu z protokołu ma osobny wiersz i osobną cenę (Mieszkanie 1, 2, 3… = „Mieszkanie”, "
                             "osobno „ADM”, „Lokal” itd.). Obiekt liczy się raz, jeśli ma choć jeden pomiar (ODGR liczony osobno).\n"
                             "<b>Wszystko zapisuje się samo</b> – ceny, dodane pozycje i ODGR będą po ponownym uruchomieniu. "
                             "„Ilość ręczna” – ilość wpisujesz sam.".replace("<b>", "").replace("</b>", "")))
        self.grupy = grupy_pomieszczen(db, pids)
        poz = db.q("SELECT * FROM zest_pozycje ORDER BY poz")
        if self.grupy and not any(r["tryb"] in (TRYB_GRUPY, "Pomieszczenia (każde raz)") for r in poz):
            self._wiersze_grup("Pomiary instalacji elektrycznej", 0)
        for r in poz:
            if r["tryb"] in (TRYB_GRUPY, "Pomieszczenia (każde raz)"):
                if self.grupy:
                    self._wiersze_grup(r["nazwa"], r["cena"])
            else:
                self.dodaj(r["nazwa"], r["tryb"], r["ilosc"], r["cena"])
        self.blok = False
        self.az.toggled.connect(self._zmien_sort)
        self.sortuj()
        self.przelicz()

    def _wiersze_grup(self, baza, cena_dom):
        """Osobny wiersz i osobna (zapamiętana) cena dla każdej nazwy obiektu: Mieszkanie, ADM, Lokal…"""
        for g in sorted(self.grupy, key=klucz_alfabetu):
            c = cena_grupy(self.db, g)
            self.dodaj(f"{baza} – {g}", PREFIKS_GRUPY + g, 0, c if c is not None else cena_dom, baza=baza)

    def dodaj(self, nazwa="Nowa pozycja", tryb="Ilość ręczna", ilosc=1, cena=0, baza=None):
        if not isinstance(nazwa, str):
            nazwa, tryb, ilosc, cena = "Nowa pozycja", "Ilość ręczna", 1, 0
        stary = self.blok
        self.blok = True
        i = self.t.rowCount(); self.t.insertRow(i)
        it_n = QTableWidgetItem(nazwa); it_n.setData(Qt.UserRole, baza); self.t.setItem(i, 0, it_n)
        cb = QComboBox(); cb.addItems(tryby_liczenia([PREFIKS_GRUPY + g for g in getattr(self, "grupy", {})])); cb.setCurrentText(tryb)
        cb.currentTextChanged.connect(lambda *_: (self.przelicz(), self.autozapis()))
        self.t.setCellWidget(i, 1, cb)
        self.t.setItem(i, 2, QTableWidgetItem(fmt(ilosc or 0)))
        self.t.setItem(i, 3, QTableWidgetItem(f"{(cena or 0):.2f}".replace(".", ",")))
        w = QTableWidgetItem(""); w.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable); self.t.setItem(i, 4, w)
        self.blok = stary
        if not self.blok:
            self.przelicz(); self.autozapis()
            self.t.setCurrentCell(i, 0)

    def dodaj_odgr(self):
        for i in range(self.t.rowCount()):
            if self.t.cellWidget(i, 1).currentText() == ODGR_TRYB:
                self.t.setCurrentCell(i, 3)
                QMessageBox.information(self, APP, "Pozycja ODGR już jest w zestawieniu – wpisz jej cenę w kolumnie „Cena”.")
                return
        c = num(str(wczytaj_ustawienia().get("cena_odgr", 0))) or 0
        self.dodaj(ODGR_NAZWA, ODGR_TRYB, 0, c)
        self.sortuj()

    def usun(self):
        r = self.t.currentRow()
        if r >= 0:
            self.t.removeRow(r); self.przelicz(); self.autozapis()

    def zmiana(self, i, j):
        if self.blok:
            return
        if j == 3:
            self.zapamietaj_cene(i)
        if j in (2, 3):
            self.przelicz()
        if j in (0, 2, 3):
            self.autozapis()

    def zapamietaj_cene(self, i):
        """Wpisana cena zostaje zapamiętana od razu: dla nazwy obiektu (np. ADM), dla ODGR i dla pozycji."""
        c = num(self.t.item(i, 3).text())
        if c is None:
            return
        tryb = self.t.cellWidget(i, 1).currentText() if self.t.cellWidget(i, 1) else ""
        if tryb.startswith(PREFIKS_GRUPY):
            zapisz_cene_grupy(self.db, tryb[len(PREFIKS_GRUPY):], c)
        if tryb == ODGR_TRYB:
            u = wczytaj_ustawienia(); u["cena_odgr"] = c; zapisz_ustawienia(u)

    def _zmien_sort(self, v):
        u = wczytaj_ustawienia(); u["zest_az"] = bool(v); zapisz_ustawienia(u)
        self.sortuj()

    def przesun(self, k):
        """Własna kolejność pozycji – przesunięcie wyłącza „Sortuj alfabetycznie” (inaczej by wróciło A–Z)."""
        i = self.t.currentRow()
        j = i + k
        if i < 0 or not (0 <= j < self.t.rowCount()):
            return
        if self.az.isChecked():
            self.az.blockSignals(True); self.az.setChecked(False); self.az.blockSignals(False)
            u = wczytaj_ustawienia(); u["zest_az"] = False; zapisz_ustawienia(u)
        dane = [(self.t.item(r, 0).text(), self.t.cellWidget(r, 1).currentText(), self.t.item(r, 2).text(),
                 self.t.item(r, 3).text(), self.t.item(r, 0).data(Qt.UserRole)) for r in range(self.t.rowCount())]
        dane[i], dane[j] = dane[j], dane[i]
        stary = self.blok; self.blok = True
        self.t.setRowCount(0)
        for n, t, il, c, baza in dane:
            self.dodaj(n, t, num(il) or 0, num(c) or 0, baza=baza)
        self.blok = stary
        self.przelicz(); self.autozapis()
        self.t.setCurrentCell(j, 0)

    def sortuj(self):
        if not self.az.isChecked():
            return
        dane = [(self.t.item(i, 0).text(), self.t.cellWidget(i, 1).currentText(), self.t.item(i, 2).text(),
                 self.t.item(i, 3).text(), self.t.item(i, 0).data(Qt.UserRole)) for i in range(self.t.rowCount())]
        posort = sorted(dane, key=lambda d: klucz_alfabetu(d[0]))
        if posort == dane:
            return
        stary = self.blok; self.blok = True
        self.t.setRowCount(0)
        for n, t, il, c, baza in posort:
            self.dodaj(n, t, num(il) or 0, num(c) or 0, baza=baza)
        self.blok = stary
        self.przelicz(); self.autozapis()

    def przelicz(self):
        stary = self.blok
        self.blok = True
        suma = 0
        for i in range(self.t.rowCount()):
            tryb = self.t.cellWidget(i, 1).currentText()
            it = self.t.item(i, 2)
            if tryb != "Ilość ręczna":
                it.setText(fmt(policz(self.db, self.pids, tryb)))
                it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable); it.setBackground(QColor("#F2F2F2"))
            else:
                it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable); it.setBackground(QColor("white"))
            il = num(it.text()) or 0; c = num(self.t.item(i, 3).text()) or 0
            self.t.item(i, 4).setText(f"{il * c:,.2f} zł".replace(",", " ").replace(".", ","))
            suma += il * c
        self.suma.setText(f"Cena całkowita: {suma:,.2f} zł".replace(",", " ").replace(".", ","))
        self.blok = stary

    def wiersze(self):
        return [(self.t.item(i, 0).text(), self.t.cellWidget(i, 1).currentText(), self.t.item(i, 2).text(),
                 self.t.item(i, 3).text(), self.t.item(i, 4).text()) for i in range(self.t.rowCount())]

    def autozapis(self):
        """Zapisuje pozycje i ceny od razu po każdej zmianie – nie trzeba niczego klikać."""
        if self.blok:
            return
        stare_grupy = [] if self.grupy else self.db.q("SELECT nazwa, tryb, cena FROM zest_pozycje WHERE tryb IN (?,?) ORDER BY poz",
                                                       (TRYB_GRUPY, "Pomieszczenia (każde raz)"))
        self.db.c.execute("DELETE FROM zest_pozycje")
        byla_grupa = False
        poz = 0
        for r in stare_grupy[:1]:
            # w tym zestawieniu nie ma obiektów z nazwami – zachowaj pozycję z cenami obiektów na następne razy
            self.db.c.execute("INSERT INTO zest_pozycje(nazwa,tryb,ilosc,cena,poz) VALUES(?,?,0,?,?)", (r["nazwa"], TRYB_GRUPY, r["cena"], poz))
            poz += 1
        for i, (n, t, il, c, w) in enumerate(self.wiersze()):
            if t.startswith(PREFIKS_GRUPY):
                zapisz_cene_grupy(self.db, t[len(PREFIKS_GRUPY):], num(c) or 0, False)
                if byla_grupa:
                    continue
                byla_grupa = True
                n = self.t.item(i, 0).data(Qt.UserRole) or n.rsplit(" – ", 1)[0]
                t = TRYB_GRUPY
            if t == ODGR_TRYB:
                u = wczytaj_ustawienia(); u["cena_odgr"] = num(c) or 0; zapisz_ustawienia(u)
            self.db.c.execute("INSERT INTO zest_pozycje(nazwa,tryb,ilosc,cena,poz) VALUES(?,?,?,?,?)",
                              (n, t, num(il) if t == "Ilość ręczna" else 0, num(c) or 0, poz))
            poz += 1
        self.db.c.commit()

    def zamknij(self):
        from PySide6.QtCore import QModelIndex
        self.t.setCurrentIndex(QModelIndex())  # zatwierdza wpisywaną właśnie cenę, zanim karta się zamknie
        self.autozapis()
        self.gl.zamknij_karte(self)

    def kopiuj(self):
        linie = ["Rodzaj czynności\tIlość\tCena\tWartość"] + [f"{n}\t{il}\t{c}\t{w}" for n, t, il, c, w in self.wiersze()]
        linie.append(self.suma.text())
        QGuiApplication.clipboard().setText("\n".join(linie))
        QMessageBox.information(self, APP, "Skopiowano – możesz wkleić do Excela lub e-maila.")

    def drukuj(self):
        zl = lambda v: f"{v:,.2f} zł".replace(",", " ").replace(".", ",")
        nag = "<table border='1' cellspacing='0' cellpadding='4' width='100%'><tr><th>Rodzaj czynności</th><th>Ilość</th><th>Cena</th><th>Wartość</th></tr>"
        h = ["<html><body style='font-family:Arial'><h2>Zestawienie</h2><p>" + e(self.opis).replace("\n", "<br>") + "</p>"]
        if self.podzial.isChecked() and len(self.pids) > 1:
            # osobno dla każdego adresu (ilości liczone z jego protokołu), pozycje ręczne – wspólne, na końcu suma
            wiersze = self.wiersze()
            for pid, r in zip(self.pids, self.prot):
                h.append(f"<h3>{e(r['lokalizacja'] or r['obiekt_nazwa'] or r['numer'])}</h3><p style='font-size:9pt'>Protokół {e(r['numer'])}"
                         + (f", {e(r['zlec_nazwa'])}" if r["zlec_nazwa"] else "") + "</p>" + nag)
                suma_a = 0
                for n, t, il, c, w in wiersze:
                    if t == "Ilość ręczna":
                        continue
                    ile = policz(self.db, [pid], t); cena = num(c) or 0
                    if not ile:
                        continue
                    suma_a += ile * cena
                    h.append(f"<tr><td>{e(n)}</td><td align='center'>{fmt(ile)}</td><td align='right'>{zl(cena)}</td><td align='right'>{zl(ile * cena)}</td></tr>")
                h.append(f"</table><p align='right'><b>Razem dla adresu: {zl(suma_a)}</b></p>")
            wsp = [x for x in wiersze if x[1] == "Ilość ręczna" and (num(x[2]) or 0) * (num(x[3]) or 0)]
            if wsp:
                h.append("<h3>Pozycje wspólne</h3>" + nag)
                for n, t, il, c, w in wsp:
                    h.append(f"<tr><td>{e(n)}</td><td align='center'>{e(il)}</td><td align='right'>{zl(num(c) or 0)}</td><td align='right'>{e(w)}</td></tr>")
                h.append("</table>")
            h.append(f"<p align='right' style='font-size:13pt'><b>{e(self.suma.text())}</b></p></body></html>")
        else:
            h.append(nag)
            for n, t, il, c, w in self.wiersze():
                h.append(f"<tr><td>{e(n)}</td><td align='center'>{e(il)}</td><td align='right'>{e(c)} zł</td><td align='right'>{e(w)}</td></tr>")
            h.append(f"</table><p align='right'><b>{e(self.suma.text())}</b></p></body></html>")
        self._doc_druku = QTextDocument(); self._doc_druku.setHtml("".join(h))
        self._drukarka = drukarka()  # musi żyć tak długo jak okno podglądu (inaczej program się zamykał)
        dlg = QPrintPreviewDialog(self._drukarka, self); dlg.setWindowTitle("Podgląd wydruku – zestawienie"); dlg.resize(1000, 800)
        dlg.paintRequested.connect(lambda p: self._doc_druku.print_(p)); dlg.exec()

# ============================================================ LISTA PROTOKOŁÓW
class ListaProtokolow(QWidget):
    KOL = [("numer", "Numer"), ("data_bad", "Data"), ("status", "Status"), ("rodzaj", "Rodzaj"), ("utworzyl", "Utworzony przez"),
           ("zlec_nazwa", "Zleceniodawca"), ("obiekt_nazwa", "Obiekt"), ("lokalizacja", "Lokalizacja"), ("wydrukowano", "Wydrukowany")]

    def __init__(self, glowne, db):
        super().__init__()
        self.gl, self.db = glowne, db
        lay = QVBoxLayout(self)
        h = QHBoxLayout()
        for tekst, slot, ik in [("Nowy protokół", self.nowy, QStyle.SP_FileIcon), ("Edytuj protokół", self.edytuj, QStyle.SP_FileDialogDetailedView),
                                ("Podgląd wydruku", self.podglad, QStyle.SP_FileDialogContentsView), ("Zapisz PDF", self.pdf, QStyle.SP_DialogSaveButton),
                                ("Zestawienie", self.zestawienie, QStyle.SP_FileDialogListView), ("Powiel", self.powiel, None),
                                ("Usuń", self.usun, QStyle.SP_TrashIcon)]:
            h.addWidget(btn(tekst, slot, ik))
        h.addStretch()
        self.sz = QLineEdit(); self.sz.setPlaceholderText("Szukaj (numer, zleceniodawca, obiekt…)"); self.sz.setMinimumWidth(280)
        self.sz.textChanged.connect(self.filtr)
        h.addWidget(self.sz)
        lay.addLayout(h)
        self.t = QTableWidget(0, len(self.KOL))
        self.t.setHorizontalHeaderLabels([k[1] for k in self.KOL])
        self.t.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.t.horizontalHeader().setStretchLastSection(False)
        self.t.horizontalHeader().setMinimumSectionSize(50)
        self._dopasowuje_kol = False
        self._reczna_szer = False
        self._ost_szer_widoku = 0
        self.t.horizontalHeader().sectionResized.connect(self._on_section_resized)
        self.t.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.t.setSortingEnabled(True)
        self.t.doubleClicked.connect(self.edytuj)
        # „Wydrukowany” zaraz po numerze (jak w PROTON+) – ptaszek, można go też zaznaczyć / odznaczyć ręcznie
        self.t.horizontalHeader().moveSection(len(self.KOL) - 1, 1)
        self._ladowanie = False
        self.t.itemChanged.connect(self._zmiana_wydruku)
        lay.addWidget(self.t, 1)
        self.info = QLabel(); lay.addWidget(self.info)
        self.odswiez()
        QTimer.singleShot(0, lambda: self._dopasuj_kolumny(False))

    def _on_section_resized(self, idx, old_w, new_w):
        if not self._dopasowuje_kol:
            self._reczna_szer = True

    def _dopasuj_kolumny(self, z_resize=False):
        if self._dopasowuje_kol:
            return
        avail = self.t.viewport().width()
        if avail <= 100:
            return
        self._dopasowuje_kol = True
        try:
            # Indeksy: 0:Numer, 1:Data, 2:Status, 3:Rodzaj, 4:Utworzył, 5:Zleceniodawca, 6:Obiekt, 7:Lokalizacja
            if z_resize and self._reczna_szer and self._ost_szer_widoku > 0:
                delta = avail - self._ost_szer_widoku
                if delta != 0:
                    d5 = int(round(delta * 0.36))
                    d6 = int(round(delta * 0.32))
                    d7 = delta - d5 - d6
                    self.t.setColumnWidth(5, max(120, self.t.columnWidth(5) + d5))
                    self.t.setColumnWidth(6, max(110, self.t.columnWidth(6) + d6))
                    self.t.setColumnWidth(7, max(110, self.t.columnWidth(7) + d7))
                self._ost_szer_widoku = avail
                return

            stale = {0: 85, 1: 92, 2: 80, 3: 145, 4: 130, 8: 195}
            min_5, min_6, min_7 = 160, 150, 150
            suma_min = sum(stale.values()) + min_5 + min_6 + min_7
            if avail > suma_min:
                extra = avail - suma_min
                e5 = int(round(extra * 0.36))
                e6 = int(round(extra * 0.32))
                e7 = extra - e5 - e6
                w5, w6, w7 = min_5 + e5, min_6 + e6, min_7 + e7
            else:
                w5, w6, w7 = min_5, min_6, min_7

            for c_idx, cw in stale.items():
                self.t.setColumnWidth(c_idx, cw)
            self.t.setColumnWidth(5, w5)
            self.t.setColumnWidth(6, w6)
            self.t.setColumnWidth(7, w7)
            self._ost_szer_widoku = avail
        finally:
            self._dopasowuje_kol = False

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._dopasuj_kolumny(z_resize=True)

    def showEvent(self, e):
        super().showEvent(e)
        QTimer.singleShot(0, lambda: self._dopasuj_kolumny(False))

    def odswiez(self):
        self._ladowanie = True
        self.t.setSortingEnabled(False)
        rows = self.db.q("SELECT * FROM protokoly ORDER BY rok DESC, nr DESC, id DESC")
        self.t.setRowCount(len(rows))
        for i, r in enumerate(rows):
            for j, (k, _) in enumerate(self.KOL):
                tekst = fmt_data(r[k]) if k == "data_bad" else (opis_wydruku(r[k]) if k == "wydrukowano" else (r[k] or ""))
                it = QTableWidgetItem(tekst)
                if k == "wydrukowano":
                    it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsUserCheckable)
                    it.setCheckState(Qt.Checked if r[k] else Qt.Unchecked)
                    if r[k]:
                        it.setIcon(ikona_drukarki())
                    it.setForeground(QBrush(QColor("#2E7D32")))
                    it.setToolTip("Ptaszek zaznacza się sam przy wydruku i zapisie PDF (z datą). Możesz go też zaznaczyć lub odznaczyć ręcznie.")
                it.setData(Qt.UserRole, r["id"])
                self.t.setItem(i, j, it)
        self.t.setSortingEnabled(True)
        self._ladowanie = False
        self.info.setText(f"Protokoły: {len(rows)}      Baza danych: {self.db.sciezka}")
        self.filtr(self.sz.text())

    def _zmiana_wydruku(self, it):
        if self._ladowanie or self.t.column(it) != len(self.KOL) - 1:
            return
        pid = it.data(Qt.UserRole)
        if it.checkState() == Qt.Checked:
            w = self.db.q1("SELECT wydrukowano FROM protokoly WHERE id=?", (pid,))["wydrukowano"]
            if not w:
                w = datetime.datetime.now().strftime("%Y-%m-%d %H:%M") + "|ręcznie"
                self.db.x("UPDATE protokoly SET wydrukowano=? WHERE id=?", (w, pid))
        else:
            w = None
            self.db.x("UPDATE protokoly SET wydrukowano=NULL WHERE id=?", (pid,))
        self._ladowanie = True
        it.setText(opis_wydruku(w))
        it.setIcon(ikona_drukarki() if w else QIcon())
        self._ladowanie = False

    def filtr(self, s):
        s = s.lower()
        for i in range(self.t.rowCount()):
            txt = " ".join(self.t.item(i, j).text() for j in range(self.t.columnCount()))
            self.t.setRowHidden(i, s not in txt.lower())

    def zaznaczone(self):
        rows = sorted({x.row() for x in self.t.selectedIndexes()})
        return [self.t.item(r, 0).data(Qt.UserRole) for r in rows if not self.t.isRowHidden(r)]

    def nowy(self):
        dzis = QDate.currentDate()
        nr = self.db.nastepny_numer(dzis.year())
        _ust_nowy = wczytaj_ustawienia()
        _lata = int(_ust_nowy.get("domyslne_lata_badan", 5))
        _nast_str = q2s(dzis.addYears(_lata)) if _lata > 0 else ""
        _utw = (_ust_nowy.get("uzytkownik") or "").strip()
        if not _utw:
            _dom_w = self.db.q1("SELECT nazwisko FROM wykonawcy WHERE domyslny=1 ORDER BY nazwisko LIMIT 1")
            if _dom_w:
                _utw = _dom_w["nazwisko"] or ""
        pid = self.db.x("""INSERT INTO protokoly(numer,nr,rok,data_prot,data_bad,rodzaj,nastepne,utworzyl,status)
                           VALUES(?,?,?,?,?,?,?,?,'Normalny')""",
                        (f"{nr}/{dzis.year()}", nr, dzis.year(), q2s(dzis), q2s(dzis), "z badań okresowych",
                         _nast_str, _utw))
        mier = []
        for i, w in enumerate(self.db.q("SELECT id FROM wykonawcy WHERE domyslny=1 ORDER BY nazwisko")):
            self.db.c.execute("INSERT INTO prot_wykonawcy VALUES(?,?,?)", (pid, w["id"], i))
            for m in self.db.q("SELECT miernik_id FROM wyk_mierniki WHERE wyk_id=?", (w["id"],)):
                if m["miernik_id"] not in mier:
                    mier.append(m["miernik_id"])
        for i, m in enumerate(mier):
            self.db.c.execute("INSERT INTO prot_mierniki VALUES(?,?,?)", (pid, m, i))
        self.db.c.commit()
        for i, t in enumerate(self.db.q("SELECT * FROM szablony WHERE domyslny=1 ORDER BY id")):
            self.db.x("INSERT INTO prot_dokumenty(prot_id,tytul,tresc,poz,typy) VALUES(?,?,?,?,?)", (pid, t["tytul"], t["tresc"], i, t["typy"]))
        self.odswiez()
        self.gl.otworz_protokol(pid)

    def edytuj(self, *_):
        z = self.zaznaczone()
        if z:
            self.gl.otworz_protokol(z[0])

    def podglad(self):
        z = self.zaznaczone()
        if z:
            podglad_wydruku(self, self.db, z)

    def pdf(self):
        z = self.zaznaczone()
        if z:
            s = zapisz_pdf(self, self.db, z)
            if s:
                QMessageBox.information(self, APP, f"Zapisano:\n{s}")

    def zestawienie(self):
        z = self.zaznaczone()
        if not z:
            QMessageBox.information(self, APP, "Zaznacz jeden lub kilka protokołów (Ctrl / Shift + klik)."); return
        self.gl.dodaj_karte(OknoZestawienia(self.gl, self.db, z), f"Zestawienie ({len(z)})")

    def powiel(self):
        z = self.zaznaczone()
        if not z:
            return
        src = z[0]
        p = dict(self.db.q1("SELECT * FROM protokoly WHERE id=?", (src,)))
        dzis = QDate.currentDate(); nr = self.db.nastepny_numer(dzis.year())
        del p["id"]
        p.update(numer=f"{nr}/{dzis.year()}", nr=nr, rok=dzis.year(), data_prot=q2s(dzis), data_bad=q2s(dzis), nastepne=q2s(dzis.addYears(5)))
        k = list(p)
        pid = self.db.x(f"INSERT INTO protokoly({','.join(k)}) VALUES({','.join('?' * len(k))})", [p[x] for x in k])
        for tab in ("prot_mierniki", "prot_wykonawcy"):
            col = "miernik_id" if tab == "prot_mierniki" else "wykonawca_id"
            self.db.x(f"INSERT INTO {tab} SELECT ?,{col},poz FROM {tab} WHERE prot_id=?", (pid, src))
        self.db.x("INSERT INTO prot_dokumenty(prot_id,tytul,tresc,poz,typy) SELECT ?,tytul,tresc,poz,typy FROM prot_dokumenty WHERE prot_id=?", (pid, src))
        zapisz_drzewo(self.db, pid, wczytaj_drzewo(self.db, src)); self.db.c.commit()
        self.odswiez()
        QMessageBox.information(self, APP, f"Utworzono protokół {nr}/{dzis.year()} jako kopię.")

    def usun(self):
        z = self.zaznaczone()
        if not z or not pytaj(self, f"Usunąć zaznaczone protokoły ({len(z)})? Tej operacji nie można cofnąć."):
            return
        for pid in z:
            self.gl.zamknij_protokol(pid, pytaj_o_zapis=False)
            for w in self.db.q("SELECT id FROM wezly WHERE prot_id=?", (pid,)):
                self.db.c.execute("DELETE FROM wiersze WHERE wezel_id=?", (w["id"],))
            for tab in ("wezly", "prot_mierniki", "prot_wykonawcy", "prot_dokumenty"):
                self.db.c.execute(f"DELETE FROM {tab} WHERE prot_id=?", (pid,))
            self.db.c.execute("DELETE FROM protokoly WHERE id=?", (pid,))
        self.db.c.commit(); self.odswiez()


# ============================================================ WZORY POMIESZCZEŃ
KLUCZE_WZORU = ("nazwa", "typ", "In", "Ia", "ta", "rodz", "Rd", "ciag")  # bez wyników pomiarów


def obiekt_do_wzoru(o):
    """Układ pomieszczenia bez wyników: tabele (rodzaj, ustawienia), grupy i nazwy obwodów z zabezpieczeniami."""
    tab = []
    for t in o.get("dzieci", []):
        kl = set(KLUCZE_WZORU) | set(TYPY.get(t["typ"], {}).get("kopiuj", []))
        wiersze = []
        for r in t.get("wiersze", []):
            if r["rodzaj"] == "G":
                wiersze.append({"rodzaj": "G", "dane": {"nazwa": r["dane"].get("nazwa", "")}})
            elif r["rodzaj"] == "P":
                wiersze.append({"rodzaj": "P", "dane": {k: v for k, v in r["dane"].items() if k in kl and v not in (None, "")}})
        tab.append({"typ": t["typ"], "nazwa": t.get("nazwa", ""), "params": dict(t.get("params", {})), "wiersze": wiersze})
    return {"rodzaj": o.get("rodzaj") or "Pomieszczenie", "tabele": tab}


def wzor_do_obiektu(wz, nazwa):
    import copy
    wz = copy.deepcopy(wz)
    dzieci = []
    for t in wz.get("tabele", []):
        if t["typ"] not in TYPY:
            continue
        par = {k: dom for k, e_, o_, dom in TYPY[t["typ"]]["params"]}
        par.update(t.get("params", {}))
        dzieci.append(dict(typ=t["typ"], nazwa=t.get("nazwa", ""), params=par, dzieci=[], wiersze=t.get("wiersze", [])))
    return dict(typ="OBIEKT", nazwa=nazwa, rodzaj=wz.get("rodzaj") or "Pomieszczenie", params={}, dzieci=dzieci, wiersze=[])


def wzory(db):
    return [(r["id"], r["nazwa"], json.loads(r["tresc"] or "{}")) for r in db.q("SELECT * FROM wzory ORDER BY nazwa")]


def menu_wzorow(menu, db, wstaw):
    """Podmenu „Pomieszczenie z wzoru” – lista odświeżana przy każdym otwarciu."""
    sm = menu.addMenu(QApplication.style().standardIcon(QStyle.SP_DirLinkIcon), "Pomieszczenie z wzoru")

    def pokaz():
        sm.clear()
        lista = wzory(db)
        for wid, n, wz in lista:
            ile = sum(1 for t in wz.get("tabele", []) for r in t.get("wiersze", []) if r["rodzaj"] == "P")
            sm.addAction(f"{n}   ({', '.join(TYPY[t['typ']].get('skrot', t['typ']) for t in wz.get('tabele', []) if t['typ'] in TYPY)}; obwodów: {ile})",
                         lambda wid=wid: wstaw(wid))
        if not lista:
            a = sm.addAction("(brak wzorów – kliknij prawym na pomieszczenie → „Zapisz jako wzór…”)"); a.setEnabled(False)
        sm.addSeparator()
        sm.addAction("Edytuj wzory…", lambda: OknoWzorow(menu.parentWidget(), db).exec())
    sm.aboutToShow.connect(pokaz)
    return sm


class OknoWzorow(QDialog):
    """Edycja wzorów pomieszczeń: tabele pomiarów i nazwy obwodów (jedna linia = jeden obwód, „# Łazienka” = grupa)."""
    def __init__(self, rodzic, db):
        super().__init__(rodzic)
        self.db = db
        self.setWindowTitle("Wzory pomieszczeń")
        self.resize(1050, 620)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Wzór to układ pomieszczenia bez wyników: jakie pomiary i jakie obwody. Wstawiasz go w protokole: "
                             "Dodaj → Pomieszczenie z wzoru. Nowy wzór najprościej zrobić z gotowego pomieszczenia: prawy przycisk "
                             "w drzewie → „Zapisz jako wzór…”.", wordWrap=True))
        sp = QSplitter(Qt.Horizontal)
        # wzory
        w1 = QWidget(); l1 = QVBoxLayout(w1); l1.setContentsMargins(0, 0, 0, 0)
        l1.addWidget(QLabel("<b>Wzory</b>"))
        self.l_wz = QListWidget(); self.l_wz.currentRowChanged.connect(self.pokaz_wzor); l1.addWidget(self.l_wz)
        h1 = QHBoxLayout()
        h1.addWidget(btn("Nowy", self.nowy, QStyle.SP_FileIcon)); h1.addWidget(btn("Nazwa…", self.nazwa))
        h1.addWidget(btn("Usuń", self.usun, QStyle.SP_TrashIcon)); l1.addLayout(h1)
        sp.addWidget(w1)
        # tabele
        w2 = QWidget(); l2 = QVBoxLayout(w2); l2.setContentsMargins(0, 0, 0, 0)
        l2.addWidget(QLabel("<b>Pomiary we wzorze</b>"))
        self.l_tab = QListWidget(); self.l_tab.currentRowChanged.connect(self.pokaz_tabele); l2.addWidget(self.l_tab)
        h2 = QHBoxLayout()
        b_dod = QPushButton("Dodaj pomiar ▾"); m = QMenu(self)
        for grupa, typy in MENU_POMIAROW:
            sm = m if grupa is None else m.addMenu(grupa)
            for t in typy:
                sm.addAction(f'{t} – {TYPY[t]["tytul"]}', lambda t=t: self.dodaj_tab(t))
        b_dod.setMenu(m); h2.addWidget(b_dod)
        h2.addWidget(btn("↑", lambda: self.przesun(-1))); h2.addWidget(btn("↓", lambda: self.przesun(1)))
        h2.addWidget(btn("Usuń", self.usun_tab, QStyle.SP_TrashIcon)); l2.addLayout(h2)
        sp.addWidget(w2)
        # obwody
        w3 = QWidget(); l3 = QVBoxLayout(w3); l3.setContentsMargins(0, 0, 0, 0)
        l3.addWidget(QLabel("<b>Obwody</b> – jedna linia = jeden obwód; linia zaczynająca się od <b>#</b> to grupa (np. <i># Łazienka</i>)"))
        self.ed = QPlainTextEdit(); self.ed.textChanged.connect(self.zmiana_tekstu); l3.addWidget(self.ed)
        l3.addWidget(QLabel("<i>Zabezpieczenia (typ, In) zapisane przy obwodzie zostają, dopóki nie zmienisz jego nazwy.</i>", wordWrap=True))
        sp.addWidget(w3)
        sp.setSizes([260, 330, 460])
        lay.addWidget(sp, 1)
        bb = QDialogButtonBox(QDialogButtonBox.Close); bb.rejected.connect(self.reject); lay.addWidget(bb)
        self._blok = False
        self.wczytaj()

    def wczytaj(self, zaznacz=None):
        self.lista = wzory(self.db)
        self._blok = True
        self.l_wz.clear()
        for wid, n, wz in self.lista:
            self.l_wz.addItem(n)
        self._blok = False
        idx = next((i for i, x in enumerate(self.lista) if x[0] == zaznacz), 0)
        if self.lista:
            self.l_wz.setCurrentRow(idx)
        else:
            self.pokaz_wzor(-1)

    def akt(self):
        i = self.l_wz.currentRow()
        return self.lista[i] if 0 <= i < len(self.lista) else None

    def zapisz(self):
        a = self.akt()
        if a:
            self.db.x("UPDATE wzory SET tresc=? WHERE id=?", (json.dumps(a[2], ensure_ascii=False), a[0]))

    def pokaz_wzor(self, i):
        self._blok = True
        self.l_tab.clear(); self.ed.clear()
        a = self.akt()
        if a:
            for t in a[2].get("tabele", []):
                self.l_tab.addItem(f'{TYPY.get(t["typ"], {}).get("skrot", t["typ"])} – {TYPY.get(t["typ"], {}).get("tytul", "")}')
        self._blok = False
        if a and a[2].get("tabele"):
            self.l_tab.setCurrentRow(0)
        self.ed.setEnabled(bool(a and a[2].get("tabele")))

    def tab(self):
        a = self.akt(); i = self.l_tab.currentRow()
        return a[2]["tabele"][i] if a and 0 <= i < len(a[2].get("tabele", [])) else None

    def pokaz_tabele(self, i):
        t = self.tab()
        self._blok = True
        self.ed.setPlainText("\n".join(("# " + r["dane"].get("nazwa", "")) if r["rodzaj"] == "G" else r["dane"].get("nazwa", "")
                                       for r in (t or {}).get("wiersze", [])))
        self.ed.setEnabled(t is not None)
        self._blok = False

    def zmiana_tekstu(self):
        if self._blok:
            return
        t = self.tab()
        if t is None:
            return
        stare = {}
        for r in t.get("wiersze", []):
            if r["rodzaj"] == "P":
                stare.setdefault(r["dane"].get("nazwa", ""), r["dane"])
        nowe = []
        for linia in self.ed.toPlainText().split("\n"):
            l = linia.strip()
            if not l:
                continue
            if l.startswith("#"):
                nowe.append({"rodzaj": "G", "dane": {"nazwa": l.lstrip("#").strip()}})
            else:
                d = dict(stare.get(l, {})); d["nazwa"] = l
                nowe.append({"rodzaj": "P", "dane": d})
        t["wiersze"] = nowe
        self.zapisz()

    def nowy(self):
        n, ok = QInputDialog.getText(self, "Nowy wzór", "Nazwa wzoru (np. Mieszkanie 2-pokojowe):")
        if ok and n.strip():
            wid = self.db.x("INSERT INTO wzory(nazwa, tresc) VALUES(?,?)", (n.strip(), json.dumps({"rodzaj": "Pomieszczenie", "tabele": []})))
            self.wczytaj(wid)

    def nazwa(self):
        a = self.akt()
        if not a:
            return
        n, ok = QInputDialog.getText(self, "Nazwa wzoru", "Nazwa:", text=a[1])
        if ok and n.strip():
            self.db.x("UPDATE wzory SET nazwa=? WHERE id=?", (n.strip(), a[0])); self.wczytaj(a[0])

    def usun(self):
        a = self.akt()
        if a and pytaj(self, f"Usunąć wzór „{a[1]}”?\n\nProtokołów to nie zmienia."):
            self.db.x("DELETE FROM wzory WHERE id=?", (a[0],)); self.wczytaj()

    def dodaj_tab(self, typ):
        a = self.akt()
        if not a:
            QMessageBox.information(self, APP, "Najpierw utwórz albo wybierz wzór."); return
        a[2].setdefault("tabele", []).append({"typ": typ, "nazwa": "", "params": {k: dom for k, e_, o_, dom in TYPY[typ]["params"]}, "wiersze": []})
        self.zapisz(); n = len(a[2]["tabele"]) - 1
        self.pokaz_wzor(self.l_wz.currentRow()); self.l_tab.setCurrentRow(n); self.ed.setFocus()

    def usun_tab(self):
        a = self.akt(); i = self.l_tab.currentRow()
        if a and 0 <= i < len(a[2].get("tabele", [])):
            del a[2]["tabele"][i]; self.zapisz(); self.pokaz_wzor(self.l_wz.currentRow())

    def przesun(self, k):
        a = self.akt(); i = self.l_tab.currentRow()
        if a and 0 <= i < len(a[2]["tabele"]) and 0 <= i + k < len(a[2]["tabele"]):
            t = a[2]["tabele"]; t[i], t[i + k] = t[i + k], t[i]
            self.zapisz(); self.pokaz_wzor(self.l_wz.currentRow()); self.l_tab.setCurrentRow(i + k)


# ============================================================ KONTROLA PRZED WYDRUKIEM
def kontrola_protokolu(db, pid):
    """Lista braków w protokole (puste wyniki, brak oceny, mierniki, daty…). Pusta lista = wszystko w porządku."""
    p = db.q1("SELECT * FROM protokoly WHERE id=?", (pid,))
    if not p:
        return []
    uw = []
    if not (p["zlec_nazwa"] or "").strip():
        uw.append("Brak zleceniodawcy.")
    if not p["data_bad"]:
        uw.append("Brak daty badania.")
    if not p["nastepne"]:
        uw.append("Brak daty następnych badań.")
    if not (p["orzeczenie"] or "").strip() or not QTextDocument_tekst(p["orzeczenie"]).strip():
        uw.append("Brak orzeczenia.")
    if not db.q1("SELECT 1 FROM prot_wykonawcy WHERE prot_id=?", (pid,)):
        uw.append("Nie wybrano wykonawcy pomiarów.")
    mier = db.q("SELECT m.* FROM prot_mierniki pm JOIN mierniki m ON m.id=pm.miernik_id WHERE pm.prot_id=?", (pid,))
    if not mier:
        uw.append("Nie wybrano przyrządów pomiarowych (mierników).")
    for m in mier:
        if m["wazny_do"] and p["data_bad"] and m["wazny_do"] < p["data_bad"]:
            uw.append(f"Miernik {m['nazwa']} (nr {m['numer']}): wzorcowanie ważne do {fmt_data(m['wazny_do'])} – przed datą badania!")
    drzewo = wczytaj_drzewo(db, pid)
    if not drzewo:
        uw.append("Protokół nie ma żadnych wyników pomiarów.")

    def tabela(t, gdzie):
        d = TYPY.get(t["typ"])
        if not d:
            return
        miejsce = (gdzie + " › " if gdzie else "") + (d.get("skrot") or t["typ"])
        pom = [r for r in t["wiersze"] if r["rodzaj"] == "P"]
        if not pom:
            uw.append(f"{miejsce}: pusta tabela (bez obwodów)."); return
        num = [k[0] for k in d["kol"] if k[2] == "n" and k[0] not in KLUCZE_WZORU]  # same wyniki, bez zabezpieczenia (In, ta…)
        ma_oc = any(k[2] == "oc" for k in d["kol"])
        # obwód z uwagą (np. „brak uziemienia”) nie ma wyniku celowo – nie ostrzegaj
        bez = [r["dane"].get("nazwa") or "bez nazwy" for r in pom
               if num and not any(str(r["dane"].get(k, "")).strip() for k in num) and not str(r["dane"].get("uw", "")).strip()]
        if bez:
            uw.append(f"{miejsce}: {len(bez)} obw. bez wyników ({', '.join(bez[:4])}{'…' if len(bez) > 4 else ''}).")
        bez_oc = [r["dane"].get("nazwa") or "bez nazwy" for r in pom
                  if ma_oc and not str(r["dane"].get("ocena", "")).strip() and any(str(r["dane"].get(k, "")).strip() for k in num)]
        if bez_oc:
            uw.append(f"{miejsce}: {len(bez_oc)} obw. bez oceny ({', '.join(bez_oc[:4])}{'…' if len(bez_oc) > 4 else ''}).")
    for w in drzewo:
        if w["typ"] == "OBIEKT":
            for t in w["dzieci"]:
                tabela(t, w["nazwa"])
        else:
            tabela(w, "")
    return uw


def QTextDocument_tekst(t):
    if not t:
        return ""
    if jest_html(t):
        d = QTextDocument(); d.setHtml(t); return d.toPlainText()
    return t


def kontrola_przed_wydrukiem(rodzic, db, pids):
    """Zwraca True, gdy można drukować (brak braków albo użytkownik chce mimo to)."""
    if not wczytaj_ustawienia().get("kontrola_druku", True) or rodzic is None:
        return True
    uw = []
    for pid in pids:
        u = kontrola_protokolu(db, pid)
        if u:
            nr = db.q1("SELECT numer FROM protokoly WHERE id=?", (pid,))["numer"]
            uw += ([f"Protokół {nr}:"] if len(pids) > 1 else []) + ["  • " + x for x in u]
    if not uw:
        return True
    m = QMessageBox(rodzic)
    m.setWindowTitle(APP); m.setIcon(QMessageBox.Warning)
    m.setText(f"<b>Sprawdź protokół przed wydrukiem</b> – znalazłem {sum(1 for x in uw if x.startswith('  •'))} braków:")
    m.setInformativeText("\n".join(uw[:18]) + ("\n  … i więcej" if len(uw) > 18 else ""))
    b_dalej = m.addButton("Drukuj mimo to", QMessageBox.AcceptRole)
    m.addButton("Wróć i popraw", QMessageBox.RejectRole)
    m.exec()
    return m.clickedButton() == b_dalej


# ============================================================ PRZYPOMNIENIA
def terminy_badan(db, dni):
    """Ostatnie protokoły (po lokalizacji), których następne badanie wypada w ciągu „dni” (albo już minęło)."""
    gran = q2s(QDate.currentDate().addDays(dni))
    return db.q("""SELECT p.*, z.telefon AS z_tel, z.email AS z_mail FROM protokoly p
                   LEFT JOIN zleceniodawcy z ON z.id = p.zlec_id
                   WHERE p.nastepne IS NOT NULL AND p.nastepne<>'' AND p.nastepne<=?
                   AND p.id = (SELECT p2.id FROM protokoly p2 WHERE COALESCE(p2.lokalizacja,'')=COALESCE(p.lokalizacja,'')
                               ORDER BY p2.data_bad DESC, p2.id DESC LIMIT 1)
                   ORDER BY p.nastepne""", (gran,))


def mierniki_do_wzorcowania(db, dni):
    gran = q2s(QDate.currentDate().addDays(dni))
    return db.q("SELECT * FROM mierniki WHERE COALESCE(aktywny,1)=1 AND wazny_do IS NOT NULL AND wazny_do<>'' AND wazny_do<=? "
                "ORDER BY wazny_do", (gran,))


class OknoAlarmow(QDialog):
    def __init__(self, rodzic, db):
        super().__init__(rodzic)
        self.setWindowTitle("Alarmy – zbliżające się badania i wzorcowania")
        self.resize(1150, 560)
        self.db = db
        lay = QVBoxLayout(self)
        h = QHBoxLayout(); h.addWidget(QLabel("Pokaż terminy w ciągu:"))
        self.dni = QSpinBox(); self.dni.setRange(1, 3650); self.dni.setValue(90)
        self.dni.setSuffix(" dni"); self.dni.valueChanged.connect(self.odswiez); h.addWidget(self.dni)
        h.addWidget(QLabel("   <span style='color:#C00000'>czerwone – termin już minął</span>")); h.addStretch(); lay.addLayout(h)
        lay.addWidget(QLabel("<b>Następne badania u klientów</b> (ostatni protokół z danej lokalizacji)"))
        self.t = QTableWidget(0, 7)
        self.t.setHorizontalHeaderLabels(["Następne badanie", "Ostatni protokół", "Zleceniodawca", "Obiekt", "Lokalizacja", "Telefon", "E-mail"])
        self.t.horizontalHeader().setStretchLastSection(True); self.t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.t.doubleClicked.connect(self.otworz)
        self.t.setToolTip("Dwuklik – otwiera ostatni protokół")
        lay.addWidget(self.t, 3)
        lay.addWidget(QLabel("<b>Mierniki – ważność wzorcowania</b>"))
        self.m = QTableWidget(0, 4); self.m.setHorizontalHeaderLabels(["Wzorcowanie ważne do", "Miernik", "Numer seryjny", "Typ"])
        self.m.horizontalHeader().setStretchLastSection(True); self.m.setEditTriggers(QAbstractItemView.NoEditTriggers)
        lay.addWidget(self.m, 1)
        bb = QDialogButtonBox(QDialogButtonBox.Close); bb.rejected.connect(self.reject); lay.addWidget(bb)
        self.odswiez()

    def odswiez(self):
        dzis = q2s(QDate.currentDate())
        rows = terminy_badan(self.db, self.dni.value())
        self.t.setRowCount(len(rows))
        for i, r in enumerate(rows):
            for j, k in enumerate(["nastepne", "numer", "zlec_nazwa", "obiekt_nazwa", "lokalizacja", "z_tel", "z_mail"]):
                tekst = fmt_data(r[k]) if k == "nastepne" else (r[k] or "")
                it = QTableWidgetItem(tekst); it.setData(Qt.UserRole, r["id"])
                if r["nastepne"] < dzis:
                    it.setForeground(QBrush(QColor("#C00000")))
                self.t.setItem(i, j, it)
        mi = mierniki_do_wzorcowania(self.db, self.dni.value())
        self.m.setRowCount(len(mi))
        for i, r in enumerate(mi):
            for j, k in enumerate(["wazny_do", "nazwa", "numer", "typ"]):
                it = QTableWidgetItem(fmt_data(r[k]) if k == "wazny_do" else (r[k] or ""))
                if r["wazny_do"] < dzis:
                    it.setForeground(QBrush(QColor("#C00000")))
                self.m.setItem(i, j, it)

    def otworz(self, idx):
        it = self.t.item(idx.row(), 0)
        gl = self.parent()
        if it and hasattr(gl, "otworz_protokol"):
            self.accept(); gl.otworz_protokol(it.data(Qt.UserRole))

# ============================================================ OKNO GŁÓWNE

class DialogOpcjiProgramu(QDialog):
    def __init__(self, rodzic, ust):
        super().__init__(rodzic)
        self.setWindowTitle("Opcje programu")
        self.setMinimumWidth(560)
        lay = QVBoxLayout(self)

        gb_auto = QGroupBox("Autozapis i kopie zapasowe")
        fa = QFormLayout(gb_auto)
        self.chk_autozapis = QCheckBox("Włącz automatyczny zapis otwartych protokołów w tle")
        self.chk_autozapis.setChecked(bool(ust.get("autozapis_wl", False)))
        self.sp_interwal = QSpinBox()
        self.sp_interwal.setRange(1, 120)
        self.sp_interwal.setSuffix(" min")
        self.sp_interwal.setValue(int(ust.get("autozapis_min", 2)))
        self.sp_interwal.setEnabled(self.chk_autozapis.isChecked())
        self.chk_autozapis.toggled.connect(self.sp_interwal.setEnabled)
        fa.addRow(self.chk_autozapis)
        fa.addRow("Częstotliwość autozapisu:", self.sp_interwal)

        self.chk_autokopia = QCheckBox("Twórz kopię zapasową bazy przy zamykaniu programu")
        self.chk_autokopia.setChecked(bool(ust.get("autokopia_zamykanie", True)))
        fa.addRow(self.chk_autokopia)
        hk = QHBoxLayout()
        self.ed_kopie = QLineEdit(ust.get("folder_kopii", "")); self.ed_kopie.setPlaceholderText("domyślnie: folder „Kopie” obok bazy")
        hk.addWidget(self.ed_kopie, 1)
        def wybierz():
            d = QFileDialog.getExistingDirectory(self, "Folder kopii zapasowych", self.ed_kopie.text() or os.path.expanduser("~"))
            if d:
                self.ed_kopie.setText(d)
        hk.addWidget(btn("Wybierz…", wybierz, QStyle.SP_DirOpenIcon))
        fa.addRow("Folder kopii:", hk)
        fa.addRow(QLabel("<i>Kopie nie są usuwane – stare usuwasz sam.</i>"))
        lay.addWidget(gb_auto)

        gb_prot = QGroupBox("Nowe protokoły i dane użytkownika")
        fp = QFormLayout(gb_prot)
        self.ed_uzyt = QLineEdit(ust.get("uzytkownik", ""))
        self.ed_uzyt.setPlaceholderText("Imię i nazwisko")
        self.sp_lata = QSpinBox()
        self.sp_lata.setRange(0, 20)
        self.sp_lata.setSpecialValueText("Brak (puste)")
        self.sp_lata.setSuffix(" lat")
        self.sp_lata.setValue(int(ust.get("domyslne_lata_badan", 5)))
        fp.addRow("Utworzony przez:", self.ed_uzyt)
        fp.addRow("Domyślny termin następnego badania:", self.sp_lata)
        lay.addWidget(gb_prot)

        gb_dr = QGroupBox("Wydruk protokołów")
        fd = QVBoxLayout(gb_dr)
        fd.addWidget(QLabel("Co drukować, od nowej strony, numeracja, układ wyników – domyślnie dla wszystkich protokołów.", wordWrap=True))
        fd.addWidget(btn("Ustawienia wydruku…", self.ustaw_druk, QStyle.SP_FileDialogDetailedView))
        self.chk_kontrola = QCheckBox("Sprawdzaj protokół przed wydrukiem i zapisem PDF")
        self.chk_kontrola.setToolTip("Ostrzega o brakach: puste wyniki, brak oceny lub orzeczenia, brak mierników, nieważne wzorcowanie")
        self.chk_kontrola.setChecked(bool(ust.get("kontrola_druku", True))); fd.addWidget(self.chk_kontrola)
        lay.addWidget(gb_dr)

        gb_pr = QGroupBox("Przypomnienia przy uruchomieniu (raz dziennie)")
        fp2 = QFormLayout(gb_pr)
        self.chk_przyp = QCheckBox("Pokazuj zbliżające się badania i wzorcowania mierników")
        self.chk_przyp.setChecked(bool(ust.get("przypomnienia", True))); fp2.addRow(self.chk_przyp)
        self.sp_przyp = QSpinBox(); self.sp_przyp.setRange(1, 365); self.sp_przyp.setSuffix(" dni")
        self.sp_przyp.setValue(int(ust.get("przyp_dni", 30))); fp2.addRow("Z wyprzedzeniem:", self.sp_przyp)
        lay.addWidget(gb_pr)

        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def ustaw_druk(self):
        db = getattr(self.parent(), "db", None)
        if db is None:
            return
        d = DialogOpcjiDruku(self, druk_programu(db), db, programu=True)
        if d.exec():
            dd = druk_programu(db); dd.update(d.wynik())
            db.x("INSERT OR REPLACE INTO meta VALUES('druk_domyslny', ?)", (json.dumps(dd),))

    def wynik(self):
        return {
            "autozapis_wl": self.chk_autozapis.isChecked(),
            "autozapis_min": self.sp_interwal.value(),
            "autokopia_zamykanie": self.chk_autokopia.isChecked(),
            "folder_kopii": self.ed_kopie.text().strip(),
            "uzytkownik": self.ed_uzyt.text().strip(),
            "domyslne_lata_badan": self.sp_lata.value(),
            "kontrola_druku": self.chk_kontrola.isChecked(),
            "przypomnienia": self.chk_przyp.isChecked(),
            "przyp_dni": self.sp_przyp.value(),
        }

class Glowne(QMainWindow):
    def __init__(self):
        super().__init__()
        self.ust = wczytaj_ustawienia()
        sciezka = self.ust.get("baza") or domyslna_baza()
        self.db = Baza(sciezka)
        self.ust["baza"] = sciezka; zapisz_ustawienia(self.ust)
        self.setWindowTitle(f"{APP} {WERSJA}")
        self.resize(1450, 860)
        mb = self.menuBar()
        m = mb.addMenu("Kartoteki")
        m.addAction("Kartoteka protokołów", lambda: self.karty.setCurrentIndex(0))
        m.addAction("Zleceniodawcy i obiekty", lambda: OknoZleceniodawcy(self, self.db).exec())
        m.addSeparator()
        m.addAction("Zabezpieczenia", lambda: OknoZabezpieczen(self, self.db).exec())
        m.addAction("Mierniki", lambda: OknoKartoteki(self, self.db, "mierniki").exec())
        m.addAction("Wykonawcy pomiarów", lambda: OknoWykonawcow(self, self.db).exec())
        m.addAction("Nazwy obwodów", lambda: OknoObwodow(self, self.db).exec())
        m.addAction("Wzory pomieszczeń", lambda: OknoWzorow(self, self.db).exec())
        for k in ["orzeczenia", "rodzaje", "szablony"]:
            m.addAction(KARTOTEKI[k][0], lambda k=k: OknoKartoteki(self, self.db, k).exec())
        m.addSeparator()
        m.addAction("Alarmy – badania i wzorcowania mierników", lambda: OknoAlarmow(self, self.db).exec())
        n = mb.addMenu("Narzędzia")
        n.addAction("Opcje programu…", self.opcje_programu)
        n.addSeparator()
        n.addAction("Kopia zapasowa bazy…", self.kopia)
        n.addAction("Przywróć z kopii zapasowej…", self.przywroc_kopie)
        n.addAction("Otwórz folder kopii", self.otworz_folder_kopii)
        n.addSeparator()
        n.addAction("Wczytaj bazę danych (np. z OneDrive)…", self.otworz_baze)
        n.addAction("Przenieś bazę danych (np. na OneDrive)…", self.miejsce_bazy)
        n.addSeparator()
        n.addAction("Aktualność norm (katalog PKN)…", self.okno_norm)
        p = mb.addMenu("Pomoc")
        p.addAction("Aktualizuj", lambda: self.aktualizacje(False))
        p.addAction("O programie", lambda: QMessageBox.about(self, APP, f"{APP} {WERSJA}\nProtokoły z pomiarów elektrycznych.\n\nBaza: {self.db.sciezka}"))
        tb = self.addToolBar("Kartoteki"); tb.setIconSize(QSize(28, 28)); tb.setToolButtonStyle(Qt.ToolButtonTextUnderIcon)
        st = self.style()
        for tekst, ik, slot in [("Kartoteka protokołów", QStyle.SP_FileDialogListView, lambda: self.karty.setCurrentIndex(0)),
                                ("Zleceniodawcy i obiekty", QStyle.SP_DirHomeIcon, lambda: OknoZleceniodawcy(self, self.db).exec()),
                                ("Zabezpieczenia", QStyle.SP_DriveHDIcon, lambda: OknoZabezpieczen(self, self.db).exec()),
                                ("Mierniki", QStyle.SP_ComputerIcon, lambda: OknoKartoteki(self, self.db, "mierniki").exec()),
                                ("Wykonawcy", QStyle.SP_DirOpenIcon, lambda: OknoWykonawcow(self, self.db).exec()),
                                ("Obwody", QStyle.SP_FileDialogDetailedView, lambda: OknoObwodow(self, self.db).exec()),
                                ("Orzeczenia", QStyle.SP_MessageBoxInformation, lambda: OknoKartoteki(self, self.db, "orzeczenia").exec()),
                                ("Szablony", QStyle.SP_FileDialogContentsView, lambda: OknoKartoteki(self, self.db, "szablony").exec()),
                                ("Alarmy", QStyle.SP_MessageBoxWarning, lambda: OknoAlarmow(self, self.db).exec())]:
            a = QAction(st.standardIcon(ik), tekst, self); a.triggered.connect(slot); tb.addAction(a)
        tb.addSeparator()
        a_opcje = QAction(st.standardIcon(QStyle.SP_FileDialogDetailedView), "Opcje", self)
        a_opcje.setToolTip("Opcje programu (autozapis, kopie zapasowe, domyślny termin badań)")
        a_opcje.triggered.connect(self.opcje_programu); tb.addAction(a_opcje)
        self.b_akt = QAction(st.standardIcon(QStyle.SP_BrowserReload), "Aktualizuj", self)
        self.b_akt.triggered.connect(lambda: self.aktualizacje(False)); tb.addAction(self.b_akt)
        self._sygnal = _Sygnal(); self._sygnal.gotowe.connect(lambda: self.aktualizacje(True))
        QTimer.singleShot(3000, lambda: threading.Thread(target=self._sprawdz_w_tle, daemon=True).start())
        self._sygnal_normy = _Sygnal(); self._sygnal_normy.gotowe.connect(self._pokaz_info_normy)
        QTimer.singleShot(8000, self._normy_co_miesiac)
        QTimer.singleShot(2500, self._przypomnienia)
        self.karty = QTabWidget(); self.karty.setTabsClosable(True); self.karty.tabCloseRequested.connect(self.zamknij_idx)
        self.lista = ListaProtokolow(self, self.db)
        self.karty.addTab(self.lista, "Kartoteka protokołów")
        self.karty.tabBar().setTabButton(0, self.karty.tabBar().ButtonPosition.RightSide, None)
        self.setCentralWidget(self.karty)
        self.statusBar().showMessage(f"Baza danych: {self.db.sciezka}")
        self._timer_autozapis = QTimer(self)
        self._timer_autozapis.timeout.connect(self._wykonaj_autozapis)
        self._konfiguruj_autozapis()

    def _normy_co_miesiac(self):
        """Raz na 30 dni sprawdza normy w tle. Jeśli poprzednio nie wszystkie się sprawdziły (PKN odciął), dokańcza je –
        najwyżej raz dziennie. Wyniki zapisuje po każdej normie."""
        u = wczytaj_ustawienia()
        dzis = datetime.date.today().isoformat()
        stare = u.get("normy_wyniki", [])
        wszystkie = sorted(normy_z_szablonow(self.db).items())
        if not wszystkie:
            return
        niesprawdzone = {x[0] for x in stare if x[2] in STANY_NIESPRAWDZONE}
        d = u.get("normy_data")
        try:
            pora = not d or (datetime.date.today() - datetime.date.fromisoformat(d)).days >= 30
        except ValueError:
            pora = True
        if pora:
            lista, zostaw = wszystkie, []
        elif niesprawdzone and stare:
            lista = [x for x in wszystkie if x[0] in niesprawdzone or x[0] not in {y[0] for y in stare}]
            zostaw = [x for x in stare if x[2] not in STANY_NIESPRAWDZONE]
        else:
            return
        if u.get("normy_proba") == dzis or not lista:
            return  # dziś już próbowano – nie pytaj PKN przy każdym uruchomieniu
        u["normy_proba"] = dzis; zapisz_ustawienia(u)
        nowe = []

        def po_normie(n, w):
            nowe.append(tuple(w))
            zapisz_wyniki_norm(scal_wyniki_norm(zostaw, nowe, wszystkie), data=pora)

        def praca():
            sprawdz_liste_norm(lista, po_normie=po_normie)
            if do_poprawienia(nowe):
                self._sygnal_normy.gotowe.emit()
        threading.Thread(target=praca, daemon=True).start()

    def _pokaz_info_normy(self):
        n = do_poprawienia(wczytaj_ustawienia().get("normy_wyniki", []))
        self.statusBar().showMessage(f"Normy do sprawdzenia w szablonach: {n} – Narzędzia → Aktualność norm (katalog PKN)")
        if pytaj(self, f"Sprawdzono normy w katalogu PKN: {n} ma nowsze wydanie albo jest wycofana.\n\nPokazać listę?"):
            self.okno_norm()

    def _przypomnienia(self):
        """Raz dziennie przy starcie: badania u klientów i wzorcowania mierników, których termin się zbliża."""
        u = wczytaj_ustawienia()
        dzis = datetime.date.today().isoformat()
        if not u.get("przypomnienia", True) or u.get("przyp_data") == dzis:
            return
        u["przyp_data"] = dzis; zapisz_ustawienia(u)
        dni = int(u.get("przyp_dni", 30))
        bad, mier = terminy_badan(self.db, dni), mierniki_do_wzorcowania(self.db, dni)
        if not bad and not mier:
            return
        linie = []
        for r in bad[:10]:
            kontakt = ", ".join(x for x in (r["z_tel"], r["z_mail"]) if x)
            linie.append(f"• {fmt_data(r['nastepne'])} – {r['zlec_nazwa'] or ''}, {r['lokalizacja'] or r['obiekt_nazwa'] or ''}"
                         + (f"  ({kontakt})" if kontakt else ""))
        if len(bad) > 10:
            linie.append(f"  … i jeszcze {len(bad) - 10}")
        if mier:
            linie.append("")
            linie += [f"• Miernik {m['nazwa']} (nr {m['numer']}) – wzorcowanie ważne do {fmt_data(m['wazny_do'])}" for m in mier]
        mb = QMessageBox(self); mb.setWindowTitle(APP); mb.setIcon(QMessageBox.Information)
        mb.setText(f"<b>Przypomnienie – terminy w ciągu {dni} dni:</b> badania u klientów: {len(bad)}, wzorcowania mierników: {len(mier)}")
        mb.setInformativeText("\n".join(linie))
        b = mb.addButton("Pokaż Alarmy", QMessageBox.AcceptRole); mb.addButton("Zamknij", QMessageBox.RejectRole)
        mb.exec()
        if mb.clickedButton() == b:
            OknoAlarmow(self, self.db).exec()

    def okno_norm(self):
        """Okno norm nie blokuje programu – sprawdzanie idzie w tle, a Ty możesz w tym czasie pisać protokoły."""
        o = getattr(self, "_okno_norm", None)
        if o is not None and o.isVisible():
            o.raise_(); o.activateWindow(); return
        self._okno_norm = OknoAktualnosciNorm(self, self.db)
        self._okno_norm.setModal(False)
        self._okno_norm.show()

    def _sprawdz_w_tle(self):
        try:
            if wersja_krotka(najnowsze_wydanie().get("tag_name")) > wersja_krotka(WERSJA):
                self._sygnal.gotowe.emit()
        except Exception:
            pass

    def dodaj_karte(self, w, tytul):
        i = self.karty.addTab(w, tytul); self.karty.setCurrentIndex(i)

    def otworz_protokol(self, pid):
        for i in range(self.karty.count()):
            w = self.karty.widget(i)
            if isinstance(w, EdycjaProtokolu) and w.pid == pid:
                self.karty.setCurrentIndex(i); return
        ed = EdycjaProtokolu(self, self.db, pid)
        self.dodaj_karte(ed, ed.tytul_karty())

    def odswiez_tytul(self, ed):
        i = self.karty.indexOf(ed)
        if i >= 0:
            self.karty.setTabText(i, ed.tytul_karty())

    def zamknij_idx(self, i):
        if i > 0:
            self.zamknij_karte(self.karty.widget(i))

    def zamknij_karte(self, w):
        if isinstance(w, EdycjaProtokolu) and not w.czy_mozna_zamknac():
            return
        i = self.karty.indexOf(w)
        if i > 0:
            self.karty.removeTab(i); w.deleteLater()

    def zamknij_protokol(self, pid, pytaj_o_zapis=True):
        for i in range(self.karty.count() - 1, 0, -1):
            w = self.karty.widget(i)
            if isinstance(w, EdycjaProtokolu) and w.pid == pid:
                self.karty.removeTab(i); w.deleteLater()

    def closeEvent(self, ev):
        if getattr(self, "_bez_pytania", False):
            ev.accept(); return
        for i in range(self.karty.count() - 1, 0, -1):
            w = self.karty.widget(i)
            if isinstance(w, EdycjaProtokolu) and not w.czy_mozna_zamknac():
                ev.ignore(); return
        if self.ust.get("autokopia_zamykanie", True):
            try:
                self.auto_kopia()
            except Exception:
                pass
        ev.accept()

    def auto_kopia(self):
        """Kopia bazy przy zamykaniu – jeden plik na dzień, w folderze z Opcji (albo „Kopie” obok bazy). Niczego nie usuwa."""
        d = wczytaj_ustawienia().get("folder_kopii") or os.path.join(os.path.dirname(self.db.sciezka), "Kopie")
        os.makedirs(d, exist_ok=True)
        cel = os.path.join(d, "protokoly_" + datetime.date.today().isoformat() + ".db")
        self.db.c.commit()
        shutil.copy2(self.db.sciezka, cel)

    def kopia(self):
        s, _ = QFileDialog.getSaveFileName(self, "Kopia zapasowa", f"protokoly_kopia_{datetime.date.today()}.db", "Baza (*.db)")
        if s:
            self.db.c.commit(); shutil.copy2(self.db.sciezka, s)
            QMessageBox.information(self, APP, "Kopia zapisana.")

    def miejsce_bazy(self):
        from PySide6.QtWidgets import QRadioButton
        lok = os.path.dirname(domyslna_baza())
        od = folder_onedrive()
        d = QDialog(self); d.setWindowTitle("Miejsce bazy danych"); lay = QVBoxLayout(d)
        lay.addWidget(QLabel(f"Obecnie baza jest tutaj:\n{self.db.sciezka}\n\nGdzie ma być?"))
        r1 = QRadioButton(f"Lokalnie – {lok}")
        r2 = QRadioButton(f"OneDrive – {os.path.join(od, 'ProtokolyPomiarow') if od else 'nie znaleziono OneDrive na tym komputerze'}")
        r2.setEnabled(bool(od))
        (r2 if od and os.path.normcase(self.db.sciezka).startswith(os.path.normcase(od)) else r1).setChecked(True)
        lay.addWidget(r1); lay.addWidget(r2)
        lay.addWidget(QLabel("Baza i kopie zapasowe zostaną skopiowane w nowe miejsce, a stara baza zostanie jako zapas.\n"
                             "Jeśli w nowym miejscu jest już baza (np. z innego komputera), program zapyta, której użyć."))
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel); bb.accepted.connect(d.accept); bb.rejected.connect(d.reject); lay.addWidget(bb)
        if not d.exec():
            return
        katalog = os.path.join(od, "ProtokolyPomiarow") if r2.isChecked() else lok
        cel = os.path.join(katalog, "protokoly.db")
        if os.path.normcase(os.path.abspath(cel)) == os.path.normcase(os.path.abspath(self.db.sciezka)):
            return
        for i in range(self.karty.count() - 1, 0, -1):
            w = self.karty.widget(i)
            if isinstance(w, EdycjaProtokolu) and not w.czy_mozna_zamknac():
                return
            self.karty.removeTab(i); w.deleteLater()
        os.makedirs(katalog, exist_ok=True)
        self.db.c.commit()
        kopiuj = True
        if os.path.exists(cel):
            kopiuj = not pytaj(self, "W nowym miejscu jest już baza danych.\n\nTak = użyj tamtej bazy\nNie = zastąp ją obecną bazą")
        if kopiuj:
            if os.path.exists(cel):
                shutil.copy2(cel, cel + f".zastapiona_{datetime.date.today()}.db")
            shutil.copy2(self.db.sciezka, cel)
            stare = os.path.join(os.path.dirname(self.db.sciezka), "Kopie")
            if os.path.isdir(stare):
                shutil.copytree(stare, os.path.join(katalog, "Kopie"), dirs_exist_ok=True)
        self.przelacz_baze(cel)
        QMessageBox.information(self, APP, f"Baza danych jest teraz tutaj:\n{cel}")

    def przelacz_baze(self, cel):
        self.db.c.close()
        self.db = Baza(cel)
        self.ust["baza"] = cel; zapisz_ustawienia(self.ust)
        self.lista.db = self.db; self.lista.odswiez()
        self.statusBar().showMessage(f"Baza danych: {self.db.sciezka}")


    def folder_kopii(self):
        return wczytaj_ustawienia().get("folder_kopii") or os.path.join(os.path.dirname(self.db.sciezka), "Kopie")

    def otworz_folder_kopii(self):
        d = self.folder_kopii()
        os.makedirs(d, exist_ok=True)
        from PySide6.QtGui import QDesktopServices
        from PySide6.QtCore import QUrl
        QDesktopServices.openUrl(QUrl.fromLocalFile(d))

    def baza_danych(self):
        m = QMessageBox(self); m.setWindowTitle(APP); m.setIcon(QMessageBox.Question)
        m.setText(f"<b>Baza danych:</b><br>{html.escape(self.db.sciezka)}")
        m.setInformativeText("• Przenieś obecną bazę – kopiuje tę bazę w nowe miejsce (np. na OneDrive) i od teraz używa jej tam.\n"
                             "• Otwórz istniejącą bazę – używa bazy, która już gdzieś jest (np. na OneDrive z innego komputera). "
                             "Obecna baza zostaje nietknięta.")
        b1 = m.addButton("Przenieś obecną bazę…", QMessageBox.AcceptRole)
        b2 = m.addButton("Otwórz istniejącą bazę…", QMessageBox.AcceptRole)
        m.addButton("Anuluj", QMessageBox.RejectRole)
        m.exec()
        if m.clickedButton() == b1:
            self.miejsce_bazy()
        elif m.clickedButton() == b2:
            self.otworz_baze()

    def otworz_baze(self):
        """Wybór istniejącego pliku bazy (np. na OneDrive) – bez kopiowania; program uruchamia się ponownie."""
        od = folder_onedrive()
        start = next((x for x in (os.path.join(od, "ProtokolyPomiarow") if od else "", od or "") if x and os.path.isdir(x)),
                     os.path.dirname(self.db.sciezka))
        s, _ = QFileDialog.getOpenFileName(self, "Wczytaj bazę danych – wskaż plik protokoly.db", start, "Baza (*.db)")
        if not s or os.path.normcase(os.path.abspath(s)) == os.path.normcase(os.path.abspath(self.db.sciezka)):
            return
        try:
            import sqlite3
            t = sqlite3.connect(s); n = t.execute("SELECT count(*) FROM protokoly").fetchone()[0]; t.close()
        except Exception:
            QMessageBox.warning(self, APP, "Ten plik nie jest bazą programu (albo jest uszkodzony)."); return
        if not pytaj(self, f"Wczytać bazę:\n{s}\n(protokołów: {n})?\n\nObecna baza zostaje bez zmian. Program uruchomi się ponownie."):
            return
        for i in range(self.karty.count() - 1, 0, -1):
            w = self.karty.widget(i)
            if isinstance(w, EdycjaProtokolu) and not w.czy_mozna_zamknac():
                return
        self.db.c.commit()
        self.ust["baza"] = s; zapisz_ustawienia(self.ust)
        self._bez_pytania = True
        from PySide6.QtCore import QProcess
        QProcess.startDetached(sys.executable, sys.argv[1:] if getattr(sys, "frozen", False) else sys.argv)
        QApplication.quit()

    def przywroc_kopie(self):
        """Zastępuje bazę wybraną kopią. Przed podmianą zapisuje kopię obecnej bazy – nic nie przepada."""
        d = self.folder_kopii()
        s, _ = QFileDialog.getOpenFileName(self, "Wybierz kopię do przywrócenia", d if os.path.isdir(d) else os.path.dirname(self.db.sciezka),
                                           "Baza (*.db)")
        if not s:
            return
        if os.path.abspath(s) == os.path.abspath(self.db.sciezka):
            QMessageBox.information(self, APP, "To jest obecnie używana baza – wybierz plik kopii."); return
        try:
            import sqlite3
            t = sqlite3.connect(s); n = t.execute("SELECT count(*) FROM protokoly").fetchone()[0]; t.close()
        except Exception:
            QMessageBox.warning(self, APP, "Ten plik nie jest bazą programu (albo jest uszkodzony)."); return
        if not pytaj(self, f"Przywrócić bazę z kopii:\n{os.path.basename(s)}  (protokołów: {n})?\n\n"
                           "Obecna baza zostanie najpierw zapisana jako kopia „…_przed_przywroceniem”, więc niczego nie stracisz.\n"
                           "Program uruchomi się ponownie."):
            return
        for i in range(self.karty.count() - 1, 0, -1):
            w = self.karty.widget(i)
            if isinstance(w, EdycjaProtokolu) and not w.czy_mozna_zamknac():
                return
        os.makedirs(d, exist_ok=True)
        self.db.c.commit()
        shutil.copy2(self.db.sciezka, os.path.join(d, "protokoly_" + datetime.datetime.now().strftime("%Y-%m-%d_%H%M") + "_przed_przywroceniem.db"))
        self.db.c.close()
        shutil.copy2(s, self.db.sciezka)
        self._bez_pytania = True
        from PySide6.QtCore import QProcess
        QProcess.startDetached(sys.executable, sys.argv[1:] if getattr(sys, "frozen", False) else sys.argv)
        QApplication.quit()

    def zmien_baze(self):
        s, _ = QFileDialog.getSaveFileName(self, "Wskaż plik bazy (istniejący lub nowy)", self.db.sciezka, "Baza (*.db)",
                                           options=QFileDialog.DontConfirmOverwrite)
        if s:
            if not os.path.exists(s) and pytaj(self, "Ten plik nie istnieje. Przenieść obecną bazę w to miejsce?\n(Nie = utwórz nową, pustą bazę)"):
                self.db.c.commit(); shutil.copy2(self.db.sciezka, s)
            self.ust["baza"] = s; zapisz_ustawienia(self.ust)
            QMessageBox.information(self, APP, "Uruchom program ponownie, aby użyć nowej lokalizacji bazy.")

    def _konfiguruj_autozapis(self):
        self.ust = wczytaj_ustawienia()
        if self.ust.get("autozapis_wl", False):
            minuty = max(1, int(self.ust.get("autozapis_min", 2)))
            self._timer_autozapis.start(minuty * 60 * 1000)
        else:
            self._timer_autozapis.stop()

    def _wykonaj_autozapis(self):
        if not self.ust.get("autozapis_wl", False):
            return
        # Nie przerywaj, jeśli otwarte jest jakiekolwiek okno modalne (dialog)
        if QApplication.activeModalWidget() is not None:
            return
        zapisane = 0
        for i in range(1, self.karty.count()):
            w = self.karty.widget(i)
            if isinstance(w, EdycjaProtokolu) and w.zmiany:
                if w.zapisz():
                    zapisane += 1
        if zapisane:
            czas = datetime.datetime.now().strftime("%H:%M:%S")
            self.statusBar().showMessage(f"Autozapis wykonany ({czas}) – baza: {self.db.sciezka}", 5000)

    def opcje_programu(self):
        self.ust = wczytaj_ustawienia()
        d = DialogOpcjiProgramu(self, self.ust)
        if d.exec():
            self.ust.update(d.wynik())
            zapisz_ustawienia(self.ust)
            self._konfiguruj_autozapis()

    def uzytkownik(self):
        t, ok = QInputDialog.getText(self, APP, "Imię i nazwisko (kolumna „Utworzony przez”):", text=self.ust.get("uzytkownik", ""))
        if ok:
            self.ust["uzytkownik"] = t.strip(); zapisz_ustawienia(self.ust)

    def aktualizacje(self, cicho=False):
        try:
            rel = najnowsze_wydanie()
        except Exception as ex:
            if not cicho:
                QMessageBox.warning(self, APP, f"Nie udało się sprawdzić aktualizacji (brak internetu?).\n{ex}")
            return
        nowa = rel.get("tag_name", "").lstrip("v")
        if wersja_krotka(nowa) <= wersja_krotka(WERSJA):
            if not cicho:
                QMessageBox.information(self, APP, f"Masz najnowszą wersję ({WERSJA}).")
            return
        if cicho:
            self.b_akt.setText(f"Aktualizuj  (nowa: {nowa})")
            self.statusBar().showMessage(f"Dostępna nowa wersja {nowa} – kliknij „Aktualizuj” na pasku u góry.")
            return
        if not pytaj(self, f"Dostępna jest nowa wersja {nowa} (masz {WERSJA}).\n\nPobrać i zainstalować teraz?\n"
                           "Program zamknie się na chwilę i uruchomi ponownie. Twoje protokoły zostają bez zmian."):
            return
        url = next((a["browser_download_url"] for a in rel.get("assets", []) if a.get("name") == INSTALATOR), None)
        if not url:
            QMessageBox.warning(self, APP, "W najnowszym wydaniu nie ma instalatora. Spróbuj za kilka minut."); return
        # zamknij otwarte protokoły (z pytaniem o zapis)
        for i in range(self.karty.count() - 1, 0, -1):
            w = self.karty.widget(i)
            if isinstance(w, EdycjaProtokolu) and not w.czy_mozna_zamknac():
                return
        cel = os.path.join(tempfile.gettempdir(), INSTALATOR)
        pd = QProgressDialog("Pobieranie aktualizacji…", "Anuluj", 0, 100, self)
        pd.setWindowTitle(APP); pd.setWindowModality(Qt.WindowModal); pd.setMinimumDuration(0)
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "ProtokolyPomiarow"})
            with urllib.request.urlopen(req, timeout=60) as r, open(cel, "wb") as f:
                razem = int(r.headers.get("Content-Length") or 0); mam = 0
                while True:
                    kaw = r.read(256 * 1024)
                    if not kaw:
                        break
                    f.write(kaw); mam += len(kaw)
                    if razem:
                        pd.setValue(int(mam * 100 / razem))
                    QApplication.processEvents()
                    if pd.wasCanceled():
                        return
            pd.setValue(100)
        except Exception as ex:
            pd.close(); QMessageBox.warning(self, APP, f"Nie udało się pobrać aktualizacji.\n{ex}"); return
        try:
            self.auto_kopia()
        except Exception:
            pass
        self.db.c.commit()
        subprocess.Popen([cel, "/SILENT", "/SUPPRESSMSGBOXES", "/NORESTART", "/CLOSEAPPLICATIONS"])
        self._bez_pytania = True
        QApplication.quit()


# ============================================================ AKTUALNOŚĆ NORM (katalog PKN)
WZOR_NORMY = re.compile(r"(PN(?:-[A-Z]+)+(?: IEC)? ?\d+(?:-\d+)*(?: ?S\d+)?)(?::(\d{4})(?:-(\d{2}))?)?")  # „S2” – np. PN-HD 308 S2


def normy_z_szablonow(db):
    """Numery norm z szablonów: {numer bez roku: wydanie z szablonu albo ''}."""
    wynik = {}
    for r in db.q("SELECT tresc FROM szablony"):
        for m in WZOR_NORMY.finditer(r["tresc"] or ""):
            nr = m.group(1).strip()
            wyd = (m.group(2) or "") + ("-" + m.group(3) if m.group(3) else "")
            if nr.count("-") < 2 and not re.search(r"\d{3,}", nr):
                continue
            if nr not in wynik or (wyd and wyd > wynik[nr]):
                wynik[nr] = wyd
    return wynik


def url_normy_pkn(nr):
    import urllib.parse
    return "https://sklep.pkn.pl/catalogsearch/result/?q=" + urllib.parse.quote(nr)


def pobierz_strone_pkn(url, timeout=10):
    """Pobiera stronę katalogu PKN. Zwraca (tekst, None) albo (None, opis błędu).
    Certyfikat sprawdzany jest przez system Windows (pakiet truststore – tak jak w przeglądarce), a gdy go nie ma,
    przez zbiór certyfikatów certifi albo domyślny zbiór Pythona."""
    import ssl
    import urllib.error
    hdr = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) ProtokolyPomiarow", "Accept-Language": "pl,en;q=0.5"}
    konteksty = []
    try:
        import truststore
        konteksty.append(truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT))
    except Exception:
        pass
    try:
        import certifi
        konteksty.append(ssl.create_default_context(cafile=certifi.where()))
    except Exception:
        pass
    konteksty.append(None)
    ostatni = ""
    for ctx in konteksty:
        try:
            req = urllib.request.Request(url, headers=hdr)
            with urllib.request.urlopen(req, timeout=timeout, context=ctx) as r:
                return r.read().decode("utf-8", "replace"), None
        except urllib.error.HTTPError as ex:
            return None, f"serwer odpowiedział błędem {ex.code}"
        except Exception as ex:
            ostatni = str(getattr(ex, "reason", "") or ex)
            if "CERTIFICATE" not in ostatni.upper():
                break  # przekroczony czas, brak sieci itp. – inny zbiór certyfikatów nic nie da
    if "timed out" in ostatni.lower():
        ostatni += " – serwer PKN nie odpowiada programowi (sprawdź w przeglądarce: dwuklik na normę)"
    return None, ostatni or "brak połączenia"


def sprawdz_norme(nr, wydanie, timeout=10):
    """Szuka normy w katalogu PKN i zwraca (stan, opis). Stan: ok / nowsza / wycofana / brak / blad."""
    url = url_normy_pkn(nr)
    surowe, blad = pobierz_strone_pkn(url, timeout)
    if surowe is None:
        return "blad", f"nie udało się połączyć z katalogiem PKN: {blad}"
    tekst = html.unescape(re.sub(r"<[^>]+>", " ", surowe))
    tekst = re.sub(r"[\u2010\u2011\u2012\u2013]", "-", tekst)
    tekst = re.sub(r"\s+", " ", tekst)
    wzor = re.escape(nr).replace("\\ ", " ?").replace("\\-", "-") + r":(\d{4})(?:-(\d{2}))?(?![\d-]*\d)"
    wyd = set()
    for m in re.finditer(wzor, tekst):
        wyd.add(m.group(1) + ("-" + m.group(2) if m.group(2) else ""))
    if not wyd:
        # zapis całej serii (np. „PN-HD 60364”, „PN-EN 61557”) – w katalogu są tylko jej części (-1, -4-41…)
        if re.search(re.escape(nr).replace("\\ ", " ?").replace("\\-", "-") + r"-\d+[\d-]*:\d{4}", tekst):
            return "seria", "zapis całej serii (bez numeru części) – nie sprawdza się pojedynczo; aktualne są jej części"
        return "brak", "nie znaleziono w katalogu (sprawdź ręcznie na sklep.pkn.pl)"
    najnowsze = max(wyd)
    if not wydanie:
        # norma bez roku: program pamięta najnowsze wydanie z pierwszego sprawdzenia i ostrzega, gdy pojawi się nowsze
        u = wczytaj_ustawienia()
        znane = u.setdefault("normy_znane", {})
        pop = znane.get(nr)
        if not pop:
            znane[nr] = najnowsze; zapisz_ustawienia(u)
        elif najnowsze > pop:
            return "nowsza", f"w szablonie bez roku – pojawiło się nowe wydanie: {nr}:{najnowsze} (wcześniej najnowsze było {nr}:{pop})"
        return "info", f"w szablonie bez roku – najnowsze wydanie w katalogu: {nr}:{najnowsze}"
    if najnowsze > wydanie:
        return "nowsza", f"jest nowsze wydanie: {nr}:{najnowsze} (masz {nr}:{wydanie})"
    st = status_w_katalogu(tekst, nr, wydanie)
    if st is not None and st[0]:
        zast = st[1]
        return "wycofana", f"{nr}:{wydanie} – wycofana" + (f" i zastąpiona przez {zast}" if zast else " (w katalogu)")
    return "ok", "aktualna"


def status_w_katalogu(tekst, nr, wydanie):
    """Czyta status z wyników sklepu PKN – osobno dla każdej pozycji (każda kończy się „Dowiedz się więcej”).
    Pozycja: „PN-EN 60038:2011 - wersja angielska  Wycofana i zastąpiona przez PN-EN 60038:2012 …”.
    Zwraca (czy_wycofana, zastępca albo None) dla pozycji o tytule nr:wydanie, albo None, gdy jej nie ma.
    Wzmianki w „zastąpiona przez …” innych pozycji nie są brane jako tytuł."""
    wzor = re.escape(f"{nr}:{wydanie}").replace("\\ ", " ?").replace("\\-", "-") + r"(?![\d-]*\d)"
    wynik = None
    for blok in re.split(r"Dowiedz si[ęe] wi[ęe]cej", tekst):
        for m in re.finditer(wzor, blok):
            if re.search(r"przez\s*$", blok[max(0, m.start() - 12):m.start()], re.I):
                continue  # to tylko odnośnik „zastąpiona przez …”
            reszta = blok[m.end():]
            wyc = re.search(r"wycofan", reszta, re.I)
            if not wyc:
                return (False, None)  # choć jedna wersja (np. polska) jest aktualna
            z = re.search(r"zast[ąa]piona\s+przez\s+(" + WZOR_NORMY.pattern + r")", reszta, re.I)
            wynik = (True, z.group(1).strip() if z else None)
            break
    return wynik


PRZERWA_PKN = 20       # sekundy między zapytaniami – tempo człowieka szukającego norm
SONDA_PKN_MIN = 5      # co ile minut w czasie blokady sprawdzać (jednym lekkim zapytaniem), czy sklep już odpowiada
MAKS_BLOKADA_MIN = 120 # dłużej program nie czeka – reszta zostaje „nie sprawdzono”
OPIS_NIESPRAWDZONEJ = "nie sprawdzono – kliknij „Sprawdź pozostałe”; dwuklik otwiera normę w przeglądarce"
STANY_NIESPRAWDZONE = ("nie", "blad")
STANY_PONOW = ("nie", "blad", "brak")  # „Sprawdź pozostałe” sprawdza też jeszcze raz nieznalezione


def _spij(sekundy, czy_stop, co_sekunde=None):
    import time
    for k in range(int(sekundy * 10)):
        if czy_stop():
            return False
        if co_sekunde and k % 10 == 0:
            co_sekunde(int(sekundy - k / 10))
        time.sleep(0.1)
    return not czy_stop()


def pkn_odpowiada():
    """Jedno lekkie zapytanie o stronę główną sklepu – czy blokada już minęła."""
    tekst, blad = pobierz_strone_pkn("https://sklep.pkn.pl/", timeout=10)
    return tekst is not None


def wiedza_pkn():
    """Co program sam zmierzył: po ilu zapytaniach PKN blokuje i na jak długo (None = jeszcze nie wiadomo)."""
    u = wczytaj_ustawienia()
    return u.get("pkn_limit"), u.get("pkn_blokada_min")


def opis_wiedzy_pkn():
    lim, mn = wiedza_pkn()
    if not lim:
        return "PKN jeszcze nie blokował – program nie zna jego limitu."
    return f"Zmierzone: PKN blokuje po ok. {lim} zapytaniach" + (f" na ok. {mn} min." if mn else ".")


def sprawdz_liste_norm(lista, czy_stop=lambda: False, po_normie=None, na_stan=None):
    """Sprawdza normy po kolei, z przerwą między zapytaniami. Program sam uczy się limitu PKN:
    gdy sklep przestanie odpowiadać, zapamiętuje, po ilu zapytaniach to nastąpiło, co SONDA_PKN_MIN minut sprawdza
    stronę główną i mierzy, jak długo trwała blokada. Następnym razem robi przerwę, zanim dojdzie do limitu.
    Zwraca (wyniki, czy_zostały_niesprawdzone)."""
    import time
    stan = na_stan or (lambda t: None)
    wyniki, poddany, i = [], False, 0
    od_przerwy = 0          # zapytania od ostatniej dłuższej przerwy
    po_pauzie = False       # czy ostatnia seria zaczęła się po przerwie programu (a nie po zmierzonej blokadzie)
    pierwsze = True
    while i < len(lista):
        if czy_stop():
            break
        nr, wyd = lista[i]
        if poddany:
            w = (nr, wyd, "nie", OPIS_NIESPRAWDZONEJ)
        else:
            lim, mn = wiedza_pkn()
            if lim and mn and od_przerwy >= max(1, lim - 1):
                # przerwa, zanim PKN zablokuje – tyle, ile trwała zmierzona blokada (+ zapas)
                if not _spij((mn + 1) * 60, czy_stop, lambda r: stan(
                        f"Przerwa, żeby PKN nie zablokował (po {od_przerwy} normach) – sprawdzam dalej za {r // 60}:{r % 60:02d}.")):
                    break
                od_przerwy, pierwsze, po_pauzie = 0, True, True
            if not pierwsze and not _spij(PRZERWA_PKN, czy_stop):
                break
            pierwsze = False
            stan(f"Sprawdzam {nr}…")
            s_, opis = sprawdz_norme(nr, wyd)
            if s_ == "blad":
                # blokada: zapamiętaj limit i zmierz jej czas
                u = wczytaj_ustawienia()
                if po_pauzie and u.get("pkn_blokada_min"):
                    # mimo przerwy PKN zablokował – przerwa była za krótka (limitu nie zmniejszaj)
                    u["pkn_blokada_min"] = int(u["pkn_blokada_min"]) + 5
                elif od_przerwy:
                    u["pkn_limit"] = od_przerwy
                zapisz_ustawienia(u)
                start = time.time()
                odblok = False
                while (time.time() - start) / 60 < MAKS_BLOKADA_MIN:
                    if not _spij(SONDA_PKN_MIN * 60, czy_stop, lambda r: stan(
                            f"<b>PKN zablokował połączenie</b> (po {od_przerwy} normach) – trwa już "
                            f"{int((time.time() - start) // 60)} min; sprawdzę, czy minęła, za {r // 60}:{r % 60:02d}.")):
                        break
                    if pkn_odpowiada():
                        odblok = True
                        break
                if czy_stop():
                    break
                if odblok:
                    u = wczytaj_ustawienia()
                    zmierzone = max(1, round((time.time() - start) / 60) + 1)
                    u["pkn_blokada_min"] = max(zmierzone, int(u.get("pkn_blokada_min") or 0)) if po_pauzie else zmierzone
                    zapisz_ustawienia(u)
                    stan(f"PKN znowu odpowiada (blokada ok. {u['pkn_blokada_min']} min) – sprawdzam dalej.")
                    od_przerwy, pierwsze, po_pauzie = 0, True, False
                    continue  # ta sama norma jeszcze raz
                poddany = True
                w = (nr, wyd, "nie", OPIS_NIESPRAWDZONEJ)
            else:
                od_przerwy += 1
                w = (nr, wyd, s_, opis)
        wyniki.append(w)
        if po_normie:
            po_normie(len(wyniki), list(w))
        i += 1
    zostaly = poddany or len(wyniki) < len(lista)
    return wyniki, zostaly


def z_decyzjami(wyniki):
    """Normy, przy których wybrano „Zostaw tak”, nie są „do poprawienia” – dopóki PKN czegoś w nich nie zmieni
    (inny wynik niż w chwili decyzji = norma wraca na listę)."""
    zost = wczytaj_ustawienia().get("normy_zostaw", {})
    out = []
    for x in wyniki:
        x = tuple(x)
        if x[2] in ("nowsza", "wycofana") and zost.get(x[0]) == [x[1], x[2], x[3]]:
            x = (x[0], x[1], "zostaw", "zostawione (Twoja decyzja) – " + x[3])
        out.append(x)
    return out


def do_poprawienia(wyniki):
    return sum(1 for x in z_decyzjami(wyniki) if x[2] in ("nowsza", "wycofana"))


def scal_wyniki_norm(stare, nowe, wszystkie):
    """Łączy wyniki w kolejności listy norm z szablonów; normy niesprawdzone dostają opis „nie sprawdzono”."""
    d = {x[0]: tuple(x) for x in stare}
    d.update({x[0]: tuple(x) for x in nowe})
    return [d.get(nr) or (nr, wyd, "nie", OPIS_NIESPRAWDZONEJ) for nr, wyd in wszystkie]


class OknoAktualnosciNorm(QDialog):
    """Sprawdza normy z szablonów w katalogu PKN. Niczego nie zmienia – tylko pokazuje, co warto poprawić."""
    def __init__(self, rodzic, db, wyniki=None):
        super().__init__(rodzic)
        self.db = db
        self.setWindowTitle("Aktualność norm – katalog PKN")
        self.setWindowFlags(self.windowFlags() | Qt.WindowMinMaxButtonsHint)
        self.resize(980, 580)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Program sprawdza w katalogu PKN normy z Twoich szablonów. <b>Niczego sam nie zmienia</b> – "
                             "poprawki wpisujesz w Szablony → Edytuj.<br><i>PKN po kilku zapytaniach na chwilę odcina połączenie – "
                             "program wtedy sam czeka i sprawdza dalej. Możesz w tym czasie pracować, okno można zamknąć "
                             "(sprawdzone wyniki zostają, resztę dokończysz przyciskiem „Sprawdź pozostałe”).</i>", wordWrap=True))
        self.t = QTableWidget(0, 3); self.t.setHorizontalHeaderLabels(["Norma", "Wydanie w szablonie", "Wynik"])
        self.t.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch); self.t.setColumnWidth(0, 220); self.t.setColumnWidth(1, 150)
        self.t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        lay.addWidget(self.t)
        self.pods = QLabel(); self.pods.setWordWrap(True); lay.addWidget(self.pods)
        self.t.doubleClicked.connect(self.otworz)
        from PySide6.QtWidgets import QProgressBar
        self.pasek = QProgressBar(); self.pasek.setVisible(False); lay.addWidget(self.pasek)
        h = QHBoxLayout()
        self.b_poz = btn("Sprawdź pozostałe", lambda: self.sprawdz(True), QStyle.SP_MediaPlay); h.addWidget(self.b_poz)
        self.b_spr = btn("Sprawdź wszystko od nowa", self.sprawdz, QStyle.SP_BrowserReload); h.addWidget(self.b_spr)
        h.addWidget(btn("Otwórz w przeglądarce", self.otworz, QStyle.SP_DirLinkIcon))
        h.addWidget(btn("Popraw w szablonie", self.popraw, QStyle.SP_DialogApplyButton))
        b_z = btn("Zostaw tak", self.zostaw, QStyle.SP_DialogNoButton)
        b_z.setToolTip("Świadomie zostawiasz normę w szablonie (np. wskazuje ją przepis). Zniknie z listy do poprawienia – "
                       "wróci, gdy PKN coś w niej zmieni. Ponowne kliknięcie na zostawionej normie cofa decyzję.")
        h.addWidget(b_z)
        self.l_wiedza = QLabel(opis_wiedzy_pkn()); self.l_wiedza.setStyleSheet("color:#555"); self.l_wiedza.setWordWrap(True)
        lay.addWidget(self.l_wiedza)
        self.tylko = QCheckBox("Pokaż tylko do sprawdzenia"); self.tylko.setChecked(True); self.tylko.toggled.connect(self.pokaz); h.addWidget(self.tylko)
        h.addStretch(); bb = QDialogButtonBox(QDialogButtonBox.Close); bb.rejected.connect(self.reject); h.addWidget(bb)
        lay.addLayout(h)
        self._watek = None
        wszystkie = sorted(normy_z_szablonow(db).items())
        stare = wyniki if wyniki is not None else wczytaj_ustawienia().get("normy_wyniki", [])
        if not stare:
            self.wyniki = [(nr, wyd, "nie", "nie sprawdzano – kliknij „Sprawdź pozostałe”; dwuklik otwiera normę w katalogu PKN")
                           for nr, wyd in wszystkie]
            self.tylko.setChecked(False)
        else:
            self.wyniki = scal_wyniki_norm(stare, [], wszystkie) if wszystkie else [tuple(x) for x in stare]
        self.pokaz()

    def pokaz(self):
        kolor = {"ok": "#2E7D32", "nowsza": "#C65911", "wycofana": "#C00000", "brak": "#777", "blad": "#777", "info": "#1F4E79",
                 "nie": "#777", "seria": "#999", "zostaw": "#7A7A7A"}
        # „Pokaż tylko do sprawdzenia”: do poprawienia, nieznalezione i niesprawdzone; „bez roku” i „zostawione” ukryte
        w = [x for x in z_decyzjami(self.wyniki) if not self.tylko.isChecked() or x[2] in ("nowsza", "wycofana", "brak", "blad", "nie")]
        self.t.setRowCount(len(w))
        for i, (nr, wyd, stan, opis) in enumerate(w):
            for j, v in enumerate([nr, wyd or "(bez roku)", opis]):
                it = QTableWidgetItem(v); it.setForeground(QBrush(QColor(kolor.get(stan, "black")))); it.setToolTip(v); self.t.setItem(i, j, it)
        if self._watek and self._watek.is_alive():
            return
        u = wczytaj_ustawienia()
        n = do_poprawienia(self.wyniki)
        nie = sum(1 for x in self.wyniki if x[2] in STANY_NIESPRAWDZONE)
        self.b_poz.setEnabled(any(x[2] in STANY_PONOW for x in self.wyniki))
        self.pods.setText((f"Ostatnie sprawdzenie: {u.get('normy_data', '—')}. " if u.get("normy_data") else "Jeszcze nie sprawdzano. ") +
                          (f"<b>Do poprawienia: {n}.</b> " if n else "") +
                          (f"Nie sprawdzono jeszcze: {nie} z {len(self.wyniki)}." if nie else ""))

    def sprawdz(self, tylko_pozostale=False):
        wszystkie = sorted(normy_z_szablonow(self.db).items())
        if not wszystkie:
            QMessageBox.information(self, APP, "W szablonach nie ma norm do sprawdzenia.\n"
                                    "Otwórz Szablony i kliknij „Przywróć wbudowane szablony” albo wpisz normy w swoim szablonie."); return
        if self._watek and self._watek.is_alive():
            return
        if tylko_pozostale:
            stan = {x[0]: x[2] for x in self.wyniki}
            lista = [x for x in wszystkie if stan.get(x[0], "nie") in STANY_PONOW]
            self._stare = [x for x in self.wyniki if x[2] not in STANY_PONOW]
        else:
            lista, self._stare = wszystkie, []
        if not lista:
            return
        self._wszystkie, self._stop, self._nowe = wszystkie, False, []
        for b in (self.b_poz, self.b_spr):
            b.setEnabled(False)
        self.b_stop = getattr(self, "b_stop", None)
        if self.b_stop is None:
            self.b_stop = btn("Przerwij", self.przerwij, QStyle.SP_BrowserStop)
            self.layout().itemAt(self.layout().count() - 1).layout().insertWidget(0, self.b_stop)
        self.b_stop.setVisible(True); self.b_stop.setEnabled(True); self.b_stop.setText("Przerwij")
        self.pasek.setRange(0, len(lista)); self.pasek.setValue(0); self.pasek.setVisible(True)
        self._ile = len(lista)
        self.pods.setText(f"Sprawdzam {len(lista)} norm – między normami {PRZERWA_PKN} s przerwy.")
        self._syg = _SygnalNorm(); self._syg.wynik.connect(self._dodaj_wynik); self._syg.koniec.connect(self._koniec)
        self._syg.czekam.connect(self._czekam)

        def praca():
            self._zostaly = sprawdz_liste_norm(lista, lambda: self._stop, lambda n, w: self._syg.wynik.emit(n, w),
                                               lambda t: self._syg.czekam.emit(t))[1]
            self._syg.koniec.emit()
        self._zostaly = True
        self._watek = threading.Thread(target=praca, daemon=True); self._watek.start()

    def _czekam(self, tekst):
        self.pods.setText(tekst + f"  (sprawdzono {len(self._nowe)} z {self._ile})")
        self.l_wiedza.setText(opis_wiedzy_pkn())

    def przerwij(self):
        self._stop = True
        self.b_stop.setText("Przerywam…"); self.b_stop.setEnabled(False)

    def _zapisz(self):
        self.wyniki = scal_wyniki_norm(self._stare, self._nowe, self._wszystkie)
        zapisz_wyniki_norm(self.wyniki)

    def _dodaj_wynik(self, n, w):
        self._nowe.append(tuple(w)); self.pasek.setValue(n)
        self._zapisz(); self.pokaz()
        self.pods.setText(f"Sprawdzono {n} z {self._ile} (między normami {PRZERWA_PKN} s przerwy).")

    def _koniec(self):
        self._zapisz()
        self.pasek.setVisible(False)
        if getattr(self, "b_stop", None):
            self.b_stop.setVisible(False)
        self.b_spr.setEnabled(True)
        self._watek = None
        self.pokaz()
        nie = sum(1 for x in self.wyniki if x[2] in STANY_NIESPRAWDZONE)
        if nie and not self._stop and self.isVisible():
            self.tylko.setChecked(False)
            QMessageBox.information(self, APP, f"Katalog PKN długo nie odpowiadał – nie sprawdzono {nie} z {len(self.wyniki)} norm.\n\n"
                                    "Sprawdzone wyniki są zapisane. Resztę dokończysz później przyciskiem „Sprawdź pozostałe” "
                                    "(program zrobi to też sam przy kolejnym uruchomieniu, najwyżej raz dziennie).\n\n"
                                    "Dwuklik na normie otwiera ją w przeglądarce.")

    def otworz(self, *_):
        r = self.t.currentRow()
        nr = self.t.item(r, 0).text() if r >= 0 and self.t.item(r, 0) else None
        if nr:
            webbrowser.open(url_normy_pkn(nr))

    def popraw(self):
        """Podmienia w szablonach wydanie normy na nowsze z katalogu – zawsze po potwierdzeniu."""
        r = self.t.currentRow()
        nr = self.t.item(r, 0).text() if r >= 0 and self.t.item(r, 0) else None
        wiersz = next((x for x in self.wyniki if x[0] == nr), None)
        if not wiersz:
            QMessageBox.information(self, APP, "Zaznacz na liście normę do poprawienia."); return
        nr, wyd, stan, opis = wiersz
        if stan == "wycofana":
            z = re.search(r"zastąpiona przez (.+)$", opis)
            if not z:
                QMessageBox.information(self, APP, f"{nr}:{wyd} jest wycofana – program nie wie, co ją zastąpiło.\n\n"
                                        "Sprawdź w przeglądarce (przycisk „Otwórz w przeglądarce”) i popraw ręcznie w Szablony → Edytuj.")
                return
            self._podmien(nr, wyd, f"{nr}:{wyd}", z.group(1).strip(),
                          "Uwaga: wycofaną normę czasem nadal wskazują przepisy (np. rozporządzenie) – wtedy lepiej zostawić ją "
                          "i dopisać nową ręcznie.\n\n")
            return
        if stan != "nowsza":
            QMessageBox.information(self, APP, "Przy tej normie nie ma czego poprawiać – poprawić można normy z nowszym wydaniem (pomarańczowe)."); return
        m = re.search(re.escape(nr) + r":(\d{4}(?:-\d{2})?)", opis)
        if not m:
            return
        nowe = m.group(1)
        if not wyd:
            # norma bez roku – w szablonie nic się nie zmienia, program tylko zapamiętuje nowe wydanie jako znane
            if pytaj(self, f"W szablonie {nr} jest bez roku – czyli „w aktualnym wydaniu”, więc nic nie trzeba zmieniać.\n\n"
                           f"Zapamiętać {nr}:{nowe} jako znane wydanie (ostrzeżenie zniknie do następnej zmiany)?"):
                u = wczytaj_ustawienia(); u.setdefault("normy_znane", {})[nr] = nowe; zapisz_ustawienia(u)
                self._ustaw_wynik(nr, "info", f"w szablonie bez roku – najnowsze wydanie w katalogu: {nr}:{nowe}")
            return
        self._podmien(nr, wyd, f"{nr}:{wyd}", f"{nr}:{nowe}", "", nowe)

    def _podmien(self, nr, wyd, stary, nowy, uwaga="", nowe_wyd=None):
        szabl = [t for t in self.db.q("SELECT id, tytul, tresc FROM szablony") if stary in (t["tresc"] or "")]
        if not szabl:
            QMessageBox.information(self, APP, f"Nie znalazłem „{stary}” w żadnym szablonie."); return
        if not pytaj(self, f"Zamienić w szablonach:\n\n   {stary}   →   {nowy}\n\n"
                           "Szablony: " + ", ".join(t["tytul"] for t in szabl) + "\n\n" + uwaga +
                           "Zmienią się tylko szablony (dla nowych protokołów). Dokumenty w już zrobionych protokołach zostają bez zmian."):
            return
        for t in szabl:
            self.db.c.execute("UPDATE szablony SET tresc=? WHERE id=?", (t["tresc"].replace(stary, nowy), t["id"]))
        self.db.c.commit()
        self._ustaw_wynik(nr, "ok", f"poprawiono w szablonie: {nowy} (było {stary})", nowe_wyd)

    def zostaw(self):
        r = self.t.currentRow()
        nr = self.t.item(r, 0).text() if r >= 0 and self.t.item(r, 0) else None
        wiersz = next((x for x in self.wyniki if x[0] == nr), None)
        if not wiersz:
            QMessageBox.information(self, APP, "Zaznacz na liście normę."); return
        u = wczytaj_ustawienia(); zost = u.setdefault("normy_zostaw", {})
        if zost.get(nr) == [wiersz[1], wiersz[2], wiersz[3]]:
            del zost[nr]; zapisz_ustawienia(u)  # cofnięcie decyzji
            self.pokaz(); return
        if wiersz[2] not in ("nowsza", "wycofana"):
            QMessageBox.information(self, APP, "„Zostaw tak” dotyczy norm do poprawienia (pomarańczowych i czerwonych)."); return
        zost[nr] = [wiersz[1], wiersz[2], wiersz[3]]; zapisz_ustawienia(u)
        self.pokaz()

    def _ustaw_wynik(self, nr, stan, opis, wyd=None):
        self.wyniki = [(x[0], wyd if wyd is not None else x[1], stan, opis) if x[0] == nr else tuple(x) for x in self.wyniki]
        zapisz_wyniki_norm(self.wyniki, data=False)
        self.pokaz()

    def reject(self):
        self._stop = True
        super().reject()


class _SygnalNorm(QObject):
    wynik = Signal(int, list)
    czekam = Signal(str)
    koniec = Signal()


def zapisz_wyniki_norm(wyniki, data=True):
    u = wczytaj_ustawienia()
    u["normy_wyniki"] = [list(x) for x in wyniki]
    if data:
        u["normy_data"] = datetime.date.today().isoformat()
    zapisz_ustawienia(u)


def najnowsze_wydanie():
    req = urllib.request.Request(f"https://api.github.com/repos/{REPO}/releases/latest", headers={"User-Agent": "ProtokolyPomiarow"})
    with urllib.request.urlopen(req, timeout=10) as r:
        return json.load(r)


def numer_wydania(rel):
    m = re.search(r"(\d+)", rel.get("tag_name", ""))
    return int(m.group(1)) if m else 0


class _Sygnal(QObject):
    gotowe = Signal()


def main():
    app = QApplication(sys.argv)
    app.setApplicationName(APP)
    app.setStyle("Fusion")
    f = app.font(); f.setPointSize(10); app.setFont(f)
    ik = os.path.join(getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__))), "ikona.ico")
    if os.path.exists(ik):
        app.setWindowIcon(QIcon(ik))
    try:  # polskie teksty okien Qt (Otwórz/Zapisz plik, podgląd wydruku…), jeśli pliki tłumaczeń są dołączone
        from PySide6.QtCore import QTranslator, QLibraryInfo
        app._tl = QTranslator()
        if app._tl.load("qtbase_pl", QLibraryInfo.path(QLibraryInfo.TranslationsPath)):
            app.installTranslator(app._tl)
    except Exception:
        pass
    app._dymki = DymkiNaglowkow()
    app.installEventFilter(app._dymki)
    w = Glowne(); w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
