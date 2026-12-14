# Długość cięcia – makro do CorelDRAW 2021

[English version](README.md)

Makro VBA do wyceny cięcia plazmą. Liczy **łączną długość wszystkich linii** rysunku i **liczbę przebić** (osobnych konturów).

## Zawartość repozytorium

| Plik | Co to jest |
|---|---|
| `DlugoscLinii.bas` | Kod makra (moduł VBA) do zaimportowania w Corelu |
| `README.pl.md` | Ta instrukcja (PL) |
| `README.md` | Instrukcja po angielsku |
| `.gitattributes` | Pilnuje windowsowych końców linii w pliku `.bas`, bez nich import może się nie udać |

## Co liczy

- krzywe, linie, prostokąty, elipsy, wielokąty itp. (nie trzeba ich zamieniać na krzywe),
- obiekty w grupach i w PowerClipach,
- liczbę przebić: każdy osobny kontur, np. otwór w blasze, to jedno przebicie,
- **tekst**: nie trzeba go zamieniać na krzywe. Makro robi na chwilę kopię tekstu, zamienia ją na krzywe, mierzy i usuwa, a oryginał zostaje bez zmian.

**Zdublowane linie** (te same linie leżące jedna na drugiej, np. po imporcie DXF albo podwójnym wklejeniu) są wykrywane i **nie są wliczane** do wyniku. Makro wypisuje osobno, ile ich znalazło i jaką mają długość, żeby można było wyczyścić rysunek.

**Nie liczy:** bitmap (zdjęć), obiektów OLE i prowadnic.

Wynik pokazuje w okienku w **mm, cm i m**, niezależnie od jednostek ustawionych w dokumencie.

## Instalacja

### 1. Sprawdź, czy Corel ma VBA
W CorelDRAW wciśnij **Alt+F11**. Jeśli otworzy się edytor Visual Basic, przejdź do kroku 2.

Jeśli nic się nie dzieje, VBA nie zostało zainstalowane. Wtedy:
**Panel sterowania → Programy i funkcje → CorelDRAW Graphics Suite 2021 → Zmień/Modyfikuj → Modyfikuj** i zaznacz **Visual Basic for Applications** (zwykle w sekcji „Narzędzia”/„Utilities”).

### 2. Zaimportuj makro
1. W Corelu wciśnij **Alt+F11**, otworzy się edytor VBA.
2. Po lewej, w oknie *Project*, kliknij **GlobalMacros (GlobalMacros.gms)**.
3. Wybierz **File → Import File…** i wskaż `DlugoscLinii.bas`.
4. W GlobalMacros → Modules powinien pojawić się moduł `DlugoscLinii`.
5. Zapisz (**Ctrl+S**) i zamknij edytor.

### 3. Dodaj przycisk na pasku (opcjonalnie, ale wygodnie)
1. **Narzędzia → Opcje → Dostosowanie → Polecenia**.
2. Z listy rozwijanej wybierz **Makra**.
3. Znajdź `GlobalMacros.DlugoscLinii.PoliczDlugoscLinii` i przeciągnij na dowolny pasek narzędzi.
4. W tym samym miejscu, w zakładce *Skróty klawiszowe*, możesz przypisać skrót.

Jeśli Corel blokuje makra, sprawdź ustawienia zabezpieczeń skryptów (Narzędzia → Skrypty) i ustaw poziom średni albo dodaj plik do zaufanych.

## Użycie

1. Zaznacz rysunek do wyceny.
2. Kliknij przycisk albo uruchom makro `PoliczDlugoscLinii` z menedżera skryptów (**Alt+Shift+F11**).
3. Okienko pokaże długość cięcia i liczbę przebić.

Jeśli nic nie jest zaznaczone, makro zapyta:
- **TAK**: policz bieżącą stronę,
- **NIE**: policz cały dokument (wszystkie strony),
- **Anuluj**: nic nie rób.

## Test po instalacji

| Rysunek | Oczekiwany wynik |
|---|---|
| Prostokąt 100 × 50 mm | 300 mm, 1 przebicie |
| Koło o średnicy 100 mm | ok. 314,16 mm, 1 przebicie |
| Prostokąt 100 × 50 mm z kołem Ø20 mm w środku | ok. 362,83 mm, 2 przebicia |
| Prostokąt 100 × 50 mm skopiowany w to samo miejsce (Ctrl+C, Ctrl+V) | 300 mm, 1 przebicie + informacja o 1 zdublowanej linii (300 mm) |
| Dowolny napis (tekst, nie krzywe) | długość większa od zera + „Teksty policzone automatycznie: 1” |

## Ustawienia

Na początku pliku `DlugoscLinii.bas`, w sekcji **USTAWIENIA**, są dwie opcje:

| Ustawienie | Domyślnie | Znaczenie |
|---|---|---|
| `POMIJAJ_DUPLIKATY` | `True` | `True`: zdublowane linie nie są wliczane. `False`: wszystko liczone tak, jak jest w rysunku |
| `DOKLADNOSC_DUPLIKATOW` | `1` | Z jaką dokładnością porównywać linie: `1` = 0,1 mm, `2` = 0,01 mm |

Po zmianie ustawień trzeba zapisać makro w edytorze VBA (Ctrl+S).

## Na co uważać

- **Wspólne krawędzie nie są wykrywane jako duplikaty.** Jeśli dwa detale stykają się bokiem, a każdy jest osobnym konturem, wspólny bok liczy się dwa razy. Makro wykrywa tylko całe kontury leżące jeden na drugim.
- **Tekst na zablokowanej warstwie** może zostać pominięty, bo nie da się zrobić jego kopii. Makro poda, ile tekstów pominęło. Wtedy odblokuj warstwę albo zamień tekst na krzywe (Ctrl+Q).
- Makro **nie zmienia rysunku**. Chwilowe kopie tekstu są od razu usuwane, jednostki dokumentu wracają do poprzednich, a zaznaczenie zostaje przywrócone. W historii cofania może pojawić się jeden krok „Dlugosc ciecia”, który niczego nie zmienia.

## Uwagi techniczne

- Kod jest celowo zapisany **bez polskich znaków** (czyste ASCII), żeby nie było problemów z kodowaniem przy imporcie do Corela.
- Plik `.bas` musi mieć końce linii **CRLF**. Pilnuje tego `.gitattributes`.
- Po zmianach w kodzie najprościej usunąć stary moduł w edytorze VBA (prawy klik → *Remove*) i zaimportować plik ponownie.
