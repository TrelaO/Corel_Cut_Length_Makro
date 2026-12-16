Attribute VB_Name = "DlugoscLinii"
'==================================================================
'  DLUGOSC CIECIA - makro dla CorelDRAW 2021
'
'  Do czego:  wycena ciecia plazma. Liczy laczna dlugosc wszystkich
'             linii rysunku oraz liczbe przebic (osobnych konturow).
'
'  Jak uzywac:
'    - zaznacz rysunek i uruchom makro "PoliczDlugoscLinii",
'    - jesli nic nie zaznaczysz, makro zapyta, czy liczyc biezaca
'      strone, czy caly dokument.
'
'  Co liczy:
'    - krzywe, linie, prostokaty, elipsy, wielokaty itp.,
'    - obiekty w grupach i w PowerClipach,
'    - tekst (na chwile robi jego kopie zamieniona na krzywe,
'      mierzy ja i usuwa - oryginalny tekst zostaje bez zmian).
'
'  Przebicia:
'    - kazdy zamkniety kontur = 1 przebicie,
'    - otwarte kawalki linii, ktore stykaja sie koncami, sa laczone
'      w jeden kontur = 1 przebicie (np. obrys zlozony z wielu krzywych).
'  Czego NIE liczy:
'    - bitmap (zdjec), obiektow OLE i prowadnic,
'    - zdublowanych linii (te same linie lezace jedna na drugiej) -
'      sa wykrywane, pomijane i wypisywane osobno w wyniku.
'
'  Uwaga: slowa takie jak Dim, If, Sub, Shape, Curve, ActiveDocument
'  to polecenia jezyka VBA i Corela - musza zostac po angielsku.
'  Wszystko, co nazwalismy sami, jest po polsku.
'==================================================================
Option Explicit

'------------------------------------------------------------------
'  USTAWIENIA - mozna zmieniac
'------------------------------------------------------------------
' True  = zdublowane linie nie sa wliczane do dlugosci (zalecane)
' False = wszystko liczone tak, jak jest w rysunku
Private Const POMIJAJ_DUPLIKATY As Boolean = True

' Dokladnosc porownywania linii przy szukaniu duplikatow:
' liczba miejsc po przecinku w mm (1 = 0,1 mm, 2 = 0,01 mm)
Private Const DOKLADNOSC_DUPLIKATOW As Integer = 1

' Jak blisko musza byc konce dwoch linii, zeby uznac je za polaczone [mm]
Private Const TOLERANCJA_LACZENIA_MM As Double = 0.05

'------------------------------------------------------------------
'  Liczniki wspolne dla calego makra (zerowane przy kazdym uruchomieniu)
'------------------------------------------------------------------
Private mLiczbaObiektow As Long      ' ile obiektow policzono
Private mLiczbaPrzebic As Long       ' ile osobnych konturow = przebic (wynik)
Private mLiczbaZamknietych As Long   ' ile zamknietych konturow
Private mTekstyPoliczone As Long     ' ile tekstow policzono automatycznie
Private mTekstyPominiete As Long     ' ile tekstow nie dalo sie policzyc
Private mPominieteInne As Long       ' ile innych obiektow pominieto
Private mDuplikaty As Long           ' ile zdublowanych linii pominieto
Private mDuplikatyMm As Double       ' ich laczna dlugosc w mm
Private mZnaneLinie As Object        ' "odciski" juz policzonych linii

' Otwarte kawalki linii - do laczenia po koncach
Private mOtwarteN As Long            ' ile otwartych kawalkow
Private mStartX() As Double          ' poczatek kawalka
Private mStartY() As Double
Private mKoniecX() As Double         ' koniec kawalka
Private mKoniecY() As Double
Private mRodzic() As Long            ' do grupowania polaczonych kawalkow
Private mSiatka As Object            ' szybkie wyszukiwanie bliskich koncow


'==================================================================
'  GLOWNE MAKRO - to uruchamiasz
'==================================================================
Public Sub PoliczDlugoscLinii()
    Dim dokument As Document
    Dim poprzedniaJednostka As cdrUnit
    Dim zaznaczenie As ShapeRange
    Dim sumaMm As Double              ' wynik w milimetrach
    Dim zakres As String              ' opis, co zostalo policzone
    Dim odpowiedz As VbMsgBoxResult
    Dim strona As Page
    Dim grupaPolecen As Boolean

    ' Czy jest otwarty jakis plik?
    If Documents.Count = 0 Then
        MsgBox "Brak otwartego dokumentu.", vbExclamation, "Dlugosc ciecia"
        Exit Sub
    End If

    ' Na czas liczenia ustawiamy milimetry (na koncu przywracamy
    ' jednostki, ktore byly ustawione w dokumencie)
    Set dokument = ActiveDocument
    poprzedniaJednostka = dokument.Unit
    dokument.Unit = cdrMillimeter

    ' Zapamietujemy zaznaczenie, zeby je na koniec przywrocic
    Set zaznaczenie = ActiveSelectionRange

    ' Zerowanie licznikow
    mLiczbaObiektow = 0
    mLiczbaPrzebic = 0
    mTekstyPoliczone = 0
    mTekstyPominiete = 0
    mPominieteInne = 0
    mDuplikaty = 0
    mDuplikatyMm = 0
    Set mZnaneLinie = CreateObject("Scripting.Dictionary")
    mLiczbaZamknietych = 0
    mOtwarteN = 0
    ReDim mStartX(0 To 255): ReDim mStartY(0 To 255)
    ReDim mKoniecX(0 To 255): ReDim mKoniecY(0 To 255)
    ReDim mRodzic(0 To 255)
    Set mSiatka = CreateObject("Scripting.Dictionary")

    On Error GoTo ObslugaBledu

    ' Wszystkie chwilowe operacje (kopie tekstu) jako jeden krok w historii
    dokument.BeginCommandGroup "Dlugosc ciecia"
    grupaPolecen = True

    If zaznaczenie.Count > 0 Then
        ' Cos jest zaznaczone - liczymy tylko zaznaczenie
        sumaMm = DlugoscWielu(zaznaczenie)
        zakres = "zaznaczone obiekty"
    Else
        ' Nic nie zaznaczono - pytamy, co policzyc
        odpowiedz = MsgBox("Nic nie zaznaczono." & vbCr & vbCr & _
                     "TAK - policz biezaca strone" & vbCr & _
                     "NIE - policz caly dokument (wszystkie strony)", _
                     vbYesNoCancel + vbQuestion, "Dlugosc ciecia")
        Select Case odpowiedz
            Case vbYes
                sumaMm = DlugoscWielu(ActivePage.Shapes.All)
                zakres = "strona " & ActivePage.Index
            Case vbNo
                For Each strona In dokument.Pages
                    sumaMm = sumaMm + DlugoscWielu(strona.Shapes.All)
                Next strona
                zakres = "caly dokument (" & dokument.Pages.Count & " str.)"
            Case Else
                GoTo Koniec           ' klikniete Anuluj
        End Select
    End If

    mLiczbaPrzebic = PoliczPrzebicia()

    ZakonczPorzadki dokument, grupaPolecen, poprzedniaJednostka, zaznaczenie
    grupaPolecen = False
    PokazWynik sumaMm, zakres
    Exit Sub

Koniec:
    ZakonczPorzadki dokument, grupaPolecen, poprzedniaJednostka, zaznaczenie
    Exit Sub

ObslugaBledu:
    MsgBox "Wystapil blad: " & Err.Description, vbCritical, "Dlugosc ciecia"
    Resume Koniec
End Sub


'==================================================================
'  Sprzatanie po liczeniu: historia, jednostki, zaznaczenie
'==================================================================
Private Sub ZakonczPorzadki(ByVal dokument As Document, ByVal grupaPolecen As Boolean, _
                            ByVal jednostka As cdrUnit, ByVal zaznaczenie As ShapeRange)
    On Error Resume Next
    If grupaPolecen Then dokument.EndCommandGroup
    dokument.Unit = jednostka
    If zaznaczenie.Count > 0 Then
        zaznaczenie.CreateSelection
    Else
        dokument.ClearSelection
    End If
    Set mZnaneLinie = Nothing
    Set mSiatka = Nothing
End Sub


'==================================================================
'  Sumuje dlugosc wielu obiektow naraz
'==================================================================
Private Function DlugoscWielu(ByVal obiekty As ShapeRange) As Double
    Dim obiekt As Shape
    Dim suma As Double

    For Each obiekt In obiekty
        suma = suma + DlugoscObiektu(obiekt)
    Next obiekt

    DlugoscWielu = suma
End Function


'==================================================================
'  Dlugosc jednego obiektu - sprawdza, czym on jest
'==================================================================
Private Function DlugoscObiektu(ByVal obiekt As Shape) As Double
    Dim dlugosc As Double
    Dim zawartoscPowerClip As PowerClip

    Select Case obiekt.Type
        Case cdrGroupShape
            ' grupa - liczymy wszystko, co jest w srodku
            dlugosc = DlugoscWielu(obiekt.Shapes.All)
        Case cdrGuidelineShape
            ' prowadnica - pomijamy, nie jest cieta
        Case cdrTextShape
            ' tekst - liczymy na kopii zamienionej na krzywe
            dlugosc = DlugoscTekstu(obiekt)
        Case cdrBitmapShape, cdrOLEObjectShape
            ' zdjecie lub obiekt wstawiony - pomijamy
            mPominieteInne = mPominieteInne + 1
        Case Else
            ' krzywa, prostokat, elipsa, wielokat itd.
            dlugosc = DlugoscKrzywej(obiekt)
    End Select

    ' Jesli obiekt jest ramka PowerClip, liczymy tez to, co w niej schowane
    Set zawartoscPowerClip = Nothing
    On Error Resume Next
    Set zawartoscPowerClip = obiekt.PowerClip
    On Error GoTo 0
    If Not zawartoscPowerClip Is Nothing Then
        dlugosc = dlugosc + DlugoscWielu(zawartoscPowerClip.Shapes.All)
    End If

    DlugoscObiektu = dlugosc
End Function


'==================================================================
'  Tekst: robimy kopie, zamieniamy ja na krzywe, mierzymy i usuwamy.
'  Oryginalny tekst zostaje nietkniety.
'==================================================================
Private Function DlugoscTekstu(ByVal tekst As Shape) As Double
    Dim kopia As Shape
    Dim udane As Boolean
    Dim dlugosc As Double

    On Error Resume Next
    Set kopia = tekst.Duplicate
    If Not kopia Is Nothing Then kopia.ConvertToCurves
    udane = (Err.Number = 0) And Not (kopia Is Nothing)
    On Error GoTo 0

    If udane Then udane = (kopia.Type <> cdrTextShape)

    If udane Then
        dlugosc = DlugoscObiektu(kopia)
        mTekstyPoliczone = mTekstyPoliczone + 1
    Else
        ' np. tekst na zablokowanej warstwie - nie da sie zrobic kopii
        mTekstyPominiete = mTekstyPominiete + 1
    End If

    ' usuwamy kopie
    If Not kopia Is Nothing Then
        On Error Resume Next
        kopia.Delete
        On Error GoTo 0
    End If

    DlugoscTekstu = dlugosc
End Function


'==================================================================
'  Dlugosc linii jednego ksztaltu + liczba jego konturow (przebic).
'  Kazdy kontur (podsciezka) jest mierzony osobno i sprawdzany,
'  czy nie jest duplikatem juz policzonej linii.
'==================================================================
Private Function DlugoscKrzywej(ByVal obiekt As Shape) As Double
    Dim krzywa As Curve
    Dim kontur As SubPath
    Dim i As Long
    Dim dlugoscKonturu As Double
    Dim dlugosc As Double

    ' pobieramy ksztalt jako krzywa
    On Error Resume Next
    If obiekt.Type = cdrCurveShape Then
        Set krzywa = obiekt.Curve
    Else
        ' prostokat, elipsa itp. - bierzemy ksztalt taki, jak na ekranie
        Set krzywa = obiekt.DisplayCurve
    End If
    If Err.Number <> 0 Or krzywa Is Nothing Then
        mPominieteInne = mPominieteInne + 1
        Exit Function
    End If

    On Error GoTo BladPomiaru
    For i = 1 To krzywa.SubPaths.Count
        Set kontur = krzywa.SubPaths(i)
        dlugoscKonturu = kontur.Length

        If POMIJAJ_DUPLIKATY And JestDuplikatem(kontur, dlugoscKonturu) Then
            mDuplikaty = mDuplikaty + 1
            mDuplikatyMm = mDuplikatyMm + dlugoscKonturu
        Else
            dlugosc = dlugosc + dlugoscKonturu
            ' zapamietujemy kontur do liczenia przebic
            If dlugoscKonturu > 0.001 Then DodajKontur kontur
        End If
    Next i

    mLiczbaObiektow = mLiczbaObiektow + 1
    DlugoscKrzywej = dlugosc
    Exit Function

BladPomiaru:
    mPominieteInne = mPominieteInne + 1
    DlugoscKrzywej = 0
End Function


'==================================================================
'  Czy taki kontur byl juz policzony?
'  "Odcisk" konturu = dlugosc + liczba wezlow + srodek wezlow.
'  Nie zalezy od kierunku rysowania ani od punktu poczatkowego,
'  wiec wykrywa tez linie skopiowane i odwrocone.
'==================================================================
Private Function JestDuplikatem(ByVal kontur As SubPath, ByVal dlugoscKonturu As Double) As Boolean
    Dim i As Long
    Dim liczbaWezlow As Long
    Dim srodekX As Double
    Dim srodekY As Double
    Dim odcisk As String

    liczbaWezlow = kontur.Nodes.Count
    For i = 1 To liczbaWezlow
        srodekX = srodekX + kontur.Nodes(i).PositionX
        srodekY = srodekY + kontur.Nodes(i).PositionY
    Next i
    If liczbaWezlow > 0 Then
        srodekX = srodekX / liczbaWezlow
        srodekY = srodekY / liczbaWezlow
    End If

    odcisk = CStr(Round(dlugoscKonturu, DOKLADNOSC_DUPLIKATOW)) & "|" & _
             CStr(liczbaWezlow) & "|" & _
             CStr(Round(srodekX, DOKLADNOSC_DUPLIKATOW)) & "|" & _
             CStr(Round(srodekY, DOKLADNOSC_DUPLIKATOW))

    If mZnaneLinie.Exists(odcisk) Then
        JestDuplikatem = True
    Else
        mZnaneLinie.Add odcisk, True
        JestDuplikatem = False
    End If
End Function


'==================================================================
'  PRZEBICIA
'  Zamkniety kontur = 1 przebicie. Otwarte kawalki sa zapamietywane
'  i na koncu laczone, jesli ich konce sie stykaja.
'==================================================================
Private Sub DodajKontur(ByVal kontur As SubPath)
    Dim n As Long, i As Long, nowyRozmiar As Long
    Dim x1 As Double, y1 As Double, x2 As Double, y2 As Double

    n = kontur.Nodes.Count
    x1 = kontur.Nodes(1).PositionX
    y1 = kontur.Nodes(1).PositionY
    x2 = kontur.Nodes(n).PositionX
    y2 = kontur.Nodes(n).PositionY

    ' kontur zamkniety (albo konce prawie w tym samym miejscu)
    If kontur.Closed Or Odleglosc(x1, y1, x2, y2) < TOLERANCJA_LACZENIA_MM Then
        mLiczbaZamknietych = mLiczbaZamknietych + 1
        Exit Sub
    End If

    ' otwarty kawalek - powiekszamy tablice, jesli trzeba
    If mOtwarteN > UBound(mRodzic) Then
        nowyRozmiar = 2 * (UBound(mRodzic) + 1) - 1
        ReDim Preserve mStartX(0 To nowyRozmiar)
        ReDim Preserve mStartY(0 To nowyRozmiar)
        ReDim Preserve mKoniecX(0 To nowyRozmiar)
        ReDim Preserve mKoniecY(0 To nowyRozmiar)
        ReDim Preserve mRodzic(0 To nowyRozmiar)
    End If

    i = mOtwarteN
    mStartX(i) = x1: mStartY(i) = y1
    mKoniecX(i) = x2: mKoniecY(i) = y2
    mRodzic(i) = i
    mOtwarteN = mOtwarteN + 1

    DodajKoniec i, 0, x1, y1
    DodajKoniec i, 1, x2, y2
End Sub

' Szuka w poblizu innych koncow i laczy kawalki, ktore sie stykaja
Private Sub DodajKoniec(ByVal i As Long, ByVal ktoryKoniec As Long, ByVal x As Double, ByVal y As Double)
    Dim gx As Long, gy As Long, dx As Long, dy As Long
    Dim klucz As String
    Dim lista As Collection
    Dim punkt As Variant
    Dim j As Long
    Dim px As Double, py As Double

    gx = Int(x / TOLERANCJA_LACZENIA_MM)
    gy = Int(y / TOLERANCJA_LACZENIA_MM)

    For dx = -1 To 1
        For dy = -1 To 1
            klucz = CStr(gx + dx) & ":" & CStr(gy + dy)
            If mSiatka.Exists(klucz) Then
                Set lista = mSiatka(klucz)
                For Each punkt In lista
                    j = punkt \ 2
                    If (punkt Mod 2) = 0 Then
                        px = mStartX(j): py = mStartY(j)
                    Else
                        px = mKoniecX(j): py = mKoniecY(j)
                    End If
                    If Odleglosc(x, y, px, py) < TOLERANCJA_LACZENIA_MM Then Polacz i, j
                Next punkt
            End If
        Next dy
    Next dx

    klucz = CStr(gx) & ":" & CStr(gy)
    If Not mSiatka.Exists(klucz) Then mSiatka.Add klucz, New Collection
    mSiatka(klucz).Add 2 * i + ktoryKoniec
End Sub

Private Function Korzen(ByVal i As Long) As Long
    Do While mRodzic(i) <> i
        mRodzic(i) = mRodzic(mRodzic(i))
        i = mRodzic(i)
    Loop
    Korzen = i
End Function

Private Sub Polacz(ByVal a As Long, ByVal b As Long)
    a = Korzen(a)
    b = Korzen(b)
    If a <> b Then mRodzic(a) = b
End Sub

Private Function Odleglosc(ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double) As Double
    Odleglosc = Sqr((x2 - x1) * (x2 - x1) + (y2 - y1) * (y2 - y1))
End Function

' Liczba przebic = zamkniete kontury + grupy polaczonych otwartych kawalkow
Private Function PoliczPrzebicia() As Long
    Dim i As Long, wynik As Long
    wynik = mLiczbaZamknietych
    For i = 0 To mOtwarteN - 1
        If Korzen(i) = i Then wynik = wynik + 1
    Next i
    PoliczPrzebicia = wynik
End Function

'==================================================================
'  Okienko z wynikiem
'==================================================================
Private Sub PokazWynik(ByVal sumaMm As Double, ByVal zakres As String)
    Dim tresc As String

    tresc = "Zakres: " & zakres & vbCr & _
            "Policzone obiekty: " & mLiczbaObiektow & vbCr & vbCr & _
            "Liczba przebic (konturow): " & mLiczbaPrzebic & vbCr & _
            "  zamkniete kontury: " & mLiczbaZamknietych & _
            ", otwarte kawalki linii: " & mOtwarteN & vbCr & vbCr & _
            "Laczna dlugosc ciecia:" & vbCr & _
            "     " & Format(sumaMm, "#,##0.00") & " mm" & vbCr & _
            "     " & Format(sumaMm / 10, "#,##0.00") & " cm" & vbCr & _
            "     " & Format(sumaMm / 1000, "#,##0.000") & " m"

    If mTekstyPoliczone > 0 Then
        tresc = tresc & vbCr & vbCr & "Teksty policzone automatycznie: " & mTekstyPoliczone
    End If
    If mDuplikaty > 0 Then
        tresc = tresc & vbCr & vbCr & "UWAGA: znaleziono zdublowane linie: " & mDuplikaty & _
                " (" & Format(mDuplikatyMm, "#,##0.00") & " mm)" & vbCr & _
                "Nie zostaly wliczone. Warto wyczyscic rysunek przed cieciem."
    End If
    If mTekstyPominiete > 0 Then
        tresc = tresc & vbCr & vbCr & "Pominiete teksty: " & mTekstyPominiete & _
                vbCr & "(np. na zablokowanej warstwie - zamien je na krzywe: Ctrl+Q)"
    End If
    If mPominieteInne > 0 Then
        tresc = tresc & vbCr & vbCr & "Pominiete inne obiekty (bitmapy itp.): " & mPominieteInne
    End If

    MsgBox tresc, vbInformation, "Dlugosc ciecia"
End Sub
