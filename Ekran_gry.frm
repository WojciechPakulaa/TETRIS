VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Ekran_gry 
   Caption         =   "Tetris :)"
   ClientHeight    =   3180
   ClientLeft      =   36
   ClientTop       =   396
   ClientWidth     =   4740
   OleObjectBlob   =   "Ekran_gry.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Ekran_gry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Kolumna As Long ''pozycja g³ównej czêœci klocka
Dim Wiersz As Long  ''gdzie kolumna i wiersz odnosz¹ siê
                    ''do siatki utworzonej w ekran gry

Dim Kolor_klocka As Long ''wartosc od 1 do 7 na podstawie której okreœlany jest kolor
Dim Ksztalt_klocka As Long ''wartosc od 1 do 5 na podstawie której okreœlany jest kszta³t
Dim Rotacja_klocka As Long ''wartosc od 1 do 4 na podstawie której okreœlana jest jedna z czterech pozycji rotacji


Dim Pozycje_czesci(1 To 3, 1 To 2) ''tablica pozosta³ych czêœci klocka poniewa¿ ka¿dy klocek
                                    ''sk³ada siê z czterech cz¹stek


Dim Szerokosc_kafla As Double ''zmienne wymiarow planszy
Dim Odstep_grida As Double    ''do gry oraz pojedynczej kratki
Dim Szerokosc_grida As Double
Dim Wysokosc_grida As Double


''Kod wygenerowany przez GEMINI AI
''umo¿liwiaj¹cy skorzystanie z funkcji sleep
#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If


''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
''KOD Z ZAJEÆ TRZECICH POZWALAJ¥CY NA UTWORZENIE PE£NOEKRANOWEGO USER_FORMA
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''


''sta³e koloru do obs³ugi przycisku zamkniêcia
Private Const KolorDomyslny As Long = 13158600 ''szary
Private Const KolorPodswietlenia As Long = 255 ''czerwony






'Formularz UserForm bez paska tytu³owego, wyœwietlany na ca³¹ rozdzielczoœæ ekranu,
'automatycznie zamykany po 5 sekundach.

''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Deklaracja funkcji Windows API
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Pasek tytu³owy
    'Zwraca numer szukanego okna
    Private Declare PtrSafe Function FindWindowA Lib "user32" _
        (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
    'Pobranie dotychczasowych w³aœciwoœci okna
    Private Declare PtrSafe Function GetWindowLongA Lib "user32" _
        (ByVal hwnd As LongPtr, ByVal nIndex As Long) As Long
    'Wczytanie nowych w³aœciwoœci okna
    Private Declare PtrSafe Function SetWindowLongA Lib "user32" _
        (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As Long
    'Zastosowanie nowych w³aœciwoœci okna - nie wyœwietlanie paska tytu³owego
    Private Declare PtrSafe Function DrawMenuBar Lib "user32" (ByVal hwnd As LongPtr) As Long

'Wielkoœæ formularza
    'Okreœlenie rozdzielczoœci ekranu
    Private Declare PtrSafe Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
    'Okreœlenie wymiaru pixela
    Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" _
        (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long

''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Deklaracja sta³ych
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    Const GWL_STYLE = -16
    Const WS_CAPTION = &HC00000
    
    Const SM_CXSCREEN = 0 'szerokoœæ ekranu
    Const SM_CYSCREEN = 1 'wysokoœæ ekranu
    
    Const LOGPIXELSX = 88 'do okreœlenia wielkoœci pixela



''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Procedury w³aœciwe
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
Private Sub userform_initialize()
''makro tworzace ekran gry czyli:
''siatke
''przycisk zamknij
''instrukcje sterowania po prawej stronie
''wizualizacje zdobytych punktów
    
    'Brak paska tytu³owego
    Dim lngWindow As Long, lFrmHdl As Long
    lFrmHdl = FindWindowA(vbNullString, Me.Caption) 'ka¿de okno musi mieæ nag³ówek
    lngWindow = GetWindowLongA(lFrmHdl, GWL_STYLE)
    lngWindow = lngWindow And (Not WS_CAPTION)
    Call SetWindowLongA(lFrmHdl, GWL_STYLE, lngWindow)
    Call DrawMenuBar(lFrmHdl)
    
    'Rozmiar pixela
    Dim RozmiarPixela As Double
        '1 punkt = 1/72 cala, zaœ sta³a LOGPIXELSX okreœla liczbê pikseli na cal
        RozmiarPixela = 72 / GetDeviceCaps(GetDC(0), LOGPIXELSX)
    
    
    Dim H As Double ''wysokoœæ przycisku zamkniêcia
    
    Dim Kafel As MSForms.Label ''zmienna która bêdzie u¿ywana do tworzenia
                                ''ca³ej siatki do tetrisa
                                ''ka¿da kratka planszy to Label ponumerowany
                                ''kolejno nr kolumny,nr wiersza
    Dim Nowanazwa As String '' zmienna przechowujaca nazwy dla kratek
                            ''w postaci Kafel_(nr kolumny)_(nr wiersza)
    
    
        
    Dim Punkty_label As MSForms.Label ''Label z napisem "Punkty"
    
    Dim Punkty As MSForms.Label ''Label z wartoœci¹ punktów
    
    Dim Nacisnij_spacje As MSForms.Label ''label z napisem
                                        ''wciœnij spacje aby wstrzymaæ ge
    
    
    Dim LewyMargines As Double ''wspó³rzedna dla tabelki na punkty
    Dim SzerokoscTabeli As Double ''szerokoœæ tabelki z punktami
    
    
    
   
    
    ''Kolejne labele z nazwami i symbolami
    ''które tworz¹ instrukcje sterowania w grze
    Dim Instrukcja_Naglowek As MSForms.Label
    
    Dim Strzalka_w_gore As MSForms.Label
    Dim Opis_strzalka_w_gore As MSForms.Label
    
    Dim Strzalka_w_dol As MSForms.Label
    Dim Opis_strzalka_w_dol As MSForms.Label
    
    Dim Strzalka_w_lewo As MSForms.Label
    Dim Opis_strzalka_w_lewo As MSForms.Label
    
    Dim Strzalka_w_prawo As MSForms.Label
    Dim Opis_strzalka_w_prawo As MSForms.Label
    
    Dim j As Long
    Dim i As Long
    
    
    
    
    
    ''formant label z wartoscia zdobytych punktow
    Set Punkty = Me.Controls.Add("Forms.Label.1", "Punkty_Label", True)
    
    ''label z napisem punkty
    Set Punkty_label = Me.Controls.Add("Forms.label.1", "Punkty_etykieta", True)
    
    ''label z napisem o spacji
    Set Nacisnij_spacje = Me.Controls.Add("Forms.Label.1", "Nacisnij_spacje_Label", True)
    
    
    

    
    ''Rozmiar formularza UserForm
    With Me
        .Top = 0
        .Left = 0
        .Height = GetSystemMetrics(SM_CYSCREEN) * RozmiarPixela
        .Width = GetSystemMetrics(SM_CXSCREEN) * RozmiarPixela
        .BackColor = RGB(0, 0, 0)
    End With
    
    ''obliczenie wymiarów siatki do gry
    Szerokosc_grida = Me.Width * (1 / 3)
    Wysokosc_grida = Me.Height
    
    
    ''obliczenie szerokoœci kratki aby zmieœciæ 200
    ''klocków
    Szerokosc_kafla = Sqr((Szerokosc_grida * Wysokosc_grida) / 200)
    
    
    ''Modyfikacja wygl¹du przycisku
    ''utworzonego rêcznie
    With Zamknij_gre
        .Left = Me.Width - Szerokosc_kafla
        .Top = 0
        .Height = Me.Height * 0.05
        H = Zamknij_gre.Height
        .Width = H
        .Caption = "X"
        .Font.Bold = True
        .Font.Size = 27
        .Font.Name = "Arial"
        .ForeColor = RGB(255, 255, 255)
        .BackColor = RGB(255, 0, 0)
        .TextAlign = fmTextAlignCenter
    End With
    
    
    
    i = 0
    j = 0
    ''pêtla tworz¹ca komórki kratki
    Do While (i * Szerokosc_kafla < Wysokosc_grida - Szerokosc_kafla)
        j = 0
        Do While (j * Szerokosc_kafla < Szerokosc_grida - Szerokosc_kafla)
            
            Nowanazwa = "Kafel_" & j + 1 & "_" & i + 1
            Set Kafel = Me.Controls.Add("Forms.Label.1", Nowanazwa, True)
            
            ''ustawienie w³aœciwosæi kratki
            With Kafel
                .Left = Me.Width * (1.1 / 3) + j * Szerokosc_kafla
                .Top = 0 + i * Szerokosc_kafla
                .Height = Szerokosc_kafla
                .Width = Szerokosc_kafla
                .BorderStyle = fmBorderStyleSingle
                .BorderColor = RGB(50, 50, 50)
                .BackColor = RGB(0, 0, 0)
                .ForeColor = RGB(255, 255, 255)
                ''.Caption = Nowanazwa
            End With
            j = j + 1
        Loop
        i = i + 1
    Loop
    
    ''wyzerowanie punktów na pocz¹tku
    Wartosc_punktow = 0
    
    
    
    
    LewyMargines = Me.Width * (0.15 / 3)  '' Wyœrodkowanie w lewej strefie (przed siatk¹)
    SzerokoscTabeli = Me.Width * (0.8 / 3)
    
    '' 1. Górna komórka tabeli: "PUNKTY" (Nag³ówek)
    With Punkty_label
        .Left = LewyMargines
        .Top = Me.Height * 0.25
        .Height = Me.Height * 0.04 '' Zmniejszona wysokoœæ, aby ciaœniej opinaæ tekst
        .Width = SzerokoscTabeli
        .Caption = "PUNKTY"
        .Font.Bold = True
        .Font.Name = "Arial"
        .Font.Size = .Height * 0.7 '' Rozmiar czcionki skaluje siê z wysokoœci¹ komórki!
        .ForeColor = RGB(255, 255, 255)
        .BackColor = RGB(40, 40, 40)
        .TextAlign = fmTextAlignCenter
        
        '' Dodanie ramki
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(150, 150, 150)
    End With
    
    '' 2. Dolna komórka tabeli: Wartoœæ punktów (Wynik)
    With Punkty
        .Left = LewyMargines
        ' Podpinamy idealnie pod nag³ówkiem
        .Top = Punkty_label.Top + Punkty_label.Height
        .Height = Me.Height * 0.06
        .Width = SzerokoscTabeli
        .Caption = Wartosc_punktow
        .Font.Bold = True
        .Font.Name = "Arial"
        .Font.Size = .Height * 0.75
        .ForeColor = RGB(255, 215, 0)
        .BackColor = RGB(0, 0, 0)
        .TextAlign = fmTextAlignCenter
        
        '' Dodanie ramki
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(150, 150, 150)
    End With
    
    '' 3. Informacja o spacji pod spodem
    
    With Nacisnij_spacje
        .Left = LewyMargines
        ' Odstêp pod tabel¹ punktów
        .Top = Punkty.Top + Punkty.Height + (Me.Height * 0.05)
        .Height = Me.Height * 0.08
        .Width = SzerokoscTabeli
        .Caption = "Naciœnij spacjê," & vbNewLine & "aby wstrzymaæ/wznowiæ grê"
        .Font.Bold = True
        .Font.Name = "Arial"
        .Font.Size = .Height * 0.35
        .ForeColor = RGB(150, 150, 150)
        .BackColor = RGB(0, 0, 0)
        .TextAlign = fmTextAlignCenter
    End With
    
    
    ''Wymiary i pozycje dla instrukcji sterowania
    Dim Prawy_Margines As Double
    Dim Szerokosc_Prawego_Panelu As Double
    Dim Wysokosc_Klawisza As Double
    Dim Start_Instrukcji As Double
    Dim Odstep_Wierszy As Double
    
    '"Prawy panel zaczynamy od ok. 2.2/3 szerokoœci ekranu (¿eby omin¹æ siatkê na œrodku)
    Prawy_Margines = Me.Width * (2.2 / 3)
    Szerokosc_Prawego_Panelu = Me.Width * (0.6 / 3)
    Start_Instrukcji = Me.Height * 0.25 '' Taka sama wysokoœæ startowa jak panel z punktami
    Wysokosc_Klawisza = Me.Height * 0.05
    Odstep_Wierszy = Me.Height * 0.07 '' Odstêp miêdzy kolejnymi klawiszami
    
    '' 1. NAG£ÓWEK "STEROWANIE"
    Set Instrukcja_Naglowek = Me.Controls.Add("Forms.Label.1", "Naglowek_Sterowanie", True)
    With Instrukcja_Naglowek
        .Left = Prawy_Margines
        .Top = Start_Instrukcji
        .Width = Szerokosc_Prawego_Panelu
        .Height = Wysokosc_Klawisza * 0.8
        .Caption = "STEROWANIE"
        .Font.Bold = True
        .Font.Name = "Arial"
        .Font.Size = .Height * 0.7
        .ForeColor = RGB(255, 255, 255)
        .BackColor = RGB(40, 40, 40)
        .TextAlign = fmTextAlignCenter
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(150, 150, 150)
    End With

    '' 2. STRZA£KA W GÓRÊ (OBRÓT)
    Set Strzalka_w_gore = Me.Controls.Add("Forms.Label.1", "Strzalka_Gora", True)
    With Strzalka_w_gore
        .Left = Prawy_Margines
        .Top = Start_Instrukcji + Odstep_Wierszy
        .Width = Wysokosc_Klawisza
        .Height = Wysokosc_Klawisza
        .Caption = "^"
        .Font.Bold = True
        .Font.Name = "Arial"
        .Font.Size = .Height * 0.6
        .ForeColor = RGB(255, 215, 0)
        .BackColor = RGB(20, 20, 20)
        .TextAlign = fmTextAlignCenter
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(100, 100, 100)
    End With
    
    Set Opis_strzalka_w_gore = Me.Controls.Add("Forms.Label.1", "Opis_Gora", True)
    With Opis_strzalka_w_gore
        .Left = Strzalka_w_gore.Left + Strzalka_w_gore.Width + 10 '' 10px odstêpu od ikony
        .Top = Strzalka_w_gore.Top
        .Width = Szerokosc_Prawego_Panelu - Wysokosc_Klawisza - 10
        .Height = Wysokosc_Klawisza
        .Caption = vbNewLine & "Obrót klocka"
        .Font.Bold = False
        .Font.Name = "Arial"
        .Font.Size = .Height * 0.35
        .ForeColor = RGB(200, 200, 200)
        .BackColor = RGB(0, 0, 0)
        .TextAlign = fmTextAlignLeft
    End With

    '' 3. STRZA£KA W DÓ£ (PRZYSPIESZENIE)
    Set Strzalka_w_dol = Me.Controls.Add("Forms.Label.1", "Strzalka_Dol", True)
    With Strzalka_w_dol
        .Left = Prawy_Margines
        .Top = Start_Instrukcji + (Odstep_Wierszy * 2)
        .Width = Wysokosc_Klawisza
        .Height = Wysokosc_Klawisza
        .Caption = "v"
        .Font.Bold = True
        .Font.Name = "Arial"
        .Font.Size = .Height * 0.6
        .ForeColor = RGB(255, 215, 0)
        .BackColor = RGB(20, 20, 20)
        .TextAlign = fmTextAlignCenter
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(100, 100, 100)
    End With
    
    Set Opis_strzalka_w_dol = Me.Controls.Add("Forms.Label.1", "Opis_Dol", True)
    With Opis_strzalka_w_dol
        .Left = Strzalka_w_dol.Left + Strzalka_w_dol.Width + 10
        .Top = Strzalka_w_dol.Top
        .Width = Szerokosc_Prawego_Panelu - Wysokosc_Klawisza - 10
        .Height = Wysokosc_Klawisza
        .Caption = vbNewLine & "W dó³ (szybciej)"
        .Font.Bold = False
        .Font.Name = "Arial"
        .Font.Size = .Height * 0.35
        .ForeColor = RGB(200, 200, 200)
        .BackColor = RGB(0, 0, 0)
        .TextAlign = fmTextAlignLeft
    End With

    '' 4. STRZA£KA W LEWO (RUCH)
    Set Strzalka_w_lewo = Me.Controls.Add("Forms.Label.1", "Strzalka_Lewo", True)
    With Strzalka_w_lewo
        .Left = Prawy_Margines
        .Top = Start_Instrukcji + (Odstep_Wierszy * 3)
        .Width = Wysokosc_Klawisza
        .Height = Wysokosc_Klawisza
        .Caption = "<"
        .Font.Bold = True
        .Font.Name = "Arial"
        .Font.Size = .Height * 0.6
        .ForeColor = RGB(255, 215, 0)
        .BackColor = RGB(20, 20, 20)
        .TextAlign = fmTextAlignCenter
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(100, 100, 100)
    End With
    
    Set Opis_strzalka_w_lewo = Me.Controls.Add("Forms.Label.1", "Opis_Lewo", True)
    With Opis_strzalka_w_lewo
        .Left = Strzalka_w_lewo.Left + Strzalka_w_lewo.Width + 10
        .Top = Strzalka_w_lewo.Top
        .Width = Szerokosc_Prawego_Panelu - Wysokosc_Klawisza - 10
        .Height = Wysokosc_Klawisza
        .Caption = vbNewLine & "Ruch w lewo"
        .Font.Bold = False
        .Font.Name = "Arial"
        .Font.Size = .Height * 0.35
        .ForeColor = RGB(200, 200, 200)
        .BackColor = RGB(0, 0, 0)
        .TextAlign = fmTextAlignLeft
    End With

    '' 5. STRZA£KA W PRAWO (RUCH)
    Set Strzalka_w_prawo = Me.Controls.Add("Forms.Label.1", "Strzalka_Prawo", True)
    With Strzalka_w_prawo
        .Left = Prawy_Margines
        .Top = Start_Instrukcji + (Odstep_Wierszy * 4)
        .Width = Wysokosc_Klawisza
        .Height = Wysokosc_Klawisza
        .Caption = ">"
        .Font.Bold = True
        .Font.Name = "Arial"
        .Font.Size = .Height * 0.6
        .ForeColor = RGB(255, 215, 0)
        .BackColor = RGB(20, 20, 20)
        .TextAlign = fmTextAlignCenter
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(100, 100, 100)
    End With
    
    Set Opis_strzalka_w_prawo = Me.Controls.Add("Forms.Label.1", "Opis_Prawo", True)
    With Opis_strzalka_w_prawo
        .Left = Strzalka_w_prawo.Left + Strzalka_w_prawo.Width + 10
        .Top = Strzalka_w_prawo.Top
        .Width = Szerokosc_Prawego_Panelu - Wysokosc_Klawisza - 10
        .Height = Wysokosc_Klawisza
        .Caption = vbNewLine & "Ruch w prawo"
        .Font.Bold = False
        .Font.Name = "Arial"
        .Font.Size = .Height * 0.35
        .ForeColor = RGB(200, 200, 200)
        .BackColor = RGB(0, 0, 0)
        .TextAlign = fmTextAlignLeft
    End With
    
    
    
    
    
    ''ustalenie pierwszych wspó³rzednych dla pierwszego klocka
    
    Kolumna = 6
    Wiersz = 2
    
    ''wprowadzenie losowoœci aby ka¿da gra nie zaczyna³a siê
    ''tym samym patternem
    Randomize
    
    
    Kolor_klocka = Losowanie_koloru_klocka()
    
    Ksztalt_klocka = Losowanie_ksztaltu_klocka()
    
    Rotacja_klocka = Losowanie_rotacji_klocka()
    
    Call Wczytaj_klocka(Ksztalt_klocka, Rotacja_klocka)
    
    Call Rysuj_klocka
    
    
    
    
End Sub

Private Sub UserForm_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
''makro pauzowania gry

''je¿eli wcisnieto spacje
''to pauzujemy i wyswietlamy specjalny user form
If KeyAscii = 32 Then
    If Gra_trwa = True Then
        Gra_trwa = False
        Pauza.Show
    End If
End If
    

End Sub

Private Sub Zamknij_tetrisa()

Gra_trwa = False


End Sub





Private Sub Zamknij_gre_Click()
''makro przycisku zamykania gry

Gra_trwa = False
Unload Ekran_gry
Unload Ekran_menu
Ekran_menu.Show
End Sub



Private Sub Zamknij_gre_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
'' makro do sterowania podœwietlaniem przycisku zamknij
If Gra_trwa = False Then Exit Sub ''<-- zabezpieczcenie

    ''je¿eli kolor przycisku jest ró¿ny od koloru podœwietlenia
    ''zmieñ na kolor podœwietlenia
    If Me.Zamknij_gre.BackColor <> KolorPodswietlenia Then
        Me.Zamknij_gre.BackColor = KolorPodswietlenia
    End If


End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
'' makro do indentyfikacji czy myszka jest na przycisku zamkniêcia
If Gra_trwa = False Then Exit Sub ''<-- zabezpieczcenie

    ''je¿eli kolor przycisku jest ró¿ny od koloru domyœlnego
    ''zmieñ na kolor domyœlny
    If Me.Zamknij_gre.BackColor <> KolorDomyslny Then
        Me.Zamknij_gre.BackColor = KolorDomyslny
    End If
    
End Sub



Private Sub UserForm_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
''makro pbs³uguj¹ce sterowanie klockiem
If Gra_trwa = False Then Exit Sub ''<-- zabezpieczcenie
    Dim c As Long
    Dim Kolizja As Boolean
    Kolizja = False
    
    ' 1. Gasimy obecn¹ kratkê, ¿eby nie najechaæ na ni¹ przy sprawdzaniu
    Call Zgas_klocka
    
    ' Zapamiêtujemy stary stan rotacji na wypadek cofania obrotu
    Dim Stara_Rotacja As Long
    Stara_Rotacja = Rotacja_klocka

    ' 2. ROBIMY "RUCH PRÓBNY" WED£UG WCIŒNIÊTEGO KLAWISZA
    Select Case KeyCode
        Case vbKeyLeft
            Kolumna = Kolumna - 1
        Case vbKeyRight
            Kolumna = Kolumna + 1
        Case vbKeyDown
            Wiersz = Wiersz + 1
        Case vbKeyUp
            Rotacja_klocka = Rotacja_klocka + 1
            If Rotacja_klocka > 4 Then Rotacja_klocka = 1
    End Select
    
    ' Przeliczamy nowe pozycje 4 kawa³ków dla wykonanego próbnego ruchu
    Call Wczytaj_klocka(Ksztalt_klocka, Rotacja_klocka)
    
    ' 3. SPRAWDZAMY CZY RUCH JEST LEGALNY (Dla g³ównego punktu)
    If Wiersz > 18 Or Wiersz < 1 Or Kolumna < 1 Or Kolumna > 10 Then
        Kolizja = True ' G³ówny punkt wylecia³ za mapê
    ElseIf Me.Controls("Kafel_" & Kolumna & "_" & Wiersz).BackColor <> RGB(0, 0, 0) Then
        Kolizja = True ' G³ówny punkt wszed³ w inny klocek
    End If
    
    ' Sprawdzamy czy ruch jest legalny (Dla pozosta³ych 3 kawa³ków)
    
    If Kolizja = False Then ' Sprawdzamy resztê tylko jeœli œrodek jest bezpieczny
        For c = 1 To 3
            ' Sprawdzamy wyjœcie poza œciany i sufit/dno
            If Pozycje_czesci(c, 1) < 1 Or Pozycje_czesci(c, 1) > 10 Or Pozycje_czesci(c, 2) < 1 Or Pozycje_czesci(c, 2) > 18 Then
                Kolizja = True
            ' Sprawdzamy wejœcie w inny klocek
            ElseIf Me.Controls("Kafel_" & Pozycje_czesci(c, 1) & "_" & Pozycje_czesci(c, 2)).BackColor <> RGB(0, 0, 0) Then
                Kolizja = True
            End If
        Next c
    End If
    
    ' 4. DECYZJA PO SPRAWDZENIU KOLIZJI
    If Kolizja = True Then
        ' COFAMY RUCH PRÓBNY, BO BY£ NIELEGALNY!
        Select Case KeyCode
            Case vbKeyLeft
                Kolumna = Kolumna + 1
            Case vbKeyRight
                Kolumna = Kolumna - 1
            Case vbKeyDown
                Wiersz = Wiersz - 1
            Case vbKeyUp
                Rotacja_klocka = Stara_Rotacja ' Przywracamy stary stan obrotu
        End Select
        ' Przeliczamy wspó³rzêdne z powrotem na "dobre"
        Call Wczytaj_klocka(Ksztalt_klocka, Rotacja_klocka)
    End If
    
    ' 5. Na koniec zawsze rysujemy klocka (w nowym miejscu lub w starym po cofniêciu)
    Call Rysuj_klocka
    
End Sub


Private Sub userform_activate()
''przy aktywaci userforma gra sie zaczyna
    Call Rozgrywka
    
End Sub

Private Sub Rozgrywka()
''makro pêtli gry dziêki któremu klocki spadaj¹
''i uk³adaj¹ siê na sobie

Dim Licznik_czasu As Long ''wartosc czasu przez który klocek wisi w powietrzu
Dim Kolizja As Boolean ''czy nast¹pi³o zderzenie
Dim Licznik_pelnych_pol As Long ''licznik tego czy wszystkie pola wiersza s¹ wype³nione
Dim Licznik_pelnych_wierszy As Long
Dim Licznik_pelnych_kolumn As Long

Dim v As Long
Dim b As Long


''prze³¹cznik czy gra jest uruchomiona
Gra_trwa = True

''licznik do kumulowania czasu dla spadania klocka
''je¿eli licznik osi¹ga odpowiedni¹ wartoœæ to
''przesuwa siê w dó³
Licznik_czasu = 0
    
    ''pêtla kontroluj¹ca grawitacje i sprawdzaj¹ca
    ''kolizje oraz generuj¹ca kolejne kolocki
    Do While Gra_trwa
        
        ''rozejrzenie siê po makrze i wykonanie zdarzeñ
        '' na przyk³ad zareagowanie na naciskanie klawiatury
        DoEvents
        
        ''je¿eli gra siê skoñczy³a to przerywamy
        ''i nie wykonujemy poleceñ odnosz¹cych siê
        ''do user forma "Ekran_gry" bo prawdopodobnie
        ''ju¿ zosta³ zamkniêty
        If Gra_trwa = False Then Exit Do
        
        ''uœpienie na 20 milisekund
        Sleep 20
        
        ''dodanie tych 20 milisekund do czasu
        ''przez który klocek nie spada
        Licznik_czasu = Licznik_czasu + 20
        
        Kolizja = False
        
        ''je¿eli ten czas dojdzie do np. 500
        ''to klocek spada
        If Licznik_czasu >= Szybkosc_spadania Then
            
            ''je¿eli licznik czasu ma odpowiedni¹ wartoœæ
            ''to obecny klocek gaœnie
            Call Zgas_klocka
            
            
            ''sprawdzamy czy je¿eli klocek przesunie siê
            ''o jeden w dó³ to czy dojdzie do kolizji
            Wiersz = Wiersz + 1
            Call Wczytaj_klocka(Ksztalt_klocka, Rotacja_klocka)
            
            ''sprawdzanie czy nastêpuje uderzenie
            ''w dno g³ównej czesci klocka
            If Wiersz > 18 Then
                Kolizja = True
            
            ''sprawdzenie czy g³ówna czesc klocka
            ''nie nachodzi na inny klocke
            ElseIf Me.Controls("Kafel_" & Kolumna & "_" & Wiersz).BackColor <> RGB(0, 0, 0) Then
                Kolizja = True
            End If
            
            ''sprawdzenie tego samego dla pozostalych czesci klocka
            For c = 1 To 3
                If Pozycje_czesci(c, 2) > 18 Then
                    Kolizja = True
                ElseIf Me.Controls("Kafel_" & Pozycje_czesci(c, 1) & "_" & Pozycje_czesci(c, 2)).BackColor <> RGB(0, 0, 0) Then
                    Kolizja = True
                End If
        
                   
            Next c
            
                
              
            
            
            
            ''Instrukcja do wspó³rzêdnych w zale¿noœci czy
            ''klocek dotkn¹³ dna
            If Kolizja = True Then
            
                ''Je¿eli nastêpuje kolizja to ustawiam
                ''pozycje dla nowego klocka oraz losuje mu
                ''kolor
                    Wiersz = Wiersz - 1
                    Call Wczytaj_klocka(Ksztalt_klocka, Rotacja_klocka)
                    Call Rysuj_klocka
                    
                ''Pêtla usuwaj¹ca pe³ne wiersze
                ''Przechodzi ona po wierszach od do³u do góry i je¿eli widzi
                ''¿e 10 klocków jest w wierszu to maluje
                ''ka¿d¹ kratke na kolor który jest nad ni¹
                Licznik_pelnych_wierszy = 0
                i = 18
                Do While i > 1
                    
                    Licznik_pelnych_pol = 0
                    
                    For j = 1 To 10
                    
                        If Me.Controls("Kafel_" & j & "_" & i).BackColor <> RGB(0, 0, 0) Then
                            Licznik_pelnych_pol = Licznik_pelnych_pol + 1
                        End If
                    Next j
                    
                    If Licznik_pelnych_pol = 10 Then
                        
                        ''dodanie punktow za ka¿dy skasowany poziom
                        Wartosc_punktow = Wartosc_punktow + 10
                        Me.Controls("Punkty_Label").Caption = Wartosc_punktow
                        
                        
                        L = i
                        Do While L > 1
                        
                            For k = 1 To 10
                        
                                Me.Controls("Kafel_" & k & "_" & L).BackColor = Me.Controls("Kafel_" & k & "_" & L - 1).BackColor
                                
                                
                            Next k
                            
                            
                            L = L - 1
                        Loop
                        
                        For k = 1 To 10
                            Me.Controls("Kafel_" & k & "_1").BackColor = RGB(0, 0, 0)
                        Next k
                    
                    Else
                    i = i - 1
                    End If
                    
                Loop
                
                
            
            
                
                
            '' ZAWSZE spawniemy klocka na samej górze
            Wiersz = 1
            Kolumna = 6
            
            Kolor_klocka = Losowanie_koloru_klocka()
            Rotacja_klocka = Losowanie_rotacji_klocka()
            Ksztalt_klocka = Losowanie_ksztaltu_klocka()
            
            Call Wczytaj_klocka(Ksztalt_klocka, Rotacja_klocka)
            
                ''sprawdzenie czy nastêpuje przegrana
                ''poprzez sprobowanie kazdej rotacji i kszta³u klocka
                ''i jezeli nie da sie go zmiescic to gra
                ''siê koñczy
                If Sprawdz_Koniec_Gry() = True Then
                    '' Jeœli nie ma miejsca dla nowego klocka w losowej rotacji -> GAME OVER
                    
                    For v = 1 To 5
                        For b = 1 To 4
                            Call Wczytaj_klocka(v, b)
                            If Sprawdz_Koniec_Gry() = False Then
                                
                                Znaleziono = True
                                
                                Ksztalt_klocka = v
                                Rotacja_klocka = b
                                Call Rysuj_klocka
                                
                                Exit For
                                    
                            End If
                        Next b
                        If Znaleziono = True Then Exit For
                    Next v
                    
                End If
                        
                    
                If Sprawdz_Koniec_Gry() = True Then
                            
        '''''''AKTUALIZACJA NOWEGO NAJLEPSZEGO WYNIKU - WERSJA Z ZAPAMIÊTYWANIEM W KODZIE''''''''''''
                                'jeœli mamy zaufany dostêp to przerabiamy kod w module "REKORDY_NIE_USUWAC". jesli nie to tylko chwilowo zapamietujemy nowy najlepszy wynik
                                    If Szybkosc_spadania = 500 And Wartosc_punktow > Pkt_M Then
                                        If Czy_Zaufany_Dostep_VBA() = True Then
                                            ThisWorkbook.VBProject.VBComponents("REKORDY_NIE_USUWAC").CodeModule.ReplaceLine 2, "Pomoc_M = " & Wartosc_punktow
                                        End If
                                        Pkt_M = Wartosc_punktow
                                    End If
                                    If Szybkosc_spadania = 200 And Wartosc_punktow > Pkt_W Then
                                        If Czy_Zaufany_Dostep_VBA() = True Then
                                            ThisWorkbook.VBProject.VBComponents("REKORDY_NIE_USUWAC").CodeModule.ReplaceLine 3, "Pomoc_W = " & Wartosc_punktow
                                        End If
                                        Pkt_W = Wartosc_punktow
                                    End If
                                    If Szybkosc_spadania = 50 And Wartosc_punktow > Pkt_B Then
                                        If Czy_Zaufany_Dostep_VBA() = True Then
                                            ThisWorkbook.VBProject.VBComponents("REKORDY_NIE_USUWAC").CodeModule.ReplaceLine 4, "Pomoc_B = " & Wartosc_punktow
                                        End If
                                        Pkt_B = Wartosc_punktow
                                    End If
                                
    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
                                    
                                    Call Zamknij_tetrisa
                                    
                                    Komunikat_porazki.Show
                                    Exit Do
                End If
                
                    
                
            
            
        Else

            '' [To odnosi siê do IF Kolizja = True]
            '' Je¿eli nie ma kolizji w trakcie spadania, klocek po prostu siê rysuje ni¿ej
            Call Rysuj_klocka
      
           
            ''resetuje czas do spadania
            Licznik_czasu = 0
        
        End If
        
    ''to dotyczy if licznik czasu
    End If
        
        
        
    Loop
    
    

End Sub

Private Function Losowanie_koloru_klocka() As Long
''funkcja losuj¹ce kolor dla spadaj¹cego klocka

Dim Wylosowana_liczba

    ''losowanie liczby od 1 do 7
    Wylosowana_liczba = Int(7 * Rnd()) + 1
    
    ''inny kolor dla kazdej liczby
    Select Case Wylosowana_liczba
        Case 1: Losowanie_koloru_klocka = RGB(0, 247, 255)  ' Morski / G³êboki Turkus
        Case 2: Losowanie_koloru_klocka = RGB(0, 0, 255)  ' Czysty Niebieski
        Case 3: Losowanie_koloru_klocka = RGB(255, 131, 0)  ' WyraŸny Pomarañczowy
        Case 4: Losowanie_koloru_klocka = RGB(231, 255, 0)  ' S³oneczny (nie ra¿¹cy) ¯ó³ty
        Case 5: Losowanie_koloru_klocka = RGB(0, 255, 18)  ' Soczysta, naturalna Zieleñ
        Case 6: Losowanie_koloru_klocka = RGB(181, 0, 255)  ' G³êboki Fiolet
        Case 7: Losowanie_koloru_klocka = RGB(255, 0, 0)   ' czerwony
    End Select


End Function

Private Function Losowanie_ksztaltu_klocka() As Long
''funkcja losuj¹ce ksztalt dla spadaj¹cego klocka

Dim Wylosowana_liczba

    ''losowanie liczby od 1 do 7
    Wylosowana_liczba = Int(5 * Rnd()) + 1
    
    ''inny kolor dla kazdej liczby
    Select Case Wylosowana_liczba
        Case 1: Losowanie_ksztaltu_klocka = 1
        Case 2: Losowanie_ksztaltu_klocka = 2
        Case 3: Losowanie_ksztaltu_klocka = 3
        Case 4: Losowanie_ksztaltu_klocka = 4
        Case 5: Losowanie_ksztaltu_klocka = 5
        
    End Select


End Function

Private Function Losowanie_rotacji_klocka() As Long
''funkcja losuj¹ce rotacje dla spadaj¹cego klocka

Dim Wylosowana_liczba

    ''losowanie liczby od 1 do 7
    Wylosowana_liczba = Int(4 * Rnd()) + 1
    
    ''inny kolor dla kazdej liczby
    Select Case Wylosowana_liczba
        Case 1: Losowanie_rotacji_klocka = 1
        Case 2: Losowanie_rotacji_klocka = 2
        Case 3: Losowanie_rotacji_klocka = 3
        Case 4: Losowanie_rotacji_klocka = 4
       
        
    End Select


End Function




Private Sub Wczytaj_klocka(Ksztalt_klocka As Long, Rotacja_klocka As Long)

''makro wczytujace wspó³rzêdne wszystkich czêœci klocka na siatce
''bazujace na wylosowanej rotacji i ksztalcie


    Select Case Ksztalt_klocka
        
        Case 1 ''kwadrat
         Pozycje_czesci(1, 1) = Kolumna: Pozycje_czesci(1, 2) = Wiersz + 1 ''spód
         Pozycje_czesci(2, 1) = Kolumna - 1: Pozycje_czesci(2, 2) = Wiersz + 1 ''spód
         Pozycje_czesci(3, 1) = Kolumna - 1: Pozycje_czesci(3, 2) = Wiersz
         
     
        Case 2 ''linia
         
            
            Select Case Rotacja_klocka
                Case 1
                                                                                      ' []
                    Pozycje_czesci(1, 1) = Kolumna: Pozycje_czesci(1, 2) = Wiersz + 1 ' []*
                    Pozycje_czesci(2, 1) = Kolumna: Pozycje_czesci(2, 2) = Wiersz - 1 ' []
                    Pozycje_czesci(3, 1) = Kolumna: Pozycje_czesci(3, 2) = Wiersz + 2 ' []
                Case 3
                    
                    
                    
                    Pozycje_czesci(1, 1) = Kolumna: Pozycje_czesci(1, 2) = Wiersz - 1 '   []
                    Pozycje_czesci(2, 1) = Kolumna: Pozycje_czesci(2, 2) = Wiersz + 1 '   []*
                    Pozycje_czesci(3, 1) = Kolumna: Pozycje_czesci(3, 2) = Wiersz + 2 '   []
                                                                                      '   []
                    

                Case 2
                    
                    Pozycje_czesci(1, 1) = Kolumna - 2: Pozycje_czesci(1, 2) = Wiersz
                    Pozycje_czesci(2, 1) = Kolumna + 1: Pozycje_czesci(2, 2) = Wiersz ' [][][][]
                    Pozycje_czesci(3, 1) = Kolumna - 1: Pozycje_czesci(3, 2) = Wiersz '      *
                Case 4
                    
                    Pozycje_czesci(1, 1) = Kolumna - 1: Pozycje_czesci(1, 2) = Wiersz
                    Pozycje_czesci(2, 1) = Kolumna + 2: Pozycje_czesci(2, 2) = Wiersz '   *
                    Pozycje_czesci(3, 1) = Kolumna + 1: Pozycje_czesci(3, 2) = Wiersz ' [][][][]
        
            End Select
    
        Case 3 ''trójkat
        
            Select Case Rotacja_klocka
                    Case 1
                                                                                          '   []
                        Pozycje_czesci(1, 1) = Kolumna: Pozycje_czesci(1, 2) = Wiersz + 1 ' [][]*
                        Pozycje_czesci(2, 1) = Kolumna: Pozycje_czesci(2, 2) = Wiersz - 1 '   []
                        Pozycje_czesci(3, 1) = Kolumna - 1: Pozycje_czesci(3, 2) = Wiersz '
                        
                    Case 2
                       
                        Pozycje_czesci(1, 1) = Kolumna: Pozycje_czesci(1, 2) = Wiersz - 1  '   []
                        Pozycje_czesci(2, 1) = Kolumna + 1: Pozycje_czesci(2, 2) = Wiersz  ' [][][]
                        Pozycje_czesci(3, 1) = Kolumna - 1: Pozycje_czesci(3, 2) = Wiersz  '   *
                                                                                           
                        
                    Case 3
                        
                        Pozycje_czesci(1, 1) = Kolumna + 1: Pozycje_czesci(1, 2) = Wiersz '  []
                        Pozycje_czesci(2, 1) = Kolumna: Pozycje_czesci(2, 2) = Wiersz - 1 ' *[][]
                        Pozycje_czesci(3, 1) = Kolumna: Pozycje_czesci(3, 2) = Wiersz + 1 '  []
                    Case 4
                        
                        Pozycje_czesci(1, 1) = Kolumna - 1: Pozycje_czesci(1, 2) = Wiersz '   *
                        Pozycje_czesci(2, 1) = Kolumna: Pozycje_czesci(2, 2) = Wiersz + 1 ' [][][]
                        Pozycje_czesci(3, 1) = Kolumna + 1: Pozycje_czesci(3, 2) = Wiersz '   []
            
            End Select
        
        
         
     
        Case 4 '' litera L
        
        
        
            Select Case Rotacja_klocka
                    Case 1
                                                                                          '
                        Pozycje_czesci(1, 1) = Kolumna + 1: Pozycje_czesci(1, 2) = Wiersz '  []
                        Pozycje_czesci(2, 1) = Kolumna - 1: Pozycje_czesci(2, 2) = Wiersz '  [][][]
                        Pozycje_czesci(3, 1) = Kolumna - 1: Pozycje_czesci(3, 2) = Wiersz - 1 '    *
                        
                    Case 2
                       
                        Pozycje_czesci(1, 1) = Kolumna: Pozycje_czesci(1, 2) = Wiersz - 1     '   [][]
                        Pozycje_czesci(2, 1) = Kolumna + 1: Pozycje_czesci(2, 2) = Wiersz - 1 '  *[]
                        Pozycje_czesci(3, 1) = Kolumna: Pozycje_czesci(3, 2) = Wiersz + 1     '   []
                                                                                           
                        
                    Case 3
                        
                        Pozycje_czesci(1, 1) = Kolumna + 1: Pozycje_czesci(1, 2) = Wiersz     '   *
                        Pozycje_czesci(2, 1) = Kolumna + 1: Pozycje_czesci(2, 2) = Wiersz + 1 ' [][][]
                        Pozycje_czesci(3, 1) = Kolumna - 1: Pozycje_czesci(3, 2) = Wiersz     '     []
                    Case 4
                        
                        Pozycje_czesci(1, 1) = Kolumna: Pozycje_czesci(1, 2) = Wiersz - 1     '   []
                        Pozycje_czesci(2, 1) = Kolumna: Pozycje_czesci(2, 2) = Wiersz + 1     '   []*
                        Pozycje_czesci(3, 1) = Kolumna - 1: Pozycje_czesci(3, 2) = Wiersz + 1 ' [][]
            
            End Select
         
         
     
        Case 5 ''w¹¿
        
            Select Case Rotacja_klocka
                       Case 1
                                                                                             '   *
                           Pozycje_czesci(1, 1) = Kolumna - 1: Pozycje_czesci(1, 2) = Wiersz ' [][]
                           Pozycje_czesci(2, 1) = Kolumna: Pozycje_czesci(2, 2) = Wiersz + 1 '   [][]
                           Pozycje_czesci(3, 1) = Kolumna + 1: Pozycje_czesci(3, 2) = Wiersz + 1 '
                           
                       Case 2
                          
                           Pozycje_czesci(1, 1) = Kolumna: Pozycje_czesci(1, 2) = Wiersz - 1     '   []
                           Pozycje_czesci(2, 1) = Kolumna - 1: Pozycje_czesci(2, 2) = Wiersz     ' [][]*
                           Pozycje_czesci(3, 1) = Kolumna - 1: Pozycje_czesci(3, 2) = Wiersz + 1 ' []
                                                                                              
                           
                       Case 3
                           
                           Pozycje_czesci(1, 1) = Kolumna + 1: Pozycje_czesci(1, 2) = Wiersz     '
                           Pozycje_czesci(2, 1) = Kolumna - 1: Pozycje_czesci(2, 2) = Wiersz - 1 ' [][]
                           Pozycje_czesci(3, 1) = Kolumna: Pozycje_czesci(3, 2) = Wiersz - 1     '   [][]
                                                                                                 '   *
                       Case 4
                           
                           Pozycje_czesci(1, 1) = Kolumna + 1: Pozycje_czesci(1, 2) = Wiersz - 1   '    []
                           Pozycje_czesci(2, 1) = Kolumna + 1: Pozycje_czesci(2, 2) = Wiersz       ' *[][]
                           Pozycje_czesci(3, 1) = Kolumna: Pozycje_czesci(3, 2) = Wiersz + 1       '  []
               
            End Select
    End Select
    
End Sub



Private Sub Rysuj_klocka()
''makro uzywajace zmiennych
''wczytywanych przez makro :wczytaj_klocka"
''do narysowania klocka
  
        
        On Error Resume Next
        Me.Controls("Kafel_" & Kolumna & "_" & Wiersz).BackColor = Kolor_klocka
        Me.Controls("Kafel_" & Pozycje_czesci(1, 1) & "_" & Pozycje_czesci(1, 2)).BackColor = Kolor_klocka
        Me.Controls("Kafel_" & Pozycje_czesci(2, 1) & "_" & Pozycje_czesci(2, 2)).BackColor = Kolor_klocka
        Me.Controls("Kafel_" & Pozycje_czesci(3, 1) & "_" & Pozycje_czesci(3, 2)).BackColor = Kolor_klocka
        On Error GoTo 0

End Sub

Private Sub Zgas_klocka()
''makro do gaszenia poprzedniej pozycji klocka

On Error Resume Next
        Me.Controls("Kafel_" & Kolumna & "_" & Wiersz).BackColor = RGB(0, 0, 0)
        Me.Controls("Kafel_" & Pozycje_czesci(1, 1) & "_" & Pozycje_czesci(1, 2)).BackColor = RGB(0, 0, 0)
        Me.Controls("Kafel_" & Pozycje_czesci(2, 1) & "_" & Pozycje_czesci(2, 2)).BackColor = RGB(0, 0, 0)
        Me.Controls("Kafel_" & Pozycje_czesci(3, 1) & "_" & Pozycje_czesci(3, 2)).BackColor = RGB(0, 0, 0)
On Error GoTo 0


End Sub

Private Function Sprawdz_Koniec_Gry() As Boolean
''funkcja sprawdzajaca czy nowy klocek
''mo¿e sie pojawiæ

    Dim Czy_zajete As Boolean
    Czy_zajete = False
    
    '' 1. Sprawdzamy g³ówny kafelek klocka
    If Me.Controls("Kafel_" & Kolumna & "_" & Wiersz).BackColor <> RGB(0, 0, 0) Then
        Czy_zajete = True
    End If
            
    '' 2. Sprawdzamy 3 pozosta³e czêœci
    Dim c As Integer
    For c = 1 To 3
        '' Zabezpieczenie, ¿eby nie sprawdzaæ kafelków poza plansz¹
        If Pozycje_czesci(c, 2) >= 1 And Pozycje_czesci(c, 2) <= 18 And Pozycje_czesci(c, 1) >= 1 And Pozycje_czesci(c, 1) <= 10 Then
            If Me.Controls("Kafel_" & Pozycje_czesci(c, 1) & "_" & Pozycje_czesci(c, 2)).BackColor <> RGB(0, 0, 0) Then
                Czy_zajete = True
            End If
        End If
    Next c
    
    '' Zwracamy wynik
    Sprawdz_Koniec_Gry = Czy_zajete
End Function






