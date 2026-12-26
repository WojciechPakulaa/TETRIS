VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Ekran_menu 
   Caption         =   "UserForm1"
   ClientHeight    =   3036
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   4584
   OleObjectBlob   =   "Ekran_menu.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Ekran_menu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'zmienne zapamiêtuj¹ce, czy jakikolwiek przyciski s¹ podœwietlone
    Dim Zamknij_Podswietlone As Boolean
    Dim Graj_Podswietlone As Boolean

'sta³e koloru do obs³ugi przycisku zamkniêcia (i nie tylko)
    Private Const KolorDomyslny As Long = 13158600 ''szary
    Private Const KolorPodswietlenia1 As Long = 255 ''czerwony
    Private Const KolorPodswietlenia2 As Long = 1244928 ''zielony
    Private Const KolorPodswietlenia3 As Long = 33791 ''pomarañczowy
    Private Const KolorPodswietlenia5 As Long = 16711680 ''niebieski

'Kod umo¿liwiaj¹cy skorzystanie z funkcji sleep
    #If VBA7 Then
        Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    #Else
        Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    #End If


''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
''KOD Z ZAJEÆ TRZECICH POZWALAJ¥CY NA UTWORZENIE PE£NOEKRANOWEGO USER_FORMA
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Formularz UserForm bez paska tytu³owego, wyœwietlany na ca³¹ rozdzielczoœæ ekranu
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
'Deklaracja sta³ych do ustalania wielkoœci userforma menu
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    Const GWL_STYLE = -16
    Const WS_CAPTION = &HC00000
    
    Const SM_CXSCREEN = 0 'szerokoœæ ekranu
    Const SM_CYSCREEN = 1 'wysokoœæ ekranu
    
    Const LOGPIXELSX = 88 'do okreœlenia wielkoœci pixela





''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'PROCEDURY W£AŒCIWE - MENU
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
Private Sub userform_activate()
'''''POZYCJONOWANIE, BRAK PASKA I ROZMIAR'''''
'Wymuszamy pozycjonowanie rêczne
    Me.StartUpPosition = 0
    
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
    
'Rozmiar formularza UserForm i jego pozycjonowanie
    With Me
        .Top = 0
        .Left = 0
        .Height = GetSystemMetrics(SM_CYSCREEN) * RozmiarPixela
        .Width = GetSystemMetrics(SM_CXSCREEN) * RozmiarPixela
        .BackColor = RGB(0, 0, 0)
    End With

'defaultowo szybkosc_spadanie to 500 (zawsze musi byæ > 0 do obslugi zmiany kolorow tytulu)
   Szybkosc_spadania = 500
   
   
'''''ZAPAMIÊTYWANIE NAJLEPSZEGO WYNIKU - WIÊCEJ W MODULE "REKORDY_NIE_USUWAC"'''''
'jesli zaufany dostêp to opieramy siê na zmienych pomoc które zapamiêtuj¹ poprzednie rekordy
    If Rekordy_Wczytane = False Then
        If Czy_Zaufany_Dostep_VBA() = True Then
            Call Wczytaj_Rekordy
        ElseIf Czy_Zaufany_Dostep_VBA() = False Then
            Pomoc_M = 0
            Pomoc_W = 0
            Pomoc_B = 0
        End If
    
    'jesli pomoc wieksza od pkt to znaczy ze pewnie dostep do edytowania kodu przyznany i cos tam sie nadpisalo
    'nie chcemy stracic rekordu wiec nadpisujemy
        If Pkt_M < Pomoc_M Then Pkt_M = Pomoc_M
        If Pkt_W < Pomoc_W Then Pkt_W = Pomoc_W
        If Pkt_B < Pomoc_B Then Pkt_B = Pomoc_B
   End If
   
'''''WSTAWIANIE FORMANTÓW CZY JAK TO SIÊ TAM NAZYWA£O'''''
'Rozmiar i po³o¿enie formantów bêdzie dostosowywany do rozmiarów Excela
    Dim H As Double
    H = Me.Height * 0.1


'''''T£O'''''
    With Tlo_menu
        .Left = Me.Width * 0.3
        .Top = 0
        .Height = Me.Height
        .Width = Me.Width * 0.4
        .Caption = ""
        .ForeColor = RGB(0, 255, 255)
        .BackColor = RGB(10, 10, 25)
        .TextAlign = fmTextAlignCenter
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(150, 150, 200)
        .ZOrder 1
    End With
    
    
'''''TYTU£'''''
    Dim Odstep As Double 'odstep pomiedzy literami
    Odstep = H * 0.7
    
'Litera T (pierwsza)
    With Tytul_T
        .Left = (Me.Width / 2) - (2.5 * Odstep) - (H / 2)
        .Top = 10
        .Height = H
        .Width = H
        .Caption = "T"
        .Font.Bold = True
        .Font.Size = 56
        .Font.Name = "Verdana Pro Black"
        .ForeColor = RGB(0, 247, 255)
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
    End With
  
'Litera E
    With Tytul_E
        .Left = (Me.Width / 2) - (1.5 * Odstep) - (H / 2)
        .Top = 10
        .Height = H
        .Width = H
        .Caption = "E"
        .Font.Bold = True
        .Font.Size = 56
        .Font.Name = "Verdana Pro Black"
        .ForeColor = RGB(0, 0, 255)
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
    End With
    
'Litera T (druga)
    With Tytul_TM
        .Left = (Me.Width / 2) - (0.5 * Odstep) - (H / 2)
        .Top = 10
        .Height = H
        .Width = H
        .Caption = "T"
        .Font.Bold = True
        .Font.Size = 56
        .Font.Name = "Verdana Pro Black"
        .ForeColor = RGB(255, 131, 0)
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
    End With
    
'Litera R
    With Tytul_R
        .Left = (Me.Width / 2) + (0.5 * Odstep) - (H / 2)
        .Top = 10
        .Height = H
        .Width = H
        .Caption = "R"
        .Font.Bold = True
        .Font.Size = 56
        .Font.Name = "Verdana Pro Black"
        .ForeColor = RGB(231, 255, 0)
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
    End With
    
'Litera I
    With Tytul_I
        .Left = (Me.Width / 2) + (1.5 * Odstep) - (H / 2)
        .Top = 10
        .Height = H
        .Width = H
        .Caption = "I"
        .Font.Bold = True
        .Font.Size = 56
        .Font.Name = "Verdana Pro Black"
        .ForeColor = RGB(0, 255, 18)
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
    End With
    
'Litera S
    With Tytul_S
        .Left = (Me.Width / 2) + (2.5 * Odstep) - (H / 2)
        .Top = 10
        .Height = H
        .Width = H
        .Caption = "S"
        .Font.Bold = True
        .Font.Size = 56
        .Font.Name = "Verdana Pro Black"
        .ForeColor = RGB(181, 0, 255)
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
    End With
    
    
'''''PRZYCISK ZAMKNIJ MENU'''''
    With Zamknij_menu
        .Left = Me.Width - Me.Height * 0.06
        .Top = 0
        .Height = Me.Height * 0.05
        .Width = Me.Height * 0.06
        .Caption = "X"
        .Font.Bold = True
        .Font.Size = 27
        .Font.Name = "Arial"
        .ForeColor = RGB(255, 255, 255)
        .BackColor = KolorDomyslny
        .TextAlign = fmTextAlignCenter
    End With
    
    
'''''TLO POZIOMOW TRUDNOSCI'''''
    With Tlo_Poziomy
        .Top = Me.Height * 0.2
        .Left = Me.Width * 0.35
        .Height = Me.Height * 0.24
        .Width = Me.Width * 0.3
        .BackColor = RGB(30, 30, 50)
        .Caption = ""
        .ZOrder 0
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(150, 150, 200)
    End With


'''''POZIOMY TRUDNOŒCI'''''
'W poziomach trudnosci option buttony wykorzystujemy do przesy³ania danych o poziomie trudnoœci
'i w celach wizualnych (fajne to zaznaczanie kó³ek). Labele wykorzystujemy bo captiony w option buttonach
'brzydko siê robi³y (przy klikniêciu pojawai³y siê obramówki captiona
    
'minionek
    With OB_easy
        .Top = Me.Height * 0.25
        .Left = Me.Width * 0.38
        .Height = 15
        .Width = 15
        .Caption = ""
        .BackStyle = fmBackStyleTransparent
        .ZOrder 0
    End With
    
    With Label_Easy
        .Top = OB_easy.Top - 4
        .Left = Me.Width * 0.38 + 10
        .Height = Me.Height * 0.1
        .Width = Me.Width * 0.24
        .Caption = "POZIOM MINIONEK"
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        .Font.Bold = True
        .Font.Size = 24
        .Font.Name = "Bradley Hand ITC"
        .ForeColor = KolorPodswietlenia2
        .BackColor = RGB(0, 0, 0)
        .BackStyle = fmBackStyleTransparent
        .ZOrder 0
    End With
    
'wiking
    With OB_medium
        .Top = Me.Height * 0.31
        .Left = Me.Width * 0.38
        .Height = 15
        .Width = 15
        .Caption = ""
        .BackStyle = fmBackStyleTransparent
        .ZOrder 0
    End With
    
    With Label_medium
        .Top = OB_medium.Top - 7
        .Left = Me.Width * 0.38 + 10
        .Height = Me.Height * 0.1
        .Width = Me.Width * 0.24
        .Caption = "POZIOM WIKING"
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        .Font.Bold = True
        .Font.Size = 24
        .Font.Name = "Arial"
        .ForeColor = KolorPodswietlenia3
        .BackColor = RGB(0, 0, 0)
        .BackStyle = fmBackStyleTransparent
        .ZOrder 0
    End With
    
'BEEEESSSTIAAAAAAAA - CHOWAJ SIÊ KTO MO¯E! KREW, POT I £ZY. (strusie wsadzaj¹ g³owy w piasek)
    With OB_hard
        .Top = Me.Height * 0.37
        .Left = Me.Width * 0.38
        .Height = 15
        .Width = 15
        .Caption = ""
        .BackStyle = fmBackStyleTransparent
        .ZOrder 0
    End With
    
    With Label_Hard
        .Top = OB_hard.Top - 10
        .Left = Me.Width * 0.38 + 10
        .Height = Me.Height * 0.08
        .Width = Me.Width * 0.24
        .Caption = "POZIOM BESTIA"
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        .Font.Bold = True
        .Font.Size = 24
        .Font.Name = "Elephant"
        .ForeColor = KolorPodswietlenia1
        .BackColor = RGB(0, 0, 0)
        .BackStyle = fmBackStyleTransparent
        .ZOrder 0
    End With
  
  
'''''PRZYCISK GRAJ'''''
    With CB_graj
        .Top = Me.Height * 0.5
        .Height = Me.Height * 0.14
        .Width = Me.Width * 0.14
        .Left = Me.Width * 0.43
        .Enabled = False    'przed wybraniem poziomu nie mo¿na rozpocz¹æ gry
        .Caption = "GRAJ"
        .Font.Bold = True
        .Font.Size = 44
        .Font.Name = "Verdana Pro Black"
        .ForeColor = RGB(255, 255, 255)
        .BackColor = KolorDomyslny
    End With
    
    
'''''PRZYCISK O AUTORACH''''''
    With CB_autorzy
        .Top = Me.Height * 0.95
        .Height = Me.Height * 0.03
        .Width = Me.Width * 0.06
        .Left = Me.Width * 0.47
        .Caption = "O AUTORACH"
        .Font.Bold = True
        .Font.Size = 6
        .Font.Name = "Times New Roman"
        .ForeColor = RGB(255, 255, 255)
        .BackColor = KolorPodswietlenia5
    End With


'''''EKRANY PRZEJŒCIA POMIEDZY MENU A GR¥'''''
    With L1
        .Top = 0
        .Left = 0
        .Height = 0
        .Width = 0
        .Caption = "3"
        .Font.Bold = True
        .Font.Size = 200
        .Font.Name = "Verdana Pro Black"
        .ForeColor = KolorPodswietlenia2
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
    End With
    
    With L2
        .Top = 0
        .Left = 0
        .Height = 0
        .Width = 0
        .Caption = "2"
        .Font.Bold = True
        .Font.Size = 200
        .Font.Name = "Verdana Pro Black"
        .ForeColor = KolorPodswietlenia3
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
    End With
    
    With L3
        .Top = 0
        .Left = 0
        .Height = 0
        .Width = 0
        .Caption = "1"
        .Font.Bold = True
        .Font.Size = 200
        .Font.Name = "Verdana Pro Black"
        .ForeColor = KolorPodswietlenia1
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
    End With


'''''NAJLEPSZE WYNIKI'''''
'T³o do rekordów
    With Frame_wyniki
        .Top = Me.Height * 0.7
        .Left = Me.Width * 0.35
        .Height = Me.Height * 0.21
        .Width = Me.Width * 0.3
        .BackColor = RGB(90, 0, 160)
        .Caption = ""
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(150, 150, 200)
    End With
       
    With L_Pkt_M    'Minionek
        .Top = Me.Height * 0.72
        .Left = Me.Width * 0.35
        .Height = Frame_wyniki.Height / 3
        .Width = Frame_wyniki.Width
        .Caption = "Najlepszy wynik minionka: " & Pkt_M
        .Font.Bold = True
        .Font.Size = 14
        .Font.Name = "Verdana Pro Black"
        .ForeColor = RGB(255, 255, 255)
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
        .ZOrder 0
    End With

    With L_Pkt_W    'Wiking
        .Top = Me.Height * 0.72 + Frame_wyniki.Height / 3
        .Left = Me.Width * 0.35
        .Height = Frame_wyniki.Height / 3
        .Width = Frame_wyniki.Width
        .Caption = "Najlepszy wynik wikinga: " & Pkt_W
        .Font.Bold = True
        .Font.Size = 14
        .Font.Name = "Verdana Pro Black"
        .ForeColor = RGB(255, 255, 255)
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
        .ZOrder 0
    End With

    With L_Pkt_B    'BEEEESSSTIAAAAAAAA - CHOWAJ SIÊ KTO MO¯E! KREW, POT I £ZY. (strusie wsadzaj¹ g³owy w piasek)
        .Top = Me.Height * 0.72 + Frame_wyniki.Height * 2 / 3
        .Left = Me.Width * 0.35
        .Height = Frame_wyniki.Height / 3
        .Width = Frame_wyniki.Width
        .Caption = "Najlepszy wynik bestii: " & Pkt_B
        .Font.Bold = True
        .Font.Size = 14
        .Font.Name = "Verdana Pro Black"
        .ForeColor = RGB(255, 255, 255)
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
        .ZOrder 0
    End With
    
    
'''''USUN REKORDY'''''
    With CB_reset
        .Top = Me.Height * 0.7
        .Left = Me.Width * 0.65
        .Height = Me.Height * 0.18
        .Width = Me.Width * 0.03
        .BackColor = RGB(255, 0, 0)
        .ForeColor = RGB(255, 255, 255)
        .Caption = "R" & vbNewLine & "E" & vbNewLine & "S" & vbNewLine & _
        "E" & vbNewLine & "T"
        .Font.Bold = True
        .Font.Size = 14
        .Font.Name = "Verdana Pro Black"
    End With

'Przycisk do informowaniu o opcji zapisywania po zamkniêciu arkusza - WIÊCEJ W UserFrom "Komunikat_Dostepu"
    With CB_info
        .Top = Me.Height * 0.88
        .Left = Me.Width * 0.65
        .Height = Me.Height * 0.03
        .Width = Me.Width * 0.03
        .BackColor = RGB(255, 0, 0)
        .ForeColor = RGB(255, 255, 255)
        .Caption = "i"
        .Font.Bold = True
        .Font.Size = 10
        .Font.Name = "Verdana Pro Black"
    End With


'''''PÊTLA ZMIENIANIA KOLORÓW TYTU£U + AKTUALIZACJA PUNKTACJI'''''
'zmienna wyznaczaj¹ce prêdkoœæ zmiany kolorkow
    Dim Czas_Czekania As Long
'j to zmienna która pomaga w p³ynnoœci dzia³ania menu. Jest poœrednikiem pomiêdzy Wybran¹ czêstotliwoœci¹ zmiany kolorków,
'a innymi operacjami w menu (jak np naje¿d¿anie na przyciski GRAJ i zamknij menu)
    Dim j As Long
    
    Menu_Trwa = True
    Do While Menu_Trwa
    
'zabezpieczenie - update punktacji (na wszelki wypadek... nigdy nie zaszkodzi...)
    If Pomoc_M > Pkt_M Then
        Pkt_M = Pomoc_M
    End If
    
    If Pomoc_W > Pkt_W Then
        Pkt_W = Pomoc_W
    End If
    
    If Pomoc_B > Pkt_B Then
        Pkt_B = Pomoc_B
    End If
        
'zamiany kolorków
    TempColor = Me.Tytul_S.ForeColor
    Me.Tytul_S.ForeColor = Me.Tytul_I.ForeColor
    Me.Tytul_I.ForeColor = Me.Tytul_R.ForeColor
    Me.Tytul_R.ForeColor = Me.Tytul_TM.ForeColor
    Me.Tytul_TM.ForeColor = Me.Tytul_E.ForeColor
    Me.Tytul_E.ForeColor = Me.Tytul_T.ForeColor
    Me.Tytul_T.ForeColor = TempColor
    
        
'Kolorki zmieniaja siê z prêdkoœci¹ zale¿n¹ od wybranego poziomu
    Czas_Czekania = CLng(Sqr(Szybkosc_spadania)) * 20
   
'Nie usypiamy Excela w zale¿noœci od wybraneo poziomu (dla minionka to pó³ sekundy) tylko na 10 sekund,
'a zmienna j wszystko scala
    For j = 1 To Czas_Czekania Step 10
        DoEvents
        Sleep 10
            
            ' Jeœli ktoœ klikn¹³ GRAJ lub X (Menu_trwa = False) to uciekamy
            If Menu_Trwa = False Then Exit Sub
        Next j
    Loop

End Sub



'''''WYBIERANIE POZIOMU'''''
'Przyciski
Private Sub OB_easy_Click()
    Szybkosc_spadania = 500
    Me.CB_graj.Enabled = True
End Sub

Private Sub OB_medium_Click()
    Szybkosc_spadania = 200
    Me.CB_graj.Enabled = True
End Sub

Private Sub OB_hard_Click()
    Szybkosc_spadania = 50
    Me.CB_graj.Enabled = True
End Sub


'Labele wyœwietlaj¹ce caption poziomów
Private Sub Label_Easy_Click()
    OB_easy.Value = True
End Sub

Private Sub Label_medium_Click()
    OB_medium.Value = True
End Sub

Private Sub Label_hard_Click()
    OB_hard.Value = True
End Sub



'''''PRZYCISK ZAMKNIÊCIA'''''
Private Sub Zamknij_menu_Click()
    Wyjscie_z_menu.Show
End Sub



'''''PRZYCISK GRAJ - EKRANY PRZEJŒCIA I ZACZYNAMY GRÊ'''''
Private Sub CB_graj_Click()
'zmienna i do czekania sekundy pomiêdzy zmian¹ ekranu przejscia
    Dim i As Integer

'wy³¹czamy wszystkie formanty oprócz tytu³u ¿eby ekrany przejœcia by³y czyste
    Zamknij_menu.Visible = False
    CB_graj.Visible = False
    OB_easy.Visible = False
    OB_medium.Visible = False
    OB_hard.Visible = False
    CB_autorzy.Visible = False
    L_Pkt_M.Visible = False
    L_Pkt_W.Visible = False
    L_Pkt_B.Visible = False
    CB_reset.Visible = False
    Frame_wyniki.Visible = False
    Tlo_Poziomy.Visible = False
    Label_Easy.Visible = False
    Label_medium.Visible = False
    Label_Hard.Visible = False
    CB_info.Visible = False

'Ekrany 3,2,1 ¿eby nie by³o sucho
    For i = 1 To 3
        If i > 1 Then
            Me.Controls("L" & (i - 1)).Visible = False
        End If
    
        DoEvents
        With Me.Controls("L" & i)
            .Height = Me.InsideHeight
            .Width = Me.InsideWidth
            .Top = Me.Height * 0.2
            .Left = 0
            .BackStyle = fmBackStyleTransparent
            .ZOrder 0
        End With
 
        Application.Wait (Now + TimeValue("00:00:01"))
    Next i

'w³¹czamy z powrotem formanty
    Zamknij_menu.Visible = True
    CB_graj.Visible = True
    OB_easy.Visible = True
    OB_medium.Visible = True
    OB_hard.Visible = True
    CB_autorzy.Visible = True
    L_Pkt_M.Visible = True
    L_Pkt_W.Visible = True
    L_Pkt_B.Visible = True
    CB_reset.Visible = True
    Frame_wyniki.Visible = True
    Tlo_Poziomy.Visible = True
    Label_Easy.Visible = True
    Label_medium.Visible = True
    Label_Hard.Visible = True
    CB_info.Visible = True

'wy³¹czamy animacjê w menu i zaczynamy grê
    Menu_Trwa = False
    Unload Me
    Ekran_gry.Show
    End Sub



'''''PODŒWIETLANIE PRZYCISKÓW PRZY NAJECHANIU NA NIE KURSOREM'''''

'procedura gasz¹ca przyciski
Private Sub Zgas_Przyciski()
'Gasimy przycisk zamknij menu
    If Zamknij_Podswietlone = True Then
        Me.Zamknij_menu.BackColor = KolorDomyslny
        Zamknij_Podswietlone = False
    End If
'Gasimy przycisk graj
    If Graj_Podswietlone = True Then
        Me.CB_graj.BackColor = KolorDomyslny
        Graj_Podswietlone = False
    End If
End Sub

'Jeœli myszka wjedzie na czysty UserForm gasimy przyciski
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Call Zgas_Przyciski
End Sub

'Jeœli myszka wjedzie na t³o menu gasimy przyciski
Private Sub Tlo_menu_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Call Zgas_Przyciski
End Sub

'Zabezpieczamy siê na wypadek gdyby Tlo_Poziomy dotyka³o przycisku GRAJ - jeœli myszka na nie wjedzie to gasimy przyciski
Private Sub Tlo_Poziomy_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Call Zgas_Przyciski
End Sub

'podsiwetlanie przycisku ZAMKNIJ
Private Sub Zamknij_menu_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Zamknij_Podswietlone = False Then
        Me.Zamknij_menu.BackColor = KolorPodswietlenia1
        Zamknij_Podswietlone = True
    End If
End Sub

'podsiwetlanie przycisku GRAJ
Private Sub CB_graj_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Graj_Podswietlone = False Then
        
    'ustawiamy kolor zale¿nie od wybranego poziomu
        If Szybkosc_spadania = 500 Then Me.CB_graj.BackColor = KolorPodswietlenia2
        If Szybkosc_spadania = 200 Then Me.CB_graj.BackColor = KolorPodswietlenia3
        If Szybkosc_spadania = 50 Then Me.CB_graj.BackColor = KolorPodswietlenia1
        
        Graj_Podswietlone = True
    End If
End Sub



'''''O AUTORACH'''''
Private Sub CB_autorzy_Click()
   O_Autorach.Show
End Sub



'''''RESET PUNKTACJI'''''
Private Sub CB_reset_Click()
Call Usun_rekordy
Pkt_M = 0
Pkt_W = 0
Pkt_B = 0

Pomoc_M = 0
Pomoc_W = 0
Pomoc_B = 0

'na wszelki wypadek jeszcze sztywno wpisujemy caption do tabeli z punktami
L_Pkt_M.Caption = "Najlepszy wynik minionka: 0"
L_Pkt_W.Caption = "Najlepszy wynik wikinga: 0"
L_Pkt_B.Caption = "Najlepszy wynik bestii: 0"
End Sub



'''''PRZYCISK INFO O DOSTEPIE VBA DO EDYCJI KODU'''''
Private Sub CB_info_Click()
    Komunikat_Dostepu.Show
End Sub










