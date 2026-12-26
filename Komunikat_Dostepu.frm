VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Komunikat_Dostepu 
   Caption         =   "UserForm1"
   ClientHeight    =   3012
   ClientLeft      =   120
   ClientTop       =   468
   ClientWidth     =   4560
   OleObjectBlob   =   "Komunikat_Dostepu.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Komunikat_Dostepu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Komunikat informuj¹cy o mo¿liwoœci w³¹czenia zapisu rekordów nawet po wy³¹czeniu pliku excela z tetrisem
'Wymaga to nadania vba uprawnieñ do edycji kodu
Private Sub Label_Dostep_Click()

End Sub

Private Sub userform_initialize()
'ustalamy w³aœciwoœci user forma i labela
    With Me
        .Caption = "INFORMACJA O DOSTÊPIE"
        .StartUpPosition = 0
        .Top = 0.65 * Ekran_menu.Height
        .Left = Ekran_menu.Width * 0.35
        .Height = 0.3 * Ekran_menu.Height
        .Width = Ekran_menu.Width * 0.3
        .BackColor = 9209504
    End With
    
    With Label_Dostep
        .Height = Me.InsideHeight
        .Width = Me.InsideWidth
        .Top = 0
        .Left = 0
        .BackColor = RGB(0, 0, 0)
        .Font.Bold = True
        .Font.Size = 10
        .Font.Name = "Times New Roman"
        .ForeColor = RGB(255, 255, 255)
        .TextAlign = fmTextAlignCenter
        .Caption = vbNewLine & "Aby tetris zapamiêtywa³ rekordy po wyjœciu z programu," & vbNewLine & _
        "musisz jednorazowo nadaæ grze uprawnienia." & vbNewLine & vbNewLine & vbNewLine & _
        "1. W Excelu kliknij Plik -> Opcje" & vbNewLine & _
        "2. WejdŸ w Centrum Zaufania -> Ustawienia Centrum zaufania..." & vbNewLine & _
        "3. W zak³adce Ustawienia makr zaznacz:" & vbNewLine & _
        "[x] Ufaj dostêpowi do modelu obiektowego projektu VBA"
    End With
End Sub


