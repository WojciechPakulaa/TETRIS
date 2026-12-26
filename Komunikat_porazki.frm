VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Komunikat_porazki 
   Caption         =   "Niestety, twoje umiejêtnoœci Ciê zawiod³y:("
   ClientHeight    =   3180
   ClientLeft      =   36
   ClientTop       =   396
   ClientWidth     =   4740
   OleObjectBlob   =   "Komunikat_porazki.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Komunikat_porazki"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub userform_initialize()
''makro tworzace userform z komunikatem oporazki
    
    ''pozycja
    With Me
        .StartUpPosition = 0
        .Top = (1.8 / 5) * Ekran_gry.Height
        .Left = ((1.1 / 3) * Ekran_gry.Width) + (Ekran_gry.Width * (1 / 3) / 22)
        .Height = (1.5 / 5) * Ekran_gry.Height
        .Width = ((1 / 3) * Ekran_gry.Width) * (18.5 / 22)
        .BackColor = RGB(0, 0, 0)
    End With

    ''label z napisem przegrana
    With Przegrana
        .Left = Me.Width * (1 / 6)
        .Top = Me.Top * (1 / 10)
        .Height = Me.Height * (2 / 10)
        
        .Width = Me.Width * (2 / 3)
        .Caption = "PRZEGRANA!"
        .Font.Bold = True
        .Font.Size = 27
        .Font.Name = "Arial"
        .ForeColor = RGB(255, 255, 255)
        .BackColor = RGB(0, 0, 0)
        .TextAlign = fmTextAlignCenter
    End With
    
    ''label przycisk wroc
    With Wroc_do_menu
        .Left = Me.Width * (6 / 12)
        .Top = Me.Top * (3 / 10)
        .Height = Me.Height * (2.5 / 10)
        
        .Width = Me.Width * (0.9 / 3)
        .Caption = vbNewLine & "Wróæ do menu" & vbNewLine & "g³ównego"
        .Font.Bold = True
        .Font.Size = 10
        .Font.Name = "Arial"
        .ForeColor = RGB(255, 255, 255)
        .BackColor = RGB(100, 100, 100)
        .TextAlign = fmTextAlignCenter
    End With
    
    ''label przycisk zagraj ponownie
    With Zagraj_ponownie
        .Left = Me.Width * (2 / 12)
        .Top = Me.Top * (3 / 10)
        .Height = Me.Height * (2.5 / 10)
        
        .Width = Me.Width * (0.9 / 3)
        .Caption = vbNewLine & "Zagraj" & vbNewLine & "ponownie"
        .Font.Bold = True
        .Font.Size = 10
        .Font.Name = "Arial"
        .ForeColor = RGB(255, 255, 255)
        .BackColor = RGB(220, 0, 0)
        .TextAlign = fmTextAlignCenter
    End With


End Sub



Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
''makro uniemo¿liwiajace zamkniecie userforma

    If CloseMode = 0 Then
        Cancel = True
    End If
    
End Sub

Private Sub Wroc_do_menu_Click()
''makro przycisku do powrotu do menu

Unload Me
Call Powrot_do_menu_glownego

End Sub



Private Sub Wroc_do_menu_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
''makro sterujace interaktywnym kolorem przycisku
''wroc_do_menu

    If Me.Wroc_do_menu.BackColor <> RGB(200, 200, 200) Then
        Me.Wroc_do_menu.BackColor = RGB(200, 200, 200)
    End If

End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
''makro sterujace interaktywnym kolorem przycisku
''wroc_do_menu

    If Me.Wroc_do_menu.BackColor <> RGB(100, 100, 100) Then
        Me.Wroc_do_menu.BackColor = RGB(100, 100, 100)
    End If
    
    If Me.Zagraj_ponownie.BackColor <> RGB(220, 0, 0) Then
        Me.Zagraj_ponownie.BackColor = RGB(220, 0, 0)
    End If
    
End Sub

Private Sub Zagraj_ponownie_Click()
''makro uruchamiajace gre ponownie



Unload Me
Call Ponowna_gra



End Sub

Private Sub Zagraj_ponownie_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
''makro sterujace interaktywnym kolorem przycisku
''wroc_do_menu

    If Me.Zagraj_ponownie.BackColor <> RGB(220, 100, 100) Then
        Me.Zagraj_ponownie.BackColor = RGB(220, 100, 100)
    End If

End Sub




