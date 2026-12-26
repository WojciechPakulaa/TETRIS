VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Pauza 
   Caption         =   "Pauza"
   ClientHeight    =   3180
   ClientLeft      =   36
   ClientTop       =   384
   ClientWidth     =   4728
   OleObjectBlob   =   "Pauza.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Pauza"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub userform_initialize()
''makro tworzace
''kounikat pauzy
    Dim Pauza_etykieta As MSForms.Label
    Set Pauza_etykieta = Me.Controls.Add("Forms.Label.1", "Pauza_label", True)

    ''pozycja userforma
    With Me
        .StartUpPosition = 0
        .Top = (1.8 / 5) * Ekran_gry.Height
        .Left = ((1.1 / 3) * Ekran_gry.Width) + (Ekran_gry.Width * (1 / 3) / 22)
        .Height = (1.5 / 5) * Ekran_gry.Height
        .Width = ((1 / 3) * Ekran_gry.Width) * (18.5 / 22)
        .BackColor = RGB(0, 0, 0)
    End With
    ''label z napisem pauza
    With Pauza_etykieta
        .Left = Me.Width * (1 / 6)
        .Top = Me.Height * 0.35
        .Height = Me.Height * 0.3
        .Width = Me.Width * (2 / 3)
        .Caption = "PAUZA"
        .Font.Bold = True
        .Font.Size = 27
        .Font.Name = "Arial"
        .ForeColor = RGB(255, 255, 255)
        .BackColor = RGB(0, 0, 0)
        .TextAlign = fmTextAlignCenter
    End With

End Sub

Private Sub UserForm_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
''zakniecie komunikatu spacj¹

If KeyAscii = 32 Then
    Unload Me
    Gra_trwa = True
    
End If

End Sub

