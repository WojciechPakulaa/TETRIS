VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} O_Autorach 
   Caption         =   "UserForm1"
   ClientHeight    =   3036
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   4584
   OleObjectBlob   =   "O_Autorach.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "O_Autorach"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Bo nie mo¿na byæ zbyt skromnym...
Private Sub userform_initialize()
'ustalamy w³aœciwoœci user forma i labela
    With Me
        .Caption = "O AUTORACH"
        .StartUpPosition = 0
        .Top = 0.7 * Ekran_menu.Height
        .Left = Ekran_menu.Width * 0.375
        .Height = 0.3 * Ekran_menu.Height
        .Width = Ekran_menu.Width * 0.25
        .BackColor = 9209504
    End With
    
    With L_autorzy
        .Height = Me.InsideHeight
        .Width = Me.InsideWidth
        .Top = 0
        .Left = 0
        .BackColor = RGB(0, 0, 0)
        .Font.Bold = True
        .Font.Size = 9
        .Font.Name = "Times New Roman"
        .ForeColor = RGB(255, 255, 255)
        .TextAlign = fmTextAlignCenter
        .Caption = vbNewLine & vbNewLine & vbNewLine & _
        "Legendy wci¹¿ opiewaj¹ ich zmagania" & vbNewLine & _
        "z errorami i object requirementami." & vbNewLine & _
        "Noce zarywaj¹c i kasztelana popij¹c, w pocie czo³a" & vbNewLine & _
        "przyswajali nauki rycerza Przemys³awa herbu LabMasters." & vbNewLine & vbNewLine & _
        "Pe³ni determinacji i ¿¹dzy zdania," & vbNewLine & vbNewLine & _
        "Go³oœ Adam" & vbNewLine & _
        "Paku³a Wojciech"
    End With
End Sub
