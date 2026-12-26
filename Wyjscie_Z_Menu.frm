VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Wyjscie_Z_Menu 
   Caption         =   "UserForm1"
   ClientHeight    =   3012
   ClientLeft      =   120
   ClientTop       =   468
   ClientWidth     =   4560
   OleObjectBlob   =   "Wyjscie_Z_Menu.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Wyjscie_z_menu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Wyjœcie z menu po upewnieniu siê, w wersji finalnej (jeœli nie zapomnê tego zmieniæ)
'po wyjœciu zamyka siê ca³a aplikacja ¿eby nie by³o bia³ego skoroszytu excela
Private Sub userform_initialize()
'ustalamy w³aœciwoœci user forma
    With Me
        .Caption = "CZY NA PEWNO CHCESZ OPUŒCIÆ GRÊ?"
        .StartUpPosition = 0
        .Top = 0.2 * Ekran_menu.Height
        .Left = Ekran_menu.Width * 0.375
        .Height = 0.3 * Ekran_menu.Height
        .Width = Ekran_menu.Width * 0.25
        .BackColor = RGB(0, 0, 0)
    End With

'Label z pytaniem czy aby na pewno hm?
    With Label_Wyjscie
        .Height = Me.InsideHeight
        .Width = Me.InsideWidth
        .Top = 0
        .Left = 0
        .BackColor = RGB(0, 0, 0)
        .Font.Bold = True
        .Font.Size = 18
        .Font.Name = "Arial"
        .ForeColor = RGB(255, 255, 255)
        .TextAlign = fmTextAlignCenter
        .Caption = vbNewLine & "CZY NA PEWNO" & vbNewLine & "CHCESZ OPUŒCIÆ GRÊ?"
        .ZOrder 1
    End With
    
'Przycisk wyjœcia
    With Label_Wychodzimy
        .Height = Label_Wyjscie.Height * 0.25
        .Width = Label_Wyjscie.Width * 0.3
        .Top = Label_Wyjscie.Height * 0.5
        .Left = Label_Wyjscie.Width * 0.1
        .BackColor = RGB(255, 0, 0)
        .Font.Bold = True
        .Font.Size = 12
        .Font.Name = "Arial"
        .ForeColor = RGB(255, 255, 255)
        .TextAlign = fmTextAlignCenter
        .Caption = vbNewLine & "TAK"
        .ZOrder 0
    End With

'Przycisk dla niezdecydowanych i testerów - jednak zostajemy
    With Label_Zostajemy
        .Height = Label_Wyjscie.Height * 0.25
        .Width = Label_Wyjscie.Width * 0.3
        .Top = Label_Wyjscie.Height * 0.5
        .Left = Label_Wyjscie.Width * 0.6
        .BackColor = RGB(100, 100, 100)
        .Font.Bold = True
        .Font.Size = 12
        .Font.Name = "Arial"
        .ForeColor = RGB(255, 255, 255)
        .TextAlign = fmTextAlignCenter
        .Caption = vbNewLine & "ANULUJ"
        .ZOrder 0
    End With
End Sub



'''''MAKRO UNIEMO¯LIWIAJ¥CE ZAMKNIÊCIE USERFORMA'''''
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = True
    End If
End Sub


'''''KLIKANIE PRZYCISKÓW'''''
'Wychodzimy
Private Sub Label_Wychodzimy_Click()
    Menu_Trwa = False
    Unload Me
    Unload Ekran_menu
    
    
    'to w finalnej wersji dopiero
    ThisWorkbook.Save
    Application.Quit
End Sub

'Jednak zostajemy
Private Sub Label_Zostajemy_Click()
    Unload Me
End Sub


'''''PODSWIETLANIE PRZYCISKÓW WYJŒCIA I ZOSTANIA'''''
Private Sub Label_Wyjscie_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
'Makro gasz¹ce przyciski gdy myszka wyl¹duje na czarnym tle z napisami

'Gasimy przycisk ANULUJ
    If Me.Label_Zostajemy.BackColor <> RGB(100, 100, 100) Then
        Me.Label_Zostajemy.BackColor = RGB(100, 100, 100)
    End If
    
'Gasimy przycisk TAK
    If Me.Label_Wychodzimy.BackColor <> RGB(255, 0, 0) Then
        Me.Label_Wychodzimy.BackColor = RGB(255, 0, 0)
    End If
    
End Sub
Private Sub Label_Zostajemy_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
'makro sterujace kolorem przycisku Label_Zostajemy
    
    If Me.Label_Zostajemy.BackColor <> RGB(200, 200, 200) Then
        Me.Label_Zostajemy.BackColor = RGB(200, 200, 200)
    End If
    
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
'makro sterujace kolorem przycisku Label_Zostajemy

    If Me.Label_Zostajemy.BackColor <> RGB(100, 100, 100) Then
        Me.Label_Zostajemy.BackColor = RGB(100, 100, 100)
    End If
    
    If Me.Label_Wychodzimy.BackColor <> RGB(220, 0, 0) Then
        Me.Label_Wychodzimy.BackColor = RGB(220, 0, 0)
    End If
    
End Sub


Private Sub Label_Wychodzimy_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
'makro sterujace kolorem przycisku Label_Wychodzimy

    If Me.Label_Wychodzimy.BackColor <> RGB(220, 100, 100) Then
        Me.Label_Wychodzimy.BackColor = RGB(220, 100, 100)
    End If

End Sub
