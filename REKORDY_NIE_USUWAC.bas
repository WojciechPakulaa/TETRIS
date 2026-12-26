Attribute VB_Name = "REKORDY_NIE_USUWAC"
Sub Wczytaj_Rekordy()   'TO MAKRO MUSI BYÆ DOK£ADNIE W TYM MIEJSCU ¯EBY EDYCJA KODU ZACHODZI£A POPRAWNIE
Pomoc_M = 30
Pomoc_W = 0
Pomoc_B = 0
End Sub


'funkcja do sprawdzania czy VBA mas zufany dostêp i mo¿e edytowaæ kod od œrodka
Function Czy_Zaufany_Dostep_VBA() As Boolean
Dim ProjektVBA As Object
'wy³¹czamy errory
    On Error Resume Next
    
'Jeœli opcja jest odznaczona ta linijka wygeneruje niewidzialny b³¹d
    Set ProjektVBA = ThisWorkbook.VBProject
    
'Sprawdzamy czy system odnotowa³ b³¹d
    If Err.Number = 0 Then
    'brak b³êdu czyli wszystko ok
        Czy_Zaufany_Dostep_VBA = True
    Else
    'mamy b³¹d czyli bêdzie problem
        Czy_Zaufany_Dostep_VBA = False
         'Czyœcimy pamiêæ b³êdu
        Err.Clear
    End If
    
'z powrotem w³¹czamy errory
    On Error GoTo 0
End Function



'makro do usuwania rekordów
Sub Usun_rekordy()
'wy³¹czamy errory na wszelki wypadek
    On Error Resume Next
        ThisWorkbook.VBProject.VBComponents("REKORDY_NIE_USUWAC").CodeModule.ReplaceLine 2, "Pomoc_M = 0"
        ThisWorkbook.VBProject.VBComponents("REKORDY_NIE_USUWAC").CodeModule.ReplaceLine 3, "Pomoc_W = 0"
        ThisWorkbook.VBProject.VBComponents("REKORDY_NIE_USUWAC").CodeModule.ReplaceLine 4, "Pomoc_B = 0"
'z powroten w³¹czay errory
    On Error GoTo 0

'jesli mamy dostep to zapisujemy nowe rekordy
If Czy_Zaufany_Dostep_VBA() = True Then
    ThisWorkbook.Save
End If
End Sub
