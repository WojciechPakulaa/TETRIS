Attribute VB_Name = "Zapisz_kopie"
Sub Zadanie_10_Kopia_do_testu()

''To mako sluzy do stworzenia kopii pomocniczej pliku,
''na ktorym pracujemy aby bezpiecznie i szybko moc
''przetestowac makro

Dim Sciezka As String
Dim Nazwa As String
Dim PelnaSciezka As String
Dim licznik As Long

''przypisanie sciezki pliku z makrem
Sciezka = ThisWorkbook.Path & "\"
''utworzenie nazwy kopii
Nazwa = "kopia_tetris"

    
''utworzenie sciezki dla kopii
PelnaSciezka = Sciezka & Nazwa & ".xlsm"
   
''licznik pomocniczy jezeli bedziemy tworzyc wiecej kopii
licznik = 0
    
''jezeli w katalogu w  ktorym znajduje sie plik z
''makrem sa juz pliki o takiej nazwie to zwiekszaj
''licznik az nazwa bedzie unikatowa
Do While Dir(PelnaSciezka) <> ""
    licznik = licznik + 1
    ''utworzenie unikatowej sciezki
    PelnaSciezka = Sciezka & Nazwa & " (" & licznik & ").xlsm"
Loop
    
''stworzenie kopii
ThisWorkbook.SaveCopyAs PelnaSciezka
    
''otworzenie kopii
Workbooks.Open PelnaSciezka

''wyswitlenie komunikatu
MsgBox "Utworzono kopiê do testu makra!" & vbNewLine & _
"znajdziesz j¹ pod adresem: " & PelnaSciezka, _
vbInformation, "Kopia utworzona!"

End Sub



