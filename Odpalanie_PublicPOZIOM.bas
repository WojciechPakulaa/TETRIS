Attribute VB_Name = "Odpalanie_PublicPOZIOM"
'zmienna do zmieny kolorów napisu w menu
Public Menu_Trwa As Boolean

'szybkosc spadania s³u¿y do obs³ugi poziomu trudnosci
Public Szybkosc_spadania As Long

'zmienne do liczenia punktów
Public Pkt_M As Double
Public Pkt_W As Double
Public Pkt_B As Double
Public Wartosc_punktow As Double
Public Rekordy_Wczytane As Boolean

''''zmienne do zapamiêtywania wynikow po zamkniêciu aplikacji''''
Public Pomoc_M
Public Pomoc_W
Public Pomoc_B

''flaga czy gra trwa
Public Gra_trwa As Boolean

Sub Pomocnicze_otworzenie_ekranu_gry()
''makro do pracy i ogl¹dania
''skutków zmian
Ekran_menu.Show
End Sub

Sub Wlaczenie_gry()
''makro do pracy i ogl¹dania
''skutków zmian
Ekran_gry.Show
End Sub

Sub Ponowna_gra()
''zagania ponownie
Unload Ekran_gry
Ekran_gry.Show
End Sub

Sub Powrot_do_menu_glownego()
''makro do powrotu do menu

Unload Ekran_gry
Ekran_menu.Show

End Sub



