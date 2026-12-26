A Tetris game written in Excel VBA using UserForm windows instead of a worksheet grid. It includes a main menu with difficulty levels, a full-screen game board, pop-up dialogs (exit confirmation, game over, VBA access info), and a helper macro for making test copies of the workbook.

What the project does:

Main menu (Ekran_menu): shows an animated title with cycling letter colors, lets you pick a difficulty (500, 200, or 50 fall speed), runs a 3-2-1 countdown, displays and resets high scores, and opens info windows.

Game screen (Ekran_gry): builds the board grid and labels dynamically, shows points and controls, supports pausing with Space, runs piece movement, rotation, collision checks, line clearing (+10 points per row), and game-over detection.

Dialogs: Wyjscie_z_menu confirms leaving and blocks closing with the X button, Komunikat_porazki handles replay or returning to the menu, and Komunikat_Dostepu explains how to enable VBA project object model access.

Backup helper (Zapisz_kopie): saves and opens a numbered copy of the .xlsm file for safe testing.

Methods used:

Windows API calls (PtrSafe) from user32, gdi32, and kernel32 to remove title bars, scale forms to screen resolution and DPI, and sleep between frames.

Runtime UI creation with Controls.Add, proportional sizing, and MouseMove hover effects on Label controls.

A Do While loop with DoEvents and KeyDown/KeyPress handlers for input and trial-move rollback.

Optional high-score saving by editing lines in the REKORDY_NIE_USUWAC VBA module when VBProject access is allowed, with a session-only fallback.
