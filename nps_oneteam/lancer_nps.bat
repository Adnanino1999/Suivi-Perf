@echo off
REM ==========================================================================
REM  Lanceur du robot NPS -> Oneteam (planificateur interne).
REM  Double-cliquez dessus le matin, OU placez un raccourci dans le dossier
REM  Demarrage de Windows (voir SETUP_WINDOWS.txt) pour un lancement auto.
REM
REM  Par defaut : validation de l'envoi avec la touche Entree.
REM  Si chez vous l'envoi ne part qu'avec le bouton (avion bleu), remplacez
REM  la ligne de lancement par :  py nps_bot.py --run --send-button
REM ==========================================================================

title Robot NPS - Oneteam (NPS Daily)
cd /d "%~dp0"

echo ===========================================================
echo   Robot NPS -^> Oneteam  (canal : NPS Daily)
echo   - Laissez cette fenetre OUVERTE toute la journee.
echo   - Gardez EverTeam / NPS Daily ouvert et au premier plan.
echo   - Ne verrouillez pas la session Windows.
echo   Pour arreter : fermez cette fenetre ou faites Ctrl+C.
echo ===========================================================
echo.

py nps_bot.py --run

echo.
echo [Robot arrete] Appuyez sur une touche pour fermer...
pause >nul
