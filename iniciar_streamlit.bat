@echo off
rem Arranca la app de Streamlit con las claves de Supabase guardadas en las variables de usuario de Windows.
rem No contiene claves: las lee en cada arranque.
cd /d "%~dp0"
for /f "usebackq delims=" %%A in (`powershell -NoProfile -Command "[Environment]::GetEnvironmentVariable('SUPABASE_URL','User')"`) do set "SUPABASE_URL=%%A"
for /f "usebackq delims=" %%A in (`powershell -NoProfile -Command "[Environment]::GetEnvironmentVariable('SUPABASE_SERVICE_KEY','User')"`) do set "SUPABASE_SERVICE_KEY=%%A"
if "%SUPABASE_SERVICE_KEY%"=="" echo AVISO: no se encontro SUPABASE_SERVICE_KEY. La app usara el JSON local.
py -m streamlit run Aplicacion_Jefatura\app.py
pause
