@echo off
cd /d "%~dp0"
if not exist "appsscript.json" (
  echo GAGAL: appsscript.json tidak ditemukan. Push dibatalkan.
  pause
  exit /b 1
)
echo Mengirim kode lokal ke Apps Script...
call clasp push
if errorlevel 1 (
  echo.
  echo PUSH GAGAL. Periksa pesan error di atas.
  pause
  exit /b 1
)
echo.
echo PUSH BERHASIL. Reload URL /dev untuk melihat perubahan.
echo Untuk URL /exec, perbarui deployment ke versi baru di Apps Script.
pause
