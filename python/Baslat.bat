@echo off
setlocal
cd /d "%~dp0"
rem Her aday Python once calisiyor mu, sonra sqlite3 yukleyebiliyor mu diye denenir.
rem Anaconda, Anaconda Prompt disinda acilinca DLL bulamaz ve sqlite3 yuklenemez
rem (Windows denemesi, 7 Aralik 2026); boyle bir Python atlanir, siradaki denenir.
set "PYEXE="
set "BOZUK="
call :dene py -3.13
if not defined PYEXE call :dene py -3.14
if not defined PYEXE call :dene py -3
if not defined PYEXE call :dene python
if not defined PYEXE goto yok
%PYEXE% bootstrap.py
goto done

:dene
%* --version >nul 2>&1
if errorlevel 1 exit /b 0
%* -c "import sqlite3" >nul 2>&1
if errorlevel 1 (
  set "BOZUK=%*"
  exit /b 0
)
set "PYEXE=%*"
exit /b 0

:yok
echo.
if defined BOZUK (
  echo  Bulunan Python ^(%BOZUK%^) eksik calisiyor: sqlite3 modulu yuklenemedi.
  echo  Bu cogunlukla Anaconda Python'un Anaconda Prompt disinda acilmasidir.
  echo.
  echo  Cozum secenekleri:
  echo    1^) Baslat menusunden "Anaconda Prompt" acin, bu klasore gecip calistirin:
  echo         cd /d "%~dp0"
  echo         python bootstrap.py
  echo    2^) python.org'dan Python 3.13 kurun ^("Add python.exe to PATH" isaretli^),
  echo       sonra bu dosyayi yeniden calistirin.
  echo.
  pause
  exit /b 1
)
echo  Python bulunamadi. Uygulama icin Python 3.9 veya uzeri gerekir (onerilen 3.13).
echo.
echo  Kurulum secenekleri:
echo    1) Sirket yazilim merkezinde (Software Center / Sirket Portali) "Python" arayin.
echo    2) Yonetici izniniz varsa komut isteminde:  winget install Python.Python.3.13
echo    3) https://www.python.org/downloads/ adresinden indirin; kurulumda
echo       "Add python.exe to PATH" kutusunu isaretleyin.
echo.
echo  Kurulumdan sonra bu dosyayi yeniden calistirin. Ek paket kurmaniz gerekmez.
echo  Python kurulamiyorsa ayni raporlari makro\ klasorundeki Excel surumuyle uretebilirsiniz.
echo.
pause
exit /b 1
:done
if errorlevel 1 pause
