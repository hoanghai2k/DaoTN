@echo off
chcp 65001 >nul
title Chuyển Word sang PDF
color 0B
set "SELF=%~f0"
set "BASE=%~dp0."
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"

echo.
echo ==================================================
echo     CHUYỂN ĐỀ IN (WORD) SANG PDF
echo ==================================================
echo.

dir /ad /b "%BASE%" 2>nul | findstr /b /c:"1." >nul
if errorlevel 1 goto CHUAGIAINEN

:TIEPTUC
echo [1/3] Kiểm tra Python...
call :TIMPY
if not defined PYCMD (
    echo    Chưa có Python. Đang cài tự động, vui lòng chờ...
    where winget >nul 2>&1
    if not errorlevel 1 (
        winget install -e --id Python.Python.3.12 --scope user --silent --accept-package-agreements --accept-source-agreements
    )
    call :TIMPY
)
if not defined PYCMD (
    echo    Đang tải bộ cài Python từ python.org...
    powershell -NoProfile -Command "[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; Invoke-WebRequest 'https://www.python.org/ftp/python/3.12.8/python-3.12.8-amd64.exe' -OutFile ($env:TEMP+'\python-installer.exe')"
    if exist "%TEMP%\python-installer.exe" (
        "%TEMP%\python-installer.exe" /quiet InstallAllUsers=0 PrependPath=1 Include_launcher=1 Include_pip=1
        del "%TEMP%\python-installer.exe" >nul 2>&1
    )
    call :TIMPY
)
if not defined PYCMD (
    echo.
    echo ❌ Không cài được Python tự động. Hãy kiểm tra mạng, hoặc cài tay tại https://www.python.org/downloads/
    echo    Nhớ tích chọn "Add python.exe to PATH" khi cài.
    echo.
    pause
    exit /b 1
)
echo    ✅ Đã có Python
echo.

echo [2/3] Kiểm tra pywin32 và Microsoft Word...
%PYCMD% -c "import win32com.client" >nul 2>&1
if errorlevel 1 (
    echo    Đang cài pywin32...
    %PYCMD% -m pip install --upgrade pywin32
    %PYCMD% -c "import win32com.client" >nul 2>&1
    if errorlevel 1 (
        echo.
        echo ❌ Cài pywin32 chưa thành công. Hãy kiểm tra mạng rồi chạy lại.
        echo.
        pause
        exit /b 1
    )
)
reg query "HKCR\Word.Application" >nul 2>&1
if errorlevel 1 (
    echo.
    echo ❌ Không thấy Microsoft Word trên máy này. Cần có Word để chuyển sang PDF.
    echo.
    pause
    exit /b 1
)
echo    ✅ Đã sẵn sàng
echo.

echo [3/3] Đang chuyển sang PDF...
echo.
powershell -NoProfile -Command "$c=[IO.File]::ReadAllText($env:SELF,[Text.Encoding]::UTF8); $i=$c.IndexOf('#PY'+'BEGIN'); [IO.File]::WriteAllText($env:TEMP+'\word_to_pdf_run.py',$c.Substring($i+8).TrimStart(),(New-Object Text.UTF8Encoding $false))"
%PYCMD% "%TEMP%\word_to_pdf_run.py" "%BASE%"
del "%TEMP%\word_to_pdf_run.py" >nul 2>&1
echo.
pause
exit /b 0

:: ==============================================
:: CHƯA GIẢI NÉN: TỰ TÌM FILE ZIP VÀ GIẢI NÉN
:: ==============================================
:CHUAGIAINEN
echo ⚠️  Chưa thấy thư mục "1. Đề in (word)" cạnh file này (có thể bạn đang chạy ngay trong file zip).
echo    Sẽ tự giải nén file zip rồi chuyển PDF.
echo.
call :TIMZIP
if not defined ZIP (
    echo ❌ Không chọn file zip nên không thể giải nén.
    echo.
    pause
    exit /b 1
)
echo    File zip: %ZIP%
echo.
echo [0/3] Kiểm tra công cụ giải nén WinRAR / 7-Zip...
call :TIMGIAINEN
if not defined XTOOL call :CAIWINRAR
for %%I in ("%ZIP%") do set "DEST=%%~dpnI"
if not exist "%DEST%" mkdir "%DEST%"
echo    Đang giải nén vào: %DEST%
if "%XKIND%"=="7z" "%XTOOL%" x "%ZIP%" -o"%DEST%" -y >nul
if "%XKIND%"=="rar" pushd "%DEST%" & start "" /wait "%XTOOL%" x -y -ibck "%ZIP%" & popd
if not defined XTOOL (
    echo    ⚠️  Không cài được WinRAR, dùng công cụ có sẵn của Windows. Tên file tiếng Việt có thể bị lỗi.
    tar -xf "%ZIP%" -C "%DEST%"
)
dir /ad /b "%DEST%" 2>nul | findstr /b /c:"1." >nul
if errorlevel 1 (
    echo.
    echo ❌ Giải nén chưa thành công hoặc file zip không đúng. Hãy giải nén tay rồi chạy lại file này.
    echo.
    pause
    exit /b 1
)
echo    ✅ Đã giải nén xong
echo.
set "BASE=%DEST%"
goto TIEPTUC

:: ----- Tìm file zip -----
:TIMZIP
set "ZIP="
set "ZN="
set "PN="
for %%I in ("%~dp0.") do set "PN=%%~nxI"
echo %PN%| findstr /b /i /r /c:"Temp[0-9]*_.*\.zip$" >nul
if not errorlevel 1 for /f "tokens=1* delims=_" %%A in ("%PN%") do set "ZN=%%B"
if defined ZN for %%D in ("%USERPROFILE%\Downloads" "%USERPROFILE%\Desktop" "%USERPROFILE%\Documents" "%OneDrive%\Desktop" "%OneDrive%\Documents") do if not defined ZIP if exist "%%~D\%ZN%" set "ZIP=%%~D\%ZN%"
if defined ZIP exit /b 0
echo    Chưa tự tìm thấy file zip, mời bạn chọn file zip vừa xuất từ công cụ Trộn đề...
for /f "usebackq delims=" %%F in (`powershell -NoProfile -STA -Command "[Console]::OutputEncoding=[Text.Encoding]::UTF8; Add-Type -AssemblyName System.Windows.Forms; $d=New-Object System.Windows.Forms.OpenFileDialog; $d.Title='Chọn file zip đề thi'; $d.Filter='File zip|*.zip'; if($d.ShowDialog() -eq 'OK'){$d.FileName}"`) do set "ZIP=%%F"
exit /b 0

:: ----- Tìm WinRAR / 7-Zip (đặt XTOOL, XKIND) -----
:TIMGIAINEN
set "XTOOL="
set "XKIND="
if exist "%ProgramFiles%\7-Zip\7z.exe" set "XTOOL=%ProgramFiles%\7-Zip\7z.exe"
if exist "%ProgramFiles(x86)%\7-Zip\7z.exe" if not defined XTOOL set "XTOOL=%ProgramFiles(x86)%\7-Zip\7z.exe"
if defined XTOOL set "XKIND=7z"
if defined XTOOL exit /b 0
if exist "%ProgramFiles%\WinRAR\WinRAR.exe" set "XTOOL=%ProgramFiles%\WinRAR\WinRAR.exe"
if exist "%ProgramFiles(x86)%\WinRAR\WinRAR.exe" if not defined XTOOL set "XTOOL=%ProgramFiles(x86)%\WinRAR\WinRAR.exe"
if defined XTOOL set "XKIND=rar"
exit /b 0

:: ----- Cài WinRAR -----
:CAIWINRAR
echo    Máy chưa có WinRAR hoặc 7-Zip. Đang cài WinRAR, vui lòng chờ...
where winget >nul 2>&1
if not errorlevel 1 winget install -e --id RARLab.WinRAR --silent --accept-package-agreements --accept-source-agreements
call :TIMGIAINEN
if defined XTOOL exit /b 0
echo    Đang tải bộ cài WinRAR từ rarlab.com...
powershell -NoProfile -Command "[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; $h=(Invoke-WebRequest 'https://www.rarlab.com/download.htm' -UseBasicParsing).Content; $m=[regex]::Match($h,'/rar/winrar-x64-\d+\.exe'); if($m.Success){$u='https://www.rarlab.com'+$m.Value}else{$u='https://www.rarlab.com/rar/winrar-x64-723.exe'}; Invoke-WebRequest $u -UseBasicParsing -OutFile ($env:TEMP+'\winrar-setup.exe')"
if exist "%TEMP%\winrar-setup.exe" start "" /wait "%TEMP%\winrar-setup.exe" /S
del "%TEMP%\winrar-setup.exe" >nul 2>&1
call :TIMGIAINEN
exit /b 0

:TIMPY
set "PYCMD="
where py >nul 2>&1
if not errorlevel 1 (
    py -3 -c "import sys" >nul 2>&1
    if not errorlevel 1 set "PYCMD=py -3"
)
if defined PYCMD exit /b 0
where python >nul 2>&1
if not errorlevel 1 (
    python -c "import sys" >nul 2>&1
    if not errorlevel 1 set "PYCMD=python"
)
if defined PYCMD exit /b 0
for %%V in (313 312 311 310) do (
    if exist "%LocalAppData%\Programs\Python\Python%%V\python.exe" if not defined PYCMD set PYCMD="%LocalAppData%\Programs\Python\Python%%V\python.exe"
)
exit /b 0
#PYBEGIN
import os
import sys

try:
    import win32com.client as win32
except ImportError:
    import subprocess
    print("Đang cài thư viện pywin32 (chỉ lần đầu)...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pywin32"])
    import win32com.client as win32

TEN_NGUON = "1. Đề in (word)"
TEN_DICH = "2. Đề in (pdf)"


def tim_thu_muc(goc, ten, tien_to):
    # Ưu tiên đúng tên; nếu không khớp thì tìm thư mục bắt đầu bằng "1." / "2."
    p = os.path.join(goc, ten)
    if os.path.isdir(p):
        return p
    for t in os.listdir(goc):
        if t.startswith(tien_to) and os.path.isdir(os.path.join(goc, t)):
            return os.path.join(goc, t)
    return p


def chuyen_docx_sang_pdf_giong_save_as():
    # Thư mục đã giải nén từ file zip (chứa file .bat này)
    thu_muc = os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else os.path.dirname(os.path.abspath(__file__))
    nguon = tim_thu_muc(thu_muc, TEN_NGUON, "1.")
    dich = tim_thu_muc(thu_muc, TEN_DICH, "2.")

    if not os.path.isdir(nguon):
        print(f"❌ Không thấy thư mục '{TEN_NGUON}'. Hãy giải nén file zip rồi chạy file này trong thư mục vừa giải nén.")
        return
    os.makedirs(dich, exist_ok=True)

    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0

    ok = 0
    loi_n = 0
    try:
        for ten_file in sorted(os.listdir(nguon)):
            if ten_file.lower().endswith(".docx") and not ten_file.startswith("~$"):
                duong_dan_docx = os.path.join(nguon, ten_file)
                ten_pdf = os.path.splitext(ten_file)[0] + ".pdf"
                duong_dan_pdf = os.path.join(dich, ten_pdf)
                try:
                    tai_lieu = word.Documents.Open(duong_dan_docx)
                    tai_lieu.SaveAs(FileName=duong_dan_pdf, FileFormat=17)  # 17 = PDF
                    tai_lieu.Close()
                    ok += 1
                    print(f"✅ {ten_file} → {ten_pdf}")
                except Exception as loi:
                    loi_n += 1
                    print(f"❌ Lỗi {ten_file}: {loi}")
    finally:
        word.Quit()

    print(f"\n🎉 Hoàn tất: {ok} file PDF, {loi_n} lỗi. PDF nằm trong thư mục '{os.path.basename(dich)}'.")


if __name__ == "__main__":
    chuyen_docx_sang_pdf_giong_save_as()
