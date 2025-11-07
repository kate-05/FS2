@echo off
setlocal enabledelayedexpansion

REM ============================================
REM File and Folder Size Analyzer
REM Compatible with Windows XP through Windows 11
REM ============================================

REM Get the directory where this batch file is located
set "SCRIPT_DIR=%~dp0"
cd /d "%SCRIPT_DIR%"

REM Initialize variables
set "TEMP_DIR=%TEMP%\size_analyzer_%RANDOM%"
set "FILES_TEMP=%TEMP_DIR%\files.txt"
set "FOLDERS_TEMP=%TEMP_DIR%\folders.txt"
set "FILES_SORTED=%TEMP_DIR%\files_sorted.txt"
set "FOLDERS_SORTED=%TEMP_DIR%\folders_sorted.txt"
set "FORMAT_SCRIPT=%TEMP_DIR%\format.vbs"
set "FILES_REPORT=%TEMP_DIR%\files_report.txt"
set "FOLDERS_REPORT=%TEMP_DIR%\folders_report.txt"
set "SORT_CMD=%SystemRoot%\System32\sort.exe"

REM Create temporary directory
if not exist "%TEMP_DIR%" mkdir "%TEMP_DIR%"

REM Clear temporary files
if exist "%FILES_TEMP%" del /q "%FILES_TEMP%" 2>nul
if exist "%FOLDERS_TEMP%" del /q "%FOLDERS_TEMP%" 2>nul
if exist "%FILES_SORTED%" del /q "%FILES_SORTED%" 2>nul
if exist "%FOLDERS_SORTED%" del /q "%FOLDERS_SORTED%" 2>nul
if exist "%FILES_REPORT%" del /q "%FILES_REPORT%" 2>nul
if exist "%FOLDERS_REPORT%" del /q "%FOLDERS_REPORT%" 2>nul

REM Prompt user for target path
echo.
echo ========================================
echo File Size Analysis Tool
echo ========================================
echo.
set "TARGET_PATH="
set /p "TARGET_PATH=Enter path to analyze (press Enter for current folder): "
if "!TARGET_PATH!"=="" set "TARGET_PATH=%SCRIPT_DIR%"

REM Strip surrounding quotes if provided
if "!TARGET_PATH:~0,1!"=="\" set "TARGET_PATH=!TARGET_PATH:~1!"
if "!TARGET_PATH:~-1!"=="\" set "TARGET_PATH=!TARGET_PATH:~0,-1!"

REM Remove trailing backslash if present
if "!TARGET_PATH:~-1!"=="\" set "TARGET_PATH=!TARGET_PATH:~0,-1!"

REM Validate path exists
if not exist "!TARGET_PATH!" (
    echo.
    echo ERROR: Path does not exist: !TARGET_PATH!
    goto :cleanup
)

REM Convert to absolute path
for %%F in ("!TARGET_PATH!") do set "TARGET_PATH=%%~fF"

echo.
echo Analyzing: !TARGET_PATH!
echo This may take a while for large directories...
echo.

REM Initialize counters
set /a FILE_COUNT=0
set /a FOLDER_COUNT=0
set TOTAL_SIZE=0

REM ============================================
REM Process Files
REM ============================================
echo Collecting file information...

pushd "!TARGET_PATH!" 2>nul
if errorlevel 1 (
    echo ERROR: Cannot access path: !TARGET_PATH!
    goto :cleanup
)

for /r %%F in (*) do (
    set /a FILE_COUNT+=1
    
    REM Get file size and absolute path
    for %%A in ("%%F") do (
        set "FILE_SIZE=%%~zA"
        set "FILE_PATH=%%~fA"
        set "FILE_SIZE_PAD=00000000000000000000!FILE_SIZE!"
        set "FILE_SIZE_PAD=!FILE_SIZE_PAD:~-20!"
        
        REM Store file info: size|path
        echo !FILE_SIZE_PAD!^|!FILE_PATH!>>"%FILES_TEMP%"
        
        REM Add to total
        set /a TOTAL_SIZE+=!FILE_SIZE!
    )
    
    REM Progress indicator every 1000 files
    set /a MOD=!FILE_COUNT! %% 1000
    if !MOD!==0 echo   Processed !FILE_COUNT! files...
)

popd

REM ============================================
REM Process Folders
REM ============================================
echo.
echo Calculating folder sizes...

pushd "!TARGET_PATH!" 2>nul

REM Process each folder
for /f "delims=" %%D in ('dir /b /s /ad 2^>nul') do (
    set /a FOLDER_COUNT+=1
    set /a FOLDER_SIZE=0
    
    REM Get absolute path
    set "FOLDER_PATH=%%D"
    for %%P in ("%%D") do set "FOLDER_PATH=%%~fP"
    
    REM Calculate folder size by summing all files in it
    pushd "!FOLDER_PATH!" 2>nul
    if not errorlevel 1 (
        for /r %%F in (*) do (
            for %%A in ("%%F") do (
                set /a FOLDER_SIZE+=%%~zA
            )
        )
        popd
    ) else (
        popd
    )
    
    REM Store folder info: size|path
    set "FOLDER_SIZE_PAD=00000000000000000000!FOLDER_SIZE!"
    set "FOLDER_SIZE_PAD=!FOLDER_SIZE_PAD:~-20!"
    echo !FOLDER_SIZE_PAD!^|!FOLDER_PATH!>>"%FOLDERS_TEMP%"
    
    REM Progress indicator every 100 folders
    set /a MOD=!FOLDER_COUNT! %% 100
    if !MOD!==0 echo   Processed !FOLDER_COUNT! folders...
)

popd

REM ============================================
REM Sort results for report
REM ============================================
echo.
echo Sorting results...

if exist "%FILES_TEMP%" (
    if %FILE_COUNT% GTR 0 (
        "%SORT_CMD%" /R "%FILES_TEMP%" > "%FILES_SORTED%"
    )
)

if exist "%FOLDERS_TEMP%" (
    if %FOLDER_COUNT% GTR 0 (
        "%SORT_CMD%" /R "%FOLDERS_TEMP%" > "%FOLDERS_SORTED%"
    )
)

REM ============================================
REM Create format script
REM ============================================
(
echo Function FormatSize^(size^)
echo     On Error Resume Next
echo     Dim sizeNum
echo     sizeNum = CLng^(size^)
echo     If Err.Number ^<^> 0 Then
echo         FormatSize = size ^& " bytes"
echo         Exit Function
echo     End If
echo     If sizeNum ^< 1024 Then
echo         FormatSize = sizeNum ^& " bytes"
echo     ElseIf sizeNum ^< 1048576 Then
echo         FormatSize = Round^(sizeNum / 1024, 2^) ^& " KB"
echo     ElseIf sizeNum ^< 1073741824 Then
echo         FormatSize = Round^(sizeNum / 1048576, 2^) ^& " MB"
echo     Else
echo         FormatSize = Round^(sizeNum / 1073741824, 2^) ^& " GB"
echo     End If
echo End Function
echo.
echo If WScript.Arguments.Count ^> 0 Then
echo     size = WScript.Arguments^(0^)
echo     WScript.Echo FormatSize^(size^)
echo Else
echo     WScript.Echo "0 bytes"
echo End If
) > "%FORMAT_SCRIPT%"

REM ============================================
REM Display Results
REM ============================================

REM Generate output filename with timestamp
REM Try wmic first (Windows Vista+), fallback to date/time (Windows XP)
set "datetime="
for /f "tokens=2 delims==" %%I in ('wmic os get localdatetime /value 2^>nul') do set datetime=%%I
if "!datetime!"=="" (
    REM Windows XP fallback: use date and time
    set "datetime=%date:~0,4%%date:~5,2%%date:~8,2%_%time:~0,2%%time:~3,2%%time:~6,2%"
    set "datetime=!datetime: =0!"
) else (
    set datetime=!datetime:~0,8!_!datetime:~8,6!
)
set "OUTPUT_FILE=%SCRIPT_DIR%size_analysis_!datetime!.txt"

REM Create output file
(
echo ========================================
echo File Size Analysis Report
echo ========================================
echo Analyzed Path: !TARGET_PATH!
echo Analysis Date: %date% %time%
echo ========================================
echo.
) > "%OUTPUT_FILE%"

echo.
echo ========================================
echo File Size Analysis Report
echo ========================================
echo Analyzed Path: !TARGET_PATH!
echo ========================================
echo.

REM Display Files
echo --- FILES ^(Sorted by Size, Descending^) ---

set /a FILE_RANK=0
if %FILE_COUNT% EQU 0 (
    echo No files found.
    echo No files found.>"%FILES_REPORT%"
) else (
    REM Console uses raw collection order
    set "FILES_DISPLAY=%FILES_TEMP%"
    if exist "!FILES_DISPLAY!" (
        set /a FILE_RANK=0
        if exist "%FILES_REPORT%" del /q "%FILES_REPORT%" 2>nul
        for /f "tokens=1* delims=|" %%A in ('type "!FILES_DISPLAY!"') do (
            set /a FILE_RANK+=1
            set "FILE_SIZE=%%A"
            set "FILE_PATH=%%B"
            
            REM Format size using VBScript
            set "FORMATTED_SIZE="
            for /f "delims=" %%S in ('cscript //nologo "%FORMAT_SCRIPT%" !FILE_SIZE! 2^>nul') do set "FORMATTED_SIZE=%%S"
            
            REM If formatting failed, show raw size
            if "!FORMATTED_SIZE!"=="" (
                set "FORMATTED_SIZE=!FILE_SIZE! bytes"
            )
            
            echo !FILE_RANK!. !FORMATTED_SIZE!    !FILE_PATH!
        )
    ) else (
        echo Warning: File list not found.
    )

    REM For report use sorted order
    set "FILES_TO_USE=%FILES_SORTED%"
    if not exist "%FILES_SORTED%" set "FILES_TO_USE=%FILES_TEMP%"
    if exist "!FILES_TO_USE!" (
        set /a FILE_RANK=0
        if exist "%FILES_REPORT%" del /q "%FILES_REPORT%" 2>nul
        for /f "tokens=1* delims=|" %%A in ('type "!FILES_TO_USE!"') do (
            set /a FILE_RANK+=1
            set "FILE_SIZE=%%A"
            set "FILE_PATH=%%B"
            set "FORMATTED_SIZE="
            for /f "delims=" %%S in ('cscript //nologo "%FORMAT_SCRIPT%" !FILE_SIZE! 2^>nul') do set "FORMATTED_SIZE=%%S"
            if "!FORMATTED_SIZE!"=="" set "FORMATTED_SIZE=!FILE_SIZE! bytes"
            echo !FILE_RANK!. !FORMATTED_SIZE!    !FILE_PATH! >> "%FILES_REPORT%"
        )
    ) else (
        echo Warning: File list not found.
        echo Warning: File list not found.>"%FILES_REPORT%"
    )
)
echo.

REM Append file section to output
(
echo --- FILES ^(Sorted by Size, Descending^) ---
if exist "%FILES_REPORT%" (
    type "%FILES_REPORT%"
) else (
    echo No files found.
)
echo.
) >> "%OUTPUT_FILE%"

REM Display Folders
echo --- FOLDERS ^(Sorted by Size, Descending^) ---

set /a FOLDER_RANK=0
if %FOLDER_COUNT% EQU 0 (
    echo No folders found.
    echo No folders found.>"%FOLDERS_REPORT%"
) else (
    REM Console uses raw collection order
    set "FOLDERS_DISPLAY=%FOLDERS_TEMP%"
    if exist "!FOLDERS_DISPLAY!" (
        set /a FOLDER_RANK=0
        for /f "tokens=1* delims=|" %%A in ('type "!FOLDERS_DISPLAY!"') do (
            set /a FOLDER_RANK+=1
            set "FOLDER_SIZE=%%A"
            set "FOLDER_PATH=%%B"
            
            REM Format size using VBScript
            set "FORMATTED_SIZE="
            for /f "delims=" %%S in ('cscript //nologo "%FORMAT_SCRIPT%" !FOLDER_SIZE! 2^>nul') do set "FORMATTED_SIZE=%%S"
            
            REM If formatting failed, show raw size
            if "!FORMATTED_SIZE!"=="" (
                set "FORMATTED_SIZE=!FOLDER_SIZE! bytes"
            )
            
            echo !FOLDER_RANK!. !FORMATTED_SIZE!    !FOLDER_PATH!
        )
    ) else (
        echo Warning: Folder list not found.
    )

    REM For report use sorted order
    set "FOLDERS_TO_USE=%FOLDERS_SORTED%"
    if not exist "%FOLDERS_SORTED%" set "FOLDERS_TO_USE=%FOLDERS_TEMP%"
    if exist "!FOLDERS_TO_USE!" (
        set /a FOLDER_RANK=0
        if exist "%FOLDERS_REPORT%" del /q "%FOLDERS_REPORT%" 2>nul
        for /f "tokens=1* delims=|" %%A in ('type "!FOLDERS_TO_USE!"') do (
            set /a FOLDER_RANK+=1
            set "FOLDER_SIZE=%%A"
            set "FOLDER_PATH=%%B"
            set "FORMATTED_SIZE="
            for /f "delims=" %%S in ('cscript //nologo "%FORMAT_SCRIPT%" !FOLDER_SIZE! 2^>nul') do set "FORMATTED_SIZE=%%S"
            if "!FORMATTED_SIZE!"=="" set "FORMATTED_SIZE=!FOLDER_SIZE! bytes"
            echo !FOLDER_RANK!. !FORMATTED_SIZE!    !FOLDER_PATH! >> "%FOLDERS_REPORT%"
        )
    ) else (
        echo Warning: Folder list not found.
        echo Warning: Folder list not found.>"%FOLDERS_REPORT%"
    )
)
echo.

REM Append folder section to output
(
echo --- FOLDERS ^(Sorted by Size, Descending^) ---
if exist "%FOLDERS_REPORT%" (
    type "%FOLDERS_REPORT%"
) else (
    echo No folders found.
)
echo.
) >> "%OUTPUT_FILE%"

REM Display Summary
echo ========================================
REM Format total size
if %TOTAL_SIZE% GTR 0 (
    for /f "delims=" %%S in ('cscript //nologo "%FORMAT_SCRIPT%" %TOTAL_SIZE%') do set "TOTAL_FORMATTED=%%S"
) else (
    set "TOTAL_FORMATTED=0 bytes"
)

echo Total Files: %FILE_COUNT%
echo Total Folders: %FOLDER_COUNT%
echo Total Size: !TOTAL_FORMATTED!
echo ========================================
echo.

REM Write summary to output file
(
echo ========================================
echo Total Files: %FILE_COUNT%
echo Total Folders: %FOLDER_COUNT%
echo Total Size: !TOTAL_FORMATTED!
echo ========================================
echo.
) >> "%OUTPUT_FILE%"

echo Results saved to: %OUTPUT_FILE%
echo.

REM ============================================
REM Cleanup
REM ============================================
:cleanup
echo.
echo ========================================
echo Debug Information:
echo ========================================
echo Temp Directory: %TEMP_DIR%
echo Files Temp: %FILES_TEMP%
echo Folders Temp: %FOLDERS_TEMP%
echo Files Sorted: %FILES_SORTED%
echo Folders Sorted: %FOLDERS_SORTED%
echo.
if exist "%FILES_TEMP%" (
    echo Files temp file exists. First 3 lines:
    set /a LINE_COUNT=0
    for /f "tokens=*" %%A in ('type "%FILES_TEMP%"') do (
        set /a LINE_COUNT+=1
        if !LINE_COUNT! LEQ 3 echo   %%A
    )
    if %FILE_COUNT% GTR 0 (
        echo   ... (Total: %FILE_COUNT% files)
    )
) else (
    echo Files temp file does NOT exist.
)
echo.
if exist "%FOLDERS_TEMP%" (
    echo Folders temp file exists. First 3 lines:
    set /a LINE_COUNT=0
    for /f "tokens=*" %%A in ('type "%FOLDERS_TEMP%"') do (
        set /a LINE_COUNT+=1
        if !LINE_COUNT! LEQ 3 echo   %%A
    )
    if %FOLDER_COUNT% GTR 0 (
        echo   ... (Total: %FOLDER_COUNT% folders)
    )
) else (
    echo Folders temp file does NOT exist.
)
echo.
echo To keep temp files for debugging, press Ctrl+C now.
echo Otherwise, temp files will be deleted after 5 seconds...
timeout /t 5 /nobreak >nul 2>&1

if exist "%TEMP_DIR%" (
    rd /s /q "%TEMP_DIR%" 2>nul
)

pause

