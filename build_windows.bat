@echo off
REM 打包成【单个 exe】文件：dist\生育津贴回执提取.exe
REM 用法：双击本脚本，或在 cmd 里执行 build_windows.bat
REM
REM 必须在 Windows 上运行。macOS / Linux 打出来的是本平台的可执行文件，
REM 不是 Windows 的 .exe，拷到 Windows 上双击无反应。
setlocal
cd /d "%~dp0"

if /i not "%OS%"=="Windows_NT" (
    echo 本脚本必须在 Windows 上运行。
    exit /b 1
)

echo ============================================
echo  打包生育津贴回执提取工具（单文件 exe）
echo ============================================
echo.

if not exist ".venv\Scripts\python.exe" (
    echo [1/4] 创建虚拟环境...
    python -m venv .venv || goto :err
    if errorlevel 1 goto :err
) else (
    echo [1/4] 复用已有虚拟环境
)

echo [2/4] 安装依赖（首次需要几分钟，会下载约 100MB）...
.venv\Scripts\python.exe -m pip install --upgrade pip -q
.venv\Scripts\python.exe -m pip install -q -r requirements.txt || goto :err
.venv\Scripts\python.exe -m pip install -q pyinstaller || goto :err

echo [3/4] 打包中（约 2-5 分钟，请勿关闭窗口）...
REM 自解压方案：--onedir 打真实程序，再把目录压成 zip 附在启动器末尾。
REM 纯 --onefile 每次启动都解包 160MB，实测单份转换要多等 11 秒。
.venv\Scripts\python.exe tools\make_selfextract.py || goto :err

set "EXE=dist\生育津贴回执提取.exe"
if not exist "%EXE%" (
    echo 打包结束但没有生成 %EXE%，请看上面的报错。
    goto :err
)

echo.
echo [4/4] 自检（会真的识别一次 PDF，约 30 秒）...
REM 启动器是 --windowed 的 GUI 程序，从 cmd 运行时拿不到控制台输出，
REM 因此以报告文件为准（--report 会把完整结论写进去）。
set "REPORT=%TEMP%\selftest-report.txt"
if exist "%REPORT%" del /q "%REPORT%" >nul 2>&1
"%EXE%" --selftest "test\同版式_合成样例_虚构数据.pdf" --report "%REPORT%"
if exist "%REPORT%" (
    type "%REPORT%"
    findstr /c:"SELFTEST PASS" "%REPORT%" >nul
    if errorlevel 1 (
        echo.
        echo 自检未通过，产物可能不可用，请把上面的报告发出来。
        goto :err
    )
) else (
    echo 自检未生成报告，按失败处理。
    goto :err
)

echo.
echo ============================================
echo  打包成功！
echo ============================================
echo.
echo 产物： %EXE%
for %%A in ("%EXE%") do echo 大小： %%~zA 字节
echo.
echo 把这个 exe 复制到 Windows 电脑，双击即可运行。
echo 不需要安装 Python，不需要联网，不需要 Office。
exit /b 0

:err
echo.
echo ============================================
echo  打包失败，请检查上面的报错信息
echo ============================================
exit /b 1
