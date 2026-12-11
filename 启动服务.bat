@echo off
setlocal
cd /d "%~dp0"

echo.
echo  ============================================
echo    课程论文生成器 - 启动中
echo  ============================================
echo.

set "PY="
set "NOB="
if "%CP_NO_BROWSER%"=="1" set "NOB=--no-browser"

call :probe python
if defined PY goto run
call :probe python3
if defined PY goto run
call :probe py
if defined PY goto run

if exist "%USERPROFILE%\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe" goto localpy

where python >nul 2>nul
if errorlevel 1 goto nopython
goto install

:localpy
set "PY=%USERPROFILE%\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"
goto run

:install
echo.
echo  [!] 已找到 Python，但缺少 python-docx / Pillow。
echo      即将打开「安装依赖.bat」自动补装，装完按任意键继续。
echo.
call "%~dp0安装依赖.bat"
call :probe python
if not defined PY goto nodocx
goto run

:run
echo.
echo  正在启动服务，浏览器会自动打开。
echo  如果浏览器没弹出，复制下面窗口里打印的地址到浏览器。
echo  关闭这个窗口即可停止服务。
echo.
"%PY%" app.py %NOB%
echo.
echo  服务已停止。按任意键关闭窗口。
pause >nul
exit /b 0

:probe
"%~1" -c "import docx, PIL" >nul 2>nul
if errorlevel 1 exit /b 0
set "PY=%~1"
exit /b 0

:nopython
echo.
echo  [X] 这台电脑上没找到 Python。
echo.
echo  请先安装 Python 3.9 或更新版本：https://www.python.org/downloads/
echo  安装时务必勾选 "Add Python to PATH"，装完重新双击本文件。
echo.
pause
exit /b 1

:nodocx
echo.
echo  [X] 缺少 python-docx / Pillow，且自动安装没有成功。
echo.
echo  请先双击同目录的「安装依赖.bat」把依赖装好，再重新双击本文件。
echo  或者手动打开命令行，执行：
echo      pip install python-docx Pillow -i https://pypi.tuna.tsinghua.edu.cn/simple
echo.
pause
exit /b 1
