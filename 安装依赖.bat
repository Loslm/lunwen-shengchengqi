@echo off
setlocal
cd /d "%~dp0"
title 课程论文生成器 - 安装依赖

echo.
echo  ============================================
echo    课程论文生成器 - 一键安装依赖
echo  ============================================
echo.

set "PY="

call :findpy python
if defined PY goto found
call :findpy python3
if defined PY goto found
call :findpy py
if defined PY goto found

if exist "%USERPROFILE%\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe" goto localpy

echo  [X] 这台电脑上没找到 Python。
echo.
echo  请先安装 Python 3.9 或更新版本，装完再双击本文件：
echo      https://www.python.org/downloads/
echo  安装时务必勾选 "Add Python to PATH"。
echo.
pause
exit /b 1

:localpy
set "PY=%USERPROFILE%\.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe"

:found
echo  [i] 使用的 Python：
echo      %PY%
echo.

"%PY%" -c "import docx, PIL" >nul 2>nul
if not errorlevel 1 goto already

"%PY%" -m pip --version >nul 2>nul
if errorlevel 1 "%PY%" -m ensurepip --upgrade >nul 2>nul

echo  [1/4] 正在安装 python-docx 和 Pillow ...
"%PY%" -m pip install --disable-pip-version-check python-docx Pillow
call :check
if not errorlevel 1 goto done

echo.
echo  [2/4] 换个安装位置再试（--user）...
"%PY%" -m pip install --user --disable-pip-version-check python-docx Pillow
call :check
if not errorlevel 1 goto done

echo.
echo  [3/4] 官方源连不上，改用国内镜像（清华）...
"%PY%" -m pip install -i https://pypi.tuna.tsinghua.edu.cn/simple --disable-pip-version-check python-docx Pillow
call :check
if not errorlevel 1 goto done

echo.
echo  [4/4] 国内镜像 + --user 再试一次 ...
"%PY%" -m pip install -i https://pypi.tuna.tsinghua.edu.cn/simple --user --disable-pip-version-check python-docx Pillow
call :check
if not errorlevel 1 goto done

echo.
echo  [X] 四次都没装成功。可能是没联网，或被安全软件 / 公司网络拦了。
echo.
echo  可以打开命令行，手动执行下面这行看看具体报错：
echo      "%PY%" -m pip install -i https://pypi.tuna.tsinghua.edu.cn/simple python-docx Pillow
echo.
echo  还不行，就把这一整屏报错截图发作者。
echo.
pause
exit /b 1

:already
echo  [成功] 依赖已经装好了，不用再装。
echo         直接双击「启动服务.bat」就能用。
echo.
pause
exit /b 0

:done
echo.
echo  [成功] 依赖装好了。
echo         现在双击「启动服务.bat」就能用。
echo.
pause
exit /b 0

:check
"%PY%" -c "import docx, PIL" >nul 2>nul
exit /b %errorlevel%

:findpy
"%~1" -c "import sys" >nul 2>nul
if errorlevel 1 exit /b 0
set "PY=%~1"
exit /b 0
