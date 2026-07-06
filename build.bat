@echo off
chcp 65001 >nul
echo 正在安装依赖...
python -m pip install --upgrade pip
pip install -r requirements.txt

echo 正在打包...
pyinstaller build.spec --noconfirm

echo 正在组装发布目录...
set RELEASE=release\自动化报表
if exist "%RELEASE%" rmdir /s /q "%RELEASE%"
mkdir "%RELEASE%"
xcopy /E /I /Y "dist\自动化报表\*" "%RELEASE%\"

for %%d in (raw_data analyze_data etl_data screenshot) do (
    if not exist "%RELEASE%\%%d" mkdir "%RELEASE%\%%d"
)
copy /Y "email_list.xlsx" "%RELEASE%\email_list.xlsx"

echo.
echo 打包完成！发布目录: %RELEASE%
echo 双击运行: %RELEASE%\自动化报表.exe
pause
