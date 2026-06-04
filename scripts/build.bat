@echo off
setlocal
cd /d %~dp0\..

set PYINSTALLER=%USERPROFILE%\AppData\Roaming\Python\Python314\Scripts\pyinstaller.exe
if not exist "%PYINSTALLER%" set PYINSTALLER=pyinstaller

if exist vendor set PYTHONPATH=%CD%\vendor;%PYTHONPATH%

"%PYINSTALLER%" ^
  --noconfirm ^
  --clean ^
  --onefile ^
  --windowed ^
  --name SafetyNoticeTool ^
  --paths src ^
  --hidden-import safety_notice_tool.app ^
  --hidden-import safety_notice_tool.document_generator ^
  --hidden-import safety_notice_tool.excel_exporter ^
  --hidden-import safety_notice_tool.models ^
  --hidden-import safety_notice_tool.storage ^
  --exclude-module PyQt5 ^
  --exclude-module PySide6 ^
  --exclude-module pandas ^
  --exclude-module numpy ^
  main.py

if errorlevel 1 exit /b %errorlevel%

copy /Y tongzhidan.docx dist\tongzhidan.docx
if exist yinhuantupin.docx copy /Y yinhuantupin.docx dist\yinhuantupin.docx
if not exist dist\data mkdir dist\data
if not exist dist\output mkdir dist\output
if not exist dist\templates mkdir dist\templates
