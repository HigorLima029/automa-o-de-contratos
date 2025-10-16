@echo off
echo ========================================
echo   GERADOR DE EXECUTAVEL - SCOPE BRASIL
echo ========================================
echo.

echo [1/3] Instalando dependencias...
pip install -r requirements_exe.txt
echo.

echo [2/3] Gerando executavel...
pyinstaller --onefile --windowed --name "Automacao_Contratos_SCOPE" --icon=NONE automacao_gui.py
echo.

echo [3/3] Limpando arquivos temporarios...
rmdir /s /q build
del /q *.spec
echo.

echo ========================================
echo  CONCLUIDO!
echo  O executavel esta em: dist\Automacao_Contratos_SCOPE.exe
echo ========================================
echo.
pause