@echo off
rem Compiles the object files of the tests, they are kept in the repository because not every computer has a C compiler
rem Run it in a command prompt of Visual Studio for x86, and as make-obj.cmd x64 in the one for x64
cd /d "%~dp0"
if "%1"=="x64" goto x64
cl /nologo /c /O2 /GS- /MD sample.c other.c bad.c
cl /nologo /c /Od /GS /Zi /Fd%TEMP%\sample.pdb /MD /Fosample-debug.obj sample.c
cl /nologo /c /O2 /MD /GL /Fowhole.obj other.c
cl /nologo /c /O2 /GS- /MD /bigobj /Fosample-big.obj sample.c
exit /b
:x64
cl /nologo /c /O2 /GS- /MD /Fosample-x64.obj sample.c
cl /nologo /c /O2 /GS- /MD /Foother-x64.obj other.c
cl /nologo /c /Od /GS /Zi /Fd%TEMP%\sample.pdb /MD /Fosample-debug-x64.obj sample.c
