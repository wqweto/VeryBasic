@echo off
rem Compiles the object files of the tests, they are kept in the repository because not every computer has a C compiler
rem Run it in a command prompt of Visual Studio for x86
cd /d "%~dp0"
cl /nologo /c /O2 /GS- /MD sample.c other.c bad.c
cl /nologo /c /Od /GS /Zi /Fd%TEMP%\sample.pdb /MD /Fosample-debug.obj sample.c
cl /nologo /c /O2 /MD /GL /Fowhole.obj other.c
