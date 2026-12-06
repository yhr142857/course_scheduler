@echo off
setlocal
call "C:\Program Files\Microsoft Visual Studio\18\Community\VC\Auxiliary\Build\vcvars32.bat"
if errorlevel 1 exit /b 1

cl.exe /nologo /std:c++17 /O2 /W4 /EHsc /LD schedule_solver.cpp /link /OUT:"..\schedule_solver.dll"
if errorlevel 1 exit /b 1

cl.exe /nologo /std:c++17 /O2 /W4 /EHsc schedule_solver.cpp schedule_solver_test.cpp /Fe:"schedule_solver_test.exe"
if errorlevel 1 exit /b 1

schedule_solver_test.exe
if errorlevel 1 exit /b 1

cl.exe /nologo /std:c++17 /O2 /W4 /EHsc schedule_solver_dll_smoke.cpp /Fe:"schedule_solver_dll_smoke.exe"
if errorlevel 1 exit /b 1

schedule_solver_dll_smoke.exe
