@echo off
setlocal
pushd "%~dp0"
if errorlevel 1 exit /b 1

for %%i in (tests\test_*.vbs) do (
	echo Running integration test %%i ...
	cscript.exe //Nologo tests.wsf "%%~fi"
	if errorlevel 1 (
		popd
		exit /b 1
	)
)
popd
echo All integration tests passed.
exit /b 0
