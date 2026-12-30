@echo off
if exist "%~dp0ZhangYe.exe" (
  start "" "%~dp0ZhangYe.exe" --demo
) else if exist "%~dp0dist\ZhangYe.exe" (
  start "" "%~dp0dist\ZhangYe.exe" --demo
) else (
  echo Run build.ps1 first.
  pause
)
