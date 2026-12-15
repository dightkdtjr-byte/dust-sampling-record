@echo off
rem Run once per PC: LABVAULT connects to the server folder without picking a folder (helper starts with Windows)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0labvault_server.ps1" -Install
