@echo off
rem LABVAULT launcher: opens LABVAULT already connected to the server folder (no folder picking)
start "LABVAULT" /min powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0labvault_server.ps1"
