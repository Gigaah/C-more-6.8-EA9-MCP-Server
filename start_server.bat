@echo off
setlocal
"%~dp0.venv\Scripts\python.exe" -m cmore_ea9_programmer_mcp.server %*
exit /b %ERRORLEVEL%
