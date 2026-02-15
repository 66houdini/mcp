@echo off
cd /d "%~dp0"
echo Starting Word MCP Server...
call .venv\Scripts\activate.bat
python -m word_mcp_server.server
pause
