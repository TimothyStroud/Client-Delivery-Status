@echo off
cd /d H:\
set "LOG=C:\Users\tls2\.claude\projects\H--\big_board_ado_run.log"
echo ==== %DATE% %TIME% ==== >> "%LOG%"
type "C:\Users\tls2\.claude\projects\H--\big_board_ado_prompt.txt" | "C:\Users\tls2\.local\bin\claude.exe" -p --model sonnet --allowedTools "Bash(python C:/Users/tls2/.claude/skills/big-board-ado-comments/bb_comments.py:*),Read(//c/Users/tls2/AppData/Local/Temp/big_board_ado/**),mcp__plugin_Notion_notion__notion-fetch,mcp__plugin_Notion_notion__notion-update-page,mcp__plugin_Notion_notion__notion-create-file-upload" >> "%LOG%" 2>&1
