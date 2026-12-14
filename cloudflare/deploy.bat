@echo off
cd /d "%~dp0"
echo [1/4] Create project (an "already exists" error here is OK)
call npx --yes wrangler pages project create shinryoken-map --production-branch main
echo [2/4] Set BASIC_USER (type a user name, then Enter)
call npx --yes wrangler pages secret put BASIC_USER --project-name shinryoken-map
echo [3/4] Set BASIC_PASS (type a password, then Enter)
call npx --yes wrangler pages secret put BASIC_PASS --project-name shinryoken-map
echo [4/4] Upload
call npx --yes wrangler pages deploy . --project-name shinryoken-map --branch main --commit-dirty=true
pause
