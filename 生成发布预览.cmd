@echo off
chcp 65001 >nul
rem 本机预览只编译和整理附件，固定参数，避免触发源码推送。
echo 正在本机生成发布预览，不会提交源码或发布到 GitHub。
pwsh -NoLogo -NoProfile -File "%~dp0update-github.ps1" -Preview
set "update_exit_code=%errorlevel%"
pause
exit /b %update_exit_code%
