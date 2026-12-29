@echo off
chcp 65001 >nul
title 图片型 PPT 导出插件 - 一键安装
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\install.ps1"
echo.
pause
