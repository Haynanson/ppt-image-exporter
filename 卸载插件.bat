@echo off
chcp 65001 >nul
title 图片型 PPT 导出插件 - 一键卸载
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\uninstall.ps1"
echo.
pause
