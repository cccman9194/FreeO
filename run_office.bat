@echo off
chcp 65001 > nul
title Free Office - AI 통합 오피스
cd /d "%~dp0"
python main.py
if errorlevel 1 (
    echo [오류] Free Office 실행 중 문제가 발생했습니다.
    pause
)
