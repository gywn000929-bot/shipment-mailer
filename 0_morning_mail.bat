@echo off
chcp 65001 >nul
rem 아침 메일 정리: 받은 메일 분류 + 첨부 저장 + 답 안 온 요청 + 정형 회신 초안(보내지 않음). 끝나면 오늘할일.html 이 열린다.
cd /d "%~dp0"
set PY=python
where python >nul 2>nul || set PY=py
%PY% inbox_router.py --drafts --open %*
if errorlevel 1 pause
