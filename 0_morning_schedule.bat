@echo off
chcp 65001 >nul
rem 평일 아침 8:40에 아침 메일 정리를 자동으로 돌리도록 윈도 작업 스케줄러에 등록한다. 지우려면: schtasks /Delete /TN MailMakerMorning /F
cd /d "%~dp0"
schtasks /Create /F /TN MailMakerMorning /SC WEEKLY /D MON,TUE,WED,THU,FRI /ST 08:40 /TR "\"%~dp00_morning_mail.bat\""
if errorlevel 1 ( echo 등록하지 못했습니다. & pause & exit /b )
echo 등록 끝. 평일 8:40에 메일을 정리하고 오늘할일.html 을 엽니다. (Outlook이 켜져 있어야 합니다)
pause
