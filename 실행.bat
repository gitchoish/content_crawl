@echo off
title 미래에셋 브랜드 모니터링 시스템 실행기
echo ======================================================
echo    미래에셋 브랜드 실시간 모니터링 시스템을 시작합니다.
echo    이 창을 닫으면 프로그램이 종료됩니다.
echo ======================================================
echo.

:: 1. 필수 라이브러리 체크 및 설치 (없을 경우에만 실행됨)
echo [1/2] 필수 라이브러리 상태를 확인 중입니다...
pip install streamlit pandas requests beautifulsoup4 schedule openpyxl

echo.
echo [2/2] 대시보드 서버를 가동 중입니다...
echo.

:: 2. 스트림릿 앱 실행
streamlit run mirae_app.py

:: 만약 에러로 인해 종료될 경우 창이 바로 닫히지 않게 대기
pause