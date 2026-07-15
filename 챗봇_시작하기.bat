@echo off
start "chatbot-backend" "C:\Users\LG\AppData\Local\Programs\Python\Python312\python.exe" "%~dp0app.py"
start "chatbot-frontend" "C:\Users\LG\AppData\Local\Programs\Python\Python312\python.exe" -m http.server 5500 --directory "%~dp0."
ping -n 3 127.0.0.1 > nul
start "" "http://127.0.0.1:5500/삼성창원병원_간호_임상지원챗봇.html"
