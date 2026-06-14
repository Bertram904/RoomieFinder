@echo off
cd /d "%~dp0roomie-finder-core"
call mvnw.cmd test -Dtest=ChatServiceImplTest,ChatWebSocketControllerTest,NotificationServiceImplTest,TrustSafetyServiceImplTest -q
