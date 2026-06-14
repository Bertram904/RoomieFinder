#!/usr/bin/env bash
# Git Bash / Linux — chạy 4 class unit test
cd "$(dirname "$0")/roomie-finder-core" || exit 1
if [[ -f ./mvnw ]]; then
  ./mvnw test -Dtest=ChatServiceImplTest,ChatWebSocketControllerTest,NotificationServiceImplTest,TrustSafetyServiceImplTest -q
elif [[ -f ./mvnw.cmd ]]; then
  cmd //c mvnw.cmd test -Dtest=ChatServiceImplTest,ChatWebSocketControllerTest,NotificationServiceImplTest,TrustSafetyServiceImplTest -q
else
  echo "Không tìm thấy mvnw" >&2
  exit 1
fi
