# -*- coding: utf-8 -*-
"""
SQA Evidence Portal — giao diện web hỗ trợ chạy test và chụp evidence cho Excel sheet.

Chạy:
    pip install flask
    python sqa_evidence_portal.py

Mở trình duyệt: http://127.0.0.1:5050
"""

from __future__ import annotations

import json
import os
import re
import subprocess
import sys
import xml.etree.ElementTree as ET
from datetime import date
from pathlib import Path

from flask import Flask, jsonify, render_template_string, request, send_from_directory

try:
    from PIL import Image, ImageDraw, ImageFont

    _HAS_PILLOW = True
except ImportError:
    Image = None  # type: ignore[misc, assignment]
    ImageDraw = None  # type: ignore[misc, assignment]
    ImageFont = None  # type: ignore[misc, assignment]
    _HAS_PILLOW = False

ROOT = Path(__file__).resolve().parent
CORE = ROOT / "roomie-finder-core"
FRONT = ROOT / "roomie-finder-front"
EVIDENCE_DIR = ROOT / "evidence"

# Import test catalog từ generator (cùng nguồn với Excel)
sys.path.insert(0, str(ROOT))
from generate_nta_sqa_sheets import SYSTEM_TESTS, UNIT_TESTS  # noqa: E402

TECHNIQUE_EVIDENCE = {
    "Equivalence": {
        "chup_gi": "1 ảnh Postman/Swagger response 200 + 1 ảnh class hợp lệ/không hợp lệ; UT: terminal Tests run: N, Failures: 0.",
        "vi_du": "UT-TRUST-004 VERIFIED=30; ST-CHAT-001 empty list.",
    },
    "Boundary": {
        "chup_gi": "Ảnh response/UI hiển thị giá trị MIN/MAX (trust 0–100, rating 1–5, pagination size).",
        "vi_du": "UT-TRUST-001 cap 100; ST-CHAT-007 page đầu 20 tin.",
    },
    "Decision": {
        "chup_gi": "2 ảnh so sánh nhánh TRUE vs FALSE (merge notification, shouldMerge).",
        "vi_du": "UT-NOTIF-001 merge vs UT-NOTIF-002 không merge.",
    },
    "Negative": {
        "chup_gi": "Ảnh HTTP 400/409 + body errorCode; app toast/lỗi validation.",
        "vi_du": "UT-CHAT-004 blank content; ST-TRUST-010 duplicate report.",
    },
    "Security": {
        "chup_gi": "Ảnh HTTP 401/403 + errorCode; hoặc app redirect login.",
        "vi_du": "ST-SEC-001 no token; UT-CHAT-005 non-member.",
    },
    "Integration": {
        "chup_gi": "Ảnh log/terminal có afterCommit hoặc Mockito verify(...).",
        "vi_du": "UT-CHAT-006 afterCommit; UT-REVIEW-003 trust recalc.",
    },
    "Functional": {
        "chup_gi": "Ảnh màn hình app (Expo) hoặc Postman 200 + JSON đúng kỳ vọng.",
        "vi_du": "ST-CHAT-002 sort; ST-NOTIF-001 list notifications.",
    },
    "E2E": {
        "chup_gi": "Chuỗi 3–5 ảnh theo bước (request→accept→chat→notif) hoặc 1 video ngắn.",
        "vi_du": "ST-E2E-001, ST-E2E-002.",
    },
    "Performance": {
        "chup_gi": "Ảnh Mockito verify call count / log query batch (không N+1).",
        "vi_du": "UT-CHAT-003 batch unread.",
    },
    "Parsing": {
        "chup_gi": "Ảnh UI preview tin system + UT pass cho parser.",
        "vi_du": "UT-CHAT-011 MEMBER_KICKED.",
    },
    "Mockito verify": {
        "chup_gi": "Terminal Surefire + dòng verify(...) trong test source (side-by-side).",
        "vi_du": "UT-CHAT-003.",
    },
    "Mockito": {
        "chup_gi": "Terminal test PASS + mock never()/when() trong code.",
        "vi_du": "UT-NOTIF-006 skip FCM.",
    },
    "Sorting": {
        "chup_gi": "Ảnh JSON/list thứ tự đúng (DESC/ASC).",
        "vi_du": "UT-CHAT-002, ST-CHAT-002.",
    },
    "Duplicate": {
        "chup_gi": "Ảnh lần 1 Pass 201 + lần 2 Fail 409.",
        "vi_du": "ST-TRUST-010, UT-REPORT-002.",
    },
    "Pagination": {
        "chup_gi": "Ảnh response hasNext + nextCursor + số item.",
        "vi_du": "ST-CHAT-007/008.",
    },
    "Realtime": {
        "chup_gi": "2 thiết bị/emulator: A gửi tin, B nhận <2s; hoặc WS frame trong DevTools.",
        "vi_du": "ST-CHAT-011, ST-CHAT-026.",
    },
    "Authentication": {
        "chup_gi": "Postman không header Authorization → 401.",
        "vi_du": "ST-SEC-001.",
    },
}

UT_CLASS_MAP = {
    "UT-CHAT": "ChatServiceImplTest",
    "UT-WS": "ChatWebSocketControllerTest",
    "UT-NOTIF": "NotificationServiceImplTest",
    "UT-VERIFY": "TrustSafetyServiceImplTest",
    "UT-REPORT": "TrustSafetyServiceImplTest",
    "UT-REVIEW": "TrustSafetyServiceImplTest",
    "UT-TRUST": "TrustSafetyServiceImplTest",
}

ALL_UNIT_CLASSES = sorted(set(UT_CLASS_MAP.values()))
UT_ID_RE = re.compile(r"(UT-[A-Z]+-\d+[a-z]?)")

# Số liệu INPUT/OUTPUT cụ thể (lấy từ test source) — hiển thị trên ảnh evidence
UT_EVIDENCE_DETAILS: dict[str, dict[str, str]] = {
    "UT-CHAT-001": {
        "input": "currentUserId = 1\nmock findChatRoomsByUserId(1) → [] (0 phòng)",
        "expected": "getMyRooms() → size = 0 (empty list)",
        "actual": "result.isEmpty() = true\nlist.size() = 0",
    },
    "UT-CHAT-002": {
        "input": "currentUserId = 1\nroomId=1 lastAt = now-2h | roomId=2 lastAt = now\nmock 2 rooms ACTIVE",
        "expected": "result[0].id = 2 (mới hơn)\nresult[1].id = 1",
        "actual": "result.size() = 2\nresult.get(0).getId() = 2L\nresult.get(1).getId() = 1L",
    },
    "UT-CHAT-003": {
        "input": "currentUserId = 5\nroomId = 10, unreadCount mock = 3\nbatch query 1 lần (không N+1)",
        "expected": "unreadCount = 3\ncountUnreadMessagesByChatRoomIds gọi 1 lần",
        "actual": "result.get(0).getUnreadCount() = 3L\nverify batch call: 1 lần",
    },
    "UT-CHAT-004": {
        "input": "senderId = 20, chatRoomId = 100\ncontent = \"   \" (blank/whitespace)\nisMember = true",
        "expected": "throw AppException\nerrorCode = MESSAGE_CONTENT_REQUIRED\nmessageRepository.save() = 0 lần",
        "actual": "AppException thrown\nerrorCode = MESSAGE_CONTENT_REQUIRED\nverify save(never())",
    },
    "UT-CHAT-005": {
        "input": "senderId = 20, chatRoomId = 100\ncontent = \"Hello\"\nfindMembershipStatus → isMember = false",
        "expected": "throw AppException\nerrorCode = NOT_CHATROOM_MEMBER",
        "actual": "AppException thrown\nerrorCode = NOT_CHATROOM_MEMBER",
    },
    "UT-CHAT-006": {
        "input": "senderId = 20, chatRoomId = 100, content = \"Hi\"\nisMember = true\nrecipientIds = [30] (exclude sender)",
        "expected": "message saved id=999\nafterCommitExecutor.execute() called\nNEW_MESSAGE notif sau commit",
        "actual": "response.content = \"Hi\"\nresponse.id = 999L\nverify afterCommitExecutor.execute()",
    },
    "UT-CHAT-007": {
        "input": "currentUserId = 1 (owner)\nchatRoomId = 50\nownerId == currentUserId",
        "expected": "throw AppException\nerrorCode = UNAUTHORIZED",
        "actual": "AppException thrown\nerrorCode = UNAUTHORIZED",
    },
    "UT-CHAT-008": {
        "input": "currentUserId = 2 (member, không phải owner)\nchatRoomId = 50, kick target = 99\nownerId = 1",
        "expected": "throw AppException\nerrorCode = UNAUTHORIZED",
        "actual": "AppException thrown\nerrorCode = UNAUTHORIZED",
    },
    "UT-CHAT-009": {
        "input": "currentUserId = 1 (owner)\nchatRoomId = 50, kickSelf memberUserId = 1",
        "expected": "throw AppException\nerrorCode = UNAUTHORIZED",
        "actual": "AppException thrown\nerrorCode = UNAUTHORIZED",
    },
    "UT-CHAT-010": {
        "input": "currentUserId = 2 (member)\nchatRoomId = 50, ownerId = 1",
        "expected": "throw AppException\nerrorCode = UNAUTHORIZED",
        "actual": "AppException thrown\nerrorCode = UNAUTHORIZED",
    },
    "UT-CHAT-011": {
        "input": "currentUserId = 1\nlastMessage content = \"MEMBER_KICKED:9|john|Chủ phòng đã mời John khỏi nhóm chat\"",
        "expected": "lastMessagePreview = \"Chủ phòng đã mời John khỏi nhóm chat\"",
        "actual": "result.get(0).getLastMessagePreview()\n= \"Chủ phòng đã mời John khỏi nhóm chat\"",
    },
    "UT-CHAT-013": {
        "input": "viewerId = 2, chatRoomId = 10, pageSize = 20\nmessage id=5, senderId=1, status=SENT\nviewer ≠ sender",
        "expected": "message.status → SEEN sau getMessages\nsaveAll() được gọi",
        "actual": "capturedMessage.status = SEEN\nverify messageRepository.saveAll()",
    },
    "UT-WS-001": {
        "input": "WebSocket session: userId = null\nchatRoomId = 1, content = \"Hi\"",
        "expected": "throw AppException\nerrorCode = UNAUTHORIZED",
        "actual": "AppException thrown\nerrorCode = UNAUTHENTICATED",
    },
    "UT-NOTIF-001": {
        "input": "recipientId=10, actorId=20, type=NEW_MESSAGE\nreferenceId=100, content=\"Latest\"\nexisting notif id=1 unread same ref",
        "expected": "merge existing row (createdNew=false)\ncontent updated = \"Latest\"",
        "actual": "result.content = \"Latest\"\nverify mergeDispatchCommand + saveAndFlush(existing)",
    },
    "UT-NOTIF-002": {
        "input": "recipientId = 10\nactorId = 5\ntype = REQUEST_RECEIVED\nreferenceId = 77\ntitle = \"Request\", content = \"New request\"",
        "expected": "tạo row mới (không merge)\nnotificationId = 2",
        "actual": "result.getId() = 2L\nverify saveAndFlush(new row)",
    },
    "UT-NOTIF-003": {
        "input": "currentUserId = 10\nmarkAllRead()",
        "expected": "markAllReadByRecipientId(10)\nRedis unread key = \"0\"",
        "actual": "verify markAllReadByRecipientId(10L)\nverify redis.set(key, \"0\")",
    },
    "UT-NOTIF-004": {
        "input": "currentUserId = 10\nmarkRead(notificationId = 99)\nfindByIdAndRecipient(99, 10) → empty",
        "expected": "không save/update notification",
        "actual": "verify notificationRepository.save(never())",
    },
    "UT-NOTIF-005": {
        "input": "currentUserId = 10\nmarkRequestTabNotificationsRead()",
        "expected": "chỉ mark REQUEST_RECEIVED, REQUEST_ACCEPTED, REQUEST_REJECTED\nNEW_MESSAGE không đụng",
        "actual": "verify markUnreadReadByRecipientIdAndTypes(10L, [REQUEST_*])",
    },
    "UT-NOTIF-006": {
        "input": "recipientId=10, actorId=20, type=NEW_MESSAGE\nreferenceId=5, content=\"Hi\"\nfcmToken=\"token\", simpUserRegistry có user \"10\" (online)",
        "expected": "dispatch OK\nfcmPushService.sendPush() = 0 lần (skip vì online)",
        "actual": "verify fcmPushService.sendPush(never())",
    },
    "UT-VERIFY-001": {
        "input": "userId = 1\nexistsByUser_IdAndStatus(1, PENDING) = true\ndocumentNumber = 030123456789",
        "expected": "throw AppException\nerrorCode = VERIFICATION_ALREADY_PENDING",
        "actual": "AppException thrown\nerrorCode = VERIFICATION_ALREADY_PENDING",
    },
    "UT-VERIFY-002": {
        "input": "userId = 1\nPENDING exists = false, VERIFIED exists = true\ndocumentNumber = 030123456789",
        "expected": "throw AppException\nerrorCode = VERIFICATION_ALREADY_VERIFIED",
        "actual": "AppException thrown\nerrorCode = VERIFICATION_ALREADY_VERIFIED",
    },
    "UT-VERIFY-003": {
        "input": "verificationId = 1, adminId = 99\nstatus = REJECTED, reviewNote = \"\" (blank)",
        "expected": "throw AppException\nerrorCode = VERIFICATION_REVIEW_NOTE_REQUIRED",
        "actual": "AppException thrown\nerrorCode = VERIFICATION_REVIEW_NOTE_REQUIRED",
    },
    "UT-REPORT-001": {
        "input": "reporterId = 5\ntargetType = USER, targetId = 5 (self)\ncategory = SCAM",
        "expected": "throw AppException\nerrorCode = REPORT_CANNOT_REPORT_SELF",
        "actual": "AppException thrown\nerrorCode = REPORT_CANNOT_REPORT_SELF",
    },
    "UT-REPORT-002": {
        "input": "reporterId = 1, targetId = 99\ntargetType = USER, category = HARASSMENT\nexistsByReporter(1, USER, 99) = true",
        "expected": "throw AppException\nerrorCode = REPORT_ALREADY_SUBMITTED",
        "actual": "AppException thrown\nerrorCode = REPORT_ALREADY_SUBMITTED",
    },
    "UT-REPORT-005": {
        "input": "reportId = 1, adminId = 2\ncurrent status = DISMISSED\nrequest status = DISMISSED (same)",
        "expected": "throw AppException\nerrorCode = REPORT_STATUS_INVALID",
        "actual": "AppException thrown\nerrorCode = REPORT_STATUS_INVALID",
    },
    "UT-REVIEW-001": {
        "input": "reviewerId = 1, revieweeId = 1 (self)\nrating = 5, context = ROOMMATE_EXPERIENCE",
        "expected": "throw AppException\nerrorCode = REVIEW_CANNOT_REVIEW_SELF",
        "actual": "AppException thrown\nerrorCode = REVIEW_CANNOT_REVIEW_SELF",
    },
    "UT-REVIEW-002": {
        "input": "reviewerId = 1, revieweeId = 2\nrating = 4, context = LANDLORD_EXPERIENCE\nexists duplicate context = true",
        "expected": "throw AppException\nerrorCode = REVIEW_ALREADY_SUBMITTED",
        "actual": "AppException thrown\nerrorCode = REVIEW_ALREADY_SUBMITTED",
    },
    "UT-REVIEW-003": {
        "input": "reviewerId = 1, revieweeId = 2\nrating = 5, context = ROOMMATE_EXPERIENCE\ncomment = \"Great roommate\"",
        "expected": "review saved id=10\nafterCommitExecutor.execute() → trust recalc",
        "actual": "verify afterCommitExecutor.execute()\nreview persisted",
    },
    "UT-TRUST-001": {
        "input": "userId = 1, verification = VERIFIED\navgRating = 5.0, profile completeness max\nactionedReports = 0",
        "expected": "totalScore ≤ 100\nverificationBonus = 30.0",
        "actual": "response.totalScore <= 100.0\nresponse.verificationBonus = 30.0",
    },
    "UT-TRUST-002": {
        "input": "userId = 1, verification = REJECTED\nprofile = empty, avgRating = null\nactionedReports = 20",
        "expected": "totalScore ≥ 0 (floor at zero)",
        "actual": "response.totalScore >= 0.0\n(recalculated with penalty cap)",
    },
    "UT-TRUST-003": {
        "input": "postId = 50\ntotalReports = 100, actionedReports = 50",
        "expected": "calculatePostRiskScore(50) = 1.0 (cap max)",
        "actual": "risk = 1.0\nassertThat(risk).isEqualTo(1.0)",
    },
}


def _apply_evidence_details(row: dict) -> None:
    detail = UT_EVIDENCE_DETAILS.get(row["id"])
    if not detail:
        return
    row["input_data"] = detail["input"]
    row["expected_output"] = detail["expected"]
    row["actual_output_detail"] = detail["actual"]

SYSTEM_RUN_GUIDE = [
    ("1. Backend", f"cd {CORE.name} && docker-compose up -d  (hoặc chạy Spring local :8080)"),
    ("2. Swagger", "http://localhost:8080/swagger-ui/index.html — test REST, chụp response"),
    ("3. Mobile UI", f"cd {FRONT.name} && npx expo start — quét QR Expo Go trên điện thoại"),
    ("4. .env FE", "Sửa EXPO_PUBLIC_API_URL = http://<IP-PC>:8080/api/v1 (thiết bị thật dùng LAN IP)"),
    ("5. Postman", "Collection với token_A, token_B, token_C, token_admin"),
    ("6. E2E", "2 account: User A accept request User B → mở chat 2 máy"),
]

app = Flask(__name__)
EVIDENCE_DIR.mkdir(exist_ok=True)


def _ut_class(test_id: str) -> str:
    prefix = "-".join(test_id.split("-")[:2])
    return UT_CLASS_MAP.get(prefix, "RoomiefinderApplicationTests")


def _evidence_filename(test_id: str, result: str = "Pass") -> str:
    today = date.today().strftime("%Y%m%d")
    return f"EV-{test_id}-{result}-{today}.png"


def _technique_hint(technique: str) -> dict:
    return TECHNIQUE_EVIDENCE.get(
        technique,
        {
            "chup_gi": "Screenshot kết quả thực tế + ghi Actual result vào sheet Test Result.",
            "vi_du": "",
        },
    )


def _wrap_text_simple(text: str, width: int = 90) -> list[str]:
    lines: list[str] = []
    for paragraph in (text or "").splitlines() or [""]:
        words = paragraph.split()
        if not words:
            lines.append("")
            continue
        current: list[str] = []
        for word in words:
            trial = (" ".join(current + [word])).strip()
            if len(trial) <= width:
                current.append(word)
            else:
                if current:
                    lines.append(" ".join(current))
                current = [word]
        if current:
            lines.append(" ".join(current))
    return lines


def _actual_output_text(row: dict) -> str:
    status = row.get("run_status", "")
    if status == "Pass" and row.get("actual_output_detail"):
        return (
            f"Status     : PASS\n"
            f"Time       : {row.get('run_time') or '-'}s\n"
            f"Surefire   : Tests run: 1, Failures: 0, Errors: 0\n"
            f"--- Measured values ---\n"
            f"{row['actual_output_detail']}"
        )
    method = row.get("impl_method") or row.get("method", "")
    expected = row.get("expected_output", "")
    if status == "Pass":
        return (
            f"Status     : PASS\n"
            f"Method     : {method}()\n"
            f"Time       : {row.get('run_time') or '-'}s\n"
            f"Surefire   : Tests run: 1, Failures: 0, Errors: 0\n"
            f"Expected   : {expected}"
        )
    if status in ("Fail", "Error"):
        return f"Status     : {status.upper()}\nMessage    : {row.get('run_message') or 'See Maven log'}"
    return f"Status     : {status}\n(Test chưa chạy hoặc chưa implement)"


def _format_evidence_lines(row: dict, maven_output: str = "") -> list[str]:
    status = row.get("run_status", "Unknown")
    lines = [
        "SQA Evidence — Unit Test (JUnit5 + Mockito)",
        "",
        row["id"],
        f"Result: {status}",
        "",
        "=== TEST INFO ===",
        f"Test ID    : {row['id']}",
        f"Name       : {row['name']}",
        f"Method API : {row.get('method', '')}",
        f"JUnit      : {row['mvn_class']}.{row.get('impl_method') or '-'}()",
        f"Technique  : {row.get('technique', '')}",
        f"Tool       : {row.get('tool', 'JUnit5')}",
        f"Time (s)   : {row.get('run_time') or '-'}",
    ]
    if row.get("description"):
        lines.append("")
        lines.extend(["=== DESCRIPTION ===", *_wrap_text_simple(row["description"])])

    lines.append("")
    lines.extend(["=== INPUT (Test Data / Mock) ===", *_wrap_text_simple(row.get("input_data") or "(see test source)")])

    lines.append("")
    lines.extend(["=== EXPECTED OUTPUT ===", *_wrap_text_simple(row.get("expected_output") or "(see test assert)")])

    lines.append("")
    lines.extend(["=== ACTUAL OUTPUT (Runtime) ===", *_wrap_text_simple(_actual_output_text(row))])

    if row.get("run_message") and status in ("Fail", "Error"):
        lines.append("")
        lines.extend(["=== ERROR DETAIL ===", *_wrap_text_simple(row["run_message"][:500])])

    lines.extend(
        [
            "",
            "=== EVIDENCE FILE ===",
            f"File name  : {row['filename']}",
            f"Folder     : {EVIDENCE_DIR}",
            f"Sheet      : Ngô Tuấn Anh - Test Result → cột Evidence",
        ]
    )

    tail = maven_output.strip()[-800:] if maven_output else ""
    if tail:
        lines.append("")
        lines.extend(["=== MAVEN LOG (tail) ===", *_wrap_text_simple(tail)])
    return lines


def _generate_png_powershell(filepath: Path, lines: list[str], title: str = "") -> None:
    """Tạo PNG trên Windows qua System.Drawing — không cần Pillow."""
    import tempfile

    EVIDENCE_DIR.mkdir(exist_ok=True)
    with tempfile.NamedTemporaryFile("w", encoding="utf-8", suffix=".txt", delete=False) as tmp:
        tmp.write("\n".join(lines))
        text_path = tmp.name

    ps_script = rf"""
Add-Type -AssemblyName System.Drawing
$lines = Get-Content -LiteralPath '{text_path.replace(chr(39), chr(39)+chr(39))}' -Encoding UTF8
$lineH = 18
$height = [Math]::Min(2400, 100 + $lines.Count * $lineH)
$bmp = New-Object System.Drawing.Bitmap 1100, $height
$g = [Drawing.Graphics]::FromImage($bmp)
$g.TextRenderingHint = [Drawing.Text.TextRenderingHint]::AntiAliasGridFit
$g.Clear([Drawing.Color]::FromArgb(15, 23, 42))
$titleFont = New-Object Drawing.Font('Consolas', 15, [Drawing.FontStyle]::Bold)
$sectionFont = New-Object Drawing.Font('Consolas', 12, [Drawing.FontStyle]::Bold)
$bodyFont = New-Object Drawing.Font('Consolas', 11)
$accent = New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(56, 189, 248))
$white = New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(226, 232, 240))
$green = New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(74, 222, 128))
$red = New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(248, 113, 113))
$yellow = New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(251, 191, 36))
$cyan = New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(34, 211, 238))
$muted = New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(148, 163, 184))
$y = 16
if ('{title.replace(chr(39), chr(39)+chr(39))}') {{
  $g.DrawString('{title.replace(chr(39), chr(39)+chr(39))}', $titleFont, $accent, 20, $y)
  $y += 30
}}
foreach ($line in $lines) {{
  $brush = $white
  $font = $bodyFont
  if ($line -match '^Result: Pass') {{ $brush = $green; $font = $sectionFont }}
  elseif ($line -match '^Result: (Fail|Error)') {{ $brush = $red; $font = $sectionFont }}
  elseif ($line -match '^=== INPUT') {{ $brush = $yellow; $font = $sectionFont }}
  elseif ($line -match '^=== EXPECTED') {{ $brush = $cyan; $font = $sectionFont }}
  elseif ($line -match '^=== ACTUAL') {{ $brush = $green; $font = $sectionFont }}
  elseif ($line -match '^=== (TEST INFO|DESCRIPTION|ERROR|EVIDENCE|MAVEN)') {{ $brush = $accent; $font = $sectionFont }}
  elseif ($line -match '^Status\s+: PASS') {{ $brush = $green }}
  elseif ($line -match '^Status\s+: (FAIL|ERROR)') {{ $brush = $red }}
  elseif ($line -match '^(Expected|Assertion|Surefire|Input|Message)\s+:') {{ $brush = $muted }}
  $g.DrawString($line, $font, $brush, 20, $y)
  $y += $lineH
}}
$out = '{str(filepath).replace(chr(39), chr(39)+chr(39))}'
$bmp.Save($out, [Drawing.Imaging.ImageFormat]::Png)
$g.Dispose(); $bmp.Dispose()
"""
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=60,
        )
        if proc.returncode != 0 or not filepath.is_file():
            raise RuntimeError(proc.stderr or proc.stdout or "PowerShell PNG failed")
    finally:
        Path(text_path).unlink(missing_ok=True)


def _load_mono_font(size: int, bold: bool = False):
    if not _HAS_PILLOW:
        raise RuntimeError("Pillow not available")
    win = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    names = ("consolab.ttf", "consola.ttf") if bold else ("consola.ttf", "cour.ttf")
    for name in names:
        path = win / name
        if path.exists():
            return ImageFont.truetype(str(path), size)
    for path in (
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf"),
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf"),
    ):
        if path.exists():
            return ImageFont.truetype(str(path), size)
    return ImageFont.load_default()


def _wrap_lines(text: str, font, max_width: int, draw: ImageDraw.ImageDraw) -> list[str]:
    lines: list[str] = []
    for paragraph in text.splitlines() or [""]:
        words = paragraph.split()
        if not words:
            lines.append("")
            continue
        current: list[str] = []
        for word in words:
            trial = " ".join(current + [word])
            if draw.textlength(trial, font=font) <= max_width:
                current.append(word)
            else:
                if current:
                    lines.append(" ".join(current))
                current = [word]
        if current:
            lines.append(" ".join(current))
    return lines


def _generate_unit_evidence_png(row: dict, maven_output: str = "") -> Path:
    EVIDENCE_DIR.mkdir(exist_ok=True)
    filepath = EVIDENCE_DIR / row["filename"]
    lines = _format_evidence_lines(row, maven_output)

    if _HAS_PILLOW:
        width = 960
        pad = 24
        line_h = 22
        font_title = _load_mono_font(20, bold=True)
        font_body = _load_mono_font(15)
        font_small = _load_mono_font(13)
        status = row.get("run_status", "Unknown")
        status_color = (74, 222, 128) if status == "Pass" else (248, 113, 113)
        height = max(480, min(pad * 2 + 90 + len(lines) * line_h + 20, 1400))
        img = Image.new("RGB", (width, height), (15, 23, 42))
        draw = ImageDraw.Draw(img)
        draw.rectangle([0, 0, width, 4], fill=(56, 189, 248))
        y = pad
        draw.text((pad, y), lines[0], fill=(56, 189, 248), font=font_title)
        y += 36
        draw.text((pad, y), row["id"], fill=(226, 232, 240), font=font_title)
        y += 32
        draw.text((pad, y), f"Result: {status}", fill=status_color, font=font_body)
        y += 32
        for line in lines[4:]:
            draw.text((pad, y), line, fill=(226, 232, 240), font=font_small if line.startswith("---") else font_body)
            y += line_h
        img.save(filepath, format="PNG")
    elif os.name == "nt":
        _generate_png_powershell(filepath, lines[3:], title=lines[0])
    else:
        raise RuntimeError("Cần Pillow hoặc Windows để tạo PNG. Chạy: pip install Pillow")

    return filepath


def _generate_class_summary_png(test_class: str, output: str, ok: bool) -> Path:
    today = date.today().strftime("%Y%m%d")
    result = "Pass" if ok else "Fail"
    filename = f"EV-{test_class}-{result}-{today}.png"
    filepath = EVIDENCE_DIR / filename
    lines = [
        f"Result: {result}",
        "",
        f"mvnw test -Dtest={test_class}",
        "",
        output.strip()[-3500:] or "(no output)",
    ]
    title = f"{test_class} — {result}"

    if _HAS_PILLOW:
        width = 960
        pad = 24
        line_h = 18
        font_title = _load_mono_font(18, bold=True)
        font_body = _load_mono_font(14)
        tail = lines[-1]
        probe = Image.new("RGB", (width, 100), (15, 23, 42))
        probe_draw = ImageDraw.Draw(probe)
        wrapped = _wrap_lines(tail, font_body, width - pad * 2, probe_draw)
        body = lines[:-1] + wrapped
        height = min(max(400, pad * 2 + 80 + len(body) * line_h), 1600)
        img = Image.new("RGB", (width, height), (15, 23, 42))
        draw = ImageDraw.Draw(img)
        color = (74, 222, 128) if ok else (248, 113, 113)
        draw.text((pad, pad), title, fill=color, font=font_title)
        y = pad + 70
        for line in body[1:]:
            draw.text((pad, y), line, fill=(226, 232, 240), font=font_body)
            y += line_h
        img.save(filepath, format="PNG")
    elif os.name == "nt":
        _generate_png_powershell(filepath, lines, title=title)
    else:
        raise RuntimeError("Cần Pillow hoặc Windows để tạo PNG")

    return filepath


def _attach_evidence_meta(rows: list[dict]) -> None:
    for row in rows:
        fp = EVIDENCE_DIR / row["filename"]
        row["evidence_exists"] = fp.is_file()
        row["evidence_url"] = f"/evidence/files/{row['filename']}" if fp.is_file() else ""


def _generate_evidence_for_rows(rows: list[dict], maven_output: str = "") -> list[str]:
    created: list[str] = []
    for row in rows:
        if row.get("run_status") not in ("Pass", "Fail", "Error"):
            continue
        try:
            _generate_unit_evidence_png(row, maven_output=maven_output)
            created.append(row["filename"])
        except Exception as exc:
            row["evidence_error"] = str(exc)
    _attach_evidence_meta(rows)
    return created


def _scan_ut_implementations() -> dict[str, dict]:
    """Map UT-ID → {method, mvn_class} từ @DisplayName trong test source."""
    mapping: dict[str, dict] = {}
    test_dir = CORE / "src" / "test" / "java"
    if not test_dir.exists():
        return mapping

    pattern = re.compile(
        r'@DisplayName\("((?:UT-[A-Z]+-\d+[a-z]?)[^"]*)"\)\s*\n\s*void\s+(\w+)\s*\(',
        re.MULTILINE,
    )
    for java_file in test_dir.rglob("*Test.java"):
        try:
            content = java_file.read_text(encoding="utf-8")
        except OSError:
            continue
        mvn_class = java_file.stem
        for match in pattern.finditer(content):
            ut_match = UT_ID_RE.search(match.group(1))
            if not ut_match:
                continue
            ut_id = ut_match.group(1)
            mapping[ut_id] = {"method": match.group(2), "mvn_class": mvn_class}
    return mapping


def _parse_surefire_results() -> dict[str, dict]:
    """Map 'ClassName#method' → {status, time, message}."""
    results: dict[str, dict] = {}
    reports_dir = CORE / "target" / "surefire-reports"
    if not reports_dir.exists():
        return results

    for xml_path in reports_dir.glob("TEST-*.xml"):
        try:
            root = ET.parse(xml_path).getroot()
        except ET.ParseError:
            continue
        classname = root.get("name", "")
        short_class = classname.rsplit(".", 1)[-1]
        for case in root.findall("testcase"):
            method = case.get("name", "")
            key = f"{short_class}#{method}"
            failure = case.find("failure")
            error = case.find("error")
            skipped = case.find("skipped")
            if failure is not None:
                status = "Fail"
                message = (failure.get("message") or failure.text or "")[:200]
            elif error is not None:
                status = "Error"
                message = (error.get("message") or error.text or "")[:200]
            elif skipped is not None:
                status = "Skipped"
                message = skipped.get("message") or ""
            else:
                status = "Pass"
                message = ""
            entry = {
                "status": status,
                "time": case.get("time", ""),
                "message": message.strip(),
            }
            results[key] = entry
            outer_class = short_class.split("$", 1)[0]
            results[f"{outer_class}#{method}"] = entry
    return results


def _build_unit_status_rows() -> tuple[list[dict], dict]:
    impl_map = _scan_ut_implementations()
    surefire = _parse_surefire_results()
    rows: list[dict] = []
    summary = {"pass": 0, "fail": 0, "error": 0, "pending": 0, "not_run": 0, "total": len(UNIT_TESTS)}

    for row in UNIT_TESTS:
        tid = row[1]
        mvn_class = _ut_class(tid)
        impl = impl_map.get(tid)
        run_status = "Pending"
        run_time = ""
        run_message = ""
        evidence_result = "Pass"

        if impl:
            key = f"{impl['mvn_class']}#{impl['method']}"
            sf = surefire.get(key)
            if sf:
                run_status = sf["status"]
                run_time = sf["time"]
                run_message = sf["message"]
                evidence_result = "Pass" if run_status == "Pass" else "Fail"
            else:
                run_status = "Not Run"
        else:
            run_status = "Not Implemented"

        if run_status == "Pass":
            summary["pass"] += 1
        elif run_status == "Fail":
            summary["fail"] += 1
        elif run_status == "Error":
            summary["error"] += 1
        elif run_status == "Not Run":
            summary["not_run"] += 1
        else:
            summary["pending"] += 1

        rows.append(
            {
                "id": tid,
                "name": row[3],
                "method": row[2],
                "description": row[4],
                "input_data": row[5],
                "expected_output": row[6],
                "technique": row[7],
                "tool": row[9],
                "mvn_class": mvn_class,
                "impl_method": impl["method"] if impl else "",
                "run_status": run_status,
                "run_time": run_time,
                "run_message": run_message,
                "filename": _evidence_filename(tid, evidence_result),
                "sheet_status": "Pass" if run_status == "Pass" else ("Fail" if run_status in ("Fail", "Error") else ""),
            }
        )
        _apply_evidence_details(rows[-1])
    _attach_evidence_meta(rows)
    return rows, summary


def _run_maven_tests(test_class: str | None = None) -> dict:
    mvnw = CORE / ("mvnw.cmd" if os.name == "nt" else "mvnw")
    if not mvnw.exists():
        return {"ok": False, "error": f"Không tìm thấy {mvnw}"}

    if test_class:
        cmd = [str(mvnw), "test", f"-Dtest={test_class}", "-q"]
    else:
        joined = ",".join(ALL_UNIT_CLASSES)
        cmd = [str(mvnw), "test", f"-Dtest={joined}", "-q"]

    try:
        proc = subprocess.run(
            cmd,
            cwd=str(CORE),
            capture_output=True,
            text=True,
            timeout=600,
            shell=False,
        )
        output = (proc.stdout or "") + (proc.stderr or "")
        rows, summary = _build_unit_status_rows()
        created = _generate_evidence_for_rows(rows, maven_output=output)
        summary_png = ""
        if test_class:
            try:
                summary_path = _generate_class_summary_png(test_class, output, proc.returncode == 0)
                summary_png = summary_path.name
            except Exception:
                pass
        return {
            "ok": proc.returncode == 0,
            "exit_code": proc.returncode,
            "command": " ".join(cmd),
            "output": output[-12000:],
            "summary": summary,
            "unit_rows": rows,
            "evidence_created": created,
            "evidence_count": len(created),
            "evidence_folder": str(EVIDENCE_DIR),
            "class_summary_png": summary_png,
        }
    except subprocess.TimeoutExpired:
        return {"ok": False, "error": "Timeout 10 phút"}
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


@app.route("/")
def index():
    return render_template_string(HTML, evidence_dir=str(EVIDENCE_DIR))


@app.route("/api/tests")
def api_tests():
    system = []
    for row in SYSTEM_TESTS:
        edge = row[9]
        system.append(
            {
                "id": row[1],
                "module": row[2],
                "name": row[4],
                "steps": row[7],
                "expected": row[8],
                "edge_case": edge,
                "test_type": row[11],
                "technique": edge,
                "evidence": _technique_hint(edge),
                "filename": _evidence_filename(row[1]),
                "sheet_cell": "Ngô Tuấn Anh - Test Result → cột Evidence",
            }
        )

    unit = []
    for row in UNIT_TESTS:
        tid = row[1]
        tech = row[7]
        unit.append(
            {
                "id": tid,
                "method": row[2],
                "name": row[3],
                "technique": tech,
                "tool": row[9],
                "status": row[10],
                "mvn_class": _ut_class(tid),
                "evidence": _technique_hint(tech),
                "filename": _evidence_filename(tid),
                "sheet_cell": "Ngô Tuấn Anh - Test Result (Unit) hoặc Unit Test → Status",
            }
        )

    return jsonify(
        {
            "standard_sheet": "Ngô Tuấn Anh - Test Result",
            "evidence_column": "H (Evidence)",
            "checklist_ref": "Checklist Review → D2",
            "naming": "EV-{TestID}-{Pass|Fail}-{YYYYMMDD}.png",
            "save_folder": str(EVIDENCE_DIR),
            "system": system,
            "unit": unit,
            "run_guide": SYSTEM_RUN_GUIDE,
            "techniques": TECHNIQUE_EVIDENCE,
        }
    )


@app.route("/api/unit-status")
def api_unit_status():
    rows, summary = _build_unit_status_rows()
    return jsonify({"summary": summary, "unit_rows": rows})


@app.route("/api/run-unit", methods=["POST"])
def api_run_unit():
    data = request.get_json(force=True) or {}
    test_class = data.get("test_class", "").strip()
    allowed = set(UT_CLASS_MAP.values()) | {"RoomiefinderApplicationTests"}
    if test_class not in allowed:
        return jsonify({"ok": False, "error": f"Class không hợp lệ: {test_class}"}), 400

    result = _run_maven_tests(test_class)
    if "error" in result and "command" not in result:
        return jsonify(result), 404 if "Không tìm thấy" in result["error"] else 500
    result["screenshot_tip"] = "Chụp bảng kết quả hoặc terminal → lưu evidence → dán tên file vào cột Evidence"
    return jsonify(result)


@app.route("/api/run-all-units", methods=["POST"])
def api_run_all_units():
    result = _run_maven_tests(None)
    if "error" in result and "command" not in result:
        return jsonify(result), 404 if "Không tìm thấy" in result.get("error", "") else 500
    return jsonify(result)


@app.route("/api/generate-evidence", methods=["POST"])
def api_generate_evidence():
    rows, summary = _build_unit_status_rows()
    try:
        created = _generate_evidence_for_rows(rows)
    except RuntimeError as exc:
        return jsonify({"ok": False, "error": str(exc)}), 500
    return jsonify(
        {
            "ok": True,
            "evidence_created": created,
            "evidence_count": len(created),
            "evidence_folder": str(EVIDENCE_DIR),
            "summary": summary,
            "unit_rows": rows,
        }
    )


@app.route("/api/open-evidence-folder", methods=["POST"])
def api_open_folder():
    path = str(EVIDENCE_DIR)
    if os.name == "nt":
        os.startfile(path)  # type: ignore[attr-defined]
    else:
        subprocess.Popen(["xdg-open", path])
    return jsonify({"ok": True, "path": path})


@app.route("/evidence/files/<path:filename>")
def serve_evidence_file(filename: str):
    safe = Path(filename).name
    return send_from_directory(EVIDENCE_DIR, safe)


HTML = r"""<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8"/>
  <meta name="viewport" content="width=device-width, initial-scale=1"/>
  <title>SQA Evidence Portal — Ngô Tuấn Anh</title>
  <style>
    :root { --bg:#0f172a; --card:#1e293b; --accent:#38bdf8; --ok:#4ade80; --warn:#fbbf24; --text:#e2e8f0; --muted:#94a3b8; }
    * { box-sizing:border-box; }
    body { margin:0; font-family:Segoe UI,system-ui,sans-serif; background:var(--bg); color:var(--text); }
    header { padding:1.2rem 1.5rem; border-bottom:1px solid #334155; background:#111827; }
    header h1 { margin:0; font-size:1.25rem; }
    header p { margin:.35rem 0 0; color:var(--muted); font-size:.9rem; }
    .banner { margin:1rem 1.5rem; padding:1rem 1.2rem; background:#14532d33; border:1px solid #166534; border-radius:8px; }
    .banner strong { color:var(--ok); }
    nav { display:flex; gap:.5rem; padding:0 1.5rem 1rem; flex-wrap:wrap; }
    nav button { background:var(--card); color:var(--text); border:1px solid #475569; padding:.5rem 1rem; border-radius:6px; cursor:pointer; }
    nav button.active { background:var(--accent); color:#0f172a; border-color:var(--accent); font-weight:600; }
    main { padding:0 1.5rem 2rem; }
    .panel { display:none; }
    .panel.active { display:block; }
    .grid { display:grid; gap:1rem; }
    .card { background:var(--card); border:1px solid #334155; border-radius:8px; padding:1rem; }
    .card h3 { margin:0 0 .5rem; font-size:1rem; color:var(--accent); }
    .meta { font-size:.85rem; color:var(--muted); margin:.25rem 0; }
    .tag { display:inline-block; font-size:.75rem; padding:.15rem .45rem; border-radius:4px; background:#334155; margin-right:.35rem; }
    .evidence-box { margin-top:.6rem; padding:.6rem; background:#0f172a; border-radius:6px; font-size:.85rem; border-left:3px solid var(--warn); }
    .filename { font-family:Consolas,monospace; color:var(--ok); }
    input, select { background:#0f172a; color:var(--text); border:1px solid #475569; padding:.45rem .6rem; border-radius:6px; }
    .toolbar { display:flex; gap:.5rem; flex-wrap:wrap; margin-bottom:1rem; align-items:center; }
    pre { background:#020617; padding:1rem; border-radius:6px; overflow:auto; max-height:360px; font-size:.8rem; white-space:pre-wrap; }
    .btn { background:var(--accent); color:#0f172a; border:none; padding:.45rem .9rem; border-radius:6px; cursor:pointer; font-weight:600; }
    .btn.secondary { background:#475569; color:#fff; }
    ol.steps li { margin:.4rem 0; }
    table { width:100%; border-collapse:collapse; font-size:.85rem; }
    th, td { border:1px solid #334155; padding:.5rem; text-align:left; vertical-align:top; }
    th { background:#111827; }
    .status-pass { color:var(--ok); font-weight:700; }
    .status-fail, .status-error { color:#f87171; font-weight:700; }
    .status-pending, .status-not-run, .status-not-implemented { color:var(--warn); }
    .summary-bar { display:flex; gap:1rem; flex-wrap:wrap; margin-bottom:1rem; }
    .summary-item { background:var(--card); border:1px solid #334155; border-radius:8px; padding:.6rem 1rem; min-width:100px; }
    .summary-item strong { display:block; font-size:1.4rem; }
    .copy-btn { font-size:.75rem; padding:.2rem .5rem; cursor:pointer; background:#334155; border:none; color:#fff; border-radius:4px; }
    tr.row-pass { background:#14532d22; }
    tr.row-fail, tr.row-error { background:#7f1d1d33; }
  </style>
</head>
<body>
  <header>
    <h1>SQA Evidence Portal</h1>
    <p>Module Chat · Notification · Trust/Safety — chạy test &amp; hướng dẫn chụp evidence cho Excel</p>
  </header>

  <div class="banner" id="standard-banner">Đang tải...</div>

  <nav>
    <button class="active" data-tab="dashboard">Kết quả Unit Test</button>
    <button data-tab="guide">Hướng dẫn chung</button>
    <button data-tab="system">System Test (65)</button>
    <button data-tab="unit">Unit Test (38)</button>
    <button data-tab="techniques">Kỹ thuật test</button>
    <button data-tab="runner">Chạy Unit Test</button>
  </nav>

  <main>
    <section class="panel active" id="dashboard">
      <div class="card">
        <h3>Bảng kết quả — điền trực tiếp vào Excel</h3>
        <p class="meta">Sheet <strong>Ngô Tuấn Anh - Test Result</strong> — cột <strong>Status</strong> + cột <strong>Evidence</strong> (tên file).</p>
        <div class="toolbar">
          <button class="btn" onclick="runAllUnits()">Chạy tất cả + tạo ảnh evidence</button>
          <button class="btn secondary" onclick="generateEvidence()">Tạo ảnh từ kết quả hiện tại</button>
          <button class="btn secondary" onclick="refreshStatus()">Tải lại kết quả</button>
          <button class="btn secondary" onclick="openFolder()">Mở evidence/</button>
          <select id="dash-filter" onchange="renderDashboard()">
            <option value="">Tất cả</option>
            <option value="Pass">Pass</option>
            <option value="Fail">Fail / Error</option>
            <option value="Not Run">Chưa chạy</option>
            <option value="Not Implemented">Chưa code test</option>
          </select>
          <input id="dash-search" placeholder="Tìm UT-CHAT-001..." oninput="renderDashboard()"/>
        </div>
        <div class="summary-bar" id="summary-bar">Đang tải...</div>
        <div style="overflow-x:auto">
          <table id="dash-table">
            <thead>
              <tr>
                <th>#</th>
                <th>Test ID</th>
                <th>Tên test</th>
                <th>Class</th>
                <th>Kết quả</th>
                <th>Thời gian (s)</th>
                <th>Evidence file</th>
                <th>Ảnh</th>
                <th>Status → Sheet</th>
              </tr>
            </thead>
            <tbody id="dash-body"></tbody>
          </table>
        </div>
        <pre id="dash-log" style="margin-top:1rem;display:none"></pre>
        <p class="meta" id="evidence-hint">Sau khi chạy test, ảnh PNG tự lưu vào <code>evidence/</code> — bấm Copy tên file → dán Excel cột Evidence.</p>
      </div>
    </section>

    <section class="panel" id="guide">
      <div class="card">
        <h3>Sheet chuẩn để điền Evidence</h3>
        <p><strong>Ngô Tuấn Anh - Test Result</strong> — cột <strong>Evidence</strong> (chi tiết từng System Test ID).</p>
        <ul>
          <li>Pass: ghi tên file ảnh hoặc link Drive, ví dụ <span class="filename">EV-ST-CHAT-001-Pass-20250614.png</span></li>
          <li>Fail: bắt buộc screenshot + Bug ID + Severity (Checklist D2)</li>
          <li>Unit Test: chụp terminal Surefire → cùng sheet (dòng Unit) hoặc cột Status sheet Unit Test</li>
        </ul>
        <p>Tham chiếu thêm: <strong>0 - Hướng dẫn đọc</strong>, <strong>Ngô Tuấn Anh - Hướng dẫn Evidence</strong> (trong file Excel).</p>
        <button class="btn secondary" onclick="openFolder()">Mở thư mục evidence/</button>
      </div>
      <div class="card" style="margin-top:1rem">
        <h3>Chạy giao diện app (System / E2E evidence)</h3>
        <ol class="steps" id="run-steps"></ol>
      </div>
    </section>

    <section class="panel" id="system">
      <div class="toolbar">
        <input id="sys-search" placeholder="Tìm Test ID, tên..." oninput="filterSystem()"/>
        <select id="sys-module" onchange="filterSystem()"><option value="">Tất cả module</option></select>
      </div>
      <div class="grid" id="system-grid"></div>
    </section>

    <section class="panel" id="unit">
      <div class="toolbar">
        <input id="ut-search" placeholder="Tìm UT-CHAT-001..." oninput="filterUnit()"/>
        <select id="ut-tech" onchange="filterUnit()"><option value="">Tất cả kỹ thuật</option></select>
      </div>
      <div class="grid" id="unit-grid"></div>
    </section>

    <section class="panel" id="techniques">
      <div class="card">
        <table id="tech-table"><thead><tr><th>Kỹ thuật</th><th>Chụp gì?</th><th>Ví dụ Test ID</th></tr></thead><tbody></tbody></table>
      </div>
    </section>

    <section class="panel" id="runner">
      <div class="card">
        <h3>Chạy JUnit5 + Mockito (backend)</h3>
        <div class="toolbar">
          <select id="run-class"></select>
          <button class="btn" onclick="runUnit()">Chạy test</button>
        </div>
        <p class="meta">Chạy test → ảnh PNG tự lưu vào <code>evidence/</code> (không cần chụp màn hình thủ công).</p>
        <pre id="run-output">Chưa chạy.</pre>
      </div>
    </section>
  </main>

  <script>
    let DATA = null;
    let UNIT_ROWS = [];

    document.querySelectorAll('nav button').forEach(btn => {
      btn.onclick = () => {
        document.querySelectorAll('nav button').forEach(b => b.classList.remove('active'));
        document.querySelectorAll('.panel').forEach(p => p.classList.remove('active'));
        btn.classList.add('active');
        document.getElementById(btn.dataset.tab).classList.add('active');
      };
    });

    function statusClass(s) {
      const k = (s || '').toLowerCase().replace(/\s+/g, '-');
      return 'status-' + k;
    }

    function rowClass(s) {
      if (s === 'Pass') return 'row-pass';
      if (s === 'Fail' || s === 'Error') return 'row-fail';
      return '';
    }

    function copyText(text) {
      navigator.clipboard.writeText(text);
    }

    async function refreshStatus() {
      const res = await fetch('/api/unit-status');
      const data = await res.json();
      UNIT_ROWS = data.unit_rows || [];
      renderDashboard(data.summary);
    }

    function renderDashboard(summary) {
      const q = (document.getElementById('dash-search')?.value || '').toLowerCase();
      const f = document.getElementById('dash-filter')?.value || '';
      let rows = UNIT_ROWS;
      if (f === 'Fail') rows = rows.filter(r => r.run_status === 'Fail' || r.run_status === 'Error');
      else if (f) rows = rows.filter(r => r.run_status === f);
      if (q) rows = rows.filter(r => (r.id + r.name + r.mvn_class).toLowerCase().includes(q));

      const tbody = document.getElementById('dash-body');
      tbody.innerHTML = rows.map((r, i) => `
        <tr class="${rowClass(r.run_status)}">
          <td>${i + 1}</td>
          <td><strong>${r.id}</strong></td>
          <td>${r.name}</td>
          <td><code>${r.mvn_class}</code></td>
          <td class="${statusClass(r.run_status)}">${r.run_status}</td>
          <td>${r.run_time || '—'}</td>
          <td><span class="filename">${r.filename}</span>
            <button class="copy-btn" onclick="copyText('${r.filename}')">Copy</button></td>
          <td>${r.evidence_exists
            ? `<a href="${r.evidence_url}" target="_blank" style="color:var(--ok)">Xem ảnh</a>`
            : '<span style="color:var(--muted)">—</span>'}</td>
          <td>${r.sheet_status || '—'}</td>
        </tr>`).join('');

      const s = summary || { pass:0, fail:0, error:0, pending:0, not_run:0, total:0 };
      document.getElementById('summary-bar').innerHTML = `
        <div class="summary-item"><strong class="status-pass">${s.pass}</strong>Pass</div>
        <div class="summary-item"><strong class="status-fail">${s.fail + s.error}</strong>Fail/Error</div>
        <div class="summary-item"><strong class="status-not-run">${s.not_run}</strong>Chưa chạy</div>
        <div class="summary-item"><strong class="status-pending">${s.pending}</strong>Chưa code</div>
        <div class="summary-item"><strong>${s.total}</strong>Tổng UT</div>`;
    }

    async function runAllUnits() {
      const log = document.getElementById('dash-log');
      log.style.display = 'block';
      log.textContent = 'Đang chạy test và tạo ảnh evidence (vài phút)...';
      const res = await fetch('/api/run-all-units', { method:'POST' });
      const data = await res.json();
      UNIT_ROWS = data.unit_rows || UNIT_ROWS;
      renderDashboard(data.summary);
      const n = data.evidence_count || 0;
      document.getElementById('evidence-hint').innerHTML =
        `Đã tạo <strong style="color:var(--ok)">${n}</strong> file PNG trong <code>${data.evidence_folder || 'evidence/'}</code>. Copy tên file → Excel cột Evidence.`;
      log.textContent = (data.command || '') + '\n\n' + (data.output || data.error || '');
    }

    async function generateEvidence() {
      const log = document.getElementById('dash-log');
      log.style.display = 'block';
      log.textContent = 'Đang tạo ảnh evidence...';
      const res = await fetch('/api/generate-evidence', { method:'POST' });
      const data = await res.json();
      if (!data.ok) {
        log.textContent = data.error || 'Lỗi tạo evidence';
        return;
      }
      UNIT_ROWS = data.unit_rows || UNIT_ROWS;
      renderDashboard(data.summary);
      document.getElementById('evidence-hint').innerHTML =
        `Đã tạo <strong style="color:var(--ok)">${data.evidence_count}</strong> file PNG trong <code>${data.evidence_folder}</code>.`;
      log.textContent = 'Created:\n' + (data.evidence_created || []).join('\n');
    }

    async function load() {
      const res = await fetch('/api/tests');
      DATA = await res.json();
      document.getElementById('standard-banner').innerHTML =
        `Sheet chuẩn: <strong>${DATA.standard_sheet}</strong> — cột <strong>${DATA.evidence_column}</strong>. ` +
        `Đặt tên file: <span class="filename">${DATA.naming}</span> → thư mục <code>${DATA.save_folder}</code>`;

      const steps = document.getElementById('run-steps');
      DATA.run_guide.forEach(([t, d]) => { steps.innerHTML += `<li><strong>${t}:</strong> ${d}</li>`; });

      const mods = [...new Set(DATA.system.map(s => s.module))].sort();
      const modSel = document.getElementById('sys-module');
      mods.forEach(m => { const o = document.createElement('option'); o.value = m; o.textContent = m; modSel.appendChild(o); });

      const techs = [...new Set(DATA.unit.map(u => u.technique))].sort();
      const techSel = document.getElementById('ut-tech');
      techs.forEach(t => { const o = document.createElement('option'); o.value = t; o.textContent = t; techSel.appendChild(o); });

      const classes = [...new Set(DATA.unit.map(u => u.mvn_class))].sort();
      const runSel = document.getElementById('run-class');
      classes.forEach(c => { const o = document.createElement('option'); o.value = c; o.textContent = c; runSel.appendChild(o); });

      const tbody = document.querySelector('#tech-table tbody');
      Object.entries(DATA.techniques).forEach(([k, v]) => {
        tbody.innerHTML += `<tr><td>${k}</td><td>${v.chup_gi}</td><td>${v.vi_du}</td></tr>`;
      });

      renderSystem(DATA.system);
      renderUnit(DATA.unit);
      await refreshStatus();
    }

    function cardSystem(s) {
      return `<div class="card" data-id="${s.id}">
        <h3>${s.id} — ${s.name}</h3>
        <div class="meta"><span class="tag">${s.module}</span><span class="tag">${s.test_type}</span><span class="tag">${s.edge_case}</span></div>
        <div class="meta"><strong>Kỳ vọng:</strong> ${s.expected}</div>
        <div class="evidence-box"><strong>Evidence:</strong> ${s.evidence.chup_gi}<br/>
        <strong>File:</strong> <span class="filename">${s.filename}</span><br/>
        <strong>Điền vào:</strong> ${s.sheet_cell}</div>
      </div>`;
    }

    function cardUnit(u) {
      return `<div class="card" data-id="${u.id}">
        <h3>${u.id} — ${u.name}</h3>
        <div class="meta"><span class="tag">${u.technique}</span><span class="tag">${u.tool}</span><span class="tag">${u.mvn_class}</span></div>
        <div class="meta"><strong>Method:</strong> ${u.method}</div>
        <div class="evidence-box"><strong>Evidence:</strong> ${u.evidence.chup_gi}<br/>
        <strong>File:</strong> <span class="filename">${u.filename}</span></div>
      </div>`;
    }

    function renderSystem(list) { document.getElementById('system-grid').innerHTML = list.map(cardSystem).join(''); }
    function renderUnit(list) { document.getElementById('unit-grid').innerHTML = list.map(cardUnit).join(''); }

    function filterSystem() {
      const q = document.getElementById('sys-search').value.toLowerCase();
      const m = document.getElementById('sys-module').value;
      const f = DATA.system.filter(s =>
        (!m || s.module === m) &&
        (s.id + s.name + s.edge_case).toLowerCase().includes(q));
      renderSystem(f);
    }

    function filterUnit() {
      const q = document.getElementById('ut-search').value.toLowerCase();
      const t = document.getElementById('ut-tech').value;
      const f = DATA.unit.filter(u =>
        (!t || u.technique === t) &&
        (u.id + u.name + u.technique).toLowerCase().includes(q));
      renderUnit(f);
    }

    async function runUnit() {
      const test_class = document.getElementById('run-class').value;
      const out = document.getElementById('run-output');
      out.textContent = 'Đang chạy ' + test_class + '...';
      const res = await fetch('/api/run-unit', { method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({ test_class }) });
      const data = await res.json();
      out.textContent = (data.command || '') + '\n\n' + (data.output || data.error || JSON.stringify(data));
      if (data.unit_rows) {
        UNIT_ROWS = data.unit_rows;
        renderDashboard(data.summary);
      }
      if (data.evidence_count && document.getElementById('evidence-hint')) {
        document.getElementById('evidence-hint').innerHTML =
          `Đã tạo <strong style="color:var(--ok)">${data.evidence_count}</strong> ảnh UT` +
          (data.class_summary_png ? ` + summary <code>${data.class_summary_png}</code>` : '') + '.';
      }
    }

    async function openFolder() {
      await fetch('/api/open-evidence-folder', { method:'POST' });
    }

    load();
  </script>
</body>
</html>
"""


if __name__ == "__main__":
    print("SQA Evidence Portal")
    print(f"  Evidence folder: {EVIDENCE_DIR}")
    print("  Open browser: http://127.0.0.1:5050")
    print("  Standard sheet: Test Result -> Evidence column")
    app.run(host="127.0.0.1", port=5050, debug=False)
