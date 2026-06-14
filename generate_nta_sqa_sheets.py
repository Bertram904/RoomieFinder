# -*- coding: utf-8 -*-
"""Generate expanded SQA sheets - Ngô Tuấn Anh module."""

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUTPUT = r"D:\Project_Apply\SQA\Ngô Tuấn Anh - Chat Notification TrustSafety.xlsx"
LISTS_SHEET = "Danh mục chọn"

# Named list columns on hidden sheet (row 1 = header, row 2+ = options)
LIST_COLUMNS = {
    "A": {
        "header": "Người (Reviewer/Tester)",
        "values": [
            "Ngô Tuấn Anh",
            "Bùi Thế Vĩnh Nguyên",
            "Đặng Quân Bảo",
            "Phạm Trung Kiên",
            "Nhóm 10",
            "GVHD",
        ],
    },
    "B": {"header": "Y/N/N/A", "values": ["Y", "N", "N/A"]},
    "C": {
        "header": "Kết quả test",
        "values": ["Pass", "Fail", "Blocked", "N/A", "Not Run"],
    },
    "D": {"header": "Ưu tiên", "values": ["Critical", "High", "Medium", "Low"]},
    "E": {"header": "Severity bug", "values": ["Critical", "Major", "Minor", "N/A"]},
    "F": {
        "header": "Checklist OK/Need Fix",
        "values": ["OK", "Need Fix", "Pending", "N/A"],
    },
    "G": {
        "header": "Module",
        "values": [
            "Chat",
            "Notification",
            "Verification",
            "Report",
            "Review",
            "Trust Score",
            "E2E",
            "Security",
        ],
    },
    "H": {
        "header": "Loại test",
        "values": [
            "Functional",
            "Integration",
            "Security",
            "Negative",
            "Boundary",
            "E2E",
            "Performance",
            "Reliability",
            "Stress",
        ],
    },
    "I": {
        "header": "Loại edge case",
        "values": [
            "Empty data",
            "Happy path",
            "Security",
            "Authorization",
            "Authentication",
            "Validation",
            "Duplicate",
            "Boundary",
            "Idempotent",
            "Integration",
            "E2E",
            "Pagination",
            "Read receipt",
            "Business rule",
            "Realtime",
            "Concurrency",
            "Resilience",
            "Sorting",
            "Data accuracy",
            "State machine",
            "Negative",
            "Functional",
            "UI parsing",
            "Dedup logic",
            "Offline push",
            "Merge logic",
            "Invalid input",
            "Invalid target",
            "Invalid action",
        ],
    },
    "J": {
        "header": "Kỹ thuật UT",
        "values": [
            "Equivalence",
            "Boundary",
            "Decision",
            "Negative",
            "Security",
            "Integration",
            "Functional",
            "Performance",
            "Parsing",
            "Mockito verify",
        ],
    },
    "K": {"header": "Tool UT", "values": ["JUnit5", "Mockito", "Mockito verify"]},
    "L": {"header": "Status UT", "values": ["Pending", "Pass", "Fail", "Blocked", "N/A"]},
    "M": {"header": "Priority Req", "values": ["Must", "Should", "Could"]},
    "N": {
        "header": "Trạng thái implement",
        "values": ["Done", "In Progress", "Pending test", "Not Started"],
    },
    "O": {
        "header": "Môi trường",
        "values": ["Local", "Staging", "Production", "Local/Staging"],
    },
    "P": {"header": "Mức độ review", "values": ["Critical", "Major", "Minor", "N/A"]},
    "Q": {"header": "Nhóm review", "values": ["Security", "Business", "Performance", "Error handling", "Realtime", "Frontend", "Testing", "Code quality"]},
    "R": {"header": "Actor UC", "values": ["User login", "Member", "Owner", "Admin", "Mobile user", "Any user", "User"]},
}

LIST_RANGES = {}  # filled by create_lists_sheet: key -> "'Danh mục chọn'!$X$2:$X$n"

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
SECTION_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="AAAAAA")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_header_row(ws, row, cols):
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def style_data_rows(ws, start_row, end_row, cols):
    for r in range(start_row, end_row + 1):
        for c in range(1, cols + 1):
            cell = ws.cell(row=r, column=c)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = BORDER


def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_table(ws, headers, rows, start_row=1):
    for c, h in enumerate(headers, 1):
        ws.cell(row=start_row, column=c, value=h)
    style_header_row(ws, start_row, len(headers))
    for ri, row in enumerate(rows, start_row + 1):
        for ci, val in enumerate(row, 1):
            ws.cell(row=ri, column=ci, value=val)
    style_data_rows(ws, start_row + 1, start_row + len(rows), len(headers))
    return start_row + len(rows)


def title_row(ws, text, merge_to="M1"):
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=12)
    ws.merge_cells(f"A1:{merge_to}")


def create_lists_sheet(wb):
    """Hidden sheet chứa danh sách dropdown — click ô để chọn, không gõ tay."""
    ws = wb.create_sheet(LISTS_SHEET)
    for col, spec in LIST_COLUMNS.items():
        ws[f"{col}1"] = spec["header"]
        ws[f"{col}1"].font = Font(bold=True)
        for i, val in enumerate(spec["values"], start=2):
            ws[f"{col}{i}"] = val
        last = len(spec["values"]) + 1
        LIST_RANGES[col] = f"'{LISTS_SHEET}'!${col}$2:${col}${last}"
    ws.sheet_state = "hidden"


def add_dropdown(ws, col_letter, start_row, end_row, list_col, allow_blank=True):
    """Gắn dropdown cho cột, tham chiếu sheet Danh mục chọn."""
    if list_col not in LIST_RANGES:
        return
    dv = DataValidation(
        type="list",
        formula1=f"={LIST_RANGES[list_col]}",
        allow_blank=allow_blank,
        showDropDown=False,  # False = hiện mũi tên dropdown trên Excel
    )
    dv.error = "Chọn giá trị từ danh sách — không gõ tay."
    dv.errorTitle = "Giá trị không hợp lệ"
    dv.prompt = "Click mũi tên ▼ để chọn"
    dv.promptTitle = "Chọn từ danh sách"
    cell_range = f"{col_letter}{start_row}:{col_letter}{end_row}"
    dv.add(cell_range)
    ws.add_data_validation(dv)


def add_dropdown_rows(ws, col_letter, rows, list_col, allow_blank=True):
    """Gắn dropdown chỉ cho các dòng cụ thể (bỏ qua header section)."""
    if not rows:
        return
    for r in rows:
        add_dropdown(ws, col_letter, r, r, list_col, allow_blank)


# ---------------------------------------------------------------------------
# SYSTEM TEST DATA - 52 cases covering edge cases
# Columns: STT, ID, Module, UC, Ten de hieu, Giai thich tai sao test,
#          Tien dieu kien, Buoc thuc hien, Ket qua mong doi, Loai edge case,
#          Uu tien, Loai test, Nguoi test, Ket qua
# ---------------------------------------------------------------------------
SYSTEM_TESTS = [
    ["1", "ST-CHAT-001", "Chat", "UC-CHAT-01",
     "User mới chưa có phòng chat nào",
     "Kiểm tra UI/API không crash khi danh sách rỗng — trường hợp user chưa accept request nào.",
     "User A đăng nhập, chưa có request ACCEPTED",
     "1. Mở tab Chats\n2. Gọi GET /api/v1/chatrooms",
     "Trả về [] hoặc empty state trên app; HTTP 200; không lỗi JS",
     "Empty data", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["2", "ST-CHAT-002", "Chat", "UC-CHAT-01",
     "Danh sách chat sắp xếp theo tin mới nhất",
     "User có nhiều room — phải thấy room vừa nhắn ở trên cùng.",
     "User có Room X (tin 2h trước) và Room Y (tin vừa xong)",
     "1. GET /chatrooms\n2. So sánh thứ tự",
     "Room Y đứng trước Room X (lastMessageAt DESC)",
     "Sorting", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["3", "ST-CHAT-003", "Chat", "UC-CHAT-01",
     "Badge unread đúng trên từng room",
     "Mỗi room hiển thị số tin chưa đọc riêng — tránh cộng nhầm.",
     "Room A: 3 unread; Room B: 0 unread",
     "1. GET /chatrooms\n2. Kiểm tra unreadCount từng item",
     "Room A unreadCount=3; Room B unreadCount=0",
     "Data accuracy", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["4", "ST-CHAT-004", "Chat", "UC-CHAT-02",
     "Xem chi tiết room khi là thành viên hợp lệ",
     "Luồng chính: member mở room thấy đủ owner, members, postTitle.",
     "User B là member accepted của room 1",
     "1. GET /chatrooms/1",
     "200 OK; có ownerId, members[], postTitle, status",
     "Happy path", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["5", "ST-CHAT-005", "Chat", "UC-CHAT-02",
     "User KHÔNG thuộc room cố xem chi tiết",
     "Bảo mật: người lạ không được xem nội dung phòng chat.",
     "User C chưa từng join room 1",
     "1. C gọi GET /chatrooms/1",
     "HTTP 403 + NOT_CHATROOM_MEMBER (hoặc 404 nếu không tìm thấy membership)",
     "Security / Authorization", "Critical", "Security", "Ngô Tuấn Anh", ""],

    ["6", "ST-CHAT-006", "Chat", "UC-CHAT-02",
     "Room ID không tồn tại",
     "Tránh lộ thông tin: ID sai phải báo not found, không 500.",
     "roomId = 999999",
     "1. GET /chatrooms/999999",
     "HTTP 404 CHATROOM_NOT_FOUND",
     "Invalid input", "High", "Negative", "Ngô Tuấn Anh", ""],

    ["7", "ST-CHAT-007", "Chat", "UC-CHAT-03",
     "Load tin nhắn trang đầu (không cursor)",
     "Phân trang cursor: lần đầu mở room load 20 tin mới nhất.",
     "Room có >= 25 tin nhắn",
     "1. GET /chatrooms/{id}/messages?size=20",
     "Trả 20 tin; hasNext=true; nextCursor = id tin cuối trong page",
     "Pagination", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["8", "ST-CHAT-008", "Chat", "UC-CHAT-03",
     "Load trang tiếp theo bằng cursor",
     "Kiểm tra scroll/load-more không trùng hoặc thiếu tin.",
     "Đã có nextCursor từ ST-CHAT-007",
     "1. GET /messages?cursor={nextCursor}&size=20",
     "Tin mới hơn cursor; không trùng page 1; hasNext đúng",
     "Pagination", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["9", "ST-CHAT-009", "Chat", "UC-CHAT-03",
     "Tự động đánh dấu SEEN khi mở lịch sử tin",
     "Khi B mở room, tin của A phải chuyển SENT → SEEN (read receipt).",
     "A gửi 2 tin SENT; B chưa mở room",
     "1. B GET /messages\n2. A quan sát WS/status tin",
     "Tin A chuyển status=SEEN; seenBy có user B; A nhận event realtime",
     "Read receipt", "Critical", "Integration", "Ngô Tuấn Anh", ""],

    ["10", "ST-CHAT-010", "Chat", "UC-CHAT-03",
     "Người gửi KHÔNG tự mark seen tin của mình",
     "Logic: sender không được tính là đã đọc tin chính mình.",
     "A gửi tin; A tự GET /messages",
     "1. A load messages room có tin của A",
     "Tin của A vẫn SENT; seenBy không thêm A",
     "Business rule", "Medium", "Functional", "Ngô Tuấn Anh", ""],

    ["11", "ST-CHAT-011", "Chat", "UC-CHAT-04",
     "Gửi tin text qua WebSocket — happy path",
     "Luồng chính realtime: A gửi, B nhận < 2 giây.",
     "A, B cùng room; WS connected",
     "1. A publish /app/chat.send {chatRoomId, content:'Hi'}\n2. B quan sát UI",
     "B thấy tin ngay; DB có 1 message type=TEXT, status=SENT",
     "Happy path / Realtime", "Critical", "Integration", "Ngô Tuấn Anh", ""],

    ["12", "ST-CHAT-012", "Chat", "UC-CHAT-04",
     "Gửi tin nội dung rỗng hoặc chỉ khoảng trắng",
     "Validation: không cho gửi tin rỗng — tránh spam/lỗi DB.",
     "User là member",
     "1. WS send content='' hoặc '   '",
     "Lỗi MESSAGE_CONTENT_REQUIRED; không lưu DB",
     "Validation", "High", "Negative", "Ngô Tuấn Anh", ""],

    ["13", "ST-CHAT-013", "Chat", "UC-CHAT-04",
     "Gửi tin khi đã bị kick khỏi room",
     "Sau kick, member mất quyền — phải chặn gửi tin.",
     "B bị A kick khỏi room",
     "1. B cố WS send hoặc REST (nếu có)",
     "403 NOT_CHATROOM_MEMBER",
     "Authorization after state change", "Critical", "Security", "Ngô Tuấn Anh", ""],

    ["14", "ST-CHAT-014", "Chat", "UC-CHAT-04",
     "Gửi tin khi chưa đăng nhập / token hết hạn",
     "WS phải từ chối user không xác thực.",
     "Không token hoặc token expired",
     "1. Connect WS không Authorization\n2. Hoặc send sau khi token hết hạn",
     "UNAUTHENTICATED / connection rejected",
     "Authentication", "Critical", "Security", "Ngô Tuấn Anh", ""],

    ["15", "ST-CHAT-015", "Chat", "UC-CHAT-04",
     "Gửi tin dài (boundary ~1000+ ký tự)",
     "Kiểm tra giới hạn độ dài — UI không vỡ, BE lưu đúng.",
     "Member hợp lệ",
     "1. Gửi tin 500, 2000 ký tự (theo limit DB/API)",
     "Tin lưu đúng hoặc 400 nếu vượt max; UI wrap text OK",
     "Boundary", "Medium", "Boundary", "Ngô Tuấn Anh", ""],

    ["16", "ST-CHAT-016", "Chat", "UC-CHAT-05",
     "Mark seen khi không còn tin unread",
     "API seen phải idempotent — gọi nhiều lần không lỗi.",
     "Tất cả tin đã SEEN",
     "1. POST /chatrooms/{id}/seen lần 1\n2. Gọi lại lần 2",
     "Cả 2 lần 200 OK; không exception; không duplicate side effect",
     "Idempotent", "Medium", "Functional", "Ngô Tuấn Anh", ""],

    ["17", "ST-CHAT-017", "Chat", "UC-CHAT-06",
     "Member thường rời room thành công",
     "Luồng chính leave: giải phóng slot, gửi system message.",
     "B là sender accepted; A là owner",
     "1. B POST /leave\n2. A xem members\n3. B GET /chatrooms",
     "System msg '{B} đã rời nhóm chat'; request B=CANCELLED; B không còn trong list (hoặc mất quyền)",
     "Happy path", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["18", "ST-CHAT-018", "Chat", "UC-CHAT-06",
     "Owner cố rời room",
     "Owner không được leave — phải kick/delete thay vì leave.",
     "A là post owner trong room",
     "1. A POST /leave",
     "HTTP 401 UNAUTHORIZED",
     "Business rule", "High", "Negative", "Ngô Tuấn Anh", ""],

    ["19", "ST-CHAT-019", "Chat", "UC-CHAT-07",
     "Owner kick member hợp lệ",
     "Luồng kick: cancel request, system MEMBER_KICKED, notify victim.",
     "A owner; B member (sender)",
     "1. A POST /kick?memberUserId=B\n2. B nhận notif\n3. B mở room",
     "System message MEMBER_KICKED; B nhận 'Bạn đã bị mời khỏi phòng chat'; B 403 khi chat",
     "Happy path", "Critical", "Functional", "Ngô Tuấn Anh", ""],

    ["20", "ST-CHAT-020", "Chat", "UC-CHAT-07",
     "Member thường cố kick người khác",
     "Chỉ owner mới kick được.",
     "B là member, không phải owner",
     "1. B POST /kick?memberUserId=C",
     "HTTP 401 UNAUTHORIZED",
     "Authorization", "Critical", "Security", "Ngô Tuấn Anh", ""],

    ["21", "ST-CHAT-021", "Chat", "UC-CHAT-07",
     "Owner cố kick chính mình",
     "Edge: kick self vô nghĩa — phải reject.",
     "A là owner",
     "1. A POST /kick?memberUserId=A",
     "HTTP 401 UNAUTHORIZED",
     "Invalid action", "Medium", "Negative", "Ngô Tuấn Anh", ""],

    ["22", "ST-CHAT-022", "Chat", "UC-CHAT-07",
     "Kick user không thuộc room",
     "Kick target không phải member — không có request để cancel.",
     "A owner; C chưa từng join",
     "1. A kick C",
     "403 NOT_CHATROOM_MEMBER hoặc tương đương",
     "Invalid target", "High", "Negative", "Ngô Tuấn Anh", ""],

    ["23", "ST-CHAT-023", "Chat", "UC-CHAT-08",
     "Owner xóa room",
     "Delete: cancel all requests, broadcast ROOM_DELETED, soft delete.",
     "A owner; B member",
     "1. A DELETE /chatrooms/{id}\n2. B đang mở room",
     "B nhận WS ROOM_DELETED; room biến mất khỏi list; accepted requests cancelled",
     "Happy path", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["24", "ST-CHAT-024", "Chat", "UC-CHAT-08",
     "Member cố xóa room",
     "Chỉ owner delete được.",
     "B là member",
     "1. B DELETE /chatrooms/{id}",
     "HTTP 401 UNAUTHORIZED",
     "Authorization", "Critical", "Security", "Ngô Tuấn Anh", ""],

    ["25", "ST-CHAT-025", "Chat", "UC-CHAT-04",
     "Preview system message MEMBER_JOINED trên list chat",
     "FE phải hiện dòng người đọc được, không hiện payload machine MEMBER_JOINED:...",
     "Room vừa có member join",
     "1. Accept request mới\n2. Xem lastMessagePreview trên list",
     "Preview = '{Tên} đã tham gia nhóm chat' (human line)",
     "UI parsing", "Medium", "Functional", "Ngô Tuấn Anh", ""],

    ["26", "ST-CHAT-026", "Chat", "UC-CHAT-04",
     "WS reconnect sau mất mạng",
     "App phải tự reconnect STOMP (reconnectDelay 5s).",
     "User đang trong room chat",
     "1. Tắt WiFi 10s\n2. Bật lại",
     "isConnected=false rồi true; vẫn nhận tin mới sau reconnect",
     "Resilience", "Medium", "Reliability", "Ngô Tuấn Anh", ""],

    ["27", "ST-CHAT-027", "Chat", "UC-CHAT-04",
     "Hai user gửi tin đồng thời",
     "Race condition: cả 2 tin đều lưu, thứ tự theo createdAt/id.",
     "A, B cùng room online",
     "1. A và B gửi tin cùng lúc",
     "2 tin trong DB; UI cả 2 bên đều thấy; không mất tin",
     "Concurrency", "Medium", "Stress", "Ngô Tuấn Anh", ""],

    ["28", "ST-NOTIF-001", "Notification", "UC-NOTIF-01",
     "User chưa có notification nào",
     "Empty list — không crash.",
     "User mới, chưa có sự kiện",
     "1. GET /notifications",
     "200 OK; [] hoặc list rỗng",
     "Empty data", "Medium", "Functional", "Ngô Tuấn Anh", ""],

    ["29", "ST-NOTIF-002", "Notification", "UC-NOTIF-02",
     "Badge unread ban đầu đúng",
     "Số badge khớp số notification read=false.",
     "User có 4 unread",
     "1. GET /unread-count",
     "Trả về 4; badge FE = 4",
     "Data accuracy", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["30", "ST-NOTIF-003", "Notification", "UC-NOTIF-03",
     "Mark 1 notification đã đọc",
     "Luồng chính: tap 1 notif → giảm badge 1.",
     "Có notif id=10 unread",
     "1. POST /notifications/10/read\n2. GET unread-count",
     "notif 10 read=true; unread giảm 1",
     "Happy path", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["31", "ST-NOTIF-004", "Notification", "UC-NOTIF-03",
     "Mark read notification của user khác",
     "Không được đọc notif người khác — ownership check.",
     "Notif thuộc user B; A gọi API",
     "1. A POST /notifications/{id-cua-B}/read",
     "Không update (silent no-op hoặc 404); unread A không đổi",
     "Security", "Critical", "Security", "Ngô Tuấn Anh", ""],

    ["32", "ST-NOTIF-005", "Notification", "UC-NOTIF-03",
     "Mark all read",
     "Xóa hết badge một lần.",
     "5 unread mixed types",
     "1. POST /read-all\n2. GET unread-count",
     "unread=0; tất cả read=true",
     "Happy path", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["33", "ST-NOTIF-006", "Notification", "UC-NOTIF-03",
     "Mark request tab — chỉ REQUEST_*",
     "Tab Request mark read không ảnh hưởng NEW_MESSAGE.",
     "2 REQUEST_RECEIVED unread + 2 NEW_MESSAGE unread",
     "1. POST /read-request-tab\n2. GET unread-count",
     "REQUEST_* read; NEW_MESSAGE vẫn unread; count=2",
     "Business rule", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["34", "ST-NOTIF-007", "Notification", "UC-NOTIF-05",
     "Merge NEW_MESSAGE cùng chat room",
     "Nhiều tin 1 room chưa đọc → gộp 1 dòng notif (tránh spam).",
     "B chưa đọc room 5; A gửi 3 tin liên tiếp",
     "1. A gửi 3 tin\n2. B GET /notifications",
     "Chỉ 1 row NEW_MESSAGE unread cho room 5; body = tin mới nhất",
     "Merge logic", "Critical", "Functional", "Ngô Tuấn Anh", ""],

    ["35", "ST-NOTIF-008", "Notification", "UC-NOTIF-05",
     "NEW_MESSAGE khác room — không merge",
     "2 room khác nhau = 2 notification riêng.",
     "A nhắn room 1 và room 2; B chưa đọc cả 2",
     "1. GET /notifications",
     "2 row NEW_MESSAGE unread, referenceId khác nhau",
     "Merge boundary", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["36", "ST-NOTIF-009", "Notification", "UC-NOTIF-05",
     "REQUEST_ACCEPTED không merge với NEW_MESSAGE",
     "Mỗi loại sự kiện giữ row riêng.",
     "B vừa accept + có tin mới",
     "1. GET /notifications",
     "Có cả REQUEST_* và NEW_MESSAGE riêng biệt",
     "Type separation", "Medium", "Functional", "Ngô Tuấn Anh", ""],

    ["37", "ST-NOTIF-010", "Notification", "UC-NOTIF-05",
     "Realtime WS nhận notification khi online",
     "User online nhận qua /user/queue/notifications, badge cập nhật ngay.",
     "B online WS; A gửi request/tin",
     "1. Trigger sự kiện\n2. B quan sát badge + list",
     "Notif xuất hiện < 3s; unread tăng",
     "Realtime", "Critical", "Integration", "Ngô Tuấn Anh", ""],

    ["38", "ST-NOTIF-011", "Notification", "UC-NOTIF-04",
     "Push FCM khi user offline",
     "User không có WS session → gửi push (nếu có token).",
     "B offline; B đã upsert fcm-token",
     "1. A gửi tin\n2. B quan sát device",
     "Local/push notification hiển thị trên máy B",
     "Offline push", "High", "Integration", "Ngô Tuấn Anh", ""],

    ["39", "ST-NOTIF-012", "Notification", "UC-NOTIF-04",
     "User online — KHÔNG gửi push trùng",
     "Tránh double notify: online thì WS, không push.",
     "B online WS connected",
     "1. A gửi tin\n2. Kiểm tra log FCM",
     "Chỉ WS event; không gọi FCM push",
     "Dedup logic", "Medium", "Functional", "Ngô Tuấn Anh", ""],

    ["40", "ST-NOTIF-013", "Notification", "UC-NOTIF-04",
     "Upsert FCM token rỗng",
     "Token rỗng → clear token (không crash).",
     "User đăng nhập",
     "1. PUT /fcm-token body=''",
     "200 OK; fcmToken user = null",
     "Validation", "Low", "Negative", "Ngô Tuấn Anh", ""],

    ["41", "ST-TRUST-001", "Verification", "UC-TRUST-01",
     "Nộp xác minh CCCD đầy đủ field",
     "Happy path KYC.",
     "User chưa PENDING/VERIFIED",
     "1. POST /verifications {documentNumber, documentImageUrl, selfieImageUrl}\n2. GET /me",
     "Status PENDING; documentNumber masked (0301****6789)",
     "Happy path", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["42", "ST-TRUST-002", "Verification", "UC-TRUST-01",
     "Nộp khi đã có PENDING",
     "Chặn submit trùng khi đang chờ duyệt.",
     "User đã có record PENDING",
     "1. POST /verifications lần 2",
     "409 VERIFICATION_ALREADY_PENDING",
     "Duplicate", "High", "Negative", "Ngô Tuấn Anh", ""],

    ["43", "ST-TRUST-003", "Verification", "UC-TRUST-01",
     "Nộp khi đã VERIFIED",
     "Đã verify rồi không nộp lại.",
     "User status VERIFIED",
     "1. POST /verifications",
     "409 VERIFICATION_ALREADY_VERIFIED",
     "Duplicate", "High", "Negative", "Ngô Tuấn Anh", ""],

    ["44", "ST-TRUST-004", "Verification", "UC-TRUST-01",
     "Nộp thiếu ảnh CCCD hoặc selfie",
     "Validation từng field bắt buộc.",
     "User hợp lệ",
     "1. POST thiếu documentImageUrl\n2. POST thiếu selfieImageUrl",
     "400 VERIFICATION_DOCUMENT_IMAGE_REQUIRED / VERIFICATION_SELFIE_IMAGE_REQUIRED",
     "Validation", "High", "Negative", "Ngô Tuấn Anh", ""],

    ["45", "ST-TRUST-005", "Verification", "UC-TRUST-03",
     "Admin approve → trust score tăng",
     "Verify thành công cộng +30 verification bonus.",
     "Record PENDING; trust score có sẵn",
     "1. Admin review VERIFIED\n2. GET /trust/me",
     "verificationBonus=30; totalScore tăng; user.verificationStatus=VERIFIED",
     "Integration", "Critical", "Integration", "Ngô Tuấn Anh", ""],

    ["46", "ST-TRUST-006", "Verification", "UC-TRUST-03",
     "Admin reject không có ghi chú",
     "Reject bắt buộc reviewNote.",
     "Record PENDING",
     "1. Admin review REJECTED, reviewNote=''",
     "400 VERIFICATION_REVIEW_NOTE_REQUIRED",
     "Validation", "High", "Negative", "Ngô Tuấn Anh", ""],

    ["47", "ST-TRUST-007", "Verification", "UC-TRUST-03",
     "User thường gọi API admin verification",
     "Admin-only endpoint.",
     "User role USER",
     "1. Gọi admin list/review API",
     "403 Forbidden",
     "Security", "Critical", "Security", "Ngô Tuấn Anh", ""],

    ["48", "ST-TRUST-008", "Report", "UC-TRUST-04",
     "Report user SCAM — happy path",
     "Luồng báo cáo cơ bản.",
     "Target user tồn tại",
     "1. POST /reports {USER, targetId, SCAM, details}\n2. Admin GET /admin?PENDING",
     "Report PENDING; admin thấy trong queue",
     "Happy path", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["49", "ST-TRUST-009", "Report", "UC-TRUST-04",
     "Report chính mình",
     "Không tự report.",
     "reporterId = targetId",
     "1. POST report USER self",
     "400 REPORT_CANNOT_REPORT_SELF",
     "Business rule", "High", "Negative", "Ngô Tuấn Anh", ""],

    ["50", "ST-TRUST-010", "Report", "UC-TRUST-04",
     "Report trùng cùng target",
     "Mỗi target chỉ report 1 lần.",
     "Đã report user X",
     "1. POST report user X lần 2",
     "409 REPORT_ALREADY_SUBMITTED",
     "Duplicate", "High", "Negative", "Ngô Tuấn Anh", ""],

    ["51", "ST-TRUST-011", "Report", "UC-TRUST-04",
     "Report post không tồn tại",
     "Target validation.",
     "postId=999999",
     "1. POST report POST 999999",
     "404 POST_NOT_FOUND",
     "Invalid target", "Medium", "Negative", "Ngô Tuấn Anh", ""],

    ["52", "ST-TRUST-012", "Report", "UC-TRUST-05",
     "Admin ACTIONED report USER → trust penalty",
     "Mỗi report actioned trừ 10 điểm.",
     "User trust=80; 0 actioned reports",
     "1. Admin ACTIONED\n2. GET /trust/users/{id}",
     "reportPenalty=10; totalScore=70",
     "Integration", "Critical", "Integration", "Ngô Tuấn Anh", ""],

    ["53", "ST-TRUST-013", "Report", "UC-TRUST-05",
     "Admin ACTIONED report POST → scam flag",
     "Post risk >= 0.6 → scamFlagged=true.",
     "Post có nhiều report actioned (risk cao)",
     "1. Admin ACTIONED report POST\n2. GET post detail",
     "post.riskScore cập nhật; scamFlagged=true nếu >=0.6",
     "Integration", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["54", "ST-TRUST-014", "Report", "UC-TRUST-05",
     "Admin cập nhật cùng status 2 lần",
     "Invalid transition.",
     "Report đã DISMISSED",
     "1. Admin PUT status=DISMISSED lại",
     "400 REPORT_STATUS_INVALID",
     "State machine", "Medium", "Negative", "Ngô Tuấn Anh", ""],

    ["55", "ST-TRUST-015", "Review", "UC-TRUST-06",
     "Đánh giá 5 sao sau ở chung",
     "Happy path review.",
     "A, B khác user; chưa review ROOMMATE_EXPERIENCE",
     "1. POST /reviews {revieweeId:B, rating:5, context:ROOMMATE_EXPERIENCE}\n2. GET /reviews/users/B",
     "Review lưu; avgRating cập nhật; trust recalc",
     "Happy path", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["56", "ST-TRUST-016", "Review", "UC-TRUST-06",
     "Tự đánh giá chính mình",
     "Self review blocked.",
     "revieweeId = reviewerId",
     "1. POST review self",
     "400 REVIEW_CANNOT_REVIEW_SELF",
     "Business rule", "High", "Negative", "Ngô Tuấn Anh", ""],

    ["57", "ST-TRUST-017", "Review", "UC-TRUST-06",
     "Review trùng context",
     "Cùng cặp + context chỉ 1 lần.",
     "A đã review B ROOMMATE_EXPERIENCE",
     "1. A review B cùng context lần 2",
     "409 REVIEW_ALREADY_SUBMITTED",
     "Duplicate", "High", "Negative", "Ngô Tuấn Anh", ""],

    ["58", "ST-TRUST-018", "Review", "UC-TRUST-06",
     "Cùng cặp nhưng context khác — được phép",
     "ROOMMATE vs LANDLORD là 2 review riêng.",
     "A đã review B ROOMMATE_EXPERIENCE",
     "1. A review B LANDLORD_EXPERIENCE",
     "201 Created; 2 review records",
     "Boundary", "Medium", "Functional", "Ngô Tuấn Anh", ""],

    ["59", "ST-TRUST-019", "Review", "UC-TRUST-06",
     "Rating = 0 hoặc 6",
     "Validation @Min(1) @Max(5).",
     "User hợp lệ",
     "1. POST rating=0\n2. POST rating=6",
     "400 REVIEW_RATING_INVALID",
     "Validation", "High", "Negative", "Ngô Tuấn Anh", ""],

    ["60", "ST-TRUST-020", "Trust Score", "UC-TRUST-08",
     "Recalculate — cap tối đa 100",
     "Tổng điểm không vượt 100.",
     "User verified + profile full + review cao",
     "1. POST /trust/recalculate",
     "totalScore <= 100",
     "Boundary", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["61", "ST-TRUST-021", "Trust Score", "UC-TRUST-08",
     "Recalculate — sàn tối thiểu 0",
     "Nhiều penalty không âm điểm.",
     "User có >= 10 actioned reports",
     "1. POST /trust/recalculate",
     "totalScore >= 0",
     "Boundary", "High", "Functional", "Ngô Tuấn Anh", ""],

    ["62", "ST-TRUST-022", "Trust Score", "UC-TRUST-08",
     "Xem trust user chưa có record",
     "User mới chưa init trust score.",
     "userId chưa có UserTrustScore",
     "1. GET /trust/users/{id}",
     "404 TRUST_SCORE_NOT_FOUND (hoặc auto-init nếu có)",
     "Empty/missing data", "Medium", "Negative", "Ngô Tuấn Anh", ""],

    ["63", "ST-E2E-001", "E2E", "Full flow",
     "Request → Accept → Chat → Notification end-to-end",
     "Luồng nghiệp vụ xuyên suốt 3 module — demo BTL.",
     "A có post; B chưa connect",
     "1. B gửi request\n2. A accept\n3. MEMBER_JOINED\n4. B chat\n5. A nhận NEW_MESSAGE\n6. A mở → seen",
     "Toàn bộ luồng pass; badge sync; chat hoạt động",
     "E2E", "Critical", "E2E", "Ngô Tuấn Anh", ""],

    ["64", "ST-E2E-002", "E2E", "Trust flow",
     "Verify → Review → Report → Trust thay đổi",
     "Trust score phản ánh đủ cộng/trừ điểm.",
     "User B; admin có quyền",
     "1. B verify → admin approve (+30)\n2. A review B 5 sao\n3. C report B → admin ACTIONED (-10)\n4. GET trust B",
     "Score phản ánh từng bước; breakdown đúng",
     "E2E", "High", "E2E", "Ngô Tuấn Anh", ""],

    ["65", "ST-SEC-001", "Security", "Auth",
     "Gọi API module không token",
     "Tất cả endpoint secured phải 401.",
     "Không Authorization header",
     "1. GET /chatrooms\n2. GET /notifications\n3. POST /reports",
     "HTTP 401 UNAUTHENTICATED",
     "Authentication", "Critical", "Security", "Ngô Tuấn Anh", ""],
]

UNIT_TESTS = [
    ["1", "UT-CHAT-001", "ChatServiceImpl.getMyRooms()", "Danh sách rỗng",
     "Giải thích: user mới chưa join room nào.", "mock rooms=[]", "return empty list", "Equivalence", "High", "JUnit5", "Pending", ""],
    ["2", "UT-CHAT-002", "ChatServiceImpl.getMyRooms()", "Sort lastMessageAt DESC",
     "Room có tin mới hơn phải đứng đầu.", "2 rooms, lastAt khác nhau", "index 0 = room mới hơn", "Sorting", "High", "JUnit5", "Pending", ""],
    ["3", "UT-CHAT-003", "ChatServiceImpl.getMyRooms()", "Batch unread không N+1",
     "Performance: 1 query unread cho nhiều room.", "50 room ids", "countUnread called 1 lần batch", "Performance", "Medium", "Mockito verify", "Pending", ""],
    ["4", "UT-CHAT-004", "ChatServiceImpl.sendMessage()", "Content rỗng",
     "Không lưu tin trống.", "content=''", "MESSAGE_CONTENT_REQUIRED", "Negative", "High", "JUnit5", "Pending", ""],
    ["5", "UT-CHAT-005", "ChatServiceImpl.sendMessage()", "Non-member",
     "Chặn gửi nếu không thuộc room.", "isMember=false", "NOT_CHATROOM_MEMBER", "Security", "Critical", "JUnit5", "Pending", ""],
    ["6", "UT-CHAT-006", "ChatServiceImpl.sendMessage()", "Dispatch notif sau commit",
     "Notification không gửi nếu transaction rollback.", "mock afterCommit", "dispatch called in afterCommit only", "Integration", "High", "Mockito", "Pending", ""],
    ["7", "UT-CHAT-007", "ChatServiceImpl.leaveChatRoom()", "Owner không leave",
     "Owner phải dùng delete/kick.", "userId==ownerId", "UNAUTHORIZED", "Business rule", "High", "JUnit5", "Pending", ""],
    ["8", "UT-CHAT-008", "ChatServiceImpl.kickChatRoomMember()", "Non-owner kick",
     "Chỉ owner kick.", "currentUser!=owner", "UNAUTHORIZED", "Security", "Critical", "JUnit5", "Pending", ""],
    ["9", "UT-CHAT-009", "ChatServiceImpl.kickChatRoomMember()", "Kick self",
     "Owner kick chính mình → reject.", "memberUserId==ownerId", "UNAUTHORIZED", "Negative", "Medium", "JUnit5", "Pending", ""],
    ["10", "UT-CHAT-010", "ChatServiceImpl.deleteChatRoom()", "Non-owner delete",
     "Member không xóa được room.", "currentUser!=owner", "UNAUTHORIZED", "Security", "Critical", "JUnit5", "Pending", ""],
    ["11", "UT-CHAT-011", "chatListPreviewFromStoredContent()", "Parse MEMBER_KICKED",
     "List chat hiện human line.", "MEMBER_KICKED:1|u|line", "return 'line'", "Parsing", "Medium", "JUnit5", "Pending", "static"],
    ["12", "UT-CHAT-012", "chatListPreviewFromStoredContent()", "Parse MEMBER_JOINED",
     "Tương tự kick.", "MEMBER_JOINED:...", "human line", "Parsing", "Medium", "JUnit5", "Pending", ""],
    ["13", "UT-CHAT-013", "ChatServiceImpl.getMessages()", "Auto mark seen",
     "Load messages → seenBy updated.", "2 SENT from other", "status=SEEN, publish Redis", "Functional", "High", "JUnit5", "Pending", ""],
    ["14", "UT-CHAT-014", "ChatServiceImpl.getMessages()", "Sender không self-seen",
     "Tin của mình không mark seen.", "sender==viewer", "seenBy unchanged", "Business rule", "Medium", "JUnit5", "Pending", ""],
    ["15", "UT-WS-001", "ChatWebSocketController", "No userId in session",
     "WS không auth.", "userId=null", "UNAUTHENTICATED", "Security", "Critical", "JUnit5", "Pending", ""],
    ["16", "UT-NOTIF-001", "NotificationServiceImpl", "shouldMerge NEW_MESSAGE",
     "Chỉ merge khi có referenceId.", "type=NEW_MESSAGE, ref=5", "true", "Decision", "High", "JUnit5", "Pending", ""],
    ["17", "UT-NOTIF-002", "NotificationServiceImpl", "shouldMerge REQUEST_*",
     "Request không merge.", "type=REQUEST_RECEIVED", "false", "Decision", "High", "JUnit5", "Pending", ""],
    ["18", "UT-NOTIF-003", "mergeOrCreateNewMessage()", "Update existing row",
     "Tin thứ 2 cùng room → merge.", "existing unread present", "createdNew=false", "State", "High", "JUnit5", "Pending", ""],
    ["19", "UT-NOTIF-004", "NotificationServiceImpl.markRead()", "Notif không thuộc user",
     "Ownership.", "wrong recipient", "no update", "Security", "Critical", "JUnit5", "Pending", ""],
    ["20", "UT-NOTIF-005", "markRequestTabNotificationsRead()", "Chỉ REQUEST types",
     "NEW_MESSAGE untouched.", "mixed types", "only REQUEST marked", "Business rule", "High", "JUnit5", "Pending", ""],
    ["21", "UT-NOTIF-006", "sendPushIfOffline()", "Online skip push",
     "simpUserRegistry has user → no FCM.", "user online", "fcm not called", "Dedup", "Medium", "Mockito", "Pending", ""],
    ["22", "UT-NOTIF-007", "safeIncrementUnread()", "Redis fail graceful",
     "Redis down không crash dispatch.", "redis throws", "log warn, continue", "Resilience", "Medium", "JUnit5", "Pending", ""],
    ["23", "UT-VERIFY-001", "IdentityVerificationServiceImpl.submit()", "Already PENDING",
     "Chặn duplicate pending.", "exists PENDING", "409", "Negative", "High", "JUnit5", "Pending", ""],
    ["24", "UT-VERIFY-002", "IdentityVerificationServiceImpl.submit()", "Already VERIFIED",
     "Chặn re-submit verified.", "exists VERIFIED", "409", "Negative", "High", "JUnit5", "Pending", ""],
    ["25", "UT-VERIFY-003", "adminReview()", "Reject no note",
     "Reject cần note.", "REJECTED, note=null", "400", "Validation", "High", "JUnit5", "Pending", ""],
    ["26", "UT-VERIFY-004", "maskDocumentNumber()", "Mask CCCD",
     "Không lộ full số.", "030123456789", "0301****6789", "Privacy", "High", "JUnit5", "Pending", ""],
    ["27", "UT-REPORT-001", "UserReportServiceImpl.create()", "Report self",
     "Không self report.", "same id", "400", "Negative", "High", "JUnit5", "Pending", ""],
    ["28", "UT-REPORT-002", "UserReportServiceImpl.create()", "Duplicate target",
     "1 report/target.", "exists report", "409", "Duplicate", "High", "JUnit5", "Pending", ""],
    ["29", "UT-REPORT-003", "adminUpdate() ACTIONED USER", "Recalc trust async",
     "Penalty sau actioned.", "ACTIONED USER", "afterCommit recalculate", "Integration", "High", "Mockito", "Pending", ""],
    ["30", "UT-REPORT-004", "adminUpdate() ACTIONED POST", "Scam flag risk>=0.6",
     "Post flagged.", "risk=0.7", "scamFlagged=true", "Integration", "High", "JUnit5", "Pending", ""],
    ["31", "UT-REPORT-005", "adminUpdate()", "Same status",
     "Invalid transition.", "status unchanged", "400", "State machine", "Medium", "JUnit5", "Pending", ""],
    ["32", "UT-REVIEW-001", "UserReviewServiceImpl.create()", "Self review",
     "Block self.", "same ids", "400", "Negative", "High", "JUnit5", "Pending", ""],
    ["33", "UT-REVIEW-002", "UserReviewServiceImpl.create()", "Duplicate context",
     "1 review/context.", "exists", "409", "Duplicate", "High", "JUnit5", "Pending", ""],
    ["34", "UT-REVIEW-003", "UserReviewServiceImpl.create()", "Trust recalc after commit",
     "Score update async.", "valid review", "afterCommit called", "Integration", "High", "Mockito", "Pending", ""],
    ["35", "UT-TRUST-001", "TrustScoreServiceImpl.recalculate()", "Cap 100",
     "Max score.", "all max", "total=100", "Boundary", "High", "JUnit5", "Pending", ""],
    ["36", "UT-TRUST-002", "TrustScoreServiceImpl.recalculate()", "Floor 0",
     "Min score.", "huge penalty", "total=0", "Boundary", "High", "JUnit5", "Pending", ""],
    ["37", "UT-TRUST-003", "calculatePostRiskScore()", "Cap 1.0",
     "Risk normalized.", "many reports", "score=1.0", "Boundary", "Medium", "JUnit5", "Pending", ""],
    ["38", "UT-TRUST-004", "calcVerificationBonus()", "VERIFIED=30",
     "Bonus amount.", "VERIFIED", "30.0", "Equivalence", "High", "JUnit5", "Pending", ""],
]

# Checklist Review - 45 items detailed
CHECKLIST_REVIEW = [
    ["A. TÀI LIỆU UC", "", "", "", "", ""],
    ["A1", "UC Coverage", "Có đủ UC cho Chat (8), Notification (5), Trust (8)?", "Ngô Tuấn Anh", "", ""],
    ["A2", "UC Format", "Mỗi UC có: Actor, Tiền điều kiện, Main flow, Exception, API?", "Ngô Tuấn Anh", "", ""],
    ["A3", "UC Traceability", "UC ID map được với REQ §4.8, §4.9, §4.10 trong SRS?", "Nhóm 10", "", ""],
    ["A4", "UC Review", "Peer đã review và comment trên sheet UC?", "Đặng Quân Bảo", "", ""],
    ["B. KỊCH BẢN TEST", "", "", "", "", ""],
    ["B1", "Happy path", "Mỗi UC chính có ít nhất 1 system test Pass?", "Ngô Tuấn Anh", "", ""],
    ["B2", "Negative test", "Có test lỗi validation (400) cho từng module?", "Ngô Tuấn Anh", "", ""],
    ["B3", "Security test", "Có test 401/403: non-member, non-admin, no token?", "Ngô Tuấn Anh", "", ""],
    ["B4", "Edge case", "Có test: empty list, duplicate, idempotent, boundary?", "Ngô Tuấn Anh", "", ""],
    ["B5", "E2E", "Có ít nhất 2 E2E xuyên module (chat+notif, trust flow)?", "Ngô Tuấn Anh", "", ""],
    ["B6", "Giải thích TC", "Cột 'Giải thích tại sao test' đã điền rõ ràng?", "Phạm Trung Kiên", "", ""],
    ["B7", "Test data", "Đã mô tả user/room/request seed data cho từng TC?", "Ngô Tuấn Anh", "", ""],
    ["C. UNIT TEST", "", "", "", "", ""],
    ["C1", "Service coverage", "Unit test plan cover ChatService, NotificationService, Trust*?", "Ngô Tuấn Anh", "", ""],
    ["C2", "Mock strategy", "Ghi rõ mock repository/redis/afterCommit?", "Phạm Trung Kiên", "", ""],
    ["C3", "Implement", "Đã viết code test trong src/test/java? (hiện chưa có)", "Ngô Tuấn Anh", "", "Cần bổ sung"],
    ["D. KẾT QUẢ TEST", "", "", "", "", ""],
    ["D1", "Execution", "Đã chạy system test trên local/staging?", "Ngô Tuấn Anh", "", ""],
    ["D2", "Evidence", "Fail case có screenshot/log đính kèm?", "Ngô Tuấn Anh", "", ""],
    ["D3", "Bug log", "Bug ghi rõ: ID, severity, steps, expected/actual?", "Ngô Tuấn Anh", "", ""],
    ["D4", "Pass rate", "Tính pass rate = Pass/(Pass+Fail)?", "Ngô Tuấn Anh", "", ""],
    ["E. CODE REVIEW", "", "", "", "", ""],
    ["E1", "Security layer", "Checklist Code Review đã điền Y/N đủ 40 mục?", "Đặng Quân Bảo", "", ""],
    ["E2", "Critical findings", "Critical/Major issues đã có action plan?", "Ngô Tuấn Anh", "", ""],
    ["F. NỘP BTL", "", "", "", "", ""],
    ["F1", "Google Sheet", "Sheet cá nhân đã import/upload lên Drive nhóm?", "Ngô Tuấn Anh", "", ""],
    ["F2", "Demo script", "Có kịch bản demo 5 phút cho module?", "Ngô Tuấn Anh", "", ""],
    ["F3", "Consistency", "Tên Test ID nhất quán giữa System/Unit/Result?", "Nhóm 10", "", ""],
]

# Code Review - 40 detailed items
CODE_REVIEW = [
    ["1", "Security", "Auth", "Chat/Notification API có @PreAuthorize isAuthenticated()?", "ChatController, NotificationController", "", "", "", ""],
    ["2", "Security", "Auth", "Report/Review/Verification user API yêu cầu login?", "Controllers", "", "", "", ""],
    ["3", "Security", "Auth", "Admin report/verification có hasRole ADMIN?", "UserReportController, AdminVerificationController", "", "", "", ""],
    ["4", "Security", "Auth", "WS chat lấy userId từ StompPrincipal, không tin client payload?", "ChatWebSocketController", "", "", "", ""],
    ["5", "Security", "Authorization", "validateMembership() trước mọi thao tác chat?", "ChatServiceImpl", "", "", "", ""],
    ["6", "Security", "Authorization", "Owner-only: kick, delete room?", "ChatServiceImpl", "", "", "", ""],
    ["7", "Security", "Authorization", "Member không leave nếu là owner?", "leaveChatRoom", "", "", "", ""],
    ["8", "Security", "Data privacy", "CCCD mask 0301****6789 khi trả user?", "IdentityVerificationServiceImpl", "", "", "", ""],
    ["9", "Security", "Data privacy", "Admin note/report details không lộ cho user thường?", "ReportResponse isAdmin flag", "", "", "", ""],
    ["10", "Security", "Ownership", "markRead chỉ notif của current user?", "NotificationServiceImpl", "", "", "", ""],
    ["11", "Business", "Chat", "sendMessage reject empty content?", "ChatServiceImpl", "", "", "", ""],
    ["12", "Business", "Chat", "System message format MEMBER_* parse đúng FE?", "chat-system-message.ts", "", "", "", ""],
    ["13", "Business", "Chat", "ROOM_DELETED broadcast trước soft delete?", "deleteChatRoom", "", "", "", ""],
    ["14", "Business", "Notification", "NEW_MESSAGE merge theo referenceId (chatRoomId)?", "NotificationServiceImpl", "", "", "", ""],
    ["15", "Business", "Notification", "Online user không nhận push trùng WS?", "sendPushIfOffline", "", "", "", ""],
    ["16", "Business", "Notification", "read-request-tab chỉ REQUEST_* types?", "markRequestTabNotificationsRead", "", "", "", ""],
    ["17", "Business", "Trust", "Verification block PENDING + VERIFIED duplicate?", "IdentityVerificationServiceImpl", "", "", "", ""],
    ["18", "Business", "Trust", "Reject verification bắt buộc reviewNote?", "validateReviewStatus", "", "", "", ""],
    ["19", "Business", "Trust", "Report 1 lần/target/reporter?", "UserReportServiceImpl", "", "", "", ""],
    ["20", "Business", "Trust", "Review 1 lần/reviewer+reviewee+context?", "UserReviewServiceImpl", "", "", "", ""],
    ["21", "Business", "Trust", "Trust recalc sau verify/review/report ACTIONED?", "AfterCommitExecutor", "", "", "", ""],
    ["22", "Business", "Trust", "Post ACTIONED → riskScore + scamFlag >=0.6?", "UserReportServiceImpl", "", "", "", ""],
    ["23", "Performance", "Chat", "getMyRooms batch lastMessage + unread?", "ChatServiceImpl", "", "", "", ""],
    ["24", "Performance", "Notification", "getMyNotifications limit top 50?", "NotificationRepository", "", "", "", ""],
    ["25", "Performance", "Async", "Notification dispatch sau transaction commit?", "AfterCommitExecutor", "", "", "", ""],
    ["26", "Error handling", "API", "ErrorCode GROUP 6-10 đầy đủ và HTTP status đúng?", "ErrorCode.java", "", "", "", ""],
    ["27", "Error handling", "Resilience", "Redis/WS/FCM fail → log warn, không crash?", "safe* methods", "", "", "", ""],
    ["28", "Realtime", "Chat", "Redis channel chatroom:{id} JSON format đúng?", "publishToRedis", "", "", "", ""],
    ["29", "Realtime", "Chat", "FE STOMP reconnect 5s?", "use-chat-socket.ts", "", "", "", ""],
    ["30", "Realtime", "Notification", "WS queue /user/queue/notifications?", "NotificationConstants", "", "", "", ""],
    ["31", "Frontend", "Chat", "Badge debounce/resync tránh race?", "use-global-chat-badge-realtime.ts", "", "", "", ""],
    ["32", "Frontend", "Chat", "Active chat store tránh double count?", "use-active-chat-store.ts", "", "", "", ""],
    ["33", "Frontend", "Notification", "Android notification channel configured?", "notification-helpers.ts", "", "", "", ""],
    ["34", "Frontend", "Notification", "Permission request flow?", "notification-permissions.ts", "", "", "", ""],
    ["35", "Frontend", "Trust", "Trust score badge hiển thị breakdown?", "trust-score-section.tsx", "", "", "", ""],
    ["36", "Testing", "Coverage", "Có unit test class cho module? (hiện thiếu)", "src/test/java", "", "Major", "Cần implement", ""],
    ["37", "Testing", "API doc", "OpenAPI @Operation mô tả đủ endpoint?", "Swagger", "", "", "", ""],
    ["38", "Code quality", "Style", "Spotless format pass?", "mvn spotless:check", "", "", "", ""],
    ["39", "Code quality", "DTO", "Validation annotations @NotNull @NotBlank đủ?", "Request DTOs", "", "", "", ""],
    ["40", "Code quality", "Logging", "Log info/warn đủ cho debug notification dispatch?", "Services", "", "", "", ""],
]


def sheet_huong_dan(wb):
    ws = wb.create_sheet("0 - Hướng dẫn đọc")
    title_row(ws, "HƯỚNG DẪN ĐỌC TÀI LIỆU SQA — Ngô Tuấn Anh", "F1")
    rows = [
        ["Sheet", "Mục đích", "Cách dùng"],
        ["0 - Hướng dẫn đọc", "Giải thích cấu trúc file", "Đọc trước khi làm"],
        ["Ngô Tuấn Anh - UC", "Đặc tả 21 Use Case", "Map với API thực tế trong code"],
        ["Ngô Tuấn Anh - System Test", "65 kịch bản kiểm thử hệ thống", "Cột 'Giải thích' = TẠI SAO cần test case này"],
        ["Ngô Tuấn Anh - Unit Test", "38 unit test backend", "Viết JUnit5 sau khi plan OK"],
        ["Ngô Tuấn Anh - Test Result", "Ghi kết quả sau khi chạy — SHEET CHUẨN cho Evidence", "Cột Evidence = tên file/link screenshot"],
        ["Ngô Tuấn Anh - Hướng dẫn Evidence", "Tra cứu kỹ thuật → cách chụp evidence", "Equivalence, Boundary, Security, E2E..."],
        ["Ngô Tuấn Anh - Code Review", "40 tiêu chí review code", "Peer review điền Y/N"],
        ["Ngô Tuấn Anh - Checklist Review", "Checklist trước nộp BTL", "Tick OK/Need Fix"],
        ["Ngô Tuấn Anh - Traceability", "Ma trận Req→UC→Test→API", "Đối chiếu SRS"],
        ["Ngô Tuấn Anh - Trình bày BTL", "Slide trình bày: công cụ, test data, vấn đề khó", "Copy sang báo cáo/slide"],
        ["", "", ""],
        ["Loại edge case trong System Test", "Ý nghĩa", ""],
        ["Empty data", "Danh sách rỗng, user mới, chưa có record", ""],
        ["Security / Authorization", "Không token, sai quyền, không phải member", ""],
        ["Validation", "Input thiếu/sai format", ""],
        ["Duplicate", "Gửi trùng (report, review, verification)", ""],
        ["Boundary", "Min/max score, rating 1-5, pagination", ""],
        ["Idempotent", "Gọi API nhiều lần cùng kết quả", ""],
        ["Concurrency / Realtime", "WS, race, reconnect", ""],
        ["Integration", "Nhiều module liên kết (chat→notif→trust)", ""],
        ["", "", ""],
        ["DROPDOWN — CÁCH DÙNG", "", ""],
        ["Click ô có mũi tên ▼", "Chọn từ danh sách — KHÔNG gõ tay", "Danh sách nằm sheet ẩn 'Danh mục chọn'"],
        ["Người review/test", "Ngô Tuấn Anh, Bùi Thế Vĩnh Nguyên, Đặng Quân Bảo, Phạm Trung Kiên...", ""],
        ["Kết quả test", "Pass | Fail | Blocked | N/A | Not Run", ""],
        ["Code review", "Y | N | N/A", ""],
        ["Checklist", "OK | Need Fix | Pending | N/A", ""],
        ["", "", ""],
        ["EVIDENCE — SHEET CHUẨN", "", ""],
        ["Ngô Tuấn Anh - Test Result", "Sheet CHÍNH để điền evidence sau khi chạy test", "Cột H: Evidence — ghi tên file hoặc link Google Drive"],
        ["Ngô Tuấn Anh - Hướng dẫn Evidence", "Bảng tra cứu: kỹ thuật test → chụp gì → ví dụ Test ID", "Đọc trước khi chụp screenshot"],
        ["Ngô Tuấn Anh - Checklist Review", "Mục D2: Fail case bắt buộc có screenshot/log", "Tick OK khi đã đính kèm evidence"],
        ["Quy tắc đặt tên file", "EV-{TestID}-{Pass|Fail}-{YYYYMMDD}.png", "Lưu vào thư mục evidence/ hoặc Drive nhóm"],
        ["Portal chạy test", "python sqa_evidence_portal.py hoặc run_evidence_portal.bat", "http://127.0.0.1:5050 — xem hướng dẫn từng TC"],
    ]
    write_table(ws, rows[0], rows[1:], 3)
    set_col_widths(ws, [28, 40, 50])


def sheet_system_test(wb):
    ws = wb.create_sheet("Ngô Tuấn Anh - System Test")
    title_row(ws, "SYSTEM TEST — 65 cases (happy path + edge case + security + E2E)", "N1")
    headers = [
        "STT", "Test ID", "Module", "UC", "Tên test (dễ hiểu)",
        "Giải thích — TẠI SAO cần test?", "Tiền điều kiện", "Các bước thực hiện",
        "Kết quả mong đợi", "Loại edge case", "Ưu tiên", "Loại test", "Người test", "Kết quả"
    ]
    write_table(ws, headers, SYSTEM_TESTS, 3)
    set_col_widths(ws, [4, 14, 12, 12, 28, 36, 28, 36, 32, 18, 10, 12, 14, 12])
    ws.freeze_panes = "A4"
    first, last = 4, 3 + len(SYSTEM_TESTS)
    add_dropdown(ws, "C", first, last, "G")   # Module
    add_dropdown(ws, "J", first, last, "I")   # Loại edge case
    add_dropdown(ws, "K", first, last, "D")   # Ưu tiên
    add_dropdown(ws, "L", first, last, "H")   # Loại test
    add_dropdown(ws, "M", first, last, "A")   # Người test
    add_dropdown(ws, "N", first, last, "C")   # Kết quả


def sheet_unit_test(wb):
    ws = wb.create_sheet("Ngô Tuấn Anh - Unit Test")
    title_row(ws, "UNIT TEST PLAN — 38 cases (Backend Service Layer)", "L1")
    headers = [
        "STT", "Test ID", "Method/Class", "Tên test", "Giải thích dễ hiểu",
        "Input/Mock", "Expected", "Kỹ thuật", "Ưu tiên", "Tool", "Status", "Ghi chú"
    ]
    write_table(ws, headers, UNIT_TESTS, 3)
    set_col_widths(ws, [4, 14, 32, 24, 32, 28, 24, 12, 10, 12, 10, 16])
    ws.freeze_panes = "A4"
    first, last = 4, 3 + len(UNIT_TESTS)
    add_dropdown(ws, "H", first, last, "J")   # Kỹ thuật
    add_dropdown(ws, "I", first, last, "D")   # Ưu tiên
    add_dropdown(ws, "J", first, last, "K")   # Tool
    add_dropdown(ws, "K", first, last, "L")   # Status


def sheet_checklist(wb):
    ws = wb.create_sheet("Ngô Tuấn Anh - Checklist Review")
    title_row(ws, "CHECKLIST REVIEW CHI TIẾT — Trước nộp BTL", "G1")
    headers = ["STT/Mục", "Hạng mục", "Tiêu chí kiểm tra", "Người phụ trách", "Kết quả (OK/Need Fix)", "Ghi chú"]
    write_table(ws, headers, CHECKLIST_REVIEW, 3)
    for r in range(4, 4 + len(CHECKLIST_REVIEW)):
        val = ws.cell(row=r, column=1).value
        if val and str(val).startswith(("A.", "B.", "C.", "D.", "E.", "F.")):
            for c in range(1, 7):
                ws.cell(row=r, column=c).fill = SECTION_FILL
                ws.cell(row=r, column=c).font = Font(bold=True)
    set_col_widths(ws, [8, 18, 52, 18, 16, 28])
    ws.freeze_panes = "A4"
    # Dropdown chỉ dòng tiêu chí (bỏ dòng section A., B., ...)
    data_rows = [
        r for r in range(4, 4 + len(CHECKLIST_REVIEW))
        if not str(ws.cell(row=r, column=1).value or "").startswith(("A.", "B.", "C.", "D.", "E.", "F."))
    ]
    add_dropdown_rows(ws, "D", data_rows, "A")   # Người phụ trách
    add_dropdown_rows(ws, "E", data_rows, "F")   # OK / Need Fix


def sheet_code_review(wb):
    ws = wb.create_sheet("Ngô Tuấn Anh - Code Review")
    title_row(ws, "CODE REVIEW CHECKLIST — 40 tiêu chí chi tiết", "J1")
    headers = [
        "STT", "Nhóm", "Sub-group", "Tiêu chí kiểm tra", "File/Component tham chiếu",
        "Đạt (Y/N/NA)", "Mức độ (C/M/m)", "Nhận xét", "Người review", "Action"
    ]
    # Bổ sung cột Người review (trống — chọn từ dropdown)
    review_rows = [row[:8] + [""] + ([row[8]] if len(row) > 8 else [""]) for row in CODE_REVIEW]
    write_table(ws, headers, review_rows, 3)
    set_col_widths(ws, [5, 12, 14, 42, 32, 12, 14, 24, 16, 20])
    ws.freeze_panes = "A4"
    first, last = 4, 3 + len(CODE_REVIEW)
    add_dropdown(ws, "B", first, last, "Q")   # Nhóm
    add_dropdown(ws, "F", first, last, "B")   # Y/N/N/A
    add_dropdown(ws, "G", first, last, "P")   # Mức độ
    add_dropdown(ws, "I", first, last, "A")   # Người review


def sheet_evidence_guide(wb):
    """Sheet tra cứu cách chụp evidence theo kỹ thuật test — chuẩn cho QA."""
    ws = wb.create_sheet("Ngô Tuấn Anh - Hướng dẫn Evidence")
    title_row(ws, "HƯỚNG DẪN CHỤP EVIDENCE — Điền kết quả vào sheet Test Result", "F1")
    ws["A2"] = (
        "Sheet chuẩn: 'Ngô Tuấn Anh - Test Result' cột Evidence. "
        "Đặt tên file: EV-{TestID}-{Pass|Fail}-{YYYYMMDD}.png. "
        "Chạy portal: python sqa_evidence_portal.py → http://127.0.0.1:5050"
    )
    ws["A2"].font = Font(italic=True, size=10)
    ws.merge_cells("A2:F2")

    guide_headers = [
        "Kỹ thuật / Loại", "Chụp gì? (Evidence)", "Ví dụ Test ID", "Công cụ chạy", "Ghi vào sheet nào", "Ghi chú"
    ]
    guide_rows = [
        ["Equivalence (lớp tương đương)",
         "Ảnh response 200 + case không hợp lệ; UT: terminal Tests run N, Failures 0",
         "UT-TRUST-004, ST-CHAT-001", "Postman / mvn test", "Test Result → Evidence", "Pass: 1 ảnh đủ; Fail: thêm Actual"],
        ["Boundary (biên)",
         "Ảnh MIN/MAX: trust 0–100, rating 1–5, pagination size=20",
         "UT-TRUST-001~003, ST-CHAT-007/008", "Postman / Expo app", "Test Result → Evidence", "Ghi rõ giá trị biên trong Actual"],
        ["Decision (nhánh)",
         "2 ảnh TRUE vs FALSE (merge notification, shouldMerge)",
         "UT-NOTIF-001 vs UT-NOTIF-002", "mvn test", "Test Result + Unit Test Status", "So sánh side-by-side"],
        ["Negative",
         "Ảnh HTTP 400/409 + errorCode JSON; app hiện lỗi validation",
         "UT-CHAT-004, ST-TRUST-009/010", "Postman / app", "Test Result → Evidence", "Fail case bắt buộc (Checklist D2)"],
        ["Security (401/403)",
         "Ảnh không token → 401; non-member → 403; WS không auth",
         "ST-SEC-001, UT-CHAT-005, UT-WS-001", "Postman / mvn test", "Test Result → Evidence", "Critical — ưu tiên chụp"],
        ["Integration",
         "Log/terminal: afterCommit.execute hoặc Mockito verify(...)",
         "UT-CHAT-006, UT-REVIEW-003", "mvn test + IDE", "Test Result → Evidence", "Chụp cả code verify + kết quả PASS"],
        ["Functional / Happy path",
         "Ảnh màn hình Expo (chat list, gửi tin) hoặc Postman 200 JSON",
         "ST-CHAT-002~004, ST-NOTIF-001", "Expo Go + Postman", "Test Result → Evidence", "UI evidence cho demo BTL"],
        ["E2E",
         "Chuỗi 3–5 ảnh: request→accept→chat→notification; hoặc video ngắn",
         "ST-E2E-001, ST-E2E-002", "2 thiết bị Expo", "Test Result → Evidence", "Demo slide 4 BTL"],
        ["Realtime / WS",
         "2 máy: A gửn B nhận <2s; badge unread đổi",
         "ST-CHAT-011, ST-CHAT-026", "2 Expo / emulator", "Test Result → Evidence", "Ghi timestamp trên ảnh"],
        ["Performance / Mockito verify",
         "Terminal PASS + verify call 1 lần (batch unread)",
         "UT-CHAT-003", "mvn test -Dtest=ChatServiceImplTest", "Test Result → Evidence", "Không cần UI"],
        ["Parsing",
         "UI preview system message + UT pass parser",
         "UT-CHAT-011/012", "mvn test + app", "Test Result → Evidence", ""],
        ["Duplicate",
         "Lần 1: 201 Created; lần 2: 409 Conflict",
         "ST-TRUST-010, UT-REPORT-002", "Postman", "Test Result → Evidence", "2 request liên tiếp"],
    ]
    write_table(ws, guide_headers, guide_rows, 4)
    set_col_widths(ws, [22, 42, 28, 22, 24, 28])
    ws.freeze_panes = "A5"

    start = 4 + len(guide_rows) + 2
    ws.cell(row=start, column=1, value="CHẠY GIAO DIỆN APP (SYSTEM TEST EVIDENCE)").font = Font(bold=True, size=11)
    ws.merge_cells(f"A{start}:F{start}")
    for c in range(1, 7):
        ws.cell(row=start, column=c).fill = SECTION_FILL

    run_rows = [
        ["1", "Backend", "cd roomie-finder-core && docker-compose up -d", "MySQL + Redis + API :8080", "Test Result → Môi trường = Local", ""],
        ["2", "Swagger", "http://localhost:8080/swagger-ui/index.html", "Test REST nhanh, chụp response", "Evidence = screenshot Swagger", ""],
        ["3", "Expo app", "cd roomie-finder-front && npx expo start", "Quét QR Expo Go trên điện thoại", "Evidence = screenshot màn hình app", ""],
        ["4", "Cấu hình API", "Sửa .env: EXPO_PUBLIC_API_URL=http://<IP-PC>:8080/api/v1", "Thiết bị thật dùng LAN IP, không localhost", "", ""],
        ["5", "Unit test", "cd roomie-finder-core && mvnw test -Dtest=ChatServiceImplTest", "Hoặc dùng tab 'Chạy Unit Test' trong portal", "Evidence = screenshot terminal PASS", ""],
        ["6", "Portal QA", "python sqa_evidence_portal.py", "http://127.0.0.1:5050 — tra từng TC + chạy UT", "Thư mục evidence/ lưu ảnh", ""],
    ]
    write_table(ws,
        ["Bước", "Thành phần", "Lệnh / URL", "Mục đích", "Điền sheet", "Ghi chú"],
        run_rows, start + 1)


def sheet_test_result(wb):
    ws = wb.create_sheet("Ngô Tuấn Anh - Test Result")
    title_row(ws, "KẾT QUẢ KIỂM THỬ — Cột Evidence = nơi điền screenshot/link", "J1")
    summary = [
        ["System Test", "65", "", "", "", "65", "", "", "Local/Staging", "Evidence: screenshot Postman/Expo"],
        ["Unit Test", "38", "", "", "", "38", "", "", "JUnit 5", "Evidence: screenshot terminal mvn test"],
        ["Security Test", "8", "", "", "", "8", "", "", "", "ST-SEC + ST-CHAT security"],
        ["E2E Test", "2", "", "", "", "2", "", "", "", "ST-E2E-001/002"],
    ]
    write_table(ws,
        ["Loại", "Tổng TC", "Pass", "Fail", "Blocked", "Not Run", "Pass Rate", "Ngày", "Môi trường", "Ghi chú"],
        summary, 3)
    add_dropdown(ws, "I", 4, 7, "O")   # Môi trường: Local / Staging / ...
    ws.cell(row=9, column=1, value="CHI TIẾT SYSTEM TEST — điền Evidence = EV-{TestID}-Pass-YYYYMMDD.png").font = Font(bold=True)
    detail_headers = [
        "Test ID", "Tên test", "Ngày chạy", "Kết quả", "Actual result",
        "Bug ID", "Severity", "Evidence", "Ghi chú"
    ]
    detail_rows = [[t[1], t[4], "", "", "", "", "", "", ""] for t in SYSTEM_TESTS]
    write_table(ws, detail_headers, detail_rows, 10)
    ut_start = 10 + len(SYSTEM_TESTS) + 2
    ws.cell(row=ut_start, column=1, value="CHI TIẾT UNIT TEST — Evidence = screenshot Surefire PASS/FAIL").font = Font(bold=True)
    ut_headers = [
        "Test ID", "Method", "Kỹ thuật", "Status", "Actual", "Evidence", "Ghi chú"
    ]
    ut_rows = [[t[1], t[2], t[7], "", "", "", ""] for t in UNIT_TESTS]
    write_table(ws, ut_headers, ut_rows, ut_start + 1)
    set_col_widths(ws, [14, 28, 12, 10, 28, 10, 10, 24, 20])
    d_first, d_last = 11, 10 + len(SYSTEM_TESTS)
    add_dropdown(ws, "D", d_first, d_last, "C")   # Kết quả Pass/Fail/...
    add_dropdown(ws, "G", d_first, d_last, "E")   # Severity
    ut_first = ut_start + 2
    ut_last = ut_start + 1 + len(UNIT_TESTS)
    add_dropdown(ws, "D", ut_first, ut_last, "L")   # Status UT


def sheet_uc(wb):
    ws = wb.create_sheet("Ngô Tuấn Anh - UC")
    title_row(ws, "USE CASE — Chat | Notification | Trust/Safety (21 UC)", "K1")
    headers = [
        "UC ID", "Tên UC", "Actor", "Mô tả", "Tiền điều kiện", "Main Flow",
        "Exception/Edge case", "Hậu điều kiện", "API", "System Test IDs"
    ]
    rows = [
        ["UC-CHAT-01", "Xem danh sách chat", "User login", "List room + unread + preview", "Có thể 0 room", "GET /chatrooms → sort DESC", "Empty list OK", "List sync", "GET /chatrooms", "ST-CHAT-001~003"],
        ["UC-CHAT-02", "Xem chi tiết room", "Member", "Members + owner + postTitle", "Is member", "GET /chatrooms/{id}", "403 non-member; 404 not found", "Details OK", "GET /{id}", "ST-CHAT-004~006"],
        ["UC-CHAT-03", "Lịch sử tin nhắn", "Member", "Cursor pagination + auto seen", "Is member", "GET /messages?cursor&size", "Last page hasNext=false", "Seen broadcast", "GET /messages", "ST-CHAT-007~010"],
        ["UC-CHAT-04", "Gửi tin realtime", "Member", "WS send + Redis + notif", "WS auth + member", "/app/chat.send", "Empty content; non-member; no auth", "Message SENT", "WS chat.send", "ST-CHAT-011~015,027"],
        ["UC-CHAT-05", "Mark seen", "Member", "Read receipt", "Có tin SENT", "POST /seen", "Idempotent no unread", "Status SEEN", "POST /seen", "ST-CHAT-016"],
        ["UC-CHAT-06", "Rời room", "Member (not owner)", "Cancel request + system msg", "Sender accepted", "POST /leave", "Owner cannot leave", "Slot freed", "POST /leave", "ST-CHAT-017~018"],
        ["UC-CHAT-07", "Kick member", "Owner", "Cancel + MEMBER_KICKED", "Owner + valid target", "POST /kick", "Non-owner; kick self; invalid target", "Member removed", "POST /kick", "ST-CHAT-019~022"],
        ["UC-CHAT-08", "Xóa room", "Owner", "Soft delete + ROOM_DELETED", "Is owner", "DELETE /{id}", "Non-owner forbidden", "Room deleted", "DELETE /{id}", "ST-CHAT-023~024"],
        ["UC-NOTIF-01", "List notifications", "User", "Top 50 mới nhất", "Login", "GET /notifications", "Empty OK", "List shown", "GET /notifications", "ST-NOTIF-001"],
        ["UC-NOTIF-02", "Unread count", "User", "Badge số", "Login", "GET /unread-count", "0 unread OK", "Badge sync", "GET /unread-count", "ST-NOTIF-002"],
        ["UC-NOTIF-03", "Mark read", "User", "1/all/request-tab", "Has notif", "POST read endpoints", "Wrong owner no-op", "Count updated", "POST read*", "ST-NOTIF-003~006"],
        ["UC-NOTIF-04", "FCM token", "Mobile user", "Push when offline", "Login mobile", "PUT /fcm-token", "Empty token clears", "Push works", "PUT /fcm-token", "ST-NOTIF-011~013"],
        ["UC-NOTIF-05", "Realtime notif", "Online user", "WS queue + merge", "WS connected", "dispatch → WS", "Merge same room; no dup push", "Realtime OK", "WS queue", "ST-NOTIF-007~010"],
        ["UC-TRUST-01", "Submit KYC", "User", "CCCD + selfie", "No PENDING/VERIFIED", "POST /verifications", "Missing fields; duplicate", "PENDING", "POST /verifications", "ST-TRUST-001~004"],
        ["UC-TRUST-02", "Xem verification", "User", "Status + masked doc", "Login", "GET /verifications/me", "404 never submitted", "Status shown", "GET /me", ""],
        ["UC-TRUST-03", "Admin review KYC", "Admin", "VERIFIED/REJECTED", "PENDING record", "Admin review API", "Reject no note; non-admin", "Trust recalc", "Admin API", "ST-TRUST-005~007"],
        ["UC-TRUST-04", "Report vi phạm", "User", "Report USER/POST", "Valid target", "POST /reports", "Self; duplicate; missing fields", "PENDING", "POST /reports", "ST-TRUST-008~011"],
        ["UC-TRUST-05", "Admin xử lý report", "Admin", "REVIEWED/DISMISSED/ACTIONED", "PENDING", "PUT admin/{id}", "Same status invalid", "Trust/risk update", "Admin report API", "ST-TRUST-012~014"],
        ["UC-TRUST-06", "Review user", "User", "Rating 1-5 + context", "reviewee!=self", "POST /reviews", "Duplicate context; invalid rating", "Trust recalc", "POST /reviews", "ST-TRUST-015~019"],
        ["UC-TRUST-07", "Xem review summary", "Any", "Avg + list", "User exists", "GET /reviews/users/{id}", "", "Summary shown", "GET summary", ""],
        ["UC-TRUST-08", "Trust score", "User", "View + recalculate", "Has score record", "GET/POST /trust/*", "404 no record; cap 0-100", "Score updated", "GET/POST trust", "ST-TRUST-020~022"],
    ]
    write_table(ws, headers, rows, 3)
    set_col_widths(ws, [12, 22, 14, 28, 24, 32, 28, 20, 22, 22])
    ws.freeze_panes = "A4"
    first, last = 4, 3 + len(rows)
    add_dropdown(ws, "C", first, last, "R")   # Actor


def sheet_traceability(wb):
    ws = wb.create_sheet("Ngô Tuấn Anh - Traceability")
    title_row(ws, "TRACEABILITY MATRIX", "H1")
    headers = ["Req SRS", "Mô tả", "UC", "API", "System Test (sample)", "Unit Test (sample)", "Priority", "Status"]
    rows = [
        ["§4.8 Chat", "Realtime messaging", "UC-CHAT-04", "WS /app/chat.send", "ST-CHAT-011", "UT-CHAT-004~006", "Must", "Done"],
        ["§4.8 Chat", "Read receipt", "UC-CHAT-05", "POST /seen, GET /messages", "ST-CHAT-009", "UT-CHAT-013", "Must", "Done"],
        ["§4.8 Chat", "Room management", "UC-CHAT-06~08", "leave/kick/delete", "ST-CHAT-017~024", "UT-CHAT-007~010", "Must", "Done"],
        ["§4.9 Notification", "List + badge", "UC-NOTIF-01~02", "GET notifications/*", "ST-NOTIF-001~002", "UT-NOTIF-004", "Must", "Done"],
        ["§4.9 Notification", "Merge + realtime", "UC-NOTIF-05", "WS + dispatch", "ST-NOTIF-007~010", "UT-NOTIF-001~003", "Must", "Done"],
        ["§4.10 Trust", "KYC", "UC-TRUST-01~03", "/verifications", "ST-TRUST-001~007", "UT-VERIFY-001~004", "Must", "Done"],
        ["§4.10 Trust", "Report", "UC-TRUST-04~05", "/reports", "ST-TRUST-008~014", "UT-REPORT-001~005", "Must", "Done"],
        ["§4.10 Trust", "Review + Score", "UC-TRUST-06~08", "/reviews, /trust", "ST-TRUST-015~022", "UT-REVIEW/UT-TRUST", "Must", "Done"],
        ["Security", "Auth all endpoints", "All UC", "JWT + @PreAuthorize", "ST-SEC-001", "-", "Must", "Done"],
        ["E2E", "Cross-module", "UC-*", "Full stack", "ST-E2E-001~002", "-", "Must", "Pending test"],
    ]
    write_table(ws, headers, rows, 3)
    set_col_widths(ws, [12, 24, 14, 28, 22, 22, 10, 12])
    first, last = 4, 3 + len(rows)
    add_dropdown(ws, "G", first, last, "M")   # Priority Must/Should
    add_dropdown(ws, "H", first, last, "N")   # Status implement


def sheet_trinh_bay_btl(wb):
    """Sheet trình bày BTL: kỹ thuật/công cụ, test data, vấn đề khó."""
    ws = wb.create_sheet("Ngô Tuấn Anh - Trình bày BTL")
    title_row(ws, "TRÌNH BÀY BTL — Ngô Tuấn Anh | Module: Chat, Notification & Trust/Safety", "F1")

    ws["A2"] = (
        "Phạm vi: RoomieFinder (Spring Boot 3.3 + React Native/Expo). "
        "Nội dung dùng cho slide trình bày cá nhân/nhóm — mô tả cách QA/tester "
        "thiết kế, chuẩn bị và thực thi kiểm thử module realtime + trust."
    )
    ws["A2"].font = Font(italic=True, size=10)
    ws.merge_cells("A2:F2")

    # --- PHẦN 1: KỸ THUẬT & CÔNG CỤ ---
    ws.cell(row=4, column=1, value="PHẦN 1 — KỸ THUẬT & CÔNG CỤ SỬ DỤNG").font = Font(bold=True, size=11)
    ws.merge_cells("A4:F4")
    for c in range(1, 7):
        ws.cell(row=4, column=c).fill = SECTION_FILL

    tools_headers = [
        "STT", "Nhóm", "Kỹ thuật / Công cụ", "Mục đích trong QA",
        "Áp dụng cho module", "Ghi chú thực tế (RoomieFinder)"
    ]
    tools_rows = [
        ["1", "Kiểm thử tĩnh", "SRS/UC Review + Traceability Matrix",
         "Đảm bảo mọi yêu cầu §4.8–§4.10 có UC, test case và API map 1-1 trước khi chạy test.",
         "Chat, Notification, Trust/Safety",
         "Sheet UC + Traceability trong file này; 21 UC, 65 system test, 38 unit test plan."],

        ["2", "Kiểm thử hộp đen", "System Test (Functional + Integration + E2E)",
         "Kiểm tra hành vi end-user qua REST API + WebSocket + mobile app mà không phụ thuộc code nội bộ.",
         "Toàn module",
         "Postman/Newman cho REST; 2 thiết bị/emulator cho chat realtime; ST-E2E-001/002."],

        ["3", "Kiểm thử hộp trắng", "Unit Test — JUnit 5 + Mockito + AssertJ",
         "Verify business rule ở service layer: membership, merge notification, trust score formula, validation.",
         "Backend service layer",
         "ChatServiceImplTest, NotificationServiceImplTest, TrustSafetyServiceImplTest, ChatWebSocketControllerTest."],

        ["4", "Kiểm thử bảo mật", "Security Test (401/403/ownership)",
         "Xác minh JWT, @PreAuthorize, non-member chat, admin-only report/verification, markRead ownership.",
         "Chat, Notification, Admin Trust",
         "ST-SEC-001; ST-CHAT-005/013/014/020/024; ST-NOTIF-004; ST-TRUST-007."],

        ["5", "Kiểm thử biên", "Boundary & Negative Testing",
         "Rating 1–5, trust score 0–100, pagination cursor, empty list, duplicate report/review/verify.",
         "Trust Score, Chat, Report",
         "ST-TRUST-019~021; ST-CHAT-007/008; ST-TRUST-009/010."],

        ["6", "Kiểm thử E2E", "End-to-End cross-module",
         "Luồng Request→Accept→Chat→Notification và Verify→Review→Report→Trust trong 1 phiên test.",
         "Chat + Notification + Trust",
         "ST-E2E-001, ST-E2E-002 — demo chính khi trình bày BTL."],

        ["7", "Mock / Stub", "Mockito @Mock + @InjectMocks",
         "Cô lập service khỏi DB/Redis/WS khi unit test; mock repository projection, AfterCommitExecutor.",
         "Unit test backend",
         "Không cần MySQL khi chạy UT; chạy: mvnw test -Dtest=ChatServiceImplTest,..."],

        ["8", "API Testing", "Postman / Swagger OpenAPI 3",
         "Gọi REST /api/v1/chatrooms, /notifications, /reports, /verifications, /trust; lưu collection + env JWT.",
         "REST endpoints",
         "Swagger UI: springdoc; biến {{accessToken}} trong Postman Environment."],

        ["9", "Realtime Testing", "WebSocket STOMP (@stomp/stompjs + Redis pub/sub)",
         "Test gửi/nhận tin <2s, reconnect, ROOM_DELETED, read receipt broadcast.",
         "Chat, Notification WS",
         "Endpoint: /ws-native; subscribe /topic/chatroom.{id}; queue /user/queue/notifications."],

        ["10", "Mobile Testing", "Expo Go / Android Emulator + expo-notifications",
         "Test badge unread, local push khi offline, Android notification channel.",
         "Notification FE",
         "use-notification-socket.ts, use-global-chat-badge-realtime.ts."],

        ["11", "Quản lý test", "Excel/Google Sheets + Dropdown Data Validation",
         "Traceability, kết quả Pass/Fail, checklist review, code review — chuẩn hóa nộp BTL nhóm.",
         "Tài liệu SQA",
         "File này; sheet ẩn 'Danh mục chọn' cho dropdown Y/N, Pass/Fail."],

        ["12", "CI (khuyến nghị)", "Maven Surefire + GitHub Actions",
         "Tự động chạy unit test mỗi PR; báo pass rate trước merge.",
         "Backend",
         "mvnw test; có thể mở rộng Newman cho API regression."],

        ["13", "Code Review", "Checklist 40 tiêu chí (Security/Business/Performance/FE)",
         "Peer review trước nộp: auth, membership, merge notif, mask CCCD, afterCommit dispatch.",
         "Toàn module",
         "Sheet 'Code Review'; reviewer: Đặng Quân Bảo."],

        ["14", "Log & Debug", "Spring Boot Log + Browser/Metro console",
         "Trace notification dispatch, WS connect/disconnect, Redis publish khi debug fail case.",
         "Debug realtime",
         "Log pattern: 'NEW_MESSAGE notifications: chatRoomId=...'; STOMP debug trong use-chat-socket."],
    ]
    r1_end = write_table(ws, tools_headers, tools_rows, 5)
    set_col_widths(ws, [5, 14, 28, 36, 22, 40])

    # --- PHẦN 2: CHUẨN BỊ DỮ LIỆU KIỂM THỬ ---
    start2 = r1_end + 2
    ws.cell(row=start2, column=1, value="PHẦN 2 — CHUẨN BỊ DỮ LIỆU KIỂM THỬ (TEST DATA)").font = Font(bold=True, size=11)
    ws.merge_cells(f"A{start2}:F{start2}")
    for c in range(1, 7):
        ws.cell(row=start2, column=c).fill = SECTION_FILL

    data_headers = [
        "STT", "Nhóm dữ liệu", "Mô tả chi tiết", "Cách tạo / Seed",
        "Dùng cho test case", "Lưu ý QA (dễ hiểu)"
    ]
    data_rows = [
        ["1", "User accounts (4 role)",
         "User A (post owner), User B (room seeker), User C (intruder), Admin (ROLE_ADMIN).",
         "POST /api/v1/auth/register × 3; gán ADMIN qua DB/seed script; lưu username/password vào Test Data sheet.",
         "ST-CHAT-*, ST-NOTIF-*, ST-TRUST-*, ST-SEC-001",
         "Mỗi user 1 JWT riêng trong Postman env: token_A, token_B, token_C, token_admin."],

        ["2", "Post + Room",
         "Post của A có phòng trọ gắn kèm (capacity, title) để tạo chat room khi accept request.",
         "A tạo Room → A tạo Post link room; ghi postId, roomId, chatRoomId sau accept.",
         "ST-E2E-001, UC-CHAT-01~08",
         "Không có post accepted → danh sách chat rỗng (ST-CHAT-001)."],

        ["3", "Connection Request",
         "Request PENDING từ B→A; sau ACCEPT tạo/gắn ChatRoom và system MEMBER_JOINED.",
         "B POST /requests; A POST accept; verify chatRoomId trong response.",
         "ST-E2E-001, ST-CHAT-025",
         "Tiền điều kiện bắt buộc trước mọi test chat — nếu thiếu sẽ fail 403 NOT_CHATROOM_MEMBER."],

        ["4", "Chat messages",
         "Tin nhắn TEXT từ A/B; system message MEMBER_JOINED/KICKED/ROOM_DELETED.",
         "WS /app/chat.send hoặc seed Message qua accept/leave/kick flows.",
         "ST-CHAT-011~016, ST-NOTIF-007",
         "Cần ít nhất 25 tin để test pagination cursor (ST-CHAT-007/008)."],

        ["5", "Notification seed",
         "Mix REQUEST_RECEIVED, REQUEST_ACCEPTED, NEW_MESSAGE unread để test badge và merge.",
         "Trigger bằng: gửi request, accept, gửi 3 tin liên tiếp cùng room chưa đọc.",
         "ST-NOTIF-002~010",
         "NEW_MESSAGE cùng chatRoomId merge 1 row — phải có tin chưa read (ST-NOTIF-007)."],

        ["6", "FCM token",
         "fcmToken trên User để test push offline.",
         "PUT /api/v1/notifications/fcm-token từ mobile; hoặc update tbl_user.fcm_token.",
         "ST-NOTIF-011, ST-NOTIF-012",
         "User online WS → không push (ST-NOTIF-012); offline mới push."],

        ["7", "Verification KYC",
         "documentNumber, documentImageUrl, selfieImageUrl; trạng thái PENDING/VERIFIED/REJECTED.",
         "POST /verifications; admin review qua Admin API.",
         "ST-TRUST-001~007",
         "Không seed PENDING trùng — test duplicate 409 (ST-TRUST-002)."],

        ["8", "Report data",
         "Report USER và POST với category SCAM, HARASSMENT, …; status PENDING→ACTIONED.",
         "POST /reports; admin GET /reports/admin; PUT admin update.",
         "ST-TRUST-008~014",
         "Mỗi reporter chỉ 1 report/target (ST-TRUST-010)."],

        ["9", "Review data",
         "Review rating 1–5, context ROOMMATE_EXPERIENCE / LANDLORD_EXPERIENCE.",
         "POST /reviews sau khi 2 user đã interact.",
         "ST-TRUST-015~019",
         "Cùng cặp + context chỉ 1 review; khác context được phép (ST-TRUST-018)."],

        ["10", "Trust score baseline",
         "UserTrustScore record; verification VERIFIED (+30), profile fields, actioned reports (-10).",
         "POST /trust/recalculate sau verify/review/report; đọc GET /trust/me breakdown.",
         "ST-TRUST-020~022, ST-E2E-002",
         "Ghi baseline score trước/sau mỗi action để demo trust thay đổi."],

        ["11", "Negative / edge data",
         "Token hết hạn, roomId=999999, rating=0/6, content rỗng, self-report, kick self.",
         "Không seed — tạo tại runtime khi chạy negative test.",
         "ST-CHAT-006/012/021, ST-TRUST-009/019",
         "Negative data tách riêng user/room để không làm bẩn happy-path data."],

        ["12", "Test environment",
         "Backend local :8080; MySQL 8; Redis; FE Expo; JWT secret cấu hình application.yml.",
         "docker-compose hoặc local install; .env FE trỏ API_URL + WS_URL.",
         "Toàn bộ system/E2E test",
         "Ghi rõ env trong Test Result: Local/Staging; ngày chạy + version commit."],
    ]
    r2_end = write_table(ws, data_headers, data_rows, start2 + 1)

    # --- PHẦN 3: VẤN ĐỀ KHÓ ---
    start3 = r2_end + 2
    ws.cell(row=start3, column=1, value="PHẦN 3 — NHỮNG VẤN ĐỀ KHÓ ĐÃ LÀM (CHALLENGES & SOLUTIONS)").font = Font(bold=True, size=11)
    ws.merge_cells(f"A{start3}:F{start3}")
    for c in range(1, 7):
        ws.cell(row=start3, column=c).fill = SECTION_FILL

    challenge_headers = [
        "STT", "Vấn đề / Thách thức", "Nguyên nhân gốc (Root cause)",
        "Giải pháp đã triển khai", "Cách kiểm thử / Verify", "Bài học QA (Senior takeaway)"
    ]
    challenge_rows = [
        ["1", "Chat realtime không đồng bộ giữa 2 thiết bị",
         "WS STOMP cần JWT header; Redis pub/sub bridge giữa các instance; race khi reconnect.",
         "BE: publish Redis chatroom:{id} sau save message; FE: use-chat-socket reconnect 5s + subscribe topic.",
         "ST-CHAT-011: 2 user online, A gửn tin, B nhận <2s; ST-CHAT-026 reconnect.",
         "Realtime test bắt buộc 2 client + log WS; không chỉ test REST."],

        ["2", "Badge unread chat/notification sai số (race condition)",
         "WS event + REST resync cùng lúc; active chat room vẫn tính unread.",
         "FE: use-global-chat-badge-realtime debounce/resync; use-active-chat-store loại room đang mở.",
         "ST-NOTIF-002, ST-CHAT-003: so sánh GET unread-count vs badge UI.",
         "Test concurrency: gửi 3 tin nhanh + mở/đóng room — verify badge ổn định sau 2s."],

        ["3", "NEW_MESSAGE notification spam (1 tin = 1 row)",
         "Mỗi tin chat tạo notification riêng → user bị flood badge.",
         "BE merge unread NEW_MESSAGE theo referenceId=chatRoomId; update body tin mới nhất.",
         "ST-NOTIF-007: 3 tin cùng room → 1 row unread; ST-NOTIF-008: 2 room → 2 row.",
         "Business rule merge phải có test riêng — dễ regress khi sửa NotificationServiceImpl."],

        ["4", "Read receipt (seen) không realtime cho người gửi",
         "Mark seen khi GET messages nhưng sender không thấy cập nhật.",
         "BE broadcast MessageResponse qua Redis sau save seenBy; FE listen WS topic.",
         "ST-CHAT-009: B mở room → A thấy status SEEN realtime.",
         "Read receipt là implicit behavior — cần test integration, không thấy qua REST alone."],

        ["5", "Member kick/leave nhưng owner mất room",
         "Cancel request sai logic khiến owner cũng bị remove khỏi membership.",
         "Leave chỉ cancel request của sender; owner không được leave; kick chỉ owner.",
         "ST-CHAT-017~022: owner leave → 401; kick success → victim 403.",
         "Authorization matrix (owner/member/intruder) test từng action riêng."],

        ["6", "System message machine-readable hiển thị xấu trên list chat",
         "DB lưu MEMBER_KICKED:id|user|humanLine nhưng UI cần human line.",
         "BE chatListPreviewFromStoredContent(); FE chat-system-message.ts parse.",
         "ST-CHAT-025: lastMessagePreview = human line, không lộ payload.",
         "Test cả API preview lẫn UI — contract giữa BE storage và FE display."],

        ["7", "Trust score không cập nhật sau verify/review/report",
         "Recalculate trong transaction gốc gây dirty read / rollback side effect.",
         "AfterCommitExecutor: recalc trust sau commit; async an toàn.",
         "ST-TRUST-005, ST-E2E-002: approve verify → +30; ACTIONED report → -10.",
         "Side-effect cross-module luôn test E2E + verify afterCommit được gọi (UT mock)."],

        ["8", "CCCD lộ plaintext qua API",
         "Verification response trả full document number — rủi ro privacy.",
         "Mask 0301****6789; admin mới thấy ảnh selfie; user chỉ thấy status.",
         "ST-TRUST-001: GET /verifications/me không lộ full CCCD.",
         "Security test data privacy tách khỏi functional test."],

        ["9", "Duplicate report/review/verification gây data inconsistency",
         "Thiếu unique constraint business rule ở application layer.",
         "existsByReporter+target; existsByReviewer+reviewee+context; block PENDING/VERIFIED.",
         "ST-TRUST-002/010/017: lần 2 → 409 CONFLICT.",
         "Negative duplicate test mandatory cho mọi 'submit once' feature."],

        ["10", "Admin API user thường truy cập được",
         "Thiếu @PreAuthorize hasRole ADMIN trên report/verification admin.",
         "Admin endpoints tách path /admin; role check 403.",
         "ST-TRUST-007: user role → 403 Forbidden.",
         "Security test role matrix: USER vs ADMIN cho từng endpoint."],

        ["11", "Post scam không bị flag dù nhiều report",
         "Risk score chỉ lưu DB không trigger khi admin ACTIONED.",
         "adminUpdate ACTIONED POST → calculatePostRiskScore; scamFlag nếu risk≥0.6.",
         "ST-TRUST-013: nhiều actioned report → post.scamFlagged=true.",
         "Trust/Safety cần test cả USER penalty lẫn POST risk — 2 nhánh khác nhau."],

        ["12", "Unit test khó vì @Transactional + AfterCommit + Redis",
         "Service gắn chặt infrastructure; test integration nặng.",
         "JUnit5 + Mockito isolate service; mock AfterCommitExecutor, Redis, repositories.",
         "UT-CHAT-006: verify afterCommit.execute; 38 UT plan trong sheet Unit Test.",
         "Senior QA: pyramid — nhiều UT business rule, ít E2E, E2E cover critical path."],

        ["13", "Google Sheet nhóm không mở được (permission)",
         "File share chưa cấp quyền Editor cho email sinh viên.",
         "Làm local Excel + import Drive cá nhân; nhờ trưởng nhóm share Editor.",
         "Checklist F1 trong sheet Checklist Review.",
         "Quản lý tài liệu QA cũng là rủi ro delivery — có backup local."],
    ]
    write_table(ws, challenge_headers, challenge_rows, start3 + 1)

    # Tóm tắt trình bày (slide gợi ý)
    start4 = start3 + 2 + len(challenge_rows) + 1
    ws.cell(row=start4, column=1, value="GỢI Ý SLIDE TRÌNH BÀY (5–7 phút)").font = Font(bold=True, size=11)
    ws.merge_cells(f"A{start4}:F{start4}")
    slide_headers = ["Slide", "Tiêu đề", "Nội dung chính (bullet nói miệng)"]
    slide_rows = [
        ["1", "Module & phạm vi",
         "Chat realtime + Notification + Trust/Safety; 21 UC; backend Spring Boot, FE Expo."],
        ["2", "Kỹ thuật & công cụ",
         "System/Unit/Security/E2E test; JUnit5+Mockito; Postman; WS STOMP; Excel traceability."],
        ["3", "Chuẩn bị test data",
         "4 users + post + request accept + JWT env; seed notification/trust scenarios."],
        ["4", "Demo E2E",
         "Accept request → chat → notification merge → seen; verify trust sau KYC/report."],
        ["5", "Vấn đề khó",
         "Chọn 2–3: merge notification, read receipt realtime, trust afterCommit."],
        ["6", "Kết quả",
         "Pass rate system test; 38 unit tests; code review checklist; lessons learned."],
    ]
    write_table(ws, slide_headers, slide_rows, start4 + 1)
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 55
    ws.freeze_panes = "A6"


def main():
    wb = Workbook()
    wb.remove(wb.active)
    create_lists_sheet(wb)  # sheet ẩn — phải tạo trước khi gắn dropdown
    sheet_huong_dan(wb)
    sheet_uc(wb)
    sheet_system_test(wb)
    sheet_unit_test(wb)
    sheet_evidence_guide(wb)
    sheet_test_result(wb)
    sheet_code_review(wb)
    sheet_checklist(wb)
    sheet_traceability(wb)
    sheet_trinh_bay_btl(wb)
    wb.save(OUTPUT)
    print("OK")


if __name__ == "__main__":
    main()
