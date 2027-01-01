# AutoCAD MCP Server

Kết nối Claude Desktop (và các MCP client khác) với AutoCAD trên Windows, điều khiển AutoCAD bằng ngôn ngữ tự nhiên qua Model Context Protocol.

## Tính năng chính

- **Kết nối AutoCAD** qua COM automation (pywin32) — compatible AutoCAD 2000+ (bao gồm AutoCAD 2022 của bạn)
- **Xem thông bản vẽ**: tên file, đường dẫn, số layer, số entity, layer hiện tại
- **Truy vấn entity**: danh sách tất cả entities, grouped theo layer, với tọa độ và thuộc tính
- **Tạo đối tượng**: line, circle, rectangle, arc, text
- **Tạo cấu trúc**: wall, door, window, room (tự động gán layer phù hợp)
- **Quản lý layer**: tạo layer, set layer hiện tại
- **Xoá/sửa**: xoá theo handle/layer/type/màu, đổi màu, undo, zoom extents

## Yêu cầu hệ thống

- Windows 10/11
- AutoCAD đã cài đặt (phiên bản 2000+ có hỗ trợ COM) — bạn đang dùng **AutoCAD 2022**
- Python 3.8+ (máy của bạn: Python 3.14)
- Claude Desktop (để sử dụng qua MCP)

## Cài đặt trên máy tính này

### Bước 1: Clone hoặc tải mã về

Nếu bạn đã có Git:

```powershell
git clone https://github.com/<ban-than>/autocad-mcp.git
cd autocad-mcp
```

Hoặc sao chép toàn bộ thư mục `D:\autocad-mcp` vào một vị trí bạn muốn (ví dụ `C:\autocad-mcp`).

### Bước 2: Cài đặt Python dependencies

Mở PowerShell (hoặc CMD) với quyền Administrator, chạy:

```powershell
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

Kiểm tra thư viện đã cài:

```powershell
python -c "import win32com.client; import mcp; print('Thư viện OK')"
```

### Bước 3: Mở AutoCAD

Trước khi Claude kết nối, hãy **mở AutoCAD 2022** và mở một bản vẽ (hoặc để trắng). MCP server sẽ kết nối đến AutoCAD đang chạy.

### Bước 4: Cấu hình Claude Desktop

Tìm file cấu hình Claude Desktop:

- Windows: `%APPDATA%\Claude\claude_desktop_config.json`
- Đường dẫn thường là: `C:\Users\MSI\AppData\Roaming\Claude\claude_desktop_config.json`

Mở file đó (nếu chưa có hãy tạo mới) và thêm đoạn sau. **Thay đường dẫn python và server.py cho đúng máy bạn**:

```json
{
  "mcpServers": {
    "autocad-mcp": {
      "command": "C:\\Users\\MSI\\AppData\\Local\\Programs\\Python\\Python314\\python.exe",
      "args": ["C:\\autocad-mcp\\server.py"],
      "env": {}
    }
  }
}
```

Lưu file, sau đó **khởi động lại Claude Desktop** (tắt hoàn toàn, bao gồm cả biểu tượng khay hệ thống, rồi mở lại).

### Bước 5: Kiểm tra kết nối

Trong Claude Desktop, hãy gõ:

> "Kiểm tra bản vẽ AutoCAD hiện đang mở, hãy cho tôi biết tên file và số lượng entity."

Nếu kết nối thành công, Claude sẽ sử dụng tool `get_drawing_info` và trả về thông tin bản vẽ.

## Sử dụng qua Claude Desktop

Sau khi cấu hình xong, bạn có thể yêu cầu Claude điều khiển AutoCAD bằng tiếng Việt, ví dụ:

- "Tạo một đường thẳng từ (0,0) đến (100,50) màu đỏ"
- "Vẽ hình tròn tâm (200,200) bán kính 30"
- "Tạo một phòng 10x8 mét, đặt tên là Phòng khách"
- "Hãy liệt kê tất cả layer trong bản vẽ hiện tại"
- "Xoá tất cả đối tượng màu đỏ"
- "Phóng to toàn bộ bản vẽ (zoom extents)"

## Cài đặt an toàn từ GitHub

Mã nguồn này được lưu trữ trên GitHub. Để cài đặt lại trên máy khác (hoặc sau khi cài lại hệ thống):

1. Tải mã từ GitHub: `git clone https://github.com/<ban-than>/autocad-mcp.git`
2. Cài Python 3.8+ (khuyên dùng Microsoft Store hoặc python.org)
3. Chạy `python -m pip install -r requirements.txt`
4. Mở AutoCAD, cấu hình Claude Desktop như ở Bước 4
5. Khởi động lại Claude Desktop

## Lưu ý bảo mật

- MCP server này có quyền **ghi/sửa/xoá** bản vẽ AutoCAD của bạn. Hãy chỉ kết nối với các AI client bạn tin cậy.
- Tool `delete_all_entities` yêu cầu `confirm: true` để tránh xoá nhầm.
- Luwn lưu bản vẽ trước khi thực hiện các thao tác ghi lớn.

## Cấu trúc thư mục

```
autocad-mcp/
├── server.py              # MCP server (chạy qua stdio)
├── requirements.txt       # Thư viện Python cần cài
├── .gitignore             # Git ignore
├── claude_desktop_config.example.json  # Mẫu cấu hình Claude Desktop
└── README.md              # Tài liệu này
```

## Giấy phép

Dự án này không liên kết với Autodesk. AutoCAD là thương hiệu của Autodesk, Inc. Bạn cần có giấy phép AutoCAD hợp lệ để sử dụng.
