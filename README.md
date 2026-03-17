# ⚡ VTD SmartHome – Smart Contract Tool v3.2

Công cụ tạo hợp đồng tự động bằng **Python + Microsoft Word + PDF**, giúp điền thông tin nhanh chóng, xuất file và ghép PDF chỉ với một lần click.

---

## 🚀 Giới thiệu

**VTD SmartHome Contract Tool** là ứng dụng desktop sử dụng `tkinter` giúp:

- Tự động điền dữ liệu vào file Word mẫu
- Xuất file PDF hợp đồng
- Ghép nhiều file PDF thành một file hoàn chỉnh
- Giữ lại file Word để chỉnh sửa sau

👉 Phù hợp cho:
- Công ty thi công, smart home
- Sale / Admin làm hợp đồng
- Tự động hóa quy trình giấy tờ

---

## ✨ Tính năng chính

- ✅ Fill dữ liệu vào file `.doc/.docx` bằng Word COM
- ✅ Tự động convert Word → PDF
- ✅ Ghép PDF (bìa + hợp đồng + phụ lục)
- ✅ Giữ file `.doc` sau khi tạo (không xóa)
- ✅ Tự động:
  - Format tiền VNĐ
  - Chuyển số → chữ tiếng Việt
  - Tính toán % thanh toán
- ✅ Giao diện UI đẹp (dark mode)

---

## 🖥️ Demo luồng xử lý

```text
Nhập thông tin → Fill Word → Xuất PDF → Ghép PDF → Hoàn tất
```

---

## 📦 Cài đặt

### 1. Clone project

```bash
git clone https://github.com/your-username/vtd-smarthome-contract.git
cd vtd-smarthome-contract
```

### 2. Cài thư viện

```bash
pip install pywin32 PyPDF2
```

---

## ⚠️ Yêu cầu hệ thống

- Windows (bắt buộc)
- Đã cài Microsoft Word
- Python 3.8+

---

## 📁 Cấu trúc project

```bash
.
├── main.py                # File chạy chính
├── HD_Mau.doc            # File hợp đồng mẫu
├── output/               # Thư mục chứa file xuất
└── README.md
```

---

## ⚙️ Cấu hình

Trong code:

```python
DEFAULT_SOURCE_DOC = r"D:\TU_VTD_SMART_HOME\HD_Mau.doc"
DEST_FOLDER = r"D:\TU_VTD_SMART_HOME\HD"
```

👉 Bạn cần sửa lại đường dẫn phù hợp máy của mình.

---

## 🧠 Cách hoạt động

### 1. Fill Word

Sử dụng COM của Microsoft Word:

```python
win32com.client.Dispatch("Word.Application")
```

→ Tìm & thay thế nội dung trong file `.doc`

---

### 2. Convert PDF

```python
doc.SaveAs2(..., FileFormat=17)
```

→ Xuất PDF trực tiếp từ Word

---

### 3. Merge PDF

```python
from PyPDF2 import PdfMerger
```

→ Ghép:
- Trang bìa
- Hợp đồng
- File phụ lục

---

## 💡 Tính năng thông minh

### 🔢 Chuyển số → chữ

Ví dụ:

```text
250000000 → Hai trăm năm mươi triệu đồng
```

---

### 💰 Tính toán thanh toán

```text
Giá trị hợp đồng × % → Đợt thanh toán
```

---

## 🛠️ Công nghệ sử dụng

- Python
- Tkinter (GUI)
- PyWin32 (Word Automation)
- PyPDF2 (PDF Processing)

---

## 🚧 Hạn chế

- Chỉ chạy trên Windows
- Phụ thuộc Microsoft Word
- Không hỗ trợ Mac/Linux

---

## 🔮 Hướng phát triển

- [ ] Xuất Excel báo cáo
- [ ] Lưu lịch sử hợp đồng
- [ ] Tích hợp database
- [ ] Build file `.exe`
- [ ] Upload cloud (Google Drive)

---

## 👨‍💻 Tác giả

**Ngoc Tu**  
AI Developer / Smart Home Engineer  

---

## 📄 License

MIT License

---

## ⭐ Ủng hộ

Nếu bạn thấy project hữu ích:

👉 Hãy ⭐ repo để ủng hộ nhé!
