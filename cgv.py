import httpx
from bs4 import BeautifulSoup
import ssl
import json
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment

# --- BƯỚC 1: Thiết lập SSL context ---
ctx = ssl.create_default_context()
ctx.set_ciphers("DEFAULT@SECLEVEL=1")

# --- BƯỚC 2: Chuẩn bị thông tin POST ---
url = "https://www.cgv.vn/default/cinemas/product/ajaxschedule/"
headers = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
    "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
    "X-Requested-With": "XMLHttpRequest",
    "Referer": "https://www.cgv.vn/default/cinemas/"
}

# Ngày hôm nay (định dạng yyyyMMdd)

day = input("📅 Nhập ngày (định dạng yyyymmdd), để trống để lấy hôm nay: ").strip()
if not day:
    day = datetime.now().strftime("%Y%m%d")  # nếu không nhập -> lấy hôm nay

# Chuyển thành định dạng đẹp
today_pretty = datetime.strptime(day, "%Y%m%d").strftime("%d/%m/%Y")


# ID rạp cố định (ví dụ: Vincom Bà Triệu) — nếu muốn crawl nhiều rạp thật sự thì cần thêm bước lấy danh sách ID
data = {
    "id": "25014900",  # Nếu cần, bạn có thể thay đổi ID khác ở đây
    "dy": day
}

# --- BƯỚC 3: Gửi POST và phân tích HTML ---
with httpx.Client(verify=ctx) as client:
    response = client.post(url, headers=headers, data=data)

    if response.status_code != 200 or not response.text.strip():
        print(f"[❌] Lỗi: Không nhận được dữ liệu hợp lệ (status {response.status_code})")
        exit()

    soup = BeautifulSoup(response.text, "html.parser")
    all_sites = soup.select("div.site.sitecgv")

    if not all_sites:
        print("[⚠️] Không tìm thấy dữ liệu lịch chiếu.")
        print(response.text[:500])
        exit()

    results = []

    for site in all_sites:
        rạp = site.select_one("div.site h3")
        phòng = site.select_one("div.cinema h4")
        giờ = site.select("ul.tab-showtime li.item span")

        if not rạp or not giờ:
            continue

        ten_rap = rạp.get_text(strip=True)
        showtimes = [g.get_text(strip=True) for g in giờ]

        results.append({
            "cinema": ten_rap,
            "room": phòng.get_text(strip=True) if phòng else "",
            "showtimes": showtimes
        })

# --- BƯỚC 4: Hiển thị kết quả và lưu Excel ---
if results:
    # Hiển thị kết quả ra màn hình
    #for r in results:
    #   print(f"\n🎬 Rạp: {r['cinema']}")
    #   print(f"🏢 Phòng: {r['room']}")
    #   print("🕒 Giờ chiếu:", ", ".join(r['showtimes']))
    
    print(f"\n✅ Lấy lịch chiếu ngày {today_pretty} thành công!")

    # Lưu vào Excel
    wb = Workbook()
    ws = wb.active
    safe_title = f"Lịch chiếu {today_pretty.replace('/', '-')}"
    ws.title = safe_title

    # Tiêu đề
    headers = ["Tên Rạp", "Phòng Chiếu", "Giờ Chiếu"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    # Ghi dữ liệu
    for r in results:
        cinema = r['cinema']
        room = r['room']
        showtimes = ", ".join(r['showtimes'])
        ws.append([cinema, room, showtimes])

    # Auto-fit cột
    for col in ws.columns:
        max_length = max(len(str(cell.value)) if cell.value else 0 for cell in col)
        ws.column_dimensions[col[0].column_letter].width = max_length + 5

    # Lưu file
    filename = f"lich_chieu_CGV_{day}.xlsx"
    wb.save(filename)
    print(f"📁 Đã lưu lịch chiếu vào file: {filename}")
else:
    print(f"[⚠️] Không tìm thấy dữ liệu lịch chiếu trong ngày {today}.")
