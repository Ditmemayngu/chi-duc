# -*- coding: utf-8 -*-
"""
Build Bugwang quotation Excel file with integrated AI Quality Control (phase 2).
Based on original pricing sheet + VTI Solutions' 4-pillar AI+IoT QC framework:
  1. AI Camera + Computer Vision
  2. Smart Sensors & Actuators
  3. SCADA + PLC
  4. IoT Edge Platform
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = Workbook()

# ---------- Styles ----------
thin = Side(border_style="thin", color="888888")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

fill_title      = PatternFill("solid", fgColor="1F4E78")
fill_section    = PatternFill("solid", fgColor="2E75B6")
fill_subsection = PatternFill("solid", fgColor="9DC3E6")
fill_ai_section = PatternFill("solid", fgColor="C65911")
fill_ai_sub     = PatternFill("solid", fgColor="F4B183")
fill_alt        = PatternFill("solid", fgColor="FFF2CC")
fill_total      = PatternFill("solid", fgColor="A9D08E")
fill_note       = PatternFill("solid", fgColor="FCE4D6")

font_title      = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
font_section    = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
font_header     = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
font_body       = Font(name="Calibri", size=10)
font_alt        = Font(name="Calibri", size=10, italic=True, color="7F6000")

align_wrap   = Alignment(wrap_text=True, vertical="center", horizontal="left")
align_center = Alignment(wrap_text=True, vertical="center", horizontal="center")
align_right  = Alignment(wrap_text=True, vertical="center", horizontal="right")


# ============================================================
# SHEET 1
# ============================================================
ws = wb.active
ws.title = "BÁO GIÁ ĐẦY ĐỦ"

widths = [6, 16, 42, 38, 42, 6, 16, 18, 38]
for i, w in enumerate(widths, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w

row = 1
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
c = ws.cell(row=row, column=1,
            value="BÁO GIÁ CHI TIẾT – HỆ THỐNG BĂNG TẢI BUGWANG + AI QUALITY CONTROL (GIAI ĐOẠN 1 + 2)")
c.fill = fill_title; c.font = font_title; c.alignment = align_center
ws.row_dimensions[row].height = 28
row += 1

ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
c = ws.cell(row=row, column=1,
            value="Tích hợp 4 trụ cột AI+IoT QC theo framework VTI Solutions: "
                  "(1) Camera AI + Computer Vision · (2) Smart Sensors · (3) SCADA/PLC · (4) IoT Edge Platform")
c.fill = fill_note; c.font = Font(italic=True, size=10); c.alignment = align_center
ws.row_dimensions[row].height = 22
row += 1

headers = ["STT", "Mã SP", "Công Dụng / Tối Ưu Hóa", "Hạng Mục / Linh Kiện",
           "Thông Số Kỹ Thuật", "SL", "Đơn Giá (₫)", "Thành Tiền (₫)",
           "Ghi Chú / Nguồn Tham Khảo"]
for col, h in enumerate(headers, start=1):
    c = ws.cell(row=row, column=col, value=h)
    c.fill = fill_section; c.font = font_header
    c.alignment = align_center; c.border = border
ws.row_dimensions[row].height = 30
row += 1


def write_section(title, color=fill_section):
    global row
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
    c = ws.cell(row=row, column=1, value=title)
    c.fill = color; c.font = font_section; c.alignment = align_wrap
    ws.row_dimensions[row].height = 22
    row += 1


def write_item(stt, code, purpose, item, spec, qty, unit_price, note, alt=None):
    global row
    total = qty * unit_price if (qty and unit_price) else None
    data = [stt, code, purpose, item, spec, qty, unit_price, total, note]
    for col, v in enumerate(data, start=1):
        c = ws.cell(row=row, column=col, value=v)
        c.font = font_body; c.border = border
        if col in (3, 4, 5, 9):
            c.alignment = align_wrap
        elif col in (6,):
            c.alignment = align_center
        elif col in (7, 8):
            c.alignment = align_right
            c.number_format = '#,##0'
        else:
            c.alignment = align_center
    ws.row_dimensions[row].height = 60
    row += 1
    if alt:
        a_code, a_purpose, a_item, a_spec, a_note = alt
        data = ["", a_code, a_purpose, a_item, a_spec, "", "", "", a_note]
        for col, v in enumerate(data, start=1):
            c = ws.cell(row=row, column=col, value=v)
            c.font = font_alt; c.fill = fill_alt; c.border = border
            if col in (3, 4, 5, 9):
                c.alignment = align_wrap
            else:
                c.alignment = align_center
        ws.row_dimensions[row].height = 50
        row += 1
    return total


totals = {"phaseA_F": 0, "phaseG_J": 0}


# ======================= PHASE 1 =======================
write_section("GIAI ĐOẠN 1 – HẠ TẦNG BĂNG TẢI TỰ ĐỘNG (NỀN TẢNG CHO AI QC)")

write_section("A  |  CẤU TRÚC KHUNG VÀ BĂNG TẢI CHÍNH (3 ĐOẠN BĂNG KẾT NỐI 4 MÁY)", fill_subsection)
totals["phaseA_F"] += write_item(
    "A1", "BT-INOX-01",
    "GIẢM DOWNTIME: Kết nối Máy 1→2, loại bỏ thời gian vận chuyển thủ công. Phôi chạy thẳng liên tục.",
    "Băng tải con lăn inox kết nối Máy 1→Máy 2",
    "Khổ 600mm, dài 3m, tải 200kg, khung inox 304, con lăn Ø60",
    1, 55_000_000, "Titan Vina / Sukavina – dòng cơ khí cơ bản",
    alt=("A1-ALT", "Đạt cùng mục tiêu giảm downtime, tiết kiệm ~65%. Phù hợp phôi nhẹ ≤80kg.",
         "PA tiết kiệm: Băng tải PVC khổ 600mm",
         "Khổ 600mm, dài 3m, khung thép sơn, dây PU dày 2mm",
         "Minhmotor / Sukavina – tiết kiệm ~65%"))
totals["phaseA_F"] += write_item(
    "A2", "BT-INOX-02",
    "GIẢM DOWNTIME: Kết nối Máy 2→3. Dài 4m duy trì dòng chảy sản xuất liên tục.",
    "Băng tải con lăn inox kết nối Máy 2→Máy 3",
    "Khổ 600mm, dài 4m, tải 200kg, khung inox 304, con lăn Ø60",
    1, 65_000_000, "Titan Vina – giá tham khảo theo chiều dài",
    alt=("A2-ALT", "Đạt mục tiêu tương đương, tiết kiệm ~62%.",
         "PA tiết kiệm: Băng tải PVC khổ 600mm, dài 4m",
         "Khung thép sơn, dây PVC xanh, tải ≤80kg",
         "Minhmotor – 4m custom ~25tr"))
totals["phaseA_F"] += write_item(
    "A3", "BT-INOX-03",
    "GIẢM DOWNTIME + NỀN TẢNG AI QC: Đoạn cuối → trạm kiểm định. Có nắp đậy giữ bề mặt phôi sạch cho camera AOI.",
    "Băng tải con lăn inox kết nối Máy 3→Trạm QC Final",
    "Khổ 600mm, dài 3m, tải 200kg, con lăn inox, có nắp đậy bảo vệ",
    1, 58_000_000, "Titan Vina / Hà Anh – có mái che tránh phoi bám",
    alt=("A3-ALT", "Xích nhựa chịu dầu – phù hợp môi trường có coolant.",
         "PA tiết kiệm: Băng tải xích nhựa modular khổ 500mm",
         "Xích modular PP, tải ≤150kg, dài 3m",
         "Minhmotor / Việt Phát – ~28tr"))
totals["phaseA_F"] += write_item(
    "A4", "GIO-CHAN-01",
    "HẠ TẦNG ALIGNMENT: Giữ băng tải đồng bộ độ cao miệng máy CNC. Sai alignment → phôi lệch → hỏng sản phẩm.",
    "Chân đỡ điều chỉnh độ cao (leveling feet)",
    "Inox 304, chịu tải 500kg/chân, điều chỉnh ±50mm",
    24, 150_000, "Phụ kiện tiêu chuẩn – sẵn kho nội địa",
    alt=("A4-ALT", "Thép mạ kẽm đủ chịu tải, tiết kiệm 60%.",
         "PA tiết kiệm: Chân đỡ thép mạ kẽm M16",
         "Thép mạ kẽm, chịu tải 400kg/chân, điều chỉnh ±40mm",
         "Kho thiết bị HN – tiết kiệm 60%"))

write_section("B  |  HỆ THỐNG TRUYỀN ĐỘNG (ĐỘNG CƠ + HỘP GIẢM TỐC + BIẾN TẦN)", fill_subsection)
totals["phaseA_F"] += write_item(
    "B1", "MOT-0.75kW",
    "LINH KIỆN CỐT LÕI: Kéo băng tải liên tục. Không có motor = không có dây chuyền tự động.",
    "Động cơ điện 3 pha 0.75kW",
    "Siemens 1LE1001, IP55, IE2, 380V/50Hz, 1400rpm",
    3, 2_800_000, "Minhmotor – Siemens 0.75kW ~2.7–2.9tr (10/2025)",
    alt=("B1-ALT", "Motor Malaysia IE2 – hiệu suất tương đương, tiết kiệm ~57%.",
         "PA tiết kiệm: Motor Motology Malaysia 0.75kW IE2",
         "0.75kW, IP55, IE2, 380V, CO/CQ đầy đủ",
         "Minhmotor – tiết kiệm ~57%"))
totals["phaseA_F"] += write_item(
    "B2", "GRT-NMRV63",
    "ĐIỀU CHỈNH TỐC ĐỘ: Giảm từ 1400rpm xuống ~10–20 m/phút phù hợp tốc độ băng tải.",
    "Hộp giảm tốc trục vít NMRV size 63 – 1/30",
    "NMRV63, ratio 1/30, đầu ra 47rpm, mô-men 80Nm, nhôm đúc",
    3, 3_000_000, "Minhmotor – NMRV63 gắn 0.75kW: 2–4tr",
    alt=("B2-ALT", "NMRV63 Trung Quốc – cùng ratio, tiết kiệm 50%.",
         "PA tiết kiệm: Hộp giảm tốc NMRV63 TQ (Guomao/Dolin)",
         "NMRV63, ratio 1/30, nhôm",
         "Namphuongviet – TQ size 63 ~1.5tr"))
totals["phaseA_F"] += write_item(
    "B3", "VFD-0.75kW",
    "LINH HOẠT NHỊP SẢN XUẤT: Điều chỉnh tốc độ băng theo nhịp máy CNC → tránh bottleneck.",
    "Biến tần điều tốc 0.75kW",
    "Invt/Delta VFD 0.75kW, 3P 380V, màn hình LED, IP20",
    3, 1_800_000, "Invt GD10 ~1.5–2tr; Delta ~2–3tr",
    alt=("B3-ALT", "LS Electric Hàn Quốc – chất lượng tốt, tiết kiệm ~33%.",
         "PA tiết kiệm: Biến tần Shihlin/LS 0.75kW",
         "0.75kW, 3P 380V, IP20",
         "LS Electric / Shihlin – chất lượng tốt, giá mềm"))

write_section("C  |  HỆ THỐNG ĐIỆN ĐIỀU KHIỂN PLC & TỦ ĐIỆN", fill_subsection)
totals["phaseA_F"] += write_item(
    "C1", "PLC-S7-1200",
    "NÃO BỘ HỆ THỐNG: Điều phối logic băng tải, đọc cảm biến, xử lý an toàn. Nền tảng tích hợp AI QC.",
    "PLC Siemens S7-1200 CPU 1214C",
    "14DI/10DO/2AI, Ethernet, Profinet, rack DIN",
    1, 12_000_000, "Siemens VN – S7-1214C chính hãng ~12–14tr",
    alt=("C1-ALT", "Mitsubishi FX5U – phổ biến VN, dễ thay, tiết kiệm ~37%.",
         "PA tiết kiệm: PLC Mitsubishi FX5U-32MT/ES",
         "32 I/O, Ethernet built-in, GX Works3",
         "FX5U phổ biến VN, giá ~6–8tr"))
totals["phaseA_F"] += write_item(
    "C2", "HMI-KTP700",
    "GIÁM SÁT TRỰC QUAN: Operator thấy ngay trạng thái, cảnh báo lỗi → giảm downtime.",
    'Màn hình cảm ứng HMI 7" Siemens KTP700 Basic',
    "7 inch TFT 800×480, Profinet, IP65",
    1, 8_500_000, "Siemens VN – KTP700 Basic ~8–9tr",
    alt=("C2-ALT", "Weintek cMT-iV5 – giao diện tốt, tiết kiệm ~59%.",
         'PA tiết kiệm: HMI 7" Weintek cMT-iV5',
         '7" TFT 800×480, Ethernet, IP65, EasyBuilder miễn phí',
         "Weintek/Maple phổ biến VN, ~3–4tr"))
totals["phaseA_F"] += write_item(
    "C3", "TU-DIEN-01",
    "AN TOÀN & BẢO TRÌ: Tập trung đầu mối điện, bảo vệ IP54. Dễ troubleshoot.",
    "Tủ điện điều khiển tổng",
    "Tủ thép 800×600×300mm, IP54, thanh cái, breaker, relay, đèn báo",
    1, 15_000_000, "Gia công VN – tủ điện hoàn chỉnh + đi dây ~12–18tr")
totals["phaseA_F"] += write_item(
    "C4", "SENSOR-PROX",
    "PHÁT HIỆN PHÔI: Xác nhận có/không phôi → PLC điều phối chạy/dừng. NỀN TẢNG AI QC: trigger camera chụp ảnh.",
    "Cảm biến tiệm cận inductive",
    "PNP, 12–24VDC, Sn=8mm, M18, dây 2m",
    12, 250_000, "Autonics PR18, Omron E2E – ~200–300k/cái",
    alt=("C4-ALT", "Sick/Ifm châu Âu chính hãng qua kho VN, tiết kiệm ~40%.",
         "PA tiết kiệm: Cảm biến Sick/Ifm thay thế",
         "PNP, M18, Sn=8mm, IP67",
         "Sick IME18 / Ifm IF5931 ~150k/cái"))
totals["phaseA_F"] += write_item(
    "C5", "ESTOP-SAFETY",
    "AN TOÀN BẮT BUỘC: Dừng khẩn cấp <0.5s. Bắt buộc ISO 13849. Cần cho chứng nhận Samsung tier-1/2.",
    "Nút dừng khẩn cấp E-Stop + hệ thống relay an toàn",
    "Schneider XB4BS8445 + Pilz PNOZ relay an toàn Cat.3",
    4, 1_200_000, "An toàn lao động – bắt buộc ISO 13849")

write_section("D  |  HỆ THỐNG BUFFER & CHUYỂN HƯỚNG GIỮA MÁY", fill_subsection)
totals["phaseA_F"] += write_item(
    "D1", "BUFFER-STATION",
    "CHỐNG BOTTLENECK: Giữ phôi chờ khi máy CNC đang gia công → không dừng băng → throughput liên tục.",
    "Trạm buffer phôi – bàn lăn con lăn tự do",
    "600×800mm, con lăn thép mạ kẽm Ø50, tải 300kg",
    3, 3_500_000, "Sukavina/Minhmotor – ~3–5tr/trạm")
totals["phaseA_F"] += write_item(
    "D2", "DIVERT-90DEG",
    "LINH HOẠT PHÂN LOẠI: Chuyển phôi sang nhánh rework/QC không dừng dây chuyền. KẾT NỐI AI QC giai đoạn 2.",
    "Bộ chuyển hướng 90° (pop-up wheel diverter)",
    "Điều khiển khí nén, góc 90°, tải max 50kg/phôi",
    1, 8_000_000, "Titan Vina – ~6–10tr tùy tải",
    alt=("D2-ALT", "Ray cố định – phù hợp layout tuyến tính, tiết kiệm 81%.",
         "PA tiết kiệm: Chuyển hướng bằng guide rail cố định",
         "Ray dẫn inox cố định – phù hợp phôi nhỏ",
         "Gia công nội địa – tiết kiệm ~80%"))
totals["phaseA_F"] += write_item(
    "D3", "AIR-COMPRESSOR",
    "HỖ TRỢ 2 MỤC TIÊU: (1) Cấp khí diverter; (2) Air blast thổi phoi/bụi trước trạm QC → bề mặt sạch cho camera AI.",
    "Máy nén khí mini",
    "2HP, 8 bar, 50L bình, Silent 65dB, 220V",
    1, 8_500_000, "Fusheng/Puma 2HP ~7–10tr")

write_section("E  |  LẮP ĐẶT, COMMISSIONING & ĐÀO TẠO (Giai đoạn 1)", fill_subsection)
totals["phaseA_F"] += write_item(
    "E1", "INSTALL-MECH",
    "TRIỂN KHAI ĐÚNG CHUẨN: Alignment chính xác miệng máy CNC. Sai → phôi lệch → defect tăng.",
    "Nhân công lắp đặt cơ khí + alignment",
    "Kỹ sư cơ khí + thợ hàn, 5 ngày × 3 người",
    1, 15_000_000, "Nhân công HN/HCM 2025")
totals["phaseA_F"] += write_item(
    "E2", "INSTALL-ELEC",
    "TỰ ĐỘNG HÓA THẬT SỰ: Lập trình PLC logic dây chuyền.",
    "Nhân công đi dây + lập trình PLC cơ bản",
    "Kỹ sư điện + lập trình viên, 4 ngày × 2 người",
    1, 12_000_000, "Bao gồm lập trình vận hành + test chạy thử")
totals["phaseA_F"] += write_item(
    "E3", "COMMISSION",
    "XÁC NHẬN MỤC TIÊU: Test full-load đảm bảo hệ thống đạt throughput cam kết.",
    "Chạy thử nghiệm tổng thể (Commissioning)",
    "2 ngày full-load test, chỉnh tốc độ/sensor/an toàn",
    1, 5_000_000, "")
totals["phaseA_F"] += write_item(
    "E4", "TRAINING",
    "BỀN VỮNG DÀI HẠN: Kỹ thuật viên tự bảo trì. Sẵn sàng tích hợp AI QC giai đoạn 2.",
    "Đào tạo vận hành & bảo trì cho 4 kỹ thuật viên",
    "Tài liệu tiếng Việt, 1 ngày thực hành",
    1, 3_000_000, "")

write_section("F  |  PHỤ KIỆN & VẬT TƯ TIÊU HAO", fill_subsection)
totals["phaseA_F"] += write_item(
    "F1", "DK-PVC-BELT",
    "KHÔNG GIÁN ĐOẠN: Dây băng PVC mòn sau 6–12 tháng. Có spare → thay 30 phút.",
    "Dây băng PVC dự phòng",
    "PVC xanh dày 2mm, khổ 600mm, cuộn 10m",
    2, 5_000_000, "Việt Phát / Dobaco")
totals["phaseA_F"] += write_item(
    "F2", "LUBRICANT-KIT",
    "BẢO VỆ TUỔI THỌ: Dầu + mỡ bảo trì năm đầu.",
    "Bộ bôi trơn hộp số + mỡ bạc đạn",
    "Castrol Alpha SP 220 + Mobil Polyrex EM",
    1, 800_000, "")
totals["phaseA_F"] += write_item(
    "F3", "SPARE-SENSOR",
    "PHẢN ỨNG NHANH SỰ CỐ: Cảm biến hỏng → thay 5 phút thay vì chờ 1–3 ngày.",
    "Cảm biến dự phòng",
    "2 proximity + 1 photoelectric",
    1, 900_000, "Dự phòng 10% theo tiêu chuẩn")
totals["phaseA_F"] += write_item(
    "F4", "MISC-HARDWARE",
    "LẮP ĐẶT CHẮC CHẮN: Bu lông, gioăng, cáp điện.",
    "Phụ kiện cơ khí linh tinh",
    "Ước tính lump sum",
    1, 3_000_000, "")

# ======================= PHASE 2 - AI QC =======================
write_section("GIAI ĐOẠN 2 – AI QUALITY CONTROL (4 TRỤ CỘT AI+IoT THEO VTI SOLUTIONS)", fill_ai_section)

write_section("G  |  TRỤ CỘT 1 – CAMERA AI & COMPUTER VISION (AOI – Automated Optical Inspection)", fill_ai_sub)
totals["phaseG_J"] += write_item(
    "G1", "AI-CAM-5MP",
    "PHÁT HIỆN LỖI NGOẠI QUAN TỰ ĐỘNG: Theo McKinsey, AI tăng độ chính xác phát hiện lỗi đến 90%. Nhận diện vết xước, nứt, móp, thiếu chi tiết, sai kích thước real-time.",
    "Camera công nghiệp AI 5MP + lens telecentric",
    "Basler acA2440-35uc (5MP, USB3, CMOS Sony IMX264) + lens 12mm + cáp 3m",
    2, 28_000_000, "Basler/Hikrobot VN – camera AOI 5MP ~25–35tr/bộ",
    alt=("G1-ALT", "Hikrobot Trung Quốc – tiết kiệm ~55%, chất lượng đủ cho phôi cơ khí.",
         "PA tiết kiệm: Hikrobot MV-CS050-10UC 5MP USB3",
         "5MP, USB3, CMOS, lens 12mm C-mount",
         "Hikrobot VN – ~12–14tr/bộ, phổ biến nhà máy VN"))
totals["phaseG_J"] += write_item(
    "G2", "AI-LIGHT-RING",
    "CHIẾU SÁNG ĐỒNG ĐỀU: Ánh sáng quyết định 70% độ chính xác AOI. Ring light + bar light loại bỏ bóng đổ.",
    "Hệ thống đèn LED công nghiệp (ring + bar)",
    "CCS/Moritex LED ring Ø150mm trắng 6500K + 2 LED bar 200mm + bộ điều khiển cường độ",
    2, 12_000_000, "CCS/Moritex Nhật – bộ đèn AOI ~10–15tr",
    alt=("G2-ALT", "LED Đài Loan cùng tiêu chuẩn, tiết kiệm 60%.",
         "PA tiết kiệm: LED ring + bar OPT Machine Vision (Đài Loan)",
         "Ring Ø150mm + bar 200mm, driver 24VDC",
         "OPT/CST – ~4–6tr/bộ"))
totals["phaseG_J"] += write_item(
    "G3", "AI-PC-EDGE",
    "XỬ LÝ AI REAL-TIME: GPU chạy model deep learning (YOLO/ResNet) inference ~30–60fps để phát hiện lỗi trong <200ms/phôi.",
    "Máy tính biên GPU (AI Inference Edge PC)",
    "NVIDIA Jetson AGX Orin 64GB / Intel i7 + RTX A2000, 32GB RAM, SSD 1TB, fanless IP40",
    1, 55_000_000, "Advantech/NVIDIA – Edge AI PC công nghiệp ~45–65tr",
    alt=("G3-ALT", "PC công nghiệp Mini-ITX + GPU RTX 3060 – tiết kiệm ~45%.",
         "PA tiết kiệm: Mini-ITX i5 + RTX 3060 12GB",
         "i5-12400, 16GB, SSD 512GB, RTX 3060, Ubuntu 22.04",
         "Lắp ráp VN – ~28–32tr, đủ cho YOLO v8n/s"))
totals["phaseG_J"] += write_item(
    "G4", "AI-VISION-SW",
    "PHẦN MỀM AOI CÓ GIẤY PHÉP: Cognex VisionPro hoặc Halcon – chuẩn công nghiệp, dễ cấu hình cho người không phải dev AI.",
    "License phần mềm Machine Vision (VisionPro hoặc Halcon)",
    "Cognex VisionPro Deep Learning (ViDi) hoặc MVTec Halcon Steady – 1 seat vĩnh viễn",
    1, 85_000_000, "Cognex/MVTec VN – Deep Learning license 80–120tr",
    alt=("G4-ALT", "Open-source stack: Python + PyTorch + OpenCV + Anomalib – miễn phí license, cần dev AI.",
         "PA tiết kiệm: Custom AI stack (YOLOv8 + Anomalib + Streamlit UI)",
         "Python 3.11, PyTorch 2.x, Ultralytics YOLO, Anomalib (PaDiM, PatchCore), FastAPI",
         "Miễn phí license; tính chi phí dev AI ở hạng mục J2"))
totals["phaseG_J"] += write_item(
    "G5", "AI-TRIGGER-IO",
    "ĐỒNG BỘ TRIGGER: Cảm biến quang điện báo phôi đến → kích hoạt camera chụp đúng thời điểm. Sai 50ms = lệch frame.",
    "Cảm biến quang điện chính xác + trigger I/O board",
    "Keyence/Omron photoelectric NPN + Advantech PCI-1730 DIO 32ch",
    2, 4_500_000, "Keyence PR-M51P ~2tr; PCI-1730 ~3tr")
totals["phaseG_J"] += write_item(
    "G6", "AI-REJECT-ARM",
    "PHÂN LOẠI TỰ ĐỘNG: Camera phát hiện NG → PLC ra lệnh → pneumatic arm đẩy phôi lỗi khỏi băng về khay REWORK/SCRAP.",
    "Cơ cấu loại phôi lỗi (pneumatic rejector arm)",
    "Xi-lanh SMC CDQ2B40-50 + van solenoid 5/2 + valve manifold + đế gá inox",
    1, 9_500_000, "SMC/Festo VN – pneumatic rejector ~8–12tr")

write_section("H  |  TRỤ CỘT 2 – SMART SENSORS & ACTUATORS (Giám sát điều kiện sản xuất)", fill_ai_sub)
totals["phaseG_J"] += write_item(
    "H1", "SENSOR-VIBRO",
    "PREDICTIVE MAINTENANCE: Phát hiện rung bất thường ở motor/hộp số trước khi cháy. Giảm downtime 25% (McKinsey).",
    "Cảm biến rung công nghiệp (vibration sensor)",
    "IFM VSE150/VSA001 accelerometer 3-axis 4–20mA, IP67",
    4, 4_200_000, "IFM Electronic VN – ~3.5–4.5tr/cái",
    alt=("H1-ALT", "Cảm biến rung Trung Quốc chuẩn công nghiệp, tiết kiệm ~55%.",
         "PA tiết kiệm: CTC AC102-1A accelerometer",
         "±50g, 100mV/g, 4–20mA output",
         "Alibaba/Shopee CN – ~1.5–2tr/cái"))
totals["phaseG_J"] += write_item(
    "H2", "SENSOR-TEMP",
    "GIÁM SÁT NHIỆT ĐỘ: Motor/hộp số quá nóng = dấu hiệu lỗi sắp xảy ra. Dữ liệu gửi lên IoT Edge để phân tích trend.",
    "Cảm biến nhiệt độ PT100 + transmitter 4–20mA",
    "Pt100 Class A + Endress+Hauser TMT82 transmitter, IP68",
    6, 1_800_000, "E+H/Endress VN – PT100 + transmitter ~1.5–2tr")
totals["phaseG_J"] += write_item(
    "H3", "SENSOR-CURRENT",
    "GIÁM SÁT DÒNG ĐIỆN MOTOR: Motor kéo tải bất thường → dòng tăng → cảnh báo sớm. Còn dùng để tính OEE.",
    "Cảm biến dòng điện CT (current transducer)",
    "CR Magnetics CR5210-50 Hall-effect, 0–50A, 4–20mA",
    3, 1_200_000, "CR Magnetics/Omega – ~1–1.5tr/cái")
totals["phaseG_J"] += write_item(
    "H4", "SENSOR-AIR-Q",
    "CHẤT LƯỢNG MÔI TRƯỜNG: Bụi/nhiệt độ phân xưởng ảnh hưởng độ chính xác camera AI → tự điều chỉnh.",
    "Cảm biến đa chỉ số môi trường (PM2.5 + nhiệt độ + độ ẩm)",
    "Sensirion SPS30 + SHT40, Modbus RTU RS485",
    2, 2_500_000, "Sensirion – ~2–3tr/cái")
totals["phaseG_J"] += write_item(
    "H5", "ACT-SMART-VALVE",
    "ACTUATOR THÔNG MINH: Van điện tử feedback vị trí, phản ứng theo tín hiệu từ AI/SCADA để tự hiệu chỉnh.",
    "Van điện tử thông minh có feedback (smart actuator)",
    "Festo VPPM-6L proportional + position feedback 4–20mA",
    2, 6_500_000, "Festo VN – smart valve ~6–8tr")

write_section("I  |  TRỤ CỘT 3 – HỆ THỐNG SCADA (Giám sát tập trung + cảnh báo + báo cáo OEE)", fill_ai_sub)
totals["phaseG_J"] += write_item(
    "I1", "SCADA-SW",
    "GIÁM SÁT TẬP TRUNG: Dashboard realtime toàn bộ 4 máy + băng tải + AI QC. Cảnh báo SMS/email khi có sự cố.",
    "License phần mềm SCADA",
    "Wonderware InTouch / Siemens WinCC Professional – 256 tags, Runtime + Development",
    1, 65_000_000, "Wonderware/Siemens VN – ~60–80tr/license 256 tags",
    alt=("I1-ALT", "Ignition SCADA – unlimited tags, license theo server, tiết kiệm ~45%.",
         "PA tiết kiệm: Inductive Automation Ignition Edge",
         "Unlimited tags, Perspective HMI, OPC-UA, MQTT, SQL",
         "Ignition Edge ~32–38tr/năm"))
totals["phaseG_J"] += write_item(
    "I2", "SCADA-SERVER",
    "MÁY CHỦ SCADA: Chạy 24/7 giám sát dây chuyền, lưu lịch sử, làm báo cáo OEE/defect rate.",
    "Server công nghiệp chạy SCADA",
    "Dell PowerEdge T350, Xeon E-2314, 32GB, 2×1TB SSD RAID1, Windows Server 2022",
    1, 45_000_000, "Dell/HPE VN – server SCADA ~40–55tr")
totals["phaseG_J"] += write_item(
    "I3", "SCADA-MON",
    'MÀN HÌNH GIÁM SÁT: 2 màn hình 27" treo tường khu vực QC + văn phòng quản lý.',
    'Màn hình công nghiệp 27" + giá treo',
    'Samsung/LG 27" QHD IPS + giá treo tường + cáp HDMI 10m',
    2, 6_500_000, "~6–7tr/bộ")
totals["phaseG_J"] += write_item(
    "I4", "SCADA-CONFIG",
    "CẤU HÌNH SCADA: Tags, alarm, trend, dashboard OEE/defect. Kết nối PLC S7-1200 qua Profinet/OPC-UA.",
    "Dịch vụ cấu hình SCADA + dashboard",
    "Thiết kế 8 trang HMI (overview, 4 máy, AI QC, OEE, alarm), 5 ngày × 2 kỹ sư",
    1, 25_000_000, "Gia công phần mềm VN")

write_section("J  |  TRỤ CỘT 4 – IoT EDGE PLATFORM + AI MODEL DEVELOPMENT", fill_ai_sub)
totals["phaseG_J"] += write_item(
    "J1", "IOT-GATEWAY",
    "IoT GATEWAY: Thu thập dữ liệu từ PLC + sensor, xử lý edge, push lên MES/Cloud. Giải pháp VTI khi chưa có SCADA đầy đủ.",
    "IoT Gateway công nghiệp",
    "Advantech UNO-2271G / Siemens IoT2050, ARM, 4GB RAM, MQTT/OPC-UA/Modbus, Node-RED",
    2, 12_000_000, "Advantech VN – Edge gateway ~10–14tr",
    alt=("J1-ALT", "Gateway custom Raspberry Pi 5 + Node-RED, tiết kiệm 70%.",
         "PA tiết kiệm: RPi 5 8GB + hat RS485/CAN + case DIN rail",
         "RPi 5 + Node-RED + MQTT + OPC-UA driver, Debian 12",
         "Lắp ráp VN – ~3.5tr/bộ, đủ cho nhà máy nhỏ"))
totals["phaseG_J"] += write_item(
    "J2", "AI-MODEL-DEV",
    "HUẤN LUYỆN MODEL AI: Thu ảnh 5000 phôi OK + 500 NG, gán nhãn, huấn luyện YOLO/PatchCore, đạt F1 ≥ 95%.",
    "Dịch vụ data annotation + AI model training",
    "Thu 5000 ảnh, annotation Roboflow/CVAT, train YOLOv8 + PatchCore, validation, docker image",
    1, 75_000_000, "VTI Solutions/FPT.AI/Viettel AI – gói AI vision ~70–120tr")
totals["phaseG_J"] += write_item(
    "J3", "IOT-MES-CONNECT",
    "KẾT NỐI MES: Gửi data QC (PASS/NG + ảnh + nguyên nhân) lên MES-X để truy vết lô hàng, xuất báo cáo Samsung tier-1.",
    "Tích hợp IoT Edge ↔ MES qua REST API/MQTT",
    "REST API connector + MQTT broker Mosquitto/EMQX, schema JSON chuẩn ISA-95, security TLS",
    1, 18_000_000, "Bao gồm design API + test + deploy")
totals["phaseG_J"] += write_item(
    "J4", "IOT-DASHBOARD",
    "DASHBOARD OEE + DEFECT: Web dashboard realtime cho giám đốc nhà máy. Xem defect rate từng máy, từng ca, từng loại lỗi.",
    "Dashboard Web BI (Grafana/Superset)",
    "Grafana + TimescaleDB (PostgreSQL) + Nginx reverse proxy, dashboard 6 trang tùy chỉnh",
    1, 22_000_000, "Gia công phần mềm VN")
totals["phaseG_J"] += write_item(
    "J5", "AI-COMMISSION",
    "COMMISSIONING AI QC: Test ≥1000 phôi thực tế, tinh chỉnh threshold, đạt false-reject ≤2% và false-pass ≤0.5%.",
    "Triển khai + hiệu chỉnh AI QC tại nhà máy",
    "2 kỹ sư AI + 1 kỹ sư tự động hóa × 10 ngày on-site",
    1, 35_000_000, "Commissioning giai đoạn AI QC")
totals["phaseG_J"] += write_item(
    "J6", "AI-TRAINING",
    "ĐÀO TẠO VẬN HÀNH AI: Kỹ thuật viên biết retrain model khi có loại sản phẩm mới, đọc dashboard, xử lý alarm.",
    "Đào tạo vận hành AI QC + SCADA cho 4 KTV",
    "Tài liệu VN + 2 ngày thực hành + handover SOP",
    1, 8_000_000, "")
totals["phaseG_J"] += write_item(
    "J7", "AI-WARRANTY",
    "BẢO HÀNH AI 12 THÁNG: Retrain model mỗi quý khi có drift, hotfix bug, update patch bảo mật.",
    "Bảo hành + retrain AI model 12 tháng",
    "4 lần retrain/năm + hotfix SLA 24h + update firmware IoT gateway",
    1, 24_000_000, "SLA 24h on-site HN/HCM")

phase1 = totals["phaseA_F"]
phase2 = totals["phaseG_J"]
grand = phase1 + phase2
vat = int(round(grand * 0.10))
after_vat = grand + vat

row += 1
def write_total_row(label, value, fill=fill_total, bold=True):
    global row
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    c = ws.cell(row=row, column=1, value=label)
    c.fill = fill
    c.font = Font(bold=bold, size=11)
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.border = border
    v = ws.cell(row=row, column=8, value=value)
    v.fill = fill; v.font = Font(bold=bold, size=11); v.number_format = '#,##0'
    v.alignment = align_right; v.border = border
    ws.cell(row=row, column=9, value="").fill = fill
    ws.row_dimensions[row].height = 22
    row += 1

write_total_row("TỔNG GIAI ĐOẠN 1 – BĂNG TẢI TỰ ĐỘNG (trước VAT)", phase1, fill_total)
write_total_row("TỔNG GIAI ĐOẠN 2 – AI QUALITY CONTROL (trước VAT)", phase2, fill_ai_sub)
write_total_row("TỔNG CỘNG (phương án tiêu chuẩn – chưa VAT)", grand, fill_total)
write_total_row("VAT 10%", vat, fill_total, bold=False)
write_total_row("TỔNG CỘNG SAU VAT", after_vat, fill_total)

row += 1
ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
c = ws.cell(row=row, column=1, value="CHÚ THÍCH MÀU SẮC")
c.font = Font(bold=True, size=11); c.alignment = align_center
row += 1
notes = [
    ("   Dòng tiêu chuẩn – GIAI ĐOẠN 1 (băng tải tự động)", fill_subsection),
    ("   Dòng tiêu chuẩn – GIAI ĐOẠN 2 (AI Quality Control)", fill_ai_sub),
    ("   ↪ Phương án tiết kiệm (linh kiện thay thế giá rẻ, chất lượng chấp nhận được)", fill_alt),
    ("   Tổng cộng", fill_total),
]
for text, fill in notes:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
    c = ws.cell(row=row, column=1, value=text)
    c.fill = fill; c.font = Font(size=10)
    c.alignment = Alignment(horizontal="left", vertical="center")
    row += 1

ws.freeze_panes = "A5"


# ============================================================
# SHEET 2 – Summary
# ============================================================
ws2 = wb.create_sheet("TÓM TẮT AI QC")
for i, w in enumerate([6, 40, 30, 40], start=1):
    ws2.column_dimensions[get_column_letter(i)].width = w

r = 1
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
c = ws2.cell(row=r, column=1, value="TÓM TẮT GIẢI PHÁP AI QUALITY CONTROL – 4 TRỤ CỘT VTI SOLUTIONS")
c.fill = fill_title; c.font = font_title; c.alignment = align_center
ws2.row_dimensions[r].height = 28; r += 1

pillars = [
    ("1. Camera AI + Computer Vision",
     "Tự động phát hiện lỗi ngoại quan (vết xước, nứt, móp, thiếu chi tiết, sai kích thước) trong <200ms/phôi.",
     "McKinsey: AI tăng độ chính xác phát hiện lỗi đến 90%.",
     "Mã: G1–G6 (camera, đèn, Edge PC, software VisionPro/Halcon, trigger, reject arm)"),
    ("2. Smart Sensors & Actuators",
     "Giám sát rung, nhiệt độ, dòng điện, môi trường → predictive maintenance, giảm 25% downtime.",
     "Deloitte: thiếu QC làm giảm 5–20% năng suất, tổn thất ~50B USD/năm.",
     "Mã: H1–H5 (vibration, PT100, current CT, air quality, smart valve)"),
    ("3. SCADA + PLC",
     "Giám sát tập trung toàn dây chuyền, cảnh báo SMS/email, báo cáo OEE realtime.",
     "Tối ưu cho nhà máy vừa & lớn, chứng nhận khách Samsung tier-1/2.",
     "Mã: I1–I4 (SCADA software, server, màn hình giám sát, dịch vụ cấu hình)"),
    ("4. IoT Edge Platform",
     "Xử lý dữ liệu tại biên (edge), kết nối MES, dashboard BI. Thay thế SCADA khi ngân sách hạn chế.",
     "Giải pháp VTI cho nhà máy chưa có SCADA – tích hợp hệ cũ nhanh.",
     "Mã: J1–J7 (IoT gateway, AI model dev, MES connector, dashboard, commissioning, training, bảo hành)"),
]

headers2 = ["#", "TRỤ CỘT", "KPI / GIÁ TRỊ", "HẠNG MỤC TRONG BẢNG GIÁ"]
for col, h in enumerate(headers2, start=1):
    c = ws2.cell(row=r, column=col, value=h)
    c.fill = fill_ai_section; c.font = font_header; c.alignment = align_center; c.border = border
ws2.row_dimensions[r].height = 30
r += 1

for i, (t, d, k, m) in enumerate(pillars, start=1):
    ws2.cell(row=r, column=1, value=i).alignment = align_center
    ws2.cell(row=r, column=2, value=f"{t}\n\n{d}").alignment = align_wrap
    ws2.cell(row=r, column=3, value=k).alignment = align_wrap
    ws2.cell(row=r, column=4, value=m).alignment = align_wrap
    for col in range(1, 5):
        ws2.cell(row=r, column=col).border = border
        ws2.cell(row=r, column=col).font = font_body
    ws2.row_dimensions[r].height = 80
    r += 1

r += 1
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
c = ws2.cell(row=r, column=1, value="PHÂN TÍCH ROI SƠ BỘ (dự kiến nhà máy Bugwang ~50 000 phôi/tháng)")
c.fill = fill_ai_section; c.font = font_section; c.alignment = align_center
ws2.row_dimensions[r].height = 22; r += 1

roi_rows = [
    ("Tỷ lệ defect thủ công hiện tại (ước tính)", "3–5%", "~1 500–2 500 phôi NG/tháng"),
    ("Tỷ lệ defect sau khi áp dụng AI QC", "<0.5%", "<250 phôi NG/tháng"),
    ("Giảm chi phí scrap/rework", "≈50tr/tháng", "Tiết kiệm ~600tr/năm"),
    ("Giảm downtime do lỗi phát hiện muộn", "≈25%", "Thêm throughput ~10–15%"),
    ("Chi phí đầu tư AI QC (Phase 2)", f"≈{phase2:,.0f} ₫".replace(",", "."), "Hoàn vốn ~10–14 tháng"),
    ("Lợi ích khác", "Chứng nhận chất lượng", "Đủ điều kiện Samsung tier-1/2, xuất khẩu"),
]
for label, v1, v2 in roi_rows:
    ws2.cell(row=r, column=1, value="").border = border
    c = ws2.cell(row=r, column=2, value=label); c.alignment = align_wrap; c.border = border
    c = ws2.cell(row=r, column=3, value=v1); c.alignment = align_center; c.border = border
    c = ws2.cell(row=r, column=4, value=v2); c.alignment = align_wrap; c.border = border
    for col in range(1, 5):
        ws2.cell(row=r, column=col).font = font_body
    ws2.row_dimensions[r].height = 28
    r += 1

r += 1
ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
c = ws2.cell(row=r, column=1, value="NGUỒN THAM KHẢO")
c.fill = fill_ai_section; c.font = font_section; c.alignment = align_center
ws2.row_dimensions[r].height = 22; r += 1

refs = [
    "VTI Solutions – Đột Phá Kiểm Soát Chất Lượng Trong Quy Trình Sản Xuất Với 4 Giải pháp AI và IoT (27/05/2025)",
    "Deloitte – 2024 Manufacturing Industry Outlook; Predictive Maintenance and The Smart Factory",
    "McKinsey – The Internet of Things and the future of manufacturing",
    "Giá linh kiện: Basler, Hikrobot, Cognex, MVTec, Siemens, Wonderware, Advantech, IFM, Festo, SMC (báo giá thị trường VN 2025)",
]
for t in refs:
    ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    c = ws2.cell(row=r, column=1, value="• " + t); c.font = font_body; c.alignment = align_wrap
    ws2.row_dimensions[r].height = 22
    r += 1

ws2.freeze_panes = "A2"


import os
out = "/projects/sandbox/chi-duc/quotation/Bao-gia-Bugwang-AI-QC.xlsx"
wb.save(out)
print("Saved:", out)
print(f"Phase 1 total: {phase1:,} VND")
print(f"Phase 2 total: {phase2:,} VND")
print(f"Grand total (pre-VAT): {grand:,} VND")
print(f"VAT 10%: {vat:,} VND")
print(f"After VAT: {after_vat:,} VND")
