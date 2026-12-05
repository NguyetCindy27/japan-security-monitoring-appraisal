import csv
from pathlib import Path
HERE = Path(__file__).resolve().parent
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.chart import LineChart, Reference
from openpyxl.comments import Comment

BLUE=Font(name="Arial",size=10,color="0000FF"); BLK=Font(name="Arial",size=10); GRN=Font(name="Arial",size=10,color="008000")
B=Font(name="Arial",size=10,bold=True); H1=Font(name="Arial",size=14,bold=True); H2=Font(name="Arial",size=11,bold=True)
YEL=PatternFill("solid",fgColor="FFFF00"); GREY=PatternFill("solid",fgColor="F2F2F2"); HEAD=PatternFill("solid",fgColor="DDE5F0")
WRAP=Alignment(wrap_text=True,vertical="top")
VND='#,##0;(#,##0);"-"'; TR='#,##0,,;(#,##0,,);"-"'; TY='#,##0.00;(#,##0.00);"-"'; PCT='0.0%;(0.0%);"-"'; INT='#,##0;(#,##0);"-"'

wb=Workbook()
def sheet(name,first=False):
    ws=wb.active if first else wb.create_sheet(name)
    ws.title=name
    for r in ws.iter_rows(min_row=1,max_row=1): pass
    return ws
def put(ws,ref,val,font=BLK,fmt=None,fill=None,al=None):
    c=ws[ref]; c.value=val; c.font=font
    if fmt: c.number_format=fmt
    if fill: c.fill=fill
    if al: c.alignment=al
    return c

# ---------------- Đọc trước
rd=sheet("Đọc trước",True)
rd.column_dimensions["A"].width=132
lines=[
("Mô hình tài chính: Mở rộng năng lực giám sát an ninh mạng sang thị trường Nhật Bản",H1),
("",BLK),
("Câu hỏi đầu tư",H2),
("Có nên đầu tư một khoản vốn có giới hạn (tối đa 15 tỷ đồng trong 3 năm, đợt đầu tối đa 5 tỷ đồng cho 12 tháng thí điểm với 1 đối tác Nhật) để mở rộng năng lực giám sát sẵn có sang phục vụ thị trường Nhật, với vai trò nhà thầu phụ cho các nhà cung cấp dịch vụ an ninh mạng Nhật phục vụ doanh nghiệp vừa và nhỏ, hay chưa nên? Nếu triển khai, giá thầu phụ và số khách hàng tối thiểu cần đạt để hoàn vốn là bao nhiêu?",BLK),
("",BLK),
("Doanh nghiệp đầu tư là một tập đoàn công nghệ Việt Nam đã có dịch vụ giám sát an ninh mạng trong nước; số liệu thị trường được dẫn nguồn; thông số chưa có dữ liệu trực tiếp được ghi là giả định và đánh giá mức ảnh hưởng bằng phân tích độ nhạy.",B),
("",BLK),
("Mô hình hợp tác",H2),
("• Doanh nghiệp vừa và nhỏ ở Nhật (khách hàng cuối) mua gói dịch vụ của nhà cung cấp dịch vụ an ninh mạng Nhật có gói dịch vụ đăng ký trong chương trình Otasuketai của IPA (đối tác). Đối tác bán hàng, ký hợp đồng và làm việc trực tiếp với khách hàng.",BLK),
("• Tập đoàn làm thầu phụ: thiết bị và phần mềm đặt tại doanh nghiệp khách hàng, cảnh báo gửi về trung tâm giám sát tại Việt Nam; nhóm vận hành nhận cảnh báo, phân tích, xử lý ban đầu và hỗ trợ kỹ thuật hồ sơ đánh giá SCS.",BLK),
("• Toàn bộ nhóm vận hành đặt tại Việt Nam. Kịch bản cơ sở: mỗi vị trí trực 24/7 cần 5 chuyên viên cấp 1; cứ 3 vị trí có 1 chuyên viên cấp 2, cứ 4 vị trí có 1 điều phối viên song ngữ Việt – Nhật (làm giờ hành chính theo giờ Nhật), cộng 0,5 quản lý. Tổng 7,5 người từ tháng 1, 12,5 người từ tháng 20.",BLK),
("",BLK),
("Cách đọc",H2),
("• Chữ xanh dương: thông số nhập tay (đổi được). Chữ đen: công thức. Chữ xanh lá: lấy từ trang khác. Ô nền vàng: thông số then chốt hoặc chưa có nguồn đáng tin.",BLK),
("• Đổi kịch bản ở ô D3 trang 'Thông số' (1 = bất lợi, 2 = cơ sở, 3 = thuận lợi). Mọi trang tự tính lại.",BLK),
("• Đơn vị: tiền đồng (VND) trừ khi ghi yên. Dòng tiền trước thuế thu nhập doanh nghiệp; chưa tính khoản thuế phía Nhật có thể giữ lại trước khi thanh toán cho công ty Việt Nam (thuế khấu trừ tại nguồn).",BLK),
("• 'Khách hàng quy đổi' = đơn vị tính số khách: 1 khách hàng quy đổi tương ứng 1 khách hàng cuối quy mô khoảng 50 người dùng (mỗi người dùng 1 máy), theo mức giá cho văn phòng 50 máy của dịch vụ SOC99. 'Gói' và 'dịch vụ' chỉ dùng cho sản phẩm thực tế trên thị trường; 'máy' chỉ dùng khi nói về số máy trong văn phòng.",BLK),
("• 'Vị trí trực 24/7' = một vị trí công việc duy trì liên tục 8.760 giờ/năm; tính theo giờ công cần khoảng 4,87 người, mô hình dùng 5 người (3 ca 4 kíp).",BLK),
("• Trang Dòng tiền hiển thị theo triệu đồng; giá trị lưu trong ô tính bằng đồng. Hàng 'Tháng có dòng tiền ròng dương' hiện '–' cho tháng âm (giá trị ô là 999, dùng để tìm tháng dương đầu tiên).",BLK),
("• Giá thầu phụ là phần nhóm vận hành tại Việt Nam nhận sau khi trừ phần chia cho đối tác Nhật (bù chi phí bán hàng, chăm sóc khách hàng và lợi nhuận của đối tác). Nhân sự trực 24/7 được tuyển từ tháng 1, trước khi có khách, để đào tạo và chạy thử.",BLK),
("• Giả định thuế: dịch vụ xuất khẩu chịu thuế GTGT 0% tại Việt Nam nếu đáp ứng điều kiện. Chưa đưa vào mô hình: khoản thuế phía Nhật có thể giữ lại trước khi thanh toán (thuế khấu trừ tại nguồn) và chi phí chốt trước tỷ giá để tránh biến động (phòng ngừa rủi ro tỷ giá).",BLK),
("",BLK),
("Các trang",H2),
("Tóm tắt: kết quả chính (nhu cầu vốn, NPV, IRR, thời gian hoàn vốn có chiết khấu), kiểm tra giới hạn vốn, biểu đồ dòng tiền lũy kế.",BLK),
("Thông số: toàn bộ thông số, 3 kịch bản, nguồn từng dòng.",BLK),
("Dòng tiền: dòng tiền 36 tháng, kèm dòng tiền chiết khấu theo lãi suất 10%/năm.",BLK),
("Hòa vốn: số khách hàng quy đổi cần để hòa vốn hằng tháng theo giá thầu phụ, năng lực giám sát và tỷ giá.",BLK),
("So sánh chi phí nhân sự: chi phí một nhân sự trực đặt tại Nhật so với tại Việt Nam; năng lực giám sát suy ra từ giá Nhật.",BLK),
("Bảng giá Otasuketai: 96 dịch vụ Otasuketai (IPA, 11–12/2026) và thống kê giá.",BLK),
("",BLK),
("Giới hạn",H2),
("• Năng lực giám sát, tỷ lệ chia doanh thu với đối tác, chi phí thiết lập, công cụ và lương nhân sự tiếng Nhật chưa có nguồn công khai trực tiếp: đã đánh dấu vàng và đánh giá mức ảnh hưởng bằng phân tích độ nhạy.",BLK),
("• Phí bảo hiểm phía doanh nghiệp tại Nhật (16%): phần y tế và hưu trí năm 2026 có nguồn; bảo hiểm việc làm và tai nạn lao động năm 2026 chưa đối chiếu văn bản gốc.",BLK),
("",BLK),
("Viết tắt",H2),
("SOC: trung tâm giám sát an ninh mạng (Security Operations Center). IPA: Cơ quan Thúc đẩy Công nghệ thông tin Nhật Bản. SCS: hệ thống đánh giá biện pháp an ninh mạng nhằm tăng cường chuỗi cung ứng. APPI: Luật Bảo vệ thông tin cá nhân của Nhật. UTM: thiết bị bảo mật mạng hợp nhất. DNNVV: doanh nghiệp vừa và nhỏ. CNTT: công nghệ thông tin. GTGT: giá trị gia tăng. N2: trình độ tiếng Nhật JLPT N2. VND: đồng Việt Nam.",BLK),
]
for i,(t,f) in enumerate(lines,1):
    c=rd.cell(row=i,column=1,value=t); c.font=f; c.alignment=Alignment(wrap_text=True,vertical="top")

# ---------------- Thông số
ts=sheet("Thông số")
for col,w in zip("ABCDEFG",[50,18,13,13,13,15,70]): ts.column_dimensions[col].width=w
put(ts,"A1","Thông số và kịch bản",H1)
put(ts,"A3","Kịch bản đang dùng (1 bất lợi, 2 cơ sở, 3 thuận lợi)",B); put(ts,"D3",2,BLUE,fill=YEL)
hdr=["Thông số","Đơn vị","Bất lợi","Cơ sở","Thuận lợi","Đang dùng","Nguồn / ghi chú"]
for j,h in enumerate(hdr): c=ts.cell(row=5,column=j+1,value=h); c.font=B; c.fill=HEAD
P={}  # key -> cell of 'dang dung'
r=6
def section(title):
    global r
    c=ts.cell(row=r,column=1,value=title); c.font=H2; r+=1
def inp(key,label,unit,lo,ba,hi,src,fmt=INT,key_param=False):
    global r
    ts.cell(row=r,column=1,value=label).font=BLK
    ts.cell(row=r,column=2,value=unit).font=BLK
    for j,v in enumerate([lo,ba,hi]):
        c=ts.cell(row=r,column=3+j,value=v); c.font=BLUE; c.number_format=fmt
        if key_param: c.fill=YEL
    c=ts.cell(row=r,column=6,value=f"=CHOOSE($D$3,C{r},D{r},E{r})"); c.font=BLK; c.number_format=fmt
    c=ts.cell(row=r,column=7,value=src); c.font=BLK; c.alignment=WRAP
    P[key]=f"'Thông số'!$F${r}"; r+=1
section("Giá và thị trường")
inp("price","Giá thầu phụ mỗi khách hàng quy đổi mỗi tháng","yên",8000,10000,12000,"Dịch vụ SOC99 có phí vận hành giám sát 20.000 yên/tháng cho văn phòng 50 máy (danh sách dịch vụ Otasuketai Loại 2, IPA, 6/11/2026). Chưa có số liệu công khai về tỷ lệ chia doanh thu, nên mô hình xét 40%, 50% và 60% phí này (bất lợi, cơ sở, thuận lợi); phần còn lại chia cho đối tác Nhật để bù chi phí bán hàng, chăm sóc khách hàng và lợi nhuận của đối tác.",key_param=True)
inp("fx","Tỷ giá","VND/yên",145,158,170,"Vietcombank, mua chuyển khoản: 159,63 (3/7/2026), 156,59 (24/7/2026), 159,93 (1/8/2026). Kịch bản bất lợi: yên mất giá.",fmt='0.00')
inp("new","Số khách hàng quy đổi mới mỗi tháng (1 đối tác)","khách hàng",6,10,15,"Giả định. Bối cảnh: khoảng 9.200 doanh nghiệp đang sử dụng dịch vụ Otasuketai (IPA, 7/2026); tỷ lệ sử dụng 8,8% ở doanh nghiệp trên 101 lao động, dưới 1% ở doanh nghiệp quy mô nhỏ (IPA 2024).",key_param=True)
inp("start","Tháng bắt đầu có khách (tháng thứ mấy của dự án)","tháng",6,4,3,"Giả định: 3–5 tháng để ký hợp đồng, kết nối hệ thống và thử nghiệm với đối tác.")
inp("churn","Tỷ lệ khách rời đi mỗi tháng","%",0.025,0.015,0.01,"Giả định. Trợ cấp chỉ trả phí tối đa 2 năm, nên rủi ro rời đi tăng từ năm thứ 3; chưa có số liệu duy trì khách hàng.",fmt=PCT,key_param=True)
inp("star_start","Tháng bắt đầu có hồ sơ đánh giá SCS (tháng thứ mấy của dự án)","tháng",7,4,3,"Giả định: SCS dự kiến nhận hồ sơ từ 3/2027 (IPA); cần thêm thời gian để đối tác đưa hồ sơ sang.")
inp("star_n","Số hồ sơ đánh giá SCS hỗ trợ mỗi tháng","hồ sơ",1,2,4,"Giả định. SCS dự kiến nhận hồ sơ từ 3/2027; ★3 có 26 yêu cầu, ★4 có 43 yêu cầu (METI, 3/2026).")
inp("star_p","Doanh thu thầu phụ mỗi hồ sơ đánh giá SCS","yên",100000,150000,200000,"Dịch vụ chẩn đoán mức ★ của một công ty Nhật: 500.000 yên, 4–6 tuần. Giả định nhóm vận hành tại Việt Nam nhận 20–40% (phần kỹ thuật: thu thập bằng chứng, cấu hình nhật ký, soạn quy trình).")
inp("star_cost","Chi phí trực tiếp dịch vụ hỗ trợ hồ sơ SCS","% doanh thu",0.6,0.5,0.4,"Giả định: công tư vấn viên làm hồ sơ.",fmt=PCT)
section("Vận hành")
inp("cap","Số khách hàng quy đổi mỗi vị trí trực 24/7 phục vụ được","khách hàng/vị trí",100,150,200,"Suy ra từ giá Nhật: trang 'So sánh chi phí nhân sự' cho thấy nhà cung cấp Nhật cần khoảng 140–150 khách hàng quy đổi/vị trí chỉ để bù lương người trực. Chưa có số đo trực tiếp.",key_param=True)
inp("fte","Số người cho một vị trí trực 24/7","người",5,5,4,"8.760 giờ/năm chia giờ làm thực tế ≈ 4,87 người; ngành dùng mô hình 3 ca 4 kíp (tối thiểu 4, an toàn 5).",fmt='0.0')
inp("l2r","Số vị trí trực trên mỗi chuyên viên phân tích cấp 2","vị trí",2,3,4,"Giả định tỷ lệ cơ cấu.")
inp("jpr","Số vị trí trực trên mỗi điều phối viên song ngữ Việt – Nhật","vị trí",3,4,5,"Giả định tỷ lệ cơ cấu.")
inp("mgrf","Quản lý phân bổ cho dự án","người",0.5,0.5,0.5,"Giả định.",fmt='0.0')
section("Lương tại Việt Nam (gộp, mỗi tháng)")
inp("l1","Chuyên viên giám sát cấp 1","VND",18e6,16e6,14e6,"Viettel Cyber Security, Tier 1: 14–21 triệu (1–3 năm, 3 ca 4 kíp); CareerLink: SOC analyst 10–20 triệu.",fmt=VND)
inp("l2","Chuyên viên phân tích cấp 2 / trưởng ca","VND",40e6,35e6,30e6,"CareerLink: 3–5 năm kinh nghiệm 25–40 triệu.",fmt=VND)
inp("jp","Điều phối viên song ngữ Việt – Nhật (năng lực CNTT, tiếng Nhật tương đương N2)","VND",40e6,35e6,30e6,"Đặt tại Việt Nam, làm giờ hành chính theo giờ Nhật; đầu mối với đối tác: nhận yêu cầu, viết báo cáo sự cố bằng tiếng Nhật, tham gia họp. Lương: giả định, chưa đo; sẽ thay bằng mức chênh lương tiếng Nhật đo từ dữ liệu tin tuyển dụng.",fmt=VND,key_param=True)
inp("mgr","Quản lý","VND",65e6,60e6,55e6,"ITviec 2024–2025: trung vị Security Engineer/Consultant 60,6 triệu (8 năm).",fmt=VND)
inp("night","Phụ cấp làm đêm bình quân","% lương L1",0.10,0.10,0.10,"Bộ luật Lao động 2019 Điều 98: làm đêm thêm ít nhất 30%; giờ đêm 22h–6h (Điều 106) ≈ 1/3 số giờ của vị trí 24/7.",fmt=PCT)
inp("months","Số tháng lương mỗi năm","tháng",14,14,14,"Giả định: 12 tháng lương cộng lương tháng 13 và 1 tháng thưởng.",fmt='0')
inp("ins","Bảo hiểm bắt buộc phía doanh nghiệp","%",0.215,0.215,0.215,"21,5% (BHXH, BHYT, BHTN, tai nạn lao động) theo Luật BHXH 2024, áp dụng từ 01/01/2026.",fmt=PCT)
inp("union","Kinh phí công đoàn","%",0.02,0.02,0.02,"2% quỹ lương đóng bảo hiểm, tính riêng ngoài 21,5%.",fmt=PCT)
inp("ovh","Chi phí chung theo lương (văn phòng, thiết bị, đào tạo)","% lương",0.2,0.15,0.1,"Giả định.",fmt=PCT)
inp("g","Tăng lương mỗi năm","%",0.10,0.08,0.06,"Giả định.",fmt=PCT)
section("Chi phí khác")
inp("tools","Công cụ và nền tảng (phần dùng chung)","VND/tháng",40e6,30e6,20e6,"Giả định: phần phân bổ nền tảng giám sát sẵn có của tập đoàn; công cụ đầu cuối và UTM thuộc đối tác Nhật.",fmt=VND,key_param=True)
inp("partner","Quản lý đối tác, đi lại Nhật","VND/tháng",25e6,20e6,15e6,"Giả định.",fmt=VND)
inp("setup","Chi phí thiết lập ban đầu (tháng 1)","VND",1.5e9,1.2e9,0.9e9,"Giả định: phòng vận hành bảo mật, chứng nhận ISO 27001, hợp đồng và rà soát pháp lý về dữ liệu cá nhân Nhật (APPI).",fmt=VND,key_param=True)
section("Giới hạn vốn")
inp("gate1","Giới hạn vốn đợt đầu (12 tháng)","VND",5e9,5e9,5e9,"Theo câu hỏi đầu tư.",fmt=VND)
inp("gate2","Giới hạn vốn toàn dự án (36 tháng)","VND",15e9,15e9,15e9,"Theo câu hỏi đầu tư.",fmt=VND)
section("So sánh với Nhật")
inp("jp_sal","Lương năm nhóm nghề vận hành và quản lý CNTT tại Nhật","yên/năm",6098000,6098000,6098000,"Bộ Y tế, Lao động và Phúc lợi Nhật, job tag (shigoto.mhlw.go.jp, nghề 319): 6.098.000 yên/năm (khảo sát lương 2025, gồm làm thêm và thưởng).")
inp("jp_bur","Phí bảo hiểm phía doanh nghiệp tại Nhật","%",0.16,0.16,0.16,"Năm 2026 tại Tokyo: y tế 4,925% (tỷ lệ 9,85% chia đôi), hưu trí 9,15%, đóng góp hỗ trợ nuôi con; cộng bảo hiểm việc làm và tai nạn lao động (chưa đối chiếu văn bản 2026). Nguồn: kyoukaikenpo.or.jp, Money Forward (2026).",fmt=PCT,key_param=True)
inp("soc_ops","Phí vận hành giám sát trong giá bán (văn phòng 50 máy, tương ứng 1 khách hàng quy đổi)","yên/tháng",20000,20000,20000,"SOC99(50), IPA 6/11/2026.")
section("Chỉ tiêu hiệu quả")
inp("disc","Lãi suất chiết khấu","%/năm",0.10,0.10,0.10,"Giả định: chi phí vốn 10%/năm, cùng mức với dự án đào tạo nhân lực; thay bằng chi phí vốn của tập đoàn khi có. Giữ nguyên ở cả 3 kịch bản để kết quả chỉ khác nhau do vận hành.",fmt=PCT)
ts.freeze_panes="A6"

# ---------------- Dòng tiền
dt=sheet("Dòng tiền")
dt.column_dimensions["A"].width=44
M=36
rows=["Tháng","Khách hàng quy đổi mới","Khách hàng quy đổi rời đi","Khách hàng quy đổi đang phục vụ (cuối tháng)","Doanh thu giám sát (yên)","Hồ sơ đánh giá SCS","Doanh thu hỗ trợ hồ sơ SCS (yên)","Tổng doanh thu (VND)",
"Vị trí trực 24/7","Chuyên viên giám sát cấp 1 (người)","Chuyên viên phân tích cấp 2","Điều phối viên song ngữ Việt – Nhật","Hệ số tăng lương","Chi phí lương đầy đủ (VND)","Chi phí quản lý và vận hành chung (VND)","Chi phí công cụ, nền tảng và quản lý đối tác (VND)","Chi phí trực tiếp dịch vụ hỗ trợ hồ sơ SCS (VND)","Chi phí thiết lập (VND)","Tổng chi phí (VND)","Dòng tiền ròng (VND)","Dòng tiền lũy kế (VND)","Tháng có lãi (đánh dấu)","Hệ số chiết khấu","Dòng tiền ròng chiết khấu (VND)","Dòng tiền chiết khấu lũy kế (VND)","Tháng hoàn vốn có chiết khấu (đánh dấu)"]
R={name:i+2 for i,name in enumerate(rows)}
put(dt,"A1","Dòng tiền 36 tháng (hiển thị triệu đồng, giá trị ô tính bằng đồng; dòng ghi yên là yên)",H1)
for name,rr in R.items():
    c=dt.cell(row=rr,column=1,value=name.replace("(VND)","(triệu đồng)").replace("Tháng có lãi (đánh dấu)","Tháng có dòng tiền ròng dương (– là tháng âm; giá trị ô 999)").replace("Tháng hoàn vốn có chiết khấu (đánh dấu)","Tháng đã hoàn vốn có chiết khấu (– là chưa; giá trị ô 999)").replace("Chi phí lương đầy đủ","Tổng chi phí sử dụng lao động")); c.font=B if name in("Tổng doanh thu (VND)","Tổng chi phí (VND)","Dòng tiền ròng (VND)","Dòng tiền lũy kế (VND)") else BLK
lf=f"({P['months']}/12*(1+{P['ins']}+{P['union']}))"
for m in range(1,M+1):
    col=L(m+1); prev=L(m)
    dt.column_dimensions[col].width=13
    def f(name,formula,fmt=TR,font=BLK):
        c=dt[f"{col}{R[name]}"]; c.value=formula; c.number_format=fmt; c.font=font
    f("Tháng",m,'0',B)
    f("Khách hàng quy đổi mới",f"=IF({col}{R['Tháng']}>={P['start']},{P['new']},0)",'0.0',GRN)
    f("Khách hàng quy đổi rời đi",0 if m==1 else f"={prev}{R['Khách hàng quy đổi đang phục vụ (cuối tháng)']}*{P['churn']}",'0.0')
    f("Khách hàng quy đổi đang phục vụ (cuối tháng)",(f"={col}{R['Khách hàng quy đổi mới']}-{col}{R['Khách hàng quy đổi rời đi']}" if m==1 else f"={prev}{R['Khách hàng quy đổi đang phục vụ (cuối tháng)']}+{col}{R['Khách hàng quy đổi mới']}-{col}{R['Khách hàng quy đổi rời đi']}"),'0.0')
    f("Doanh thu giám sát (yên)",f"={col}{R['Khách hàng quy đổi đang phục vụ (cuối tháng)']}*{P['price']}",INT)
    f("Hồ sơ đánh giá SCS",f"=IF({col}{R['Tháng']}>={P['star_start']},{P['star_n']},0)",'0',GRN)
    f("Doanh thu hỗ trợ hồ sơ SCS (yên)",f"={col}{R['Hồ sơ đánh giá SCS']}*{P['star_p']}",INT)
    f("Tổng doanh thu (VND)",f"=({col}{R['Doanh thu giám sát (yên)']}+{col}{R['Doanh thu hỗ trợ hồ sơ SCS (yên)']})*{P['fx']}")
    f("Vị trí trực 24/7",f"=MAX(1,ROUNDUP({col}{R['Khách hàng quy đổi đang phục vụ (cuối tháng)']}/{P['cap']},0))",'0')
    f("Chuyên viên giám sát cấp 1 (người)",f"={col}{R['Vị trí trực 24/7']}*{P['fte']}",'0.0')
    f("Chuyên viên phân tích cấp 2",f"=ROUNDUP({col}{R['Vị trí trực 24/7']}/{P['l2r']},0)",'0')
    f("Điều phối viên song ngữ Việt – Nhật",f"=ROUNDUP({col}{R['Vị trí trực 24/7']}/{P['jpr']},0)",'0')
    f("Hệ số tăng lương",f"=(1+{P['g']})^INT(({col}{R['Tháng']}-1)/12)",'0.000')
    f("Chi phí lương đầy đủ (VND)",f"=({col}{R['Chuyên viên giám sát cấp 1 (người)']}*{P['l1']}*(1+{P['night']})+{col}{R['Chuyên viên phân tích cấp 2']}*{P['l2']}+{col}{R['Điều phối viên song ngữ Việt – Nhật']}*{P['jp']}+{P['mgrf']}*{P['mgr']})*{lf}*{col}{R['Hệ số tăng lương']}")
    f("Chi phí quản lý và vận hành chung (VND)",f"={col}{R['Chi phí lương đầy đủ (VND)']}*{P['ovh']}")
    f("Chi phí công cụ, nền tảng và quản lý đối tác (VND)",f"={P['tools']}+{P['partner']}")
    f("Chi phí trực tiếp dịch vụ hỗ trợ hồ sơ SCS (VND)",f"={col}{R['Doanh thu hỗ trợ hồ sơ SCS (yên)']}*{P['fx']}*{P['star_cost']}")
    f("Chi phí thiết lập (VND)",f"={P['setup']}" if m==1 else 0)
    f("Tổng chi phí (VND)",f"=SUM({col}{R['Chi phí lương đầy đủ (VND)']}:{col}{R['Chi phí thiết lập (VND)']})")
    f("Dòng tiền ròng (VND)",f"={col}{R['Tổng doanh thu (VND)']}-{col}{R['Tổng chi phí (VND)']}")
    f("Dòng tiền lũy kế (VND)",(f"={col}{R['Dòng tiền ròng (VND)']}" if m==1 else f"={prev}{R['Dòng tiền lũy kế (VND)']}+{col}{R['Dòng tiền ròng (VND)']}"))
    f("Tháng có lãi (đánh dấu)",f"=IF({col}{R['Dòng tiền ròng (VND)']}>=0,{col}{R['Tháng']},999)",'[=999]"–";0')
    f("Hệ số chiết khấu",f"=1/(1+{P['disc']})^({col}{R['Tháng']}/12)",'0.0000')
    f("Dòng tiền ròng chiết khấu (VND)",f"={col}{R['Dòng tiền ròng (VND)']}*{col}{R['Hệ số chiết khấu']}")
    f("Dòng tiền chiết khấu lũy kế (VND)",(f"={col}{R['Dòng tiền ròng chiết khấu (VND)']}" if m==1 else f"={prev}{R['Dòng tiền chiết khấu lũy kế (VND)']}+{col}{R['Dòng tiền ròng chiết khấu (VND)']}"))
    f("Tháng hoàn vốn có chiết khấu (đánh dấu)",f"=IF({col}{R['Dòng tiền chiết khấu lũy kế (VND)']}>=0,{col}{R['Tháng']},999)",'[=999]"–";0')
dt.freeze_panes="B3"
last=L(M+1)
def rng(name,a=2,b=M+1): return f"'Dòng tiền'!{L(a)}{R[name]}:{L(b)}{R[name]}"

# ---------------- Tóm tắt
tt=sheet("Tóm tắt")
wb.move_sheet("Tóm tắt",offset=-(len(wb.sheetnames)-2))
tt.column_dimensions["A"].width=58; tt.column_dimensions["B"].width=24; tt.column_dimensions["C"].width=56
put(tt,"A1","Kết quả chính (theo kịch bản đang chọn)",H1)
put(tt,"A2","Kịch bản"); put(tt,"B2",f"=CHOOSE('Thông số'!$D$3,\"Bất lợi\",\"Cơ sở\",\"Thuận lợi\")",GRN)
items=[
("Nhu cầu vốn tối đa trong 36 tháng (tỷ đồng)",f"=-MIN(0,MIN({rng('Dòng tiền lũy kế (VND)')}))/1e9",TY,"Âm sâu nhất của dòng tiền lũy kế."),
("Nhu cầu vốn tối đa trong 12 tháng đầu (tỷ đồng)",f"=-MIN(0,MIN({rng('Dòng tiền lũy kế (VND)',2,13)}))/1e9",TY,""),
("Tháng đầu tiên có dòng tiền ròng dương",f"=IF(MIN({rng('Tháng có lãi (đánh dấu)')})=999,\"Chưa có trong 36 tháng\",MIN({rng('Tháng có lãi (đánh dấu)')}))",'0',"Doanh thu tháng ≥ chi phí tháng."),
("Dòng tiền lũy kế cuối tháng 12 (tỷ đồng)",f"='Dòng tiền'!{L(13)}{R['Dòng tiền lũy kế (VND)']}/1e9",TY,""),
("Dòng tiền lũy kế cuối tháng 36 (tỷ đồng)",f"='Dòng tiền'!{last}{R['Dòng tiền lũy kế (VND)']}/1e9",TY,"Dương nghĩa là đã thu hồi vốn trong 36 tháng."),
("NPV 36 tháng (tỷ đồng)",f"=SUM({rng('Dòng tiền ròng chiết khấu (VND)')})/1e9",TY,"Giá trị hiện tại thuần của dòng tiền 36 tháng, chiết khấu theo lãi suất ở trang Thông số; chưa tính giá trị sau tháng 36."),
("IRR (%/năm)",f"=IFERROR((1+IRR({rng('Dòng tiền ròng (VND)')},0.01))^12-1,\"Không xác định\")",'0.0%',"Quy đổi từ IRR theo tháng. Không xác định khi dòng tiền ròng chưa chuyển sang dương đủ để bù phần đã chi."),
("Thời gian hoàn vốn có chiết khấu",f"=IF(MIN({rng('Tháng hoàn vốn có chiết khấu (đánh dấu)')})=999,\"Chưa hoàn vốn\",\"Tháng thứ \"&MIN({rng('Tháng hoàn vốn có chiết khấu (đánh dấu)')}))",'0',"Tháng đầu tiên dòng tiền chiết khấu lũy kế không còn âm; 'Chưa hoàn vốn' nghĩa là chưa đạt trong 36 tháng."),
("Số khách hàng quy đổi đang phục vụ cuối tháng 36",f"='Dòng tiền'!{last}{R['Khách hàng quy đổi đang phục vụ (cuối tháng)']}",'0',""),
("Số khách hàng quy đổi cần để hòa vốn hằng tháng, chỉ dịch vụ giám sát (năm 1)","='Hòa vốn'!C5",'0',"Xem trang 'Hòa vốn'."),
("Kiểm tra giới hạn vốn đợt đầu (5 tỷ trong 12 tháng)",None,None,""),
("Kiểm tra giới hạn vốn toàn dự án (15 tỷ)",None,None,""),
]
rr=4
for lab,fml,fmt,note in items:
    put(tt,f"A{rr}",lab,B if rr<6 else BLK)
    if fml: put(tt,f"B{rr}",fml,BLK,fmt)
    put(tt,f"C{rr}",note,BLK,al=WRAP)
    rr+=1
RT={lab:4+i for i,(lab,_,_,_) in enumerate(items)}
put(tt,f"B{RT['Kiểm tra giới hạn vốn đợt đầu (5 tỷ trong 12 tháng)']}",f"=IF(B{RT['Nhu cầu vốn tối đa trong 12 tháng đầu (tỷ đồng)']}*1e9<={P['gate1']},\"Không vượt giới hạn\",\"Vượt giới hạn: cần phê duyệt lại\")")
put(tt,f"B{RT['Kiểm tra giới hạn vốn toàn dự án (15 tỷ)']}",f"=IF(B{RT['Nhu cầu vốn tối đa trong 36 tháng (tỷ đồng)']}*1e9<={P['gate2']},\"Không vượt giới hạn\",\"Vượt giới hạn: dừng\")")
CH=rr+1   # chart block starts two rows below the last item
put(tt,f"A{CH}","Dòng tiền lũy kế (tỷ đồng) theo tháng",H2)
for m in range(1,M+1):
    tt.cell(row=CH+1,column=m+1,value=f"='Dòng tiền'!{L(m+1)}{R['Tháng']}").font=GRN
    c=tt.cell(row=CH+2,column=m+1,value=f"='Dòng tiền'!{L(m+1)}{R['Dòng tiền lũy kế (VND)']}/1e9"); c.font=GRN; c.number_format=TY
put(tt,f"A{CH+1}","Tháng"); put(tt,f"A{CH+2}","Lũy kế (tỷ đồng)")
ch=LineChart(); ch.title="Dòng tiền lũy kế (tỷ đồng)"; ch.y_axis.title="tỷ đồng"; ch.x_axis.title="Tháng"
ch.y_axis.title.overlay=False; ch.x_axis.title.overlay=False
ch.add_data(Reference(tt,min_col=1,max_col=M+1,min_row=CH+2,max_row=CH+2),from_rows=True,titles_from_data=True)
ch.set_categories(Reference(tt,min_col=2,max_col=M+1,min_row=CH+1,max_row=CH+1))
ch.height=10.5; ch.width=24; ch.legend=None; ch.roundedCorners=False
ch.x_axis.delete=False; ch.y_axis.delete=False; ch.x_axis.crosses="min"; ch.x_axis.tickLblPos="low"; ch.y_axis.tickLblPos="low"; ch.y_axis.number_format='0.0'; ch.y_axis.majorGridlines=None
if ch.title: pass
tt.add_chart(ch,f"A{CH+4}")

# ---------------- Hòa vốn
hv=sheet("Hòa vốn")
hv.column_dimensions["A"].width=52
put(hv,"A1","Điểm hòa vốn hằng tháng của dịch vụ giám sát (lương năm 1, chưa tính dịch vụ hỗ trợ hồ sơ SCS)",H1)
put(hv,"A2","Chi phí tháng khi phục vụ N khách hàng quy đổi = tổng chi phí sử dụng lao động theo số vị trí trực cần + chi phí quản lý và vận hành chung + chi phí công cụ, nền tảng và quản lý đối tác. Lợi nhuận tháng = N × giá × tỷ giá − chi phí. Kết quả = N nhỏ nhất (bước 10) có lợi nhuận ≥ 0.",BLK,al=WRAP)
hv.row_dimensions[2].height=30
put(hv,"A5","Theo kịch bản đang chọn: số khách hàng quy đổi cần",B)
# N list rows 40..139
N0=40; NN=100
put(hv,f"A{N0-1}","N (khách hàng quy đổi)",B)
def cost_expr(Ncell,cap):
    seats=f"MAX(1,ROUNDUP({Ncell}/{cap},0))"
    pay=f"(({seats})*{P['fte']}*{P['l1']}*(1+{P['night']})+ROUNDUP(({seats})/{P['l2r']},0)*{P['l2']}+ROUNDUP(({seats})/{P['jpr']},0)*{P['jp']}+{P['mgrf']}*{P['mgr']})*{lf}"
    return f"({pay}*(1+{P['ovh']})+{P['tools']}+{P['partner']})"
for i in range(NN):
    hv.cell(row=N0+i,column=1,value=10*(i+1)).font=BLK
combos=[]
# base combo: current scenario
combos.append(("cur",P['price'],P['fx'],P['cap']))
prices=[8000,10000,12000,14000]; caps=[100,150,200]; fxs=[145,158,170]
for p in prices:
    for cp in caps: combos.append((f"pc_{p}_{cp}",p,P['fx'],cp))
for p in prices:
    for fx in fxs: combos.append((f"pf_{p}_{fx}",p,fx,P['cap']))
CC={}
for k,(key,p,fx,cp) in enumerate(combos):
    col=L(k+5)  # helper from column E
    hv.cell(row=N0-1,column=k+5,value=key).font=Font(name="Arial",size=8,color="808080")
    for i in range(NN):
        rr=N0+i
        hv.cell(row=rr,column=k+5,value=f"=IF($A{rr}*{p}*{fx}-{cost_expr(f'$A{rr}',cp)}>=0,$A{rr},99999)").font=Font(name="Arial",size=8,color="808080")
    CC[key]=f"=IF(MIN({col}{N0}:{col}{N0+NN-1})=99999,\">1.000\",MIN({col}{N0}:{col}{N0+NN-1}))"
put(hv,"C5",CC["cur"],BLK,'0',fill=GREY)
put(hv,f"A{N0-3}","Bảng phụ (chữ xám): mỗi cột là một tổ hợp giá, tỷ giá, năng lực; ô = N nếu hòa vốn, 99999 nếu chưa.",Font(name="Arial",size=8,color="808080"))
# grid 1: price x cap
put(hv,"A8","Số khách hàng quy đổi cần theo giá thầu phụ và năng lực giám sát (tỷ giá theo kịch bản)",H2)
put(hv,"A9","Giá thầu phụ (yên/khách hàng quy đổi/tháng) \\ khách hàng quy đổi mỗi vị trí",B)
for j,cp in enumerate(caps): put(hv,f"{L(j+2)}9",cp,B,'0')
for i,p in enumerate(prices):
    put(hv,f"A{10+i}",p,B,INT)
    for j,cp in enumerate(caps): put(hv,f"{L(j+2)}{10+i}",CC[f"pc_{p}_{cp}"],BLK,'0')
# grid 2: price x fx
put(hv,"A16","Số khách hàng quy đổi cần theo giá thầu phụ và tỷ giá (năng lực theo kịch bản)",H2)
put(hv,"A17","Giá thầu phụ (yên/khách hàng quy đổi/tháng) \\ VND mỗi yên",B)
for j,fx in enumerate(fxs): put(hv,f"{L(j+2)}17",fx,B,'0')
for i,p in enumerate(prices):
    put(hv,f"A{18+i}",p,B,INT)
    for j,fx in enumerate(fxs): put(hv,f"{L(j+2)}{18+i}",CC[f"pf_{p}_{fx}"],BLK,'0')
put(hv,"A23","\">1.000\" nghĩa là không hòa vốn ở bất kỳ quy mô nào đến 1.000 khách hàng quy đổi: mỗi vị trí trực tăng thêm làm chi phí tăng nhiều hơn doanh thu nó mang lại.",BLK,al=WRAP)
hv.row_dimensions[23].height=30
# unit economics per seat
put(hv,"A25","Một vị trí trực 24/7 đạt công suất giả định (năm 1, kịch bản đang chọn)",H2)
put(hv,"A26","Doanh thu của vị trí trực đạt công suất giả định (VND/tháng)"); put(hv,"B26",f"={P['cap']}*{P['price']}*{P['fx']}",BLK,VND)
put(hv,"A27","Biến phí của một vị trí, gồm phần chuyên viên cấp 2 và điều phối viên (VND/tháng)")
put(hv,"B27",f"=({P['fte']}*{P['l1']}*(1+{P['night']})+{P['l2']}/{P['l2r']}+{P['jp']}/{P['jpr']})*{lf}*(1+{P['ovh']})",BLK,VND)
put(hv,"A28","Số dư đảm phí mỗi vị trí = doanh thu − biến phí, phần còn lại để bù chi phí cố định (VND/tháng)",B); put(hv,"B28","=B26-B27",B,VND)
put(hv,"A29","Giá thầu phụ tối thiểu để vị trí trực đạt công suất giả định tự bù chi phí (yên/khách hàng quy đổi)",B); put(hv,"B29",f"=B27/({P['cap']}*{P['fx']})",B,INT)
for c in "BCD": hv.column_dimensions[c].width=16

# ---------------- So sánh chi phí nhân sự
sn=sheet("So sánh chi phí nhân sự")
sn.column_dimensions["A"].width=66; sn.column_dimensions["B"].width=18
put(sn,"A1","So sánh chi phí người trực tại Nhật và tại Việt Nam",H1)
rows_sn=[
("Lương năm tại Nhật (yên)",f"={P['jp_sal']}",INT),
("Tổng chi phí sử dụng lao động một người tại Nhật mỗi tháng (yên)",f"=B3*(1+{P['jp_bur']})/12",INT),
("Chi phí một vị trí 24/7 tại Nhật mỗi tháng (yên)",f"=B4*{P['fte']}",INT),
("Phí vận hành giám sát trong giá bán cho văn phòng 50 máy (yên/tháng)",f"={P['soc_ops']}",INT),
("Số khách hàng quy đổi trên mỗi vị trí trực để phí vận hành giám sát bù chi phí nhân sự trực tại Nhật",f"=B5/B6",'0'),
("",None,None),
("Tổng chi phí sử dụng lao động một chuyên viên giám sát cấp 1 tại Việt Nam mỗi tháng (VND)",f"={P['l1']}*(1+{P['night']})*{lf}",VND),
("Quy ra yên",f"=B9/{P['fx']}",INT),
("Tỷ lệ chi phí Việt Nam / Nhật cho một người trực",f"=B10/B4",PCT),
]
for i,(lab,fml,fmt) in enumerate(rows_sn,3):
    put(sn,f"A{i}",lab,BLK)
    if fml: put(sn,f"B{i}",fml,BLK,fmt)
put(sn,"A13","Đọc kết quả: nếu nhà cung cấp Nhật dùng người trực tại Nhật, họ cần khoảng giá trị ở B7 khách hàng quy đổi mỗi vị trí chỉ để bù lương. Con số này là mốc để đặt năng lực giám sát trong mô hình (100–200 khách hàng quy đổi). Nhân sự đặt tại Nhật (nếu có, ở giai đoạn sau) tính theo lương Nhật như trên, không theo lương Việt Nam.",BLK,al=WRAP)
sn.row_dimensions[13].height=60

# ---------------- Bảng giá Otasuketai
bg=sheet("Bảng giá Otasuketai")
rows_csv=list(csv.reader(open(HERE.parent / "data" / "Bảng giá Otasuketai 2026.csv",encoding="utf-8-sig")))
hdr=rows_csv[0]; data=rows_csv[1:]
put(bg,"A1","Bảng giá Otasuketai (giá chưa thuế, yên). Nguồn: IPA, trang so sánh cập nhật 2/12/2026 và danh sách PDF 6/11/2026",H2)
numcols={5,6,7,8,9,10}
for j,h in enumerate(hdr): c=bg.cell(row=3,column=j+1,value=h); c.font=B; c.fill=HEAD; c.alignment=WRAP
for i,row in enumerate(data):
    for j,v in enumerate(row):
        if j in numcols and v not in ("",):
            try: v=int(float(v))
            except: pass
        c=bg.cell(row=4+i,column=j+1,value=v); c.font=BLK
        if j in numcols: c.number_format=INT
last_bg=3+len(data)
for j,w in enumerate([26,12,24,22,18,14,14,14,10,14,14,24,40]): bg.column_dimensions[L(j+1)].width=w
bg.freeze_panes="A4"
# stats
ep_rows=[4+i for i,row in enumerate(data) if row[0]=="Loại 1 - giám sát thiết bị đầu cuối"]
EP_A,EP_B=min(ep_rows),max(ep_rows)
assert EP_B-EP_A+1==len(ep_rows)
sr=last_bg+3
put(bg,f"A{sr}","Thống kê",H2)
A=f"$A$4:$A${last_bg}"; F=f"$F$4:$F${last_bg}"; G=f"$G$4:$G${last_bg}"; H_=f"$H$4:$H${last_bg}"
stats=[
("Số dịch vụ Loại 1 giám sát mạng",f"=COUNTIF({A},\"Loại 1 - giám sát mạng\")",'0'),
("… trong đó phí tháng đúng giá trần 10.000 yên",f"=COUNTIFS({A},\"Loại 1 - giám sát mạng\",{G},10000)",'0'),
("Số dịch vụ Loại 1 giám sát thiết bị đầu cuối",f"=COUNTIF({A},\"Loại 1 - giám sát thiết bị đầu cuối\")",'0'),
("Phí thấp nhất mỗi thiết bị, Loại 1 giám sát đầu cuối (yên)",f"=MIN(H{EP_A}:H{EP_B})",INT),
("Phí cao nhất mỗi thiết bị, Loại 1 giám sát đầu cuối (yên)",f"=MAX(H{EP_A}:H{EP_B})",INT),
("Số dịch vụ Loại 1 kết hợp",f"=COUNTIF({A},\"Loại 1 - kết hợp\")",'0'),
("Số dịch vụ Loại 2",f"=COUNTIF({A},\"Loại 2\")",'0'),
]
for i,(lab,fml,fmt) in enumerate(stats,sr+1):
    put(bg,f"A{i}",lab,BLK); 
    fml=fml.replace("MINIFS(","_xlfn.MINIFS(").replace("MAXIFS(","_xlfn.MAXIFS(")
    put(bg,f"F{i}",fml,BLK,fmt)

import sys; sys.path.insert(0,str(HERE))
from xl_layout import polish
polish(wb, footer="Trang &P / &N")
wb.save(HERE / "Mô hình tài chính mở rộng giám sát an ninh mạng sang Nhật Bản.xlsx")
print("ok",R['Dòng tiền lũy kế (VND)'])
