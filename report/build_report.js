const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell, WidthType,
  ShadingType, AlignmentType, LevelFormat, ImageRun, ExternalHyperlink, BorderStyle, Footer, PageNumber,
} = require("docx");

const FONT = "Arial";
const W = 9026; // A4 text width with 1" margins (DXA)

// "**đậm**" inside a string → bold runs
function runs(text, opts = {}) {
  const out = [];
  text.split(/(\*\*[^*]+\*\*)/).forEach((part) => {
    if (!part) return;
    if (part.startsWith("**")) out.push(new TextRun({ text: part.slice(2, -2), bold: true, font: FONT, ...opts }));
    else out.push(new TextRun({ text: part, font: FONT, ...opts }));
  });
  return out;
}
const P = (t, o = {}) => new Paragraph({ children: runs(t), spacing: { after: 120, line: 288 }, ...o });
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: t, font: FONT })] });
const B = (t) => new Paragraph({ numbering: { reference: "bul", level: 0 }, children: runs(t), spacing: { after: 80, line: 276 } });
const N = (t, inst = 1) => new Paragraph({ numbering: { reference: "num", level: 0, instance: inst }, children: runs(t), spacing: { after: 80, line: 276 } });
const N2 = (t) => N(t, 2);
const NOTE = (t) => new Paragraph({ children: runs(t, { size: 18, color: "555555" }), spacing: { after: 160 } });

const border = { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF" };
const borders = { top: border, bottom: border, left: border, right: border };
function table(headers, rows, widths, numericCols = []) {
  const total = widths.reduce((a, b) => a + b, 0);
  const cell = (t, i, head) => new TableCell({
    borders, width: { size: widths[i], type: WidthType.DXA },
    shading: head ? { fill: "DDE5F0", type: ShadingType.CLEAR, color: "auto" } : undefined,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({
      alignment: !head && numericCols.includes(i) ? AlignmentType.RIGHT : AlignmentType.LEFT,
      children: runs(String(t), { size: 19, bold: head ? true : undefined }),
    })],
  });
  return new Table({
    width: { size: total, type: WidthType.DXA }, columnWidths: widths,
    rows: [new TableRow({ tableHeader: true, cantSplit: true, children: headers.map((h, i) => cell(h, i, true)) }),
      ...rows.map((r) => new TableRow({ cantSplit: true, children: r.map((c, i) => cell(c, i, false)) }))],
  });
}
const gap = () => new Paragraph({ children: [], spacing: { after: 80 } });

// ---------------- nội dung
const body = [];
body.push(new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun({ text: "Báo cáo đầu tư: Mở rộng năng lực giám sát an ninh mạng sang thị trường Nhật Bản", font: FONT })] }));
body.push(new Paragraph({ children: runs("Người thực hiện: Trần Ánh Nguyệt", { color: "555555", size: 20 }), spacing: { after: 240 } }));

body.push(H1("1. Đặt vấn đề"));
body.push(P("Báo cáo trả lời câu hỏi đầu tư sau.")); body.push(P("Có nên đầu tư một khoản vốn có giới hạn (tối đa 15 tỷ đồng trong 3 năm, đợt đầu tối đa 5 tỷ đồng cho 12 tháng thí điểm với 1 đối tác Nhật) để mở rộng năng lực giám sát an ninh mạng sẵn có sang thị trường Nhật hay chưa? Nếu triển khai, giá thầu phụ và số khách hàng tối thiểu cần đạt để hoàn vốn là bao nhiêu?"));
body.push(P("**Doanh nghiệp đầu tư là một tập đoàn công nghệ Việt Nam đã có dịch vụ giám sát an ninh mạng trong nước; số liệu thị trường được dẫn nguồn; thông số chưa có dữ liệu trực tiếp được ghi là giả định và đánh giá mức ảnh hưởng bằng phân tích độ nhạy.**"));
body.push(B("Doanh nghiệp đã có nền tảng giám sát và dịch vụ giám sát, xử lý sự cố 24/7 trong nước. Khoản đầu tư là phần mở rộng, không xây từ đầu."));
body.push(B("Mô hình hợp tác: doanh nghiệp vừa và nhỏ ở Nhật (khách hàng cuối) mua gói dịch vụ của nhà cung cấp dịch vụ an ninh mạng Nhật (đối tác). Đối tác bán hàng, ký hợp đồng và làm việc trực tiếp với khách hàng; thiết bị và phần mềm đặt tại doanh nghiệp khách hàng, cảnh báo được gửi về trung tâm giám sát tại Việt Nam. Nhóm vận hành tại Việt Nam nhận cảnh báo, phân tích, xử lý ban đầu, và hỗ trợ kỹ thuật cho hồ sơ đánh giá bảo mật chuỗi cung ứng (SCS, các mức ★)."));
body.push(B("Dòng tiền tính theo tháng trong 36 tháng, bằng đồng, trước thuế thu nhập doanh nghiệp. Doanh thu nhận bằng yên."));
body.push(B("\"Khách hàng quy đổi\" là đơn vị tính số khách trong mô hình: 1 khách hàng quy đổi tương ứng 1 khách hàng cuối quy mô khoảng 50 người dùng (mỗi người dùng 1 máy), theo mức giá cho văn phòng 50 máy của dịch vụ SOC99. Số khách hàng trong báo cáo đều tính theo đơn vị này; \"gói\" và \"dịch vụ\" chỉ dùng cho sản phẩm thực tế trên thị trường, \"máy\" chỉ dùng khi nói về số máy trong văn phòng."));

body.push(H1("2. Bối cảnh thị trường Nhật"));
body.push(P("Doanh nghiệp vừa và nhỏ Nhật có rủi ro thật nhưng phần lớn chưa tự chi tiền cho bảo mật. Động lực mua đến từ khách hàng lớn, trợ cấp và hệ thống đánh giá SCS sắp vận hành."));
body.push(B("**Rủi ro.** Năm 2025 Nhật có 226 vụ mã độc tống tiền được báo cáo, 143 vụ ở doanh nghiệp vừa và nhỏ (DNNVV). Trong 92 vụ có trả lời về đường xâm nhập, 66,3% xâm nhập qua thiết bị VPN và 20,7% qua máy tính từ xa [1]. 46/89 đơn vị trả lời ghi nhận chi phí điều tra và khôi phục từ 10 triệu yên trở lên [2]."));
body.push(B("**Otasuketai¹.** Đây là chương trình của IPA (Cơ quan Thúc đẩy Công nghệ thông tin Nhật Bản) đăng ký các dịch vụ an ninh mạng trọn gói do doanh nghiệp tư nhân cung cấp cho doanh nghiệp vừa và nhỏ, gồm giám sát, đầu mối tư vấn, xử lý sự cố tại chỗ và bảo hiểm cơ bản. Hiện có 96 dịch vụ được đăng ký [7][8]. Khoảng 7% doanh nghiệp vừa và nhỏ biết đến dịch vụ và khoảng 2% đang sử dụng dịch vụ [3]."));
body.push(B("**Trợ cấp.** Chính phủ Nhật trợ cấp cho doanh nghiệp mua dịch vụ: khung \"thúc đẩy biện pháp bảo mật\" năm 2026 hỗ trợ 50.000–1,5 triệu yên, tối đa 1/2 phí với doanh nghiệp vừa và 2/3 với doanh nghiệp quy mô nhỏ, trong tối đa 2 năm [2]. Sau đó doanh nghiệp tự trả toàn bộ."));
body.push(B("**SCS²** (hệ thống đánh giá biện pháp an ninh mạng nhằm tăng cường chuỗi cung ứng). ★3 có 26 yêu cầu, hiệu lực 1 năm, tự đánh giá có chuyên gia xác nhận; ★4 có 43 yêu cầu, hiệu lực 3 năm, có đánh giá từ bên thứ ba; ưu tiên ô tô, bán dẫn, phân phối, tài chính [4]. IPA dự kiến nhận hồ sơ từ 3/2027 [5]."));
body.push(B("**Cạnh tranh.** IPA đang thử nghiệm miễn phí \"loại hình mới\" của Otasuketai với 15 nhà cung cấp để giúp doanh nghiệp nhỏ đạt ★3, ★4 [6]. Đã có dịch vụ giám sát dùng AI giá 500 yên/máy/tháng [7]."));
body.push(NOTE("¹ Otasuketai: tên chương trình, giữ nguyên cách đọc tiếng Nhật; nghĩa là \"đội hỗ trợ\". ² Đây là hệ thống đánh giá tự nguyện, không phải xếp hạng doanh nghiệp; nhóm vận hành tại Việt Nam chỉ hỗ trợ kỹ thuật chuẩn bị tài liệu và bằng chứng, không cấp hay xác nhận mức đánh giá."));


body.push(H1("3. Dữ liệu và phương pháp"));
body.push(P("Mô hình đi theo 6 bước, mỗi bước dùng số liệu có nguồn; thông số chưa có nguồn được đánh dấu trong file Excel và đánh giá mức ảnh hưởng bằng phân tích độ nhạy."));
body.push(N("**Nhu cầu:** chia khách hàng tiềm năng theo quy mô doanh nghiệp, xét động lực mua của từng nhóm. Dữ liệu: số vụ mã độc tống tiền năm 2025 (Sách trắng 2026, Cục Cảnh sát Quốc gia Nhật) [1]; tỷ lệ doanh nghiệp đang sử dụng dịch vụ Otasuketai (Khảo sát bảo mật doanh nghiệp vừa và nhỏ 2024, IPA, 4.191 doanh nghiệp) [3]; số doanh nghiệp theo quy mô (Thống kê số doanh nghiệp 2021, Cục Doanh nghiệp vừa và nhỏ Nhật) [9][10]."));
body.push(N("**Giá thầu phụ:** lấy phí vận hành giám sát trong giá bán, trừ phần chia cho đối tác (bù chi phí bán hàng, chăm sóc khách hàng và lợi nhuận của đối tác). Dữ liệu: giá bán của 96 dịch vụ (Danh sách và trang so sánh dịch vụ Otasuketai, IPA, 11–12/2026) [7][8]."));
body.push(N("**Chi phí nhân sự:** tính tổng chi phí sử dụng lao động của một chuyên viên giám sát tại Việt Nam (lương cộng bảo hiểm bắt buộc, kinh phí công đoàn, phụ cấp làm đêm), sau đó so với chi phí của một nhân sự vận hành CNTT tại Nhật. Dữ liệu: lương chuyên viên giám sát tại Việt Nam (tin tuyển dụng trên Glints, CareerLink; Báo cáo lương IT 2024–2025, ITviec) [18][19][20]; lương nhóm nghề vận hành CNTT tại Nhật (job tag, Bộ Y tế, Lao động và Phúc lợi Nhật) [17]; tỷ lệ bảo hiểm (MISA) [16]."));
body.push(N("**Năng lực giám sát:** ước lượng số khách hàng mà một vị trí giám sát trực 24/7 phục vụ được. Chưa có số đo trực tiếp, nên suy ra từ phí vận hành giám sát (bước 2) và chi phí nhân sự tại Nhật (bước 3)."));
body.push(N("**Dòng tiền:** lập dòng tiền theo tháng trong 36 tháng, doanh thu bằng yên, chi phí bằng đồng; chiết khấu theo lãi suất 10%/năm để tính NPV, IRR và thời gian hoàn vốn có chiết khấu. Dữ liệu: tỷ giá yên (Vietcombank, 7–8/2026) [15]; kết quả bước 1–4."));
body.push(N("**Kịch bản và độ nhạy:** so sánh 3 kịch bản bất lợi, cơ sở, thuận lợi, đổi đồng thời giá, tỷ giá, số khách, năng lực giám sát, lương và chi phí; tính số khách hàng quy đổi cần để hòa vốn theo giá thầu phụ, năng lực giám sát và tỷ giá. Dữ liệu: mô hình Excel lập từ bước 1–5."));

body.push(H1("4. Nhu cầu theo nhóm doanh nghiệp"));
body.push(P("Nhóm doanh nghiệp vừa có khả năng tạo lợi nhuận cao nhất cho nhà thầu phụ Việt Nam; nhóm tầm trung trả nhiều hơn mỗi khách nhưng cạnh tranh gắt và thiếu số liệu."));
body.push(table(
  ["Nhóm", "Số doanh nghiệp", "Động lực mua", "Vai trò nhóm vận hành tại Việt Nam", "Ưu tiên"],
  [
    ["Doanh nghiệp vừa", "≈512.000", "Yêu cầu từ khách hàng lớn, mức ★ của SCS và trợ cấp của nhà nước; 8,8% doanh nghiệp trên 101 lao động đang sử dụng dịch vụ Otasuketai", "Giám sát cho dịch vụ Loại 2, hỗ trợ hồ sơ đánh giá SCS", "1"],
    ["Doanh nghiệp tầm trung", "≈9.000", "83% doanh nghiệp thiếu nhân lực an ninh mạng (mọi quy mô) [12]; thị trường đã có dịch vụ SOC riêng cho nhóm này, giá từ 300.000 yên/tháng [13]", "Trực 24/7 phía sau nhà cung cấp Nhật", "2, cần thêm số liệu"],
    ["Doanh nghiệp quy mô nhỏ", "≈2.853.000", "Dưới 1% đang sử dụng dịch vụ Otasuketai; thiệt hại trung bình khoảng 200.000 yên mỗi sự cố [3]", "Xử lý cảnh báo cho dịch vụ giá rẻ", "3"],
    ["Doanh nghiệp lớn", "≈1.300", "Đã có SOC nội bộ hoặc dùng dịch vụ của nhà cung cấp lớn", "Ngoài phạm vi", "—"],
  ],
  [2000, 1150, 3100, 1876, 900], [1]));
body.push(NOTE("Doanh nghiệp vừa và nhỏ (DNNVV) theo luật Nhật: tối đa 300 lao động hoặc vốn 300 triệu yên với ngành sản xuất; bán buôn, dịch vụ: 100 lao động; bán lẻ: 50 lao động. Doanh nghiệp quy mô nhỏ: tối đa 20 lao động (thương mại, dịch vụ: 5). Doanh nghiệp vừa: DNNVV, không tính nhóm quy mô nhỏ. Doanh nghiệp tầm trung: trên ngưỡng DNNVV, tối đa 2.000 lao động [10]. Nguồn số doanh nghiệp: [9], [10]. Lợi nhuận ròng bình quân trên mỗi lao động năm 2023: doanh nghiệp tầm trung 6,03 triệu yên, DNNVV 1,46 triệu yên [11], tức khả năng chi trả chênh nhau khoảng 4 lần."));
body.push(P("Tỷ lệ số vụ mã độc tống tiền được báo cáo trên tổng số doanh nghiệp ở nhóm lớn và tầm trung cao hơn ở DNNVV khoảng 145 lần. Đây là tỷ lệ vụ được báo cáo, không phải xác suất bị tấn công, vì doanh nghiệp nhỏ có thể ít báo cáo hơn."));

body.push(H1("5. Giá thị trường và giá thầu phụ"));
body.push(P("IPA quy định giá trần cho dịch vụ Loại 1, nên khoản dành cho vận hành giám sát rất mỏng; giá thầu phụ hợp lý nằm trong khoảng 8.000–12.000 yên cho mỗi khách hàng quy đổi (50 người dùng)."));
body.push(B("Giá trần cho giám sát mạng Loại 1 là 10.000 yên/tháng; 17/33 dịch vụ lấy đúng mức giá trần này. Phí ban đầu dao động 0–500.000 yên, trung vị 240.000 yên (thiết bị UTM, khảo sát, lắp đặt) [8]."));
body.push(B("Giám sát thiết bị đầu cuối: 500–2.000 yên/máy/tháng, trung vị 1.800 yên [7]."));
body.push(B("Doanh nghiệp 10 máy dùng dịch vụ kết hợp Loại 1: trung vị khoảng 630.000 yên năm đầu và 240.000 yên/năm từ năm thứ hai."));
body.push(P("Trong toàn bộ nhóm Loại 2, chỉ có dịch vụ SOC99 của SecureEdge công bố riêng phí vận hành giám sát; giá tính theo số máy trong văn phòng [8]. Phí giám sát máy tính (phần mềm cài trên từng máy) tính riêng, 990 yên/máy/tháng."));
body.push(table(
  ["Số máy trong văn phòng", "Phí giám sát mạng mỗi tháng: bản quyền thiết bị và vận hành (yên)", "Trong đó phí vận hành giám sát (yên/tháng)", "Tỷ trọng trong tổng phí tháng (kể cả phí giám sát máy tính)"],
  [["50 máy", "41.850", "20.000", "22%"], ["100 máy", "69.600", "30.000", "18%"], ["200 máy", "96.700", "40.000", "14%"], ["300 máy", "138.600", "50.000", "11%"]],
  [1500, 2400, 2600, 2526], [1, 2, 3]));
body.push(gap());
body.push(P("Phí vận hành giám sát được chia giữa đối tác Nhật và nhà thầu phụ. Phần của đối tác dùng để bù chi phí bán hàng, chăm sóc khách hàng và tạo lợi nhuận cho đối tác. Chưa có số liệu công khai về tỷ lệ chia doanh thu, nên mô hình xét 3 mức giá thầu phụ: 40%, 50% và 60% phí vận hành giám sát, tức 8.000, 10.000 và 12.000 yên/tháng cho mỗi khách hàng quy đổi (kịch bản bất lợi, cơ sở, thuận lợi). Với hồ sơ đánh giá SCS, dịch vụ chẩn đoán mức ★ của một công ty Nhật có giá 500.000 yên trong 4–6 tuần [14]; mô hình giả định nhóm vận hành tại Việt Nam nhận 20–40% cho phần kỹ thuật."));

body.push(H1("6. Nhân sự và chi phí"));
body.push(P("Chi phí một chuyên viên giám sát cấp 1 tại Việt Nam chỉ bằng khoảng 27% chi phí một nhân sự vận hành và quản lý CNTT tại Nhật (2 vị trí không cùng chức danh); tạo lợi thế chi phí cho mô hình thầu phụ. Tuy vậy, phần chi phí cố định của nhóm vận hành (cấp 2, điều phối song ngữ, quản lý, công cụ) là thứ khiến dự án cần nhiều khách hàng quy đổi mới hòa vốn."));
body.push(table(
  ["Vị trí", "Lương gộp cơ sở (triệu đồng/tháng)", "Khoảng dùng trong kịch bản", "Nguồn"],
  [["Chuyên viên giám sát cấp 1", "16", "14–18", "Viettel Cyber Security Tier 1: 14–21 [18]; CareerLink, SOC: 10–20 [19]"],
   ["Chuyên viên phân tích cấp 2, trưởng ca", "35", "30–40", "CareerLink, 3–5 năm: 25–40 [19]"],
   ["Điều phối viên song ngữ Việt – Nhật", "35", "30–40", "Giả định, chưa đo"],
   ["Quản lý (0,5 người)", "60", "55–65", "ITviec 2024–2025, trung vị 60,6 [20]"]],
  [2300, 1900, 1700, 3126], [1, 2]));
body.push(gap());
body.push(B("Tổng chi phí sử dụng lao động = lương × 14/12 tháng (giả định 14 tháng lương mỗi năm) × (1 + 21,5% bảo hiểm bắt buộc + 2% kinh phí công đoàn) [16]; cấp 1 cộng thêm khoảng 10% phụ cấp làm đêm (Bộ luật Lao động 2019: làm đêm thêm ít nhất 30%, khoảng 1/3 số giờ) [21]."));
body.push(B("Toàn bộ nhóm vận hành đặt tại Việt Nam, không tuyển nhân sự tại Nhật. Ở kịch bản cơ sở, mỗi vị trí trực 24/7 cần 5 chuyên viên giám sát cấp 1; cứ 3 vị trí có 1 chuyên viên phân tích cấp 2 kiêm trưởng ca, cứ 4 vị trí có 1 điều phối viên song ngữ Việt – Nhật, cộng 0,5 quản lý kiêm nhiệm. Nhóm có 7,5 người từ tháng thứ 1 (tuyển trước khi có khách để kịp đào tạo) và 12,5 người từ tháng thứ 20, khi số khách cần thêm vị trí trực thứ 2."));
body.push(B("Điều phối viên song ngữ Việt – Nhật là đầu mối với đối tác: nhận yêu cầu, viết báo cáo sự cố bằng tiếng Nhật và tham gia họp. Người này làm giờ hành chính theo giờ Nhật; sự cố ngoài giờ được chuyên viên cấp 2 báo bằng văn bản theo mẫu. Nếu đối tác yêu cầu liên lạc bằng tiếng Nhật 24/7, cần 4–5 điều phối viên và chi phí tăng đáng kể."));
body.push(B("Trong báo cáo, \"vị trí trực 24/7\" là một vị trí công việc được duy trì liên tục 8.760 giờ/năm, là đơn vị tính năng lực vận hành chứ không phải một người; tính theo giờ công cần khoảng 4,87 người, mô hình lấy 5 người (3 ca 4 kíp)."));
body.push(B("Tại Nhật, nhóm nghề vận hành và quản lý CNTT có lương 6.098.000 yên/năm (khảo sát lương 2025, gồm làm thêm và thưởng) [17]. Cộng khoảng 16% phí bảo hiểm phía doanh nghiệp (y tế 4,925% tại Tokyo, hưu trí 9,15%, đóng góp hỗ trợ nuôi con, cùng bảo hiểm việc làm và tai nạn lao động) [22][23], một người tốn khoảng 589.000 yên/tháng, so với khoảng 160.500 yên cho chuyên viên giám sát cấp 1 tại Việt Nam."));
body.push(B("Năng lực giám sát suy ra từ giá Nhật: nếu tự trực tại Nhật, nhà cung cấp cần mỗi vị trí phục vụ khoảng 147 khách hàng quy đổi thì phí vận hành giám sát (20.000 yên/tháng cho mỗi khách hàng quy đổi) mới đủ bù chi phí nhân sự. Từ đó, mô hình lấy năng lực giám sát 100–200 khách hàng quy đổi, kịch bản cơ sở 150."));

body.push(H1("7. Kết quả mô hình tài chính"));
body.push(P("Với 1 đối tác, dự án chỉ hoàn vốn trong 3 năm ở kịch bản thuận lợi; kịch bản cơ sở có dòng tiền lũy kế âm 9,6 tỷ đồng sau 36 tháng và NPV âm 8,6 tỷ đồng."));
body.push(new Paragraph({ alignment: AlignmentType.CENTER, children: [new ImageRun({ type: "png", data: fs.readFileSync(__dirname + "/../charts/cash_flow_vi.png"), transformation: { width: 600, height: 315 }, altText: { title: "Dòng tiền lũy kế", description: "Dòng tiền lũy kế 36 tháng theo 3 kịch bản", name: "chart" } })] }));
body.push(NOTE("Nguồn: mô hình tài chính đi kèm, trang Dòng tiền."));
body.push(table(
  ["Kịch bản", "Vốn cần trong 12 tháng đầu (tỷ đồng)", "Vốn cần trong 36 tháng (tỷ đồng)", "Tháng đầu có dòng tiền ròng dương", "Số khách hàng quy đổi tháng 36"],
  [["Bất lợi", "6,4", "17,5", "Không có", "131"], ["Cơ sở", "4,6", "9,6", "Không có", "262"], ["Thuận lợi", "1,9", "1,9", "Tháng thứ 9", "434"]],
  [1500, 2000, 2000, 1726, 1800], [1, 2, 4]));
body.push(gap());
body.push(P("**Chỉ tiêu hiệu quả (36 tháng, lãi suất chiết khấu 10%/năm):**", { keepNext: true }));
body.push(table(
  ["Kịch bản", "NPV (tỷ đồng)", "IRR (%/năm)", "Thời gian hoàn vốn có chiết khấu"],
  [["Bất lợi", "−15,3", "Không xác định", "Chưa hoàn vốn"], ["Cơ sở", "−8,6", "Không xác định", "Chưa hoàn vốn"], ["Thuận lợi", "4,0", "98%", "Tháng thứ 23"]],
  [1800, 2000, 2200, 3026], [1, 2]));
body.push(gap());
body.push(P("Ở kịch bản bất lợi và cơ sở, dòng tiền ròng tháng nào cũng âm nên không có IRR. Ở kịch bản thuận lợi, IRR rất cao vì vốn bỏ ra nhỏ (tối đa 1,9 tỷ đồng) và dòng tiền ròng dương từ tháng thứ 9. NPV chỉ tính trong 36 tháng, chưa cộng giá trị của các năm sau; lãi suất chiết khấu 10%/năm là giả định, cần thay bằng chi phí vốn của tập đoàn."));
body.push(P("**Số khách hàng quy đổi cần để hòa vốn hằng tháng (dịch vụ giám sát, lương năm 1, tỷ giá 158 đồng/yên):**"));
body.push(table(
  ["Giá thầu phụ (yên/khách hàng quy đổi/tháng)", "100 khách hàng quy đổi mỗi vị trí", "150 khách hàng quy đổi mỗi vị trí", "200 khách hàng quy đổi mỗi vị trí"],
  [["8.000", "trên 1.000", "trên 1.000", "520"], ["10.000", "trên 1.000", "420", "330"], ["12.000", "trên 1.000", "270", "200"], ["14.000", "300", "230", "170"]],
  [2600, 2142, 2142, 2142], [1, 2, 3]));
body.push(gap());
body.push(P("\"Trên 1.000\" nghĩa là chưa hòa vốn kể cả khi đạt 1.000 khách hàng quy đổi, vì mỗi vị trí trực tăng thêm làm chi phí tăng nhiều hơn doanh thu nó mang lại. Ở kịch bản cơ sở, một vị trí trực 24/7 đạt công suất giả định (150 khách hàng quy đổi) tạo doanh thu 237 triệu đồng/tháng, biến phí 180 triệu đồng/tháng và số dư đảm phí 57 triệu đồng/tháng; cần khoảng 420 khách hàng quy đổi để tổng số dư đảm phí đủ bù khoảng 216 triệu đồng chi phí cố định mỗi tháng."));
body.push(NOTE("Số dư đảm phí = doanh thu − biến phí, là phần còn lại để bù chi phí cố định."));

body.push(H1("8. Rủi ro, giới hạn và việc cần kiểm chứng"));
body.push(B("**Năng lực giám sát** chưa có số đo trực tiếp; là biến nhạy nhất của mô hình."));
body.push(B("**Tỷ lệ chia doanh thu với đối tác, chi phí thiết lập, công cụ, lương điều phối viên song ngữ Việt – Nhật** là giả định, đã đánh dấu trong mô hình và đánh giá mức ảnh hưởng bằng phân tích độ nhạy."));
body.push(B("**Duy trì khách hàng:** chưa có số liệu về tỷ lệ duy trì khách hàng sau khi hết 2 năm trợ cấp."));
body.push(B("**Dữ liệu cá nhân:** nếu nhóm vận hành tại Việt Nam xử lý dữ liệu cá nhân, việc chuyển giao phải đáp ứng quy định của Luật Bảo vệ thông tin cá nhân của Nhật (APPI) về cung cấp cho bên thứ ba ở nước ngoài, tức một trong hai điều kiện: người có dữ liệu đồng ý, hoặc bên nhận có cơ chế bảo vệ tương đương (thường lập bằng hợp đồng) và bên chuyển giám sát việc thực hiện liên tục. Nhật ký kỹ thuật và cảnh báo không mặc nhiên là dữ liệu cá nhân, nên cần phân loại dữ liệu trước khi ký. Khách hàng có thể e ngại nhà cung cấp nước ngoài."));
body.push(B("**Tỷ giá:** doanh thu bằng yên, chi phí bằng đồng. Nếu đồng yên mất giá, số khách hàng cần để hòa vốn tăng mạnh: ở giá 10.000 yên, từ 420 lên 600 khách hàng quy đổi khi tỷ giá giảm từ 158 xuống 145 đồng/yên."));
body.push(B("**Chưa đưa vào mô hình:** khoản thuế phía Nhật có thể giữ lại trước khi thanh toán cho công ty Việt Nam (thuế khấu trừ tại nguồn), và chi phí chốt trước tỷ giá để tránh biến động (phòng ngừa rủi ro tỷ giá).")); body.push(B("**Giả định thuế:** dịch vụ xuất khẩu chịu thuế GTGT 0% tại Việt Nam nếu đáp ứng điều kiện. Tỷ lệ bảo hiểm việc làm và tai nạn lao động tại Nhật năm 2026 chưa đối chiếu với văn bản gốc, nên mức 16% là ước lượng."));

body.push(B("**Phạm vi thẩm định:** báo cáo xét thị trường, vận hành, nhân sự và tài chính từ góc nhìn doanh nghiệp đầu tư. Về pháp lý, báo cáo chỉ xét các quy định ảnh hưởng trực tiếp đến chi phí và rủi ro (Bộ luật Lao động 2019, Luật Bảo hiểm xã hội 2024, APPI); hợp đồng thầu phụ với đối tác Nhật cần bộ phận pháp chế rà soát trước khi ký. Hiệu quả kinh tế – xã hội không đánh giá riêng vì đây là dự án đầu tư của doanh nghiệp, quy mô vốn nhỏ; tác động có thể kể đến là tạo việc làm cho kỹ sư an ninh mạng và nhân sự biết tiếng Nhật tại Việt Nam, đồng thời mang về doanh thu bằng ngoại tệ."));

body.push(H1("9. Kết luận và kiến nghị"));
body.push(P("**Chưa nên đầu tư nếu chỉ có 1 đối tác Nhật và giá thầu phụ là 10.000 yên/tháng cho mỗi khách hàng quy đổi (50 người dùng).** Ở kịch bản cơ sở, nhu cầu vốn tối đa là 9,6 tỷ đồng; sau 36 tháng dòng tiền lũy kế vẫn âm 9,6 tỷ đồng, NPV âm 8,6 tỷ đồng (lãi suất chiết khấu 10%/năm)."));
body.push(B("Cần khoảng 420 khách hàng quy đổi (khoảng 21.000 người dùng) để hòa vốn hằng tháng, nhưng 1 đối tác dự kiến chỉ mang lại khoảng 260 khách hàng quy đổi sau 3 năm."));
body.push(B("Thí điểm 12 tháng cần 4,6 tỷ đồng, không vượt giới hạn 5 tỷ đồng. Rủi ro của giai đoạn thí điểm vì vậy có giới hạn, nhưng chỉ nên thí điểm khi đàm phán được các điều kiện dưới đây."));
body.push(B("Kết quả phụ thuộc chủ yếu vào hai yếu tố: giá thầu phụ và năng lực giám sát (số khách hàng quy đổi một vị trí trực 24/7 phục vụ được). Ở 12.000 yên và 200 khách hàng quy đổi mỗi vị trí, điểm hòa vốn giảm còn khoảng 200 khách hàng quy đổi; kịch bản thuận lợi hoàn vốn trong 3 năm (lũy kế tháng 36 dương 5,4 tỷ đồng, NPV 4,0 tỷ đồng, hoàn vốn có chiết khấu ở tháng thứ 23)."));
body.push(B("Kịch bản bất lợi vượt cả hai giới hạn vốn: cần 17,5 tỷ đồng trong 36 tháng."));

body.push(P("**Điều kiện triển khai và các mốc kiểm tra:**", { keepNext: true }));
body.push(P("Chỉ nên thí điểm nếu đạt điều kiện 1 trước khi ký; các mốc sau dựa trên lộ trình tăng số khách hàng quy đổi của kịch bản cơ sở.", { keepNext: true }));
body.push(N2("**Trước khi ký:** đối tác Nhật chấp nhận giá thầu phụ từ 12.000 yên/khách hàng quy đổi; chạy thử 1 tháng, đo trên số cảnh báo thực tế của từng khách hàng, cho thấy mỗi vị trí trực 24/7 phục vụ được từ 200 khách hàng quy đổi."));
body.push(N2("**Tháng thứ 6:** có từ 30 khách hàng quy đổi; nếu không đạt, dừng mở rộng và đánh giá lại phương án thí điểm."));
body.push(N2("**Tháng thứ 12:** vốn đã dùng không quá 5 tỷ đồng, có từ 80 khách hàng quy đổi và ít nhất 1 hồ sơ đánh giá SCS mỗi tháng; nếu không, dừng thí điểm."));
body.push(N2("**Năm thứ 2:** chỉ giải ngân tiếp khi số dư đảm phí của mỗi vị trí trực 24/7 đã dương và có thêm đối tác thứ hai."));
body.push(N2("**Bất kỳ lúc nào:** dừng dự án nếu tổng vốn vượt 15 tỷ đồng."));
body.push(N2("**Nhân sự đặt tại Nhật:** chỉ xét ở giai đoạn sau, tính theo lương Nhật như mục 6."));

body.push(H1("10. Nguồn"));
body.push(NOTE("Trình bày theo APA: Tác giả. (Năm, tháng). Tên tài liệu (in nghiêng). Nơi đăng. Đường dẫn. Tên tài liệu tiếng Nhật được dịch sang tiếng Việt."));
const src = [
  ["Cục Cảnh sát Quốc gia Nhật Bản", "2026", "Sách trắng Cảnh sát 2026", "Chương 3", "https://www.npa.go.jp/hakusyo/r08/honbun/html/cc3314000.html"],
  ["Canon Marketing Japan", "2026, tháng 11", "Trợ cấp cho dịch vụ Otasuketai năm 2026", "", "https://canon.jp/biz/solution/smb/info/re-261124"],
  ["IPA", "2025, tháng 5", "Khảo sát thực trạng bảo mật thông tin tại doanh nghiệp vừa và nhỏ năm 2024: bản tóm tắt", "", "https://www.ipa.go.jp/security/reports/sme/nl10bi000000fbx3-att/sme-gaiyou-report2024r1.pdf"],
  ["Bộ Kinh tế, Thương mại và Công nghiệp Nhật Bản", "2026, tháng 3", "Hệ thống đánh giá biện pháp an ninh mạng nhằm tăng cường chuỗi cung ứng (SCS)", "", "https://www.meti.go.jp/press/2025/03/20260327001/20260327001-a.pdf"],
  ["IPA", "không ghi năm", "Tờ giới thiệu hệ thống đánh giá SCS", "", "https://www.ipa.go.jp/security/scs/rcu1hd0000007ajp-att/scs_leaflet.pdf"],
  ["Impress Watch", "2026, tháng 9", "IPA thử nghiệm loại hình mới của dịch vụ Otasuketai", "", "https://internet.watch.impress.co.jp/docs/news/2141103.html"],
  ["IPA", "2026, tháng 12", "Trang so sánh dịch vụ Otasuketai", "Cập nhật ngày 2/12/2026", "https://www.ipa.go.jp/security/otasuketai-pr/hikaku/"],
  ["IPA", "2026, tháng 11", "Danh sách dịch vụ Otasuketai: giám sát mạng và Loại 2", "Cập nhật ngày 6/11/2026", "https://www.ipa.go.jp/security/otasuketai-pr/assets/pdf/nirui.pdf"],
  ["Cục Doanh nghiệp vừa và nhỏ Nhật Bản", "2023, tháng 12", "Số lượng doanh nghiệp vừa và nhỏ (số liệu năm 2021)", "", "https://www.chusho.meti.go.jp/koukai/chousa/chu_kigyocnt/2023/231213chukigyocnt.html"],
  ["Cục Kinh tế, Thương mại và Công nghiệp vùng Chugoku", "2024, tháng 10", "Định nghĩa doanh nghiệp tầm trung", "", "https://www.chugoku.meti.go.jp/r6fy/topic/chikei/pdf/241017_01.pdf"],
  ["Tokyo Shoko Research", "không ghi năm", "Lợi nhuận doanh nghiệp theo quy mô", "", "https://www.tsr-net.co.jp/data/detail/1198522_1527.html"],
  ["MM Research Institute (MM総研)", "2026, tháng 9", "Khảo sát an ninh mạng doanh nghiệp", "ScanNetSecurity", "https://scan.netsecurity.ne.jp/article/2026/09/15/56228.html"],
  ["Business Network", "không ghi năm", "Dịch vụ SOC của Canon ITS cho doanh nghiệp tầm trung", "", "https://businessnetwork.jp/?p=31682"],
  ["Frontier Advisory", "không ghi năm", "Dịch vụ chẩn đoán mức ★ của hệ thống đánh giá SCS", "Web Tan (PR TIMES)", "https://webtan.impress.co.jp/r/prtimes/items/000000020.000121694"],
  ["VTC News", "2026, tháng 8", "Tỷ giá yên Nhật ngày 1/8/2026", "Theo Vietcombank", "https://vtcnews.vn/1-yen-nhat-hom-nay-1-8-2026-doi-duoc-bao-nhieu-tien-viet-nam-ar1032119.html"],
  ["MISA", "2026", "Mức đóng bảo hiểm xã hội của doanh nghiệp", "", "https://amis.misa.vn/293015/muc-dong-bhxh-cua-doanh-nghiep/"],
  ["Bộ Y tế, Lao động và Phúc lợi Nhật Bản", "không ghi năm", "job tag: Vận hành và quản lý CNTT", "", "https://shigoto.mhlw.go.jp/User/Occupation/Detail/319"],
  ["Viettel Cyber Security", "không ghi năm", "Tin tuyển dụng Giám sát an toàn thông tin Tier 1", "Glints", "https://glints.com/vn/opportunities/jobs/bb24b93e-33a4-4a27-a09b-0df069e8af61"],
  ["CareerLink", "2026", "Mức lương ngành an ninh mạng", "", "https://www.careerlink.vn/cam-nang-viec-lam/?p=12732"],
  ["ITviec", "2025", "Báo cáo lương và thị trường tuyển dụng IT Việt Nam 2024–2025", "", "https://itviec.com/report/vietnam-it-salary-and-recruitment-market-2024-2025"],
  ["Thư viện Pháp luật", "không ghi năm", "Người lao động làm ca đêm được tính lương như thế nào?", "Theo Bộ luật Lao động 2019", "https://thuvienphapluat.vn/lao-dong-tien-luong/nguoi-lao-dong-lam-ca-dem-duoc-tinh-luong-nhu-the-nao-1537.html"],
  ["Hiệp hội Bảo hiểm Y tế toàn quốc Nhật Bản", "2026, tháng 2", "Tỷ lệ phí bảo hiểm năm 2026", "", "https://www.kyoukaikenpo.or.jp/g7/cat330/sb3130/r08/260216/"],
  ["Money Forward", "2026, tháng 6", "Tỷ lệ bảo hiểm xã hội năm 2026 (Tokyo)", "", "https://biz.moneyforward.com/payroll/templates/wp-content/uploads/2026/06/minibook_payroll_95091.pdf"],
];
src.forEach(([a, y, t, rest, u], i) => body.push(new Paragraph({
  spacing: { after: 80 }, indent: { left: 540, hanging: 540 },
  children: [
    new TextRun({ text: `[${i + 1}]\t${a}. (${y}). `, font: FONT, size: 19 }),
    new TextRun({ text: t, font: FONT, size: 19, italics: true }),
    new TextRun({ text: (rest ? `. ${rest}` : "") + ". ", font: FONT, size: 19 }),
    new ExternalHyperlink({ link: u, children: [new TextRun({ text: u, font: FONT, size: 17, style: "Hyperlink" })] }),
  ],
})));

const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: "Title", name: "Title", basedOn: "Normal", run: { font: FONT, size: 34, bold: true }, paragraph: { spacing: { before: 0, after: 120 }, keepNext: true } },
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 28, bold: true, color: "1F3A5F" }, paragraph: { spacing: { before: 300, after: 120 }, keepNext: true, outlineLevel: 0 } },
    ],
  },
  numbering: { config: [
    { reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } } } }] },
    { reference: "num", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 360 } } } }] },
  ] },
  sections: [{
    properties: { page: { margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: ["Trang ", PageNumber.CURRENT], font: FONT, size: 18 })] })] }) },
    children: body,
  }],
});
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(process.argv[2], b); console.log("ok"); });
