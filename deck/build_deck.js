// Bộ slide tiếng Việt, trình bày tuần tự: đặt vấn đề → dữ liệu, phương pháp → kết quả → kết luận.
// Số liệu lấy từ mô hình tài chính (cf_series.json) và báo cáo đi kèm.
const fs = require("fs");
const pptxgen = require("pptxgenjs");
// Tùy chọn: PPTX_THEME_HELPER trỏ tới module ghi màu theme vào file; không có thì giữ theme mặc định.
const applyTheme = process.env.PPTX_THEME_HELPER ? require(process.env.PPTX_THEME_HELPER).applyTheme : async () => {};
const OUT = process.argv[2];
const CF = JSON.parse(fs.readFileSync(__dirname + "/cf_series.json", "utf8"));

const THEME = {
  name: "Giam sat an ninh mang Nhat",
  headFontFace: "Arial", bodyFontFace: "Arial",
  colors: { dk1: "262626", lt1: "FFFFFF", dk2: "1F3864", lt2: "EEF2F8", accent1: "2F5597", accent2: "C55A11", accent3: "7F7F7F", accent4: "8FAADC", accent5: "D9E1F2", accent6: "548235", hlink: "2F5597", folHlink: "1F3864" },
};
const HEX = { navy: "1F3864", blue: "2F5597", orange: "C55A11", grey: "7F7F7F", tint: "EEF2F8", light: "BFCBE0", ink: "262626", green: "548235", red: "B23B3B" };

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.author = "Trần Ánh Nguyệt";
pres.title = "Mở rộng năng lực giám sát an ninh mạng sang thị trường Nhật Bản";
pres.theme = { headFontFace: "Arial", bodyFontFace: "Arial" };
const C = pres.SchemeColor;

pres.defineSlideMaster({
  title: "COVER", background: { color: HEX.navy },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 1.2, w: 8.4, h: 1.9, fontFace: "Arial", fontSize: 28, bold: true, color: C.background1, valign: "middle", align: "center" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 3.3, w: 8.4, h: 0.9, fontFace: "Arial", fontSize: 15, color: C.accent5, valign: "top", align: "center" }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT", background: { color: "FFFFFF" }, margin: [0.5, 0.5, 0.45, 0.5],
  objects: [{ placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.25, w: 9.0, h: 0.75, fontFace: "Arial", fontSize: 22, bold: true, color: C.text2, valign: "middle", align: "left", margin: 0 }, text: "" } }],
  slideNumber: { x: 9.0, y: 5.25, w: 0.5, h: 0.25, fontFace: "Arial", fontSize: 9, color: C.accent3, align: "right" },
});

const head = (s, t) => s.addText(t, { placeholder: "title" });
const T = (s, text, o) => s.addText(text, { isTextBox: true, fontFace: "Arial", color: C.text1, margin: 0, ...o });
const source = (s, t) => T(s, t, { x: 0.5, y: 5.05, w: 8.4, h: 0.3, fontSize: 9, color: C.accent3, valign: "bottom", objectName: "source" });
function card(s, x, y, w, h, name, title, body, o = {}) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: o.fill || HEX.tint }, line: { color: o.fill || HEX.tint }, objectName: name + "-bg" });
  T(s, title, { x: x + 0.18, y: y + 0.12, w: w - 0.36, h: 0.4, fontSize: o.headSize || 14, bold: true, color: o.headColor || C.text2, valign: "top", objectName: name + "-head" });
  T(s, body, { x: x + 0.18, y: y + (o.top || 0.55), w: w - 0.36, h: h - (o.top || 0.55) - 0.1, fontSize: o.size || 12, valign: "top", objectName: name + "-body", paraSpaceAfter: 4 });
}
const bullets = (arr) => arr.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < arr.length - 1 } }));
const chartBase = (extra) => ({
  catAxisLabelColor: "595959", valAxisLabelColor: "595959", catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
  dataLabelFontFace: "+mn-lt", legendFontFace: "+mn-lt", titleFontFace: "+mn-lt", catAxisLabelFontSize: 10, valAxisLabelFontSize: 10,
  valGridLine: { color: "E5E5E5", size: 0.5 }, catGridLine: { style: "none" }, dataLabelFontSize: 10, ...extra,
});
const th = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: HEX.navy } } });

// Bìa ---------------------------------------------------------------------------------------------
pres.addSection({ title: "Đặt vấn đề" });
{
  const s = pres.addSlide({ masterName: "COVER", sectionTitle: "Đặt vấn đề" });
  s.addText("MỞ RỘNG NĂNG LỰC GIÁM SÁT AN NINH MẠNG SANG THỊ TRƯỜNG NHẬT BẢN", { placeholder: "title" });
  s.addText("Thẩm định phương án cung ứng dịch vụ với vai trò nhà thầu phụ cho nhà cung cấp dịch vụ an ninh mạng Nhật Bản\nNgười thực hiện: Trần Ánh Nguyệt", { placeholder: "body" });
}

// 1. Đặt vấn đề ------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Đặt vấn đề" });
  head(s, "1. Đặt vấn đề");
  card(s, 0.5, 1.15, 4.4, 2.3, "q", "Câu hỏi đầu tư",
    "Có nên đầu tư một khoản vốn có giới hạn để mở rộng năng lực giám sát an ninh mạng sẵn có sang Nhật, với vai trò nhà thầu phụ cho nhà cung cấp dịch vụ an ninh mạng?\n\nNếu triển khai, giá thầu phụ và số khách hàng tối thiểu để hoàn vốn là bao nhiêu?", { size: 13 });
  card(s, 0.5, 3.6, 4.4, 1.5, "a", "Mô hình hợp tác",
    "Doanh nghiệp vừa và nhỏ ở Nhật mua gói dịch vụ của nhà cung cấp Nhật (đối tác). Đối tác bán hàng và chăm sóc khách hàng; tập đoàn giám sát an ninh mạng 24/7 từ Việt Nam với vai trò nhà thầu phụ.", { size: 12 });
  const rows = [
    [{ text: "Phạm vi thẩm định", options: { colspan: 2, bold: true, color: "FFFFFF", fill: { color: HEX.navy } } }],
    ["Giới hạn vốn toàn dự án", "15 tỷ đồng trong 3 năm"],
    ["Đợt đầu (thí điểm)", "≤ 5 tỷ đồng, 12 tháng, 1 đối tác Nhật"],
    ["Vai trò nhóm vận hành tại Việt Nam", "Nhận cảnh báo, phân tích, xử lý ban đầu; hỗ trợ kỹ thuật hồ sơ đánh giá SCS"],
    [{ text: "Quy ước tính", options: { colspan: 2, bold: true, color: "FFFFFF", fill: { color: HEX.navy } } }],
    ["Khách hàng", "1 khách hàng quy đổi = văn phòng 50 người dùng (mức giá cho văn phòng 50 máy của SOC99)"],
    ["Dòng tiền", "Theo tháng, 36 tháng, trước thuế; thu bằng yên, chi bằng đồng"],
  ];
  s.addTable(rows, { x: 5.1, y: 1.15, w: 4.4, colW: [1.55, 2.85], fontFace: "Arial", fontSize: 11, valign: "middle", margin: 0.06, border: { type: "solid", pt: 0.5, color: "D9D9D9" }, objectName: "scope" });
  s.addNotes("Câu hỏi có hai phần: có nên làm không, và nếu làm thì cần giá và số khách tối thiểu bao nhiêu. Doanh nghiệp đã có nền tảng giám sát và dịch vụ 24/7 trong nước, nên khoản đầu tư là phần mở rộng.");
}

// 2. Bối cảnh -------------------------------------------------------------------------------------
pres.addSection({ title: "Bối cảnh, dữ liệu và phương pháp" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Bối cảnh, dữ liệu và phương pháp" });
  head(s, "2. Bối cảnh thị trường Nhật");
  const stats = [
    ["143/226", "vụ mã độc tống tiền năm 2025 xảy ra ở doanh nghiệp vừa và nhỏ; 66% xâm nhập qua thiết bị VPN", "Cục Cảnh sát Quốc gia Nhật"],
    ["≈ 2%", "doanh nghiệp vừa và nhỏ đang sử dụng dịch vụ Otasuketai¹; dưới 1% ở doanh nghiệp quy mô nhỏ", "IPA, khảo sát 2024 (4.191 doanh nghiệp)"],
    ["≤ 2/3", "phí dịch vụ được trợ cấp, tối đa 2 năm; sau đó doanh nghiệp tự trả toàn bộ", "Trợ cấp số hóa và AI 2026 của Chính phủ Nhật, trả cho doanh nghiệp mua dịch vụ"],
  ];
  stats.forEach(([num, txt, src], i) => {
    const y = 1.15 + i * 1.18;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y, w: 5.2, h: 1.05, rectRadius: 0.08, fill: { color: HEX.tint }, line: { color: HEX.tint }, objectName: `stat-${i}-bg` });
    T(s, num, { x: 0.65, y, w: 1.45, h: 1.05, fontSize: 22, bold: true, color: C.accent1, valign: "middle", objectName: `stat-${i}-num` });
    T(s, [{ text: txt, options: { breakLine: true } }, { text: src, options: { fontSize: 9, color: HEX.grey } }], { x: 2.15, y: y + 0.1, w: 3.45, h: 0.9, fontSize: 11.5, valign: "middle", objectName: `stat-${i}-txt` });
  });
  card(s, 5.9, 1.15, 3.6, 3.4, "scs", "Hệ thống đánh giá SCS²",
    bullets(["★3: 26 yêu cầu, tự đánh giá có chuyên gia xác nhận, hiệu lực 1 năm", "★4: 43 yêu cầu, có đánh giá từ bên thứ ba, hiệu lực 3 năm", "Dự kiến nhận hồ sơ từ 3/2027; ưu tiên ô tô, bán dẫn, phân phối, tài chính", "Khách hàng lớn có thể yêu cầu nhà cung cấp trong chuỗi cung ứng đạt mức ★ phù hợp"]), { size: 12 });
  source(s, "¹ Otasuketai: chương trình của IPA đăng ký các dịch vụ an ninh mạng trọn gói cho doanh nghiệp vừa và nhỏ (nghĩa là \"đội hỗ trợ\"). ² Hệ thống đánh giá biện pháp an ninh mạng nhằm tăng cường chuỗi cung ứng; tự nguyện, không phải xếp hạng.");
  s.addNotes("Rủi ro có thật nhưng doanh nghiệp nhỏ ít tự chi tiền. Động lực mua đến từ bên ngoài: trợ cấp và yêu cầu của khách hàng lớn qua SCS.");
}

// 3. Dữ liệu và phương pháp -------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Bối cảnh, dữ liệu và phương pháp" });
  head(s, "3. Dữ liệu và phương pháp");
  const hd = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: HEX.navy } } });
  const st = (t) => ({ text: t, options: { bold: true, color: C.text2 } });
  const rows = [
    [hd("Bước"), hd("Cách làm"), hd("Dữ liệu")],
    [st("1. Nhu cầu"), "Chia khách hàng tiềm năng theo quy mô doanh nghiệp, xét động lực mua của từng nhóm",
     "Số vụ mã độc tống tiền năm 2025 (Sách trắng 2026, Cục Cảnh sát Quốc gia Nhật); tỷ lệ doanh nghiệp đang sử dụng dịch vụ Otasuketai (Khảo sát bảo mật doanh nghiệp vừa và nhỏ 2024, IPA); số doanh nghiệp theo quy mô (Thống kê số doanh nghiệp 2021, Cục Doanh nghiệp vừa và nhỏ Nhật)"],
    [st("2. Giá thầu phụ"), "Lấy phí vận hành giám sát trong giá bán, trừ phần chia cho đối tác (bù chi phí bán hàng, chăm sóc khách hàng và lợi nhuận của đối tác)",
     "Giá bán của 96 dịch vụ (Danh sách và trang so sánh dịch vụ Otasuketai, IPA, 11–12/2026)"],
    [st("3. Chi phí nhân sự"), "Tính tổng chi phí sử dụng lao động của một chuyên viên giám sát tại Việt Nam, sau đó so với chi phí của một nhân sự vận hành CNTT tại Nhật",
     "Lương chuyên viên giám sát tại Việt Nam (tin tuyển dụng trên Glints, CareerLink; Báo cáo lương IT 2024–2025, ITviec); lương nhóm nghề vận hành CNTT tại Nhật (job tag, Bộ Y tế, Lao động và Phúc lợi Nhật)"],
    [st("4. Năng lực giám sát"), "Ước lượng số khách hàng quy đổi mà một vị trí trực 24/7 phục vụ được",
     "Phí vận hành giám sát (bước 2) và chi phí nhân sự tại Nhật (bước 3)"],
    [st("5. Dòng tiền"), "Lập dòng tiền theo tháng trong 36 tháng; tính NPV, IRR, thời gian hoàn vốn",
     "Tỷ giá yên (Vietcombank, 7–8/2026); kết quả bước 1–4"],
    [st("6. Kịch bản và độ nhạy"), "So sánh 3 kịch bản; tính số khách hàng cần để hòa vốn theo giá thầu phụ, năng lực giám sát và tỷ giá",
     "Mô hình Excel lập từ bước 1–5"],
  ];
  s.addTable(rows, { x: 0.5, y: 1.05, w: 9.0, colW: [1.55, 3.05, 4.4], fontFace: "Arial", fontSize: 10, valign: "middle", margin: 0.05, border: { type: "solid", pt: 0.5, color: "D9D9D9" }, objectName: "method" });
  source(s, "Các thông số chưa có nguồn trực tiếp (năng lực giám sát, tỷ lệ chia doanh thu, chi phí thiết lập, lương điều phối viên song ngữ Việt – Nhật) là giả định, được đánh dấu riêng trong mô hình Excel và đánh giá mức ảnh hưởng bằng phân tích độ nhạy.");
}

// 4. Nhu cầu theo nhóm ------------------------------------------------------------------------------
pres.addSection({ title: "Kết quả phân tích" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết quả phân tích" });
  head(s, "4. Nhu cầu theo nhóm doanh nghiệp");
  const pri = (t, hi) => ({ text: t, options: { bold: true, color: hi ? HEX.blue : HEX.grey, align: "center" } });
  const rows = [
    [th("Nhóm"), th("Số doanh nghiệp"), th("Động lực mua"), th("Vai trò nhóm vận hành tại Việt Nam"), th("Ưu tiên")],
    ["Doanh nghiệp vừa", "≈ 512.000", "Yêu cầu từ khách hàng lớn, mức ★ của SCS và trợ cấp của nhà nước; 8,8% doanh nghiệp trên 101 lao động đang sử dụng dịch vụ Otasuketai", "Giám sát cho dịch vụ Loại 2, hỗ trợ hồ sơ đánh giá SCS", pri("1", true)],
    ["Doanh nghiệp tầm trung", "≈ 9.000", "83% doanh nghiệp thiếu nhân lực an ninh mạng; thị trường đã có dịch vụ SOC riêng cho nhóm này, giá từ 300.000 yên/tháng", "Trực 24/7 phía sau nhà cung cấp Nhật", pri("2", true)],
    ["Doanh nghiệp quy mô nhỏ", "≈ 2.853.000", "Dưới 1% đang sử dụng dịch vụ Otasuketai; thiệt hại trung bình khoảng 200.000 yên mỗi sự cố", "Xử lý cảnh báo cho dịch vụ giá rẻ", pri("3")],
    ["Doanh nghiệp lớn", "≈ 1.300", "Đã có SOC nội bộ hoặc dùng dịch vụ của nhà cung cấp lớn", "Ngoài phạm vi", pri("—")],
  ];
  s.addTable(rows, { x: 0.5, y: 1.15, w: 9.0, colW: [1.35, 1.2, 3.75, 2.0, 0.7], fontFace: "Arial", fontSize: 10.5, valign: "middle", margin: 0.06, border: { type: "solid", pt: 0.5, color: "D9D9D9" }, objectName: "segments" });
  T(s, "Doanh nghiệp vừa và nhỏ theo luật Nhật: tối đa 300 lao động hoặc vốn 300 triệu yên (sản xuất); bán buôn, dịch vụ: 100 lao động; bán lẻ: 50 lao động. Doanh nghiệp quy mô nhỏ: tối đa 20 lao động (thương mại, dịch vụ: 5). Doanh nghiệp vừa: doanh nghiệp vừa và nhỏ, không tính nhóm quy mô nhỏ. Doanh nghiệp tầm trung: trên ngưỡng doanh nghiệp vừa và nhỏ, tối đa 2.000 lao động.", { x: 0.5, y: 3.8, w: 9.0, h: 0.75, fontSize: 9.5, color: HEX.grey, objectName: "def" });
  source(s, "Nguồn: Cục Doanh nghiệp vừa và nhỏ Nhật (2021), METI, IPA 2024, MM総研 (9/2026), Canon ITS.");
}

// 5. Giá thị trường ---------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết quả phân tích" });
  head(s, "5. Giá thị trường và giá thầu phụ");
  s.addChart(pres.charts.BAR, [
    { name: "Bản quyền thiết bị", labels: ["50 máy", "100 máy", "200 máy", "300 máy"], values: [21850, 39600, 56700, 88600] },
    { name: "Vận hành giám sát", labels: ["50 máy", "100 máy", "200 máy", "300 máy"], values: [20000, 30000, 40000, 50000] },
  ], chartBase({ x: 0.5, y: 1.05, w: 5.3, h: 3.4, barDir: "col", barGrouping: "stacked", chartColors: ["BFCBE0", "2F5597"], showValue: true, dataLabelPosition: "ctr", dataLabelColor: "262626", dataLabelFormatCode: "#,##0", valAxisLabelFormatCode: "#,##0",
    showLegend: true, legendPos: "b", legendFontSize: 10, showTitle: true, title: "Dịch vụ SOC99: phí giám sát mạng mỗi tháng theo số máy trong văn phòng (yên)", titleFontSize: 11, titleColor: "1F3864", valAxisHidden: true, valGridLine: { style: "none" } }));
  T(s, "Chưa gồm phí giám sát máy tính (phần mềm cài trên từng máy): 990 yên/máy/tháng.", { x: 0.5, y: 4.5, w: 5.3, h: 0.3, fontSize: 10, color: HEX.grey, objectName: "pc-note" });
  card(s, 6.0, 1.05, 3.5, 3.75, "price", "Từ giá bán đến giá thầu phụ",
    bullets(["IPA quy định giá trần cho dịch vụ Loại 1: giám sát mạng không quá 10.000 yên/tháng; 17/33 dịch vụ lấy đúng mức giá trần này.", "SOC99 (dịch vụ Loại 2) là dịch vụ duy nhất công bố riêng phí vận hành giám sát: 20.000 yên/tháng cho văn phòng 50 máy.", "Phí vận hành giám sát được chia giữa đối tác Nhật và nhà thầu phụ. Phần của đối tác dùng để bù chi phí bán hàng, chăm sóc khách hàng và tạo lợi nhuận cho đối tác.", "Mô hình xét 3 mức giá thầu phụ: 40%, 50% và 60% phí vận hành giám sát, tức 8.000, 10.000 và 12.000 yên/tháng cho mỗi khách hàng quy đổi¹."]), { size: 10.5 });
  source(s, "¹ Khách hàng quy đổi: đơn vị tính số khách trong mô hình, 1 khách hàng quy đổi tương ứng một văn phòng 50 máy. Nguồn: danh sách dịch vụ Otasuketai Loại 2 (IPA, 6/11/2026) và trang so sánh dịch vụ (IPA, 2/12/2026).");
}

// 6. Nhân sự ---------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết quả phân tích" });
  head(s, "6. Chi phí nhân sự và năng lực giám sát");
  s.addChart(pres.charts.BAR, [{ name: "Chi phí một nhân sự mỗi tháng", labels: ["Chuyên viên giám sát tại Việt Nam", "Nhân sự vận hành CNTT tại Nhật"], values: [160500, 589000] }],
    chartBase({ x: 0.5, y: 1.05, w: 4.4, h: 2.35, barDir: "bar", chartColors: ["2F5597", "BFCBE0"], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "#,##0", dataLabelColor: "262626", valAxisHidden: true, valGridLine: { style: "none" },
      showLegend: false, showTitle: true, title: "Chi phí một nhân sự mỗi tháng, gồm lương, bảo hiểm và phụ cấp (yên)", titleFontSize: 11, titleColor: "1F3864", catAxisLabelFontSize: 10.5 }));
  const k = [
    ["27%", "Chi phí một chuyên viên giám sát tại Việt Nam chỉ bằng khoảng 27% chi phí một nhân sự vận hành CNTT tại Nhật, tạo lợi thế chi phí cho mô hình thầu phụ."],
    ["5 người", "Để duy trì một vị trí trực 24/7 trong 8.760 giờ mỗi năm, cần 5 chuyên viên làm luân phiên theo 3 ca, 4 kíp."],
    ["147", "Nếu tự trực tại Nhật, nhà cung cấp cần mỗi vị trí phục vụ khoảng 147 khách hàng quy đổi thì phí vận hành giám sát mới đủ bù chi phí nhân sự. Từ đó, mô hình lấy năng lực giám sát 100–200 khách hàng, kịch bản cơ sở 150."],
  ];
  const kh = [1.0, 1.0, 1.55];
  let ky = 1.05;
  k.forEach(([n, t], i) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.1, y: ky, w: 4.4, h: kh[i], rectRadius: 0.08, fill: { color: HEX.tint }, line: { color: HEX.tint }, objectName: `k-${i}-bg` });
    T(s, n, { x: 5.22, y: ky, w: 1.05, h: kh[i], fontSize: 18, bold: true, color: C.accent1, valign: "middle", objectName: `k-${i}-n` });
    T(s, t, { x: 6.3, y: ky + 0.06, w: 3.1, h: kh[i] - 0.12, fontSize: 10.5, valign: "middle", objectName: `k-${i}-t` });
    ky += kh[i] + 0.1;
  });
  card(s, 0.5, 3.5, 4.4, 1.4, "team", "Nhóm vận hành đặt tại Việt Nam (kịch bản cơ sở)",
    "Mỗi vị trí trực: 5 chuyên viên cấp 1. Thêm 1 chuyên viên cấp 2, 1 điều phối viên song ngữ Việt – Nhật làm giờ hành chính, 0,5 quản lý. Tổng 7,5 người từ tháng thứ 1, 12,5 người từ tháng thứ 20.", { size: 11, headSize: 12, top: 0.42 });
  source(s, "Lương: Viettel Cyber Security, CareerLink, ITviec; Bộ Y tế, Lao động và Phúc lợi Nhật (job tag, 6.098.000 yên/năm). Chi phí gồm 14 tháng lương, bảo hiểm, phụ cấp làm đêm. Hai vị trí so sánh không cùng chức danh.");
}

// 7. Dòng tiền -------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết quả phân tích" });
  head(s, "7. Dòng tiền lũy kế 36 tháng theo ba kịch bản");
  const labels = Array.from({ length: 36 }, (_, i) => String(i + 1));
  s.addChart(pres.charts.LINE, [
    { name: "Bất lợi", labels, values: CF.bat_loi },
    { name: "Cơ sở", labels, values: CF.co_so },
    { name: "Thuận lợi", labels, values: CF.thuan_loi },
  ], chartBase({ x: 0.5, y: 1.05, w: 5.2, h: 3.85, chartColors: ["7F7F7F", "2F5597", "BFCBE0"], lineSize: 2, lineDataSymbol: "none", showLegend: true, legendPos: "b", legendFontSize: 10,
    valAxisLabelFormatCode: "0", showValAxisTitle: true, valAxisTitle: "tỷ đồng", valAxisTitleFontSize: 10, valAxisTitleColor: "595959", catAxisLabelFrequency: 5, catAxisLabelPos: "low",
    showTitle: true, title: "Dòng tiền lũy kế (tỷ đồng)", titleFontSize: 12, titleColor: "1F3864" }));
  const rows = [
    [th("Kịch bản"), th("Vốn cần trong 12 tháng đầu"), th("Dòng tiền lũy kế sau 36 tháng"), th("NPV (chiết khấu 10%/năm)")],
    ["Bất lợi", "6,4 tỷ", { text: "−17,5 tỷ", options: { color: HEX.red, bold: true } }, { text: "−15,3 tỷ", options: { color: HEX.red } }],
    [{ text: "Cơ sở", options: { bold: true } }, { text: "4,6 tỷ", options: { bold: true } }, { text: "−9,6 tỷ", options: { color: HEX.red, bold: true } }, { text: "−8,6 tỷ", options: { color: HEX.red, bold: true } }],
    ["Thuận lợi", "1,9 tỷ", { text: "+5,4 tỷ", options: { color: HEX.green, bold: true } }, { text: "+4,0 tỷ", options: { color: HEX.green } }],
  ];
  s.addTable(rows, { x: 5.9, y: 1.05, w: 3.6, colW: [0.81, 0.93, 0.93, 0.93], fontFace: "Arial", fontSize: 9.5, valign: "middle", margin: 0.04, border: { type: "solid", pt: 0.5, color: "D9D9D9" }, objectName: "scen" });
  T(s, [
    { text: "Giới hạn vốn: tối đa 5 tỷ đồng trong 12 tháng đầu và 15 tỷ đồng cho cả dự án.", options: { bold: true, color: HEX.navy, breakLine: true } },
    ...bullets(["Kịch bản cơ sở không vượt giới hạn vốn nhưng sau 36 tháng vẫn chưa hoàn vốn.", "Chỉ kịch bản thuận lợi có dòng tiền ròng dương từ tháng thứ 9 và hoàn vốn (có tính chiết khấu) ở tháng thứ 23.", "Kịch bản bất lợi vượt cả hai giới hạn vốn."]),
  ], { x: 5.9, y: 2.75, w: 3.6, h: 2.2, fontSize: 10.5, valign: "top", paraSpaceAfter: 4, objectName: "scen-note" });
  source(s, "Nguồn: mô hình tài chính đi kèm, trang Dòng tiền. Kịch bản đổi đồng thời giá, tỷ giá, số khách, năng lực giám sát, lương và chi phí.");
}

// 8. Hòa vốn ---------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết quả phân tích" });
  head(s, "8. Số khách hàng quy đổi cần để hòa vốn hằng tháng");
  const cell = (v, base) => ({ text: v, options: { align: "center", bold: !!base, fill: { color: v.startsWith("trên") ? "F2DCDB" : base ? "D9E1F2" : "FFFFFF" } } });
  const rows = [
    [th("Giá thầu phụ (yên/khách hàng quy đổi)"), th("100 khách hàng quy đổi/vị trí"), th("150 khách hàng quy đổi/vị trí"), th("200 khách hàng quy đổi/vị trí")],
    ["8.000", cell("trên 1.000"), cell("trên 1.000"), cell("520")],
    ["10.000", cell("trên 1.000"), cell("420", true), cell("330")],
    ["12.000", cell("trên 1.000"), cell("270"), cell("200")],
    ["14.000", cell("300"), cell("230"), cell("170")],
  ];
  s.addTable(rows, { x: 0.5, y: 1.15, w: 5.6, colW: [1.7, 1.3, 1.3, 1.3], fontFace: "Arial", fontSize: 12, valign: "middle", margin: 0.06, rowH: 0.48, border: { type: "solid", pt: 0.5, color: "D9D9D9" }, objectName: "be" });
  T(s, "Ô xanh: kịch bản cơ sở. Ô hồng: chưa hòa vốn kể cả khi đạt 1.000 khách hàng quy đổi. Tỷ giá 158 đồng/yên, lương năm 1, chỉ dịch vụ giám sát.", { x: 0.5, y: 3.7, w: 5.6, h: 0.6, fontSize: 10.5, color: HEX.grey, objectName: "be-note" });
  card(s, 6.3, 1.15, 3.2, 3.6, "seat", "Một vị trí trực 24/7",
    bullets(["Công suất: 150 khách hàng quy đổi (kịch bản cơ sở)", "Doanh thu: 237 triệu đồng/tháng", "Biến phí: 180 triệu đồng/tháng", "Số dư đảm phí¹: 57 triệu đồng/tháng", "Cần khoảng 420 khách hàng quy đổi để tổng số dư đảm phí đủ bù khoảng 216 triệu đồng chi phí cố định mỗi tháng."]), { size: 12 });
  source(s, "¹ Số dư đảm phí = doanh thu − biến phí, là phần còn lại để bù chi phí cố định. Nguồn: mô hình tài chính đi kèm, trang Hòa vốn.");
}

// 9. Rủi ro -----------------------------------------------------------------------------------------
pres.addSection({ title: "Kết luận" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết luận" });
  head(s, "9. Rủi ro và giới hạn");
  const items = [
    ["Năng lực giám sát", "Chưa có số đo trực tiếp; là biến nhạy nhất của mô hình."],
    ["Thông số chưa có nguồn", "Tỷ lệ chia doanh thu, chi phí thiết lập, công cụ, lương điều phối viên song ngữ Việt – Nhật."],
    ["Duy trì khách hàng", "Chưa có số liệu về tỷ lệ duy trì khách hàng sau khi hết 2 năm trợ cấp."],
    ["Dữ liệu cá nhân", "Chuyển dữ liệu cá nhân sang Việt Nam phải đáp ứng một trong hai điều kiện của APPI: người có dữ liệu đồng ý, hoặc bên nhận có cơ chế bảo vệ tương đương và được giám sát liên tục; khách hàng có thể e ngại."],
    ["Tỷ giá", "Thu bằng yên, chi bằng đồng. Nếu đồng yên mất giá, số khách hàng cần để hòa vốn tăng mạnh: từ 420 lên 600 khi tỷ giá giảm từ 158 xuống 145 đồng/yên."],
    ["Chưa tính", "Khoản thuế phía Nhật có thể giữ lại trước khi thanh toán cho công ty Việt Nam (thuế khấu trừ tại nguồn), và chi phí chốt trước tỷ giá để tránh biến động (phòng ngừa rủi ro tỷ giá)."],
  ];
  items.forEach(([t, d], i) => {
    const col = i % 2, row = Math.floor(i / 2);
    card(s, 0.5 + col * 4.6, 1.1 + row * 1.32, 4.4, 1.2, `r-${i}`, t, d, { size: 10.5, headSize: 12.5, top: 0.44 });
  });
}

// 10. Kết luận --------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết luận" });
  head(s, "10. Kết luận và kiến nghị");
  card(s, 0.5, 1.1, 4.3, 3.85, "concl", "Kết luận",
    bullets(["Chưa nên đầu tư nếu chỉ có 1 đối tác Nhật và giá thầu phụ là 10.000 yên/tháng cho mỗi khách hàng quy đổi.", "Ở kịch bản cơ sở, nhu cầu vốn tối đa là 9,6 tỷ đồng; sau 36 tháng dòng tiền lũy kế vẫn âm 9,6 tỷ đồng, NPV âm 8,6 tỷ đồng.", "Cần khoảng 420 khách hàng quy đổi để hòa vốn hằng tháng, nhưng 1 đối tác dự kiến chỉ mang lại khoảng 260 khách hàng sau 3 năm.", "Kết quả phụ thuộc chủ yếu vào hai yếu tố: giá thầu phụ và năng lực giám sát."]), { size: 13, fill: "D9E1F2" });
  T(s, "Điều kiện triển khai và các mốc kiểm tra", { x: 5.0, y: 1.1, w: 4.5, h: 0.4, fontSize: 14, bold: true, color: C.text2, objectName: "ms-head" });
  const ms = [
    ["Trước khi ký", "đối tác chấp nhận giá thầu phụ từ 12.000 yên; chạy thử 1 tháng cho thấy mỗi vị trí trực phục vụ được từ 200 khách hàng quy đổi.", 0.78],
    ["Tháng thứ 6", "có từ 30 khách hàng quy đổi; nếu không đạt, dừng mở rộng và đánh giá lại phương án thí điểm.", 0.6],
    ["Tháng thứ 12", "vốn đã dùng không quá 5 tỷ đồng, có từ 80 khách hàng quy đổi và ít nhất 1 hồ sơ đánh giá SCS mỗi tháng; nếu không, dừng thí điểm.", 0.78],
    ["Năm thứ 2", "chỉ giải ngân tiếp khi số dư đảm phí của mỗi vị trí trực đã dương và có thêm đối tác thứ hai.", 0.62],
    ["Bất kỳ lúc nào", "dừng dự án nếu tổng vốn vượt 15 tỷ đồng.", 0.45],
  ];
  let y = 1.55;
  ms.forEach(([t, d, h], i) => {
    s.addShape(pres.shapes.OVAL, { x: 5.0, y: y + (h - 0.32) / 2, w: 0.32, h: 0.32, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: `ms-${i}-dot` });
    T(s, String(i + 1), { x: 5.0, y: y + (h - 0.32) / 2, w: 0.32, h: 0.32, fontSize: 10.5, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: `ms-${i}-n` });
    T(s, [{ text: t + ": ", options: { bold: true, color: HEX.navy } }, { text: d }], { x: 5.45, y, w: 4.05, h, fontSize: 10.5, valign: "middle", objectName: `ms-${i}-t` });
    y += h + 0.08;
  });
}

// 11. Nguồn ----------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết luận" });
  head(s, "Nguồn chính");
  // Trình bày theo APA: Tác giả. (Năm). Tên tài liệu (in nghiêng). Nơi đăng.
  const ref = (list) => list.flatMap(([a, y, t, rest], i) => [
    { text: `${a}. (${y}). `, options: { paraSpaceAfter: 7 } },
    { text: t, options: { italic: true } },
    { text: (rest ? `. ${rest}` : "") + ".", options: { breakLine: i < list.length - 1 } },
  ]);
  const left = [
    ["Cục Cảnh sát Quốc gia Nhật Bản", "2026", "Sách trắng Cảnh sát 2026", "Chương 3"],
    ["IPA", "2025, tháng 5", "Khảo sát thực trạng bảo mật thông tin tại doanh nghiệp vừa và nhỏ năm 2024"],
    ["IPA", "2026, tháng 11–12", "Danh sách và trang so sánh dịch vụ Otasuketai"],
    ["Bộ Kinh tế, Thương mại và Công nghiệp Nhật Bản", "2026, tháng 3", "Hệ thống đánh giá biện pháp an ninh mạng nhằm tăng cường chuỗi cung ứng (SCS)"],
    ["Cục Doanh nghiệp vừa và nhỏ Nhật Bản", "2023, tháng 12", "Số lượng doanh nghiệp vừa và nhỏ (số liệu năm 2021)"],
    ["Canon Marketing Japan", "2026, tháng 11", "Trợ cấp cho dịch vụ Otasuketai năm 2026"],
    ["MM Research Institute", "2026, tháng 9", "Khảo sát an ninh mạng doanh nghiệp", "ScanNetSecurity"],
  ];
  const right = [
    ["Bộ Y tế, Lao động và Phúc lợi Nhật Bản", "không ghi năm", "job tag: Vận hành và quản lý CNTT"],
    ["ITviec", "2025", "Báo cáo lương IT Việt Nam 2024–2025"],
    ["CareerLink", "2026", "Mức lương ngành an ninh mạng"],
    ["Viettel Cyber Security", "không ghi năm", "Tin tuyển dụng Giám sát an toàn thông tin Tier 1", "Glints"],
    ["Quốc hội", "2019", "Bộ luật Lao động", "Luật số 45/2019/QH14"],
    ["Quốc hội", "2024", "Luật Bảo hiểm xã hội", "Luật số 41/2024/QH15"],
    ["Hiệp hội Bảo hiểm Y tế toàn quốc Nhật Bản", "2026, tháng 2", "Tỷ lệ phí bảo hiểm năm 2026"],
    ["VTC News", "2026, tháng 8", "Tỷ giá yên Nhật ngày 1/8/2026", "Theo Vietcombank"],
  ];
  T(s, ref(left), { x: 0.5, y: 1.05, w: 4.4, h: 3.85, fontSize: 10.5, valign: "top", objectName: "src-l" });
  T(s, ref(right), { x: 5.1, y: 1.05, w: 4.4, h: 3.85, fontSize: 10.5, valign: "top", objectName: "src-r" });
  source(s, "Danh sách đầy đủ kèm đường dẫn: mục Nguồn trong báo cáo Word.");
}

pres.writeFile({ fileName: OUT }).then(async () => { await applyTheme(OUT, THEME); console.log("ok"); });
