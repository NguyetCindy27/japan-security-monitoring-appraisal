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
    "Doanh nghiệp vừa và nhỏ ở Nhật mua gói dịch vụ của nhà cung cấp Nhật (đối tác). Đối tác bán hàng và làm việc với khách hàng; tập đoàn làm thầu phụ, giám sát 24/7 từ Việt Nam.", { size: 12 });
  const rows = [
    [{ text: "Phạm vi thẩm định", options: { colspan: 2, bold: true, color: "FFFFFF", fill: { color: HEX.navy } } }],
    ["Trần vốn toàn dự án", "15 tỷ đồng trong 3 năm"],
    ["Đợt đầu (thí điểm)", "≤ 5 tỷ đồng, 12 tháng, 1 đối tác Nhật"],
    ["Vai trò nhóm vận hành tại Việt Nam", "Nhận cảnh báo, phân tích, xử lý ban đầu; hỗ trợ kỹ thuật hồ sơ đánh giá SCS"],
    [{ text: "Quy ước tính", options: { colspan: 2, bold: true, color: "FFFFFF", fill: { color: HEX.navy } } }],
    ["Khách hàng", "1 khách hàng quy đổi = 50 người dùng (bậc 50 máy của SOC99)"],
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
    ["143/226", "vụ mã độc tống tiền năm 2025 xảy ra ở doanh nghiệp vừa và nhỏ; 66% vào qua thiết bị VPN", "Cục Cảnh sát Quốc gia Nhật"],
    ["≈ 2%", "doanh nghiệp vừa và nhỏ đã dùng dịch vụ Otasuketai¹; dưới 1% ở doanh nghiệp quy mô nhỏ", "IPA, khảo sát 2024 (4.191 doanh nghiệp)"],
    ["≤ 2/3", "phí dịch vụ được trợ cấp, tối đa 2 năm; sau đó khách tự trả toàn bộ", "Chương trình trợ cấp số hóa và AI 2026"],
  ];
  stats.forEach(([num, txt, src], i) => {
    const y = 1.15 + i * 1.18;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y, w: 5.2, h: 1.05, rectRadius: 0.08, fill: { color: HEX.tint }, line: { color: HEX.tint }, objectName: `stat-${i}-bg` });
    T(s, num, { x: 0.65, y, w: 1.45, h: 1.05, fontSize: 22, bold: true, color: C.accent1, valign: "middle", objectName: `stat-${i}-num` });
    T(s, [{ text: txt, options: { breakLine: true } }, { text: src, options: { fontSize: 9, color: HEX.grey } }], { x: 2.15, y: y + 0.1, w: 3.45, h: 0.9, fontSize: 11.5, valign: "middle", objectName: `stat-${i}-txt` });
  });
  card(s, 5.9, 1.15, 3.6, 3.4, "scs", "Hệ thống đánh giá SCS²",
    bullets(["★3: 26 yêu cầu, tự đánh giá có chuyên gia xác nhận, hiệu lực 1 năm", "★4: 43 yêu cầu, có đánh giá từ bên thứ ba, hiệu lực 3 năm", "Dự kiến nhận hồ sơ từ 3/2027; ưu tiên ô tô, bán dẫn, phân phối, tài chính", "Khách hàng lớn có thể yêu cầu nhà cung ứng đạt mức ★ phù hợp"]), { size: 12 });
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
     "Số vụ mã độc tống tiền năm 2025 (Sách trắng 2026, Cục Cảnh sát Quốc gia Nhật); tỷ lệ doanh nghiệp đã dùng dịch vụ Otasuketai (Khảo sát bảo mật doanh nghiệp vừa và nhỏ 2024, IPA); số doanh nghiệp theo quy mô (Thống kê số doanh nghiệp 2021, Cục Doanh nghiệp vừa và nhỏ Nhật)"],
    [st("2. Giá thầu phụ"), "Lấy phần phí vận hành giám sát trong giá bán, trừ phần đối tác giữ lại cho bán hàng, chăm sóc khách hàng và lợi nhuận",
     "Giá bán của 96 dịch vụ (Danh sách và trang so sánh dịch vụ Otasuketai, IPA, 11–12/2026)"],
    [st("3. Chi phí nhân sự"), "Tính tổng chi phí sử dụng lao động của một chuyên viên giám sát tại Việt Nam, sau đó so với chi phí của một nhân sự vận hành CNTT tại Nhật",
     "Lương chuyên viên giám sát tại Việt Nam (tin tuyển dụng trên Glints, CareerLink; Báo cáo lương IT 2024–2025, ITviec); lương nhóm nghề vận hành CNTT tại Nhật (job tag, Bộ Y tế, Lao động và Phúc lợi Nhật)"],
    [st("4. Năng lực giám sát"), "Ước lượng số khách hàng mà một vị trí giám sát trực 24/7 phục vụ được",
     "Phí vận hành giám sát (bước 2) và chi phí nhân sự tại Nhật (bước 3)"],
    [st("5. Dòng tiền"), "Lập dòng tiền theo tháng trong 36 tháng; tính NPV, IRR, thời gian hoàn vốn",
     "Tỷ giá yên (Vietcombank, 7–8/2026); kết quả bước 1–4"],
    [st("6. Kịch bản và độ nhạy"), "So sánh 3 kịch bản; tính số khách hàng hòa vốn theo giá, năng lực giám sát, tỷ giá",
     "Mô hình Excel lập từ bước 1–5"],
  ];
  s.addTable(rows, { x: 0.5, y: 1.05, w: 9.0, colW: [1.55, 3.05, 4.4], fontFace: "Arial", fontSize: 10, valign: "middle", margin: 0.05, border: { type: "solid", pt: 0.5, color: "D9D9D9" }, objectName: "method" });
  source(s, "Thông số chưa có nguồn trực tiếp là giả định (năng lực giám sát, tỷ lệ chia doanh thu, chi phí thiết lập, lương điều phối viên song ngữ Việt – Nhật), được đánh dấu trong mô hình Excel và đánh giá mức ảnh hưởng bằng phân tích độ nhạy.");
}

// 4. Nhu cầu theo nhóm ------------------------------------------------------------------------------
pres.addSection({ title: "Kết quả phân tích" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết quả phân tích" });
  head(s, "4. Nhu cầu theo nhóm doanh nghiệp");
  const pri = (t, hi) => ({ text: t, options: { bold: true, color: hi ? HEX.blue : HEX.grey, align: "center" } });
  const rows = [
    [th("Nhóm"), th("Số doanh nghiệp"), th("Động lực mua"), th("Vai trò nhóm vận hành tại Việt Nam"), th("Ưu tiên")],
    ["Vừa (DNNVV, trừ quy mô nhỏ)", "≈ 512.000", "Khách hàng lớn yêu cầu, ★ SCS, trợ cấp; 8,8% doanh nghiệp trên 101 lao động đã dùng Otasuketai", "Giám sát cho dịch vụ Loại 2, hỗ trợ hồ sơ đánh giá SCS", pri("1", true)],
    ["Tầm trung", "≈ 9.000", "83% doanh nghiệp thiếu nhân lực an ninh mạng; đã có dịch vụ riêng từ 300.000 yên/tháng", "Trực 24/7 phía sau nhà cung cấp Nhật", pri("2", true)],
    ["Quy mô nhỏ", "≈ 2.853.000", "Dưới 1% đã dùng; thiệt hại trung bình khoảng 200.000 yên mỗi sự cố", "Xử lý cảnh báo cho dịch vụ giá rẻ", pri("3")],
    ["Lớn", "≈ 1.300", "Có SOC nội bộ hoặc nhà cung cấp lớn", "Ngoài phạm vi", pri("—")],
  ];
  s.addTable(rows, { x: 0.5, y: 1.15, w: 9.0, colW: [1.2, 1.4, 3.6, 2.1, 0.7], fontFace: "Arial", fontSize: 11, valign: "middle", margin: 0.06, border: { type: "solid", pt: 0.5, color: "D9D9D9" }, objectName: "segments" });
  T(s, "Tầm trung: tối đa 2.000 lao động, không thuộc nhóm doanh nghiệp vừa và nhỏ. Quy mô nhỏ: tối đa 20 lao động (thương mại, dịch vụ: 5).", { x: 0.5, y: 4.45, w: 9.0, h: 0.4, fontSize: 10.5, color: HEX.grey, objectName: "def" });
  source(s, "Nguồn: Cục Doanh nghiệp vừa và nhỏ Nhật (2021), METI, IPA 2024, MM総研 (9/2026), Canon ITS.");
}

// 5. Giá thị trường ---------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết quả phân tích" });
  head(s, "5. Giá thị trường và giá thầu phụ");
  s.addChart(pres.charts.BAR, [
    { name: "Bản quyền thiết bị", labels: ["50 máy", "100 máy", "200 máy", "300 máy"], values: [21850, 39600, 56700, 88600] },
    { name: "Vận hành giám sát", labels: ["50 máy", "100 máy", "200 máy", "300 máy"], values: [20000, 30000, 40000, 50000] },
  ], chartBase({ x: 0.5, y: 1.1, w: 5.3, h: 3.75, barDir: "col", barGrouping: "stacked", chartColors: ["BFCBE0", "2F5597"], showValue: true, dataLabelPosition: "ctr", dataLabelColor: "262626", dataLabelFormatCode: "#,##0", valAxisLabelFormatCode: "#,##0",
    showLegend: true, legendPos: "b", legendFontSize: 10, showTitle: true, title: "Dịch vụ SOC99: phí phần mạng mỗi tháng (yên)", titleFontSize: 12, titleColor: "1F3864", valAxisHidden: true, valGridLine: { style: "none" } }));
  card(s, 6.0, 1.1, 3.5, 3.75, "price", "Từ giá bán đến giá thầu phụ",
    bullets(["Loại 1 bị trần giá: 17/33 dịch vụ giám sát mạng lấy đúng 10.000 yên/tháng", "Chỉ SOC99 tách phần vận hành: 20.000 yên cho bậc 50 máy", "Đối tác Nhật giữ phần bán hàng và chăm sóc khách", "Giá thầu phụ = 40–60% phần vận hành → 8.000–12.000 yên mỗi khách hàng quy đổi"]), { size: 12 });
  source(s, "Nguồn: IPA, danh sách dịch vụ Otasuketai Loại 2 (6/11/2026) và trang so sánh (2/12/2026).");
}

// 6. Nhân sự ---------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết quả phân tích" });
  head(s, "6. Chi phí nhân sự và năng lực giám sát");
  s.addChart(pres.charts.BAR, [{ name: "Tổng chi phí sử dụng lao động mỗi người mỗi tháng", labels: ["Chuyên viên trực tại Việt Nam", "Nhân sự vận hành CNTT tại Nhật"], values: [160500, 589000] }],
    chartBase({ x: 0.5, y: 1.1, w: 4.6, h: 2.35, barDir: "bar", chartColors: ["2F5597", "BFCBE0"], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "#,##0", dataLabelColor: "262626", valAxisHidden: true, valGridLine: { style: "none" },
      showLegend: false, showTitle: true, title: "Tổng chi phí sử dụng lao động mỗi người mỗi tháng (yên)", titleFontSize: 12, titleColor: "1F3864", catAxisLabelFontSize: 11 }));
  const k = [
    ["27%", "chi phí tham chiếu tại Việt Nam so với Nhật (cấp 1 Việt Nam so với nhóm nghề vận hành CNTT Nhật, không cùng chức danh)"],
    ["5 người", "cho một vị trí trực 24/7 (8.760 giờ/năm; mô hình 3 ca 4 kíp)"],
    ["147", "khách hàng quy đổi mỗi vị trí, mức nhà cung cấp Nhật cần để phí vận hành bù lương người trực tại Nhật"],
  ];
  k.forEach(([n, t], i) => {
    const y = 1.1 + i * 1.27;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.3, y, w: 4.2, h: 1.12, rectRadius: 0.08, fill: { color: HEX.tint }, line: { color: HEX.tint }, objectName: `k-${i}-bg` });
    T(s, n, { x: 5.45, y, w: 1.3, h: 1.12, fontSize: 20, bold: true, color: C.accent1, valign: "middle", objectName: `k-${i}-n` });
    T(s, t, { x: 6.8, y: y + 0.08, w: 2.6, h: 0.96, fontSize: 11.5, valign: "middle", objectName: `k-${i}-t` });
  });
  card(s, 0.5, 3.55, 4.6, 1.38, "team", "Nhóm vận hành đặt tại Việt Nam (kịch bản cơ sở)",
    "Mỗi vị trí trực: 5 chuyên viên cấp 1. Thêm 1 chuyên viên cấp 2, 1 điều phối viên song ngữ Việt – Nhật làm giờ hành chính, 0,5 quản lý. Tổng 7,5 người từ tháng 1, 12,5 người từ tháng 20.", { size: 11, headSize: 12, top: 0.42 });
  source(s, "Lương: Viettel Cyber Security, CareerLink, ITviec; Bộ Y tế, Lao động và Phúc lợi Nhật (job tag, 6.098.000 yên/năm). Tổng chi phí sử dụng lao động gồm 14 tháng lương, bảo hiểm, phụ cấp làm đêm.");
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
  ], chartBase({ x: 0.5, y: 1.05, w: 5.9, h: 3.85, chartColors: ["7F7F7F", "2F5597", "BFCBE0"], lineSize: 2, lineDataSymbol: "none", showLegend: true, legendPos: "b", legendFontSize: 10,
    valAxisLabelFormatCode: "0", showValAxisTitle: true, valAxisTitle: "tỷ đồng", valAxisTitleFontSize: 10, valAxisTitleColor: "595959", catAxisLabelFrequency: 5, catAxisLabelPos: "low",
    showTitle: true, title: "Dòng tiền lũy kế (tỷ đồng)", titleFontSize: 12, titleColor: "1F3864" }));
  const rows = [
    [th("Kịch bản"), th("Vốn tối đa 12 tháng"), th("Lũy kế tháng 36"), th("NPV")],
    ["Bất lợi", "6,4 tỷ", { text: "−17,5 tỷ", options: { color: HEX.red, bold: true } }, { text: "−15,3 tỷ", options: { color: HEX.red } }],
    [{ text: "Cơ sở", options: { bold: true } }, { text: "4,6 tỷ", options: { bold: true } }, { text: "−9,6 tỷ", options: { color: HEX.red, bold: true } }, { text: "−8,6 tỷ", options: { color: HEX.red, bold: true } }],
    ["Thuận lợi", "1,9 tỷ", { text: "+5,4 tỷ", options: { color: HEX.green, bold: true } }, { text: "+4,0 tỷ", options: { color: HEX.green } }],
  ];
  s.addTable(rows, { x: 6.6, y: 1.15, w: 2.9, colW: [0.74, 0.72, 0.72, 0.72], fontFace: "Arial", fontSize: 10, valign: "middle", margin: 0.05, border: { type: "solid", pt: 0.5, color: "D9D9D9" }, objectName: "scen" });
  T(s, "Trần vốn: 5 tỷ trong 12 tháng đầu, 15 tỷ toàn dự án. Kịch bản cơ sở trong trần nhưng chưa hoàn vốn; chỉ kịch bản thuận lợi hòa vốn hằng tháng từ tháng 9 (IRR 98%/năm, hoàn vốn có chiết khấu ở tháng 23). NPV 36 tháng, chiết khấu 10%/năm.", { x: 6.6, y: 2.6, w: 2.9, h: 2.2, fontSize: 11.5, valign: "top", objectName: "scen-note" });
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
  T(s, "Ô xanh: kịch bản cơ sở. Ô hồng: không hòa vốn đến 1.000 khách hàng quy đổi. Tỷ giá 158 đồng/yên, lương năm 1, chỉ dịch vụ giám sát.", { x: 0.5, y: 3.7, w: 5.6, h: 0.6, fontSize: 10.5, color: HEX.grey, objectName: "be-note" });
  card(s, 6.3, 1.15, 3.2, 3.6, "seat", "Một vị trí trực 24/7",
    bullets(["Công suất: 150 khách hàng quy đổi (kịch bản cơ sở)", "Doanh thu: 237 triệu đồng/tháng", "Biến phí: 180 triệu đồng/tháng", "Số dư đảm phí: 57 triệu đồng/tháng", "Phải bù khoảng 216 triệu đồng chi phí cố định mỗi tháng → cần khoảng 420 khách hàng quy đổi"]), { size: 12 });
  source(s, "Nguồn: mô hình tài chính đi kèm, trang Hòa vốn. Tỷ giá giảm xuống 145 đồng/yên: số khách hàng quy đổi hòa vốn ở 10.000 yên tăng từ 420 lên 600.");
}

// 9. Rủi ro -----------------------------------------------------------------------------------------
pres.addSection({ title: "Kết luận" });
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết luận" });
  head(s, "9. Rủi ro và giới hạn");
  const items = [
    ["Năng lực giám sát", "Chưa có số đo trực tiếp; là biến nhạy nhất của mô hình"],
    ["Thông số chưa có nguồn", "Tỷ lệ chia doanh thu, chi phí thiết lập, công cụ, lương điều phối viên song ngữ Việt – Nhật"],
    ["Duy trì khách hàng", "Chưa có số liệu sau khi hết 2 năm trợ cấp"],
    ["Dữ liệu cá nhân", "Chuyển dữ liệu cá nhân sang Việt Nam phải đáp ứng APPI: có sự đồng ý, hoặc cơ chế bảo vệ tương đương và giám sát liên tục; khách hàng có thể e ngại"],
    ["Tỷ giá", "Thu bằng yên, chi bằng đồng; yên mất giá làm số khách hàng quy đổi hòa vốn tăng mạnh"],
    ["Chưa tính", "Thuế khấu trừ tại nguồn tại Nhật, chi phí phòng ngừa rủi ro tỷ giá"],
  ];
  items.forEach(([t, d], i) => {
    const col = i % 2, row = Math.floor(i / 2);
    card(s, 0.5 + col * 4.6, 1.15 + row * 1.27, 4.4, 1.12, `r-${i}`, t, d, { size: 11.5, headSize: 13, top: 0.48 });
  });
}

// 10. Kết luận --------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết luận" });
  head(s, "10. Kết luận và kiến nghị");
  card(s, 0.5, 1.15, 4.3, 3.7, "concl", "Kết luận",
    bullets(["Chưa nên đầu tư theo phương án 1 đối tác, giá thầu phụ 10.000 yên/khách hàng quy đổi", "Kịch bản cơ sở cần tối đa 9,6 tỷ đồng; sau 36 tháng dòng tiền lũy kế âm 9,6 tỷ đồng, NPV âm 8,6 tỷ đồng", "Hòa vốn hằng tháng khi đạt khoảng 420 khách hàng quy đổi, trong khi với 1 đối tác dự án chỉ đạt khoảng 260 khách hàng quy đổi sau 3 năm", "2 biến quyết định: giá thầu phụ và số khách hàng quy đổi một vị trí trực 24/7 phục vụ được"]), { size: 12, fill: "D9E1F2" });
  T(s, "Điều kiện và mốc dừng (đề xuất)", { x: 5.0, y: 1.15, w: 4.5, h: 0.4, fontSize: 14, bold: true, color: C.text2, objectName: "ms-head" });
  const ms = [
    ["Trước khi ký", "Giá ≥ 12.000 yên/khách hàng quy đổi; chạy thử 1 tháng xác nhận mỗi vị trí phục vụ ≥ 200 khách hàng quy đổi"],
    ["Tháng 6", "≥ 30 khách hàng quy đổi, nếu không tạm dừng phát triển khách hàng mới"],
    ["Tháng 12", "Vốn ≤ 5 tỷ đồng, ≥ 80 khách hàng quy đổi, ≥ 1 hồ sơ đánh giá SCS/tháng; nếu không dừng thí điểm"],
    ["Năm thứ 2", "Số dư đảm phí của mỗi vị trí trực 24/7 dương và có đối tác thứ hai"],
    ["Trần 15 tỷ đồng", "Vượt là dừng"],
  ];
  ms.forEach(([t, d], i) => {
    const y = 1.62 + i * 0.66;
    s.addShape(pres.shapes.OVAL, { x: 5.0, y: y + 0.05, w: 0.36, h: 0.36, fill: { color: HEX.navy }, line: { color: HEX.navy }, objectName: `ms-${i}-dot` });
    T(s, String(i + 1), { x: 5.0, y: y + 0.05, w: 0.36, h: 0.36, fontSize: 11, bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: `ms-${i}-n` });
    T(s, [{ text: t + ": ", options: { bold: true, color: HEX.navy } }, { text: d }], { x: 5.5, y, w: 4.0, h: 0.6, fontSize: 11.5, valign: "middle", objectName: `ms-${i}-t` });
  });
}

// 11. Nguồn ----------------------------------------------------------------------------------------
{
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Kết luận" });
  head(s, "Nguồn chính");
  const left = ["Cục Cảnh sát Quốc gia Nhật, sách trắng 2026", "IPA: khảo sát doanh nghiệp vừa và nhỏ 2024; danh sách và trang so sánh Otasuketai (11–12/2026)", "METI: hệ thống đánh giá SCS (3/2026); IPA: tờ giới thiệu SCS", "Cục Doanh nghiệp vừa và nhỏ Nhật: số doanh nghiệp 2021", "Canon: trợ cấp Otasuketai 2026; Canon ITS: dịch vụ SOC cho doanh nghiệp tầm trung", "MM総研 qua ScanNetSecurity (9/2026)"];
  const right = ["Bộ Y tế, Lao động và Phúc lợi Nhật: job tag, vận hành và quản lý CNTT", "Viettel Cyber Security (Glints), CareerLink, ITviec 2024–2025", "Bộ luật Lao động 2019 (Điều 98, 106); Luật BHXH 2024", "Hiệp hội Bảo hiểm Y tế toàn quốc Nhật, Money Forward: tỷ lệ bảo hiểm 2026", "Vietcombank (qua VTC News): tỷ giá yên 7–8/2026", "Đường dẫn đầy đủ: mục Nguồn trong báo cáo Word"];
  T(s, bullets(left), { x: 0.5, y: 1.15, w: 4.4, h: 3.8, fontSize: 11.5, valign: "top", paraSpaceAfter: 6, objectName: "src-l" });
  T(s, bullets(right), { x: 5.1, y: 1.15, w: 4.4, h: 3.8, fontSize: 11.5, valign: "top", paraSpaceAfter: 6, objectName: "src-r" });
}

pres.writeFile({ fileName: OUT }).then(async () => { await applyTheme(OUT, THEME); console.log("ok"); });
