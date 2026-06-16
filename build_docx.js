const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, LevelFormat, TabStopType,
  TableOfContents, HeadingLevel, BorderStyle, WidthType, ShadingType,
  VerticalAlign, PageNumber, PageBreak
} = require("docx");
const fs = require("fs");

/* ============================ THEME ============================ */
const NAVY = "1F3864";
const BLUE = "2E5496";
const ACCENT = "2E75B6";
const GREY = "595959";
const GREEN = "548235";
const ORANGE = "C55A11";
const PURPLE = "7030A0";
const CONTENT_W = 9360;

/* ============================ HELPERS ============================ */
const h1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const h2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const h3 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(t)] });
function p(text, opts = {}) {
  return new Paragraph({
    spacing: { after: 120, line: 276 },
    alignment: opts.justify ? AlignmentType.JUSTIFIED : undefined,
    children: [new TextRun({ text, italics: opts.italics, bold: opts.bold, color: opts.color })],
  });
}
function bullet(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "bullets", level },
    spacing: { after: 60, line: 264 },
    children: typeof text === "string" ? [new TextRun(text)] : text,
  });
}
function numbered(text) {
  return new Paragraph({
    numbering: { reference: "nums", level: 0 },
    spacing: { after: 60, line: 264 },
    children: typeof text === "string" ? [new TextRun(text)] : text,
  });
}
const border = { style: BorderStyle.SINGLE, size: 1, color: "BFBFBF" };
const borders = { top: border, bottom: border, left: border, right: border };
function cell(content, { w, fill, bold, color, align, vAlign, size, italics } = {}) {
  const paras = Array.isArray(content) ? content : [content];
  return new TableCell({
    borders,
    width: { size: w, type: WidthType.DXA },
    shading: fill ? { fill, type: ShadingType.CLEAR } : undefined,
    margins: { top: 55, bottom: 55, left: 105, right: 105 },
    verticalAlign: vAlign || VerticalAlign.CENTER,
    children: paras.map((t) =>
      typeof t === "string"
        ? new Paragraph({ alignment: align, spacing: { after: 0, line: 248 },
            children: [new TextRun({ text: t, bold, color, size, italics })] })
        : t
    ),
  });
}
function headerRow(cells, widths, fill = NAVY) {
  return new TableRow({ tableHeader: true,
    children: cells.map((c, i) => cell(c, { w: widths[i], fill, bold: true, color: "FFFFFF", align: AlignmentType.LEFT })) });
}
function row(cells, opts = []) { return { __rowCells: cells, __rowOpts: opts }; }
function buildRow(desc, widths) {
  return new TableRow({ children: desc.__rowCells.map((c, i) => cell(c, { w: widths[i], ...(desc.__rowOpts[i] || {}) })) });
}
function table(widths, headerCells, dataRows, headerFill) {
  const body = dataRows.map((r) => (r && r.__rowCells ? buildRow(r, widths) : r));
  return new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: widths,
    rows: [headerRow(headerCells, widths, headerFill), ...body] });
}
const spacer = (after = 120) => new Paragraph({ spacing: { after }, children: [new TextRun("")] });
const ruleP = () => new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: ACCENT, space: 1 } },
  spacing: { after: 120 }, children: [new TextRun("")] });
// center-align helper opts for numeric columns
const C = { align: AlignmentType.CENTER };
const L = { align: AlignmentType.LEFT };

/* ============================ TITLE PAGE ============================ */
const titlePage = [
  new Paragraph({ spacing: { before: 1700 }, children: [new TextRun("")] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 },
    children: [new TextRun({ text: "TÀI LIỆU KẾ HOẠCH DỰ ÁN", bold: true, size: 28, color: ACCENT, allCaps: true })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 },
    children: [new TextRun({ text: "HỆ THỐNG LMS TÍCH HỢP AI", bold: true, size: 54, color: NAVY })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 200 },
    children: [new TextRun({ text: "Nâng cấp v1 → v2 (LMS AI)", bold: true, size: 30, color: ACCENT })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 },
    children: [new TextRun({ text: "Tự động hóa Quản lý & Hỗ trợ Sinh viên (CTSV)", size: 30, color: BLUE })] }),
  new Paragraph({ alignment: AlignmentType.CENTER,
    border: { top: { style: BorderStyle.SINGLE, size: 12, color: ACCENT, space: 8 },
              bottom: { style: BorderStyle.SINGLE, size: 12, color: ACCENT, space: 8 } },
    spacing: { before: 200, after: 200 },
    children: [new TextRun({ text: "Kế hoạch Triển khai – Kiến trúc – Nhân sự – Ước lượng", italics: true, size: 24, color: GREY })] }),
  new Paragraph({ spacing: { before: 1100 }, children: [new TextRun("")] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 },
    children: [new TextRun({ text: "Bản tham khảo: ", size: 22, color: GREY }),
               new TextRun({ text: "lms-ai-nu.vercel.app", size: 22, color: ACCENT, bold: true })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 },
    children: [new TextRun({ text: "Phiên bản 2.0", bold: true, size: 24, color: NAVY })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 },
    children: [new TextRun({ text: "Ngày phát hành: 15/06/2026", size: 22, color: GREY })] }),
  new Paragraph({ alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: "Xây lại nền tảng + Di trú dữ liệu từ LMS v1 (Node/NestJS) · MVP Go-live 31/08/2026 (11 tuần / 5 sprint) · mở rộng Pha 2", italics: true, size: 20, color: GREY })] }),
  new Paragraph({ children: [new PageBreak()] }),
];

/* ============================ DOC CONTROL + TOC ============================ */
const docControl = [
  h1("Thông Tin Kiểm Soát Tài Liệu"),
  p("Tài liệu được biên soạn dựa trên bản triển khai thực tế tại lms-ai-nu.vercel.app. Các ước lượng thời gian và cơ cấu nhân sự là khuyến nghị, cần hiệu chỉnh theo nguồn lực thực tế của đơn vị.", { italics: true, color: GREY }),
  spacer(60),
  h2("Lịch sử phiên bản"),
  table([1400, 1900, 2400, 3660], ["Phiên bản", "Ngày", "Người thực hiện", "Mô tả thay đổi"], [
    row(["1.0", "15/06/2026", "Ban dự án", "Khung kế hoạch ban đầu"]),
    row(["2.0", "15/06/2026", "Ban dự án", "Cập nhật theo hệ thống thực tế; bổ sung Tổng quan, Nhân sự, Kiến trúc hạ tầng, Ước lượng chức năng"]),
  ]),
  spacer(120),
  h2("Phê duyệt"),
  table([2600, 2600, 2580, 1580], ["Vai trò", "Họ và tên", "Chức danh", "Ngày ký"], [
    row(["Người bảo trợ (Sponsor)", "", "", ""]),
    row(["Giám đốc dự án (PM)", "", "", ""]),
    row(["Trưởng nhóm kỹ thuật", "", "", ""]),
    row(["Đại diện CTSV / Nghiệp vụ", "", "", ""]),
  ]),
  new Paragraph({ children: [new PageBreak()] }),
  new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text: "Mục Lục", bold: true, size: 36, color: NAVY })] }),
  new TableOfContents("Mục lục", { hyperlink: true, headingStyleRange: "1-2" }),
  new Paragraph({ children: [new PageBreak()] }),
];

/* ============================ 1. TỔNG QUAN KẾ HOẠCH ============================ */
const sec1 = [
  h1("1. Tổng Quan Kế Hoạch"),
  h2("1.1. Giới thiệu hệ thống"),
  p("Hệ thống LMS tích hợp AI là nền tảng quản lý đào tạo thế hệ mới dành cho cơ sở giáo dục, tập trung vào việc tự động hóa giám sát, phân loại và cảnh báo sớm rủi ro của sinh viên. Hệ thống kết hợp nghiệp vụ quản lý đào tạo truyền thống với các dịch vụ AI nhằm giảm tải công việc thủ công cho phòng Công tác Sinh viên (CTSV) và giảng viên.", { justify: true }),
  p("Mục tiêu trọng tâm: giảm khoảng 80% các tác vụ thủ công cho bộ phận CTSV và giảng viên thông qua tự động hóa quy trình và hỗ trợ ra quyết định bằng AI.", { bold: true, color: NAVY, justify: true }),
  p("Đây là phiên bản 2 (v2) phát triển từ hệ thống LMS hiện hữu (v1). v1 chạy trên nền Node.js/NestJS; v2 (LMS AI) xây lại nền tảng theo kiến trúc hybrid mới có lớp AI và di trú toàn bộ dữ liệu từ v1 sang. Chi tiết tại Mục 4 – Chiến lược Nâng cấp & Di trú.", { justify: true, italics: true, color: GREY }),
  h2("1.2. Vấn đề cần giải quyết"),
  p("Hệ thống được thiết kế để xử lý các vướng mắc nghiệp vụ và kỹ thuật thực tế:"),
  table([700, 4400, 4260], ["#", "Vấn đề", "Hướng xử lý"], [
    row(["1", "Sinh viên học đa tiến độ gây bất nhất khi ghi danh lớp", "Tách lớp vật lý khỏi định nghĩa chương trình đào tạo"], [C, L, L]),
    row(["2", "Mất dữ liệu lịch sử lớp học theo thời gian", "Ảnh chụp dữ liệu qua bảng class_course_history"], [C, L, L]),
    row(["3", "Quy đổi môn học tương đương phức tạp", "Bảng ánh xạ course_equivalents"], [C, L, L]),
    row(["4", "Mã môn lệch nhau giữa các khóa", "Chuẩn hóa định danh base_subject_id"], [C, L, L]),
    row(["5", "Quy trình AI thủ công, rời rạc", "Tích hợp AI Services dạng microservices độc lập dùng GPU"], [C, L, L]),
    row(["6", "Thủ tục hành chính phân mảnh", "Cổng dịch vụ 1 cửa (One Gate – Rika) kèm tự động hóa"], [C, L, L]),
  ]),
  spacer(120),
  h2("1.3. Mục tiêu (SMART)"),
  table([2400, 5060, 1900], ["Mục tiêu", "Mô tả", "Chỉ số"], [
    row(["Tự động hóa CTSV", "Tự động xử lý điểm danh, phân loại, cảnh báo và bàn giao quy trình", "Giảm ≥ 80% tác vụ thủ công"]),
    row(["Phân loại chính xác", "Tự động xếp sinh viên vào 4 nhóm A–D theo điểm rèn luyện và học lực", "Độ chính xác ≥ 90%"]),
    row(["Cảnh báo sớm", "Tính Risk Score thời gian thực, cảnh báo sinh viên nguy cơ", "Phát hiện sớm trước ≥ 2 tuần"]),
    row(["Hỗ trợ AI", "Chấm bài, trợ lý ảo, phân rã công việc dự án bằng AI", "≥ 80% phản hồi hữu ích"]),
    row(["Triển khai đúng hạn", "Hoàn thành MVP theo 5 sprint", "Go-live MVP 31/08/2026"]),
  ]),
  spacer(120),
  h2("1.4. Phạm vi"),
  h3("Trong phạm vi"),
  bullet("Lõi LMS: chương trình đào tạo, học kỳ, vận hành lớp học, điểm danh, coi thi, e-learning."),
  bullet("Module Quản lý Dự án (PM): Project, Sprint, Backlog, Task với bảng Kanban/Scrum."),
  bullet("Tự động hóa CTSV: tính điểm, phân loại 4 nhóm, tích hợp Lark/Base, bàn giao tự động."),
  bullet("AI Services: chấm bài, Risk Score, tái phân nhóm động, trợ lý ảo, AI Project Agent, dashboard dự báo."),
  bullet("Cổng dịch vụ 1 cửa (One Gate – Rika) và hệ thống thông báo tự động."),
  h3("Ngoài phạm vi (giai đoạn sau)"),
  bullet("Ứng dụng di động native (giai đoạn 1 dùng web responsive)."),
  bullet("Tích hợp sâu với hệ thống tài chính/ERP của trường."),
  bullet("Sản xuất nội dung học liệu (do bộ phận chuyên môn đảm nhiệm)."),
  h2("1.5. Chiến lược phát hành: MVP trước, mở rộng sau"),
  p("Mục tiêu phát hành bản MVP (tối thiểu khả dụng) đúng hạn 31/08/2026. Với nguồn lực 5 dev và quỹ thời gian 11 tuần, phạm vi được chia thành MVP và Pha 2 để đảm bảo go-live đúng hạn mà vẫn chạy thật.", { justify: true }),
  table([2400, 6960], ["Phạm vi", "Nội dung"], [
    row(["MVP (đến 31/08)", "Auth/RBAC, API Gateway, hạ tầng; di trú dữ liệu v1→v2; lõi lớp học + điểm danh + chuẩn hóa môn; điểm rèn luyện + phân loại 4 nhóm A–D; AI Risk Score + Trợ giảng RAG (dùng Claude API, không cần GPU); dashboard cơ bản + thông báo"], [{bold:true, color:GREEN}]),
    row(["Pha 2 (sau go-live)", "Module Khảo thi; Quản lý Dự án (Kanban/Scrum); AI nâng cao (chấm bài tự luận, AI Project Agent, tái phân nhóm động); One Gate (Rika) đầy đủ; Chăm sóc sinh viên; tích hợp Lark/Base; coi thi tự động"], [{bold:true, color:ORANGE}]),
  ]),
  spacer(80),
  p("MVP triển khai theo Agile/Scrum: 5 sprint (mỗi sprint 2 tuần) + 1 tuần Cutover & Go-live — chi tiết tại Mục 6. Năng lực ~185–200 người-ngày của 5 dev thừa sức cho khối lượng MVP ~126 người-ngày (dự phòng ~35%).", { justify: true }),
  new Paragraph({ children: [new PageBreak()] }),
];

/* ============================ 2. NGƯỜI DÙNG & PHÂN LOẠI ============================ */
const sec2 = [
  h1("2. Người Dùng & Phân Loại Sinh Viên"),
  h2("2.1. Vai trò người dùng"),
  table([2100, 3530, 3730], ["Vai trò", "Nhu cầu chính", "Tính năng liên quan"], [
    row(["Sinh viên", "Học tập, theo dõi tiến độ, quản lý dự án nhóm", "Giao diện học tập, Kanban/Scrum, trợ lý AI"]),
    row(["Giảng viên", "Quản lý lớp, chấm bài, theo dõi rủi ro", "Điểm danh, chấm bài AI, dashboard lớp"]),
    row(["CTSV", "Giám sát, phân loại, can thiệp sinh viên", "Phân loại 4 nhóm, Risk Score, bàn giao tự động"]),
    row(["Quản trị viên", "Quản trị hệ thống, người dùng, cấu hình", "Phân quyền, cấu hình, nhật ký, sao lưu"]),
  ]),
  spacer(120),
  h2("2.2. Hệ thống phân loại 4 nhóm (A–B–C–D)"),
  p("Sinh viên được tự động phân loại dựa trên điểm rèn luyện (R-point – ý thức) kết hợp kết quả học tập, từ đó kích hoạt quy trình hỗ trợ phù hợp."),
  table([1100, 4000, 4260], ["Nhóm", "Tiêu chí", "Hướng xử lý tự động"], [
    row(["A", "Ý thức Tốt – Học lực Khá/Giỏi", "Ghi nhận, tạo cơ hội phát triển năng lực lãnh đạo"],
        [{bold:true, color:"FFFFFF", fill:GREEN, align:AlignmentType.CENTER}]),
    row(["B", "Ý thức Kém – Học lực Khá/Giỏi", "Chấn chỉnh kỷ luật, duy trì đà học tập"],
        [{bold:true, color:"FFFFFF", fill:BLUE, align:AlignmentType.CENTER}]),
    row(["C", "Ý thức Tốt – Học lực TB/Yếu", "Hỗ trợ học thuật, kèm cặp (tutoring)"],
        [{bold:true, color:"FFFFFF", fill:ORANGE, align:AlignmentType.CENTER}]),
    row(["D", "Ý thức Kém – Học lực TB/Yếu", "Can thiệp toàn diện cả kỷ luật lẫn học tập"],
        [{bold:true, color:"FFFFFF", fill:"C00000", align:AlignmentType.CENTER}]),
  ]),
  spacer(80),
  p("Quy trình phân loại chạy định kỳ (process-daily) và cập nhật Risk Score thời gian thực để cảnh báo sớm.", { italics: true, color: GREY }),
  new Paragraph({ children: [new PageBreak()] }),
];

/* ============================ 3. KIẾN TRÚC HẠ TẦNG ============================ */
function archDiagram() {
  // 3-layer block diagram using a table
  const wsingle = [CONTENT_W];
  function band(label, items, fill, txt) {
    return new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: wsingle,
      rows: [ new TableRow({ children: [
        cell([
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 },
            children: [new TextRun({ text: label, bold: true, color: txt || "FFFFFF", size: 22 })] }),
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0 },
            children: [new TextRun({ text: items, color: txt || "FFFFFF", size: 18 })] }),
        ], { w: CONTENT_W, fill }) ] }) ] });
  }
  const arrow = () => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 20, after: 20 },
    children: [new TextRun({ text: "▲  ▼", color: GREY, size: 16 })] });
  return [
    band("LỚP NGƯỜI DÙNG (Frontend – Next.js/Vercel)",
         "Đăng nhập · Giao diện học tập · Project Dashboard · Chat AI Assistant", NAVY),
    arrow(),
    band("API GATEWAY  (Routing · Auth · Authorization · JWT)", "Cổng vào duy nhất – định tuyến & bảo mật", ACCENT),
    arrow(),
    band("LMS CORE – Modular Monolith (NestJS)",
         "Đào tạo & học kỳ · Vận hành lớp · Module PM (Project/Sprint/Task) · Coi thi · One Gate (Rika)", BLUE),
    arrow(),
    band("AI SERVICES – Microservices dùng GPU (FastAPI)",
         "RAG · Chấm bài · Risk Score · AI Project Agent · Trợ lý ảo · Dashboard dự báo", PURPLE),
    arrow(),
    band("LỚP DỮ LIỆU", "Relational DB (MySQL) · NoSQL · Redis (cache) · Qdrant (Vector – Embedding & Tri thức AI)", GREY),
  ];
}
const sec3 = [
  h1("3. Kiến Trúc Hạ Tầng"),
  h2("3.1. Mô hình tổng thể"),
  p("Hệ thống áp dụng kiến trúc lai (Hybrid): lõi nghiệp vụ là Modular Monolith ổn định, trong khi các tác vụ AI nặng GPU được tách thành microservices độc lập để mở rộng linh hoạt và tối ưu chi phí.", { justify: true }),
  spacer(40),
  ...archDiagram(),
  spacer(160),
  h2("3.2. Thành phần kiến trúc"),
  table([2500, 6860], ["Thành phần", "Vai trò"], [
    row(["LMS Core (Monolith)", "Chương trình đào tạo, vận hành lớp học, module Quản lý Dự án"]),
    row(["API Gateway", "Cổng vào duy nhất: định tuyến, xác thực, phân quyền"]),
    row(["Auth Service", "Quản lý phiên, đăng nhập, cấp/làm mới JWT"]),
    row(["AI Services", "Các microservices GPU: RAG, chấm bài, Risk Score, AI Agent"]),
    row(["Vector Database (Qdrant)", "Lưu embedding & tri thức AI phục vụ truy hồi ngữ cảnh"]),
    row(["Relational + NoSQL DB", "Dữ liệu nghiệp vụ quan hệ và dữ liệu phi cấu trúc"]),
    row(["Redis", "Bộ nhớ đệm phiên và dữ liệu truy cập nhanh"]),
  ]),
  spacer(120),
  h2("3.3. Bộ công nghệ"),
  table([2400, 3680, 3280], ["Tầng", "Công nghệ", "Ghi chú"], [
    row(["Frontend", "Next.js / React, TypeScript", "Triển khai trên Vercel, responsive"]),
    row(["Backend (LMS)", "NestJS (Node.js)", "Modular Monolith, REST API"]),
    row(["Backend (AI)", "FastAPI (Python)", "Microservices, xử lý GPU"]),
    row(["CSDL", "MySQL + NoSQL", "Dữ liệu nghiệp vụ & phi cấu trúc"]),
    row(["Vector DB", "Qdrant", "Embedding cho RAG"]),
    row(["Cache", "Redis", "Phiên & cache"]),
    row(["LLM", "Claude (Anthropic) cho RAG/chấm bài", "Khuyến nghị cho tác vụ ngôn ngữ"]),
    row(["Realtime", "WebSocket", "Đồng bộ bảng Kanban tức thời"]),
    row(["Tích hợp", "Lark / Base API", "Bàn giao quy trình tự động"]),
    row(["Hạ tầng", "Docker, CI/CD", "Đóng gói container, tự động triển khai"]),
    row(["Bảo mật", "JWT, API Gateway", "Xác thực & kiểm soát truy cập"]),
  ]),
  spacer(120),
  h2("3.4. Thực thể dữ liệu chính"),
  table([2900, 6460], ["Thực thể / Bảng", "Mục đích"], [
    row(["class_course_history", "Ảnh chụp dữ liệu lớp theo từng môn, giữ lịch sử"]),
    row(["course_equivalents", "Ánh xạ môn tương đương giữa các chương trình"]),
    row(["base_subject_id", "Chuẩn hóa định danh môn xuyên suốt các khóa"]),
    row(["IndividualStudyPlan", "Lộ trình học tập cá nhân hóa"]),
    row(["Projects / Sprints / Backlogs / Tasks", "Dữ liệu module Quản lý Dự án"]),
  ]),
  spacer(120),
  h2("3.5. API tiêu biểu"),
  table([4900, 4460], ["Endpoint", "Chức năng"], [
    row(["POST /api/v1/auth/login", "Đăng nhập, cấp JWT"]),
    row(["GET  /api/v1/classes/{id}/logs", "Nhật ký lớp học"]),
    row(["POST /api/v1/projects · /tasks", "Tạo dự án, công việc"]),
    row(["PUT  /api/v1/tasks/{id}/status", "Cập nhật trạng thái (kéo thả Kanban)"]),
    row(["POST /api/v1/cssv/process-daily", "Xử lý dữ liệu CTSV hằng ngày"]),
    row(["POST /api/v1/cssv/classify", "Phân loại 4 nhóm A–D"]),
    row(["POST /api/v1/ai/project-breakdown", "AI phân rã công việc dự án"]),
    row(["POST /api/v1/ai/grade", "AI chấm bài"]),
    row(["GET  /api/v1/ai/risk-score/{mssv}", "Lấy điểm rủi ro theo sinh viên"]),
  ]),
  new Paragraph({ children: [new PageBreak()] }),
];

/* ============================ 4. NÂNG CẤP & DI TRÚ (v1 -> v2) ============================ */
const secMig = [
  h1("4. Chiến Lược Nâng Cấp & Di Trú Dữ Liệu (v1 → v2)"),
  h2("4.1. Bối cảnh"),
  p("Tổ chức đã vận hành hệ thống LMS phiên bản 1 (v1) trên nền Node.js/NestJS. Phiên bản 2 – LMS AI – không vá thêm trên v1 mà xây lại nền tảng theo kiến trúc hybrid mới (Modular Monolith + AI Microservices) và di trú toàn bộ dữ liệu nghiệp vụ từ v1 sang v2. Cách tiếp cận này giúp loại bỏ nợ kỹ thuật, chuẩn hóa dữ liệu và sẵn sàng cho các năng lực AI.", { justify: true }),
  h2("4.2. Nguyên tắc nâng cấp"),
  bullet("Không gián đoạn dịch vụ người học; bảo toàn toàn vẹn dữ liệu trong suốt quá trình."),
  bullet("Luôn có đường lùi (rollback) về v1 cho tới khi v2 ổn định."),
  bullet("Tái sử dụng tối đa tài sản v1 nhờ cùng stack Node/NestJS: logic nghiệp vụ, model, thư viện nội bộ."),
  bullet("Di trú theo từng phân hệ, đối soát dữ liệu trước khi chuyển đổi chính thức."),
  h2("4.3. Tái sử dụng & xử lý tài sản v1"),
  table([3400, 5960], ["Thành phần v1", "Xử lý ở v2"], [
    row(["Logic nghiệp vụ NestJS", "Tái sử dụng & tái cấu trúc thành Modular Monolith"]),
    row(["Lược đồ CSDL hiện có", "Ánh xạ & chuẩn hóa (base_subject_id), bổ sung bảng mới"]),
    row(["API người dùng", "Giữ tương thích, version hóa sang /api/v2"]),
    row(["Tài khoản & phân quyền", "Di trú nguyên trạng + bổ sung vai trò CTSV"]),
    row(["Khóa học & học liệu", "Di trú + tạo embedding cho RAG (Qdrant)"]),
    row(["Dữ liệu điểm & lịch sử lớp", "Di trú vào mô hình class_course_history mới"]),
  ]),
  spacer(120),
  h2("4.4. Quy trình di trú dữ liệu (ETL)"),
  numbered("Khảo sát & lập bản đồ schema: ánh xạ dữ liệu v1 → v2."),
  numbered("Xây pipeline ETL: trích xuất → biến đổi/chuẩn hóa → nạp."),
  numbered("Di trú thử nghiệm trên môi trường staging."),
  numbered("Đối soát toàn vẹn (reconciliation) & kiểm thử dữ liệu."),
  numbered("Di trú chính thức kèm đóng băng dữ liệu (freeze) tại thời điểm cutover."),
  h2("4.5. Chiến lược chuyển đổi (Cutover)"),
  bullet("Giai đoạn pilot: chạy song song v1 và v2 với nhóm người dùng giới hạn."),
  bullet("Cutover: đóng băng ghi trên v1 → di trú phần dữ liệu phát sinh (delta) → chuyển hướng người dùng sang v2."),
  bullet("Hypercare sau chuyển đổi; rollback về v1 nếu xảy ra sự cố nghiêm trọng."),
  h2("4.6. Quản trị thay đổi"),
  bullet("Đào tạo người dùng hiện hữu về tính năng mới (AI, phân loại, dashboard)."),
  bullet("Truyền thông kế hoạch chuyển đổi, mốc thời gian và hỗ trợ."),
  bullet("Cập nhật tài liệu hướng dẫn và kênh hỗ trợ trong giai đoạn chuyển đổi."),
  new Paragraph({ children: [new PageBreak()] }),
];

/* ============================ 5. CHỨC NĂNG & ƯỚC LƯỢNG ============================ */
function featTable() {
  const widths = [1700, 3300, 1100, 1300, 1960];
  const head = headerRow(["Nhóm", "Chức năng", "Giai đoạn", "Sprint", "Ước lượng (người-ngày)"], widths, NAVY);
  const groups = [
    ["Lõi LMS", "Quản lý chương trình đào tạo & học kỳ", "GĐ 1", "1.2", "8"],
    ["Lõi LMS", "Vận hành lớp: lịch, điểm danh, phân nhóm", "GĐ 1", "1.2–2.2", "12"],
    ["Lõi LMS", "Mô hình dữ liệu lớp (history, equivalents, base_id)", "GĐ 1", "1.2–1.3", "10"],
    ["Lõi LMS", "Tự động hóa coi thi", "GĐ 2", "2.x", "8"],
    ["Lõi LMS", "E-learning & tùy biến nội dung", "GĐ 2", "2.x", "8"],
    ["Lõi LMS", "Cổng dịch vụ 1 cửa (One Gate – Rika)", "GĐ 2", "2.x", "10"],
    ["Lõi LMS", "Hệ thống thông báo tự động", "GĐ 1", "1.x", "4"],
    ["Module PM", "Lược đồ CSDL PM (Project/Sprint/Backlog/Task)", "GĐ 1", "1.3", "6"],
    ["Module PM", "Bảng Kanban/Scrum + kéo thả", "GĐ 2", "2.1", "10"],
    ["Module PM", "Đồng bộ realtime (WebSocket)", "GĐ 2", "2.1", "6"],
    ["CTSV", "Tính điểm rèn luyện & điểm danh", "GĐ 2", "2.2", "6"],
    ["CTSV", "Tự động phân loại 4 nhóm A–D", "GĐ 2", "2.2", "8"],
    ["CTSV", "Tích hợp Lark/Base + bàn giao tự động", "GĐ 2", "2.3", "8"],
    ["AI", "FastAPI server + Qdrant + RAG", "GĐ 3", "3.1", "12"],
    ["AI", "AI Project Agent (phân rã công việc)", "GĐ 3", "3.2", "10"],
    ["AI", "Chấm bài tự luận tự động", "GĐ 3", "3.2", "10"],
    ["AI", "Risk Score engine (thời gian thực)", "GĐ 3", "3.3", "10"],
    ["AI", "Tái phân nhóm động", "GĐ 3", "3.3", "6"],
    ["AI", "Trợ lý ảo + kịch bản tư vấn", "GĐ 3", "3.x", "8"],
    ["AI", "Dashboard dự báo rủi ro", "GĐ 3", "3.3", "8"],
    ["Nền tảng", "Đăng nhập JWT + API Gateway", "GĐ 1", "1.1–1.2", "10"],
    ["Nền tảng", "Hạ tầng Docker, CI/CD, migration", "GĐ 1", "1.1", "8"],
    ["Giao diện", "Giao diện học tập + Project Dashboard", "GĐ 2", "2.x", "16"],
    ["Giao diện", "Giao diện chat AI Assistant", "GĐ 3", "3.x", "6"],
    ["Di trú", "Khảo sát & ánh xạ schema v1 → v2", "GĐ 1", "1.1", "6"],
    ["Di trú", "Pipeline ETL di trú dữ liệu", "GĐ 1–2", "1.2–2.x", "12"],
    ["Di trú", "Đối soát toàn vẹn & kiểm thử di trú", "GĐ 2–3", "2.x–3.x", "6"],
    ["Di trú", "Cutover & chạy song song v1/v2", "GĐ 3", "3.3", "4"],
  ];
  const colorByGroup = { "Lõi LMS": BLUE, "Module PM": GREEN, "CTSV": ORANGE, "AI": PURPLE, "Nền tảng": NAVY, "Giao diện": ACCENT, "Di trú": "C00000" };
  const rows = groups.map((g) => buildRow(row(g, [
    { bold: true, color: "FFFFFF", fill: colorByGroup[g[0]], align: AlignmentType.LEFT, size: 18 },
    L, C, C, C,
  ]), widths));
  const total = groups.reduce((s, g) => s + Number(g[4]), 0);
  rows.push(new TableRow({ children: [
    cell("TỔNG CỘNG", { w: widths[0] + widths[1] + widths[2] + widths[3], fill: "D6E2F2", bold: true, color: NAVY, align: AlignmentType.RIGHT }),
    cell(String(total), { w: widths[4], fill: "D6E2F2", bold: true, color: NAVY, align: AlignmentType.CENTER }),
  ] }));
  // merge first cell: docx-js needs columnSpan
  rows[rows.length - 1] = new TableRow({ children: [
    new TableCell({ borders, columnSpan: 4, width: { size: widths[0]+widths[1]+widths[2]+widths[3], type: WidthType.DXA },
      shading: { fill: "D6E2F2", type: ShadingType.CLEAR }, margins: { top: 55, bottom: 55, left: 105, right: 105 },
      verticalAlign: VerticalAlign.CENTER,
      children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: "TỔNG CỘNG", bold: true, color: NAVY })] })] }),
    cell(String(total) + " người-ngày", { w: widths[4], fill: "D6E2F2", bold: true, color: NAVY, align: AlignmentType.CENTER }),
  ] });
  return new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: widths, rows: [head, ...rows] });
}
const sec4 = [
  h1("5. Các Chức Năng & Ước Lượng Thời Gian"),
  p("Bảng dưới liệt kê toàn bộ chức năng (cả MVP và Pha 2) kèm ước lượng nỗ lực (người-ngày) để thấy bức tranh tổng thể. Phần thuộc MVP (~126 người-ngày) được làm trong 11 tuần đến 31/08; phần còn lại thuộc Pha 2 (xem Mục 1.5). Cột Giai đoạn/Sprint dưới đây là tham chiếu khối lượng đầy đủ.", { justify: true }),
  spacer(40),
  featTable(),
  spacer(140),
  p("Quy ước ước lượng: 1 người-ngày = 1 lập trình viên làm việc 1 ngày. Tổng nỗ lực phản ánh phần phát triển; chưa gồm dự phòng. Khuyến nghị cộng thêm 15–20% cho kiểm thử, sửa lỗi và rủi ro.", { italics: true, color: GREY }),
  h2("5.1. Phân bổ nỗ lực theo nhóm"),
  table([3000, 2000, 4360], ["Nhóm chức năng", "Nỗ lực (người-ngày)", "Tỷ trọng"], [
    row(["AI Services", "64", "~27%"], [L, C, L]),
    row(["Lõi LMS", "60", "~25%"], [L, C, L]),
    row(["Di trú dữ liệu (v1→v2)", "28", "~12%"], [L, C, L]),
    row(["Giao diện (UI)", "22", "~9%"], [L, C, L]),
    row(["Module Quản lý Dự án", "22", "~9%"], [L, C, L]),
    row(["Tự động hóa CTSV", "22", "~9%"], [L, C, L]),
    row(["Nền tảng & Hạ tầng", "18", "~8%"], [L, C, L]),
  ]),
  new Paragraph({ children: [new PageBreak()] }),
];

/* ============================ 5. LỘ TRÌNH SPRINT ============================ */
function ganttTable() {
  const labels = ["S1", "S2", "S3", "S4", "S5", "Go-live"];
  const widths = [2700, 1110, 1110, 1110, 1110, 1110, 1110];
  const colColor = (i) => [NAVY, BLUE, ORANGE, ACCENT, PURPLE, "C00000"][i];
  const rows = [
    ["Hạ tầng, Auth/RBAC, API Gateway", 0, 0],
    ["Ánh xạ & ETL di trú v1→v2", 0, 4],
    ["Lõi lớp học & điểm danh", 1, 1],
    ["Chuẩn hóa môn (base_subject_id)", 1, 1],
    ["CTSV: điểm rèn luyện + phân loại A–D", 2, 2],
    ["Thông báo tự động", 2, 2],
    ["AI: Risk Score + Trợ giảng RAG", 3, 3],
    ["Dashboard cơ bản", 3, 3],
    ["Hoàn thiện & UAT", 4, 4],
    ["Cutover & Go-live", 5, 5],
  ];
  const head = new TableRow({ tableHeader: true, children: [
    cell("Hạng mục \\ Sprint", { w: widths[0], fill: NAVY, bold: true, color: "FFFFFF", align: AlignmentType.LEFT }),
    ...labels.map((l, i) => cell(l, { w: widths[i + 1], fill: colColor(i), bold: true, color: "FFFFFF", align: AlignmentType.CENTER, size: 16 })),
  ] });
  const dataRows = rows.map((r) => new TableRow({ children: [
    cell(r[0], { w: widths[0], bold: true, align: AlignmentType.LEFT, size: 18 }),
    ...labels.map((_, i) => {
      const active = i >= r[1] && i <= r[2];
      return cell("", { w: widths[i + 1], fill: active ? colColor(i) : "FFFFFF" });
    }),
  ] }));
  return new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: widths, rows: [head, ...dataRows] });
}
const sec5 = [
  h1("6. Lộ Trình Triển Khai (MVP – Go-live 31/08/2026)"),
  p("Phạm vi MVP được triển khai trong 11 tuần (16/06 → 31/08/2026): 5 sprint (mỗi sprint 2 tuần) + 1 tuần Cutover & Go-live. Các hạng mục ngoài MVP chuyển sang Pha 2 (xem Mục 1.5).", { justify: true }),
  p("Sơ đồ Gantt theo 5 sprint MVP + tuần Go-live. Di trú dữ liệu là workstream chạy xuyên suốt, kết thúc bằng cutover.", { italics: true, color: GREY }),
  ganttTable(),
  spacer(160),
  h2("6.1. Chi tiết các sprint MVP"),
  table([1500, 1700, 6160], ["Sprint", "Thời gian", "Nội dung"], [
    row(["S1", "16/06 – 29/06", "Hạ tầng Docker/CI-CD, Auth & RBAC, API Gateway, ánh xạ schema v1→v2"]),
    row(["S2", "30/06 – 13/07", "Lõi lớp học (lớp, lịch, điểm danh), chuẩn hóa môn, pipeline ETL di trú"]),
    row(["S3", "14/07 – 27/07", "CTSV: điểm rèn luyện (process-daily), phân loại 4 nhóm A–D, thông báo"]),
    row(["S4", "28/07 – 10/08", "AI (Claude API): Risk Score, Trợ giảng RAG (Qdrant), dashboard cơ bản"]),
    row(["S5", "11/08 – 24/08", "Đối soát di trú, UAT với CTSV/GV, sửa lỗi & tối ưu"]),
    row(["Go-live", "25/08 – 31/08", "Cutover, chuyển người dùng sang v2, hypercare"], [{bold:true}]),
  ]),
  spacer(120),
  h2("6.2. Cột mốc chính"),
  table([1300, 4200, 1800, 2060], ["Mã", "Cột mốc", "Thời điểm", "Tiêu chí"], [
    row(["M1", "Nền tảng & lõi lớp học xong", "13/07", "Auth + lớp học + điểm danh chạy được; ETL khởi động"]),
    row(["M2", "Tự động hóa CTSV hoạt động", "27/07", "Phân loại 4 nhóm A–D tự động"]),
    row(["M3", "AI hoạt động", "10/08", "Risk Score cảnh báo + Trợ giảng RAG có trích dẫn"]),
    row(["M4", "Sẵn sàng go-live (UAT đạt)", "24/08", "Đối soát di trú đạt; UAT được nghiệm thu"]),
    row(["🚀", "Cutover & Go-live MVP", "31/08", "Di trú chính thức, người dùng dùng v2"], [{bold:true, color:"C00000"}]),
  ]),
  new Paragraph({ children: [new PageBreak()] }),
];

/* ============================ 6. NHÂN SỰ TRIỂN KHAI ============================ */
function raciTable() {
  const widths = [5360, 2000, 2000];
  const head = headerRow(["Hoạt động", "PM (Anh)", "Đội Dev (4)"], widths, NAVY);
  const data = [
    ["Lập kế hoạch, điều phối, quản lý backlog & rủi ro", "A/R", "I"],
    ["Quyết định kiến trúc & kỹ thuật", "C", "A/R"],
    ["Phát triển lõi LMS, module PM, CTSV, AI", "I", "A/R"],
    ["Di trú dữ liệu v1 → v2", "A", "R"],
    ["Kiểm thử & nghiệm thu", "A", "R"],
    ["Cutover & triển khai go-live", "A", "R"],
  ];
  const rows = data.map((r) => buildRow(row(r, [
    { align: AlignmentType.LEFT, bold: true }, C, C,
  ]), widths));
  return new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: widths, rows: [head, ...rows] });
}
const sec6 = [
  h1("7. Nhân Sự Triển Khai"),
  h2("7.1. Thành viên dự án"),
  p("Đội triển khai gồm 1 PM (kiêm Product Owner) và 5 lập trình viên full-stack; trong đó Phước hỗ trợ thêm phần PM sản phẩm (backlog, điều phối, cầu nối nghiệp vụ) cùng anh. Các dev phân công linh hoạt theo sprint, kiêm luôn kiểm thử và thiết kế giao diện."),
  table([2200, 2700, 4460], ["Thành viên", "Vai trò", "Trách nhiệm chính"], [
    row(["Anh (chủ dự án)", "PM / Product Owner", "Lập kế hoạch, điều phối, quản lý backlog & rủi ro, nghiệm thu"], [{bold:true},L, L]),
    row(["Hoàng", "Full-stack Developer", "Phát triển full-stack (NestJS/FastAPI/Next.js), kiêm review & kiểm thử"], [{bold:true},L, L]),
    row(["Dương", "Full-stack Developer", "Phát triển full-stack, kiêm review & kiểm thử"], [{bold:true},L, L]),
    row(["Cao", "Full-stack Developer", "Phát triển full-stack, kiêm review & kiểm thử"], [{bold:true},L, L]),
    row(["Khoa", "Full-stack Developer", "Phát triển full-stack, kiêm review & kiểm thử"], [{bold:true},L, L]),
    row(["Phước", "Full-stack Dev + hỗ trợ PM", "Phát triển full-stack; hỗ trợ PM sản phẩm: backlog, điều phối, cầu nối nghiệp vụ"], [{bold:true},L, L]),
  ]),
  spacer(60),
  p("Quy mô đội: 5 dev full-stack + 1 PM (Phước hỗ trợ thêm PM sản phẩm), làm việc theo Agile/Scrum trong 11 tuần MVP (đến 31/08/2026).", { bold: true, color: NAVY }),
  spacer(40),
  p("Năng lực & khối lượng MVP: năng lực 5 dev trong 11 tuần ≈ 185–200 người-ngày hiệu dụng (sau khi trừ ~30% cho họp, kiểm thử, di trú và xử lý lỗi); khối lượng MVP ~126 người-ngày → dự phòng ~35%. Mức dự phòng dồi dào này giảm rủi ro trễ hạn và có thể cho phép kéo sớm 1–2 hạng mục Pha 2 nếu tiến độ thuận lợi. Điều kiện: đội toàn thời gian và chốt phạm vi từ đầu.", { italics: true, color: GREY, justify: true }),
  spacer(80),
  h2("7.2. Gợi ý phân công theo sprint MVP (linh hoạt)"),
  p("5 dev đều full-stack nên có thể luân phiên; bảng dưới chỉ là gợi ý phân luồng để phối hợp, không cố định. Phước thường giữ vai điều phối backlog/sản phẩm bên cạnh phát triển:"),
  table([1900, 7460], ["Sprint", "Phân luồng gợi ý cho 5 dev"], [
    row(["S1–S2 · Nền tảng & lớp học", "2 dev: hạ tầng/CI-CD, Auth/RBAC, API Gateway · 1 dev: lõi lớp học, điểm danh, chuẩn hóa môn · 1 dev: ánh xạ & ETL di trú · 1 dev (Phước): điều phối backlog + hỗ trợ tính năng"], [{bold:true},L]),
    row(["S3 · CTSV", "2 dev: điểm rèn luyện + phân loại 4 nhóm A–D · 1 dev: thông báo & màn hình CTSV · 1 dev: tiếp tục ETL di trú · 1 dev (Phước): điều phối + hỗ trợ"], [{bold:true},L]),
    row(["S4–S5 · AI & hoàn thiện", "2 dev: AI (Risk Score + Trợ giảng RAG) · 1 dev: dashboard & UAT · 1 dev: đối soát di trú & cutover · 1 dev (Phước): điều phối UAT + hỗ trợ"], [{bold:true},L]),
  ]),
  spacer(120),
  h2("7.3. Ma trận trách nhiệm (RACI)"),
  p("R = Thực hiện, A = Chịu trách nhiệm cuối, C = Tham vấn, I = Được thông báo.", { italics: true, color: GREY }),
  raciTable(),
  spacer(120),
  h2("7.4. Nhịp làm việc"),
  bullet("Daily standup 15 phút; Sprint planning & review mỗi 2 tuần; Retrospective cuối sprint."),
  bullet("PM (anh) nghiệm thu cuối mỗi sprint và quản lý backlog ưu tiên."),
  bullet("Công cụ: quản lý công việc (Jira/Linear), tài liệu (Notion), giao tiếp (Lark/Slack), mã nguồn (Git)."),
  new Paragraph({ children: [new PageBreak()] }),
];

/* ============================ 7. RỦI RO ============================ */
function levelColor(level) {
  if (level === "Cao") return { fill: "F4B7B7", text: "7F0000" };
  if (level === "Trung bình") return { fill: "FCE4B7", text: "7F4000" };
  return { fill: "CDEAC6", text: "204F00" };
}
function riskRow(cells) {
  const widths = [900, 3000, 1100, 1100, 3260];
  const pc = levelColor(cells[2]); const ic = levelColor(cells[3]);
  return new TableRow({ children: [
    cell(cells[0], { w: widths[0], bold: true, align: AlignmentType.CENTER }),
    cell(cells[1], { w: widths[1], align: AlignmentType.LEFT }),
    cell(cells[2], { w: widths[2], align: AlignmentType.CENTER, fill: pc.fill, color: pc.text, bold: true }),
    cell(cells[3], { w: widths[3], align: AlignmentType.CENTER, fill: ic.fill, color: ic.text, bold: true }),
    cell(cells[4], { w: widths[4], align: AlignmentType.LEFT }),
  ] });
}
const sec7 = [
  h1("8. Quản Lý Rủi Ro"),
  table([900, 3000, 1100, 1100, 3260], ["Mã", "Rủi ro", "Xác suất", "Tác động", "Biện pháp ứng phó"], [
    riskRow(["R0", "Mất/sai dữ liệu khi di trú v1 → v2", "Trung bình", "Cao", "Sao lưu đầy đủ, di trú thử, đối soát toàn vẹn, rollback về v1"]),
    riskRow(["R1", "AI chấm bài / Risk Score thiếu chính xác", "Cao", "Cao", "RAG có trích dẫn, người giám sát, đánh giá định kỳ trên bộ test"]),
    riskRow(["R2", "Chi phí GPU & API LLM vượt dự toán", "Trung bình", "Cao", "Đặt hạn mức, cache, chọn model theo tác vụ, theo dõi token"]),
    riskRow(["R3", "Phân loại 4 nhóm gây tranh cãi/bất công", "Trung bình", "Cao", "Minh bạch tiêu chí, cho phép phúc tra, con người ra quyết định cuối"]),
    riskRow(["R4", "Dữ liệu kỷ luật/cá nhân sinh viên bị lộ", "Thấp", "Cao", "Mã hóa, phân quyền chặt, nhật ký kiểm toán, tuân thủ bảo vệ dữ liệu"]),
    riskRow(["R5", "Phụ thuộc tích hợp Lark/Base", "Trung bình", "Trung bình", "Trừu tượng hóa adapter, cơ chế retry, phương án dự phòng"]),
    riskRow(["R6", "Phình phạm vi gây trễ mốc 31/08", "Cao", "Cao", "Chốt phạm vi MVP từ đầu, đẩy phát sinh sang Pha 2, đệm tiến độ"]),
    riskRow(["R7", "Thiếu kỹ sư AI/GPU", "Trung bình", "Trung bình", "Đào tạo, thuê tư vấn, tài liệu hóa kiến thức"]),
    riskRow(["R8", "Gián đoạn dịch vụ khi cutover", "Trung bình", "Cao", "Chạy song song v1/v2, cutover ngoài giờ cao điểm, kế hoạch rollback"]),
  ]),
  spacer(120),
  new Table({ width: { size: 5400, type: WidthType.DXA }, columnWidths: [1800, 1800, 1800], rows: [
    new TableRow({ children: [
      cell("Cao", { w: 1800, fill: "F4B7B7", color: "7F0000", bold: true, align: AlignmentType.CENTER }),
      cell("Trung bình", { w: 1800, fill: "FCE4B7", color: "7F4000", bold: true, align: AlignmentType.CENTER }),
      cell("Thấp", { w: 1800, fill: "CDEAC6", color: "204F00", bold: true, align: AlignmentType.CENTER }),
    ] }),
  ] }),
  spacer(80),
  p("Rủi ro R0, R1, R8 (di trú & AI) cần theo dõi sát trong từng sprint và báo cáo ở họp stakeholder.", { color: GREY }),
  new Paragraph({ children: [new PageBreak()] }),
];

/* ============================ 8. KPI ============================ */
const sec8 = [
  h1("9. KPI & Tiêu Chí Thành Công"),
  table([3060, 3300, 3000], ["Nhóm", "KPI", "Mục tiêu"], [
    row(["Di trú", "Tỷ lệ toàn vẹn dữ liệu sau di trú v1→v2", "100% (mất 0%)"]),
    row(["Hiệu quả", "Mức giảm tác vụ thủ công cho CTSV/giảng viên", "≥ 80%"]),
    row(["AI", "Độ chính xác phân loại 4 nhóm", "≥ 90%"]),
    row(["AI", "Độ chính xác chấm bài so với giảng viên", "≥ 90%"]),
    row(["AI", "Tỷ lệ phản hồi trợ lý ảo hữu ích", "≥ 80%"]),
    row(["Cảnh báo", "Phát hiện sinh viên nguy cơ sớm", "Trước ≥ 2 tuần"]),
    row(["Vận hành", "Uptime hệ thống", "≥ 99,5%"]),
    row(["Vận hành", "Thời gian phản hồi trang", "< 2s"]),
  ]),
  spacer(160),
  h2("9.1. Định nghĩa Hoàn thành (Definition of Done)"),
  bullet("Code được review và qua kiểm thử tự động."),
  bullet("Đáp ứng tiêu chí chấp nhận của user story."),
  bullet("Tài liệu kỹ thuật/người dùng được cập nhật."),
  bullet("Không còn lỗi nghiêm trọng tồn đọng; được Product Owner nghiệm thu."),
  new Paragraph({ children: [new PageBreak()] }),
];

/* ============================ 10. HẠ TẦNG TRIỂN KHAI, SERVER & BẢO MẬT ============================ */
const secInfra = [
  h1("10. Hạ Tầng Triển Khai, Server & Bảo Mật"),
  h2("10.1. Giả định tải & tính toán dung lượng"),
  p("Các con số dưới là giả định tham khảo cho một cơ sở đào tạo cỡ trung; cần hiệu chỉnh theo quy mô thực tế của trường (số sinh viên, lượng video, tần suất dùng AI).", { italics: true, color: GREY }),
  table([4680, 4680], ["Tham số", "Giá trị giả định"], [
    row(["Tổng người dùng (SV + GV + CTSV)", "~10.000"]),
    row(["Người dùng đồng thời giờ cao điểm", "~1.500 (≈15%)"]),
    row(["Lưu lượng API đỉnh", "~300–500 request/giây"]),
    row(["Lượt gọi AI (chấm bài, chat, Risk Score)", "~1.000–3.000 lượt/ngày"]),
    row(["Dung lượng học liệu (video, tài liệu)", "~0,5–2 TB"]),
    row(["Số vector embedding (Qdrant)", "~vài triệu vector"]),
    row(["Mục tiêu sẵn sàng / sao lưu", "Uptime ≥ 99,5% · RTO < 4h · RPO < 24h"]),
  ]),
  spacer(120),
  h2("10.2. Đề xuất cấu hình server (giai đoạn khởi điểm)"),
  table([2760, 3400, 3200], ["Thành phần", "Cấu hình khởi điểm", "Ghi chú"], [
    row(["Frontend (Next.js)", "Vercel (serverless) hoặc 2 vCPU · 2 GB ×2", "CDN sẵn, TLS sẵn"]),
    row(["API Gateway + LMS Core (NestJS)", "4 vCPU · 8 GB RAM ×2 (HA)", "Scale ngang sau Load Balancer"]),
    row(["AI Services (FastAPI)", "8 vCPU · 16–32 GB (CPU) — hoặc 1× GPU L4/T4 16–24 GB VRAM", "Xem ghi chú GPU bên dưới"]),
    row(["MySQL (Primary)", "4 vCPU · 16 GB · SSD 200 GB", "+ read replica khi tải tăng"]),
    row(["Redis (cache/session)", "2 vCPU · 4 GB", "Tăng tốc phiên & truy vấn nóng"]),
    row(["Qdrant (Vector DB)", "4 vCPU · 16 GB · SSD 100 GB", "Embedding cho RAG"]),
    row(["Object Storage (video, tài liệu)", "S3 / MinIO · 1–2 TB", "Kèm sao lưu"]),
    row(["Load Balancer", "Managed LB hoặc Nginx", "TLS termination, định tuyến"]),
  ]),
  spacer(60),
  p("Lưu ý quan trọng về GPU & chi phí AI: nếu dùng API LLM ngoài (Claude) cho RAG/chấm bài thì có thể KHÔNG cần GPU riêng — chỉ cần server CPU + chi phí API theo token. Chỉ cần GPU khi tự vận hành mô hình (embedding/chấm bài) trên hạ tầng nội bộ. Đây là đòn bẩy tiết kiệm chi phí lớn ở giai đoạn đầu.", { bold: true, color: NAVY, justify: true }),
  spacer(120),
  h2("10.3. Phương án hạ tầng & chi phí vận hành"),
  p("Chi phí ước tính hằng tháng (tham khảo), chưa gồm chi phí API LLM:", { italics: true, color: GREY }),
  table([2200, 3560, 1800, 1800], ["Phương án", "Mô tả", "Ưu / Nhược", "Ước tính/tháng"], [
    row(["A. Cloud quản lý (AWS/GCP/Azure)", "Managed DB, container, GPU on-demand", "Mở rộng nhanh / chi phí cao", "~20–50 tr.đ"]),
    row(["B. VPS/Cloud VN (Viettel, VNG, FPT)", "Máy chủ ảo + tự quản trị", "Rẻ, dữ liệu trong nước / tự vận hành", "~7–20 tr.đ"]),
    row(["C. Lai (On-premise + GPU thuê)", "Server tại trường + GPU thuê on-demand", "Kiểm soát dữ liệu / đầu tư ban đầu lớn", "Capex + ~5–15 tr.đ"]),
  ]),
  spacer(60),
  p("Khuyến nghị: giai đoạn khởi điểm chọn phương án B (VPS Việt Nam) để tối ưu chi phí và lưu dữ liệu trong nước; dùng API LLM ngoài thay cho GPU riêng. Khi quy mô tăng, chuyển dần sang phương án A có khả năng co giãn.", { justify: true }),
  spacer(120),
  h2("10.4. Mô hình triển khai & vận hành"),
  bullet("3 môi trường tách biệt: Dev → Staging → Production."),
  bullet("Đóng gói Docker; điều phối bằng Docker Compose (khởi điểm) → Kubernetes khi mở rộng."),
  bullet("CI/CD (GitHub Actions/GitLab CI): build → test → deploy tự động; triển khai blue-green/canary, rollback nhanh."),
  bullet("Sao lưu theo quy tắc 3-2-1: DB sao lưu hằng ngày, lưu ≥ 30 ngày; kiểm thử phục hồi định kỳ."),
  bullet("Giám sát: Prometheus + Grafana + Sentry; cảnh báo theo ngưỡng; theo dõi chi phí API AI."),
  spacer(120),
  h2("10.5. Bảo mật nhiều lớp (Defense in Depth)"),
  table([2600, 6760], ["Lớp", "Biện pháp"], [
    row(["Xác thực & phân quyền", "JWT + refresh token; RBAC theo 4 vai trò; MFA cho Admin/CTSV; hết hạn & thu hồi phiên"]),
    row(["Mã hóa", "HTTPS/TLS 1.2+ toàn hệ thống; mã hóa dữ liệu nhạy cảm khi lưu (at-rest); băm mật khẩu bằng bcrypt/argon2"]),
    row(["API & ứng dụng", "API Gateway, rate limiting, kiểm tra đầu vào, chống SQLi/XSS/CSRF, cấu hình CORS chặt"]),
    row(["Bảo vệ dữ liệu sinh viên", "Điểm rèn luyện/học lực là dữ liệu nhạy cảm: nguyên tắc tối thiểu quyền, ẩn danh khi phân tích, nhật ký truy cập"]),
    row(["An toàn AI", "Chống prompt injection; không gửi PII không cần thiết tới LLM; kiểm duyệt đầu ra; cô lập dữ liệu theo người dùng"]),
    row(["Hạ tầng & mạng", "Tách mạng (DB/AI ở subnet riêng), tường lửa, quản lý bí mật (Vault/Secrets Manager), vá lỗi định kỳ"]),
    row(["Giám sát & ứng cứu", "Nhật ký kiểm toán, phát hiện bất thường, quy trình ứng cứu sự cố, sao lưu & khôi phục thảm họa (DR)"]),
    row(["Tuân thủ", "Tuân thủ quy định bảo vệ dữ liệu cá nhân; chính sách lưu trữ & xóa dữ liệu; rà soát quyền định kỳ"]),
  ]),
  spacer(60),
  p("Trước khi go-live: quét lỗ hổng và kiểm thử xâm nhập (pentest); rà soát phân quyền; diễn tập khôi phục dữ liệu.", { italics: true, color: GREY }),
  new Paragraph({ children: [new PageBreak()] }),
];

/* ============================ 11. KIỂM THỬ & VẬN HÀNH ============================ */
const sec9 = [
  h1("11. Kiểm Thử, Triển Khai & Vận Hành"),
  h2("11.1. Chiến lược kiểm thử"),
  table([2600, 6760], ["Loại", "Phạm vi"], [
    row(["Unit test", "Logic nghiệp vụ lõi, mục tiêu độ phủ ≥ 70%"]),
    row(["Integration test", "API Gateway, CSDL, dịch vụ AI, Lark/Base"]),
    row(["Đánh giá AI", "Bộ test cho chấm bài, phân loại, Risk Score: độ chính xác & an toàn"]),
    row(["E2E test", "Kịch bản người dùng đầu-cuối tự động hóa"]),
    row(["Hiệu năng", "Tải đồng thời, độ trễ AI, throughput GPU"]),
    row(["Bảo mật", "Quét lỗ hổng, kiểm thử xâm nhập, rà soát phân quyền"]),
    row(["UAT", "CTSV & giảng viên nghiệm thu trên staging"]),
    row(["Kiểm thử di trú", "Đối soát bản ghi v1 vs v2, kiểm tra toàn vẹn & tính đúng"]),
  ]),
  spacer(120),
  h2("11.2. Triển khai"),
  numbered("Môi trường tách biệt Dev → Staging → Production."),
  numbered("CI/CD tự động build, test, triển khai; rollback nhanh khi sự cố."),
  numbered("AI Services triển khai container riêng, mở rộng theo tải GPU."),
  numbered("Giám sát chủ động, cảnh báo theo ngưỡng, theo dõi chi phí AI."),
  h2("11.3. Vận hành sau go-live"),
  bullet("Hypercare 2–4 tuần đầu, hỗ trợ tăng cường."),
  bullet("Quy trình xử lý sự cố & SLA rõ ràng."),
  bullet("Thu thập phản hồi, lập kế hoạch cải tiến (giai đoạn sau)."),
  new Paragraph({ children: [new PageBreak()] }),
];

/* ============================ 10. PHỤ LỤC ============================ */
const sec10 = [
  h1("12. Phụ Lục"),
  h2("12.1. Thuật ngữ"),
  table([2600, 6760], ["Thuật ngữ", "Giải thích"], [
    row(["LMS", "Learning Management System – Hệ thống quản lý học tập"]),
    row(["CTSV / CSSV", "Công tác Sinh viên"]),
    row(["R-point", "Điểm rèn luyện / ý thức của sinh viên"]),
    row(["RAG", "Retrieval-Augmented Generation – Sinh nội dung có truy hồi ngữ cảnh"]),
    row(["Risk Score", "Điểm rủi ro dự báo sinh viên có nguy cơ"]),
    row(["Modular Monolith", "Kiến trúc khối nguyên module hóa"]),
    row(["Qdrant", "Vector database lưu embedding cho AI"]),
    row(["One Gate (Rika)", "Cổng dịch vụ một cửa tự động hóa thủ tục"]),
    row(["ETL", "Extract-Transform-Load – quy trình trích xuất, biến đổi, nạp dữ liệu di trú"]),
    row(["Cutover", "Thời điểm chuyển đổi chính thức từ v1 sang v2"]),
  ]),
  spacer(160),
  h2("12.2. Các bước tiếp theo"),
  numbered("Rà soát ước lượng & nhân sự theo nguồn lực thực tế."),
  numbered("Phê duyệt phạm vi, ngân sách và đội dự án."),
  numbered("Thiết lập công cụ quản lý & môi trường CI/CD."),
  numbered("Khởi động Sprint S1 (16/06/2026)."),
  spacer(200), ruleP(),
  p("— Kết thúc tài liệu —", { italics: true, color: GREY }),
];

/* ============================ ASSEMBLE ============================ */
const doc = new Document({
  creator: "Ban dự án LMS AI",
  title: "Kế hoạch triển khai & quản lý dự án LMS AI",
  description: "Tài liệu kế hoạch hệ thống LMS tích hợp AI – tự động hóa CTSV",
  styles: {
    default: { document: { run: { font: "Arial", size: 22, color: "1A1A1A" } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 30, bold: true, color: NAVY, font: "Arial" },
        paragraph: { spacing: { before: 280, after: 160 }, outlineLevel: 0,
          border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: ACCENT, space: 4 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, color: BLUE, font: "Arial" },
        paragraph: { spacing: { before: 200, after: 100 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 23, bold: true, color: ACCENT, font: "Arial" },
        paragraph: { spacing: { before: 140, after: 80 }, outlineLevel: 2 } },
    ],
  },
  numbering: { config: [
    { reference: "bullets", levels: [
      { level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
        style: { run: { color: ACCENT }, paragraph: { indent: { left: 540, hanging: 280 } } } },
      { level: 1, format: LevelFormat.BULLET, text: "–", alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 1080, hanging: 280 } } } },
    ]},
    { reference: "nums", levels: [
      { level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 540, hanging: 300 } } } },
    ]},
  ]},
  sections: [
    { properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      children: titlePage },
    { properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      headers: { default: new Header({ children: [ new Paragraph({
        tabStops: [{ type: TabStopType.RIGHT, position: 9360 }],
        border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF", space: 2 } },
        children: [ new TextRun({ text: "LMS AI – Kế hoạch triển khai & quản lý dự án", size: 16, color: GREY }),
          new TextRun({ text: "\tv2.0", size: 16, color: GREY }) ] }) ] }) },
      footers: { default: new Footer({ children: [ new Paragraph({
        tabStops: [{ type: TabStopType.RIGHT, position: 9360 }],
        border: { top: { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF", space: 2 } },
        children: [ new TextRun({ text: "Bảo mật – Lưu hành nội bộ", size: 16, color: GREY }),
          new TextRun({ text: "\tTrang ", size: 16, color: GREY }),
          new TextRun({ children: [PageNumber.CURRENT], size: 16, color: GREY }),
          new TextRun({ text: " / ", size: 16, color: GREY }),
          new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 16, color: GREY }) ] }) ] }) },
      children: [ ...docControl, ...sec1, ...sec2, ...sec3, ...secMig, ...sec4, ...sec5, ...sec6, ...sec7, ...sec8, ...secInfra, ...sec9, ...sec10 ] },
  ],
});

Packer.toBuffer(doc).then((buffer) => {
  fs.writeFileSync("/Users/luannguyen/Desktop/LMS-AI/Ke_Hoach_Trien_Khai_LMS_AI.docx", buffer);
  console.log("OK - document written");
});
