const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, LevelFormat, TabStopType,
  TableOfContents, HeadingLevel, BorderStyle, WidthType, ShadingType,
  VerticalAlign, PageNumber, PageBreak
} = require("docx");
const fs = require("fs");

const NAVY = "1F3864", BLUE = "2E5496", ACCENT = "2E75B6", GREY = "595959";
const GREEN = "548235", ORANGE = "C55A11", PURPLE = "7030A0";
const LABELBG = "EAF1FB";
const CONTENT_W = 9360;

const h1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const h2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
function p(text, opts = {}) {
  return new Paragraph({ spacing: { after: 110, line: 276 }, alignment: opts.justify ? AlignmentType.JUSTIFIED : undefined,
    children: [new TextRun({ text, italics: opts.italics, bold: opts.bold, color: opts.color })] });
}
const border = { style: BorderStyle.SINGLE, size: 1, color: "C7CEDB" };
const borders = { top: border, bottom: border, left: border, right: border };
function cell(content, { w, fill, bold, color, align, vAlign } = {}) {
  const paras = Array.isArray(content) ? content : [content];
  return new TableCell({ borders, width: { size: w, type: WidthType.DXA },
    shading: fill ? { fill, type: ShadingType.CLEAR } : undefined,
    margins: { top: 50, bottom: 50, left: 110, right: 110 }, verticalAlign: vAlign || VerticalAlign.CENTER,
    children: paras.map((t) => typeof t === "string"
      ? new Paragraph({ alignment: align, spacing: { after: 0, line: 250 }, children: [new TextRun({ text: t, bold, color })] }) : t) });
}
const spacer = (after = 120) => new Paragraph({ spacing: { after }, children: [new TextRun("")] });

// One function spec block
function funcSpec(f) {
  const lw = [2000, 7360];
  const infoRow = (label, val) => new TableRow({ children: [
    cell(label, { w: lw[0], fill: LABELBG, bold: true, color: NAVY }),
    cell(val, { w: lw[1], align: AlignmentType.LEFT }),
  ] });
  const info = new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: lw, rows: [
    infoRow("Mục đích", f.purpose),
    infoRow("Người dùng", f.actors),
    infoRow("Tiền điều kiện", f.pre),
    infoRow("Đầu ra", f.output),
  ] });
  const flowSteps = f.flow.map((s, i) => new Paragraph({
    spacing: { after: 40, line: 264 }, indent: { left: 540, hanging: 320 },
    children: [new TextRun({ text: `${i + 1}. `, bold: true, color: ACCENT }), new TextRun(s)] }));
  const ruleItems = f.rules.map((r) => new Paragraph({
    numbering: { reference: "nv-bullets", level: 0 }, spacing: { after: 40, line: 260 },
    children: [new TextRun(r)] }));
  return [
    h2(`${f.id}. ${f.name}`),
    info,
    spacer(40),
    new Paragraph({ spacing: { before: 40, after: 50 }, children: [new TextRun({ text: "Luồng nghiệp vụ", bold: true, color: BLUE })] }),
    ...flowSteps,
    new Paragraph({ spacing: { before: 60, after: 50 }, children: [new TextRun({ text: "Quy tắc nghiệp vụ", bold: true, color: BLUE })] }),
    ...ruleItems,
    spacer(160),
  ];
}
function groupHeading(letter, title) {
  return [ new Paragraph({ pageBreakBefore: true, heading: HeadingLevel.HEADING_1, children: [new TextRun(`${letter}. ${title}`)] }) ];
}

/* ===================== CONTENT ===================== */
const A = [
  { id: "A1", name: "Quản lý chương trình đào tạo & học kỳ",
    purpose: "Định nghĩa và quản lý cấu trúc chương trình đào tạo, danh mục môn học và học kỳ — nền tảng cho mọi hoạt động học tập.",
    actors: "Quản trị viên, Phòng đào tạo", pre: "Đã đăng nhập, có quyền quản trị đào tạo.",
    output: "Cây chương trình đào tạo & lịch học kỳ đã chuẩn hóa, sẵn sàng cho các phân hệ khác.",
    flow: ["Tạo/chỉnh chương trình đào tạo theo ngành, khóa.", "Khai báo danh mục môn học và gán định danh chuẩn base_subject_id.",
      "Thiết lập học kỳ và các mốc thời gian.", "Gán môn vào chương trình & học kỳ tương ứng.", "Lưu và xuất bản để các phân hệ khác sử dụng."],
    rules: ["Mỗi môn có base_subject_id duy nhất, bất biến giữa các khóa.", "Chương trình được version hóa khi có thay đổi.", "Không xóa môn đã phát sinh lớp hoặc điểm."] },
  { id: "A2", name: "Vận hành lớp học (lịch, điểm danh, phân nhóm)",
    purpose: "Quản lý lớp học vật lý: lịch, sĩ số, điểm danh và phân nhóm sinh viên trong lớp.",
    actors: "Giảng viên, Quản trị viên, Sinh viên (xem)", pre: "Lớp đã được tạo từ chương trình/học kỳ.",
    output: "Lịch lớp, dữ liệu điểm danh và nhật ký lớp (class log).",
    flow: ["Hệ thống tạo lớp từ môn học + học kỳ.", "Xếp lịch và phòng học.", "Sinh viên ghi danh hoặc được gán vào lớp.",
      "Giảng viên điểm danh mỗi buổi (thủ công/QR).", "Ghi nhận vào nhật ký lớp.", "Phân nhóm học tập trong lớp khi cần."],
    rules: ["Tách lớp vật lý khỏi định nghĩa chương trình để hỗ trợ học đa tiến độ.", "Điểm danh là đầu vào tính điểm rèn luyện/chuyên cần.", "Cảnh báo khi vắng vượt ngưỡng quy định."] },
  { id: "A3", name: "Chuẩn hóa & lịch sử dữ liệu lớp",
    purpose: "Giải quyết bất nhất dữ liệu khi sinh viên học đa tiến độ; lưu lịch sử lớp và quy đổi môn tương đương.",
    actors: "Hệ thống (tự động), Phòng đào tạo", pre: "Có dữ liệu lớp/môn học.",
    output: "Dữ liệu môn/lớp chuẩn hóa, có lịch sử và khả năng quy đổi tương đương.",
    flow: ["Gán base_subject_id thống nhất giữa các khóa.", "Tạo ảnh chụp class_course_history theo từng môn/lớp khi kết thúc.",
      "Khi quy đổi, tra bảng course_equivalents để ánh xạ môn tương đương.", "Dùng dữ liệu chuẩn hóa để tính tiến độ và xét tốt nghiệp."],
    rules: ["base_subject_id bất biến theo thời gian.", "Bản ghi lịch sử chỉ ghi thêm, không sửa.", "Quy đổi theo bảng tương đương đã được phê duyệt."] },
  { id: "A4", name: "Kế hoạch học tập cá nhân (IndividualStudyPlan)",
    purpose: "Lập lộ trình môn học cá nhân cho từng sinh viên dựa trên chương trình và tiến độ thực tế.",
    actors: "Sinh viên, Cố vấn học tập", pre: "Sinh viên thuộc một chương trình đào tạo.",
    output: "Lộ trình học cá nhân theo từng học kỳ.",
    flow: ["Hệ thống sinh lộ trình gợi ý theo chương trình và các môn đã hoàn thành.", "Sinh viên/cố vấn điều chỉnh lộ trình.",
      "Kiểm tra điều kiện môn tiên quyết.", "Chốt kế hoạch theo học kỳ.", "Theo dõi tiến độ thực tế so với kế hoạch."],
    rules: ["Tôn trọng môn tiên quyết.", "Cảnh báo khi lệch tiến độ.", "Tự cập nhật khi có quy đổi môn."] },
  { id: "A5", name: "Tự động hóa coi thi",
    purpose: "Tổ chức và giám sát kỳ thi/bài kiểm tra trực tuyến, tự động chấm phần trắc nghiệm.",
    actors: "Giảng viên, Sinh viên, Quản trị viên", pre: "Có ngân hàng câu hỏi/đề thi.",
    output: "Điểm thi và nhật ký làm bài.",
    flow: ["Giảng viên tạo đề từ ngân hàng câu hỏi.", "Cấu hình thời gian, trộn đề và quy tắc.", "Sinh viên làm bài trong thời gian quy định.",
      "Hệ thống giám sát chống gian lận cơ bản.", "Tự động chấm trắc nghiệm và ghi điểm.", "Công bố kết quả."],
    rules: ["Trộn câu hỏi/đáp án để chống gian lận.", "Khóa bài khi hết giờ.", "Lưu đầy đủ nhật ký làm bài."] },
  { id: "A6", name: "E-learning & tùy biến nội dung",
    purpose: "Cung cấp học liệu số (video, tài liệu) và cá nhân hóa nội dung theo năng lực người học.",
    actors: "Giảng viên (tạo), Sinh viên (học)", pre: "Khóa học/bài giảng đã được tạo.",
    output: "Tiến độ học và dữ liệu tương tác với học liệu.",
    flow: ["Giảng viên tải lên/biên soạn học liệu.", "Sắp xếp theo chương/bài.", "Sinh viên học, hệ thống ghi nhận tiến độ.",
      "Đề xuất nội dung phù hợp theo năng lực (liên kết AI cá nhân hóa).", "Đánh dấu hoàn thành."],
    rules: ["Theo dõi tiến độ theo từng bài.", "Mở khóa nội dung tuần tự nếu được cấu hình.", "Hỗ trợ chuẩn SCORM/xAPI."] },
  { id: "A7", name: "Cổng dịch vụ một cửa (One Gate – Rika)",
    purpose: "Tập trung mọi thủ tục hành chính sinh viên về một cổng và tự động hóa quy trình xử lý.",
    actors: "Sinh viên, CTSV, các phòng ban", pre: "Đã đăng nhập.",
    output: "Hồ sơ thủ tục đã xử lý với trạng thái minh bạch.",
    flow: ["Sinh viên nộp yêu cầu/đơn (xác nhận SV, học bổng, nghỉ học...).", "Hệ thống định tuyến tới phòng ban xử lý.",
      "Theo dõi trạng thái xử lý.", "Phê duyệt/từ chối kèm lý do.", "Thông báo kết quả cho sinh viên.", "Lưu hồ sơ."],
    rules: ["Mỗi loại thủ tục có quy trình và SLA riêng.", "Tự động nhắc khi quá hạn xử lý.", "Số hóa toàn bộ biểu mẫu."] },
  { id: "A8", name: "Thông báo tự động",
    purpose: "Gửi thông báo và nhắc nhở theo sự kiện và lịch tới đúng người nhận.",
    actors: "Toàn hệ thống", pre: "Có sự kiện kích hoạt.",
    output: "Thông báo đã gửi kèm trạng thái đã đọc.",
    flow: ["Sự kiện phát sinh (thiếu điểm danh, hạn nộp bài, có kết quả...).", "Hệ thống chọn mẫu và kênh (in-app/email/Lark).",
      "Gửi tới đúng người nhận.", "Ghi nhận trạng thái đã đọc."],
    rules: ["Cấu hình kênh và tần suất gửi.", "Tránh gửi trùng/spam.", "Ưu tiên cảnh báo rủi ro."] },
];

const B = [
  { id: "B1", name: "Quản lý Project / Sprint / Backlog / Task",
    purpose: "Quản lý dự án học tập/đồ án theo phương pháp Agile.",
    actors: "Sinh viên, Giảng viên", pre: "Dự án đã được tạo.",
    output: "Cấu trúc dự án và tiến độ task.",
    flow: ["Tạo Project và gán thành viên.", "Tạo Backlog các hạng mục công việc.", "Lập Sprint và đưa task vào sprint.",
      "Giao task và đặt thời hạn.", "Cập nhật tiến độ.", "Tổng kết sprint."],
    rules: ["Mỗi task thuộc một sprint tại một thời điểm.", "Trạng thái task theo workflow định nghĩa.", "Quyền thao tác theo vai trò trong dự án."] },
  { id: "B2", name: "Bảng Kanban/Scrum & kéo thả trạng thái",
    purpose: "Trực quan hóa và cập nhật nhanh trạng thái công việc bằng thao tác kéo-thả.",
    actors: "Sinh viên, Giảng viên", pre: "Có task trong dự án.",
    output: "Trạng thái task được cập nhật.",
    flow: ["Hiển thị các cột trạng thái (To do / Doing / Done...).", "Người dùng kéo-thả thẻ task giữa các cột.",
      "Hệ thống cập nhật trạng thái qua API.", "Ghi nhận lịch sử thay đổi."],
    rules: ["Chỉ thành viên dự án được thao tác.", "Thay đổi phản ánh tức thời cho mọi người (xem B3)."] },
  { id: "B3", name: "Đồng bộ realtime (WebSocket)",
    purpose: "Đồng bộ thay đổi bảng dự án theo thời gian thực giữa nhiều người dùng.",
    actors: "Thành viên dự án", pre: "Phiên làm việc đang mở.",
    output: "Trạng thái bảng đồng bộ giữa các người dùng.",
    flow: ["Client kết nối WebSocket khi mở bảng dự án.", "Một thay đổi (kéo-thả/sửa) phát ra sự kiện.",
      "Server broadcast tới các client cùng dự án.", "Giao diện cập nhật mà không cần tải lại trang."],
    rules: ["Chỉ broadcast trong phạm vi dự án liên quan.", "Xử lý xung đột theo nguyên tắc last-write.", "Tự kết nối lại khi mất mạng."] },
];

const C = [
  { id: "C1", name: "Tính điểm rèn luyện & điểm danh (process-daily)",
    purpose: "Tự động tổng hợp dữ liệu hằng ngày để tính điểm rèn luyện (R-point) và chuyên cần.",
    actors: "Hệ thống (cron job), CTSV", pre: "Có dữ liệu điểm danh và hoạt động.",
    output: "Điểm rèn luyện và chuyên cần được cập nhật.",
    flow: ["Job process-daily chạy theo lịch.", "Thu thập dữ liệu điểm danh, vi phạm, hoạt động.", "Tính điểm rèn luyện theo công thức quy định.",
      "Cập nhật hồ sơ sinh viên.", "Kích hoạt phân loại và cảnh báo nếu cần."],
    rules: ["Công thức điểm minh bạch và cấu hình được.", "Job chạy idempotent (chạy lại không sai lệch).", "Lưu vết mọi thay đổi."] },
  { id: "C2", name: "Tự động phân loại 4 nhóm A–D",
    purpose: "Xếp sinh viên vào 4 nhóm theo ý thức (R-point) kết hợp học lực để áp đúng quy trình hỗ trợ.",
    actors: "Hệ thống, CTSV", pre: "Có R-point và kết quả học tập.",
    output: "Nhãn nhóm A–D và quy trình hỗ trợ được kích hoạt.",
    flow: ["Lấy R-point và điểm học lực của sinh viên.", "Áp ma trận phân loại (A: tốt-khá/giỏi; B: kém-khá/giỏi; C: tốt-TB/yếu; D: kém-TB/yếu).",
      "Gán nhóm cho sinh viên.", "Kích hoạt quy trình xử lý tương ứng với nhóm.", "Ghi nhận thay đổi nhóm theo thời gian."],
    rules: ["Ngưỡng phân loại cấu hình được.", "Con người có quyền phúc tra/điều chỉnh.", "Lưu lịch sử phân nhóm."] },
  { id: "C3", name: "Tích hợp Lark/Base & bàn giao tự động",
    purpose: "Kết nối quy trình với Lark/Base để tự động bàn giao công việc giữa các bộ phận.",
    actors: "CTSV, các phòng ban, hệ thống", pre: "Đã cấu hình kết nối Lark/Base.",
    output: "Nhiệm vụ được bàn giao và theo dõi liên thông giữa LMS và Lark.",
    flow: ["Một sự kiện (ví dụ sinh viên nhóm D) sinh ra nhiệm vụ.", "Hệ thống đẩy nhiệm vụ sang Lark/Base qua API.",
      "Người phụ trách nhận và xử lý trên Lark.", "Trạng thái đồng bộ ngược về LMS.", "Đóng nhiệm vụ khi hoàn tất."],
    rules: ["Ánh xạ trường dữ liệu rõ ràng giữa hai hệ.", "Cơ chế retry khi lỗi đồng bộ.", "Lưu nhật ký đồng bộ."] },
  { id: "C4", name: "Chăm sóc sinh viên",
    purpose: "Quản lý hoạt động theo dõi, can thiệp và hỗ trợ sinh viên — đặc biệt nhóm nguy cơ (C/D, Risk Score cao) — để cải thiện kết quả học tập và rèn luyện.",
    actors: "CTSV, Cố vấn học tập, Giảng viên", pre: "Sinh viên đã được phân loại nhóm và/hoặc có cảnh báo Risk Score.",
    output: "Hồ sơ chăm sóc với lịch sử can thiệp và kết quả theo dõi.",
    flow: ["Hệ thống đề xuất danh sách sinh viên cần chăm sóc (theo nhóm A–D và Risk Score).",
      "Phân công cố vấn/người phụ trách cho từng sinh viên.", "Lập kế hoạch can thiệp (tư vấn, kèm cặp, nhắc nhở) và đặt lịch.",
      "Thực hiện và ghi nhận nội dung, kết quả mỗi lần tiếp xúc.", "Theo dõi tiến triển; cập nhật Risk Score/nhóm sau can thiệp.",
      "Đóng hồ sơ khi sinh viên ổn định hoặc chuyển cấp xử lý cao hơn."],
    rules: ["Liên kết với phân loại 4 nhóm (C2) và Risk Score (D4) để ưu tiên đối tượng.",
      "Mọi lần can thiệp được lưu vết, có người phụ trách rõ ràng.",
      "Tự động nhắc lịch theo dõi và cảnh báo khi quá hạn chăm sóc.",
      "Dữ liệu chăm sóc là nhạy cảm: kiểm soát truy cập theo vai trò."] },
];

const D = [
  { id: "D1", name: "Trợ lý ảo / Trợ giảng AI (RAG)",
    purpose: "Hỗ trợ hỏi đáp theo ngữ cảnh học liệu và tư vấn theo kịch bản, có trích dẫn nguồn.",
    actors: "Sinh viên, Giảng viên", pre: "Học liệu đã được tạo embedding và lưu trong Qdrant.",
    output: "Câu trả lời có trích dẫn nguồn kèm nhật ký hội thoại.",
    flow: ["Người dùng đặt câu hỏi.", "Hệ thống nhúng vector câu hỏi và truy hồi đoạn liên quan từ Qdrant.",
      "Ghép ngữ cảnh truy hồi vào prompt gửi tới Claude.", "Nhận câu trả lời kèm trích dẫn nguồn.", "Kiểm duyệt, hiển thị và thu phản hồi hữu ích/không."],
    rules: ["Chỉ trả lời trong phạm vi tri thức được phép, không bịa.", "Luôn trích dẫn nguồn.", "Cô lập dữ liệu theo người dùng."] },
  { id: "D2", name: "AI Project Agent (phân rã công việc)",
    purpose: "Tự động phân rã mục tiêu dự án thành danh sách task khả thi để đưa vào backlog.",
    actors: "Sinh viên, Giảng viên", pre: "Có mô tả dự án/mục tiêu.",
    output: "Danh sách task/sprint đề xuất trong backlog.",
    flow: ["Người dùng nhập mục tiêu dự án.", "Agent phân tích và đề xuất danh sách task/sprint.",
      "Gợi ý thứ tự thực hiện và ước lượng.", "Người dùng duyệt và đưa vào backlog.", "Đồng bộ vào module Quản lý Dự án."],
    rules: ["Đề xuất chỉ là gợi ý; người dùng quyết định cuối.", "Bám sát mục tiêu đề ra.", "Tránh tạo task trùng lặp."] },
  { id: "D3", name: "Chấm bài tự luận tự động",
    purpose: "Chấm và phản hồi bài tự luận ngắn bằng AI để giảm tải cho giảng viên.",
    actors: "Giảng viên (giám sát), Sinh viên (nhận phản hồi)", pre: "Có bài làm và barem/đáp án mẫu.",
    output: "Điểm số kèm nhận xét chi tiết.",
    flow: ["Sinh viên nộp bài.", "Hệ thống gửi bài làm và barem tới mô hình chấm.", "AI cho điểm theo tiêu chí và đưa nhận xét.",
      "Giảng viên rà soát/điều chỉnh (human-in-the-loop).", "Công bố điểm và phản hồi."],
    rules: ["Giảng viên là người quyết định điểm cuối.", "Lưu cơ sở/lập luận chấm điểm.", "Đánh giá độ chính xác định kỳ; minh bạch tiêu chí."] },
  { id: "D4", name: "Risk Score engine (cảnh báo sớm)",
    purpose: "Tính điểm rủi ro thời gian thực để cảnh báo sinh viên có nguy cơ (bỏ học, rớt môn).",
    actors: "CTSV, Cố vấn học tập, Giảng viên", pre: "Có dữ liệu học tập, chuyên cần và rèn luyện.",
    output: "Risk Score kèm cảnh báo và khuyến nghị can thiệp.",
    flow: ["Thu thập đặc trưng (điểm, vắng, R-point, tiến độ).", "Mô hình tính Risk Score.", "So với ngưỡng để phân mức rủi ro.",
      "Sinh cảnh báo và gợi ý can thiệp.", "Theo dõi biến động theo thời gian."],
    rules: ["Cập nhật ngay khi dữ liệu thay đổi.", "Minh bạch các yếu tố ảnh hưởng; cảnh báo sớm ≥ 2 tuần.", "Con người quyết định biện pháp can thiệp."] },
  { id: "D5", name: "Tái phân nhóm động",
    purpose: "Tự động cập nhật nhóm hỗ trợ khi dữ liệu của sinh viên thay đổi.",
    actors: "Hệ thống, CTSV", pre: "Đã có phân loại ban đầu.",
    output: "Nhóm sinh viên được cập nhật động.",
    flow: ["Theo dõi thay đổi R-point/học lực/Risk Score.", "Khi vượt ngưỡng, đánh giá lại nhóm.", "Chuyển sinh viên sang nhóm phù hợp.",
      "Cập nhật quy trình hỗ trợ.", "Thông báo người phụ trách."],
    rules: ["Có độ trễ chống dao động (hysteresis).", "Lưu lịch sử chuyển nhóm.", "Cho phép xác nhận thủ công."] },
  { id: "D6", name: "Dashboard dự báo rủi ro",
    purpose: "Cung cấp bảng phân tích và dự báo rủi ro cho quản lý ra quyết định.",
    actors: "CTSV, Ban quản lý, Giảng viên", pre: "Có Risk Score và dữ liệu phân loại.",
    output: "Dashboard và báo cáo rủi ro.",
    flow: ["Tổng hợp dữ liệu rủi ro toàn trường/lớp.", "Hiển thị biểu đồ, lọc theo lớp/khoa/nhóm.", "Drill-down tới từng sinh viên.",
      "Xuất báo cáo.", "Cảnh báo các điểm nóng."],
    rules: ["Phân quyền xem theo phạm vi quản lý.", "Dữ liệu cập nhật định kỳ.", "Ẩn danh khi cần phân tích tổng hợp."] },
];

const E = [
  { id: "E1", name: "Xác thực & phân quyền (Auth · JWT · RBAC)",
    purpose: "Đảm bảo truy cập an toàn theo vai trò người dùng.",
    actors: "Toàn bộ người dùng", pre: "Tài khoản đã tồn tại.",
    output: "Phiên đăng nhập an toàn và phân quyền đúng.",
    flow: ["Người dùng đăng nhập.", "Hệ thống xác thực và cấp JWT (access + refresh).", "Mỗi yêu cầu kèm token.",
      "Kiểm tra quyền theo vai trò (RBAC).", "Làm mới/thu hồi token khi cần."],
    rules: ["4 vai trò: Admin / Giảng viên / Sinh viên / CTSV.", "MFA cho vai trò nhạy cảm (Admin/CTSV).", "Hết hạn phiên; nguyên tắc tối thiểu quyền."] },
  { id: "E2", name: "API Gateway",
    purpose: "Cổng vào duy nhất định tuyến và bảo vệ các dịch vụ phía sau.",
    actors: "Hệ thống", pre: "Các dịch vụ backend sẵn sàng.",
    output: "Request được định tuyến an toàn tới đúng dịch vụ.",
    flow: ["Nhận mọi request từ client.", "Xác thực và áp rate limit.", "Định tuyến tới LMS Core hoặc AI Services.",
      "Tổng hợp/định dạng phản hồi.", "Ghi log và giám sát."],
    rules: ["Chặn truy cập trực tiếp vào dịch vụ nội bộ.", "Áp rate limit chống lạm dụng.", "Chuẩn hóa định dạng lỗi."] },
];

const F = [
  { id: "F1", name: "Quản lý kỳ thi & cuộc thi",
    purpose: "Trung tâm tổ chức mọi kỳ thi và cuộc thi: tạo, cấu hình, công bố và theo dõi toàn bộ vòng đời kỳ thi.",
    actors: "Quản trị khảo thi, Phòng đào tạo, Giảng viên", pre: "Có quyền tổ chức khảo thi.",
    output: "Kỳ thi/cuộc thi được khởi tạo với cấu hình đầy đủ, sẵn sàng cho các bước tiếp theo.",
    flow: ["Tạo kỳ thi/cuộc thi (tên, loại, môn/lĩnh vực, thời gian).", "Cấu hình quy chế: hình thức (trắc nghiệm/tự luận/hỗn hợp), thời lượng, thang điểm.",
      "Gắn ngân hàng câu hỏi và đề thi liên quan.", "Thiết lập ca thi, phòng thi và hội đồng.", "Công bố kỳ thi và mở đăng ký.", "Theo dõi trạng thái cho tới khi có kết quả."],
    rules: ["Mỗi kỳ thi có quy chế và mốc thời gian rõ ràng.", "Phân biệt thi nội bộ (môn học) và cuộc thi (contest) mở rộng.", "Khóa cấu hình sau khi mở đăng ký để đảm bảo công bằng."] },
  { id: "F2", name: "Ngân hàng câu hỏi",
    purpose: "Quản lý kho câu hỏi dùng chung cho việc ra đề, phân loại theo môn và độ khó.",
    actors: "Giảng viên, Quản trị khảo thi", pre: "Có môn học/lĩnh vực để gán câu hỏi.",
    output: "Ngân hàng câu hỏi có cấu trúc, sẵn sàng cho việc sinh đề.",
    flow: ["Tạo/nhập câu hỏi (trắc nghiệm, tự luận, điền khuyết...).", "Gán môn, chủ đề, độ khó và đáp án/barem.",
      "Duyệt chất lượng câu hỏi.", "Gắn nhãn để lọc và tái sử dụng.", "Thống kê tần suất sử dụng và độ phân biệt."],
    rules: ["Câu hỏi có phân loại độ khó và chủ đề.", "Câu hỏi phải được duyệt trước khi đưa vào đề chính thức.", "Kiểm soát quyền xem để tránh lộ đề."] },
  { id: "F3", name: "Tạo & duyệt đề thi",
    purpose: "Sinh đề thi từ ngân hàng câu hỏi theo ma trận đề, trộn đề và phê duyệt.",
    actors: "Giảng viên ra đề, Hội đồng duyệt đề", pre: "Ngân hàng câu hỏi đã sẵn sàng.",
    output: "Đề thi đã duyệt, kèm các mã đề trộn.",
    flow: ["Khai báo ma trận đề (số câu theo chủ đề/độ khó).", "Hệ thống sinh đề tự động hoặc chọn thủ công.",
      "Trộn câu hỏi/đáp án tạo nhiều mã đề.", "Hội đồng rà soát và phê duyệt.", "Khóa đề và lưu phiên bản."],
    rules: ["Đề bám ma trận đã duyệt.", "Mỗi mã đề có đáp án tương ứng để chấm.", "Đề chỉ mở vào thời điểm thi để chống lộ đề."] },
  { id: "F4", name: "Ca thi, phòng thi & xếp chỗ",
    purpose: "Tổ chức ca thi, phân phòng, xếp chỗ thí sinh và phân công hội đồng coi thi.",
    actors: "Quản trị khảo thi, Cán bộ coi thi", pre: "Kỳ thi đã được tạo và có danh sách thí sinh.",
    output: "Lịch ca thi, sơ đồ phòng/chỗ ngồi và phân công coi thi.",
    flow: ["Tạo các ca thi theo thời gian.", "Gán phòng thi và sức chứa.", "Xếp thí sinh vào phòng/chỗ ngồi (tránh trùng, chống gian lận).",
      "Phân công cán bộ coi thi cho từng phòng.", "Xuất danh sách phòng thi và biên bản."],
    rules: ["Không xếp quá sức chứa phòng.", "Hạn chế thí sinh cùng nhóm ngồi cạnh nhau.", "Mỗi phòng có tối thiểu số cán bộ coi thi theo quy chế."] },
  { id: "F5", name: "Đăng ký dự thi",
    purpose: "Quản lý đăng ký và xét duyệt danh sách thí sinh tham gia kỳ thi/cuộc thi.",
    actors: "Sinh viên/Thí sinh, Quản trị khảo thi", pre: "Kỳ thi đã mở đăng ký.",
    output: "Danh sách thí sinh hợp lệ cho kỳ thi.",
    flow: ["Thí sinh đăng ký dự thi (hoặc hệ thống tự gán theo lớp/môn).", "Kiểm tra điều kiện dự thi (học phí, chuyên cần, tiên quyết).",
      "Duyệt/từ chối đăng ký.", "Chốt danh sách dự thi.", "Gửi thông báo lịch và phòng thi."],
    rules: ["Chỉ thí sinh đủ điều kiện mới được dự thi.", "Khóa đăng ký theo hạn quy định.", "Lưu vết thay đổi danh sách."] },
  { id: "F6", name: "Chấm thi, kết quả & chứng chỉ",
    purpose: "Chấm bài thi (tự động và thủ công), công bố kết quả, xếp hạng và cấp chứng chỉ.",
    actors: "Giảng viên chấm thi, Hội đồng, Thí sinh (xem)", pre: "Kỳ thi đã hoàn tất và có bài làm.",
    output: "Kết quả thi, bảng xếp hạng và chứng chỉ (nếu có).",
    flow: ["Tự động chấm phần trắc nghiệm theo đáp án mã đề.", "Chấm tự luận (có thể dùng AI hỗ trợ — xem D3) với người duyệt cuối.",
      "Tổng hợp điểm và phúc khảo nếu có khiếu nại.", "Công bố kết quả và xếp hạng.", "Cấp và xác thực chứng chỉ cho thí sinh đạt."],
    rules: ["Trắc nghiệm chấm tự động; tự luận có người quyết định cuối.", "Hỗ trợ quy trình phúc khảo minh bạch.", "Chứng chỉ có mã xác thực chống giả mạo."] },
];

/* ===================== ASSEMBLE ===================== */
const intro = [
  h1("Giới Thiệu & Cách Đọc"),
  p("Tài liệu mô tả chi tiết nghiệp vụ của toàn bộ chức năng trong hệ thống LMS AI (v2). Đây là tài liệu đồng hành với Kế hoạch Triển khai & Quản lý Dự án, phục vụ đội phát triển và các bên nghiệp vụ thống nhất cách hệ thống hoạt động.", { justify: true }),
  p("Mỗi chức năng được mô tả theo cấu trúc thống nhất:", {}),
  ...["Mục đích – chức năng giải quyết việc gì.", "Người dùng – ai sử dụng/tham gia.", "Tiền điều kiện – điều kiện cần trước khi thực hiện.",
      "Luồng nghiệp vụ – các bước xử lý từ đầu vào đến đầu ra.", "Quy tắc nghiệp vụ – ràng buộc/nguyên tắc bắt buộc.", "Đầu ra – kết quả tạo ra."]
    .map((t) => new Paragraph({ numbering: { reference: "nv-bullets", level: 0 }, spacing: { after: 40 }, children: [new TextRun(t)] })),
  p("Các chức năng được nhóm theo 6 phân hệ: (A) Lõi LMS, (B) Quản lý Dự án, (C) Tự động hóa CTSV, (D) AI Services, (E) Nền tảng, (F) Khảo thi.", { italics: true, color: GREY }),
];

const titlePage = [
  new Paragraph({ spacing: { before: 1900 }, children: [new TextRun("")] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 },
    children: [new TextRun({ text: "ĐẶC TẢ NGHIỆP VỤ", bold: true, size: 30, color: ACCENT, allCaps: true })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 80 },
    children: [new TextRun({ text: "HỆ THỐNG LMS TÍCH HỢP AI", bold: true, size: 52, color: NAVY })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 },
    children: [new TextRun({ text: "Mô tả nghiệp vụ chi tiết các chức năng (v2)", size: 30, color: BLUE })] }),
  new Paragraph({ alignment: AlignmentType.CENTER,
    border: { top: { style: BorderStyle.SINGLE, size: 12, color: ACCENT, space: 8 }, bottom: { style: BorderStyle.SINGLE, size: 12, color: ACCENT, space: 8 } },
    spacing: { before: 200, after: 200 },
    children: [new TextRun({ text: "29 chức năng · 6 phân hệ · Lõi LMS · CTSV · AI · Khảo thi", italics: true, size: 22, color: GREY })] }),
  new Paragraph({ spacing: { before: 1500 }, children: [new TextRun("")] }),
  new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Phiên bản 1.0 · 15/06/2026", size: 22, color: GREY })] }),
  new Paragraph({ children: [new PageBreak()] }),
  new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text: "Mục Lục", bold: true, size: 36, color: NAVY })] }),
  new TableOfContents("Mục lục", { hyperlink: true, headingStyleRange: "1-2" }),
  new Paragraph({ children: [new PageBreak()] }),
];

const body = [
  ...intro,
  ...groupHeading("A", "Lõi LMS (LMS Core)"), ...A.flatMap(funcSpec),
  ...groupHeading("B", "Module Quản lý Dự án"), ...B.flatMap(funcSpec),
  ...groupHeading("C", "Tự động hóa CTSV"), ...C.flatMap(funcSpec),
  ...groupHeading("D", "AI Services"), ...D.flatMap(funcSpec),
  ...groupHeading("E", "Nền tảng"), ...E.flatMap(funcSpec),
  ...groupHeading("F", "Khảo thi (Trung tâm tổ chức thi)"), ...F.flatMap(funcSpec),
];

const doc = new Document({
  creator: "Ban dự án LMS AI", title: "Đặc tả nghiệp vụ chức năng - LMS AI",
  styles: {
    default: { document: { run: { font: "Arial", size: 22, color: "1A1A1A" } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 30, bold: true, color: NAVY, font: "Arial" },
        paragraph: { spacing: { before: 240, after: 140 }, outlineLevel: 0, border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: ACCENT, space: 4 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 25, bold: true, color: BLUE, font: "Arial" },
        paragraph: { spacing: { before: 200, after: 90 }, outlineLevel: 1, keepNext: true } },
    ],
  },
  numbering: { config: [
    { reference: "nv-bullets", levels: [
      { level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
        style: { run: { color: ACCENT }, paragraph: { indent: { left: 540, hanging: 280 } } } } ] },
  ]},
  sections: [
    { properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } }, children: titlePage },
    { properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      headers: { default: new Header({ children: [ new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: 9360 }],
        border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF", space: 2 } },
        children: [ new TextRun({ text: "LMS AI – Đặc tả nghiệp vụ chức năng", size: 16, color: GREY }), new TextRun({ text: "\tv1.0", size: 16, color: GREY }) ] }) ] }) },
      footers: { default: new Footer({ children: [ new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: 9360 }],
        border: { top: { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF", space: 2 } },
        children: [ new TextRun({ text: "Bảo mật – Lưu hành nội bộ", size: 16, color: GREY }), new TextRun({ text: "\tTrang ", size: 16, color: GREY }),
          new TextRun({ children: [PageNumber.CURRENT], size: 16, color: GREY }), new TextRun({ text: " / ", size: 16, color: GREY }),
          new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 16, color: GREY }) ] }) ] }) },
      children: body },
  ],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync("/Users/luannguyen/Desktop/LMS-AI/Mo_Ta_Nghiep_Vu_Chuc_Nang.docx", buf);
  console.log("OK - nghiep vu doc written");
});
