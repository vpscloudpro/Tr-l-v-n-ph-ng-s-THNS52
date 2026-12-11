import type { DocumentTemplateId } from '../../types/office';

export interface DocumentTemplateField {
  key: string;
  label: string;
  placeholder: string;
  defaultValue: string;
}

export interface DocumentTemplateDefinition {
  id: DocumentTemplateId;
  name: string;
  category: string;
  summary: string;
  defaultParentOrg: string;
  defaultTitle: string;
  defaultAbstract: string;
  defaultDocNumber: string;
  defaultSignerAuthority: string;
  defaultSignerTitle: string;
  defaultSignerName: string;
  defaultRecipients: string;
  fields: DocumentTemplateField[];
  bodyTemplate: string;
}

export const DOCUMENT_TEMPLATES: DocumentTemplateDefinition[] = [
  {
    id: 'decision',
    name: 'Quyết định',
    category: 'Hành chính',
    summary: 'Mẫu Quyết định ban hành quy chế, phân công hoặc bổ nhiệm theo NĐ 30/2020/NĐ-CP.',
    defaultParentOrg: '',
    defaultTitle: 'QUYẾT ĐỊNH',
    defaultAbstract: 'Về việc ban hành Quy chế quản lý văn bản và lưu trữ điện tử',
    defaultDocNumber: '01/QĐ-THNS52',
    defaultSignerAuthority: '',
    defaultSignerTitle: 'GIÁM ĐỐC',
    defaultSignerName: 'Nguyễn Hoàng Minh',
    defaultRecipients: '- Như Điều 3;\n- Ban Giám đốc (để b/c);\n- Lưu: VT, HC.',
    fields: [
      { key: 'authority', label: 'Thẩm quyền ban hành', placeholder: 'GIÁM ĐỐC CÔNG TY TNHH...', defaultValue: 'GIÁM ĐỐC CÔNG TY TNHH VĂN PHÒNG THNS52' },
      { key: 'legalBasis', label: 'Căn cứ ban hành', placeholder: 'Căn cứ Nghị định 30/2020/NĐ-CP...', defaultValue: 'Căn cứ Nghị định số 30/2020/NĐ-CP ngày 05 tháng 3 năm 2020 của Chính phủ về công tác văn thư;\nCăn cứ Điều lệ tổ chức và hoạt động của Công ty TNHH Văn phòng THNS52;\nTheo đề nghị của Trưởng phòng Hành chính Tổng hợp.' },
      { key: 'article1', label: 'Điều 1 (Nội dung quyết định)', placeholder: 'Ban hành kèm theo Quyết định này...', defaultValue: 'Ban hành kèm theo Quyết định này Quy chế soạn thảo, ký duyệt và lưu trữ văn bản điện tử áp dụng thống nhất tại tất cả các phòng ban thuộc Công ty.' },
      { key: 'effectiveDate', label: 'Hiệu lực thi hành', placeholder: 'kể từ ngày ký', defaultValue: 'kể từ ngày 01 tháng 12 năm 2026' },
      { key: 'implementers', label: 'Đơn vị chịu trách nhiệm', placeholder: 'Trưởng các phòng ban...', defaultValue: 'Trưởng phòng Hành chính Tổng hợp, Kế toán trưởng và Trưởng các bộ phận liên quan chịu trách nhiệm thi hành Quyết định này.' },
    ],
    bodyTemplate: `{{authority}}

{{legalBasis}}

QUYẾT ĐỊNH:

Điều 1. {{article1}}

Điều 2. Quyết định này có hiệu lực thi hành {{effectiveDate}}. Các quy định trước đây trái với Quyết định này đều bãi bỏ.

Điều 3. {{implementers}}`,
  },
  {
    id: 'internal-notice',
    name: 'Thông báo',
    category: 'Điều hành',
    summary: 'Mẫu thông báo lịch làm việc, quy định gửi toàn đơn vị theo NĐ 30/2020.',
    defaultParentOrg: '',
    defaultTitle: 'THÔNG BÁO',
    defaultAbstract: 'Về việc triển khai quy trình nộp chứng từ và báo cáo cuối tháng',
    defaultDocNumber: '24/TB-THNS52',
    defaultSignerAuthority: 'TL. GIÁM ĐỐC',
    defaultSignerTitle: 'TRƯỞNG PHÒNG HÀNH CHÍNH',
    defaultSignerName: 'Lê Hoàng Nam',
    defaultRecipients: '- Các phòng ban trực thuộc;\n- Ban Giám đốc (để b/c);\n- Lưu: VT, HC.',
    fields: [
      { key: 'audience', label: 'Kính gửi', placeholder: 'Các phòng ban trực thuộc', defaultValue: 'Toàn thể các phòng ban và Cán bộ Nhân viên' },
      { key: 'effectiveDate', label: 'Thời gian áp dụng', placeholder: 'từ ngày 01/12/2026', defaultValue: 'từ ngày 01 tháng 12 năm 2026' },
      { key: 'content', label: 'Nội dung chi tiết', placeholder: 'Nội dung thông báo', defaultValue: '1. Các đề xuất thanh toán, phiếu thu chi nộp về Phòng Kế toán trước 16 giờ 00 ngày 28 hàng tháng.\n2. Toàn bộ tài liệu giấy cần scan bản PDF rõ nét lưu kèm hồ sơ điện tử.\n3. Trưởng bộ phận chịu trách nhiệm phổ biến tới nhân sự trực thuộc.' },
    ],
    bodyTemplate: `Kính gửi: {{audience}}.

Nhằm nâng cao hiệu quả phối hợp và chuẩn hóa quy trình xử lý văn bản theo Nghị định 30/2020/NĐ-CP, Công ty thông báo kế hoạch áp dụng {{effectiveDate}} như sau:

{{content}}

Đề nghị các phòng ban và cá nhân liên quan nghiêm túc thực hiện. Trong quá trình triển khai nếu có vướng mắc, liên hệ Phòng Hành chính Tổng hợp để được hướng dẫn kịp thời.`,
  },
  {
    id: 'meeting-minutes',
    name: 'Biên bản họp',
    category: 'Hành chính',
    summary: 'Biên bản cuộc họp đúng thể thức gồm thành phần, nội dung và kết luận.',
    defaultParentOrg: '',
    defaultTitle: 'BIÊN BẢN',
    defaultAbstract: 'Cuộc họp rà soát tiến độ triển khai kế hoạch Quý IV năm 2026',
    defaultDocNumber: '11/BB-THNS52',
    defaultSignerAuthority: '',
    defaultSignerTitle: 'CHỦ TỌA',
    defaultSignerName: 'Lê Hoàng Nam',
    defaultRecipients: '- Thành phần tham dự;\n- Ban Giám đốc (để b/c);\n- Lưu: VT, HC.',
    fields: [
      { key: 'timePlace', label: 'Thời gian & Địa điểm', placeholder: '09 giờ 00 ngày 22/11/2026...', defaultValue: '09 giờ 00 ngày 22 tháng 11 năm 2026 tại Phòng họp tầng 5' },
      { key: 'chair', label: 'Chủ tọa', placeholder: 'Ông Lê Hoàng Nam', defaultValue: 'Ông Lê Hoàng Nam - Phó Giám đốc' },
      { key: 'secretary', label: 'Thư ký ghi biên bản', placeholder: 'Bà Phạm Lan Anh', defaultValue: 'Bà Phạm Lan Anh - Chuyên viên Hành chính' },
      { key: 'attendees', label: 'Thành phần tham dự', placeholder: 'Trưởng các phòng ban', defaultValue: 'Trưởng phòng Kinh doanh, Kế toán trưởng, Trưởng phòng Kỹ thuật' },
      { key: 'decisions', label: 'Kết luận & Phân công', placeholder: 'Các đầu mục hành động chính', defaultValue: '1. Phòng Kinh doanh hoàn thiện báo giá trước ngày 26/11/2026.\n2. Phòng Kế toán đối chiếu công nợ tháng 11.\n3. Phòng Hành chính chuẩn bị hồ sơ nghiệm thu đúng thể thức.' },
    ],
    bodyTemplate: `Thời gian và địa điểm: {{timePlace}}.
Chủ tọa: {{chair}}.
Thư ký: {{secretary}}.
Thành phần tham dự: {{attendees}}.

I. NỘI DUNG THẢO LUẬN
1. Các bộ phận báo cáo tiến độ thực hiện mục tiêu tháng 11 năm 2026 và nêu các vướng mắc cần phối hợp xử lý.
2. Thống nhất quy trình số hóa văn bản hành chính theo chuẩn Nghị định 30/2020/NĐ-CP trên hệ thống Office THNS52.

II. KẾT LUẬN VÀ PHÂN CÔNG THỰC HIỆN
{{decisions}}

Cuộc họp kết thúc vào lúc 10 giờ 30 phút cùng ngày. Biên bản đã được đọc lại cho toàn thể thành viên tham dự cùng nghe và thống nhất thông qua.`,
  },
  {
    id: 'leave-request',
    name: 'Đơn nghỉ phép',
    category: 'Nhân sự',
    summary: 'Mẫu đơn xin nghỉ phép năm hoặc nghỉ việc riêng chuẩn hành chính.',
    defaultParentOrg: '',
    defaultTitle: 'ĐƠN XIN NGHỈ PHÉP',
    defaultAbstract: 'Về việc xin nghỉ phép năm theo chế độ quy định',
    defaultDocNumber: '05/ĐNP-NS',
    defaultSignerAuthority: '',
    defaultSignerTitle: 'NGƯỜI LÀM ĐƠN',
    defaultSignerName: 'Nguyễn Minh Quân',
    defaultRecipients: '- Ban Giám đốc;\n- Phòng Hành chính Nhân sự;\n- Lưu: HSNS.',
    fields: [
      { key: 'recipient', label: 'Kính gửi', placeholder: 'Ban Giám đốc / Trưởng phòng', defaultValue: 'Ban Giám đốc và Phòng Hành chính Nhân sự' },
      { key: 'employeeName', label: 'Họ và tên', placeholder: 'Nguyễn Văn A', defaultValue: 'Nguyễn Minh Quân' },
      { key: 'position', label: 'Chức vụ / Bộ phận', placeholder: 'Chuyên viên Kinh doanh', defaultValue: 'Chuyên viên Kế hoạch - Phòng Kinh doanh' },
      { key: 'fromDate', label: 'Nghỉ từ ngày', placeholder: '25/11/2026', defaultValue: '25/11/2026' },
      { key: 'toDate', label: 'Đến hết ngày', placeholder: '26/11/2026', defaultValue: '26/11/2026' },
      { key: 'totalDays', label: 'Tổng số ngày nghỉ', placeholder: '02 ngày', defaultValue: '02 ngày' },
      { key: 'reason', label: 'Lý do nghỉ', placeholder: 'Giải quyết việc gia đình', defaultValue: 'Giải quyết việc gia đình (nghỉ phép năm theo chế độ)' },
      { key: 'handoverTo', label: 'Người nhận bàn giao', placeholder: 'Trần Thị B', defaultValue: 'Trần Thu Hà - SĐT: 0912 345 678' },
    ],
    bodyTemplate: `Kính gửi: {{recipient}}.

Tôi tên là: {{employeeName}}.
Chức vụ, bộ phận công tác: {{position}}.

Nay tôi làm đơn này kính đề nghị Ban Giám đốc và Trưởng bộ phận cho phép tôi được nghỉ phép từ ngày {{fromDate}} đến hết ngày {{toDate}} (tổng cộng: {{totalDays}}).

Lý do nghỉ phép: {{reason}}.

Trong thời gian nghỉ phép, toàn bộ công việc đang phụ trách đã được tôi sắp xếp và bàn giao lại cho anh/chị: {{handoverTo}}. Tôi cam kết đảm bảo tiến độ công việc và quay trở lại làm việc đúng thời hạn quy định.

Kính mong nhận được sự xem xét và phê duyệt của Quý Ban lãnh đạo.`,
  },
  {
    id: 'service-contract',
    name: 'Hợp đồng dịch vụ',
    category: 'Pháp lý',
    summary: 'Khung hợp đồng cung cấp dịch vụ cơ bản giữa Bên A và Bên B.',
    defaultParentOrg: '',
    defaultTitle: 'HỢP ĐỒNG CUNG CẤP DỊCH VỤ',
    defaultAbstract: 'Về việc bảo trì thiết bị văn phòng và hỗ trợ kỹ thuật',
    defaultDocNumber: '08/2026/HĐDV-THNS52',
    defaultSignerAuthority: 'ĐẠI DIỆN BÊN A',
    defaultSignerTitle: 'GIÁM ĐỐC',
    defaultSignerName: 'Nguyễn Hoàng Minh',
    defaultRecipients: '- Bên B (01 bản);\n- Phòng Kế toán;\n- Lưu: VT, Pháp chế.',
    fields: [
      { key: 'partyA', label: 'Bên A (Bên thuê)', placeholder: 'Công ty TNHH THNS52', defaultValue: 'CÔNG TY TNHH DỊCH VỤ VĂN PHÒNG THNS52' },
      { key: 'partyB', label: 'Bên B (Bên cung cấp)', placeholder: 'Công ty / Cá nhân B', defaultValue: 'CÔNG TY CỔ PHẦN GIẢI PHÁP SỐ AN PHÁT' },
      { key: 'scope', label: 'Nội dung dịch vụ', placeholder: 'Thiết kế, bảo trì, tư vấn...', defaultValue: 'Cung cấp dịch vụ bảo trì thiết bị văn phòng và hỗ trợ kỹ thuật định kỳ Quý IV/2026' },
      { key: 'value', label: 'Giá trị hợp đồng', placeholder: '15.000.000 VNĐ', defaultValue: '15.000.000 đồng (Bằng chữ: Mười lăm triệu đồng chẵn)' },
      { key: 'duration', label: 'Thời hạn thực hiện', placeholder: '30 ngày', defaultValue: 'Từ ngày 22/11/2026 đến hết ngày 31/12/2026' },
    ],
    bodyTemplate: `Hôm nay, hai bên chúng tôi gồm có:
BÊN A (BÊN SỬ DỤNG DỊCH VỤ): {{partyA}}.
BÊN B (BÊN CUNG CẤP DỊCH VỤ): {{partyB}}.

Sau khi bàn bạc, hai bên thống nhất ký kết hợp đồng với các điều khoản sau:

Điều 1. Nội dung và phạm vi dịch vụ
Bên B nhận thực hiện cho Bên A hạng mục: {{scope}}.

Điều 2. Giá trị hợp đồng và phương thức thanh toán
Tổng giá trị hợp đồng là: {{value}}.
Thanh toán chuyển khoản trong vòng 05 ngày làm việc kể từ khi hai bên ký biên bản nghiệm thu và Bên B xuất hóa đơn hợp lệ.

Điều 3. Thời hạn thực hiện
Thời gian triển khai: {{duration}}.

Điều 4. Điều khoản thi hành
Hai bên cam kết thực hiện đúng các điều khoản đã thỏa thuận. Hợp đồng được lập thành 02 (hai) bản có giá trị pháp lý như nhau, mỗi bên giữ 01 bản.`,
  },
  {
    id: 'payment-proposal',
    name: 'Đề nghị thanh toán',
    category: 'Tài chính',
    summary: 'Mẫu đề xuất thanh toán chi phí, mua sắm thiết bị hoặc tạm ứng.',
    defaultParentOrg: '',
    defaultTitle: 'GIẤY ĐỀ NGHỊ THANH TOÁN',
    defaultAbstract: 'Về việc thanh toán chi phí văn phòng phẩm tháng 11 năm 2026',
    defaultDocNumber: '19/ĐNTT-HC',
    defaultSignerAuthority: '',
    defaultSignerTitle: 'NGƯỜI ĐỀ NGHỊ',
    defaultSignerName: 'Đỗ Hoàng Phúc',
    defaultRecipients: '- Ban Giám đốc;\n- Phòng Kế toán Tài chính;\n- Lưu: HC.',
    fields: [
      { key: 'requester', label: 'Người đề nghị', placeholder: 'Nguyễn Văn A', defaultValue: 'Đỗ Hoàng Phúc' },
      { key: 'department', label: 'Bộ phận', placeholder: 'Phòng Hành chính', defaultValue: 'Phòng Hành chính - Quản trị' },
      { key: 'purpose', label: 'Nội dung thanh toán', placeholder: 'Mua văn phòng phẩm tháng 11', defaultValue: 'Thanh toán mua giấy in A4, mực in và văn phòng phẩm tháng 11/2026' },
      { key: 'amount', label: 'Số tiền đề nghị', placeholder: '3.450.000 VNĐ', defaultValue: '3.450.000 đồng (Bằng chữ: Ba triệu bốn trăm năm mươi nghìn đồng chẵn)' },
      { key: 'bankInfo', label: 'Hình thức / Tài khoản nhận', placeholder: 'Tiền mặt hoặc STK', defaultValue: 'Chuyển khoản - Vietcombank - 0011004567890 - Đỗ Hoàng Phúc' },
    ],
    bodyTemplate: `Kính gửi: Ban Giám đốc và Phòng Kế toán Tài chính.

Họ và tên người đề nghị: {{requester}}.
Bộ phận công tác: {{department}}.

Nội dung đề nghị thanh toán: {{purpose}}.
Tổng số tiền đề nghị: {{amount}}.
Hình thức nhận tiền: {{bankInfo}}.
Chứng từ đính kèm: Hóa đơn bán hàng, bảng kê chi tiết và phiếu giao nhận hàng hóa.

Kính đề nghị Ban Giám đốc và Phòng Kế toán xem xét phê duyệt thanh toán theo quy định.`,
  },
];

export function renderTemplateText(
  templateBody: string,
  values: Record<string, string>
): string {
  return templateBody.replace(/\{\{(\w+)\}\}/g, (_match, key: string) => {
    const val = values[key];
    return val !== undefined && val.trim().length > 0 ? val : `[${key}]`;
  });
}

export interface ParsedListTable {
  headers: string[];
  rows: string[][];
}

/**
 * Parses imported text (.txt, .csv, TSV, semicolon-separated, or bullet/numbered lists)
 * into a clean structured table ready for editing and Excel/Word/CSV export.
 */
export function parseListFromText(rawText: string): ParsedListTable {
  const lines = rawText
    .replace(/\r\n/g, '\n')
    .split('\n')
    .map((line) => line.trim())
    .filter((line) => line.length > 0);

  if (lines.length === 0) {
    return { headers: ['STT', 'Nội dung', 'Ghi chú'], rows: [] };
  }

  const candidates = ['\t', '|', ';', ','] as const;
  let chosenDelimiter: string | null = null;
  let bestScore = 0;

  for (const delim of candidates) {
    const counts = lines.map((l) => l.split(delim).length - 1);
    const matchingLines = counts.filter((c) => c > 0).length;
    if (matchingLines >= Math.max(1, Math.ceil(lines.length * 0.6))) {
      const avgCols = counts.reduce((a, b) => a + b, 0) / lines.length;
      const score = matchingLines * 10 + avgCols;
      if (score > bestScore) {
        bestScore = score;
        chosenDelimiter = delim;
      }
    }
  }

  if (chosenDelimiter) {
    const splitRows = lines.map((line) =>
      line
        .split(chosenDelimiter!)
        .map((cell) => cell.trim().replace(/^"(.*)"$/, '$1'))
    );
    const maxCols = Math.max(...splitRows.map((r) => r.length));
    const normalized = splitRows.map((r) => {
      const padded = [...r];
      while (padded.length < maxCols) padded.push('');
      return padded;
    });

    if (normalized.length >= 2) {
      return {
        headers: normalized[0].map((h, i) => h || `Cột ${i + 1}`),
        rows: normalized.slice(1),
      };
    }

    return {
      headers: Array.from({ length: maxCols }, (_, i) => `Cột ${i + 1}`),
      rows: normalized,
    };
  }

  const rows = lines.map((line, index) => {
    const stripped = line.replace(/^(?:\d+[.)]\s*|[-*•+]\s*)/, '').trim();
    const colonSplit = stripped.split(/\s*:\s*/);
    if (colonSplit.length >= 2 && colonSplit[0].length <= 42) {
      return [String(index + 1), colonSplit[0], colonSplit.slice(1).join(': ')];
    }
    return [String(index + 1), stripped, ''];
  });

  return {
    headers: ['STT', 'Hạng mục / Nội dung', 'Chi tiết / Ghi chú'],
    rows,
  };
}
