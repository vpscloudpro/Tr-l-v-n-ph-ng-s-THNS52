import React, { useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  Download,
  FileEdit,
  FileSpreadsheet,
  FileText,
  FileUp,
  FolderOpen,
  Minus,
  Plus,
  Printer,
  Save,
  Table2,
  Trash2,
  X,
} from 'lucide-react';
import type { DocumentTemplateId, SavedDocumentDraft } from '../../types/office';
import {
  DOCUMENT_TEMPLATES,
  parseListFromText,
  renderTemplateText,
} from '../../lib/office/documentTemplates';
import {
  ND30_SPEC,
  formatNd30LocationDate,
  parseAdminBodyLine,
  validateNd30Document,
  type Nd30DocumentPayload,
} from '../../lib/office/nd30Format';
import {
  exportAdminDocumentToDocx,
  renderVietnameseTextDocumentToPdf,
  triggerBlobDownload,
  triggerBytesDownload,
} from '../../lib/office/officeExports';
import {
  importOfficeFileFromBytes,
  syncSheetLegacyArrays,
  type ImportedDocxDocument,
  type ImportedSpreadsheetSheet,
} from '../../lib/office/officeImporters';
import {
  richDocumentToPlainText,
  type RichWordDocument,
} from '../../lib/office/richDocModel';
import { A4_PAPER_PX, mmToCssPx } from '../../lib/office/paperPreview';
import { PaperPreviewViewport } from '../../components/office/PaperPreviewViewport';
import { RichWordEditor } from '../../components/office/RichWordEditor';
import { SpreadsheetEditor } from '../../components/office/SpreadsheetEditor';

interface DocumentsScreenProps {
  savedDrafts: SavedDocumentDraft[];
  onSaveDraft: (draft: SavedDocumentDraft) => void;
  onDeleteDraft: (id: string) => void;
  onPrintHtml: (htmlContent: string) => void;
}

const ACCEPT_ALL_OFFICE_FILES =
  '.docx,.doc,.docm,.dotx,.odt,.rtf,.xlsx,.xlsm,.xls,.xlsb,.ods,.csv,.tsv,.txt,.md,.html,.htm,' +
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document,' +
  'application/msword,' +
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,' +
  'application/vnd.ms-excel,text/csv,text/plain';

const SAMPLE_LIST_TEXT = `Họ và tên,Phòng ban,Chức vụ,Số điện thoại,Ghi chú
Nguyễn Minh Quân,Kinh doanh,Trưởng nhóm,0901 234 567,Phụ trách khu vực miền Nam
Trần Thị Thu Hà,Kế toán,Kế toán tổng hợp,0912 345 678,Quản lý chứng từ thu chi
Lê Hoàng Nam,Hành chính,Chuyên viên,0983 456 789,Phụ trách văn thư lưu trữ
Phạm Lan Anh,Nhân sự,Chuyên viên,0934 567 890,Theo dõi chấm công tháng 11`;

const DEFAULT_RICH_WORD_DOC: RichWordDocument = {
  fileName: 'Tai_lieu_moi.docx',
  sourceFormat: 'docx',
  title: 'Tài liệu Word mới',
  defaultFontFamily: 'Times New Roman',
  defaultFontSizePt: 14,
  marginsMm: { top: 20, right: 20, bottom: 20, left: 25 },
  detectedFonts: ['Times New Roman'],
  detectedSizePt: 14,
  isNd30Like: false,
  blocks: [
    {
      type: 'paragraph',
      id: 'init-1',
      align: 'center',
      runs: [
        {
          text: 'TÀI LIỆU VĂN PHÒNG',
          bold: true,
          fontFamily: 'Times New Roman',
          fontSizePt: 16,
        },
      ],
    },
    {
      type: 'paragraph',
      id: 'init-2',
      align: 'justify',
      runs: [
        {
          text: 'Nhấn "Mở file (.docx / .xlsx)" ở trên để nhập tệp Word, Excel có sẵn từ thiết bị và chỉnh sửa trực tiếp giữ nguyên định dạng gốc, hoặc gõ nội dung ngay tại trang A4 này.',
          fontFamily: 'Times New Roman',
          fontSizePt: 14,
        },
      ],
    },
  ],
};

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function computeNextArticleNumber(body: string): number {
  let maxNum = 0;
  const regex = /(?:^|\n)\s*Điều\s+(\d+)/gi;
  let match: RegExpExecArray | null = regex.exec(body);
  while (match) {
    const n = parseInt(match[1], 10);
    if (!Number.isNaN(n) && n > maxNum) maxNum = n;
    match = regex.exec(body);
  }
  return maxNum + 1;
}

const ROMAN_NUMERALS = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X'];

function computeNextRomanHeading(body: string): string {
  let maxIdx = -1;
  const regex = /(?:^|\n)\s*(X|IX|VIII|VII|VI|V|IV|III|II|I)\.\s+/g;
  let match: RegExpExecArray | null = regex.exec(body);
  while (match) {
    const idx = ROMAN_NUMERALS.indexOf(match[1]);
    if (idx > maxIdx) maxIdx = idx;
    match = regex.exec(body);
  }
  return ROMAN_NUMERALS[Math.min(maxIdx + 1, ROMAN_NUMERALS.length - 1)];
}

interface ImportedDocMeta {
  fileName: string;
  detectedFonts: string[];
  detectedSizePt: number | null;
  tables: ImportedSpreadsheetSheet[];
}

export const DocumentsScreen: React.FC<DocumentsScreenProps> = ({
  savedDrafts,
  onSaveDraft,
  onDeleteDraft,
  onPrintHtml,
}) => {
  const [mode, setMode] = useState<'word-editor' | 'templates' | 'list-builder'>('templates');
  const [mobilePane, setMobilePane] = useState<'edit' | 'preview'>('edit');
  const [statusMessage, setStatusMessage] = useState<string | null>(null);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  // Direct Rich Word Editor state (.docx / .doc / .odt / .rtf / .html / .txt)
  const [richWordDoc, setRichWordDoc] = useState<RichWordDocument>(DEFAULT_RICH_WORD_DOC);
  const [richWordRevision, setRichWordRevision] = useState<number>(1);
  const [richWordTables, setRichWordTables] = useState<ImportedSpreadsheetSheet[]>([]);
  const [lastImportedDocx, setLastImportedDocx] = useState<ImportedDocxDocument | null>(null);

  // Template builder state (Nghị định 30/2020/NĐ-CP)
  const initialTemplate = DOCUMENT_TEMPLATES[0];
  const [activeDraftId, setActiveDraftId] = useState<string>(() => `doc-${Date.now()}`);
  const [templateId, setTemplateId] = useState<DocumentTemplateId>(initialTemplate.id);
  const currentTemplate =
    DOCUMENT_TEMPLATES.find((t) => t.id === templateId) ?? DOCUMENT_TEMPLATES[0];

  const [parentOrganization, setParentOrganization] = useState<string>(
    initialTemplate.defaultParentOrg
  );
  const [organization, setOrganization] = useState<string>('CÔNG TY TNHH VĂN PHÒNG THNS52');
  const [docNumber, setDocNumber] = useState<string>(initialTemplate.defaultDocNumber);
  const [locationDate, setLocationDate] = useState<string>(() =>
    formatNd30LocationDate('TP. Hồ Chí Minh', new Date())
  );
  const [docTitle, setDocTitle] = useState<string>(initialTemplate.defaultTitle);
  const [docAbstract, setDocAbstract] = useState<string>(initialTemplate.defaultAbstract);
  const [bodyFontSizePt, setBodyFontSizePt] = useState<13 | 14>(ND30_SPEC.sizesPt.bodyDefault);
  const [signerAuthority, setSignerAuthority] = useState<string>(
    initialTemplate.defaultSignerAuthority
  );
  const [signerTitle, setSignerTitle] = useState<string>(initialTemplate.defaultSignerTitle);
  const [signerName, setSignerName] = useState<string>(initialTemplate.defaultSignerName);
  const [recipients, setRecipients] = useState<string>(initialTemplate.defaultRecipients);
  const [fields, setFields] = useState<Record<string, string>>(() =>
    Object.fromEntries(initialTemplate.fields.map((f) => [f.key, f.defaultValue]))
  );
  const [customBodyOverride, setCustomBodyOverride] = useState<string | null>(null);

  const renderedBody = useMemo(
    () => customBodyOverride ?? renderTemplateText(currentTemplate.bodyTemplate, fields),
    [customBodyOverride, currentTemplate.bodyTemplate, fields]
  );

  const nd30Payload: Nd30DocumentPayload = useMemo(
    () => ({
      parentOrganization: parentOrganization.trim() || undefined,
      organization,
      docNumber,
      locationDate,
      title: docTitle,
      docAbstract: docAbstract.trim() || undefined,
      bodyText: renderedBody,
      signerAuthority: signerAuthority.trim() || undefined,
      signerTitle: signerTitle.trim() || undefined,
      signerName: signerName.trim() || undefined,
      recipients: recipients.trim() || undefined,
      bodyFontSizePt,
    }),
    [
      parentOrganization,
      organization,
      docNumber,
      locationDate,
      docTitle,
      docAbstract,
      renderedBody,
      signerAuthority,
      signerTitle,
      signerName,
      recipients,
      bodyFontSizePt,
    ]
  );

  const compliance = useMemo(() => validateNd30Document(nd30Payload), [nd30Payload]);

  const parsedBodyLines = useMemo(
    () => renderedBody.split('\n').map((line) => parseAdminBodyLine(line)),
    [renderedBody]
  );

  const recipientLines = useMemo(
    () =>
      recipients
        .split('\n')
        .map((line) => line.trim())
        .filter(Boolean),
    [recipients]
  );

  const [importedDocMeta, setImportedDocMeta] = useState<ImportedDocMeta | null>(null);

  // Multi-sheet Excel / Spreadsheet state
  const [listTitle, setListTitle] = useState<string>('Danh sách nhân sự văn phòng THNS52');
  const [importedSheetFileName, setImportedSheetFileName] = useState<string | null>(null);
  const [sheets, setSheets] = useState<ImportedSpreadsheetSheet[]>(() => {
    const parsed = parseListFromText(SAMPLE_LIST_TEXT);
    return [
      syncSheetLegacyArrays({
        id: 'sheet-1',
        name: 'Nhân sự',
        headers: parsed.headers,
        rows: parsed.rows,
      }),
    ];
  });
  const [activeSheetId, setActiveSheetId] = useState<string>('sheet-1');

  const unifiedImportInputRef = useRef<HTMLInputElement>(null);
  const appendDocInputRef = useRef<HTMLInputElement>(null);

  const handleSelectTemplate = (nextId: DocumentTemplateId) => {
    const def = DOCUMENT_TEMPLATES.find((t) => t.id === nextId);
    if (!def) return;
    setTemplateId(nextId);
    setActiveDraftId(`doc-${Date.now()}`);
    setImportedDocMeta(null);
    setParentOrganization(def.defaultParentOrg);
    setDocTitle(def.defaultTitle);
    setDocAbstract(def.defaultAbstract);
    setDocNumber(def.defaultDocNumber);
    setSignerAuthority(def.defaultSignerAuthority);
    setSignerTitle(def.defaultSignerTitle);
    setSignerName(def.defaultSignerName);
    setRecipients(def.defaultRecipients);
    setFields(Object.fromEntries(def.fields.map((f) => [f.key, f.defaultValue])));
    setCustomBodyOverride(null);
    setErrorMessage(null);
    setStatusMessage(`Đã nạp mẫu "${def.name}" theo thể thức NĐ 30/2020/NĐ-CP.`);
  };

  const handleFieldChange = (key: string, value: string) => {
    setFields((prev) => ({ ...prev, [key]: value }));
    setCustomBodyOverride(null);
  };

  const handleSaveCurrentDraft = () => {
    if (!docTitle.trim()) {
      setErrorMessage('Vui lòng nhập tên loại văn bản trước khi lưu.');
      return;
    }
    setErrorMessage(null);
    const draft: SavedDocumentDraft = {
      id: activeDraftId,
      title: docTitle.trim(),
      templateId,
      parentOrganization: parentOrganization.trim() || undefined,
      organization: organization.trim(),
      docNumber: docNumber.trim(),
      locationDate: locationDate.trim(),
      docAbstract: docAbstract.trim() || undefined,
      signerAuthority: signerAuthority.trim() || undefined,
      signerTitle: signerTitle.trim() || undefined,
      signerName: signerName.trim() || undefined,
      recipients: recipients.trim() || undefined,
      bodyFontSizePt,
      fields,
      bodyText: renderedBody,
      updatedAt: Date.now(),
    };
    onSaveDraft(draft);
    setStatusMessage(`Đã lưu "${draft.title}" vào bộ nhớ máy.`);
  };

  const handleLoadDraft = (draft: SavedDocumentDraft) => {
    setActiveDraftId(draft.id);
    setTemplateId(draft.templateId);
    setParentOrganization(draft.parentOrganization ?? '');
    setOrganization(draft.organization);
    setDocNumber(draft.docNumber);
    setLocationDate(draft.locationDate);
    setDocTitle(draft.title);
    setDocAbstract(draft.docAbstract ?? '');
    setSignerAuthority(draft.signerAuthority ?? '');
    setSignerTitle(draft.signerTitle ?? '');
    setSignerName(draft.signerName ?? '');
    setRecipients(draft.recipients ?? '');
    setBodyFontSizePt(draft.bodyFontSizePt === 13 ? 13 : 14);
    setFields(draft.fields);
    setCustomBodyOverride(draft.bodyText);
    setMode('templates');
    setStatusMessage(`Đã mở lại "${draft.title}".`);
  };

  const handleExportTemplateDocx = async () => {
    const blob = await exportAdminDocumentToDocx(nd30Payload);
    triggerBlobDownload(blob, `${docTitle.replace(/\s+/g, '_')}_ND30.docx`);
    setStatusMessage(`Đã xuất Word (.docx) chuẩn NĐ 30/2020 (Times New Roman ${bodyFontSizePt}pt).`);
  };

  const handleExportTemplatePdf = async () => {
    const bytes = await renderVietnameseTextDocumentToPdf(nd30Payload);
    triggerBytesDownload(bytes, `${docTitle.replace(/\s+/g, '_')}_ND30.pdf`, 'application/pdf');
    setStatusMessage(`Đã xuất PDF A4 chuẩn NĐ 30/2020 (Lề 30-20-20-20mm).`);
  };

  const handleExportTemplateTxt = () => {
    const fullText = [
      parentOrganization.trim() ? parentOrganization.trim().toUpperCase() : null,
      organization.trim().toUpperCase(),
      `Số: ${docNumber}`,
      'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM',
      'Độc lập - Tự do - Hạnh phúc',
      locationDate,
      '',
      docTitle.toUpperCase(),
      docAbstract.trim() || null,
      '',
      renderedBody,
      '',
      recipients.trim() ? `Nơi nhận:\n${recipients.trim()}` : null,
      [signerAuthority.trim(), signerTitle.trim(), signerName.trim()].filter(Boolean).join('\n') || null,
    ]
      .filter((part): part is string => part !== null)
      .join('\n');
    triggerBlobDownload(
      new Blob([fullText], { type: 'text/plain;charset=utf-8' }),
      `${docTitle.replace(/\s+/g, '_')}.txt`
    );
  };

  const handlePrintTemplate = () => {
    const bodyHtml = parsedBodyLines
      .map((parsed) => {
        if (parsed.role === 'empty') {
          return '<div style="height:6pt;"></div>';
        }
        if (parsed.role === 'divider') {
          const borderCss =
            parsed.dividerStyle === 'double'
              ? '3pt double #000000'
              : parsed.dividerStyle === 'dashed'
                ? '1.25pt dashed #000000'
                : '1.25pt solid #000000';
          return `<hr style="border:none;border-top:${borderCss};margin:8pt 0;" />`;
        }
        const isCanCu = /^Căn cứ\s+/i.test(parsed.raw);
        const isDecisionKeyword =
          /^(QUYẾT ĐỊNH|THÔNG BÁO|BIÊN BẢN|TỜ TRÌNH|ĐIỀU KHOẢN):?$/.test(parsed.raw) ||
          (parsed.raw.length <= 72 &&
            parsed.raw === parsed.raw.toUpperCase() &&
            /[A-ZÀ-Ỹ]/.test(parsed.raw) &&
            /GIÁM ĐỐC|HỘI ĐỒNG|CHỦ TỊCH|BAN LÃNH ĐẠO|TRƯỞNG PHÒNG/.test(parsed.raw));

        if (parsed.centered || isDecisionKeyword) {
          return `<p style="text-align:center;font-weight:700;margin:8pt 0 6pt;font-size:${bodyFontSizePt}pt;">${escapeHtml(parsed.raw)}</p>`;
        }
        if (parsed.role === 'article') {
          const match = parsed.raw.match(/^(Điều\s+\d+\.?)(.*)$/i);
          if (match) {
            return `<p style="text-align:justify;text-indent:1.27cm;margin:0 0 6pt;font-size:${bodyFontSizePt}pt;"><strong>${escapeHtml(match[1])}</strong>${escapeHtml(match[2])}</p>`;
          }
        }
        if (parsed.role === 'salutation' && parsed.leadBold) {
          return `<p style="text-align:center;margin:0 0 6pt;font-size:${bodyFontSizePt}pt;"><strong>${escapeHtml(parsed.leadBold)}</strong>${escapeHtml(parsed.restText ?? '')}</p>`;
        }
        if (parsed.role === 'roman-heading') {
          return `<p style="text-align:justify;text-indent:1.27cm;font-weight:700;margin:8pt 0 6pt;font-size:${bodyFontSizePt}pt;">${escapeHtml(parsed.raw)}</p>`;
        }
        return `<p style="text-align:justify;text-indent:${parsed.indent ? '1.27cm' : '0'};font-style:${isCanCu ? 'italic' : 'normal'};margin:0 0 6pt;font-size:${bodyFontSizePt}pt;">${escapeHtml(parsed.raw)}</p>`;
      })
      .join('');

    const recipientsHtml = recipientLines
      .map((line) => `<div style="font-size:11pt;line-height:1.25;">${escapeHtml(line)}</div>`)
      .join('');

    const html = `
      <style>
        @page { size: A4 portrait; margin: 20mm 20mm 20mm 30mm; }
      </style>
      <div style="width:210mm;min-height:297mm;padding:20mm 20mm 20mm 30mm;font-family:${ND30_SPEC.webFontStack};color:#000000;background:#ffffff;box-sizing:border-box;line-height:1.15;">
        <table style="width:100%;border-collapse:collapse;margin-bottom:14pt;">
          <tr>
            <td style="width:42%;vertical-align:top;text-align:center;padding:0;">
              ${parentOrganization.trim() ? `<div style="font-size:12pt;text-transform:uppercase;">${escapeHtml(parentOrganization.trim())}</div>` : ''}
              <div style="font-size:12pt;font-weight:700;text-transform:uppercase;">${escapeHtml(organization.trim())}</div>
              <div style="width:38%;border-bottom:1pt solid #000000;margin:3pt auto 6pt;"></div>
              <div style="font-size:13pt;">Số: ${escapeHtml(docNumber.trim())}</div>
            </td>
            <td style="width:58%;vertical-align:top;text-align:center;padding:0;">
              <div style="font-size:12pt;font-weight:700;text-transform:uppercase;">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</div>
              <div style="font-size:13pt;font-weight:700;margin-top:2pt;">Độc lập - Tự do - Hạnh phúc</div>
              <div style="width:54%;border-bottom:1pt solid #000000;margin:3pt auto 8pt;"></div>
              <div style="font-size:13pt;font-style:italic;">${escapeHtml(locationDate.trim())}</div>
            </td>
          </tr>
        </table>

        <div style="text-align:center;margin:14pt 0 10pt;">
          <div style="font-size:14pt;font-weight:700;text-transform:uppercase;">${escapeHtml(docTitle.trim())}</div>
          ${docAbstract.trim() ? `<div style="font-size:14pt;font-weight:700;margin-top:3pt;">${escapeHtml(docAbstract.trim())}</div>` : ''}
          <div style="width:32%;border-bottom:1pt solid #000000;margin:6pt auto 0;"></div>
        </div>

        <div style="margin-top:12pt;">${bodyHtml}</div>

        <table style="width:100%;border-collapse:collapse;margin-top:18pt;">
          <tr>
            <td style="width:50%;vertical-align:top;text-align:left;padding-right:8pt;">
              ${
                recipientLines.length > 0
                  ? `<div style="font-size:12pt;font-weight:700;font-style:italic;margin-bottom:3pt;">Nơi nhận:</div>${recipientsHtml}`
                  : ''
              }
            </td>
            <td style="width:50%;vertical-align:top;text-align:center;">
              ${signerAuthority.trim() ? `<div style="font-size:13pt;font-weight:700;text-transform:uppercase;">${escapeHtml(signerAuthority.trim())}</div>` : ''}
              ${signerTitle.trim() ? `<div style="font-size:13pt;font-weight:700;text-transform:uppercase;">${escapeHtml(signerTitle.trim())}</div>` : ''}
              <div style="font-size:11pt;font-style:italic;margin-top:3pt;">(Ký, ghi rõ họ tên và đóng dấu)</div>
              <div style="height:46pt;"></div>
              ${signerName.trim() ? `<div style="font-size:13pt;font-weight:700;">${escapeHtml(signerName.trim())}</div>` : ''}
            </td>
          </tr>
        </table>
      </div>
    `;
    onPrintHtml(html);
  };

  // Unified Office File Import (auto-detects format by magic bytes + ZIP structure + extension)
  const handleImportUnifiedFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setErrorMessage(null);
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const result = await importOfficeFileFromBytes(bytes, file.name);
      if (result.kind === 'document') {
        const doc = result.document;
        // Open directly in faithful WYSIWYG Word Editor preserving original formatting, tables, images & margins!
        setRichWordDoc(doc.richDoc);
        setRichWordRevision((r) => r + 1);
        setRichWordTables(doc.tables);
        setLastImportedDocx(doc);
        setMode('word-editor');

        // Also prepare NĐ 30 metadata in case the user switches to NĐ 30 form
        setImportedDocMeta({
          fileName: doc.fileName,
          detectedFonts: doc.detectedFonts,
          detectedSizePt: doc.detectedSizePt,
          tables: doc.tables,
        });
        if (doc.richDoc.isNd30Like) {
          setParentOrganization(doc.parentOrganization);
          if (doc.organization) setOrganization(doc.organization);
          if (doc.docNumber) setDocNumber(doc.docNumber);
          if (doc.locationDate) setLocationDate(doc.locationDate);
          setDocTitle(doc.title);
          setDocAbstract(doc.docAbstract);
          setCustomBodyOverride(doc.bodyText);
          setSignerAuthority(doc.signerAuthority);
          setSignerTitle(doc.signerTitle);
          setSignerName(doc.signerName);
          setRecipients(doc.recipients);
          setBodyFontSizePt(doc.bodyFontSizePt);
        }

        const fontLabel = doc.detectedFonts[0]
          ? ` · ${doc.detectedFonts[0]}${doc.detectedSizePt ? ` ${doc.detectedSizePt}pt` : ''}`
          : '';
        const tableLabel =
          doc.tables.length > 0 ? ` · ${doc.tables.length} bảng biểu` : '';
        setStatusMessage(
          `Đã mở "${doc.fileName}" (${doc.richDoc.sourceFormat.toUpperCase()}${fontLabel}${tableLabel}) giữ nguyên định dạng gốc. Nhấn trực tiếp vào trang A4 để sửa hoặc bổ sung nội dung.`
        );
      } else {
        const wb = result.workbook;
        setMode('list-builder');
        setListTitle(wb.title);
        setImportedSheetFileName(wb.fileName);
        setSheets(wb.sheets);
        setActiveSheetId(wb.sheets[0].id);
        const totalRows = wb.sheets.reduce(
          (sum, s) => sum + (s.grid ? s.grid.length : s.rows.length + 1),
          0
        );
        setStatusMessage(
          `Đã mở bảng tính "${wb.fileName}" (${wb.sourceFormat.toUpperCase()} · ${wb.sheets.length} sheet · ${totalRows} dòng). Bạn có thể sửa từng ô, sửa công thức hoặc ghép thêm dữ liệu.`
        );
      }
    } catch (err) {
      setErrorMessage(
        err instanceof Error
          ? err.message
          : 'Không thể đọc tệp văn phòng. Vui lòng kiểm tra lại tệp.'
      );
    }
  };

  // Transfer edited Rich Word doc into NĐ 30 form builder
  const handleConvertRichDocToNd30 = (currentRich: RichWordDocument) => {
    const plain = richDocumentToPlainText(currentRich);
    if (lastImportedDocx?.richDoc.isNd30Like && lastImportedDocx.fileName === currentRich.fileName) {
      setParentOrganization(lastImportedDocx.parentOrganization);
      if (lastImportedDocx.organization) setOrganization(lastImportedDocx.organization);
      if (lastImportedDocx.docNumber) setDocNumber(lastImportedDocx.docNumber);
      if (lastImportedDocx.locationDate) setLocationDate(lastImportedDocx.locationDate);
      setDocTitle(lastImportedDocx.title);
      setDocAbstract(lastImportedDocx.docAbstract);
      setCustomBodyOverride(lastImportedDocx.bodyText || plain);
      setSignerAuthority(lastImportedDocx.signerAuthority);
      setSignerTitle(lastImportedDocx.signerTitle);
      setSignerName(lastImportedDocx.signerName);
      setRecipients(lastImportedDocx.recipients);
      setBodyFontSizePt(lastImportedDocx.bodyFontSizePt);
    } else {
      setDocTitle(currentRich.title.toUpperCase() || 'VĂN BẢN');
      setDocAbstract('');
      setCustomBodyOverride(plain);
      setBodyFontSizePt(currentRich.defaultFontSizePt === 13 ? 13 : 14);
    }
    setMode('templates');
    setMobilePane('edit');
    setStatusMessage('Đã chuyển nội dung sang khung hành chính Nghị định 30/2020/NĐ-CP.');
  };

  const handleOpenTablesInExcel = (tables: ImportedSpreadsheetSheet[], title: string) => {
    if (tables.length === 0) return;
    setSheets(tables);
    setActiveSheetId(tables[0].id);
    setListTitle(title || 'Bảng trích xuất từ Word');
    setImportedSheetFileName(`${title || 'Word'}.docx`);
    setMode('list-builder');
    setStatusMessage(`Đã mở ${tables.length} bảng biểu từ Word trong trình sửa Excel.`);
  };

  // Document Quick-Append helpers (NĐ 30 mode)
  const handleAppendArticle = () => {
    const nextNum = computeNextArticleNumber(renderedBody);
    const trimmed = renderedBody.trimEnd();
    const addition = `Điều ${nextNum}. [Nhập nội dung điều khoản bổ sung]`;
    setCustomBodyOverride(trimmed ? `${trimmed}\n${addition}` : addition);
    setStatusMessage(`Đã bổ sung Điều ${nextNum} vào cuối nội dung văn bản.`);
  };

  const handleAppendCanCu = () => {
    const trimmed = renderedBody.trim();
    const addition = 'Căn cứ [tên văn bản, quy định liên quan];';
    setCustomBodyOverride(trimmed ? `${addition}\n${trimmed}` : addition);
    setStatusMessage('Đã bổ sung dòng "Căn cứ" vào đầu nội dung.');
  };

  const handleAppendRomanSection = () => {
    const nextRoman = computeNextRomanHeading(renderedBody);
    const trimmed = renderedBody.trimEnd();
    const addition = `${nextRoman}. [TIÊU ĐỀ MỤC BỔ SUNG]\n[Nhập nội dung chi tiết cho mục ${nextRoman}]`;
    setCustomBodyOverride(trimmed ? `${trimmed}\n\n${addition}` : addition);
    setStatusMessage(`Đã bổ sung mục ${nextRoman} vào cuối văn bản.`);
  };

  const handleAppendDivider = (style: 'solid' | 'double' | 'dashed' = 'solid') => {
    const token = style === 'double' ? '===' : style === 'dashed' ? '- - -' : '---';
    const trimmed = renderedBody.trimEnd();
    setCustomBodyOverride(trimmed ? `${trimmed}\n${token}\n` : `${token}\n`);
    setStatusMessage(
      style === 'double'
        ? 'Đã chèn đường kẻ nét đôi vào nội dung văn bản.'
        : style === 'dashed'
          ? 'Đã chèn đường kẻ nét đứt vào nội dung văn bản.'
          : 'Đã chèn đường kẻ ngang vào nội dung văn bản.'
    );
  };

  const handleAppendFromDocFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setErrorMessage(null);
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const result = await importOfficeFileFromBytes(bytes, file.name);
      const snippet =
        result.kind === 'document'
          ? result.document.bodyText.trim()
          : result.workbook.sheets
              .map((s) =>
                (s.grid
                  ? s.grid.map((r) => r.map((c) => c.value).join(' | '))
                  : [s.headers.join(' | '), ...s.rows.map((r) => r.join(' | '))]
                ).join('\n')
              )
              .join('\n\n')
              .trim();
      if (!snippet) {
        setErrorMessage(`Tệp "${file.name}" không có nội dung để chèn.`);
        return;
      }
      const trimmed = renderedBody.trimEnd();
      setCustomBodyOverride(trimmed ? `${trimmed}\n\n${snippet}` : snippet);
      setStatusMessage(`Đã chèn bổ sung nội dung từ "${file.name}" vào văn bản hiện tại.`);
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Không thể đọc tệp để chèn nội dung.'
      );
    }
  };

  const handleOpenDocxTablesInExcel = () => {
    if (!importedDocMeta || importedDocMeta.tables.length === 0) return;
    handleOpenTablesInExcel(
      importedDocMeta.tables,
      docTitle || importedDocMeta.fileName.replace(/\.[^.]+$/, '')
    );
  };

  return (
    <div className="mx-auto max-w-7xl space-y-2.5 px-2.5 py-2.5 sm:space-y-4 sm:px-5 sm:py-4 lg:space-y-5 lg:px-8 lg:py-5">
      {/* Compact Header, Unified File Import & 3-Mode Switcher */}
      <div className="flex flex-col gap-2 lg:flex-row lg:items-center lg:justify-between lg:gap-3">
        <div className="hidden lg:block">
          <h1 className="text-xl font-bold tracking-tight text-[#152B30] dark:text-[#EBF7F5]">
            Tài Liệu, Word & Excel
          </h1>
          <p className="mt-0.5 text-xs text-[#526C72] dark:text-[#93B0B5]">
            Mở & sửa trực tiếp .docx, .doc, .xlsx, .xls, .csv giữ định dạng gốc · Mẫu NĐ 30/2020
          </p>
        </div>

        <div className="flex flex-col gap-1.5 sm:flex-row sm:items-center sm:gap-2">
          <button
            type="button"
            onClick={() => unifiedImportInputRef.current?.click()}
            data-testid="unified-office-import-btn"
            className="inline-flex min-h-[34px] items-center justify-center gap-1.5 rounded-lg border border-[#009E8F] bg-[#EBF5F3] px-3 text-xs font-semibold text-[#007A6E] transition-colors hover:bg-[#DCEFED] whitespace-nowrap sm:min-h-[38px] sm:rounded-xl dark:border-[#22D7BE]/60 dark:bg-[#172D32] dark:text-[#22D7BE] dark:hover:bg-[#1E3A40]"
          >
            <FolderOpen className="h-3.5 w-3.5 shrink-0 sm:h-4 sm:w-4" aria-hidden="true" />
            <span>Mở file (.docx / .xlsx)</span>
          </button>
          <input
            ref={unifiedImportInputRef}
            type="file"
            accept={ACCEPT_ALL_OFFICE_FILES}
            onChange={handleImportUnifiedFile}
            className="sr-only"
            data-testid="unified-office-import-input"
            aria-label="Nhập tệp Word, Excel, CSV hoặc văn bản để chỉnh sửa trực tiếp"
          />

          <div
            role="tablist"
            aria-label="Chế độ soạn tài liệu"
            className="grid grid-cols-3 gap-0.5 rounded-lg border border-[#DCE7E6] bg-white p-0.5 sm:inline-flex sm:gap-1 sm:rounded-xl sm:p-1 dark:border-[#1E353A] dark:bg-[#101F23]"
          >
            <button
              type="button"
              role="tab"
              aria-selected={mode === 'word-editor'}
              onClick={() => {
                setMode('word-editor');
                setStatusMessage(null);
              }}
              data-testid="tab-word-editor"
              className={`inline-flex min-h-[32px] items-center justify-center gap-1 rounded-md px-2 text-xs font-semibold transition-colors whitespace-nowrap sm:min-h-[36px] sm:gap-1.5 sm:rounded-lg sm:px-3 ${
                mode === 'word-editor'
                  ? 'bg-[#009E8F] text-white'
                  : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
              }`}
            >
              <FileEdit className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
              <span>Sửa Word</span>
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={mode === 'templates'}
              onClick={() => {
                setMode('templates');
                setStatusMessage(null);
              }}
              data-testid="tab-nd30-templates"
              className={`inline-flex min-h-[32px] items-center justify-center gap-1 rounded-md px-2 text-xs font-semibold transition-colors whitespace-nowrap sm:min-h-[36px] sm:gap-1.5 sm:rounded-lg sm:px-3 ${
                mode === 'templates'
                  ? 'bg-[#009E8F] text-white'
                  : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
              }`}
            >
              <FileText className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
              <span>Mẫu NĐ 30</span>
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={mode === 'list-builder'}
              onClick={() => {
                setMode('list-builder');
                setStatusMessage(null);
              }}
              data-testid="tab-excel-editor"
              className={`inline-flex min-h-[32px] items-center justify-center gap-1 rounded-md px-2 text-xs font-semibold transition-colors whitespace-nowrap sm:min-h-[36px] sm:gap-1.5 sm:rounded-lg sm:px-3 ${
                mode === 'list-builder'
                  ? 'bg-[#009E8F] text-white'
                  : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
              }`}
            >
              <FileSpreadsheet className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
              <span>Excel</span>
            </button>
          </div>
        </div>
      </div>

      {errorMessage && (
        <div
          role="alert"
          className="rounded-lg border border-[#DC3545]/40 bg-[#DC3545]/10 px-3 py-2 text-xs font-medium text-[#DC3545] sm:rounded-xl sm:px-3.5"
        >
          {errorMessage}
        </div>
      )}
      {statusMessage && !errorMessage && (
        <div
          role="status"
          className="rounded-lg border border-[#009E8F]/30 bg-[#EBF5F3] px-3 py-1.5 text-xs text-[#152B30] sm:rounded-xl sm:px-3.5 sm:py-2 dark:border-[#22D7BE]/30 dark:bg-[#14292E] dark:text-[#EBF7F5]"
        >
          {statusMessage}
        </div>
      )}

      {/* MODE 0: DIRECT WYSIWYG WORD EDITOR (.docx / .doc / .odt / .rtf / .html / .txt) */}
      {mode === 'word-editor' && (
        <RichWordEditor
          doc={richWordDoc}
          docRevision={richWordRevision}
          extractedTables={richWordTables}
          onPrintHtml={onPrintHtml}
          onStatus={setStatusMessage}
          onError={setErrorMessage}
          onConvertToNd30={handleConvertRichDocToNd30}
          onOpenTablesInExcel={handleOpenTablesInExcel}
        />
      )}

      {/* MODE 1: ADMIN DOCUMENT TEMPLATES (NGHỊ ĐỊNH 30/2020/NĐ-CP) */}
      {mode === 'templates' && (
        <div className="space-y-2.5 sm:space-y-4">
          {/* Template Selector Strip (Horizontal scroll on mobile, 6-col grid on desktop) */}
          <div className="flex gap-1.5 overflow-x-auto pb-0.5 lg:grid lg:grid-cols-6 lg:gap-2 lg:overflow-visible lg:pb-0">
            {DOCUMENT_TEMPLATES.map((tpl) => {
              const active = tpl.id === templateId;
              return (
                <button
                  key={tpl.id}
                  type="button"
                  onClick={() => handleSelectTemplate(tpl.id)}
                  className={`flex min-w-[122px] shrink-0 flex-col justify-between rounded-lg border p-2 text-left transition-colors sm:rounded-xl sm:p-2.5 lg:min-w-0 ${
                    active
                      ? 'border-[#009E8F] bg-[#EBF5F3] dark:border-[#22D7BE] dark:bg-[#172D32]'
                      : 'border-[#DCE7E6] bg-white hover:border-[#009E8F]/60 dark:border-[#1E353A] dark:bg-[#101F23]'
                  }`}
                >
                  <span className="text-[10px] font-medium text-[#526C72] sm:text-[11px] dark:text-[#86A5AB]">
                    {tpl.category}
                  </span>
                  <span className="mt-0.5 text-xs font-bold leading-snug text-[#152B30] dark:text-[#EBF7F5]">
                    {tpl.name}
                  </span>
                </button>
              );
            })}
          </div>

          {/* Mobile View Toggle: Edit Form vs Live A4 Preview */}
          <div className="grid grid-cols-2 gap-0.5 rounded-lg border border-[#DCE7E6] bg-white p-0.5 xl:hidden dark:border-[#1E353A] dark:bg-[#101F23]">
            <button
              type="button"
              onClick={() => setMobilePane('edit')}
              className={`min-h-[32px] rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                mobilePane === 'edit'
                  ? 'bg-[#009E8F] text-white'
                  : 'text-[#526C72] dark:text-[#93B0B5]'
              }`}
            >
              Nhập liệu
            </button>
            <button
              type="button"
              onClick={() => setMobilePane('preview')}
              className={`min-h-[32px] rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
                mobilePane === 'preview'
                  ? 'bg-[#009E8F] text-white'
                  : 'text-[#526C72] dark:text-[#93B0B5]'
              }`}
            >
              Xem trước & Xuất
            </button>
          </div>

          {/* Two-column Editor + Live A4 Preview */}
          <div className="grid grid-cols-1 gap-3.5 xl:grid-cols-[420px_minmax(0,1fr)] xl:gap-5">
            {/* Left Form */}
            <section
              className={`${
                mobilePane === 'edit' ? 'block' : 'hidden xl:block'
              } min-w-0 space-y-3 rounded-xl border border-[#DCE7E6] bg-white p-3 sm:rounded-2xl sm:space-y-3.5 sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]`}
            >
              {/* Imported .docx info strip */}
              {importedDocMeta && (
                <div
                  data-testid="imported-docx-banner"
                  className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-[#009E8F]/35 bg-[#EBF5F3] px-3 py-2 text-xs dark:border-[#22D7BE]/35 dark:bg-[#14292E]"
                >
                  <div className="min-w-0 flex-1">
                    <span className="font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                      Đang sửa: {importedDocMeta.fileName}
                    </span>
                    {(importedDocMeta.detectedFonts.length > 0 ||
                      importedDocMeta.detectedSizePt) && (
                      <span className="ml-1.5 font-mono-num text-[#526C72] dark:text-[#93B0B5]">
                        · {importedDocMeta.detectedFonts[0] ?? 'Word'}
                        {importedDocMeta.detectedSizePt
                          ? ` ${importedDocMeta.detectedSizePt}pt`
                          : ''}
                      </span>
                    )}
                  </div>
                  <div className="flex items-center gap-1.5">
                    {importedDocMeta.tables.length > 0 && (
                      <button
                        type="button"
                        onClick={handleOpenDocxTablesInExcel}
                        className="inline-flex min-h-[30px] items-center gap-1 rounded-lg bg-[#009E8F] px-2.5 text-[11px] font-semibold text-white hover:bg-[#008679]"
                      >
                        <Table2 className="h-3.5 w-3.5" aria-hidden="true" />
                        <span>Mở {importedDocMeta.tables.length} bảng</span>
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => setImportedDocMeta(null)}
                      aria-label="Đóng thông tin tệp nhập"
                      className="rounded p-1 text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]"
                    >
                      <X className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                  </div>
                </div>
              )}

              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#E6EFEF] pb-2 dark:border-[#1B3136]">
                <h2 className="text-xs font-bold text-[#152B30] sm:text-sm dark:text-[#EBF7F5]">
                  Thể thức NĐ 30/2020
                </h2>
                <div className="flex items-center gap-1.5">
                  {/* Body Font Size 13pt / 14pt Toggle */}
                  <div
                    role="group"
                    aria-label="Cỡ chữ nội dung chuẩn Nghị định 30"
                    className="inline-flex rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-0.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                  >
                    {([13, 14] as const).map((sz) => (
                      <button
                        key={sz}
                        type="button"
                        onClick={() => setBodyFontSizePt(sz)}
                        aria-pressed={bodyFontSizePt === sz}
                        className={`min-h-[26px] rounded-md px-2 font-mono-num text-[11px] font-semibold transition-colors sm:min-h-[28px] sm:text-xs ${
                          bodyFontSizePt === sz
                            ? 'bg-[#009E8F] text-white'
                            : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
                        }`}
                      >
                        {sz}pt
                      </button>
                    ))}
                  </div>
                  <button
                    type="button"
                    onClick={handleSaveCurrentDraft}
                    className="inline-flex min-h-[30px] items-center gap-1 rounded-lg bg-[#009E8F] px-2.5 text-xs font-semibold text-white hover:bg-[#008679] sm:min-h-[32px] whitespace-nowrap"
                  >
                    <Save className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Lưu nháp</span>
                  </button>
                </div>
              </div>

              <div className="grid gap-2 sm:grid-cols-2 sm:gap-2.5">
                <label className="block sm:col-span-2">
                  <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                    Cơ quan chủ quản (tùy chọn)
                  </span>
                  <input
                    type="text"
                    value={parentOrganization}
                    onChange={(e) => setParentOrganization(e.target.value)}
                    placeholder="VD: TỔNG CÔNG TY / SỞ / ỦY BAN..."
                    className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                  />
                </label>

                <label className="block sm:col-span-2">
                  <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                    Cơ quan / Đơn vị ban hành
                  </span>
                  <input
                    type="text"
                    value={organization}
                    onChange={(e) => setOrganization(e.target.value)}
                    className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs font-medium sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                  />
                </label>

                <label className="block">
                  <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                    Số, ký hiệu
                  </span>
                  <input
                    type="text"
                    value={docNumber}
                    onChange={(e) => setDocNumber(e.target.value)}
                    placeholder="01/QĐ-THNS52"
                    className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 font-mono-num text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                  />
                </label>

                <label className="block">
                  <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                    Địa danh, ngày tháng
                  </span>
                  <input
                    type="text"
                    value={locationDate}
                    onChange={(e) => setLocationDate(e.target.value)}
                    className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                  />
                </label>

                <label className="block sm:col-span-2">
                  <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                    Tên loại văn bản
                  </span>
                  <input
                    type="text"
                    value={docTitle}
                    onChange={(e) => setDocTitle(e.target.value)}
                    className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs font-semibold sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                  />
                </label>

                <label className="block sm:col-span-2">
                  <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                    Trích yếu nội dung
                  </span>
                  <input
                    type="text"
                    value={docAbstract}
                    onChange={(e) => setDocAbstract(e.target.value)}
                    placeholder="Về việc..."
                    className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                  />
                </label>
              </div>

              {!importedDocMeta && (
                <div className="space-y-2 border-t border-[#E6EFEF] pt-2.5 dark:border-[#1B3136]">
                  <div className="text-[11px] font-bold text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
                    Trường dữ liệu ({currentTemplate.name})
                  </div>
                  {currentTemplate.fields.map((field) => (
                    <label key={field.key} className="block">
                      <span className="text-[11px] font-medium text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                        {field.label}
                      </span>
                      <input
                        type="text"
                        value={fields[field.key] ?? ''}
                        onChange={(e) => handleFieldChange(field.key, e.target.value)}
                        placeholder={field.placeholder}
                        className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                      />
                    </label>
                  ))}
                </div>
              )}

              <div className="space-y-1.5 border-t border-[#E6EFEF] pt-2.5 dark:border-[#1B3136]">
                <div className="flex flex-wrap items-center justify-between gap-1.5">
                  <label
                    htmlFor="nd30-body-editor"
                    className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]"
                  >
                    Nội dung văn bản
                  </label>
                  <span className="text-[10px] text-[#526C72] sm:text-[11px] dark:text-[#86A5AB]">
                    Bổ sung nhanh
                  </span>
                </div>

                <div className="flex flex-wrap gap-1">
                  <button
                    type="button"
                    onClick={handleAppendArticle}
                    data-testid="append-article-btn"
                    className="inline-flex min-h-[30px] items-center gap-1 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2 text-[11px] font-semibold text-[#152B30] hover:border-[#009E8F] hover:text-[#007A6E] sm:min-h-[32px] sm:px-2.5 sm:text-xs whitespace-nowrap dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
                  >
                    <Plus className="h-3 w-3 sm:h-3.5 sm:w-3.5" aria-hidden="true" />
                    <span>Điều mới</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleAppendCanCu}
                    className="inline-flex min-h-[30px] items-center gap-1 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2 text-[11px] font-semibold text-[#152B30] hover:border-[#009E8F] hover:text-[#007A6E] sm:min-h-[32px] sm:px-2.5 sm:text-xs whitespace-nowrap dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
                  >
                    <Plus className="h-3 w-3 sm:h-3.5 sm:w-3.5" aria-hidden="true" />
                    <span>Căn cứ</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleAppendRomanSection}
                    className="inline-flex min-h-[30px] items-center gap-1 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2 text-[11px] font-semibold text-[#152B30] hover:border-[#009E8F] hover:text-[#007A6E] sm:min-h-[32px] sm:px-2.5 sm:text-xs whitespace-nowrap dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
                  >
                    <Plus className="h-3 w-3 sm:h-3.5 sm:w-3.5" aria-hidden="true" />
                    <span>Mục I/II</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => handleAppendDivider('solid')}
                    data-testid="nd30-insert-divider-btn"
                    title="Chèn đường kẻ ngang liền (---)"
                    className="inline-flex min-h-[30px] items-center gap-1 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2 text-[11px] font-semibold text-[#152B30] hover:border-[#009E8F] hover:text-[#007A6E] sm:min-h-[32px] sm:px-2.5 sm:text-xs whitespace-nowrap dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
                  >
                    <Minus className="h-3 w-3 sm:h-3.5 sm:w-3.5" aria-hidden="true" />
                    <span>Đường kẻ</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => handleAppendDivider('double')}
                    data-testid="nd30-insert-double-divider-btn"
                    title="Chèn đường kẻ nét đôi (===)"
                    className="inline-flex min-h-[30px] items-center gap-1 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2 text-[11px] font-semibold text-[#152B30] hover:border-[#009E8F] hover:text-[#007A6E] sm:min-h-[32px] sm:px-2.5 sm:text-xs whitespace-nowrap dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#EBF7F5]"
                  >
                    <span className="inline-block w-3 border-b-4 border-double border-current" aria-hidden="true" />
                    <span>Kẻ đôi</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => appendDocInputRef.current?.click()}
                    className="inline-flex min-h-[30px] items-center gap-1 rounded-lg border border-[#009E8F]/40 bg-[#EBF5F3] px-2 text-[11px] font-semibold text-[#007A6E] hover:bg-[#DCEFED] sm:min-h-[32px] sm:px-2.5 sm:text-xs whitespace-nowrap dark:border-[#22D7BE]/40 dark:bg-[#172D32] dark:text-[#22D7BE]"
                  >
                    <FileUp className="h-3 w-3 sm:h-3.5 sm:w-3.5" aria-hidden="true" />
                    <span>Chèn từ file</span>
                  </button>
                  <input
                    ref={appendDocInputRef}
                    type="file"
                    accept={ACCEPT_ALL_OFFICE_FILES}
                    onChange={handleAppendFromDocFile}
                    className="sr-only"
                    aria-label="Chèn bổ sung nội dung từ tệp Word hoặc text vào văn bản hiện tại"
                  />
                </div>

                <textarea
                  id="nd30-body-editor"
                  rows={8}
                  value={renderedBody}
                  onChange={(e) => setCustomBodyOverride(e.target.value)}
                  className="w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-2.5 text-xs leading-relaxed sm:rounded-xl sm:p-3 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                />
              </div>

              {/* Signer & Recipients (NĐ 30 Footer) */}
              <div className="space-y-2 border-t border-[#E6EFEF] pt-2.5 dark:border-[#1B3136]">
                <div className="text-[11px] font-bold text-[#526C72] sm:text-xs dark:text-[#93B0B5]">
                  Chữ ký & Nơi nhận
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <label className="block">
                    <span className="text-[11px] font-medium text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                      Quyền hạn ký
                    </span>
                    <input
                      type="text"
                      value={signerAuthority}
                      onChange={(e) => setSignerAuthority(e.target.value)}
                      placeholder="VD: KT. GIÁM ĐỐC"
                      className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs sm:h-9 sm:rounded-xl sm:px-3 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                    />
                  </label>
                  <label className="block">
                    <span className="text-[11px] font-medium text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                      Chức vụ người ký
                    </span>
                    <input
                      type="text"
                      value={signerTitle}
                      onChange={(e) => setSignerTitle(e.target.value)}
                      placeholder="GIÁM ĐỐC"
                      className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs font-semibold sm:h-9 sm:rounded-xl sm:px-3 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                    />
                  </label>
                  <label className="col-span-2 block">
                    <span className="text-[11px] font-medium text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                      Họ và tên người ký
                    </span>
                    <input
                      type="text"
                      value={signerName}
                      onChange={(e) => setSignerName(e.target.value)}
                      placeholder="Nguyễn Văn An"
                      className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs sm:h-9 sm:rounded-xl sm:px-3 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                    />
                  </label>
                  <label className="col-span-2 block">
                    <span className="text-[11px] font-medium text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                      Nơi nhận (mỗi dòng 1 mục)
                    </span>
                    <textarea
                      rows={3}
                      value={recipients}
                      onChange={(e) => setRecipients(e.target.value)}
                      className="mt-1 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-2 text-xs leading-relaxed sm:rounded-xl sm:p-2.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                    />
                  </label>
                </div>
              </div>

              {/* Saved Drafts List */}
              {savedDrafts.length > 0 && (
                <div className="border-t border-[#E6EFEF] pt-3 dark:border-[#1B3136]">
                  <h3 className="text-xs font-bold text-[#526C72] dark:text-[#93B0B5]">
                    Văn bản đã lưu ({savedDrafts.length})
                  </h3>
                  <ul className="mt-2 max-h-40 space-y-1.5 overflow-y-auto">
                    {savedDrafts.map((d) => (
                      <li
                        key={d.id}
                        className="flex items-center justify-between gap-2 rounded-lg border border-[#DCE7E6] px-3 py-2 text-xs dark:border-[#1E353A]"
                      >
                        <button
                          type="button"
                          onClick={() => handleLoadDraft(d)}
                          className="min-w-0 flex-1 truncate text-left font-semibold hover:text-[#009E8F]"
                        >
                          {d.title} · {d.docNumber}
                        </button>
                        <button
                          type="button"
                          onClick={() => onDeleteDraft(d.id)}
                          aria-label={`Xóa văn bản ${d.title}`}
                          className="text-[#526C72] hover:text-[#DC3545]"
                        >
                          <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                        </button>
                      </li>
                    ))}
                  </ul>
                </div>
              )}
            </section>

            {/* Right Live A4 Preview (NĐ 30/2020/NĐ-CP) */}
            <section
              className={`${
                mobilePane === 'preview' ? 'block' : 'hidden xl:block'
              } min-w-0 space-y-3`}
            >
              {/* Action Toolbar + Compact Compliance Readout */}
              <div className="space-y-2 rounded-xl border border-[#DCE7E6] bg-white px-2.5 py-2 sm:rounded-2xl sm:px-3.5 sm:py-2.5 dark:border-[#1E353A] dark:bg-[#101F23]">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex flex-wrap items-center gap-1.5 text-[11px] sm:text-xs">
                    {compliance.compliant ? (
                      <CheckCircle2
                        className="h-3.5 w-3.5 shrink-0 text-[#009E8F] sm:h-4 sm:w-4 dark:text-[#22D7BE]"
                        aria-hidden="true"
                      />
                    ) : (
                      <AlertCircle
                        className="h-3.5 w-3.5 shrink-0 text-[#D97706] sm:h-4 sm:w-4"
                        aria-hidden="true"
                      />
                    )}
                    <span className="whitespace-nowrap font-semibold text-[#152B30] dark:text-[#EBF7F5]">
                      Chuẩn NĐ 30/2020
                    </span>
                    <span className="text-[#526C72] dark:text-[#93B0B5]" aria-hidden="true">
                      ·
                    </span>
                    <span className="whitespace-nowrap font-mono-num text-[#526C72] dark:text-[#93B0B5]">
                      Times New Roman {bodyFontSizePt}pt · {compliance.passedCount}/{compliance.totalChecks}
                    </span>
                  </div>

                  <div className="grid w-full grid-cols-4 gap-1 sm:flex sm:w-auto sm:flex-wrap sm:items-center sm:gap-1.5">
                    <button
                      type="button"
                      onClick={handleExportTemplateDocx}
                      className="inline-flex min-h-[32px] items-center justify-center gap-1 rounded-lg bg-[#009E8F] px-2 text-xs font-semibold text-white hover:bg-[#008679] sm:min-h-[36px] sm:px-3 whitespace-nowrap"
                    >
                      <Download className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Word</span>
                    </button>
                    <button
                      type="button"
                      onClick={handleExportTemplatePdf}
                      className="inline-flex min-h-[32px] items-center justify-center gap-1 rounded-lg border border-[#DCE7E6] px-2 text-xs font-semibold hover:bg-[#EBF5F3] sm:min-h-[36px] sm:px-3 whitespace-nowrap dark:border-[#1E353A] dark:hover:bg-[#172D32]"
                    >
                      <Download className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>PDF</span>
                    </button>
                    <button
                      type="button"
                      onClick={handleExportTemplateTxt}
                      className="inline-flex min-h-[32px] items-center justify-center gap-1 rounded-lg border border-[#DCE7E6] px-2 text-xs font-semibold hover:bg-[#EBF5F3] sm:min-h-[36px] sm:px-3 whitespace-nowrap dark:border-[#1E353A] dark:hover:bg-[#172D32]"
                    >
                      <span>TXT</span>
                    </button>
                    <button
                      type="button"
                      onClick={handlePrintTemplate}
                      className="inline-flex min-h-[32px] items-center justify-center gap-1 rounded-lg border border-[#DCE7E6] px-2 text-xs font-semibold hover:bg-[#EBF5F3] sm:min-h-[36px] sm:px-3 whitespace-nowrap dark:border-[#1E353A] dark:hover:bg-[#172D32]"
                    >
                      <Printer className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>In A4</span>
                    </button>
                  </div>
                </div>

                {!compliance.compliant && (
                  <p className="text-[11px] text-[#B45309] dark:text-[#FBBF24]">
                    Lưu ý thể thức: {compliance.issues.join(' · ')}
                  </p>
                )}
              </div>

              {/* True-size A4 Paper Viewport (794×1123px @ 96DPI, exact 30-20-20-20mm margins) */}
              <PaperPreviewViewport
                paper={A4_PAPER_PX}
                showPageBreaks
                paperLabel="A4 · Lề 30-20-20-20 mm"
              >
                <article
                  data-testid="nd30-a4-preview"
                  style={{
                    width: `${A4_PAPER_PX.widthPx}px`,
                    minHeight: `${A4_PAPER_PX.heightPx}px`,
                    paddingTop: `${mmToCssPx(ND30_SPEC.marginsMm.top)}px`,
                    paddingRight: `${mmToCssPx(ND30_SPEC.marginsMm.right)}px`,
                    paddingBottom: `${mmToCssPx(ND30_SPEC.marginsMm.bottom)}px`,
                    paddingLeft: `${mmToCssPx(ND30_SPEC.marginsMm.left)}px`,
                    fontFamily: ND30_SPEC.webFontStack,
                    color: '#000000',
                    fontSize: `${bodyFontSizePt}pt`,
                    lineHeight: 1.25,
                    boxSizing: 'border-box',
                  }}
                  className="bg-white"
                >
                  {/* 2-Column Official Header — ALWAYS locked side-by-side per NĐ 30/2020 */}
                  <div
                    data-testid="nd30-header-grid"
                    className="grid grid-cols-[42%_58%] items-start gap-2 text-center"
                  >
                    <div data-testid="nd30-header-org" className="flex flex-col items-center">
                      {parentOrganization.trim() && (
                        <div style={{ fontSize: '12pt' }} className="uppercase leading-tight">
                          {parentOrganization.trim()}
                        </div>
                      )}
                      <div style={{ fontSize: '12pt' }} className="font-bold uppercase leading-tight">
                        {organization.trim()}
                      </div>
                      <div className="my-1.5 h-px w-24 bg-black" aria-hidden="true" />
                      <div style={{ fontSize: '13pt' }} className="mt-0.5">
                        Số: {docNumber.trim()}
                      </div>
                    </div>

                    <div data-testid="nd30-header-motto" className="flex flex-col items-center">
                      <div style={{ fontSize: '12pt' }} className="font-bold uppercase leading-tight">
                        CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM
                      </div>
                      <div style={{ fontSize: '13pt' }} className="mt-0.5 font-bold leading-tight">
                        Độc lập - Tự do - Hạnh phúc
                      </div>
                      <div className="my-1.5 h-px w-48 bg-black" aria-hidden="true" />
                      <div style={{ fontSize: '13pt' }} className="mt-1 italic">
                        {locationDate.trim()}
                      </div>
                    </div>
                  </div>

                  {/* Document Type & Abstract */}
                  <div className="mt-6 text-center">
                    <h2 style={{ fontSize: '14pt' }} className="font-bold uppercase leading-snug">
                      {docTitle.trim()}
                    </h2>
                    {docAbstract.trim() && (
                      <div style={{ fontSize: '14pt' }} className="mt-0.5 font-bold leading-snug">
                        {docAbstract.trim()}
                      </div>
                    )}
                    <div className="mx-auto mt-2 h-px w-44 bg-black" aria-hidden="true" />
                  </div>

                  {/* Body Content formatted per NĐ 30 */}
                  <div className="mt-5 space-y-2">
                    {parsedBodyLines.map((parsed, idx) => {
                      if (parsed.role === 'empty') {
                        return <div key={idx} className="h-2" />;
                      }

                      if (parsed.role === 'divider') {
                        const borderTop =
                          parsed.dividerStyle === 'double'
                            ? '3pt double #000000'
                            : parsed.dividerStyle === 'dashed'
                              ? '1.25pt dashed #000000'
                              : '1.25pt solid #000000';
                        return (
                          <hr
                            key={idx}
                            data-testid="nd30-preview-divider"
                            style={{ border: 'none', borderTop, margin: '8pt 0' }}
                          />
                        );
                      }

                      const isCanCu = /^Căn cứ\s+/i.test(parsed.raw);
                      const isDecisionKeyword =
                        /^(QUYẾT ĐỊNH|THÔNG BÁO|BIÊN BẢN|TỜ TRÌNH|ĐIỀU KHOẢN):?$/.test(
                          parsed.raw
                        ) ||
                        (parsed.raw.length <= 72 &&
                          parsed.raw === parsed.raw.toUpperCase() &&
                          /[A-ZÀ-Ỹ]/.test(parsed.raw) &&
                          /GIÁM ĐỐC|HỘI ĐỒNG|CHỦ TỊCH|BAN LÃNH ĐẠO|TRƯỞNG PHÒNG/.test(parsed.raw));

                      if (parsed.centered || isDecisionKeyword) {
                        return (
                          <p key={idx} className="pt-1.5 text-center font-bold">
                            {parsed.raw}
                          </p>
                        );
                      }

                      if (parsed.role === 'article') {
                        const match = parsed.raw.match(/^(Điều\s+\d+\.?)(.*)$/i);
                        if (match) {
                          return (
                            <p
                              key={idx}
                              style={{ textIndent: '1.27cm' }}
                              className="text-justify"
                            >
                              <strong>{match[1]}</strong>
                              {match[2]}
                            </p>
                          );
                        }
                      }

                      if (parsed.role === 'salutation' && parsed.leadBold) {
                        return (
                          <p key={idx} className="text-center">
                            <strong>{parsed.leadBold}</strong>
                            {parsed.restText ?? ''}
                          </p>
                        );
                      }

                      if (parsed.role === 'roman-heading') {
                        return (
                          <p
                            key={idx}
                            style={{ textIndent: '1.27cm' }}
                            className="pt-1 text-justify font-bold"
                          >
                            {parsed.raw}
                          </p>
                        );
                      }

                      return (
                        <p
                          key={idx}
                          style={{ textIndent: parsed.indent ? '1.27cm' : undefined }}
                          className={`text-justify ${isCanCu ? 'italic' : ''}`}
                        >
                          {parsed.raw}
                        </p>
                      );
                    })}
                  </div>

                  {/* 2-Column Footer: Nơi nhận + Quyền hạn / Chức vụ / Chữ ký — ALWAYS locked 2-column */}
                  {(recipientLines.length > 0 || signerTitle.trim() || signerName.trim()) && (
                    <div className="mt-8 grid grid-cols-2 items-start gap-6">
                      <div className="text-left">
                        {recipientLines.length > 0 && (
                          <>
                            <div style={{ fontSize: '12pt' }} className="font-bold italic">
                              Nơi nhận:
                            </div>
                            <div
                              style={{ fontSize: '11pt' }}
                              className="mt-1 space-y-0.5 leading-snug"
                            >
                              {recipientLines.map((line, i) => (
                                <div key={i}>{line}</div>
                              ))}
                            </div>
                          </>
                        )}
                      </div>

                      <div className="text-center">
                        {signerAuthority.trim() && (
                          <div
                            style={{ fontSize: '13pt' }}
                            className="font-bold uppercase leading-tight"
                          >
                            {signerAuthority.trim()}
                          </div>
                        )}
                        {signerTitle.trim() && (
                          <div
                            style={{ fontSize: '13pt' }}
                            className="font-bold uppercase leading-tight"
                          >
                            {signerTitle.trim()}
                          </div>
                        )}
                        <div style={{ fontSize: '11pt' }} className="mt-0.5 italic">
                          (Ký, ghi rõ họ tên và đóng dấu)
                        </div>
                        <div className="h-20" />
                        {signerName.trim() && (
                          <div style={{ fontSize: '13pt' }} className="font-bold">
                            {signerName.trim()}
                          </div>
                        )}
                      </div>
                    </div>
                  )}
                </article>
              </PaperPreviewViewport>
            </section>
          </div>
        </div>
      )}

      {/* MODE 2: MULTI-SHEET EXCEL / CSV / TEXT SPREADSHEET EDITOR */}
      {mode === 'list-builder' && (
        <SpreadsheetEditor
          title={listTitle}
          onChangeTitle={setListTitle}
          importedFileName={importedSheetFileName}
          onClearImportedFileName={() => setImportedSheetFileName(null)}
          sheets={sheets}
          activeSheetId={activeSheetId}
          onChangeSheets={setSheets}
          onSelectSheet={setActiveSheetId}
          onStatus={setStatusMessage}
          onError={setErrorMessage}
        />
      )}
    </div>
  );
};
