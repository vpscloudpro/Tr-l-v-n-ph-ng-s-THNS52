import React, { useMemo, useState } from 'react';
import {
  AlertCircle,
  Check,
  Copy,
  FileSpreadsheet,
  FileText,
  Loader2,
  RefreshCw,
  ScanText,
  Sparkles,
  Table2,
  Wand2,
} from 'lucide-react';
import type { OcrEngineMode, ScannedPage } from '../../types/office';
import {
  cleanupOcrText,
  computeOcrTextStats,
  exportOcrPagesToDocx,
  exportOcrTablesToXlsx,
} from '../../lib/office/ocrHelpers';
import { triggerBlobDownload } from '../../lib/office/officeExports';
import type { OcrProgressUpdate } from '../../services/ocr/ocrService';

interface OcrResultPanelProps {
  page: ScannedPage;
  engine: OcrEngineMode;
  progress: OcrProgressUpdate | null;
  onRunOcr: () => void;
  onSwitchToOfflineAndRun: () => void;
  onUpdateText: (nextText: string) => void;
  onNotify: (message: string) => void;
}

export const OcrResultPanel: React.FC<OcrResultPanelProps> = ({
  page,
  engine,
  progress,
  onRunOcr,
  onSwitchToOfflineAndRun,
  onUpdateText,
  onNotify,
}) => {
  const [innerTab, setInnerTab] = useState<'text' | 'structured'>('text');
  const [copiedId, setCopiedId] = useState<string | null>(null);

  const ocr = page.ocr;
  const stats = useMemo(
    () => computeOcrTextStats(ocr?.fullText ?? ''),
    [ocr?.fullText]
  );

  const structuredCount = (ocr?.keyFields.length ?? 0) + (ocr?.tables.length ?? 0);

  const copyString = async (text: string, id: string, successLabel: string) => {
    try {
      await navigator.clipboard.writeText(text);
      setCopiedId(id);
      onNotify(successLabel);
      setTimeout(() => setCopiedId((prev) => (prev === id ? null : prev)), 1800);
    } catch {
      onNotify('Không thể truy cập bộ nhớ tạm trên trình duyệt này.');
    }
  };

  const handleExportSingleDocx = async () => {
    if (!ocr || !ocr.fullText.trim()) return;
    const blob = await exportOcrPagesToDocx(ocr.suggestedTitle || page.name, [
      { name: page.name, ocr },
    ]);
    const safeName = (ocr.suggestedTitle || page.name).replace(/\s+/g, '_');
    triggerBlobDownload(blob, `${safeName}_OCR.docx`);
    onNotify(`Đã xuất tệp Word (.docx) từ nội dung OCR của "${page.name}".`);
  };

  const handleExportSingleTxt = () => {
    if (!ocr || !ocr.fullText.trim()) return;
    const blob = new Blob(['\uFEFF' + ocr.fullText], {
      type: 'text/plain;charset=utf-8',
    });
    const safeName = (ocr.suggestedTitle || page.name).replace(/\s+/g, '_');
    triggerBlobDownload(blob, `${safeName}_OCR.txt`);
    onNotify(`Đã tải tệp văn bản (.txt) cho "${page.name}".`);
  };

  const handleExportSingleTablesXlsx = () => {
    if (!ocr || ocr.tables.length === 0) return;
    const blob = exportOcrTablesToXlsx(ocr.tables);
    const safeName = (ocr.suggestedTitle || page.name).replace(/\s+/g, '_');
    triggerBlobDownload(blob, `${safeName}_Bang_OCR.xlsx`);
    onNotify(`Đã xuất ${ocr.tables.length} bảng OCR sang Excel (.xlsx).`);
  };

  const handleCleanupFormatting = () => {
    if (!ocr) return;
    const cleaned = cleanupOcrText(ocr.fullText);
    onUpdateText(cleaned);
    onNotify('Đã chuẩn hóa khoảng trắng và nối các dòng bị ngắt.');
  };

  // Processing state
  if (page.ocrStatus === 'processing') {
    const pct = progress?.percent ?? 35;
    return (
      <div
        data-testid="ocr-loading-state"
        className="flex min-h-[210px] sm:min-h-[280px] flex-col items-center justify-center rounded-xl border border-[#DCE7E6] bg-[#F8FBFB] p-4 sm:p-5 text-center dark:border-[#1E353A] dark:bg-[#0D1A1E]"
      >
        <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-[#E6F5F3] text-[#009E8F] dark:bg-[#133034] dark:text-[#22D7BE]">
          <Loader2 className="h-5 w-5 animate-spin" aria-hidden="true" />
        </div>
        <h3 className="mt-2.5 text-xs sm:text-sm font-bold text-[#152B30] dark:text-[#EBF7F5]">
          Đang nhận diện văn bản (OCR)...
        </h3>
        <p className="mt-1 text-xs text-[#526C72] dark:text-[#93B0B5]">
          {progress?.label || 'Đang phân tích hình ảnh và trích xuất ký tự tiếng Việt...'}
        </p>
        <div className="mt-3 h-1.5 w-full max-w-xs overflow-hidden rounded-full bg-[#DCE7E6] dark:bg-[#1E353A]">
          <div
            className="h-full rounded-full bg-[#009E8F] transition-[width] duration-300"
            style={{ width: `${pct}%` }}
          />
        </div>
        <span className="mt-1.5 font-mono-num text-[11px] font-semibold text-[#009E8F] dark:text-[#22D7BE]">
          {pct}%
        </span>
      </div>
    );
  }

  // Error state
  if (page.ocrStatus === 'error') {
    return (
      <div
        role="alert"
        data-testid="ocr-error-state"
        className="flex min-h-[200px] sm:min-h-[260px] flex-col items-center justify-center rounded-xl border border-[#DC3545]/30 bg-[#DC3545]/5 p-4 sm:p-5 text-center dark:bg-[#2A1519]/40"
      >
        <AlertCircle className="h-7 w-7 text-[#DC3545]" aria-hidden="true" />
        <h3 className="mt-2 text-xs sm:text-sm font-bold text-[#152B30] dark:text-[#EBF7F5]">
          Chưa thể nhận diện chữ
        </h3>
        <p className="mt-1 max-w-md text-xs text-[#526C72] dark:text-[#B9D0D4]">
          {page.ocrError || 'Đã xảy ra lỗi khi chạy OCR cho trang này.'}
        </p>
        <div className="mt-3 flex flex-wrap items-center justify-center gap-1.5">
          <button
            type="button"
            onClick={onRunOcr}
            className="inline-flex min-h-[34px] sm:min-h-[38px] items-center gap-1.5 rounded-lg bg-[#009E8F] px-3 text-xs font-semibold text-white hover:bg-[#008679] whitespace-nowrap"
          >
            <RefreshCw className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Thử lại</span>
          </button>
          {engine === 'ai' && (
            <button
              type="button"
              onClick={onSwitchToOfflineAndRun}
              className="inline-flex min-h-[34px] sm:min-h-[38px] items-center gap-1.5 rounded-lg border border-[#DCE7E6] bg-white px-3 text-xs font-semibold text-[#152B30] hover:bg-[#EBF5F3] whitespace-nowrap dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#EBF7F5]"
            >
              <ScanText className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
              <span>Dùng OCR Offline trên máy</span>
            </button>
          )}
        </div>
      </div>
    );
  }

  // Idle / not yet recognized
  if (!ocr) {
    return (
      <div
        data-testid="ocr-idle-state"
        className="flex min-h-[210px] sm:min-h-[280px] flex-col items-center justify-center rounded-xl border border-dashed border-[#BFD4D2] bg-[#F8FBFB] p-4 sm:p-5 text-center dark:border-[#244248] dark:bg-[#0D1A1E]"
      >
        <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-[#E6F5F3] text-[#009E8F] dark:bg-[#133034] dark:text-[#22D7BE]">
          <ScanText className="h-5 w-5" aria-hidden="true" />
        </div>
        <h3 className="mt-2.5 text-xs sm:text-sm font-bold text-[#152B30] dark:text-[#EBF7F5]">
          Trích xuất chữ & bảng biểu từ trang scan
        </h3>
        <p className="mt-1 max-w-sm text-xs leading-relaxed text-[#526C72] dark:text-[#93B0B5]">
          Nhận diện chữ tiếng Việt chuẩn dấu, bảng biểu, số hiệu văn bản và nhúng lớp chữ tìm được
          vào file PDF hoặc xuất Word/Excel.
        </p>
        <button
          type="button"
          onClick={onRunOcr}
          data-testid="ocr-run-panel-btn"
          className="mt-3 inline-flex min-h-[36px] sm:min-h-[40px] items-center gap-1.5 rounded-lg sm:rounded-xl bg-[#009E8F] px-4 text-xs sm:text-sm font-semibold text-white hover:bg-[#008679] active:scale-[0.98] whitespace-nowrap"
        >
          <Sparkles className="h-4 w-4" aria-hidden="true" />
          <span>Nhận diện chữ (OCR)</span>
        </button>
      </div>
    );
  }

  return (
    <div
      data-testid="ocr-result-ready"
      className="flex h-full flex-col rounded-xl border border-[#DCE7E6] bg-[#F8FBFB] dark:border-[#1E353A] dark:bg-[#0D1A1E]"
    >
      {/* Compact Metadata Header */}
      <div className="flex flex-wrap items-center justify-between gap-1.5 border-b border-[#DCE7E6] px-2.5 py-2 dark:border-[#1E353A]">
        <div className="flex min-w-0 flex-wrap items-center gap-x-1.5 gap-y-0.5 text-[11px] sm:text-xs">
          <span className="font-bold text-[#152B30] dark:text-[#EBF7F5]">{ocr.documentType}</span>
          <span className="text-[#94AEB2]" aria-hidden="true">
            ·
          </span>
          <span className="font-mono-num font-semibold text-[#009E8F] dark:text-[#22D7BE]">
            Độ rõ {ocr.confidence}%
          </span>
          <span className="text-[#94AEB2]" aria-hidden="true">
            ·
          </span>
          <span className="font-mono-num text-[#526C72] dark:text-[#93B0B5]">
            {stats.words} từ · {stats.lines} dòng
          </span>
        </div>
      </div>

      {/* Sub-tabs: Văn bản vs Thông tin & Bảng */}
      <div className="flex items-center justify-between gap-1.5 border-b border-[#DCE7E6] bg-white px-2 py-1 dark:border-[#1E353A] dark:bg-[#101F23]">
        <div className="flex items-center gap-1" role="tablist" aria-label="Chế độ xem kết quả OCR">
          <button
            type="button"
            role="tab"
            aria-selected={innerTab === 'text'}
            onClick={() => setInnerTab('text')}
            className={`min-h-[30px] rounded-lg px-2.5 text-xs font-semibold whitespace-nowrap transition-colors ${
              innerTab === 'text'
                ? 'bg-[#009E8F] text-white'
                : 'text-[#526C72] hover:bg-[#EBF5F3] dark:text-[#93B0B5] dark:hover:bg-[#172D32]'
            }`}
          >
            Văn bản
          </button>
          <button
            type="button"
            role="tab"
            aria-selected={innerTab === 'structured'}
            onClick={() => setInnerTab('structured')}
            className={`inline-flex min-h-[30px] items-center gap-1 rounded-lg px-2.5 text-xs font-semibold whitespace-nowrap transition-colors ${
              innerTab === 'structured'
                ? 'bg-[#009E8F] text-white'
                : 'text-[#526C72] hover:bg-[#EBF5F3] dark:text-[#93B0B5] dark:hover:bg-[#172D32]'
            }`}
          >
            <span>Thông tin &amp; Bảng</span>
            {structuredCount > 0 && (
              <span
                className={`font-mono-num rounded px-1 py-0.5 text-[10px] ${
                  innerTab === 'structured'
                    ? 'bg-white/20 text-white'
                    : 'bg-[#E6F5F3] text-[#008679] dark:bg-[#133034] dark:text-[#22D7BE]'
                }`}
              >
                {structuredCount}
              </span>
            )}
          </button>
        </div>

        {innerTab === 'text' && (
          <button
            type="button"
            onClick={handleCleanupFormatting}
            title="Chuẩn hóa khoảng trắng và nối dòng bị ngắt"
            className="inline-flex min-h-[30px] shrink-0 items-center gap-1 rounded-lg px-2 text-[11px] font-semibold whitespace-nowrap text-[#526C72] hover:bg-[#EBF5F3] hover:text-[#152B30] dark:text-[#93B0B5] dark:hover:bg-[#172D32]"
          >
            <Wand2 className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
            <span>Chuẩn hóa</span>
          </button>
        )}
      </div>

      {/* Tab Body */}
      <div className="flex-1 p-2.5">
        {innerTab === 'text' ? (
          <label className="block h-full">
            <span className="sr-only">Nội dung văn bản nhận diện OCR của {page.name}</span>
            <textarea
              data-testid="ocr-text-editor"
              value={ocr.fullText}
              onChange={(e) => onUpdateText(e.target.value)}
              rows={10}
              spellCheck={false}
              placeholder="Nội dung văn bản trích xuất sẽ xuất hiện tại đây..."
              className="h-full min-h-[210px] sm:min-h-[280px] w-full resize-y rounded-lg sm:rounded-xl border border-[#DCE7E6] bg-white p-2.5 sm:p-3 text-xs sm:text-[13.5px] leading-relaxed text-[#152B30] focus:border-[#009E8F] focus:outline-none focus:ring-2 focus:ring-[#009E8F]/20 dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#EBF7F5]"
            />
          </label>
        ) : (
          <div className="max-h-[320px] space-y-3 overflow-y-auto pr-1">
            {/* Key Fields */}
            <div>
              <h4 className="mb-2 text-xs font-bold text-[#314A50] dark:text-[#B9D0D4]">
                Trường thông tin chính ({ocr.keyFields.length})
              </h4>
              {ocr.keyFields.length === 0 ? (
                <p className="rounded-lg border border-[#DCE7E6] bg-white px-3 py-2.5 text-xs text-[#526C72] dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#93B0B5]">
                  Chưa phát hiện trường thông tin dạng nhãn - giá trị riêng biệt trên trang này.
                </p>
              ) : (
                <div className="space-y-1.5">
                  {ocr.keyFields.map((field, idx) => {
                    const fId = `field-${idx}`;
                    return (
                      <div
                        key={`${field.label}-${idx}`}
                        className="flex items-center justify-between gap-2 rounded-lg border border-[#DCE7E6] bg-white px-3 py-2 text-xs dark:border-[#1E353A] dark:bg-[#101F23]"
                      >
                        <div className="min-w-0">
                          <span className="font-semibold text-[#526C72] dark:text-[#93B0B5]">
                            {field.label}:{' '}
                          </span>
                          <span className="font-medium text-[#152B30] dark:text-[#EBF7F5]">
                            {field.value}
                          </span>
                        </div>
                        <button
                          type="button"
                          onClick={() =>
                            copyString(
                              field.value,
                              fId,
                              `Đã sao chép "${field.label}".`
                            )
                          }
                          aria-label={`Sao chép ${field.label}`}
                          className="flex h-7 w-7 shrink-0 items-center justify-center rounded-md text-[#526C72] hover:bg-[#EBF5F3] hover:text-[#009E8F] dark:hover:bg-[#172D32]"
                        >
                          {copiedId === fId ? (
                            <Check className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
                          ) : (
                            <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                          )}
                        </button>
                      </div>
                    );
                  })}
                </div>
              )}
            </div>

            {/* Extracted Tables */}
            <div>
              <div className="mb-2 flex items-center justify-between">
                <h4 className="inline-flex items-center gap-1.5 text-xs font-bold text-[#314A50] dark:text-[#B9D0D4]">
                  <Table2 className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
                  <span>Bảng biểu nhận diện ({ocr.tables.length})</span>
                </h4>
                {ocr.tables.length > 0 && (
                  <button
                    type="button"
                    onClick={handleExportSingleTablesXlsx}
                    className="inline-flex min-h-[30px] items-center gap-1 rounded-lg bg-[#15803D] px-2.5 text-[11px] font-semibold text-white hover:bg-[#166534]"
                  >
                    <FileSpreadsheet className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Xuất Excel</span>
                  </button>
                )}
              </div>

              {ocr.tables.length === 0 ? (
                <p className="rounded-lg border border-[#DCE7E6] bg-white px-3 py-2.5 text-xs text-[#526C72] dark:border-[#1E353A] dark:bg-[#101F23] dark:text-[#93B0B5]">
                  Không phát hiện bảng biểu trên trang này. Nếu trang có bảng, hãy chọn chế độ
                  &ldquo;Giữ bố cục &amp; bảng&rdquo; rồi bấm OCR lại.
                </p>
              ) : (
                <div className="space-y-3">
                  {ocr.tables.map((tbl, tIdx) => (
                    <div
                      key={`${tbl.title}-${tIdx}`}
                      className="overflow-x-auto rounded-lg border border-[#DCE7E6] bg-white dark:border-[#1E353A] dark:bg-[#101F23]"
                    >
                      <div className="border-b border-[#DCE7E6] bg-[#F5F8F8] px-3 py-1.5 text-[11px] font-bold text-[#314A50] dark:border-[#1E353A] dark:bg-[#14272C] dark:text-[#B9D0D4]">
                        {tbl.title}
                      </div>
                      <table className="w-full border-collapse text-left text-xs">
                        {tbl.headers.length > 0 && (
                          <thead>
                            <tr className="border-b border-[#DCE7E6] bg-[#F8FBFB] dark:border-[#1E353A] dark:bg-[#0D1A1E]">
                              {tbl.headers.map((h, hIdx) => (
                                <th
                                  key={hIdx}
                                  className="px-2.5 py-1.5 font-semibold text-[#152B30] dark:text-[#EBF7F5]"
                                >
                                  {h}
                                </th>
                              ))}
                            </tr>
                          </thead>
                        )}
                        <tbody>
                          {tbl.rows.map((row, rIdx) => (
                            <tr
                              key={rIdx}
                              className="border-b border-[#EBF2F2] last:border-b-0 dark:border-[#172D32]"
                            >
                              {row.map((cell, cIdx) => (
                                <td
                                  key={cIdx}
                                  className="px-2.5 py-1.5 text-[#314A50] dark:text-[#B9D0D4]"
                                >
                                  {cell}
                                </td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        )}
      </div>

      {/* Bottom Quick Export Bar */}
      <div className="flex flex-wrap items-center gap-1.5 border-t border-[#DCE7E6] bg-white px-2.5 py-2 rounded-b-xl dark:border-[#1E353A] dark:bg-[#101F23]">
        <button
          type="button"
          onClick={() =>
            copyString(ocr.fullText, 'copy-all', 'Đã sao chép toàn bộ văn bản OCR của trang này.')
          }
          className="inline-flex min-h-[32px] sm:min-h-[36px] items-center gap-1 rounded-lg bg-[#009E8F] px-2.5 text-xs font-semibold text-white hover:bg-[#008679] whitespace-nowrap"
        >
          {copiedId === 'copy-all' ? (
            <Check className="h-3.5 w-3.5" aria-hidden="true" />
          ) : (
            <Copy className="h-3.5 w-3.5" aria-hidden="true" />
          )}
          <span>{copiedId === 'copy-all' ? 'Đã chép' : 'Sao chép'}</span>
        </button>

        <button
          type="button"
          onClick={handleExportSingleDocx}
          className="inline-flex min-h-[32px] sm:min-h-[36px] items-center gap-1 rounded-lg border border-[#DCE7E6] px-2.5 text-xs font-semibold text-[#152B30] hover:bg-[#EBF5F3] whitespace-nowrap dark:border-[#1E353A] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
        >
          <FileText className="h-3.5 w-3.5 text-[#2563EB]" aria-hidden="true" />
          <span>Word (.docx)</span>
        </button>

        <button
          type="button"
          onClick={handleExportSingleTxt}
          className="inline-flex min-h-[32px] sm:min-h-[36px] items-center gap-1 rounded-lg border border-[#DCE7E6] px-2.5 text-xs font-semibold text-[#152B30] hover:bg-[#EBF5F3] whitespace-nowrap dark:border-[#1E353A] dark:text-[#EBF7F5] dark:hover:bg-[#172D32]"
        >
          <span>TXT</span>
        </button>

        {ocr.tables.length > 0 && (
          <button
            type="button"
            onClick={handleExportSingleTablesXlsx}
            className="inline-flex min-h-[32px] sm:min-h-[36px] items-center gap-1 rounded-lg border border-[#15803D]/40 bg-[#15803D]/10 px-2.5 text-xs font-semibold text-[#15803D] hover:bg-[#15803D]/15 whitespace-nowrap dark:text-[#4ADE80]"
          >
            <FileSpreadsheet className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Excel ({ocr.tables.length})</span>
          </button>
        )}
      </div>
    </div>
  );
};
