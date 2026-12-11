import React, { useMemo, useState } from 'react';
import {
  Copy,
  Download,
  FilePlus2,
  FileSpreadsheet,
  Plus,
  Printer,
  Receipt,
  Save,
  Trash2,
} from 'lucide-react';
import type { InvoiceLineItem, VoucherRecord, VoucherType } from '../../types/office';
import {
  calculateInvoiceTotals,
  formatVnd,
  numberToVietnameseWords,
} from '../../lib/office/vietnameseMoney';
import { createDefaultVoucher } from '../../lib/office/officeStorage';
import {
  exportVoucherToXlsxBlob,
  renderVoucherToPdf,
  triggerBlobDownload,
  triggerBytesDownload,
} from '../../lib/office/officeExports';
import { A4_PAPER_PX, A5_LANDSCAPE_PAPER_PX } from '../../lib/office/paperPreview';
import { PaperPreviewViewport } from '../../components/office/PaperPreviewViewport';

interface InvoicesScreenProps {
  savedVouchers: VoucherRecord[];
  onSaveVoucher: (record: VoucherRecord) => void;
  onDeleteVoucher: (id: string) => void;
  onPrintHtml: (htmlContent: string) => void;
}

export const InvoicesScreen: React.FC<InvoicesScreenProps> = ({
  savedVouchers,
  onSaveVoucher,
  onDeleteVoucher,
  onPrintHtml,
}) => {
  const [voucher, setVoucher] = useState<VoucherRecord>(() => createDefaultVoucher('invoice'));
  const [mobilePane, setMobilePane] = useState<'edit' | 'preview'>('edit');
  const [statusMessage, setStatusMessage] = useState<string | null>(null);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  const invoiceTotals = useMemo(
    () => calculateInvoiceTotals(voucher.items, voucher.vatPercent, voucher.discountAmount),
    [voucher.items, voucher.vatPercent, voucher.discountAmount]
  );

  const activeAmount = voucher.type === 'invoice' ? invoiceTotals.grandTotal : voucher.directAmount;
  const activeAmountWords =
    voucher.type === 'invoice'
      ? invoiceTotals.amountInWords
      : numberToVietnameseWords(voucher.directAmount);

  const updateVoucher = (patch: Partial<VoucherRecord>) => {
    setVoucher((prev) => ({ ...prev, ...patch }));
  };

  const switchVoucherType = (nextType: VoucherType) => {
    const prefix = nextType === 'invoice' ? 'HD' : nextType === 'receipt' ? 'PT' : 'PC';
    const nextCode = voucher.code.replace(/^(HD|PT|PC)/, prefix);
    updateVoucher({
      type: nextType,
      code: nextCode === voucher.code ? `${prefix}-2026-001` : nextCode,
      reason:
        nextType === 'receipt'
          ? 'Thu tiền thanh toán dịch vụ văn phòng'
          : nextType === 'payment'
            ? 'Chi thanh toán mua sắm văn phòng phẩm'
            : voucher.reason,
    });
  };

  const handleAddLineItem = () => {
    const nextItem: InvoiceLineItem = {
      id: `item-${Date.now()}`,
      description: 'Hạng mục dịch vụ / hàng hóa mới',
      unit: 'Cái',
      quantity: 1,
      unitPrice: 100000,
    };
    updateVoucher({ items: [...voucher.items, nextItem] });
  };

  const handleUpdateItem = (id: string, patch: Partial<InvoiceLineItem>) => {
    updateVoucher({
      items: voucher.items.map((item) => (item.id === id ? { ...item, ...patch } : item)),
    });
  };

  const handleDeleteItem = (id: string) => {
    updateVoucher({ items: voucher.items.filter((item) => item.id !== id) });
  };

  const handleSave = () => {
    if (!voucher.code.trim() || !voucher.counterpartyName.trim()) {
      setErrorMessage('Vui lòng nhập đầy đủ Số chứng từ và Tên khách hàng / người nộp-nhận tiền.');
      return;
    }
    setErrorMessage(null);
    onSaveVoucher(voucher);
    setStatusMessage(`Đã lưu chứng từ ${voucher.code} vào bộ nhớ thiết bị.`);
  };

  const handleCreateNew = () => {
    setVoucher(createDefaultVoucher(voucher.type));
    setStatusMessage('Đã tạo mẫu chứng từ mới.');
  };

  const handleExportPdf = async () => {
    const bytes = await renderVoucherToPdf(voucher);
    triggerBytesDownload(bytes, `${voucher.code.replace(/\s+/g, '_')}.pdf`, 'application/pdf');
    setStatusMessage(`Đã xuất tệp PDF ${voucher.code}.pdf.`);
  };

  const handleExportExcel = () => {
    const blob = exportVoucherToXlsxBlob(voucher);
    triggerBlobDownload(blob, `${voucher.code.replace(/\s+/g, '_')}.xlsx`);
    setStatusMessage(`Đã xuất bảng tính Excel ${voucher.code}.xlsx.`);
  };

  const handlePrint = () => {
    const title =
      voucher.type === 'invoice'
        ? 'HÓA ĐƠN BÁN HÀNG'
        : voucher.type === 'receipt'
          ? 'PHIẾU THU'
          : 'PHIẾU CHI';
    const formRef =
      voucher.type === 'receipt'
        ? 'Mẫu số 01 - TT'
        : voucher.type === 'payment'
          ? 'Mẫu số 02 - TT'
          : 'Hóa đơn bán hàng';

    const bodyHtml =
      voucher.type === 'invoice'
        ? `
        <p style="margin:6px 0;font-size:13px;"><strong>Khách hàng:</strong> ${voucher.counterpartyName}</p>
        <p style="margin:6px 0;font-size:13px;"><strong>Địa chỉ:</strong> ${voucher.counterpartyAddress} · <strong>SĐT:</strong> ${voucher.counterpartyPhone}</p>
        <p style="margin:6px 0 14px;font-size:13px;"><strong>Hình thức thanh toán:</strong> ${voucher.paymentMethod}</p>
        <table style="width:100%;border-collapse:collapse;font-size:12.5px;">
          <thead>
            <tr style="background:#EBF5F3;">
              <th style="border:1px solid #CBD5E1;padding:7px;text-align:center;">STT</th>
              <th style="border:1px solid #CBD5E1;padding:7px;text-align:left;">Hàng hóa / Dịch vụ</th>
              <th style="border:1px solid #CBD5E1;padding:7px;text-align:center;">ĐVT</th>
              <th style="border:1px solid #CBD5E1;padding:7px;text-align:right;">SL</th>
              <th style="border:1px solid #CBD5E1;padding:7px;text-align:right;">Đơn giá</th>
              <th style="border:1px solid #CBD5E1;padding:7px;text-align:right;">Thành tiền</th>
            </tr>
          </thead>
          <tbody>
            ${voucher.items
              .map(
                (item, idx) => `
              <tr>
                <td style="border:1px solid #CBD5E1;padding:7px;text-align:center;">${idx + 1}</td>
                <td style="border:1px solid #CBD5E1;padding:7px;">${item.description}</td>
                <td style="border:1px solid #CBD5E1;padding:7px;text-align:center;">${item.unit}</td>
                <td style="border:1px solid #CBD5E1;padding:7px;text-align:right;">${item.quantity}</td>
                <td style="border:1px solid #CBD5E1;padding:7px;text-align:right;">${formatVnd(item.unitPrice)}</td>
                <td style="border:1px solid #CBD5E1;padding:7px;text-align:right;font-weight:600;">${formatVnd(item.quantity * item.unitPrice)}</td>
              </tr>`
              )
              .join('')}
          </tbody>
        </table>
        <div style="margin-top:14px;text-align:right;font-size:13px;line-height:1.8;">
          <div>Tạm tính: <strong>${formatVnd(invoiceTotals.subtotal)}</strong></div>
          ${invoiceTotals.discount > 0 ? `<div>Chiết khấu: <strong>-${formatVnd(invoiceTotals.discount)}</strong></div>` : ''}
          <div>Thuế VAT (${voucher.vatPercent}%): <strong>${formatVnd(invoiceTotals.vatAmount)}</strong></div>
          <div style="font-size:16px;color:#007A6E;margin-top:4px;">Tổng thanh toán: <strong>${formatVnd(invoiceTotals.grandTotal)}</strong></div>
        </div>
        <p style="margin-top:10px;font-size:13px;font-style:italic;"><strong>Số tiền viết bằng chữ:</strong> ${invoiceTotals.amountInWords}</p>
      `
        : `
        <div style="font-size:13.5px;line-height:2;">
          <div><strong>${voucher.type === 'receipt' ? 'Họ và tên người nộp tiền' : 'Họ và tên người nhận tiền'}:</strong> ${voucher.counterpartyName}</div>
          <div><strong>Địa chỉ:</strong> ${voucher.counterpartyAddress}</div>
          <div><strong>${voucher.type === 'receipt' ? 'Lý do nộp' : 'Lý do chi'}:</strong> ${voucher.reason}</div>
          <div><strong>Số tiền:</strong> <span style="font-size:16px;font-weight:700;color:#007A6E;">${formatVnd(voucher.directAmount)}</span></div>
          <div><strong>Viết bằng chữ:</strong> <em>${activeAmountWords}</em></div>
          <div><strong>Hình thức thanh toán:</strong> ${voucher.paymentMethod}</div>
          <div><strong>Kèm theo:</strong> ${voucher.attachments}</div>
        </div>
      `;

    const signatures =
      voucher.type === 'invoice'
        ? [
            ['Người mua hàng', voucher.counterpartyName],
            ['Người lập hóa đơn', voucher.creatorName],
            ['Thủ trưởng đơn vị', voucher.directorName],
          ]
        : [
            ['Giám đốc', voucher.directorName],
            ['Kế toán trưởng', voucher.accountantName],
            [voucher.type === 'receipt' ? 'Người nộp tiền' : 'Người nhận tiền', voucher.counterpartyName],
            ['Người lập phiếu', voucher.creatorName],
            ['Thủ quỹ', voucher.cashierName],
          ];

    const html = `
      <div style="width:210mm;min-height:148mm;padding:16mm 18mm;font-family:'Be Vietnam Pro',Arial,sans-serif;color:#111827;background:#fff;box-sizing:border-box;">
        <div style="display:flex;justify-content:space-between;border-bottom:2px solid #009E8F;padding-bottom:10px;margin-bottom:16px;">
          <div>
            <div style="font-weight:700;font-size:14px;">${voucher.companyName}</div>
            <div style="font-size:11.5px;color:#475569;margin-top:3px;">${voucher.companyAddress}</div>
            <div style="font-size:11.5px;color:#475569;">MST: ${voucher.companyTaxCode} · ĐT: ${voucher.companyPhone}</div>
          </div>
          <div style="text-align:right;">
            <div style="font-weight:700;font-size:12px;">${formRef}</div>
            <div style="font-size:11.5px;color:#475569;margin-top:3px;">Số: ${voucher.code}</div>
            <div style="font-size:11.5px;color:#475569;">Ngày: ${voucher.date}</div>
          </div>
        </div>
        <h1 style="text-align:center;font-size:20px;font-weight:700;margin:8px 0 18px;">${title}</h1>
        ${bodyHtml}
        <div style="display:grid;grid-template-columns:repeat(${signatures.length},1fr);gap:10px;margin-top:32px;text-align:center;">
          ${signatures
            .map(
              ([role, name]) => `
            <div>
              <div style="font-weight:700;font-size:12px;">${role}</div>
              <div style="font-size:11px;font-style:italic;color:#64748B;">(Ký, họ tên)</div>
              <div style="margin-top:54px;font-size:12px;font-weight:600;">${name}</div>
            </div>`
            )
            .join('')}
        </div>
      </div>
    `;
    onPrintHtml(html);
  };

  const voucherTabs: Array<{ id: VoucherType; label: string }> = [
    { id: 'invoice', label: 'Hoá đơn' },
    { id: 'receipt', label: 'Phiếu thu' },
    { id: 'payment', label: 'Phiếu chi' },
  ];

  return (
    <div className="mx-auto max-w-7xl space-y-2.5 px-2.5 py-2.5 sm:space-y-4 sm:px-5 sm:py-4 lg:space-y-5 lg:px-8 lg:py-5">
      {/* Compact Header & Voucher Type Tabs */}
      <div className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between sm:gap-3">
        <h1 className="hidden text-xl font-bold tracking-tight text-[#152B30] lg:block dark:text-[#EBF7F5]">
          Hoá Đơn & Phiếu Thu Chi
        </h1>

        <div
          role="tablist"
          aria-label="Loại chứng từ"
          className="grid w-full grid-cols-3 gap-0.5 rounded-lg border border-[#DCE7E6] bg-white p-0.5 sm:inline-flex sm:w-auto sm:gap-1 sm:rounded-xl sm:p-1 dark:border-[#1E353A] dark:bg-[#101F23]"
        >
          {voucherTabs.map((tab) => (
            <button
              key={tab.id}
              type="button"
              role="tab"
              aria-selected={voucher.type === tab.id}
              onClick={() => switchVoucherType(tab.id)}
              className={`min-h-[32px] rounded-md px-2.5 text-xs font-semibold transition-colors whitespace-nowrap sm:min-h-[36px] sm:rounded-lg sm:px-3 ${
                voucher.type === tab.id
                  ? 'bg-[#009E8F] text-white'
                  : 'text-[#526C72] hover:text-[#152B30] dark:text-[#93B0B5]'
              }`}
            >
              {tab.label}
            </button>
          ))}
        </div>
      </div>

      {errorMessage && (
        <div role="alert" className="rounded-lg border border-[#DC3545]/40 bg-[#DC3545]/10 px-3 py-2 text-xs font-medium text-[#DC3545] sm:rounded-xl sm:px-3.5">
          {errorMessage}
        </div>
      )}
      {statusMessage && !errorMessage && (
        <div role="status" className="rounded-lg border border-[#009E8F]/30 bg-[#EBF5F3] px-3 py-1.5 text-xs text-[#152B30] sm:rounded-xl sm:px-3.5 sm:py-2 dark:border-[#22D7BE]/30 dark:bg-[#14292E] dark:text-[#EBF7F5]">
          {statusMessage}
        </div>
      )}

      {/* Mobile View Toggle + Live Total */}
      <div className="space-y-1.5 xl:hidden">
        <div className="grid grid-cols-2 gap-0.5 rounded-lg border border-[#DCE7E6] bg-white p-0.5 dark:border-[#1E353A] dark:bg-[#101F23]">
          <button
            type="button"
            onClick={() => setMobilePane('edit')}
            className={`min-h-[32px] rounded-md text-xs font-semibold transition-colors whitespace-nowrap ${
              mobilePane === 'edit'
                ? 'bg-[#009E8F] text-white'
                : 'text-[#526C72] dark:text-[#93B0B5]'
            }`}
          >
            Nhập chứng từ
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
        <div className="flex items-center justify-between rounded-lg bg-[#EBF5F3] px-3 py-1.5 text-xs dark:bg-[#14292E]">
          <span className="font-medium text-[#314A50] dark:text-[#B9D0D4]">Tổng tiền</span>
          <span className="font-mono-num text-xs font-bold text-[#007A6E] sm:text-sm dark:text-[#22D7BE]">
            {formatVnd(activeAmount)}
          </span>
        </div>
      </div>

      {/* Main Split Workspace */}
      <div className="grid grid-cols-1 gap-3.5 xl:grid-cols-[440px_minmax(0,1fr)] xl:gap-5">
        {/* Left: Form Inputs */}
        <section
          className={`${
            mobilePane === 'edit' ? 'block' : 'hidden xl:block'
          } min-w-0 space-y-3 rounded-xl border border-[#DCE7E6] bg-white p-3 sm:rounded-2xl sm:space-y-3.5 sm:p-4 dark:border-[#1E353A] dark:bg-[#101F23]`}
        >
          <div className="flex items-center justify-between gap-2 border-b border-[#E6EFEF] pb-2 dark:border-[#1B3136]">
            <div className="flex min-w-0 items-center gap-1.5">
              <Receipt className="h-4 w-4 shrink-0 text-[#009E8F]" aria-hidden="true" />
              <h2 className="truncate text-xs font-bold text-[#152B30] sm:text-sm dark:text-[#EBF7F5]">
                Thông tin chứng từ
              </h2>
            </div>
            <div className="flex shrink-0 items-center gap-1">
              <button
                type="button"
                onClick={handleCreateNew}
                className="inline-flex min-h-[30px] items-center gap-1 rounded-lg border border-[#DCE7E6] px-2 text-xs font-semibold hover:bg-[#F6F9F9] whitespace-nowrap shrink-0 sm:min-h-[34px] sm:px-2.5 dark:border-[#1E353A] dark:hover:bg-[#172D32]"
              >
                <FilePlus2 className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                <span>Mới</span>
              </button>
              <button
                type="button"
                onClick={handleSave}
                className="inline-flex min-h-[30px] items-center gap-1 rounded-lg bg-[#009E8F] px-2.5 text-xs font-semibold text-white hover:bg-[#008679] whitespace-nowrap shrink-0 sm:min-h-[34px] sm:px-3"
              >
                <Save className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                <span>Lưu</span>
              </button>
            </div>
          </div>

          <div className="grid grid-cols-2 gap-2 sm:gap-2.5">
            <label className="block">
              <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                Số chứng từ
              </span>
              <input
                type="text"
                value={voucher.code}
                onChange={(e) => updateVoucher({ code: e.target.value })}
                className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 font-mono-num text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
              />
            </label>
            <label className="block">
              <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                Ngày lập
              </span>
              <input
                type="date"
                value={voucher.date}
                onChange={(e) => updateVoucher({ date: e.target.value })}
                className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 font-mono-num text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
              />
            </label>

            <label className="col-span-2 block">
              <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                Đơn vị phát hành
              </span>
              <input
                type="text"
                value={voucher.companyName}
                onChange={(e) => updateVoucher({ companyName: e.target.value })}
                className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
              />
            </label>

            <label className="col-span-2 block">
              <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                {voucher.type === 'invoice'
                  ? 'Tên khách hàng / Đơn vị mua'
                  : voucher.type === 'receipt'
                    ? 'Họ tên người nộp tiền'
                    : 'Họ tên người nhận tiền'}
              </span>
              <input
                type="text"
                value={voucher.counterpartyName}
                onChange={(e) => updateVoucher({ counterpartyName: e.target.value })}
                className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
              />
            </label>

            <label className="col-span-2 block">
              <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                Địa chỉ
              </span>
              <input
                type="text"
                value={voucher.counterpartyAddress}
                onChange={(e) => updateVoucher({ counterpartyAddress: e.target.value })}
                className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
              />
            </label>

            <label className="block">
              <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                Thanh toán
              </span>
              <select
                value={voucher.paymentMethod}
                onChange={(e) =>
                  updateVoucher({ paymentMethod: e.target.value as VoucherRecord['paymentMethod'] })
                }
                className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2 text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
              >
                <option value="Tiền mặt">Tiền mặt</option>
                <option value="Chuyển khoản">Chuyển khoản</option>
                <option value="Quẹt thẻ">Quẹt thẻ</option>
              </select>
            </label>

            <label className="block">
              <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                Số điện thoại
              </span>
              <input
                type="text"
                value={voucher.counterpartyPhone}
                onChange={(e) => updateVoucher({ counterpartyPhone: e.target.value })}
                className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 font-mono-num text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
              />
            </label>
          </div>

          {/* Invoice Line Items OR Direct Receipt/Payment Amount */}
          {voucher.type === 'invoice' ? (
            <div className="space-y-2 border-t border-[#E6EFEF] pt-2.5 dark:border-[#1B3136]">
              <div className="flex items-center justify-between">
                <span className="text-[11px] font-bold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                  Danh mục hàng hóa / dịch vụ ({voucher.items.length})
                </span>
                <button
                  type="button"
                  onClick={handleAddLineItem}
                  className="inline-flex min-h-[28px] items-center gap-1 rounded-lg bg-[#EBF5F3] px-2 text-[11px] font-semibold text-[#007A6E] hover:bg-[#DCEFED] sm:min-h-[32px] sm:px-2.5 sm:text-xs whitespace-nowrap dark:bg-[#172D32] dark:text-[#22D7BE]"
                >
                  <Plus className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Thêm dòng</span>
                </button>
              </div>

              <div className="space-y-1.5">
                {voucher.items.map((item, idx) => (
                  <div
                    key={item.id}
                    className="space-y-1.5 rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-2 sm:rounded-xl sm:p-2.5 dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                  >
                    <div className="flex items-center gap-2">
                      <span className="font-mono-num text-xs font-bold text-[#526C72]">
                        {idx + 1}.
                      </span>
                      <input
                        type="text"
                        value={item.description}
                        onChange={(e) => handleUpdateItem(item.id, { description: e.target.value })}
                        aria-label={`Tên hàng hóa dòng ${idx + 1}`}
                        className="flex-1 rounded-lg border border-[#DCE7E6] bg-white px-2.5 py-1.5 text-xs dark:border-[#1E353A] dark:bg-[#101F23]"
                      />
                      <button
                        type="button"
                        onClick={() => handleDeleteItem(item.id)}
                        aria-label={`Xóa dòng ${item.description}`}
                        className="rounded p-1 text-[#526C72] hover:text-[#DC3545]"
                      >
                        <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    </div>
                    <div className="grid grid-cols-3 gap-2">
                      <input
                        type="text"
                        value={item.unit}
                        onChange={(e) => handleUpdateItem(item.id, { unit: e.target.value })}
                        placeholder="ĐVT"
                        aria-label={`Đơn vị tính dòng ${idx + 1}`}
                        className="rounded-lg border border-[#DCE7E6] bg-white px-2 py-1.5 text-xs dark:border-[#1E353A] dark:bg-[#101F23]"
                      />
                      <input
                        type="number"
                        min={0}
                        value={item.quantity}
                        onChange={(e) =>
                          handleUpdateItem(item.id, { quantity: Number(e.target.value) || 0 })
                        }
                        aria-label={`Số lượng dòng ${idx + 1}`}
                        className="rounded-lg border border-[#DCE7E6] bg-white px-2 py-1.5 font-mono-num text-xs dark:border-[#1E353A] dark:bg-[#101F23]"
                      />
                      <input
                        type="number"
                        min={0}
                        step={1000}
                        value={item.unitPrice}
                        onChange={(e) =>
                          handleUpdateItem(item.id, { unitPrice: Number(e.target.value) || 0 })
                        }
                        aria-label={`Đơn giá dòng ${idx + 1}`}
                        className="rounded-lg border border-[#DCE7E6] bg-white px-2 py-1.5 font-mono-num text-xs dark:border-[#1E353A] dark:bg-[#101F23]"
                      />
                    </div>
                  </div>
                ))}
              </div>

              <div className="grid grid-cols-2 gap-2 pt-1 sm:gap-3">
                <label className="block">
                  <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                    Thuế VAT (%)
                  </span>
                  <select
                    value={voucher.vatPercent}
                    onChange={(e) => updateVoucher({ vatPercent: Number(e.target.value) })}
                    className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2 font-mono-num text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                  >
                    <option value={0}>0% (Không chịu thuế)</option>
                    <option value={5}>5%</option>
                    <option value={8}>8%</option>
                    <option value={10}>10%</option>
                  </select>
                </label>
                <label className="block">
                  <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                    Chiết khấu (VNĐ)
                  </span>
                  <input
                    type="number"
                    min={0}
                    step={10000}
                    value={voucher.discountAmount}
                    onChange={(e) =>
                      updateVoucher({ discountAmount: Math.max(0, Number(e.target.value) || 0) })
                    }
                    className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 font-mono-num text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                  />
                </label>
              </div>
            </div>
          ) : (
            <div className="space-y-2 border-t border-[#E6EFEF] pt-2.5 dark:border-[#1B3136]">
              <label className="block">
                <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                  Số tiền (VNĐ)
                </span>
                <input
                  type="number"
                  min={0}
                  step={10000}
                  value={voucher.directAmount}
                  onChange={(e) =>
                    updateVoucher({ directAmount: Math.max(0, Number(e.target.value) || 0) })
                  }
                  className="mt-1 h-9 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 font-mono-num text-sm font-bold text-[#007A6E] sm:h-10 sm:rounded-xl sm:px-3 sm:text-base dark:border-[#1E353A] dark:bg-[#0D1A1E] dark:text-[#22D7BE]"
                />
              </label>
              <label className="block">
                <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                  {voucher.type === 'receipt' ? 'Lý do nộp tiền' : 'Lý do chi tiền'}
                </span>
                <textarea
                  rows={2}
                  value={voucher.reason}
                  onChange={(e) => updateVoucher({ reason: e.target.value })}
                  className="mt-1 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] p-2 text-xs sm:rounded-xl sm:p-2.5 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                />
              </label>
              <label className="block">
                <span className="text-[11px] font-semibold text-[#314A50] sm:text-xs dark:text-[#B9D0D4]">
                  Kèm theo chứng từ gốc
                </span>
                <input
                  type="text"
                  value={voucher.attachments}
                  onChange={(e) => updateVoucher({ attachments: e.target.value })}
                  className="mt-1 h-8 w-full rounded-lg border border-[#DCE7E6] bg-[#F6F9F9] px-2.5 text-xs sm:h-9 sm:rounded-xl sm:px-3 sm:text-sm dark:border-[#1E353A] dark:bg-[#0D1A1E]"
                />
              </label>
            </div>
          )}

          {/* Saved Vouchers History */}
          {savedVouchers.length > 0 && (
            <div className="border-t border-[#E6EFEF] pt-3 dark:border-[#1B3136]">
              <h3 className="text-xs font-bold text-[#526C72] dark:text-[#93B0B5]">
                Chứng từ đã lưu ({savedVouchers.length})
              </h3>
              <ul className="mt-2 max-h-44 space-y-1.5 overflow-y-auto">
                {savedVouchers.map((saved) => (
                  <li
                    key={saved.id}
                    className="flex items-center justify-between gap-2 rounded-lg border border-[#DCE7E6] px-3 py-2 text-xs dark:border-[#1E353A]"
                  >
                    <button
                      type="button"
                      onClick={() => {
                        setVoucher(saved);
                        setStatusMessage(`Đã nạp lại chứng từ ${saved.code}.`);
                      }}
                      className="min-w-0 flex-1 truncate text-left font-semibold hover:text-[#009E8F]"
                    >
                      {saved.code} · {saved.counterpartyName}
                    </button>
                    <div className="flex items-center gap-1 shrink-0">
                      <button
                        type="button"
                        onClick={() => {
                          setVoucher({
                            ...saved,
                            id: `${saved.type}-${Date.now()}`,
                            code: `${saved.code}-COPY`,
                          });
                          setStatusMessage(`Đã nhân bản ${saved.code}.`);
                        }}
                        aria-label={`Nhân bản ${saved.code}`}
                        className="rounded p-1 text-[#526C72] hover:text-[#009E8F]"
                      >
                        <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                      <button
                        type="button"
                        onClick={() => onDeleteVoucher(saved.id)}
                        aria-label={`Xóa chứng từ ${saved.code}`}
                        className="rounded p-1 text-[#526C72] hover:text-[#DC3545]"
                      >
                        <Trash2 className="h-3.5 w-3.5" aria-hidden="true" />
                      </button>
                    </div>
                  </li>
                ))}
              </ul>
            </div>
          )}
        </section>

        {/* Right: Live Printable Sheet Preview */}
        <section
          className={`${
            mobilePane === 'preview' ? 'block' : 'hidden xl:block'
          } min-w-0 space-y-3`}
        >
          <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-[#DCE7E6] bg-white px-2.5 py-2 sm:rounded-2xl sm:px-3.5 sm:py-2.5 dark:border-[#1E353A] dark:bg-[#101F23]">
            <span className="hidden text-xs font-semibold text-[#526C72] sm:inline dark:text-[#93B0B5]">
              Bản in chứng từ
            </span>
            <div className="grid w-full grid-cols-3 gap-1.5 sm:flex sm:w-auto sm:items-center">
              <button
                type="button"
                onClick={handleExportPdf}
                className="inline-flex min-h-[34px] items-center justify-center gap-1 rounded-lg bg-[#009E8F] px-2.5 text-xs font-semibold text-white hover:bg-[#008679] sm:min-h-[36px] sm:gap-1.5 sm:px-3 whitespace-nowrap"
              >
                <Download className="h-3.5 w-3.5" aria-hidden="true" />
                <span>PDF</span>
              </button>
              <button
                type="button"
                onClick={handleExportExcel}
                className="inline-flex min-h-[34px] items-center justify-center gap-1 rounded-lg border border-[#DCE7E6] px-2.5 text-xs font-semibold hover:bg-[#EBF5F3] sm:min-h-[36px] sm:gap-1.5 sm:px-3 whitespace-nowrap dark:border-[#1E353A] dark:hover:bg-[#172D32]"
              >
                <FileSpreadsheet className="h-3.5 w-3.5 text-[#009E8F]" aria-hidden="true" />
                <span>Excel</span>
              </button>
              <button
                type="button"
                onClick={handlePrint}
                className="inline-flex min-h-[34px] items-center justify-center gap-1 rounded-lg border border-[#DCE7E6] px-2.5 text-xs font-semibold hover:bg-[#EBF5F3] sm:min-h-[36px] sm:gap-1.5 sm:px-3 whitespace-nowrap dark:border-[#1E353A] dark:hover:bg-[#172D32]"
              >
                <Printer className="h-3.5 w-3.5" aria-hidden="true" />
                <span>In</span>
              </button>
            </div>
          </div>

          <PaperPreviewViewport
            paper={voucher.type === 'invoice' ? A4_PAPER_PX : A5_LANDSCAPE_PAPER_PX}
            showPageBreaks={voucher.type === 'invoice'}
            paperLabel={
              voucher.type === 'invoice' ? 'A4 (210×297 mm)' : 'A5 ngang (210×148 mm)'
            }
          >
            <article
              data-testid="voucher-preview-sheet"
              style={{
                width: `${A4_PAPER_PX.widthPx}px`,
                minHeight: `${
                  voucher.type === 'invoice'
                    ? A4_PAPER_PX.heightPx
                    : A5_LANDSCAPE_PAPER_PX.heightPx
                }px`,
                boxSizing: 'border-box',
              }}
              className="bg-white p-12 text-[#111827]"
            >
              {/* Sheet Header — locked 2 columns */}
              <div className="flex items-start justify-between gap-6 border-b-2 border-[#009E8F] pb-4">
                <div className="min-w-0 flex-1">
                  <div className="text-sm font-bold uppercase text-[#152B30]">
                    {voucher.companyName}
                  </div>
                  <div className="mt-0.5 text-xs text-[#475569]">{voucher.companyAddress}</div>
                  <div className="mt-0.5 font-mono-num text-xs text-[#475569]">
                    MST: {voucher.companyTaxCode} · ĐT: {voucher.companyPhone}
                  </div>
                </div>
                <div className="shrink-0 text-right">
                  <div className="text-xs font-bold text-[#152B30]">
                    {voucher.type === 'receipt'
                      ? 'Mẫu số 01 - TT'
                      : voucher.type === 'payment'
                        ? 'Mẫu số 02 - TT'
                        : 'Hóa đơn bán hàng'}
                  </div>
                  <div className="mt-0.5 font-mono-num text-xs text-[#475569]">
                    Số: {voucher.code}
                  </div>
                  <div className="font-mono-num text-xs text-[#475569]">
                    Ngày: {voucher.date}
                  </div>
                </div>
              </div>

              {/* Title */}
              <h2 className="mt-6 text-center text-2xl font-bold tracking-tight text-[#152B30]">
                {voucher.type === 'invoice'
                  ? 'HÓA ĐƠN BÁN HÀNG'
                  : voucher.type === 'receipt'
                    ? 'PHIẾU THU'
                    : 'PHIẾU CHI'}
              </h2>

              {/* Body */}
              {voucher.type === 'invoice' ? (
                <div className="mt-5 space-y-4">
                  <div className="space-y-1 text-xs text-[#1E293B]">
                    <div>
                      <strong>Khách hàng:</strong> {voucher.counterpartyName}
                    </div>
                    <div>
                      <strong>Địa chỉ:</strong> {voucher.counterpartyAddress} ·{' '}
                      <strong>SĐT:</strong>{' '}
                      <span className="font-mono-num">{voucher.counterpartyPhone}</span>
                    </div>
                    <div>
                      <strong>Thanh toán:</strong> {voucher.paymentMethod}
                    </div>
                  </div>

                  <table className="w-full border-collapse text-xs">
                    <thead>
                      <tr className="bg-[#EBF5F3] text-[#152B30]">
                        <th className="w-12 border border-[#CBD5E1] px-2.5 py-2 text-center">STT</th>
                        <th className="border border-[#CBD5E1] px-2.5 py-2 text-left">
                          Hàng hóa / Dịch vụ
                        </th>
                        <th className="w-16 border border-[#CBD5E1] px-2.5 py-2 text-center">ĐVT</th>
                        <th className="w-14 border border-[#CBD5E1] px-2.5 py-2 text-right">SL</th>
                        <th className="w-28 border border-[#CBD5E1] px-2.5 py-2 text-right">Đơn giá</th>
                        <th className="w-32 border border-[#CBD5E1] px-2.5 py-2 text-right">
                          Thành tiền
                        </th>
                      </tr>
                    </thead>
                    <tbody>
                      {voucher.items.map((item, idx) => (
                        <tr key={item.id}>
                          <td className="border border-[#CBD5E1] px-2.5 py-2 text-center font-mono-num">
                            {idx + 1}
                          </td>
                          <td className="border border-[#CBD5E1] px-2.5 py-2">
                            {item.description}
                          </td>
                          <td className="border border-[#CBD5E1] px-2.5 py-2 text-center">
                            {item.unit}
                          </td>
                          <td className="border border-[#CBD5E1] px-2.5 py-2 text-right font-mono-num">
                            {item.quantity}
                          </td>
                          <td className="border border-[#CBD5E1] px-2.5 py-2 text-right font-mono-num">
                            {formatVnd(item.unitPrice)}
                          </td>
                          <td className="border border-[#CBD5E1] px-2.5 py-2 text-right font-mono-num font-semibold">
                            {formatVnd(item.quantity * item.unitPrice)}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>

                  <div className="flex flex-col items-end space-y-1 text-xs">
                    <div>
                      Tạm tính:{' '}
                      <strong className="font-mono-num">{formatVnd(invoiceTotals.subtotal)}</strong>
                    </div>
                    {invoiceTotals.discount > 0 && (
                      <div>
                        Chiết khấu:{' '}
                        <strong className="font-mono-num">
                          -{formatVnd(invoiceTotals.discount)}
                        </strong>
                      </div>
                    )}
                    <div>
                      Thuế VAT ({voucher.vatPercent}%):{' '}
                      <strong className="font-mono-num">{formatVnd(invoiceTotals.vatAmount)}</strong>
                    </div>
                    <div className="pt-1 text-base font-bold text-[#007A6E]">
                      Tổng thanh toán:{' '}
                      <span className="font-mono-num">{formatVnd(activeAmount)}</span>
                    </div>
                  </div>
                </div>
              ) : (
                <div className="mt-6 space-y-2.5 text-sm text-[#1E293B]">
                  <div>
                    <strong>
                      {voucher.type === 'receipt'
                        ? 'Họ và tên người nộp tiền:'
                        : 'Họ và tên người nhận tiền:'}
                    </strong>{' '}
                    {voucher.counterpartyName}
                  </div>
                  <div>
                    <strong>Địa chỉ:</strong> {voucher.counterpartyAddress}
                  </div>
                  <div>
                    <strong>{voucher.type === 'receipt' ? 'Lý do nộp:' : 'Lý do chi:'}</strong>{' '}
                    {voucher.reason}
                  </div>
                  <div className="flex items-baseline gap-2">
                    <strong>Số tiền:</strong>
                    <span className="font-mono-num text-lg font-bold text-[#007A6E]">
                      {formatVnd(activeAmount)}
                    </span>
                  </div>
                  <div>
                    <strong>Hình thức:</strong> {voucher.paymentMethod} ·{' '}
                    <strong>Kèm theo:</strong> {voucher.attachments}
                  </div>
                </div>
              )}

              {/* Automatic Vietnamese Amount in Words */}
              <div className="mt-4 rounded-lg bg-[#F6F9F9] px-3.5 py-2.5 text-xs text-[#152B30]">
                <strong>Viết bằng chữ:</strong>{' '}
                <em data-testid="voucher-amount-words">{activeAmountWords}</em>
              </div>

              {/* Signature Block — ALWAYS locked 3-col (Invoice) or 5-col (Receipt/Payment) */}
              <div
                data-testid="voucher-signature-grid"
                className={`mt-8 grid gap-3 text-center text-xs ${
                  voucher.type === 'invoice' ? 'grid-cols-3' : 'grid-cols-5'
                }`}
              >
                {(voucher.type === 'invoice'
                  ? [
                      ['Người mua hàng', voucher.counterpartyName],
                      ['Người lập', voucher.creatorName],
                      ['Thủ trưởng đơn vị', voucher.directorName],
                    ]
                  : [
                      ['Giám đốc', voucher.directorName],
                      ['Kế toán trưởng', voucher.accountantName],
                      [
                        voucher.type === 'receipt' ? 'Người nộp tiền' : 'Người nhận tiền',
                        voucher.counterpartyName,
                      ],
                      ['Người lập', voucher.creatorName],
                      ['Thủ quỹ', voucher.cashierName],
                    ]
                ).map(([role, name]) => (
                  <div key={role} className="flex flex-col items-center justify-between">
                    <div>
                      <div className="whitespace-nowrap font-bold text-[#152B30]">{role}</div>
                      <div className="mt-0.5 text-[11px] italic text-[#64748B]">(Ký, họ tên)</div>
                    </div>
                    <div
                      className="mt-12 w-full truncate px-1 font-semibold text-[#152B30]"
                      title={name}
                    >
                      {name}
                    </div>
                  </div>
                ))}
              </div>
            </article>
          </PaperPreviewViewport>
        </section>
      </div>
    </div>
  );
};
