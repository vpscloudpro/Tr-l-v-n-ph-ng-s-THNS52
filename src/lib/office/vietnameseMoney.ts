import type { InvoiceLineItem } from '../../types/office';

const DIGITS = ['không', 'một', 'hai', 'ba', 'bốn', 'năm', 'sáu', 'bảy', 'tám', 'chín'];
const SCALES = ['', 'nghìn', 'triệu', 'tỷ', 'nghìn tỷ', 'triệu tỷ'];

function readThreeDigits(num: number, showZeroHundred: boolean): string {
  const hundred = Math.floor(num / 100);
  const ten = Math.floor((num % 100) / 10);
  const unit = num % 10;
  const parts: string[] = [];

  if (hundred > 0 || showZeroHundred) {
    parts.push(`${DIGITS[hundred]} trăm`);
  }

  if (ten > 1) {
    parts.push(`${DIGITS[ten]} mươi`);
    if (unit === 1) {
      parts.push('mốt');
    } else if (unit === 4) {
      parts.push('tư');
    } else if (unit === 5) {
      parts.push('lăm');
    } else if (unit > 0) {
      parts.push(DIGITS[unit]);
    }
  } else if (ten === 1) {
    parts.push('mười');
    if (unit === 5) {
      parts.push('lăm');
    } else if (unit > 0) {
      parts.push(DIGITS[unit]);
    }
  } else if (unit > 0) {
    if (hundred > 0 || showZeroHundred) {
      parts.push('linh');
    }
    parts.push(DIGITS[unit]);
  }

  return parts.join(' ').trim();
}

/**
 * Converts a non-negative VND integer amount into standard Vietnamese accounting words.
 * Example: 1250000 -> "Một triệu hai trăm năm mươi nghìn đồng chẵn"
 */
export function numberToVietnameseWords(rawAmount: number): string {
  if (!Number.isFinite(rawAmount)) return 'Không đồng';
  const isNegative = rawAmount < 0;
  const rounded = Math.round(Math.abs(rawAmount));

  if (rounded === 0) {
    return 'Không đồng';
  }

  const groups: number[] = [];
  let remaining = rounded;
  while (remaining > 0) {
    groups.push(remaining % 1000);
    remaining = Math.floor(remaining / 1000);
  }

  const segments: string[] = [];
  for (let i = groups.length - 1; i >= 0; i--) {
    const groupVal = groups[i];
    if (groupVal === 0) continue;
    const hasHigherGroup = i < groups.length - 1;
    const text = readThreeDigits(groupVal, hasHigherGroup);
    const scale = SCALES[i] ?? '';
    segments.push(scale ? `${text} ${scale}` : text);
  }

  const joined = segments.join(' ').replace(/\s+/g, ' ').trim();
  const prefixed = isNegative ? `Âm ${joined}` : joined;
  const capitalized = prefixed.charAt(0).toUpperCase() + prefixed.slice(1);
  return `${capitalized} đồng chẵn`;
}

export function formatVnd(amount: number): string {
  const safe = Number.isFinite(amount) ? Math.round(amount) : 0;
  return `${new Intl.NumberFormat('vi-VN').format(safe)} ₫`;
}

export interface InvoiceTotals {
  subtotal: number;
  discount: number;
  taxableBase: number;
  vatAmount: number;
  grandTotal: number;
  amountInWords: string;
}

export function calculateInvoiceTotals(
  items: InvoiceLineItem[],
  vatPercent: number,
  discountAmount: number
): InvoiceTotals {
  const subtotal = items.reduce((sum, item) => {
    const qty = Number.isFinite(item.quantity) ? Math.max(0, item.quantity) : 0;
    const price = Number.isFinite(item.unitPrice) ? Math.max(0, item.unitPrice) : 0;
    return sum + Math.round(qty * price);
  }, 0);

  const safeDiscount = Number.isFinite(discountAmount)
    ? Math.min(subtotal, Math.max(0, Math.round(discountAmount)))
    : 0;
  const taxableBase = Math.max(0, subtotal - safeDiscount);
  const safeVat = Number.isFinite(vatPercent) ? Math.max(0, Math.min(100, vatPercent)) : 0;
  const vatAmount = Math.round((taxableBase * safeVat) / 100);
  const grandTotal = taxableBase + vatAmount;

  return {
    subtotal,
    discount: safeDiscount,
    taxableBase,
    vatAmount,
    grandTotal,
    amountInWords: numberToVietnameseWords(grandTotal),
  };
}
