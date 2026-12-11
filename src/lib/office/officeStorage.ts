import type {
  CertificateDesignRecord,
  InvitationDesignRecord,
  SavedDocumentDraft,
  SavedScanBatch,
  VoucherRecord,
} from '../../types/office';

const KEYS = {
  vouchers: 'office_thns52_vouchers_v1',
  documents: 'office_thns52_documents_v1',
  scans: 'office_thns52_scans_v1',
  invitations: 'office_thns52_invitations_v1',
  certificates: 'office_thns52_certificates_v1',
} as const;

function safeRead<T>(key: string, fallback: T): T {
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return fallback;
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

function safeWrite<T>(key: string, value: T): void {
  try {
    localStorage.setItem(key, JSON.stringify(value));
  } catch {
    // Ignore quota overflow silently
  }
}

export function createDefaultVoucher(type: VoucherRecord['type'] = 'invoice'): VoucherRecord {
  const today = new Date().toISOString().slice(0, 10);
  const prefix = type === 'invoice' ? 'HD' : type === 'receipt' ? 'PT' : 'PC';
  return {
    id: `${prefix.toLowerCase()}-${Date.now()}`,
    type,
    code: `${prefix}-2026-001`,
    date: today,
    companyName: 'CÔNG TY TNHH GIẢI PHÁP VĂN PHÒNG THNS52',
    companyAddress: 'Tầng 5, Số 52 Đường Nguyễn Trãi, Quận 1, TP. Hồ Chí Minh',
    companyTaxCode: '0316852490',
    companyPhone: '028 3824 5252',
    counterpartyName:
      type === 'invoice'
        ? 'Công ty Cổ phần Thương mại Minh Long'
        : type === 'receipt'
          ? 'Nguyễn Hoàng Nam'
          : 'Trần Thị Thu Thảo',
    counterpartyAddress: 'Số 18 Lê Lợi, Quận 1, TP. Hồ Chí Minh',
    counterpartyPhone: '0908 456 789',
    reason:
      type === 'receipt'
        ? 'Thu tiền dịch vụ thiết kế và in ấn hồ sơ tháng 11/2026'
        : 'Chi tạm ứng mua văn phòng phẩm và thiết bị in ấn',
    attachments: '01 chứng từ gốc đính kèm',
    paymentMethod: 'Chuyển khoản',
    items: [
      {
        id: 'item-1',
        description: 'Gói dịch vụ xử lý & số hóa tài liệu văn phòng',
        unit: 'Gói',
        quantity: 1,
        unitPrice: 1850000,
      },
      {
        id: 'item-2',
        description: 'Giấy in ảnh & giấy A4 định lượng 80gsm',
        unit: 'Ram',
        quantity: 5,
        unitPrice: 95000,
      },
    ],
    directAmount: 2500000,
    vatPercent: 8,
    discountAmount: 0,
    directorName: 'Lê Minh Khang',
    accountantName: 'Phạm Thị Ngọc Anh',
    creatorName: 'Nguyễn Thanh Tùng',
    cashierName: 'Võ Thị Mỹ Linh',
    updatedAt: Date.now(),
  };
}

export function loadSavedVouchers(): VoucherRecord[] {
  return safeRead<VoucherRecord[]>(KEYS.vouchers, []);
}

export function saveVoucherRecord(record: VoucherRecord): VoucherRecord[] {
  const existing = loadSavedVouchers();
  const idx = existing.findIndex((v) => v.id === record.id);
  const stamped = { ...record, updatedAt: Date.now() };
  const next =
    idx >= 0
      ? [stamped, ...existing.filter((v) => v.id !== record.id)]
      : [stamped, ...existing];
  const trimmed = next.slice(0, 30);
  safeWrite(KEYS.vouchers, trimmed);
  return trimmed;
}

export function deleteVoucherRecord(id: string): VoucherRecord[] {
  const next = loadSavedVouchers().filter((v) => v.id !== id);
  safeWrite(KEYS.vouchers, next);
  return next;
}

export function loadSavedDocumentDrafts(): SavedDocumentDraft[] {
  return safeRead<SavedDocumentDraft[]>(KEYS.documents, []);
}

export function saveDocumentDraft(draft: SavedDocumentDraft): SavedDocumentDraft[] {
  const existing = loadSavedDocumentDrafts();
  const stamped = { ...draft, updatedAt: Date.now() };
  const next = [stamped, ...existing.filter((d) => d.id !== draft.id)].slice(0, 30);
  safeWrite(KEYS.documents, next);
  return next;
}

export function deleteDocumentDraft(id: string): SavedDocumentDraft[] {
  const next = loadSavedDocumentDrafts().filter((d) => d.id !== id);
  safeWrite(KEYS.documents, next);
  return next;
}

export function loadSavedScanBatches(): SavedScanBatch[] {
  return safeRead<SavedScanBatch[]>(KEYS.scans, []);
}

export function saveScanBatchRecord(batch: SavedScanBatch): SavedScanBatch[] {
  const existing = loadSavedScanBatches();
  const stamped = { ...batch, updatedAt: Date.now() };
  const next = [stamped, ...existing.filter((b) => b.id !== batch.id)].slice(0, 20);
  safeWrite(KEYS.scans, next);
  return next;
}

export function deleteScanBatchRecord(id: string): SavedScanBatch[] {
  const next = loadSavedScanBatches().filter((b) => b.id !== id);
  safeWrite(KEYS.scans, next);
  return next;
}

export function loadSavedInvitations(): InvitationDesignRecord[] {
  return safeRead<InvitationDesignRecord[]>(KEYS.invitations, []);
}

export function saveInvitationRecord(record: InvitationDesignRecord): InvitationDesignRecord[] {
  const existing = loadSavedInvitations();
  const stamped: InvitationDesignRecord = { ...record, updatedAt: Date.now() };
  const next = [stamped, ...existing.filter((item) => item.id !== record.id)].slice(0, 20);
  safeWrite(KEYS.invitations, next);
  return next;
}

export function deleteInvitationRecord(id: string): InvitationDesignRecord[] {
  const next = loadSavedInvitations().filter((item) => item.id !== id);
  safeWrite(KEYS.invitations, next);
  return next;
}

export function loadSavedCertificates(): CertificateDesignRecord[] {
  return safeRead<CertificateDesignRecord[]>(KEYS.certificates, []);
}

export function saveCertificateRecord(record: CertificateDesignRecord): CertificateDesignRecord[] {
  const existing = loadSavedCertificates();
  const stamped: CertificateDesignRecord = { ...record, updatedAt: Date.now() };
  const next = [stamped, ...existing.filter((item) => item.id !== record.id)].slice(0, 20);
  safeWrite(KEYS.certificates, next);
  return next;
}

export function deleteCertificateRecord(id: string): CertificateDesignRecord[] {
  const next = loadSavedCertificates().filter((item) => item.id !== id);
  safeWrite(KEYS.certificates, next);
  return next;
}

export function clearAllOfficeRecords(): void {
  try {
    localStorage.removeItem(KEYS.vouchers);
    localStorage.removeItem(KEYS.documents);
    localStorage.removeItem(KEYS.scans);
    localStorage.removeItem(KEYS.invitations);
    localStorage.removeItem(KEYS.certificates);
  } catch {
    // Ignore storage restriction
  }
}
