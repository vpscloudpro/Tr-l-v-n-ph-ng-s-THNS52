import {
  AlignmentType,
  BorderStyle,
  Document,
  Header,
  ImageRun,
  Packer,
  PageNumber,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import { PDFDocument } from 'pdf-lib';
import * as XLSX from 'xlsx';
import type { VoucherRecord } from '../../types/office';
import { calculateInvoiceTotals, formatVnd, numberToVietnameseWords } from './vietnameseMoney';
import {
  ND30_SPEC,
  cmToTwips,
  mmToTwips,
  parseAdminBodyLine,
  ptToHalfPt,
  type Nd30DocumentPayload,
} from './nd30Format';
import {
  decodeImageDataUrl,
  type SpreadsheetImageItem,
} from './officeImageHelpers';
import type { SpreadsheetBorderStyle } from './officeTableHelpers';

export function triggerBlobDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

export function triggerBytesDownload(
  bytes: Uint8Array,
  filename: string,
  mimeType: string
): void {
  const copy = new Uint8Array(bytes.length);
  copy.set(bytes);
  triggerBlobDownload(new Blob([copy], { type: mimeType }), filename);
}

const NO_BORDERS = {
  top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  insideHorizontal: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  insideVertical: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
} as const;

const TNR = ND30_SPEC.fontFamily;

/**
 * Xuất văn bản hành chính Word (.docx) chuẩn Nghị định 30/2020/NĐ-CP (Phụ lục I):
 * - Khổ A4 (210×297 mm), lề Trái 30mm, Trên 20mm, Dưới 20mm, Phải 20mm
 * - Phông chữ Times New Roman, màu đen (#000000)
 * - Bảng tiêu ngữ 2 cột không viền chuẩn thể thức (Cơ quan + Số hiệu | Quốc hiệu + Tiêu ngữ + Địa danh ngày tháng)
 * - Tên loại văn bản (IN HOA ĐẬM 14pt) + Trích yếu (chữ thường ĐẬM 14pt) + đường kẻ ngang
 * - Nội dung cỡ 13–14pt, căn đều hai bên, thụt đầu dòng 1.27cm, giãn đoạn 6pt, giãn dòng 1.15
 * - Khối Nơi nhận (12pt nghiêng đậm / 11pt đứng) & Khối Người ký (IN HOA ĐẬM 14pt)
 * - Đánh số trang căn giữa lề trên, ẩn ở trang thứ nhất (titlePage: true)
 */
export async function exportAdminDocumentToDocx(params: Nd30DocumentPayload): Promise<Blob> {
  const bodyPt = params.bodyFontSizePt ?? ND30_SPEC.sizesPt.bodyDefault;
  const headerOrgPt = bodyPt === 14 ? 13 : 12;
  const nationalPt = bodyPt === 14 ? 13 : 12;
  const mottoPt = bodyPt === 14 ? 14 : 13;
  const lineSpacing240 = Math.round(240 * ND30_SPEC.lineSpacingMultiple);

  // Left cell: Cơ quan chủ quản (nếu có), Cơ quan ban hành, gạch ngang, Số hiệu
  const leftHeaderChildren: Paragraph[] = [];
  if (params.parentOrganization?.trim()) {
    leftHeaderChildren.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 20 },
        children: [
          new TextRun({
            text: params.parentOrganization.trim().toUpperCase(),
            font: TNR,
            size: ptToHalfPt(headerOrgPt),
            color: '000000',
          }),
        ],
      })
    );
  }
  leftHeaderChildren.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40 },
      children: [
        new TextRun({
          text: params.organization.trim().toUpperCase(),
          font: TNR,
          bold: true,
          size: ptToHalfPt(headerOrgPt),
          color: '000000',
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 100 },
      children: [
        new TextRun({
          text: '───────────',
          font: TNR,
          size: ptToHalfPt(10),
          color: '000000',
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 0 },
      children: [
        new TextRun({
          text: `Số: ${params.docNumber.trim()}`,
          font: TNR,
          size: ptToHalfPt(ND30_SPEC.sizesPt.docNumber),
          color: '000000',
        }),
      ],
    })
  );

  // Right cell: Quốc hiệu, Tiêu ngữ, gạch ngang, Địa danh ngày tháng (in nghiêng)
  const rightHeaderChildren: Paragraph[] = [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 20 },
      children: [
        new TextRun({
          text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM',
          font: TNR,
          bold: true,
          size: ptToHalfPt(nationalPt),
          color: '000000',
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40 },
      children: [
        new TextRun({
          text: 'Độc lập - Tự do - Hạnh phúc',
          font: TNR,
          bold: true,
          size: ptToHalfPt(mottoPt),
          color: '000000',
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 140 },
      children: [
        new TextRun({
          text: '──────────────────────',
          font: TNR,
          size: ptToHalfPt(10),
          color: '000000',
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 0 },
      children: [
        new TextRun({
          text: params.locationDate.trim(),
          font: TNR,
          italics: true,
          size: ptToHalfPt(bodyPt),
          color: '000000',
        }),
      ],
    }),
  ];

  const headerTable = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: NO_BORDERS,
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 43, type: WidthType.PERCENTAGE },
            borders: NO_BORDERS,
            children: leftHeaderChildren,
          }),
          new TableCell({
            width: { size: 57, type: WidthType.PERCENTAGE },
            borders: NO_BORDERS,
            children: rightHeaderChildren,
          }),
        ],
      }),
    ],
  });

  const bodyChildren: Array<Paragraph | Table> = [
    headerTable,
    // Tên loại văn bản
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 280, after: params.docAbstract?.trim() ? 40 : 200 },
      children: [
        new TextRun({
          text: params.title.trim().toUpperCase(),
          font: TNR,
          bold: true,
          size: ptToHalfPt(ND30_SPEC.sizesPt.docType),
          color: '000000',
        }),
      ],
    }),
  ];

  // Trích yếu nội dung + đường kẻ ngang chuẩn NĐ 30
  if (params.docAbstract?.trim()) {
    bodyChildren.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 40 },
        children: [
          new TextRun({
            text: params.docAbstract.trim(),
            font: TNR,
            bold: true,
            size: ptToHalfPt(ND30_SPEC.sizesPt.abstract),
            color: '000000',
          }),
        ],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 220 },
        children: [
          new TextRun({
            text: '───────────────',
            font: TNR,
            size: ptToHalfPt(10),
            color: '000000',
          }),
        ],
      })
    );
  }

  // Nội dung chính theo chuẩn NĐ 30/2020/NĐ-CP
  for (const rawLine of params.bodyText.split('\n')) {
    const parsed = parseAdminBodyLine(rawLine);
    if (parsed.role === 'empty') continue;

    if (parsed.role === 'divider') {
      const borderStyle =
        parsed.dividerStyle === 'double'
          ? BorderStyle.DOUBLE
          : parsed.dividerStyle === 'dashed'
            ? BorderStyle.DASHED
            : BorderStyle.SINGLE;
      bodyChildren.push(
        new Paragraph({
          spacing: { before: 120, after: 140 },
          border: {
            bottom: {
              style: borderStyle,
              size: parsed.dividerStyle === 'double' ? 6 : 8,
              color: '000000',
              space: 4,
            },
          },
          children: [],
        })
      );
      continue;
    }

    const isLegalBasis = /^(Căn cứ|Theo đề nghị)/i.test(parsed.raw);
    const isDecisionMarker = /^QUYẾT ĐỊNH:$/i.test(parsed.raw);
    const isAuthorityHeading =
      parsed.raw === parsed.raw.toUpperCase() &&
      parsed.raw.length >= 6 &&
      parsed.raw.length <= 72 &&
      !parsed.raw.startsWith('I.') &&
      !parsed.raw.startsWith('II.');

    if (isDecisionMarker || isAuthorityHeading || parsed.centered) {
      bodyChildren.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 120, after: 120, line: lineSpacing240 },
          children: [
            new TextRun({
              text: parsed.raw,
              font: TNR,
              bold: true,
              size: ptToHalfPt(bodyPt),
              color: '000000',
            }),
          ],
        })
      );
      continue;
    }

    if (parsed.role === 'salutation' && parsed.leadBold) {
      bodyChildren.push(
        new Paragraph({
          alignment: AlignmentType.BOTH,
          indent: { firstLine: cmToTwips(ND30_SPEC.firstLineIndentCm) },
          spacing: { after: 120, line: lineSpacing240 },
          children: [
            new TextRun({
              text: `${parsed.leadBold} `,
              font: TNR,
              bold: true,
              size: ptToHalfPt(bodyPt),
              color: '000000',
            }),
            new TextRun({
              text: parsed.restText ?? '',
              font: TNR,
              size: ptToHalfPt(bodyPt),
              color: '000000',
            }),
          ],
        })
      );
      continue;
    }

    if (parsed.role === 'article') {
      const splitIdx = parsed.raw.indexOf('.');
      const lead = splitIdx > 0 ? parsed.raw.slice(0, splitIdx + 1) : parsed.raw;
      const tail = splitIdx > 0 ? parsed.raw.slice(splitIdx + 1) : '';
      bodyChildren.push(
        new Paragraph({
          alignment: AlignmentType.BOTH,
          indent: { firstLine: cmToTwips(ND30_SPEC.firstLineIndentCm) },
          spacing: { before: 80, after: 120, line: lineSpacing240 },
          children: [
            new TextRun({
              text: lead,
              font: TNR,
              bold: true,
              size: ptToHalfPt(bodyPt),
              color: '000000',
            }),
            new TextRun({
              text: tail,
              font: TNR,
              bold: false,
              size: ptToHalfPt(bodyPt),
              color: '000000',
            }),
          ],
        })
      );
      continue;
    }

    bodyChildren.push(
      new Paragraph({
        alignment: AlignmentType.BOTH,
        indent: parsed.indent ? { firstLine: cmToTwips(ND30_SPEC.firstLineIndentCm) } : undefined,
        spacing: { after: 120, line: lineSpacing240 },
        children: [
          new TextRun({
            text: parsed.raw,
            font: TNR,
            bold: parsed.bold,
            italics: isLegalBasis,
            size: ptToHalfPt(bodyPt),
            color: '000000',
          }),
        ],
      })
    );
  }

  // Footer 2-column block: Nơi nhận (trái) & Quyền hạn/Chức vụ/Họ tên người ký (phải)
  const recipientLines = (params.recipients ?? '')
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);

  const recipientsCellChildren: Paragraph[] =
    recipientLines.length > 0
      ? [
          new Paragraph({
            spacing: { after: 40 },
            children: [
              new TextRun({
                text: 'Nơi nhận:',
                font: TNR,
                bold: true,
                italics: true,
                size: ptToHalfPt(ND30_SPEC.sizesPt.recipientsTitle),
                color: '000000',
              }),
            ],
          }),
          ...recipientLines.map(
            (line) =>
              new Paragraph({
                spacing: { after: 20 },
                children: [
                  new TextRun({
                    text: line,
                    font: TNR,
                    size: ptToHalfPt(ND30_SPEC.sizesPt.recipientsBody),
                    color: '000000',
                  }),
                ],
              })
          ),
        ]
      : [new Paragraph({ children: [] })];

  const signerCellChildren: Paragraph[] = [];
  if (params.signerAuthority?.trim()) {
    signerCellChildren.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 20 },
        children: [
          new TextRun({
            text: params.signerAuthority.trim().toUpperCase(),
            font: TNR,
            bold: true,
            size: ptToHalfPt(bodyPt),
            color: '000000',
          }),
        ],
      })
    );
  }
  signerCellChildren.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 40 },
      children: [
        new TextRun({
          text: (params.signerTitle?.trim() || 'GIÁM ĐỐC').toUpperCase(),
          font: TNR,
          bold: true,
          size: ptToHalfPt(bodyPt),
          color: '000000',
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 880 }, // Khoảng trống ký & đóng dấu theo NĐ 30
      children: [
        new TextRun({
          text: '(Ký, ghi rõ họ tên và đóng dấu)',
          font: TNR,
          italics: true,
          size: ptToHalfPt(11),
          color: '475569',
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 0 },
      children: [
        new TextRun({
          text: params.signerName?.trim() || '',
          font: TNR,
          bold: true,
          size: ptToHalfPt(bodyPt),
          color: '000000',
        }),
      ],
    })
  );

  bodyChildren.push(
    new Paragraph({ spacing: { before: 160, after: 0 }, children: [] }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: NO_BORDERS,
      rows: [
        new TableRow({
          children: [
            new TableCell({
              width: { size: 48, type: WidthType.PERCENTAGE },
              borders: NO_BORDERS,
              children: recipientsCellChildren,
            }),
            new TableCell({
              width: { size: 52, type: WidthType.PERCENTAGE },
              borders: NO_BORDERS,
              children: signerCellChildren,
            }),
          ],
        }),
      ],
    })
  );

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: {
            font: TNR,
            size: ptToHalfPt(bodyPt),
            color: '000000',
          },
        },
      },
    },
    sections: [
      {
        properties: {
          titlePage: true, // NĐ 30/2020/NĐ-CP: không đánh số trang ở trang thứ nhất
          page: {
            size: {
              width: mmToTwips(ND30_SPEC.paperA4Mm.width),
              height: mmToTwips(ND30_SPEC.paperA4Mm.height),
            },
            margin: {
              top: mmToTwips(ND30_SPEC.marginsMm.top),
              bottom: mmToTwips(ND30_SPEC.marginsMm.bottom),
              left: mmToTwips(ND30_SPEC.marginsMm.left),
              right: mmToTwips(ND30_SPEC.marginsMm.right),
            },
          },
        },
        headers: {
          first: new Header({ children: [] }),
          default: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    children: [PageNumber.CURRENT],
                    font: TNR,
                    size: ptToHalfPt(ND30_SPEC.sizesPt.pageNumber),
                    color: '000000',
                  }),
                ],
              }),
            ],
          }),
        },
        children: bodyChildren,
      },
    ],
  });

  return Packer.toBlob(doc);
}

/**
 * Xuất bảng danh sách sang Word (.docx) chuẩn khổ A4, lề NĐ 30/2020 và phông Times New Roman.
 */
export async function exportListTableToDocx(
  title: string,
  headers: string[],
  rows: string[][],
  images: SpreadsheetImageItem[] = [],
  rowBorderStyles: (SpreadsheetBorderStyle | undefined)[] = []
): Promise<Blob> {
  const headerRow = new TableRow({
    tableHeader: true,
    children: headers.map(
      (h) =>
        new TableCell({
          shading: { fill: 'F1F5F9' },
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 60, after: 60 },
              children: [
                new TextRun({
                  text: h,
                  font: TNR,
                  bold: true,
                  size: ptToHalfPt(12),
                  color: '000000',
                }),
              ],
            }),
          ],
        })
    ),
  });

  const dataRows = rows.map((row, rowIdx) => {
    const rowBorder = rowBorderStyles[rowIdx];
    const customBottomBorder =
      rowBorder === 'bottom'
        ? { style: BorderStyle.SINGLE, size: 12, color: '000000' }
        : rowBorder === 'bottom-double'
          ? { style: BorderStyle.DOUBLE, size: 8, color: '000000' }
          : rowBorder === 'bottom-dashed'
            ? { style: BorderStyle.DASHED, size: 8, color: '000000' }
            : undefined;
    return new TableRow({
      children: headers.map(
        (_h, colIdx) =>
          new TableCell({
            borders: customBottomBorder ? { bottom: customBottomBorder } : undefined,
            children: [
              new Paragraph({
                spacing: { before: 40, after: 40 },
                children: [
                  new TextRun({
                    text: row[colIdx] ?? '',
                    font: TNR,
                    size: ptToHalfPt(12),
                    color: '000000',
                  }),
                ],
              }),
            ],
          })
      ),
    });
  });

  const table = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
      bottom: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
      left: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
      right: { style: BorderStyle.SINGLE, size: 1, color: '000000' },
      insideHorizontal: { style: BorderStyle.SINGLE, size: 1, color: '64748B' },
      insideVertical: { style: BorderStyle.SINGLE, size: 1, color: '64748B' },
    },
    rows: [headerRow, ...dataRows],
  });

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: { font: TNR, size: ptToHalfPt(13), color: '000000' },
        },
      },
    },
    sections: [
      {
        properties: {
          titlePage: true,
          page: {
            size: {
              width: mmToTwips(ND30_SPEC.paperA4Mm.width),
              height: mmToTwips(ND30_SPEC.paperA4Mm.height),
            },
            margin: {
              top: mmToTwips(ND30_SPEC.marginsMm.top),
              bottom: mmToTwips(ND30_SPEC.marginsMm.bottom),
              left: mmToTwips(ND30_SPEC.marginsMm.left),
              right: mmToTwips(ND30_SPEC.marginsMm.right),
            },
          },
        },
        headers: {
          first: new Header({ children: [] }),
          default: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({
                    children: [PageNumber.CURRENT],
                    font: TNR,
                    size: ptToHalfPt(13),
                    color: '000000',
                  }),
                ],
              }),
            ],
          }),
        },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({
                text: title.toUpperCase(),
                font: TNR,
                bold: true,
                size: ptToHalfPt(14),
                color: '000000',
              }),
            ],
            spacing: { after: 240 },
          }),
          table,
          ...images
            .map((img) => {
              const decoded = decodeImageDataUrl(img.dataUrl);
              if (!decoded) return null;
              const maxW = 540;
              const scale = img.widthPx > maxW ? maxW / img.widthPx : 1;
              return new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { before: 180, after: 100 },
                children: [
                  new ImageRun({
                    data: decoded.bytes,
                    type: decoded.ext === 'jpeg' ? 'jpg' : 'png',
                    transformation: {
                      width: Math.max(48, Math.round(img.widthPx * scale)),
                      height: Math.max(36, Math.round(img.heightPx * scale)),
                    },
                  }),
                ],
              });
            })
            .filter((p): p is Paragraph => p !== null),
        ],
      },
    ],
  });

  return Packer.toBlob(doc);
}

export function exportTableToXlsxBlob(
  sheetName: string,
  headers: string[],
  rows: string[][]
): Blob {
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  // Auto column widths for readability
  ws['!cols'] = headers.map((h, colIdx) => {
    const maxLen = Math.max(
      h.length,
      ...rows.map((r) => String(r[colIdx] ?? '').length)
    );
    return { wch: Math.min(48, Math.max(10, maxLen + 4)) };
  });
  XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31));
  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  return new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export function exportTableToCsvBlob(headers: string[], rows: string[][]): Blob {
  const escape = (cell: string) => {
    const str = String(cell ?? '');
    if (str.includes(',') || str.includes('"') || str.includes('\n')) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };
  const csvLines = [
    headers.map(escape).join(','),
    ...rows.map((row) => headers.map((_, idx) => escape(row[idx] ?? '')).join(',')),
  ];
  return new Blob(['\uFEFF' + csvLines.join('\r\n')], {
    type: 'text/csv;charset=utf-8;',
  });
}

export function exportVoucherToXlsxBlob(voucher: VoucherRecord): Blob {
  const wb = XLSX.utils.book_new();
  const titleMap = {
    invoice: 'HÓA ĐƠN BÁN HÀNG',
    receipt: 'PHIẾU THU',
    payment: 'PHIẾU CHI',
  };

  if (voucher.type === 'invoice') {
    const totals = calculateInvoiceTotals(
      voucher.items,
      voucher.vatPercent,
      voucher.discountAmount
    );
    const aoa: Array<Array<string | number>> = [
      [voucher.companyName],
      [`Địa chỉ: ${voucher.companyAddress}`, `MST: ${voucher.companyTaxCode}`],
      [],
      [titleMap.invoice, `Số: ${voucher.code}`, `Ngày: ${voucher.date}`],
      [`Khách hàng: ${voucher.counterpartyName}`, `Địa chỉ: ${voucher.counterpartyAddress}`],
      [],
      ['STT', 'Tên hàng hóa / dịch vụ', 'ĐVT', 'Số lượng', 'Đơn giá', 'Thành tiền'],
      ...voucher.items.map((item, idx) => [
        idx + 1,
        item.description,
        item.unit,
        item.quantity,
        item.unitPrice,
        Math.round(item.quantity * item.unitPrice),
      ]),
      [],
      ['', '', '', '', 'Tạm tính', totals.subtotal],
      ['', '', '', '', 'Chiết khấu', totals.discount],
      ['', '', '', '', `Thuế VAT (${voucher.vatPercent}%)`, totals.vatAmount],
      ['', '', '', '', 'TỔNG CỘNG', totals.grandTotal],
      ['Số tiền bằng chữ:', totals.amountInWords],
    ];
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    XLSX.utils.book_append_sheet(wb, ws, 'HoaDon');
  } else {
    const label = voucher.type === 'receipt' ? 'Người nộp tiền' : 'Người nhận tiền';
    const aoa: Array<Array<string | number>> = [
      [voucher.companyName],
      [`Địa chỉ: ${voucher.companyAddress}`],
      [],
      [titleMap[voucher.type], `Số: ${voucher.code}`, `Ngày: ${voucher.date}`],
      [label, voucher.counterpartyName],
      ['Địa chỉ', voucher.counterpartyAddress],
      ['Lý do', voucher.reason],
      ['Số tiền', voucher.directAmount],
      ['Bằng chữ', numberToVietnameseWords(voucher.directAmount)],
      ['Kèm theo', voucher.attachments],
    ];
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    XLSX.utils.book_append_sheet(wb, ws, voucher.type === 'receipt' ? 'PhieuThu' : 'PhieuChi');
  }

  const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  return new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

/**
 * Renders an array of image data URLs onto standard A4 PDF pages using pdf-lib.
 */
export async function buildA4PdfFromImages(
  imageDataUrls: string[],
  marginPt = 0
): Promise<Uint8Array> {
  if (imageDataUrls.length === 0) {
    throw new Error('Không có hình ảnh nào để xuất PDF.');
  }
  const pdfDoc = await PDFDocument.create();
  const A4_W = 595.28;
  const A4_H = 841.89;

  for (const dataUrl of imageDataUrls) {
    const isPng = dataUrl.startsWith('data:image/png');
    const bytes = await fetch(dataUrl).then((r) => r.arrayBuffer());
    const img = isPng ? await pdfDoc.embedPng(bytes) : await pdfDoc.embedJpg(bytes);

    const maxW = A4_W - marginPt * 2;
    const maxH = A4_H - marginPt * 2;
    const scale = Math.min(maxW / img.width, maxH / img.height);
    const drawW = img.width * scale;
    const drawH = img.height * scale;

    const page = pdfDoc.addPage([A4_W, A4_H]);
    page.drawImage(img, {
      x: (A4_W - drawW) / 2,
      y: (A4_H - drawH) / 2,
      width: drawW,
      height: drawH,
    });
  }

  return pdfDoc.save();
}

function drawJustifiedLine(
  ctx: CanvasRenderingContext2D,
  line: string,
  x: number,
  y: number,
  maxWidth: number,
  justify: boolean
) {
  const words = line.trim().split(/\s+/);
  if (!justify || words.length <= 1) {
    ctx.fillText(line, x, y);
    return;
  }
  const wordsWidth = words.reduce((sum, w) => sum + ctx.measureText(w).width, 0);
  const totalSpace = maxWidth - wordsWidth;
  if (totalSpace <= 0 || totalSpace > maxWidth * 0.35) {
    ctx.fillText(line, x, y);
    return;
  }
  const gap = totalSpace / (words.length - 1);
  let cursor = x;
  for (let i = 0; i < words.length; i++) {
    ctx.fillText(words[i], cursor, y);
    cursor += ctx.measureText(words[i]).width + gap;
  }
}

/**
 * Kết xuất văn bản hành chính sang PDF A4 chuẩn Nghị định 30/2020/NĐ-CP:
 * - 200 DPI (1654 × 2339 px), lề Trái 30mm, Trên/Dưới/Phải 20mm
 * - Phông Times New Roman / Tinos chuẩn tiếng Việt Unicode
 * - Tự động sang trang và đánh số trang ở lề trên từ trang 2
 */
export async function renderVietnameseTextDocumentToPdf(
  params: Nd30DocumentPayload
): Promise<Uint8Array> {
  const DPI = 200;
  const pxPerMm = DPI / 25.4;
  const pxPerPt = DPI / 72;
  const width = Math.round(ND30_SPEC.paperA4Mm.width * pxPerMm); // 1654
  const height = Math.round(ND30_SPEC.paperA4Mm.height * pxPerMm); // 2339

  const marginLeft = Math.round(ND30_SPEC.marginsMm.left * pxPerMm); // 236
  const marginRight = Math.round(ND30_SPEC.marginsMm.right * pxPerMm); // 157
  const marginTop = Math.round(ND30_SPEC.marginsMm.top * pxPerMm); // 157
  const marginBottom = Math.round(ND30_SPEC.marginsMm.bottom * pxPerMm); // 157
  const contentWidth = width - marginLeft - marginRight;
  const firstLineIndentPx = Math.round(ND30_SPEC.firstLineIndentCm * 10 * pxPerMm);

  const serif = ND30_SPEC.webFontStack;
  const bodyPt = params.bodyFontSizePt ?? 14;
  const bodyPx = Math.round(bodyPt * pxPerPt);
  const lineHeightPx = Math.round(bodyPx * 1.32);

  const pageCanvases: HTMLCanvasElement[] = [];

  const createPage = (pageNum: number) => {
    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d');
    if (!ctx) throw new Error('Không thể khởi tạo Canvas xuất PDF.');
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, width, height);
    ctx.fillStyle = '#000000';
    // NĐ 30/2020/NĐ-CP: đánh số trang ở giữa lề trên từ trang thứ 2
    if (pageNum >= 2) {
      ctx.textAlign = 'center';
      ctx.font = `400 ${Math.round(13 * pxPerPt)}px ${serif}`;
      ctx.fillText(String(pageNum), width / 2, Math.round(marginTop * 0.62));
    }
    pageCanvases.push(canvas);
    return ctx;
  };

  let pageNumber = 1;
  let ctx = createPage(pageNumber);

  // Header 2 cột chuẩn NĐ 30
  const leftCenterX = marginLeft + contentWidth * 0.215;
  const rightCenterX = marginLeft + contentWidth * 0.715;
  const headerOrgPx = Math.round((bodyPt === 14 ? 13 : 12) * pxPerPt);
  const mottoPx = Math.round((bodyPt === 14 ? 14 : 13) * pxPerPt);
  const docNumPx = Math.round(13 * pxPerPt);

  let leftY = marginTop + headerOrgPx;
  ctx.textAlign = 'center';
  if (params.parentOrganization?.trim()) {
    ctx.font = `400 ${headerOrgPx}px ${serif}`;
    ctx.fillText(params.parentOrganization.trim().toUpperCase(), leftCenterX, leftY);
    leftY += Math.round(headerOrgPx * 1.35);
  }
  ctx.font = `700 ${headerOrgPx}px ${serif}`;
  const orgUpper = params.organization.trim().toUpperCase();
  ctx.fillText(orgUpper, leftCenterX, leftY, contentWidth * 0.42);
  const orgLineW = Math.min(contentWidth * 0.2, Math.max(120, ctx.measureText(orgUpper).width * 0.45));
  ctx.fillRect(leftCenterX - orgLineW / 2, leftY + 12, orgLineW, 2);
  leftY += Math.round(docNumPx * 1.65);
  ctx.font = `400 ${docNumPx}px ${serif}`;
  ctx.fillText(`Số: ${params.docNumber.trim()}`, leftCenterX, leftY);

  let rightY = marginTop + headerOrgPx;
  ctx.font = `700 ${headerOrgPx}px ${serif}`;
  ctx.fillText('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', rightCenterX, rightY);
  rightY += Math.round(mottoPx * 1.3);
  ctx.font = `700 ${mottoPx}px ${serif}`;
  const mottoText = 'Độc lập - Tự do - Hạnh phúc';
  ctx.fillText(mottoText, rightCenterX, rightY);
  const mottoW = ctx.measureText(mottoText).width;
  ctx.fillRect(rightCenterX - mottoW / 2, rightY + 11, mottoW, 2);
  rightY += Math.round(bodyPx * 1.85);
  ctx.font = `italic ${bodyPx}px ${serif}`;
  ctx.fillText(params.locationDate.trim(), rightCenterX, rightY);

  let y = Math.max(leftY, rightY) + Math.round(bodyPx * 2.1);

  // Tên loại văn bản + Trích yếu nội dung
  ctx.textAlign = 'center';
  ctx.font = `700 ${Math.round(14 * pxPerPt)}px ${serif}`;
  ctx.fillText(params.title.trim().toUpperCase(), marginLeft + contentWidth / 2, y);
  y += Math.round(bodyPx * 1.35);

  if (params.docAbstract?.trim()) {
    ctx.font = `700 ${Math.round(14 * pxPerPt)}px ${serif}`;
    const absText = params.docAbstract.trim();
    ctx.fillText(absText, marginLeft + contentWidth / 2, y, contentWidth * 0.85);
    const absRuleW = Math.min(contentWidth * 0.35, Math.max(180, ctx.measureText(absText).width * 0.42));
    ctx.fillRect(marginLeft + contentWidth / 2 - absRuleW / 2, y + 14, absRuleW, 2);
    y += Math.round(bodyPx * 2.1);
  } else {
    y += Math.round(bodyPx * 0.8);
  }

  const ensureSpace = (neededPx: number) => {
    if (y + neededPx > height - marginBottom) {
      pageNumber += 1;
      ctx = createPage(pageNumber);
      y = marginTop + bodyPx;
    }
  };

  // Nội dung chính
  for (const rawLine of params.bodyText.split('\n')) {
    const parsed = parseAdminBodyLine(rawLine);
    if (parsed.role === 'empty') {
      y += Math.round(lineHeightPx * 0.35);
      continue;
    }

    if (parsed.role === 'divider') {
      ensureSpace(lineHeightPx);
      const lineY = Math.round(y - bodyPx * 0.35);
      ctx.save();
      ctx.strokeStyle = '#000000';
      ctx.fillStyle = '#000000';
      if (parsed.dividerStyle === 'double') {
        ctx.fillRect(marginLeft, lineY - 2, contentWidth, 2);
        ctx.fillRect(marginLeft, lineY + 3, contentWidth, 2);
      } else if (parsed.dividerStyle === 'dashed') {
        ctx.lineWidth = 2;
        ctx.setLineDash([12, 8]);
        ctx.beginPath();
        ctx.moveTo(marginLeft, lineY);
        ctx.lineTo(marginLeft + contentWidth, lineY);
        ctx.stroke();
      } else {
        ctx.fillRect(marginLeft, lineY, contentWidth, 2);
      }
      ctx.restore();
      y += Math.round(lineHeightPx * 0.85);
      continue;
    }

    const isLegalBasis = /^(Căn cứ|Theo đề nghị)/i.test(parsed.raw);
    const isDecisionMarker = /^QUYẾT ĐỊNH:$/i.test(parsed.raw);
    const isAuthorityHeading =
      parsed.raw === parsed.raw.toUpperCase() &&
      parsed.raw.length >= 6 &&
      parsed.raw.length <= 72 &&
      !parsed.raw.startsWith('I.') &&
      !parsed.raw.startsWith('II.');

    if (isDecisionMarker || isAuthorityHeading || parsed.centered) {
      ensureSpace(lineHeightPx * 1.5);
      ctx.textAlign = 'center';
      ctx.font = `700 ${bodyPx}px ${serif}`;
      ctx.fillText(parsed.raw, marginLeft + contentWidth / 2, y);
      y += Math.round(lineHeightPx * 1.25);
      continue;
    }

    const fontStyle = parsed.bold ? '700' : isLegalBasis ? 'italic' : '400';
    ctx.textAlign = 'left';
    ctx.font = `${fontStyle} ${bodyPx}px ${serif}`;

    const words = parsed.raw.split(/\s+/);
    const wrappedLines: string[] = [];
    let current = '';
    let isFirst = true;

    for (const word of words) {
      const limit = isFirst && parsed.indent ? contentWidth - firstLineIndentPx : contentWidth;
      const candidate = current ? `${current} ${word}` : word;
      if (ctx.measureText(candidate).width > limit && current) {
        wrappedLines.push(current);
        current = word;
        isFirst = false;
      } else {
        current = candidate;
      }
    }
    if (current) wrappedLines.push(current);

    wrappedLines.forEach((line, idx) => {
      ensureSpace(lineHeightPx);
      const isLast = idx === wrappedLines.length - 1;
      const startX = idx === 0 && parsed.indent ? marginLeft + firstLineIndentPx : marginLeft;
      const maxW = idx === 0 && parsed.indent ? contentWidth - firstLineIndentPx : contentWidth;
      drawJustifiedLine(ctx, line, startX, y, maxW, !isLast);
      y += lineHeightPx;
    });
    y += Math.round(6 * pxPerPt); // Giãn đoạn tối thiểu 6pt theo NĐ 30
  }

  // Khối Nơi nhận & Người ký (giữ trọn vẹn trên 1 trang)
  const recipientLines = (params.recipients ?? '')
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);
  const blockHeight = Math.max(320, recipientLines.length * 36 + 80);
  ensureSpace(blockHeight + 40);
  y += Math.round(bodyPx * 1.2);

  // Trái: Nơi nhận
  if (recipientLines.length > 0) {
    let recY = y;
    ctx.textAlign = 'left';
    ctx.font = `italic 700 ${Math.round(12 * pxPerPt)}px ${serif}`;
    ctx.fillText('Nơi nhận:', marginLeft, recY);
    recY += Math.round(12 * pxPerPt * 1.35);
    ctx.font = `400 ${Math.round(11 * pxPerPt)}px ${serif}`;
    for (const rLine of recipientLines) {
      ctx.fillText(rLine, marginLeft, recY);
      recY += Math.round(11 * pxPerPt * 1.35);
    }
  }

  // Phải: Chức vụ & Họ tên người ký
  let sigY = y;
  const sigCenterX = marginLeft + contentWidth * 0.74;
  ctx.textAlign = 'center';
  if (params.signerAuthority?.trim()) {
    ctx.font = `700 ${bodyPx}px ${serif}`;
    ctx.fillText(params.signerAuthority.trim().toUpperCase(), sigCenterX, sigY);
    sigY += Math.round(bodyPx * 1.3);
  }
  ctx.font = `700 ${bodyPx}px ${serif}`;
  ctx.fillText((params.signerTitle?.trim() || 'GIÁM ĐỐC').toUpperCase(), sigCenterX, sigY);
  sigY += Math.round(bodyPx * 1.15);
  ctx.font = `italic ${Math.round(11 * pxPerPt)}px ${serif}`;
  ctx.fillStyle = '#475569';
  ctx.fillText('(Ký, ghi rõ họ tên và đóng dấu)', sigCenterX, sigY);
  ctx.fillStyle = '#000000';
  sigY += Math.round(bodyPx * 4.4);
  ctx.font = `700 ${bodyPx}px ${serif}`;
  ctx.fillText(params.signerName?.trim() || '', sigCenterX, sigY);

  return buildA4PdfFromImages(
    pageCanvases.map((c) => c.toDataURL('image/jpeg', 0.94)),
    0
  );
}

/**
 * Renders a crisp Vietnamese Invoice / Phiếu thu / Phiếu chi canvas and exports to A4 PDF.
 */
export async function renderVoucherToPdf(voucher: VoucherRecord): Promise<Uint8Array> {
  const width = 1240;
  const height = 1754;
  const marginX = 90;
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Không thể khởi tạo Canvas xuất PDF.');

  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, width, height);

  const fontStack = ND30_SPEC.webFontStack;

  // Company header
  ctx.fillStyle = '#152B30';
  ctx.textAlign = 'left';
  ctx.font = `700 24px ${fontStack}`;
  ctx.fillText(voucher.companyName || 'ĐƠN VỊ PHÁT HÀNH', marginX, 95);
  ctx.font = `400 18px ${fontStack}`;
  ctx.fillStyle = '#475569';
  ctx.fillText(`Địa chỉ: ${voucher.companyAddress}`, marginX, 126);
  ctx.fillText(`MST: ${voucher.companyTaxCode}   ·   ĐT: ${voucher.companyPhone}`, marginX, 154);

  // Form code (top right)
  ctx.textAlign = 'right';
  ctx.font = `700 18px ${fontStack}`;
  ctx.fillStyle = '#152B30';
  const formRef =
    voucher.type === 'receipt'
      ? 'Mẫu số 01 - TT'
      : voucher.type === 'payment'
        ? 'Mẫu số 02 - TT'
        : 'Mẫu hóa đơn bán hàng';
  ctx.fillText(formRef, width - marginX, 95);
  ctx.font = `400 17px ${fontStack}`;
  ctx.fillStyle = '#475569';
  ctx.fillText(`Số chứng từ: ${voucher.code}`, width - marginX, 126);
  ctx.fillText(`Ngày lập: ${voucher.date}`, width - marginX, 154);

  // Divider
  ctx.fillStyle = '#009E8F';
  ctx.fillRect(marginX, 180, width - marginX * 2, 3);

  // Title
  ctx.textAlign = 'center';
  ctx.fillStyle = '#152B30';
  ctx.font = `700 36px ${fontStack}`;
  const mainTitle =
    voucher.type === 'invoice'
      ? 'HÓA ĐƠN BÁN HÀNG'
      : voucher.type === 'receipt'
        ? 'PHIẾU THU'
        : 'PHIẾU CHI';
  ctx.fillText(mainTitle, width / 2, 245);

  ctx.textAlign = 'left';
  let y = 310;

  if (voucher.type === 'invoice') {
    const totals = calculateInvoiceTotals(
      voucher.items,
      voucher.vatPercent,
      voucher.discountAmount
    );

    ctx.font = `700 20px ${fontStack}`;
    ctx.fillText(`Khách hàng: ${voucher.counterpartyName}`, marginX, y);
    y += 34;
    ctx.font = `400 19px ${fontStack}`;
    ctx.fillText(`Địa chỉ: ${voucher.counterpartyAddress}`, marginX, y);
    y += 32;
    ctx.fillText(`Thanh toán: ${voucher.paymentMethod}   ·   SĐT: ${voucher.counterpartyPhone}`, marginX, y);
    y += 46;

    // Table header
    ctx.fillStyle = '#EBF5F3';
    ctx.fillRect(marginX, y, width - marginX * 2, 46);
    ctx.fillStyle = '#152B30';
    ctx.font = `700 18px ${fontStack}`;
    ctx.fillText('STT', marginX + 14, y + 30);
    ctx.fillText('Hàng hóa / Dịch vụ', marginX + 80, y + 30);
    ctx.fillText('ĐVT', marginX + 540, y + 30);
    ctx.textAlign = 'right';
    ctx.fillText('SL', marginX + 670, y + 30);
    ctx.fillText('Đơn giá', marginX + 840, y + 30);
    ctx.fillText('Thành tiền', width - marginX - 14, y + 30);
    y += 46;

    ctx.font = `400 18px ${fontStack}`;
    voucher.items.forEach((item, idx) => {
      const lineTotal = Math.round(item.quantity * item.unitPrice);
      ctx.strokeStyle = '#DAE9E7';
      ctx.strokeRect(marginX, y, width - marginX * 2, 44);
      ctx.fillStyle = '#152B30';
      ctx.textAlign = 'left';
      ctx.fillText(String(idx + 1), marginX + 16, y + 29);
      ctx.fillText(item.description.slice(0, 42), marginX + 80, y + 29);
      ctx.fillText(item.unit, marginX + 540, y + 29);
      ctx.textAlign = 'right';
      ctx.fillText(String(item.quantity), marginX + 670, y + 29);
      ctx.fillText(formatVnd(item.unitPrice), marginX + 840, y + 29);
      ctx.font = `700 18px ${fontStack}`;
      ctx.fillText(formatVnd(lineTotal), width - marginX - 14, y + 29);
      ctx.font = `400 18px ${fontStack}`;
      y += 44;
    });

    y += 30;
    ctx.textAlign = 'right';
    ctx.font = `400 19px ${fontStack}`;
    ctx.fillText(`Tạm tính: ${formatVnd(totals.subtotal)}`, width - marginX, y);
    y += 32;
    if (totals.discount > 0) {
      ctx.fillText(`Chiết khấu: -${formatVnd(totals.discount)}`, width - marginX, y);
      y += 32;
    }
    ctx.fillText(`Thuế VAT (${voucher.vatPercent}%): ${formatVnd(totals.vatAmount)}`, width - marginX, y);
    y += 38;
    ctx.fillStyle = '#009E8F';
    ctx.font = `700 24px ${fontStack}`;
    ctx.fillText(`TỔNG THANH TOÁN: ${formatVnd(totals.grandTotal)}`, width - marginX, y);
    y += 42;
    ctx.textAlign = 'left';
    ctx.fillStyle = '#152B30';
    ctx.font = `italic 19px ${fontStack}`;
    ctx.fillText(`Số tiền viết bằng chữ: ${totals.amountInWords}`, marginX, y);
    y += 90;
  } else {
    const personLabel =
      voucher.type === 'receipt' ? 'Họ và tên người nộp tiền' : 'Họ và tên người nhận tiền';
    const reasonLabel = voucher.type === 'receipt' ? 'Lý do nộp' : 'Lý do chi';
    const words = numberToVietnameseWords(voucher.directAmount);

    const fields: Array<[string, string]> = [
      [personLabel, voucher.counterpartyName],
      ['Địa chỉ', voucher.counterpartyAddress],
      [reasonLabel, voucher.reason],
      ['Số tiền', formatVnd(voucher.directAmount)],
      ['Viết bằng chữ', words],
      ['Hình thức thanh toán', voucher.paymentMethod],
      ['Kèm theo', voucher.attachments || '01 chứng từ gốc'],
    ];

    for (const [label, value] of fields) {
      ctx.font = `700 20px ${fontStack}`;
      ctx.fillStyle = '#475569';
      ctx.fillText(`${label}:`, marginX, y);
      ctx.font =
        label === 'Số tiền'
          ? `700 24px ${fontStack}`
          : label === 'Viết bằng chữ'
            ? `italic 20px ${fontStack}`
            : `400 20px ${fontStack}`;
      ctx.fillStyle = label === 'Số tiền' ? '#009E8F' : '#152B30';
      ctx.fillText(value, marginX + 275, y);
      y += 46;
    }
    y += 70;
  }

  // Signature block
  const sigLabels =
    voucher.type === 'invoice'
      ? [
          ['Người mua hàng', voucher.counterpartyName],
          ['Người lập phiếu', voucher.creatorName],
          ['Thủ trưởng đơn vị', voucher.directorName],
        ]
      : [
          ['Giám đốc', voucher.directorName],
          ['Kế toán trưởng', voucher.accountantName],
          [voucher.type === 'receipt' ? 'Người nộp tiền' : 'Người nhận tiền', voucher.counterpartyName],
          ['Người lập phiếu', voucher.creatorName],
          ['Thủ quỹ', voucher.cashierName],
        ];

  const colWidth = (width - marginX * 2) / sigLabels.length;
  sigLabels.forEach(([role, name], idx) => {
    const cx = marginX + colWidth * idx + colWidth / 2;
    ctx.textAlign = 'center';
    ctx.fillStyle = '#152B30';
    ctx.font = `700 18px ${fontStack}`;
    ctx.fillText(role, cx, y);
    ctx.font = `italic 15px ${fontStack}`;
    ctx.fillStyle = '#64748B';
    ctx.fillText('(Ký, họ tên)', cx, y + 26);
    ctx.font = `700 17px ${fontStack}`;
    ctx.fillStyle = '#152B30';
    ctx.fillText(name || '', cx, y + 130);
  });

  return buildA4PdfFromImages([canvas.toDataURL('image/jpeg', 0.94)], 16);
}
