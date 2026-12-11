import type { PrintAdapter, PrintAdapterResult, PrintJobPayload } from './printAdapter';

/**
 * Placeholder adapter for a future local Wi-Fi/IPP bridge service.
 * Intentionally unavailable in MVP (no simulated printer discovery or fake IPP).
 */
export class LocalPrintBridgeAdapter implements PrintAdapter {
  readonly id = 'local-print-bridge';
  readonly name = 'Local Print Bridge (Chưa khả dụng)';

  isAvailable(): boolean {
    return false;
  }

  async execute(_job: PrintJobPayload): Promise<PrintAdapterResult> {
    return {
      status: 'unavailable',
      message:
        'Chức năng LocalPrintBridgeAdapter chưa khả dụng trong phiên bản hiện tại. Hãy dùng In hệ thống (AirPrint / Android Print) hoặc Xuất PDF.',
    };
  }
}
