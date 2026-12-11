import React, { useState } from 'react';
import { ArrowLeft, CheckCircle2, FileText, RotateCcw } from 'lucide-react';
import { computeCalibrationFromMeasurements, resetCalibration } from '../../lib/projectSerializer';
import { generateCalibrationPdfBytes } from '../../services/print/pdfExportAdapter';
import type { PrintCalibrationSettings } from '../../types/photobooth';

interface PrintCalibrationScreenProps {
  calibration: PrintCalibrationSettings;
  onSaveCalibration: (next: PrintCalibrationSettings) => void;
  onBack: () => void;
}

export const PrintCalibrationScreen: React.FC<PrintCalibrationScreenProps> = ({
  calibration,
  onSaveCalibration,
  onBack,
}) => {
  const [measured100X, setMeasured100X] = useState<string>(
    String(calibration.lastMeasured100MmX ?? 100)
  );
  const [measured30W, setMeasured30W] = useState<string>(
    String(calibration.lastMeasured30x40W ?? 30)
  );
  const [measured40H, setMeasured40H] = useState<string>(
    String(calibration.lastMeasured30x40H ?? 40)
  );
  const [offsetX, setOffsetX] = useState<string>(String(calibration.offsetXMm));
  const [offsetY, setOffsetY] = useState<string>(String(calibration.offsetYMm));
  const [paperForTest, setPaperForTest] = useState<'A6' | 'A5' | 'A4'>('A6');
  const [savedNotice, setSavedNotice] = useState<string | null>(null);

  const handleDownloadCalibrationPdf = async () => {
    const bytes = await generateCalibrationPdfBytes(paperForTest);
    const blob = new Blob([bytes as unknown as BlobPart], { type: 'application/pdf' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `hieu_chinh_in_${paperForTest}_PhotoBooth_THNS52.pdf`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  };

  const handleSave = (e: React.FormEvent) => {
    e.preventDefault();
    const next = computeCalibrationFromMeasurements({
      measured100MmX: Number(measured100X) || 100,
      measured30MmW: Number(measured30W) || 30,
      measured40MmH: Number(measured40H) || 40,
      offsetXMm: Number(offsetX) || 0,
      offsetYMm: Number(offsetY) || 0,
    });
    onSaveCalibration(next);
    setSavedNotice(
      `Đã lưu hệ số hiệu chỉnh: Tỷ lệ ngang ${next.scaleX}×, dọc ${next.scaleY}×, dịch lề (${next.offsetXMm}, ${next.offsetYMm}) mm.`
    );
  };

  const handleReset = () => {
    const clean = resetCalibration();
    onSaveCalibration(clean);
    setMeasured100X('100');
    setMeasured30W('30');
    setMeasured40H('40');
    setOffsetX('0');
    setOffsetY('0');
    setSavedNotice('Đã khôi phục thông số hiệu chỉnh mặc định (1.000×).');
  };

  return (
    <div className="min-h-screen bg-[#F4FBFA] pb-12 text-[#152B30] dark:bg-[#0A1619] dark:text-[#EBF7F5]">
      <header className="sticky top-0 z-30 flex h-11 sm:h-13 items-center justify-between border-b border-[#DAE9E7] bg-white px-2.5 sm:px-3 dark:border-[#1F393E] dark:bg-[#112226] pt-safe">
        <button
          type="button"
          onClick={onBack}
          className="flex min-h-[34px] sm:min-h-[40px] items-center gap-1 rounded-lg px-2 text-xs sm:text-sm font-medium hover:bg-[#F4FBFA] dark:hover:bg-[#172D32]"
        >
          <ArrowLeft className="h-4 w-4" aria-hidden="true" />
          <span>Quay lại</span>
        </button>
        <h1 className="text-xs font-semibold sm:text-sm">Hiệu chỉnh kích thước in</h1>
        <div className="w-14" />
      </header>

      <div className="mx-auto max-w-2xl space-y-3 p-2.5 sm:space-y-4 sm:p-5">
        <section className="rounded-xl sm:rounded-2xl border border-[#DAE9E7] bg-white p-3 sm:p-4 dark:border-[#1F393E] dark:bg-[#112226]">
          <h2 className="text-sm sm:text-base font-bold">Bước 1: In bản hiệu chỉnh 1:1</h2>
          <p className="mt-1 text-[11px] sm:text-xs leading-snug text-[#526C72] dark:text-[#93B0B5]">
            Bản PDF hiệu chỉnh gồm thước 100 mm, ô vuông chuẩn 30×40 mm và đường khung lề an toàn 5 mm. Một số trình điều khiển in trên điện thoại có thể tự thu phóng nhẹ — đo bản in thực tế giúp bù trừ sai số này.
          </p>

          <div className="mt-2.5 flex flex-wrap items-center gap-1.5">
            {(['A6', 'A5', 'A4'] as const).map((p) => (
              <button
                key={p}
                type="button"
                onClick={() => setPaperForTest(p)}
                className={`min-h-[32px] sm:min-h-[36px] rounded-lg border px-3 text-xs font-semibold ${
                  paperForTest === p
                    ? 'border-[#009E8F] bg-[#EBF5F3] text-[#009E8F] dark:border-[#22D7BE] dark:bg-[#172D32] dark:text-[#22D7BE]'
                    : 'border-[#DAE9E7] dark:border-[#1F393E]'
                }`}
              >
                Khổ {p}
              </button>
            ))}
          </div>

          <button
            type="button"
            onClick={handleDownloadCalibrationPdf}
            className="mt-3 flex min-h-[38px] sm:min-h-[42px] w-full items-center justify-center gap-1.5 rounded-xl bg-[#152B30] px-3.5 text-xs sm:text-sm font-semibold text-white hover:opacity-90 dark:bg-[#172D32]"
          >
            <FileText className="h-4 w-4" aria-hidden="true" />
            <span>Tải PDF trang hiệu chỉnh ({paperForTest})</span>
          </button>
        </section>

        <form
          onSubmit={handleSave}
          className="space-y-3 rounded-xl sm:rounded-2xl border border-[#DAE9E7] bg-white p-3 sm:p-4 dark:border-[#1F393E] dark:bg-[#112226]"
        >
          <h2 className="text-sm sm:text-base font-bold">Bước 2: Nhập số đo thực tế bằng thước</h2>

          <div className="grid grid-cols-1 gap-2 sm:grid-cols-3 sm:gap-2.5">
            <label className="block">
              <span className="mb-1 block text-[11px] font-medium">Thước 100 mm đo được (mm)</span>
              <input
                type="number"
                step="0.1"
                min="85"
                max="115"
                value={measured100X}
                onChange={(e) => setMeasured100X(e.target.value)}
                className="h-8 sm:h-9 w-full rounded-lg border border-[#DAE9E7] bg-white px-2.5 font-mono-num text-xs sm:text-sm dark:border-[#1F393E] dark:bg-[#0A1619]"
              />
            </label>
            <label className="block">
              <span className="mb-1 block text-[11px] font-medium">Chiều rộng ô 30 mm (mm)</span>
              <input
                type="number"
                step="0.1"
                min="22"
                max="38"
                value={measured30W}
                onChange={(e) => setMeasured30W(e.target.value)}
                className="h-8 sm:h-9 w-full rounded-lg border border-[#DAE9E7] bg-white px-2.5 font-mono-num text-xs sm:text-sm dark:border-[#1F393E] dark:bg-[#0A1619]"
              />
            </label>
            <label className="block">
              <span className="mb-1 block text-[11px] font-medium">Chiều cao ô 40 mm (mm)</span>
              <input
                type="number"
                step="0.1"
                min="30"
                max="50"
                value={measured40H}
                onChange={(e) => setMeasured40H(e.target.value)}
                className="h-8 sm:h-9 w-full rounded-lg border border-[#DAE9E7] bg-white px-2.5 font-mono-num text-xs sm:text-sm dark:border-[#1F393E] dark:bg-[#0A1619]"
              />
            </label>
          </div>

          <div className="grid grid-cols-2 gap-2.5">
            <label className="block">
              <span className="mb-1 block text-[11px] font-medium">Dịch ngang X (mm)</span>
              <input
                type="number"
                step="0.5"
                min="-10"
                max="10"
                value={offsetX}
                onChange={(e) => setOffsetX(e.target.value)}
                className="h-8 sm:h-9 w-full rounded-lg border border-[#DAE9E7] bg-white px-2.5 font-mono-num text-xs sm:text-sm dark:border-[#1F393E] dark:bg-[#0A1619]"
              />
            </label>
            <label className="block">
              <span className="mb-1 block text-[11px] font-medium">Dịch dọc Y (mm)</span>
              <input
                type="number"
                step="0.5"
                min="-10"
                max="10"
                value={offsetY}
                onChange={(e) => setOffsetY(e.target.value)}
                className="h-8 sm:h-9 w-full rounded-lg border border-[#DAE9E7] bg-white px-2.5 font-mono-num text-xs sm:text-sm dark:border-[#1F393E] dark:bg-[#0A1619]"
              />
            </label>
          </div>

          {savedNotice && (
            <div
              role="status"
              className="flex items-start gap-2 rounded-lg bg-[#EBF5F3] p-2.5 text-xs text-[#152B30] dark:bg-[#172D32] dark:text-[#EBF7F5]"
            >
              <CheckCircle2 className="mt-0.5 h-3.5 w-3.5 shrink-0 text-[#009E8F]" aria-hidden="true" />
              <span>{savedNotice}</span>
            </div>
          )}

          <div className="flex flex-wrap gap-2 pt-0.5">
            <button
              type="submit"
              className="min-h-[38px] sm:min-h-[42px] flex-1 rounded-xl bg-[#009E8F] px-3.5 text-xs sm:text-sm font-semibold text-white hover:bg-[#008679]"
            >
              Lưu hệ số hiệu chỉnh
            </button>
            <button
              type="button"
              onClick={handleReset}
              className="inline-flex min-h-[38px] sm:min-h-[42px] items-center gap-1.5 rounded-xl border border-[#DAE9E7] px-3.5 text-xs sm:text-sm font-medium dark:border-[#1F393E]"
            >
              <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Đặt lại</span>
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
