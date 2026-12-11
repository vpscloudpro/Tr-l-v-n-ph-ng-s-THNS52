import React, { useCallback, useEffect, useState } from 'react';
import { OfflineBanner } from './components/OfflineBanner';
import { OfficeShell } from './components/OfficeShell';
import { CertificatesScreen } from './features/office-certificates/CertificatesScreen';
import { DocumentScanScreen } from './features/office-scan/DocumentScanScreen';
import { DocumentsScreen } from './features/office-documents/DocumentsScreen';
import { ImageToolsScreen } from './features/office-images/ImageToolsScreen';
import { InvoicesScreen } from './features/office-invoices/InvoicesScreen';
import { InvitationsScreen } from './features/office-invitations/InvitationsScreen';
import { PdfStudioScreen } from './features/office-pdf/PdfStudioScreen';
import {
  PhotoPrintScreen,
  type BatchPhotoPrintSheetState,
} from './features/office-photo-print/PhotoPrintScreen';
import { PhotoBoothModule } from './features/photobooth/PhotoBoothModule';
import { SettingsScreen } from './features/settings/SettingsScreen';
import {
  clearAllProjects,
  deleteProject,
  listProjects,
  loadAppSettings,
  saveAppSettings,
} from './lib/idbStorage';
import { computeSlotFrameInsetsMm } from './lib/office/photoPrintBatch';
import {
  clearAllOfficeRecords,
  deleteCertificateRecord,
  deleteDocumentDraft,
  deleteInvitationRecord,
  deleteScanBatchRecord,
  deleteVoucherRecord,
  loadSavedCertificates,
  loadSavedDocumentDrafts,
  loadSavedInvitations,
  loadSavedScanBatches,
  loadSavedVouchers,
  saveCertificateRecord,
  saveDocumentDraft,
  saveInvitationRecord,
  saveScanBatchRecord,
  saveVoucherRecord,
} from './lib/office/officeStorage';
import { OfficeHomeScreen, type RecentItemKind } from './pages/OfficeHomeScreen';
import type {
  CertificateDesignRecord,
  InvitationDesignRecord,
  OfficeModuleId,
  PdfToolTab,
  SavedDocumentDraft,
  SavedScanBatch,
  VoucherRecord,
} from './types/office';
import type {
  AppSettings,
  PhotoProject,
  PrintLayoutResult,
} from './types/photobooth';

export default function App() {
  const [settings, setSettings] = useState<AppSettings>(() => loadAppSettings());
  const [activeModule, setActiveModule] = useState<OfficeModuleId>('home');
  const [pdfInitialTab, setPdfInitialTab] = useState<PdfToolTab>('view');
  const [hideShellChrome, setHideShellChrome] = useState<boolean>(false);

  // Shared persisted workspace state across modules
  const [photoProjects, setPhotoProjects] = useState<PhotoProject[]>([]);
  const [savedVouchers, setSavedVouchers] = useState<VoucherRecord[]>(() => loadSavedVouchers());
  const [savedDocuments, setSavedDocuments] = useState<SavedDocumentDraft[]>(() =>
    loadSavedDocumentDrafts()
  );
  const [savedScans, setSavedScans] = useState<SavedScanBatch[]>(() => loadSavedScanBatches());
  const [savedInvitations, setSavedInvitations] = useState<InvitationDesignRecord[]>(() =>
    loadSavedInvitations()
  );
  const [savedCertificates, setSavedCertificates] = useState<CertificateDesignRecord[]>(() =>
    loadSavedCertificates()
  );

  // Print sheet state (either Office HTML document/invoice OR PhotoBooth mm sheet)
  const [officePrintHtml, setOfficePrintHtml] = useState<string | null>(null);
  const [photoPrintState, setPhotoPrintState] = useState<{
    project: PhotoProject | null;
    layoutResult: PrintLayoutResult | null;
    highResUrl: string;
    highResUrls?: Record<string, string>;
  }>({ project: null, layoutResult: null, highResUrl: '' });
  const [batchPhotoPrintState, setBatchPhotoPrintState] =
    useState<BatchPhotoPrintSheetState | null>(null);

  // Sync theme to documentElement
  useEffect(() => {
    const applyTheme = () => {
      const prefersDark = window.matchMedia('(prefers-color-scheme: dark)').matches;
      const isDark =
        settings.theme === 'dark' || (settings.theme === 'system' && prefersDark);
      document.documentElement.classList.toggle('dark', isDark);
    };

    applyTheme();
    const mql = window.matchMedia('(prefers-color-scheme: dark)');
    mql.addEventListener('change', applyTheme);
    return () => mql.removeEventListener('change', applyTheme);
  }, [settings.theme]);

  const refreshPhotoProjects = useCallback(async () => {
    try {
      const all = await listProjects();
      setPhotoProjects(all);
    } catch {
      // IndexedDB unavailable or blocked
    }
  }, []);

  useEffect(() => {
    refreshPhotoProjects();
  }, [refreshPhotoProjects]);

  const handleUpdateSettings = (next: AppSettings) => {
    setSettings(next);
    saveAppSettings(next);
  };

  const handleToggleTheme = () => {
    const nextTheme = settings.theme === 'dark' ? 'light' : 'dark';
    handleUpdateSettings({ ...settings, theme: nextTheme });
  };

  const handleOpenModule = (
    module: OfficeModuleId,
    options?: { pdfTab?: PdfToolTab }
  ) => {
    if (options?.pdfTab) {
      setPdfInitialTab(options.pdfTab);
    }
    setActiveModule(module);
    if (module !== 'photobooth') {
      setHideShellChrome(false);
    }
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handlePrintOfficeHtml = (html: string) => {
    setOfficePrintHtml(html);
    requestAnimationFrame(() => {
      setTimeout(() => {
        window.print();
      }, 120);
    });
  };

  const handleClearAllPhotoProjects = async () => {
    await clearAllProjects();
    setPhotoProjects([]);
  };

  const handleDeleteRecentItem = async (kind: RecentItemKind, rawId: string) => {
    if (kind === 'voucher') {
      setSavedVouchers(deleteVoucherRecord(rawId));
    } else if (kind === 'document') {
      setSavedDocuments(deleteDocumentDraft(rawId));
    } else if (kind === 'scan') {
      setSavedScans(deleteScanBatchRecord(rawId));
    } else if (kind === 'invitation') {
      setSavedInvitations(deleteInvitationRecord(rawId));
    } else if (kind === 'certificate') {
      setSavedCertificates(deleteCertificateRecord(rawId));
    } else if (kind === 'photo') {
      try {
        await deleteProject(rawId);
      } catch {
        // Ignore IndexedDB error
      }
      setPhotoProjects((prev) => prev.filter((p) => p.id !== rawId));
    }
  };

  const handleClearAllRecentItems = async () => {
    clearAllOfficeRecords();
    setSavedVouchers([]);
    setSavedDocuments([]);
    setSavedScans([]);
    setSavedInvitations([]);
    setSavedCertificates([]);
    try {
      await clearAllProjects();
    } catch {
      // Ignore IndexedDB error
    }
    setPhotoProjects([]);
  };

  const handlePhotoPrintSheetStateChange = useCallback(
    (state: {
      project: PhotoProject | null;
      layoutResult: PrintLayoutResult | null;
      highResUrl: string;
      highResUrls?: Record<string, string>;
    }) => {
      setOfficePrintHtml(null);
      setPhotoPrintState(state);
    },
    []
  );

  const handleBatchPhotoPrintSheetStateChange = useCallback(
    (state: BatchPhotoPrintSheetState | null) => {
      setOfficePrintHtml(null);
      setBatchPhotoPrintState(state);
    },
    []
  );

  return (
    <>
      <div className="no-print min-h-screen">
        <OfflineBanner />

        <OfficeShell
          activeModule={activeModule}
          onSelectModule={(mod) => handleOpenModule(mod)}
          theme={settings.theme}
          onToggleTheme={handleToggleTheme}
          hideShellChrome={activeModule === 'photobooth' && hideShellChrome}
        >
          {activeModule === 'home' && (
            <OfficeHomeScreen
              onOpenModule={handleOpenModule}
              savedVouchers={savedVouchers}
              savedDocuments={savedDocuments}
              savedScans={savedScans}
              savedInvitations={savedInvitations}
              savedCertificates={savedCertificates}
              photoProjects={photoProjects}
              onDeleteRecentItem={handleDeleteRecentItem}
              onClearAllRecentItems={handleClearAllRecentItems}
            />
          )}

          {activeModule === 'pdf' && <PdfStudioScreen initialTab={pdfInitialTab} />}

          {activeModule === 'scan' && (
            <DocumentScanScreen
              savedBatches={savedScans}
              onSaveBatch={(batch) => setSavedScans(saveScanBatchRecord(batch))}
              onDeleteBatch={(id) => setSavedScans(deleteScanBatchRecord(id))}
            />
          )}

          {activeModule === 'documents' && (
            <DocumentsScreen
              savedDrafts={savedDocuments}
              onSaveDraft={(draft) => setSavedDocuments(saveDocumentDraft(draft))}
              onDeleteDraft={(id) => setSavedDocuments(deleteDocumentDraft(id))}
              onPrintHtml={handlePrintOfficeHtml}
            />
          )}

          {activeModule === 'invoices' && (
            <InvoicesScreen
              savedVouchers={savedVouchers}
              onSaveVoucher={(record) => setSavedVouchers(saveVoucherRecord(record))}
              onDeleteVoucher={(id) => setSavedVouchers(deleteVoucherRecord(id))}
              onPrintHtml={handlePrintOfficeHtml}
            />
          )}

          {activeModule === 'invitations' && (
            <InvitationsScreen
              savedInvitations={savedInvitations}
              onSaveInvitation={(record) => setSavedInvitations(saveInvitationRecord(record))}
              onDeleteInvitation={(id) => setSavedInvitations(deleteInvitationRecord(id))}
              onPrintHtml={handlePrintOfficeHtml}
            />
          )}

          {activeModule === 'certificates' && (
            <CertificatesScreen
              savedCertificates={savedCertificates}
              onSaveCertificate={(record) => setSavedCertificates(saveCertificateRecord(record))}
              onDeleteCertificate={(id) => setSavedCertificates(deleteCertificateRecord(id))}
              onPrintHtml={handlePrintOfficeHtml}
            />
          )}

          {activeModule === 'images' && <ImageToolsScreen />}

          {activeModule === 'photo-print' && (
            <PhotoPrintScreen
              calibration={settings.calibration}
              onOpenCalibration={() => setActiveModule('settings')}
              onPrintSheetStateChange={handleBatchPhotoPrintSheetStateChange}
            />
          )}

          {activeModule === 'photobooth' && (
            <PhotoBoothModule
              settings={settings}
              projects={photoProjects}
              onRefreshProjects={refreshPhotoProjects}
              onUpdateSettings={handleUpdateSettings}
              onFullscreenChange={setHideShellChrome}
              onPrintSheetStateChange={handlePhotoPrintSheetStateChange}
            />
          )}

          {activeModule === 'settings' && (
            <SettingsScreen
              embedded
              settings={settings}
              onUpdateSettings={handleUpdateSettings}
              onOpenCalibration={() => setActiveModule('photobooth')}
              onClearAllProjects={handleClearAllPhotoProjects}
            />
          )}
        </OfficeShell>
      </div>

      {/* Print Sheet: Office Document / Invoice HTML */}
      {officePrintHtml && (
        <div
          className="print-only-sheet hidden print:block"
          dangerouslySetInnerHTML={{ __html: officePrintHtml }}
        />
      )}

      {/* Print Sheet: PhotoBooth exact-mm sheet when in PhotoBooth mode */}
      {!officePrintHtml &&
        activeModule === 'photobooth' &&
        photoPrintState.project &&
        photoPrintState.layoutResult &&
        photoPrintState.layoutResult.fits && (
          <div className="print-only-sheet hidden print:block">
            {photoPrintState.layoutResult.pages.map((page) => (
              <div
                key={page.pageIndex}
                style={{
                  width: `${page.paperWidthMm}mm`,
                  height: `${page.paperHeightMm}mm`,
                  position: 'relative',
                  backgroundColor: '#FFFFFF',
                  breakAfter:
                    page.pageIndex < photoPrintState.layoutResult!.totalPages - 1
                      ? 'page'
                      : 'auto',
                  pageBreakAfter:
                    page.pageIndex < photoPrintState.layoutResult!.totalPages - 1
                      ? 'always'
                      : 'auto',
                  overflow: 'hidden',
                }}
              >
                {page.photos.map((photo) => (
                  <React.Fragment key={photo.index}>
                    <div
                      style={{
                        position: 'absolute',
                        left: `${photo.xMm}mm`,
                        top: `${photo.yMm}mm`,
                        width: `${photo.widthMm}mm`,
                        height: `${photo.heightMm}mm`,
                        overflow: 'hidden',
                      }}
                    >
                      <img
                        src={
                          (photo.sizeLabel && photoPrintState.highResUrls?.[photo.sizeLabel]) ||
                          photoPrintState.highResUrl ||
                          photoPrintState.project!.sourceImage.dataUrl
                        }
                        alt=""
                        style={
                          photo.rotated90
                            ? {
                                position: 'absolute',
                                left: '50%',
                                top: '50%',
                                width: `${photo.heightMm}mm`,
                                height: `${photo.widthMm}mm`,
                                transform: 'translate(-50%, -50%) rotate(90deg)',
                                objectFit: 'cover',
                              }
                            : {
                                width: '100%',
                                height: '100%',
                                objectFit: 'cover',
                              }
                        }
                      />
                    </div>
                    {photoPrintState.project!.printLayout.showCutMarks && (
                      <div
                        data-print-cut-mark="true"
                        style={{
                          position: 'absolute',
                          left: `${photo.xMm - 2.2}mm`,
                          top: `${photo.yMm - 2.2}mm`,
                          width: `${photo.widthMm + 4.4}mm`,
                          height: `${photo.heightMm + 4.4}mm`,
                          pointerEvents: 'none',
                        }}
                      >
                        <span style={{ position: 'absolute', left: 0, top: '2.2mm', width: '2.2mm', height: '0.2mm', backgroundColor: '#6B7280' }} />
                        <span style={{ position: 'absolute', left: '2.2mm', top: 0, width: '0.2mm', height: '2.2mm', backgroundColor: '#6B7280' }} />
                        <span style={{ position: 'absolute', right: 0, top: '2.2mm', width: '2.2mm', height: '0.2mm', backgroundColor: '#6B7280' }} />
                        <span style={{ position: 'absolute', right: '2.2mm', top: 0, width: '0.2mm', height: '2.2mm', backgroundColor: '#6B7280' }} />
                        <span style={{ position: 'absolute', left: 0, bottom: '2.2mm', width: '2.2mm', height: '0.2mm', backgroundColor: '#6B7280' }} />
                        <span style={{ position: 'absolute', left: '2.2mm', bottom: 0, width: '0.2mm', height: '2.2mm', backgroundColor: '#6B7280' }} />
                        <span style={{ position: 'absolute', right: 0, bottom: '2.2mm', width: '2.2mm', height: '0.2mm', backgroundColor: '#6B7280' }} />
                        <span style={{ position: 'absolute', right: '2.2mm', bottom: 0, width: '0.2mm', height: '2.2mm', backgroundColor: '#6B7280' }} />
                      </div>
                    )}
                  </React.Fragment>
                ))}
              </div>
            ))}
          </div>
        )}

      {/* Print Sheet: In Ảnh multi-photo exact-mm sheet when in photo-print mode */}
      {!officePrintHtml &&
        activeModule === 'photo-print' &&
        batchPhotoPrintState &&
        batchPhotoPrintState.layoutResult.fits &&
        batchPhotoPrintState.layoutResult.pages.length > 0 && (() => {
          const itemById = new Map(batchPhotoPrintState.items.map((item) => [item.id, item]));
          const { options, layoutResult } = batchPhotoPrintState;
          return (
            <div
              data-testid="batch-photo-print-sheet"
              className="print-only-sheet hidden print:block"
            >
              {layoutResult.pages.map((page) => (
                <div
                  key={page.pageIndex}
                  data-print-page={page.pageIndex + 1}
                  style={{
                    width: `${page.paperWidthMm}mm`,
                    height: `${page.paperHeightMm}mm`,
                    position: 'relative',
                    backgroundColor: '#FFFFFF',
                    breakAfter:
                      page.pageIndex < layoutResult.totalPages - 1 ? 'page' : 'auto',
                    pageBreakAfter:
                      page.pageIndex < layoutResult.totalPages - 1 ? 'always' : 'auto',
                    overflow: 'hidden',
                  }}
                >
                  {page.slots.map((slot) => {
                    const item = itemById.get(slot.photoId);
                    if (!item) return null;
                    const insets = computeSlotFrameInsetsMm({
                      slotWidthMm: slot.widthMm,
                      slotHeightMm: slot.heightMm,
                      frameStyle: options.frameStyle,
                      innerBorderMm: options.innerBorderMm,
                      effectiveRotationDeg: slot.effectiveRotationDeg,
                    });
                    const innerW = Math.max(1, slot.widthMm - insets.leftMm - insets.rightMm);
                    const innerH = Math.max(1, slot.heightMm - insets.topMm - insets.bottomMm);
                    const rot = slot.effectiveRotationDeg;
                    const isSideways = rot === 90 || rot === 270;
                    const prepared = batchPhotoPrintState.preparedSlotVisuals?.[item.id];
                    const useBaked = Boolean(prepared?.bakedSlotTransform);
                    const printSrc =
                      prepared?.dataUrl ??
                      batchPhotoPrintState.enhancedDataUrls?.[item.id] ??
                      item.dataUrl;

                    return (
                      <React.Fragment key={`${page.pageIndex}-${slot.slotIndex}`}>
                        <div
                          style={{
                            position: 'absolute',
                            left: `${slot.xMm}mm`,
                            top: `${slot.yMm}mm`,
                            width: `${slot.widthMm}mm`,
                            height: `${slot.heightMm}mm`,
                            boxSizing: 'border-box',
                            backgroundColor: '#FFFFFF',
                            border: insets.hasFrame ? '0.15mm solid #CEDBDB' : 'none',
                            overflow: 'hidden',
                          }}
                        >
                          <div
                            style={{
                              position: 'absolute',
                              left: `${insets.leftMm}mm`,
                              top: `${insets.topMm}mm`,
                              width: `${innerW}mm`,
                              height: `${innerH}mm`,
                              overflow: 'hidden',
                              backgroundColor: '#FFFFFF',
                              boxSizing: 'border-box',
                              border: insets.isPolaroid
                                ? '0.12mm solid rgba(15, 23, 42, 0.14)'
                                : 'none',
                            }}
                          >
                            <img
                              src={printSrc}
                              alt=""
                              style={
                                useBaked
                                  ? {
                                      width: '100%',
                                      height: '100%',
                                      objectFit: 'cover',
                                    }
                                  : isSideways
                                    ? {
                                        position: 'absolute',
                                        left: '50%',
                                        top: '50%',
                                        width: `${innerH}mm`,
                                        height: `${innerW}mm`,
                                        transform: `translate(-50%, -50%) rotate(${rot}deg)`,
                                        objectFit: options.fitMode,
                                      }
                                    : {
                                        width: '100%',
                                        height: '100%',
                                        transform: rot === 180 ? 'rotate(180deg)' : undefined,
                                        objectFit: options.fitMode,
                                      }
                              }
                            />
                          </div>
                        </div>

                        {options.showCutMarks && (
                          <div
                            data-print-cut-mark="true"
                            style={{
                              position: 'absolute',
                              left: `${slot.xMm - 2.2}mm`,
                              top: `${slot.yMm - 2.2}mm`,
                              width: `${slot.widthMm + 4.4}mm`,
                              height: `${slot.heightMm + 4.4}mm`,
                              pointerEvents: 'none',
                            }}
                          >
                            <span style={{ position: 'absolute', left: 0, top: '2.2mm', width: '2.2mm', height: '0.2mm', backgroundColor: '#6B7280' }} />
                            <span style={{ position: 'absolute', left: '2.2mm', top: 0, width: '0.2mm', height: '2.2mm', backgroundColor: '#6B7280' }} />
                            <span style={{ position: 'absolute', right: 0, top: '2.2mm', width: '2.2mm', height: '0.2mm', backgroundColor: '#6B7280' }} />
                            <span style={{ position: 'absolute', right: '2.2mm', top: 0, width: '0.2mm', height: '2.2mm', backgroundColor: '#6B7280' }} />
                            <span style={{ position: 'absolute', left: 0, bottom: '2.2mm', width: '2.2mm', height: '0.2mm', backgroundColor: '#6B7280' }} />
                            <span style={{ position: 'absolute', left: '2.2mm', bottom: 0, width: '0.2mm', height: '2.2mm', backgroundColor: '#6B7280' }} />
                            <span style={{ position: 'absolute', right: 0, bottom: '2.2mm', width: '2.2mm', height: '0.2mm', backgroundColor: '#6B7280' }} />
                            <span style={{ position: 'absolute', right: '2.2mm', bottom: 0, width: '0.2mm', height: '2.2mm', backgroundColor: '#6B7280' }} />
                          </div>
                        )}
                      </React.Fragment>
                    );
                  })}
                </div>
              ))}
            </div>
          );
        })()}
    </>
  );
}
