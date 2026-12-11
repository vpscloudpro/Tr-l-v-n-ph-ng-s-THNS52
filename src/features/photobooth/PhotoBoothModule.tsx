import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { FolderHeart, Home, Printer, Settings } from 'lucide-react';
import { CameraCaptureScreen } from '../camera/CameraCaptureScreen';
import { PhotoEditorScreen } from '../editor/PhotoEditorScreen';
import { ExportPrintScreen } from '../export/ExportPrintScreen';
import { PrintCalibrationScreen } from '../export/PrintCalibrationScreen';
import { PhotoSizeScreen } from '../photo-size/PhotoSizeScreen';
import { PrintLayoutScreen } from '../print-layout/PrintLayoutScreen';
import { MyPhotosScreen } from '../projects/MyPhotosScreen';
import { SettingsScreen } from '../settings/SettingsScreen';
import { useUndoRedo } from '../../hooks/useUndoRedo';
import {
  clearAllProjects,
  deleteProject,
  getActiveDraftProject,
  saveProject,
  setActiveDraftId,
} from '../../lib/idbStorage';
import { createThumbnailDataUrl, fileToSourceImage } from '../../lib/imageProcessor';
import { applyPaperSizeWithAutoFill, calculatePrintLayout } from '../../lib/printLayout';
import { createNewProject, duplicateProjectRecord } from '../../lib/projectSerializer';
import { HomeDashboard } from '../../pages/HomeDashboard';
import type {
  AppScreen,
  AppSettings,
  FaceAnalysisResult,
  PhotoEditState,
  PhotoProject,
  PhotoSize,
  PrintCalibrationSettings,
  PrintLayout,
  PrintLayoutResult,
  SourceImage,
} from '../../types/photobooth';

interface PhotoBoothModuleProps {
  settings: AppSettings;
  projects: PhotoProject[];
  onRefreshProjects: () => Promise<void>;
  onUpdateSettings: (next: AppSettings) => void;
  onFullscreenChange: (isFullscreen: boolean) => void;
  onPrintSheetStateChange: (state: {
    project: PhotoProject | null;
    layoutResult: PrintLayoutResult | null;
    highResUrl: string;
    highResUrls?: Record<string, string>;
  }) => void;
}

export const PhotoBoothModule: React.FC<PhotoBoothModuleProps> = ({
  settings,
  projects,
  onRefreshProjects,
  onUpdateSettings,
  onFullscreenChange,
  onPrintSheetStateChange,
}) => {
  const [screen, setScreen] = useState<AppScreen>('home');
  const [previousScreen, setPreviousScreen] = useState<AppScreen>('layout');
  const [activeProject, setActiveProject] = useState<PhotoProject | null>(null);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [printHighResPhotoUrl, setPrintHighResPhotoUrl] = useState<string>('');
  const [printHighResPhotoUrls, setPrintHighResPhotoUrls] = useState<
    Record<string, string> | undefined
  >(undefined);

  const {
    state: editState,
    setState: setEditState,
    resetHistory: resetEditHistory,
    undo,
    redo,
    canUndo,
    canRedo,
  } = useUndoRedo<PhotoEditState>(
    activeProject?.editState ??
      createNewProject(
        {
          id: 'init',
          dataUrl: '',
          width: 1,
          height: 1,
          mimeType: 'image/jpeg',
          fileName: '',
          capturedAt: 0,
          sourceType: 'upload',
        },
        settings
      ).editState
  );

  // Load last active draft once when PhotoBooth mounts
  useEffect(() => {
    let cancelled = false;
    getActiveDraftProject()
      .then((draft) => {
        if (cancelled || !draft) return;
        setActiveProject(draft);
        resetEditHistory(draft.editState);
      })
      .catch(() => undefined);
    return () => {
      cancelled = true;
    };
  }, [resetEditHistory]);

  const onFullscreenChangeRef = useRef(onFullscreenChange);
  onFullscreenChangeRef.current = onFullscreenChange;
  const onPrintSheetStateChangeRef = useRef(onPrintSheetStateChange);
  onPrintSheetStateChangeRef.current = onPrintSheetStateChange;

  const needsProject =
    screen === 'editor' || screen === 'size' || screen === 'layout' || screen === 'export';
  const effectiveScreen: AppScreen = needsProject && !activeProject ? 'home' : screen;

  // Let parent shell hide outer chrome when inside immersive full-screen PhotoBooth steps
  useEffect(() => {
    const immersive =
      effectiveScreen === 'camera' ||
      effectiveScreen === 'editor' ||
      effectiveScreen === 'size' ||
      effectiveScreen === 'layout' ||
      effectiveScreen === 'export' ||
      effectiveScreen === 'calibration';
    onFullscreenChangeRef.current(immersive);
    window.scrollTo(0, 0);
  }, [effectiveScreen]);

  // Reset fullscreen chrome only when PhotoBoothModule itself unmounts
  useEffect(() => {
    return () => {
      onFullscreenChangeRef.current(false);
    };
  }, []);

  // Debounced auto-save active project + editState
  const saveTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
  useEffect(() => {
    if (!activeProject) return;
    if (saveTimerRef.current) clearTimeout(saveTimerRef.current);
    saveTimerRef.current = setTimeout(async () => {
      try {
        const thumb = await createThumbnailDataUrl(
          activeProject.sourceImage,
          editState,
          activeProject.photoSize
        ).catch(() => activeProject.thumbnailDataUrl);

        const updated: PhotoProject = {
          ...activeProject,
          editState,
          thumbnailDataUrl: thumb,
          updatedAt: Date.now(),
        };
        await saveProject(updated);
        await onRefreshProjects();
      } catch (err) {
        if (err instanceof Error) setUploadError(err.message);
      }
    }, 450);

    return () => {
      if (saveTimerRef.current) clearTimeout(saveTimerRef.current);
    };
  }, [activeProject, editState, onRefreshProjects]);

  const activeLayoutResult = useMemo(() => {
    if (!activeProject) return null;
    return calculatePrintLayout({
      photoSize: activeProject.photoSize,
      layout: activeProject.printLayout,
      calibration: settings.calibration,
    });
  }, [activeProject, settings.calibration]);

  useEffect(() => {
    onPrintSheetStateChangeRef.current({
      project: activeProject,
      layoutResult: activeLayoutResult,
      highResUrl: printHighResPhotoUrl,
      highResUrls: printHighResPhotoUrls,
    });
  }, [activeProject, activeLayoutResult, printHighResPhotoUrl, printHighResPhotoUrls]);

  const handlePreparePrintSheet = useCallback(
    (url: string, urls?: Record<string, string>) => {
      setPrintHighResPhotoUrl(url);
      setPrintHighResPhotoUrls(urls);
    },
    []
  );

  const startProjectFromSource = async (
    source: SourceImage,
    _analysis?: FaceAnalysisResult
  ) => {
    setUploadError(null);
    const created = createNewProject(source, settings);
    try {
      created.thumbnailDataUrl = await createThumbnailDataUrl(
        source,
        created.editState,
        created.photoSize
      );
      const saved = await saveProject(created);
      setActiveProject(saved);
      resetEditHistory(saved.editState);
      await onRefreshProjects();
      setScreen('editor');
    } catch (err) {
      setActiveProject(created);
      resetEditHistory(created.editState);
      setScreen('editor');
      if (err instanceof Error) setUploadError(err.message);
    }
  };

  const handleUploadFromHome = async (file: File) => {
    setUploadError(null);
    try {
      const source = await fileToSourceImage(file, 'upload');
      await startProjectFromSource(source);
    } catch (err) {
      setUploadError(err instanceof Error ? err.message : 'Không thể mở tệp ảnh.');
    }
  };

  const handleOpenProject = async (project: PhotoProject, targetScreen: AppScreen) => {
    setActiveProject(project);
    resetEditHistory(project.editState);
    await setActiveDraftId(project.id);
    setScreen(targetScreen);
  };

  const handleRenameProject = async (id: string, newName: string) => {
    const target = projects.find((p) => p.id === id);
    if (!target) return;
    const updated = { ...target, name: newName, updatedAt: Date.now() };
    await saveProject(updated);
    if (activeProject?.id === id) setActiveProject(updated);
    await onRefreshProjects();
  };

  const handleDuplicateProject = async (project: PhotoProject) => {
    const copy = duplicateProjectRecord(project);
    await saveProject(copy);
    await onRefreshProjects();
  };

  const handleDeleteProject = async (id: string) => {
    await deleteProject(id);
    if (activeProject?.id === id) setActiveProject(null);
    await onRefreshProjects();
  };

  const handleClearAll = async () => {
    await clearAllProjects();
    setActiveProject(null);
    await onRefreshProjects();
  };

  const handleChangePhotoSize = (size: PhotoSize) => {
    if (!activeProject) return;
    const syncedLayout = applyPaperSizeWithAutoFill({
      paperId: activeProject.printLayout.paperId,
      photoSize: size,
      layout: activeProject.printLayout,
      calibration: settings.calibration,
    });
    setActiveProject({
      ...activeProject,
      photoSize: size,
      printLayout: syncedLayout,
      updatedAt: Date.now(),
    });
  };

  const handleChangePrintLayout = (layout: PrintLayout) => {
    if (!activeProject) return;
    setActiveProject({ ...activeProject, printLayout: layout, updatedAt: Date.now() });
  };

  const handleSaveCalibration = (nextCal: PrintCalibrationSettings) => {
    onUpdateSettings({ ...settings, calibration: nextCal });
  };

  const handleOpenCalibration = () => {
    setPreviousScreen(screen);
    setScreen('calibration');
  };

  const showSubNav =
    effectiveScreen === 'home' || effectiveScreen === 'photos' || effectiveScreen === 'settings';

  const handleSafeNavigate = (next: AppScreen) => {
    const requiresProject =
      next === 'editor' || next === 'size' || next === 'layout' || next === 'export';
    if (requiresProject) {
      if (activeProject) {
        setScreen(next);
        return;
      }
      if (projects[0]) {
        void handleOpenProject(projects[0], next);
        return;
      }
      setScreen('photos');
      return;
    }
    setScreen(next);
  };

  return (
    <div className="min-h-full">
      {/* Sub-navigation bar inside PhotoBooth dedicated menu */}
      {showSubNav && (
        <div className="border-b border-[#DCE7E6] bg-white px-2.5 py-1.5 sm:px-4 dark:border-[#1E353A] dark:bg-[#101F23]">
          <div className="mx-auto flex max-w-6xl items-center gap-1.5 overflow-x-auto">
            {(
              [
                { id: 'home' as AppScreen, label: 'Studio Ảnh thẻ', icon: Home, target: 'home' as AppScreen },
                { id: 'photos' as AppScreen, label: `Ảnh của tôi (${projects.length})`, icon: FolderHeart, target: 'photos' as AppScreen },
                {
                  id: 'layout' as AppScreen,
                  label: 'Ghép & In ảnh thẻ',
                  icon: Printer,
                  target: (activeProject || projects[0] ? 'layout' : 'photos') as AppScreen,
                },
                { id: 'settings' as AppScreen, label: 'Cài đặt PhotoBooth', icon: Settings, target: 'settings' as AppScreen },
              ]
            ).map((tab) => {
              const Icon = tab.icon;
              const active = effectiveScreen === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => handleSafeNavigate(tab.target)}
                  className={`inline-flex min-h-[32px] sm:min-h-[34px] items-center gap-1.5 rounded-lg px-2.5 text-[11px] sm:text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
                    active
                      ? 'bg-[#009E8F] text-white'
                      : 'text-[#526C72] hover:bg-[#EBF5F3] hover:text-[#152B30] dark:text-[#93B0B5] dark:hover:bg-[#172D32]'
                  }`}
                >
                  <Icon className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>{tab.label}</span>
                </button>
              );
            })}
          </div>
        </div>
      )}

      {effectiveScreen === 'home' && (
        <HomeDashboard
          embedded
          recentProjects={projects}
          onStartCamera={() => setScreen('camera')}
          onUploadFile={handleUploadFromHome}
          onOpenProject={handleOpenProject}
          onDeleteProject={handleDeleteProject}
          onNavigate={handleSafeNavigate}
          uploadError={uploadError}
        />
      )}

      {effectiveScreen === 'camera' && (
        <CameraCaptureScreen
          defaultFacing={settings.defaultCamera}
          onBack={() => setScreen('home')}
          onCaptured={startProjectFromSource}
        />
      )}

      {effectiveScreen === 'editor' && activeProject && (
        <PhotoEditorScreen
          project={activeProject}
          editState={editState}
          canUndo={canUndo}
          canRedo={canRedo}
          onChangeEditState={(next, record = true) => setEditState(next, record)}
          onUndo={undo}
          onRedo={redo}
          onBackHome={() => setScreen('home')}
          onStepNavigate={handleSafeNavigate}
          onNext={() => setScreen('size')}
        />
      )}

      {effectiveScreen === 'size' && activeProject && (
        <PhotoSizeScreen
          project={activeProject}
          editState={editState}
          onChangePhotoSize={handleChangePhotoSize}
          onBack={() => setScreen('editor')}
          onStepNavigate={handleSafeNavigate}
          onNext={() => setScreen('layout')}
        />
      )}

      {effectiveScreen === 'layout' && activeProject && (
        <PrintLayoutScreen
          project={activeProject}
          editState={editState}
          calibration={settings.calibration}
          onChangePrintLayout={handleChangePrintLayout}
          onBack={() => setScreen('size')}
          onStepNavigate={handleSafeNavigate}
          onOpenCalibration={handleOpenCalibration}
          onNext={() => setScreen('export')}
        />
      )}

      {effectiveScreen === 'export' && activeProject && (
        <ExportPrintScreen
          project={activeProject}
          editState={editState}
          calibration={settings.calibration}
          onBack={() => setScreen('layout')}
          onStepNavigate={handleSafeNavigate}
          onOpenCalibration={handleOpenCalibration}
          onPreparePrintSheet={handlePreparePrintSheet}
        />
      )}

      {effectiveScreen === 'calibration' && (
        <PrintCalibrationScreen
          calibration={settings.calibration}
          onSaveCalibration={handleSaveCalibration}
          onBack={() => setScreen(previousScreen)}
        />
      )}

      {effectiveScreen === 'photos' && (
        <MyPhotosScreen
          projects={projects}
          onOpenProject={handleOpenProject}
          onRenameProject={handleRenameProject}
          onDuplicateProject={handleDuplicateProject}
          onDeleteProject={handleDeleteProject}
          onClearAll={handleClearAll}
          onStartNew={() => setScreen('home')}
        />
      )}

      {effectiveScreen === 'settings' && (
        <SettingsScreen
          embedded
          settings={settings}
          onUpdateSettings={onUpdateSettings}
          onOpenCalibration={handleOpenCalibration}
          onClearAllProjects={handleClearAll}
        />
      )}
    </div>
  );
};
