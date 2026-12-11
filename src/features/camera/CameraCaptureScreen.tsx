import React, { useCallback, useEffect, useRef, useState } from 'react';
import {
  AlertCircle,
  ArrowLeft,
  Camera,
  Check,
  FlipHorizontal2,
  ImagePlus,
  RefreshCw,
  RotateCcw,
  SwitchCamera,
} from 'lucide-react';
import {
  buildCameraConstraints,
  buildCameraDeviceOptions,
  DEFAULT_CAMERA_MIRROR,
  inferCameraFacingFromLabel,
  pickNextCameraTarget,
  shouldMirrorCameraFrame,
  type CameraDeviceOption,
} from '../../lib/cameraHelpers';
import { fileToSourceImage } from '../../lib/imageProcessor';
import { analyzePortraitImage } from '../face-detection/faceDetector';
import type {
  CameraFacing,
  FaceAnalysisResult,
  SourceImage,
} from '../../types/photobooth';

interface CameraCaptureScreenProps {
  defaultFacing: CameraFacing;
  onBack: () => void;
  onCaptured: (source: SourceImage, analysis?: FaceAnalysisResult) => void;
}

export const CameraCaptureScreen: React.FC<CameraCaptureScreenProps> = ({
  defaultFacing,
  onBack,
  onCaptured,
}) => {
  const videoRef = useRef<HTMLVideoElement>(null);
  const streamRef = useRef<MediaStream | null>(null);
  const requestIdRef = useRef(0);
  const galleryInputRef = useRef<HTMLInputElement>(null);
  const nativeCamInputRef = useRef<HTMLInputElement>(null);

  const [facing, setFacing] = useState<CameraFacing>(defaultFacing);
  const [selectedDeviceId, setSelectedDeviceId] = useState<string | undefined>(undefined);
  const [activeDeviceId, setActiveDeviceId] = useState<string | undefined>(undefined);
  const [availableCameras, setAvailableCameras] = useState<CameraDeviceOption[]>([]);
  const [mirrorCamera, setMirrorCamera] = useState<boolean>(DEFAULT_CAMERA_MIRROR);
  const [cameraState, setCameraState] = useState<
    'starting' | 'ready' | 'denied' | 'no-device' | 'unsupported' | 'error'
  >('starting');
  const [cameraErrorMsg, setCameraErrorMsg] = useState<string>('');
  const [capturedPreview, setCapturedPreview] = useState<{
    source: SourceImage;
    analysis: FaceAnalysisResult;
  } | null>(null);
  const [faceGuidance, setFaceGuidance] = useState<FaceAnalysisResult>({
    faceCount: 0,
    rollDegrees: 0,
    lightingScore: 0.6,
    statusCode: 'center',
    message: 'Đưa khuôn mặt vào giữa khung',
    engine: 'local-analyzer',
  });
  const [busy, setBusy] = useState(false);

  const stopStream = useCallback(() => {
    if (streamRef.current) {
      streamRef.current.getTracks().forEach((t) => t.stop());
      streamRef.current = null;
    }
    if (videoRef.current) {
      videoRef.current.srcObject = null;
    }
  }, []);

  const refreshCameraList = useCallback(async () => {
    if (!navigator.mediaDevices?.enumerateDevices) return;
    try {
      const devices = await navigator.mediaDevices.enumerateDevices();
      setAvailableCameras(buildCameraDeviceOptions(devices));
    } catch {
      // ignore permission/enumeration quirks
    }
  }, []);

  const startCamera = useCallback(
    async (targetFacing: CameraFacing, targetDeviceId?: string) => {
      const myReqId = ++requestIdRef.current;
      const hadStream = Boolean(streamRef.current);
      stopStream();
      setCameraState('starting');
      setCameraErrorMsg('');

      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
        setCameraState('unsupported');
        setCameraErrorMsg(
          'Trình duyệt hoặc kết nối hiện tại không hỗ trợ getUserMedia (cần HTTPS hoặc localhost). Bạn có thể dùng nút Mở camera hệ thống hoặc Chọn ảnh bên dưới.'
        );
        return;
      }

      // Give mobile camera HAL a brief moment to release hardware when switching lenses
      if (hadStream) {
        await new Promise((r) => setTimeout(r, 60));
        if (requestIdRef.current !== myReqId) return;
      }

      const attempts = buildCameraConstraints({
        facing: targetFacing,
        deviceId: targetDeviceId,
      });

      let stream: MediaStream | null = null;
      let lastErr: unknown = null;

      for (const constraints of attempts) {
        try {
          stream = await navigator.mediaDevices.getUserMedia(constraints);
          break;
        } catch (err) {
          lastErr = err;
          const name = err instanceof DOMException ? err.name : '';
          // Stop retrying immediately on hard permission / missing device errors
          if (
            name === 'NotAllowedError' ||
            name === 'PermissionDeniedError' ||
            name === 'NotFoundError' ||
            name === 'DevicesNotFoundError'
          ) {
            break;
          }
        }
      }

      if (requestIdRef.current !== myReqId) {
        stream?.getTracks().forEach((t) => t.stop());
        return;
      }

      if (stream) {
        streamRef.current = stream;
        const videoTrack = stream.getVideoTracks()[0];
        const trackSettings = videoTrack?.getSettings?.();
        if (trackSettings?.deviceId) {
          setActiveDeviceId(trackSettings.deviceId);
        }
        if (videoRef.current) {
          videoRef.current.srcObject = stream;
          await videoRef.current.play().catch(() => undefined);
        }
        setCameraState('ready');
        void refreshCameraList();
        return;
      }

      const name = lastErr instanceof DOMException ? lastErr.name : '';
      if (name === 'NotAllowedError' || name === 'PermissionDeniedError') {
        setCameraState('denied');
        setCameraErrorMsg(
          'Bạn đã từ chối quyền truy cập camera. Hãy bật quyền Camera trong cài đặt trình duyệt hoặc chọn ảnh có sẵn từ thiết bị.'
        );
      } else if (name === 'NotFoundError' || name === 'DevicesNotFoundError') {
        setCameraState('no-device');
        setCameraErrorMsg(
          'Không tìm thấy thiết bị camera khả dụng. Bạn vẫn có thể chọn ảnh chân dung từ thư viện.'
        );
      } else {
        setCameraState('error');
        setCameraErrorMsg(
          'Không thể khởi động camera lúc này. Thử đổi camera hoặc dùng nút chọn ảnh từ thiết bị.'
        );
      }
    },
    [stopStream, refreshCameraList]
  );

  useEffect(() => {
    if (!capturedPreview) {
      void startCamera(facing, selectedDeviceId);
    }
    return () => {
      stopStream();
    };
  }, [facing, selectedDeviceId, capturedPreview, startCamera, stopStream]);

  useEffect(() => {
    const mediaDevices = navigator.mediaDevices;
    if (!mediaDevices?.addEventListener) return;
    const handleDeviceChange = () => {
      void refreshCameraList();
    };
    mediaDevices.addEventListener('devicechange', handleDeviceChange);
    return () => {
      mediaDevices.removeEventListener('devicechange', handleDeviceChange);
    };
  }, [refreshCameraList]);

  // Live face guidance loop (~2.5 fps to keep low-end phones cool and responsive)
  useEffect(() => {
    if (cameraState !== 'ready' || capturedPreview) return;

    let cancelled = false;
    const timer = setInterval(async () => {
      const video = videoRef.current;
      if (!video || video.readyState < 2 || cancelled) return;
      try {
        const result = await analyzePortraitImage(video);
        if (!cancelled) setFaceGuidance(result);
      } catch {
        // ignore transient frame error
      }
    }, 450);

    return () => {
      cancelled = true;
      clearInterval(timer);
    };
  }, [cameraState, capturedPreview]);

  const handleSelectFacing = (nextFacing: CameraFacing) => {
    if (capturedPreview) return;
    const matched = availableCameras.find((cam) => cam.inferredFacing === nextFacing);
    setFacing(nextFacing);
    setSelectedDeviceId(matched?.deviceId);
  };

  const handleQuickSwitchCamera = () => {
    if (capturedPreview) return;
    const next = pickNextCameraTarget({
      currentFacing: facing,
      currentDeviceId: activeDeviceId ?? selectedDeviceId,
      devices: availableCameras,
    });
    setFacing(next.facing);
    setSelectedDeviceId(next.deviceId);
  };

  const handleSelectDevice = (deviceId: string) => {
    if (capturedPreview) return;
    const chosen = availableCameras.find((c) => c.deviceId === deviceId);
    const inferred = chosen ? chosen.inferredFacing : inferCameraFacingFromLabel('');
    if (inferred !== 'unknown') {
      setFacing(inferred);
    }
    setSelectedDeviceId(deviceId || undefined);
  };

  const handleCapture = async () => {
    const video = videoRef.current;
    if (!video || video.readyState < 2) return;
    setBusy(true);

    try {
      const vw = video.videoWidth || 1080;
      const vh = video.videoHeight || 1440;
      const canvas = document.createElement('canvas');
      canvas.width = vw;
      canvas.height = vh;
      const ctx = canvas.getContext('2d');
      if (!ctx) throw new Error('Không thể tạo ảnh chụp.');

      // Preserve true un-mirrored camera orientation by default;
      // only flip horizontally when the user explicitly turns on mirror mode.
      if (shouldMirrorCameraFrame(mirrorCamera)) {
        ctx.translate(vw, 0);
        ctx.scale(-1, 1);
      }
      ctx.drawImage(video, 0, 0, vw, vh);
      ctx.setTransform(1, 0, 0, 1, 0, 0);

      const dataUrl = canvas.toDataURL('image/jpeg', 0.95);
      const analysis = await analyzePortraitImage(canvas);

      stopStream();
      setCapturedPreview({
        source: {
          id: `cam_${Date.now()}`,
          dataUrl,
          width: vw,
          height: vh,
          mimeType: 'image/jpeg',
          fileName: `chup_anh_the_${Date.now()}.jpg`,
          capturedAt: Date.now(),
          sourceType: 'camera',
        },
        analysis,
      });
    } catch (err) {
      setCameraErrorMsg(err instanceof Error ? err.message : 'Lỗi khi chụp ảnh.');
    } finally {
      setBusy(false);
    }
  };

  const handleFileInput = async (
    e: React.ChangeEvent<HTMLInputElement>,
    sourceType: 'camera' | 'upload'
  ) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    setBusy(true);
    setCameraErrorMsg('');
    try {
      const source = await fileToSourceImage(file, sourceType);
      const img = new Image();
      img.src = source.dataUrl;
      await new Promise<void>((res, rej) => {
        img.onload = () => res();
        img.onerror = () => rej(new Error('Không thể tải ảnh đã chọn.'));
      });
      const analysis = await analyzePortraitImage(img);
      stopStream();
      setCapturedPreview({ source, analysis });
    } catch (err) {
      setCameraErrorMsg(err instanceof Error ? err.message : 'Tệp ảnh không hợp lệ.');
    } finally {
      setBusy(false);
    }
  };

  const isMirrored = shouldMirrorCameraFrame(mirrorCamera);

  const guidanceColor =
    faceGuidance.statusCode === 'ready'
      ? 'bg-[#009E8F] text-white'
      : faceGuidance.statusCode === 'low-light' || faceGuidance.statusCode === 'multi-face'
        ? 'bg-[#DC3545] text-white'
        : 'bg-slate-900/80 text-white';

  return (
    <div className="flex min-h-screen flex-col bg-[#0A1619] text-white">
      {/* Top Bar */}
      <header className="flex h-11 sm:h-13 items-center justify-between border-b border-white/10 px-2.5 sm:px-3 pt-safe">
        <button
          type="button"
          onClick={() => {
            stopStream();
            onBack();
          }}
          className="flex min-h-[34px] sm:min-h-[40px] items-center gap-1 rounded-lg px-2 text-xs sm:text-sm font-medium text-white hover:bg-white/10"
        >
          <ArrowLeft className="h-4 w-4" aria-hidden="true" />
          <span>Quay lại</span>
        </button>

        <h1 className="text-xs sm:text-sm font-semibold">Chụp ảnh thẻ</h1>

        <button
          type="button"
          onClick={handleQuickSwitchCamera}
          disabled={Boolean(capturedPreview)}
          aria-label="Đổi camera trước hoặc sau"
          className="flex min-h-[32px] sm:min-h-[36px] items-center gap-1 rounded-lg border border-white/15 bg-white/10 px-2.5 text-xs font-semibold text-white hover:bg-white/20 disabled:opacity-40"
        >
          <SwitchCamera className="h-3.5 w-3.5" aria-hidden="true" />
          <span>Đổi cam</span>
        </button>
      </header>

      {/* Main Viewfinder */}
      <div className="flex flex-1 flex-col items-center justify-center p-2.5 sm:p-4">
        {capturedPreview ? (
          <div className="w-full max-w-[300px] sm:max-w-sm space-y-2.5 sm:space-y-3.5">
            <div className="relative aspect-[3/4] w-full overflow-hidden rounded-xl sm:rounded-2xl border border-white/15 bg-black">
              <img
                src={capturedPreview.source.dataUrl}
                alt="Ảnh chân dung vừa chụp"
                className="h-full w-full object-cover"
              />
            </div>

            <div className="rounded-xl border border-white/15 bg-white/10 px-3 py-2 text-xs leading-snug text-white/90">
              <div className="font-semibold">
                Kiểm tra khuôn mặt: {capturedPreview.analysis.message}
              </div>
              <div className="mt-0.5 text-[11px] text-white/70">
                Kích thước gốc: {capturedPreview.source.width}×{capturedPreview.source.height} px · Bạn vẫn có thể căn chỉnh lại ở bước tiếp theo.
              </div>
            </div>

            <div className="grid grid-cols-2 gap-2">
              <button
                type="button"
                onClick={() => setCapturedPreview(null)}
                className="flex min-h-[38px] sm:min-h-[44px] items-center justify-center gap-1.5 rounded-xl border border-white/25 bg-white/10 px-3 text-xs sm:text-sm font-semibold text-white hover:bg-white/20"
              >
                <RotateCcw className="h-4 w-4" aria-hidden="true" />
                <span>Chụp lại</span>
              </button>
              <button
                type="button"
                onClick={() => onCaptured(capturedPreview.source, capturedPreview.analysis)}
                className="flex min-h-[38px] sm:min-h-[44px] items-center justify-center gap-1.5 rounded-xl bg-[#009E8F] px-3 text-xs sm:text-sm font-semibold text-white hover:bg-[#008679]"
              >
                <Check className="h-4 w-4" aria-hidden="true" />
                <span>Dùng ảnh này</span>
              </button>
            </div>
          </div>
        ) : (
          <div className="w-full max-w-[300px] sm:max-w-sm space-y-2.5 sm:space-y-3">
            <div className="relative aspect-[3/4] w-full overflow-hidden rounded-xl sm:rounded-2xl border border-white/15 bg-slate-950">
              {cameraState === 'ready' || cameraState === 'starting' ? (
                <>
                  <video
                    ref={videoRef}
                    data-testid="camera-live-video"
                    data-mirrored={isMirrored ? 'true' : 'false'}
                    data-facing={facing}
                    playsInline
                    muted
                    autoPlay
                    className={`h-full w-full object-cover ${isMirrored ? '-scale-x-100' : ''}`}
                  />

                  {/* Portrait Silhouette & Alignment Guide */}
                  <svg
                    viewBox="0 0 300 400"
                    className="pointer-events-none absolute inset-0 h-full w-full"
                    aria-hidden="true"
                  >
                    {/* Safe outer margin */}
                    <rect
                      x="18"
                      y="18"
                      width="264"
                      height="364"
                      rx="14"
                      fill="none"
                      stroke="rgba(255,255,255,0.28)"
                      strokeWidth="1.2"
                      strokeDasharray="6 6"
                    />
                    {/* Center axis */}
                    <line
                      x1="150"
                      y1="28"
                      x2="150"
                      y2="372"
                      stroke="rgba(0,198,172,0.45)"
                      strokeWidth="1"
                      strokeDasharray="4 4"
                    />
                    {/* Eye alignment line */}
                    <line
                      x1="54"
                      y1="168"
                      x2="246"
                      y2="168"
                      stroke="rgba(0,198,172,0.55)"
                      strokeWidth="1"
                      strokeDasharray="4 4"
                    />
                    {/* Head oval & shoulder outline */}
                    <ellipse
                      cx="150"
                      cy="168"
                      rx="66"
                      ry="88"
                      fill="none"
                      stroke={faceGuidance.statusCode === 'ready' ? '#00C6AC' : '#FFFFFF'}
                      strokeWidth="2"
                      strokeOpacity="0.88"
                    />
                    <path
                      d="M 46 378 C 52 316, 94 282, 150 282 C 206 282, 248 316, 254 378"
                      fill="none"
                      stroke="rgba(255,255,255,0.72)"
                      strokeWidth="2"
                      strokeDasharray="7 5"
                    />
                  </svg>

                  {/* Real-time guidance banner */}
                  <div className="absolute left-3 right-3 top-3 flex justify-center">
                    <div
                      role="status"
                      aria-live="polite"
                      className={`rounded-xl px-3 py-1.5 text-center text-xs font-semibold shadow-md backdrop-blur-sm ${guidanceColor}`}
                    >
                      {cameraState === 'starting'
                        ? 'Đang khởi động camera...'
                        : faceGuidance.message}
                    </div>
                  </div>
                </>
              ) : (
                <div className="flex h-full flex-col items-center justify-center p-4 text-center">
                  <AlertCircle className="h-8 w-8 text-amber-400 sm:h-10 sm:w-10" aria-hidden="true" />
                  <h2 className="mt-2.5 text-sm font-semibold sm:text-base">Camera chưa sẵn sàng</h2>
                  <p className="mt-1 text-xs leading-relaxed text-white/75">{cameraErrorMsg}</p>
                  <div className="mt-3 flex flex-wrap justify-center gap-2">
                    <button
                      type="button"
                      onClick={() => void startCamera(facing, selectedDeviceId)}
                      className="inline-flex min-h-[36px] items-center gap-1.5 rounded-lg bg-white/15 px-3 text-xs font-semibold hover:bg-white/25 sm:min-h-[40px] sm:rounded-xl whitespace-nowrap"
                    >
                      <RefreshCw className="h-3.5 w-3.5 sm:h-4 sm:w-4" aria-hidden="true" />
                      <span>Thử lại camera</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => nativeCamInputRef.current?.click()}
                      className="inline-flex min-h-[36px] items-center gap-1.5 rounded-lg bg-[#009E8F] px-3 text-xs font-semibold hover:bg-[#008679] sm:min-h-[40px] sm:rounded-xl whitespace-nowrap"
                    >
                      <Camera className="h-3.5 w-3.5 sm:h-4 sm:w-4" aria-hidden="true" />
                      <span>Mở camera hệ thống</span>
                    </button>
                  </div>
                </div>
              )}
            </div>

            {cameraErrorMsg && cameraState === 'ready' && (
              <div className="rounded-xl bg-[#DC3545]/20 px-3 py-2 text-xs text-red-200">
                {cameraErrorMsg}
              </div>
            )}

            {/* Mobile-friendly Camera Facing Selector & Optional Mirror Toggle */}
            <div className="space-y-1.5 rounded-xl border border-white/10 bg-white/5 p-2">
              <div className="flex items-center gap-1.5">
                <div
                  role="group"
                  aria-label="Chọn camera trước hoặc sau"
                  className="grid flex-1 grid-cols-2 gap-1 rounded-lg bg-black/35 p-0.5"
                >
                  <button
                    type="button"
                    aria-pressed={facing === 'user'}
                    onClick={() => handleSelectFacing('user')}
                    className={`min-h-[32px] sm:min-h-[36px] rounded-md px-2 text-xs font-semibold transition ${
                      facing === 'user'
                        ? 'bg-[#009E8F] text-white'
                        : 'text-white/75 hover:text-white'
                    }`}
                  >
                    Cam trước
                  </button>
                  <button
                    type="button"
                    aria-pressed={facing === 'environment'}
                    onClick={() => handleSelectFacing('environment')}
                    className={`min-h-[32px] sm:min-h-[36px] rounded-md px-2 text-xs font-semibold transition ${
                      facing === 'environment'
                        ? 'bg-[#009E8F] text-white'
                        : 'text-white/75 hover:text-white'
                    }`}
                  >
                    Cam sau
                  </button>
                </div>

                <button
                  type="button"
                  aria-pressed={isMirrored}
                  onClick={() => setMirrorCamera((prev) => !prev)}
                  className={`flex min-h-[34px] sm:min-h-[38px] shrink-0 items-center gap-1 rounded-lg border px-2.5 text-xs font-semibold transition ${
                    isMirrored
                      ? 'border-[#22D7BE] bg-[#009E8F]/25 text-[#22D7BE]'
                      : 'border-white/15 bg-white/5 text-white/80 hover:bg-white/10'
                  }`}
                >
                  <FlipHorizontal2 className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>{isMirrored ? 'Lật: Bật' : 'Không lật'}</span>
                </button>
              </div>

              {availableCameras.length > 1 && (
                <label className="flex items-center gap-2 pt-0.5 text-xs text-white/80">
                  <span className="shrink-0 font-medium">Ống kính:</span>
                  <select
                    aria-label="Chọn ống kính camera"
                    value={activeDeviceId ?? selectedDeviceId ?? availableCameras[0]?.deviceId ?? ''}
                    onChange={(e) => handleSelectDevice(e.target.value)}
                    className="h-8 sm:h-9 min-w-0 flex-1 rounded-lg border border-white/15 bg-[#0F2126] px-2 text-xs font-medium text-white"
                  >
                    {availableCameras.map((cam) => (
                      <option key={cam.deviceId} value={cam.deviceId}>
                        {cam.label}
                      </option>
                    ))}
                  </select>
                </label>
              )}
            </div>

            {/* Bottom Camera Controls */}
            <div className="flex items-center justify-between px-2 pt-0.5 pb-safe">
              <button
                type="button"
                onClick={() => galleryInputRef.current?.click()}
                className="flex min-h-[40px] flex-col items-center justify-center gap-0.5 rounded-lg px-2.5 text-[11px] font-medium text-white/90 hover:bg-white/10"
              >
                <ImagePlus className="h-4 w-4" aria-hidden="true" />
                <span>Thư viện</span>
              </button>

              <button
                type="button"
                onClick={handleCapture}
                disabled={cameraState !== 'ready' || busy}
                aria-label="Chụp ảnh"
                className="flex h-14 w-14 sm:h-16 sm:w-16 items-center justify-center rounded-full border-[3px] border-white bg-[#009E8F] shadow-lg transition active:scale-95 disabled:opacity-40"
              >
                <span className="h-10 w-10 sm:h-11 sm:w-11 rounded-full border-2 border-white/80 bg-white/20" />
              </button>

              <button
                type="button"
                onClick={() => nativeCamInputRef.current?.click()}
                className="flex min-h-[40px] flex-col items-center justify-center gap-0.5 rounded-lg px-2.5 text-[11px] font-medium text-white/90 hover:bg-white/10"
              >
                <Camera className="h-4 w-4" aria-hidden="true" />
                <span>Cam gốc</span>
              </button>
            </div>
          </div>
        )}
      </div>

      <input
        ref={galleryInputRef}
        type="file"
        accept="image/*"
        onChange={(e) => handleFileInput(e, 'upload')}
        className="hidden"
      />
      <input
        ref={nativeCamInputRef}
        type="file"
        accept="image/*"
        capture={facing}
        onChange={(e) => handleFileInput(e, 'camera')}
        className="hidden"
      />
    </div>
  );
};

