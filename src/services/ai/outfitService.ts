export interface OutfitAIResult {
  imageDataUrl: string;
  modelUsed: string;
}

export async function checkAiHealth(): Promise<{ aiAvailable: boolean; model: string }> {
  try {
    const res = await fetch('/api/health');
    if (!res.ok) return { aiAvailable: false, model: 'gemini-3.1-flash-lite-image' };
    return (await res.json()) as { aiAvailable: boolean; model: string };
  } catch {
    return { aiAvailable: false, model: 'gemini-3.1-flash-lite-image' };
  }
}

export async function requestAiOutfitChange(params: {
  imageDataUrl: string;
  outfitPrompt: string;
  signal?: AbortSignal;
}): Promise<OutfitAIResult> {
  if (typeof navigator !== 'undefined' && !navigator.onLine) {
    throw new Error('Thiết bị đang ngoại tuyến (Offline). Cần kết nối mạng để dùng Trang phục AI.');
  }

  const response = await fetch('/api/ai/outfit', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    signal: params.signal,
    body: JSON.stringify({
      imageDataUrl: params.imageDataUrl,
      outfitPrompt: params.outfitPrompt,
    }),
  });

  const payload = (await response.json().catch(() => ({}))) as {
    imageDataUrl?: string;
    modelUsed?: string;
    message?: string;
  };

  if (!response.ok || !payload.imageDataUrl) {
    throw new Error(
      payload.message || 'Không thể thay trang phục bằng AI lúc này. Vui lòng thử lại sau.'
    );
  }

  return {
    imageDataUrl: payload.imageDataUrl,
    modelUsed: payload.modelUsed || 'gemini-3.1-flash-lite-image',
  };
}
