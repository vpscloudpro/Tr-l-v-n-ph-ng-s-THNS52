import 'dotenv/config';
import express from 'express';
import fs from 'node:fs';
import path from 'node:path';
import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';

const PORT = Number(process.env.PORT || 3000);
const IS_PROD = process.env.NODE_ENV === 'production';

function getGeminiClient(): GoogleGenAI | null {
  const apiKey = process.env.GEMINI_API_KEY?.trim();
  if (!apiKey || apiKey === 'MY_GEMINI_API_KEY') {
    return null;
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

async function runWithTimeout<T>(promise: Promise<T>, timeoutMs: number): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    return await Promise.race([
      promise,
      new Promise<T>((_, reject) => {
        timer = setTimeout(() => {
          reject(new Error('AI_TIMEOUT'));
        }, timeoutMs);
      }),
    ]);
  } finally {
    if (timer) clearTimeout(timer);
  }
}

async function callGeminiWithRetry(
  ai: GoogleGenAI,
  imageBase64: string,
  mimeType: string,
  outfitDescription: string
) {
  const prompt = [
    'Edit ONLY the clothing/attire below the neck/collar of the person in this ID portrait photo.',
    `Replace the person's outfit with: ${outfitDescription}.`,
    'CRITICAL CONSTRAINTS:',
    '- Preserve the exact face, facial features, eyes, nose, mouth, skin tone, hair, ears, head pose, and expression completely unchanged.',
    '- Keep the background color and lighting consistent.',
    '- Make the collar, shoulders, and clothing fit naturally and symmetrically for a formal ID portrait.',
  ].join('\n');

  let lastError: unknown;
  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      const response = await runWithTimeout(
        ai.models.generateContent({
          model: 'gemini-3.1-flash-lite-image',
          contents: {
            parts: [
              {
                inlineData: {
                  data: imageBase64,
                  mimeType,
                },
              },
              {
                text: prompt,
              },
            ],
          },
          config: {
            imageConfig: {
              aspectRatio: '3:4',
            },
          },
        }),
        35000
      );

      for (const part of response.candidates?.[0]?.content?.parts ?? []) {
        if (part.inlineData?.data) {
          const outMime = part.inlineData.mimeType ?? 'image/png';
          return {
            imageDataUrl: `data:${outMime};base64,${part.inlineData.data}`,
            modelUsed: 'gemini-3.1-flash-lite-image',
          };
        }
      }
      throw new Error('AI_NO_IMAGE_RETURNED');
    } catch (err) {
      lastError = err;
      const msg = err instanceof Error ? err.message : String(err);
      // Do not retry auth/quota/validation errors
      if (
        msg.includes('400') ||
        msg.includes('403') ||
        msg.includes('PERMISSION_DENIED') ||
        msg.includes('API_KEY') ||
        msg.includes('429') ||
        msg.includes('RESOURCE_EXHAUSTED')
      ) {
        throw err;
      }
      if (attempt === 0) {
        await new Promise((r) => setTimeout(r, 800));
      }
    }
  }
  throw lastError;
}

async function callGeminiOcrWithRetry(
  ai: GoogleGenAI,
  imageBase64: string,
  mimeType: string,
  mode: 'standard' | 'layout' | 'handwriting',
  language: 'vi+en' | 'vi' | 'en'
) {
  const languageHint =
    language === 'vi'
      ? 'Tài liệu chủ yếu bằng Tiếng Việt (giữ tuyệt đối chính xác toàn bộ dấu thanh điệu tiếng Việt).'
      : language === 'en'
        ? 'The document is primarily in English. Transcribe verbatim.'
        : 'Tài liệu có thể gồm Tiếng Việt và Tiếng Anh (giữ chính xác 100% dấu tiếng Việt, ký hiệu hành chính, mã số và thuật ngữ tiếng Anh).';

  const modeHint =
    mode === 'handwriting'
      ? 'Tài liệu có thể chứa chữ viết tay, ghi chú tay hoặc chữ ký. Đọc thật cẩn thận từng từ viết tay và số viết tay; không tự bịa nội dung không nhìn thấy.'
      : mode === 'layout'
        ? 'Ưu tiên nhận diện đầy đủ cấu trúc bảng biểu (tables với headers và rows rõ ràng), tiêu đề, danh sách đánh số, con dấu, số hiệu văn bản và các trường thông tin chính.'
        : 'Trích xuất đầy đủ, nguyên văn toàn bộ chữ in, chữ đánh máy, bảng biểu, số hiệu, ngày tháng và nội dung con dấu theo đúng thứ tự đọc tự nhiên từ trên xuống dưới, trái sang phải.';

  const systemInstruction = [
    'Bạn là hệ thống OCR văn phòng chuyên nghiệp cho văn bản hành chính Việt Nam (Nghị định 30/2020/NĐ-CP), biên bản, hóa đơn, hợp đồng, phiếu thu chi và bảng biểu.',
    'Quy tắc bắt buộc:',
    '1. Trích xuất NGUYÊN VĂN 100% chữ xuất hiện trong ảnh, KHÔNG tóm tắt, KHÔNG bỏ sót, KHÔNG tự suy diễn thông tin không có trong ảnh.',
    '2. Giữ chính xác tuyệt đối dấu tiếng Việt, số hiệu, ngày tháng, đơn vị tiền tệ và cấu trúc xuống dòng.',
    '3. Với mỗi khối văn bản (blocks), ước lượng tọa độ khung bao bbox theo định dạng [yMin, xMin, yMax, xMax] chuẩn hóa trong khoảng 0..1000.',
    '4. Nếu tài liệu có bảng biểu, điền đầy đủ mảng tables (title, headers, rows). Nếu không có bảng, trả về mảng rỗng [].',
    '5. Trích xuất các cặp thông tin cốt lõi (keyFields) như: Số hiệu, Ngày ban hành, Cơ quan/Đơn vị, Bên giao, Bên nhận, Tổng tiền, MST, Người ký... nếu xuất hiện trong ảnh.',
  ].join('\n');

  const prompt = [
    languageHint,
    modeHint,
    'Hãy thực hiện OCR toàn bộ trang tài liệu đính kèm và trả về JSON đúng schema.',
  ].join('\n');

  let lastError: unknown;
  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      const response = await runWithTimeout(
        ai.models.generateContent({
          model: 'gemini-4-hydrogen',
          contents: {
            parts: [
              {
                inlineData: {
                  data: imageBase64,
                  mimeType,
                },
              },
              {
                text: prompt,
              },
            ],
          },
          config: {
            systemInstruction,
            thinkingConfig: {
              thinkingLevel: ThinkingLevel.LOW,
            },
            responseMimeType: 'application/json',
            responseSchema: {
              type: Type.OBJECT,
              properties: {
                fullText: {
                  type: Type.STRING,
                  description: 'Toàn bộ văn bản trích xuất nguyên văn theo thứ tự đọc, giữ xuống dòng tự nhiên.',
                },
                language: {
                  type: Type.STRING,
                  description: 'Ngôn ngữ chính phát hiện được, ví dụ: Tiếng Việt, Việt - Anh, Tiếng Anh.',
                },
                documentType: {
                  type: Type.STRING,
                  description: 'Phân loại ngắn gọn tài liệu, ví dụ: Biên bản bàn giao, Văn bản hành chính, Hóa đơn, Hợp đồng, Bảng biểu, Ghi chú.',
                },
                suggestedTitle: {
                  type: Type.STRING,
                  description: 'Tên gợi ý ngắn gọn cho tài liệu dựa trên tiêu đề trong ảnh.',
                },
                confidence: {
                  type: Type.NUMBER,
                  description: 'Mức độ rõ nét & tin cậy OCR từ 0 đến 100.',
                },
                blocks: {
                  type: Type.ARRAY,
                  description: 'Các khối nội dung theo thứ tự từ trên xuống dưới kèm tọa độ bbox [yMin, xMin, yMax, xMax] trong hệ 0..1000.',
                  items: {
                    type: Type.OBJECT,
                    properties: {
                      text: { type: Type.STRING },
                      type: {
                        type: Type.STRING,
                        description: 'Một trong: heading, paragraph, list, table, stamp, metadata',
                      },
                      bbox: {
                        type: Type.ARRAY,
                        items: { type: Type.INTEGER },
                        description: '[yMin, xMin, yMax, xMax] trong khoảng 0..1000',
                      },
                    },
                    required: ['text', 'type'],
                  },
                },
                tables: {
                  type: Type.ARRAY,
                  description: 'Danh sách bảng biểu trích xuất được nếu có.',
                  items: {
                    type: Type.OBJECT,
                    properties: {
                      title: { type: Type.STRING },
                      headers: {
                        type: Type.ARRAY,
                        items: { type: Type.STRING },
                      },
                      rows: {
                        type: Type.ARRAY,
                        items: {
                          type: Type.ARRAY,
                          items: { type: Type.STRING },
                        },
                      },
                    },
                    required: ['headers', 'rows'],
                  },
                },
                keyFields: {
                  type: Type.ARRAY,
                  description: 'Các trường thông tin chính trích xuất nhanh (Số hiệu, Ngày, Bên giao, Bên nhận, Tổng cộng...).',
                  items: {
                    type: Type.OBJECT,
                    properties: {
                      label: { type: Type.STRING },
                      value: { type: Type.STRING },
                    },
                    required: ['label', 'value'],
                  },
                },
              },
              required: ['fullText', 'documentType', 'confidence', 'blocks', 'tables', 'keyFields'],
            },
          },
        }),
        35000
      );

      const rawText = (response.text ?? '').trim();
      if (!rawText) {
        throw new Error('OCR_EMPTY_RESPONSE');
      }
      const parsed = JSON.parse(rawText);
      return {
        ...parsed,
        modelUsed: 'gemini-4-hydrogen',
      };
    } catch (err) {
      lastError = err;
      const msg = err instanceof Error ? err.message : String(err);
      if (
        msg.includes('400') ||
        msg.includes('403') ||
        msg.includes('PERMISSION_DENIED') ||
        msg.includes('API_KEY') ||
        msg.includes('429') ||
        msg.includes('RESOURCE_EXHAUSTED')
      ) {
        throw err;
      }
      if (attempt === 0) {
        await new Promise((r) => setTimeout(r, 800));
      }
    }
  }
  throw lastError;
}

async function startServer() {
  const app = express();
  app.use(express.json({ limit: '16mb' }));

  app.get('/api/health', (_req, res) => {
    const ai = getGeminiClient();
    res.json({
      ok: true,
      aiAvailable: ai !== null,
      model: 'gemini-3.1-flash-lite-image',
      ocrModel: 'gemini-4-hydrogen',
    });
  });

  app.post('/api/ai/ocr', async (req, res) => {
    const ai = getGeminiClient();
    if (!ai) {
      res.status(503).json({
        errorCode: 'AI_UNAVAILABLE',
        message:
          'OCR AI chưa khả dụng vì máy chủ chưa có Gemini API key. Bạn có thể chuyển sang chế độ OCR Offline trên máy.',
      });
      return;
    }

    const body = req.body as {
      imageDataUrl?: string;
      mode?: string;
      language?: string;
    };

    if (!body?.imageDataUrl || typeof body.imageDataUrl !== 'string') {
      res.status(400).json({
        errorCode: 'INVALID_IMAGE',
        message: 'Thiếu dữ liệu ảnh tài liệu đầu vào.',
      });
      return;
    }

    const match = body.imageDataUrl.match(/^data:(image\/(?:png|jpeg|webp));base64,([A-Za-z0-9+/=]+)$/);
    if (!match) {
      res.status(400).json({
        errorCode: 'UNSUPPORTED_IMAGE_FORMAT',
        message: 'Định dạng ảnh không hợp lệ. Vui lòng dùng PNG, JPEG hoặc WebP.',
      });
      return;
    }

    const mimeType = match[1];
    const base64Data = match[2];
    if (base64Data.length > 11 * 1024 * 1024) {
      res.status(413).json({
        errorCode: 'IMAGE_TOO_LARGE',
        message: 'Ảnh tài liệu vượt quá giới hạn dung lượng (tối đa ~8MB).',
      });
      return;
    }

    const mode: 'standard' | 'layout' | 'handwriting' =
      body.mode === 'layout' || body.mode === 'handwriting' ? body.mode : 'standard';
    const language: 'vi+en' | 'vi' | 'en' =
      body.language === 'vi' || body.language === 'en' ? body.language : 'vi+en';

    try {
      const result = await callGeminiOcrWithRetry(ai, base64Data, mimeType, mode, language);
      res.json(result);
    } catch (error) {
      const rawMessage = error instanceof Error ? error.message : String(error);
      if (rawMessage === 'AI_TIMEOUT') {
        res.status(504).json({
          errorCode: 'AI_TIMEOUT',
          message: 'Quá thời gian nhận diện OCR (35 giây). Vui lòng thử lại hoặc dùng chế độ OCR Offline.',
        });
        return;
      }
      if (
        rawMessage.includes('403') ||
        rawMessage.includes('PERMISSION_DENIED') ||
        rawMessage.includes('API_KEY')
      ) {
        res.status(403).json({
          errorCode: 'AI_KEY_REJECTED',
          message:
            'API key Gemini chưa hợp lệ hoặc chưa đủ quyền. Vui lòng kiểm tra mục Settings > Secrets hoặc chuyển sang OCR Offline.',
        });
        return;
      }
      if (rawMessage.includes('429') || rawMessage.includes('RESOURCE_EXHAUSTED')) {
        res.status(429).json({
          errorCode: 'AI_QUOTA_EXCEEDED',
          message:
            'Hạn mức OCR AI tạm đạt giới hạn. Vui lòng thử lại sau ít phút hoặc dùng OCR Offline trên máy.',
        });
        return;
      }
      if (rawMessage.includes('404') || rawMessage.includes('NOT_FOUND')) {
        res.status(404).json({
          errorCode: 'AI_MODEL_NOT_FOUND',
          message: 'Mô hình OCR AI hiện chưa khả dụng trên khóa API này.',
        });
        return;
      }
      res.status(502).json({
        errorCode: 'AI_UPSTREAM_ERROR',
        message: 'Không thể nhận diện văn bản qua OCR AI lúc này. Vui lòng thử lại hoặc chuyển sang OCR Offline.',
      });
    }
  });

  app.post('/api/ai/outfit', async (req, res) => {
    const ai = getGeminiClient();
    if (!ai) {
      res.status(503).json({
        errorCode: 'AI_UNAVAILABLE',
        message:
          'Tính năng Thay trang phục AI chưa khả dụng vì máy chủ chưa được cấu hình Gemini API key trả phí.',
      });
      return;
    }

    const body = req.body as {
      imageDataUrl?: string;
      outfitPrompt?: string;
    };

    if (!body?.imageDataUrl || typeof body.imageDataUrl !== 'string') {
      res.status(400).json({
        errorCode: 'INVALID_IMAGE',
        message: 'Thiếu dữ liệu ảnh đầu vào hợp lệ.',
      });
      return;
    }

    const match = body.imageDataUrl.match(/^data:(image\/(?:png|jpeg|webp));base64,([A-Za-z0-9+/=]+)$/);
    if (!match) {
      res.status(400).json({
        errorCode: 'UNSUPPORTED_IMAGE_FORMAT',
        message: 'Định dạng ảnh không hợp lệ. Vui lòng sử dụng PNG, JPEG hoặc WebP.',
      });
      return;
    }

    const mimeType = match[1];
    const base64Data = match[2];
    if (base64Data.length > 9 * 1024 * 1024) {
      res.status(413).json({
        errorCode: 'IMAGE_TOO_LARGE',
        message: 'Ảnh gửi lên vượt quá giới hạn dung lượng (tối đa ~6MB).',
      });
      return;
    }

    const outfitPrompt = (body.outfitPrompt ?? '').trim();
    if (!outfitPrompt) {
      res.status(400).json({
        errorCode: 'MISSING_OUTFIT',
        message: 'Vui lòng chọn hoặc nhập mô tả trang phục cần thay.',
      });
      return;
    }

    try {
      const result = await callGeminiWithRetry(ai, base64Data, mimeType, outfitPrompt);
      res.json(result);
    } catch (error) {
      const rawMessage = error instanceof Error ? error.message : String(error);
      if (rawMessage === 'AI_TIMEOUT') {
        res.status(504).json({
          errorCode: 'AI_TIMEOUT',
          message: 'Quá thời gian xử lý AI (35 giây). Vui lòng kiểm tra mạng và thử lại.',
        });
        return;
      }
      if (
        rawMessage.includes('403') ||
        rawMessage.includes('PERMISSION_DENIED') ||
        rawMessage.includes('API_KEY')
      ) {
        res.status(403).json({
          errorCode: 'AI_KEY_REJECTED',
          message:
            'API key Gemini chưa hợp lệ hoặc chưa được cấp quyền cho mô hình chỉnh sửa ảnh trả phí.',
        });
        return;
      }
      if (rawMessage.includes('429') || rawMessage.includes('RESOURCE_EXHAUSTED')) {
        res.status(429).json({
          errorCode: 'AI_QUOTA_EXCEEDED',
          message:
            'Hạn mức Gemini API đã đạt giới hạn hoặc cần API key gói trả phí để xử lý ảnh.',
        });
        return;
      }
      if (rawMessage.includes('404') || rawMessage.includes('NOT_FOUND')) {
        res.status(404).json({
          errorCode: 'AI_MODEL_NOT_FOUND',
          message: 'Mô hình AI chỉnh sửa ảnh hiện chưa khả dụng trên khóa API này.',
        });
        return;
      }
      res.status(502).json({
        errorCode: 'AI_UPSTREAM_ERROR',
        message: 'Không thể xử lý thay trang phục qua Gemini API lúc này. Vui lòng thử lại sau.',
      });
    }
  });

  // Always serve real photographic garment PNG cutouts directly from public/outfits
  app.use(
    '/outfits',
    express.static(path.resolve(process.cwd(), 'public/outfits'), {
      maxAge: IS_PROD ? '7d' : 0,
    })
  );

  if (IS_PROD) {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  } else {
    const { createServer } = await import('vite');
    const vite = await createServer({
      server: { middlewareMode: true, hmr: false, ws: false },
      appType: 'spa',
    });

    // HMR and WebSockets are disabled in this preview environment.
    // Provide Vite's CSS style injection and no-op HMR context without opening a failing ws://...:24678 socket.
    app.get('/@vite/client', (_req, res) => {
      res.type('application/javascript').send(`
import "/node_modules/vite/dist/client/env.mjs";
const sheetsMap = new Map();
export function updateStyle(id, content) {
  if (typeof document === "undefined") return;
  let style = sheetsMap.get(id);
  if (!style) {
    style = document.createElement("style");
    style.setAttribute("type", "text/css");
    style.setAttribute("data-vite-dev-id", id);
    style.textContent = content;
    document.head.appendChild(style);
    sheetsMap.set(id, style);
  } else if (style.textContent !== content) {
    style.textContent = content;
  }
}
export function removeStyle(id) {
  const style = sheetsMap.get(id);
  if (style) {
    style.remove();
    sheetsMap.delete(id);
  }
}
export function createHotContext() {
  return {
    data: {},
    accept() {},
    acceptExports() {},
    dispose() {},
    prune() {},
    decline() {},
    invalidate() {},
    on() {},
    off() {},
    send() {},
  };
}
export function injectQuery(url, queryToInject) {
  if (url[0] !== "." && url[0] !== "/") return url;
  const pathname = url.replace(/[?#].*$/, "");
  const { search, hash } = new URL(url, "http://vite.dev");
  return \`\${pathname}?\${queryToInject}\${search ? "&" + search.slice(1) : ""}\${hash || ""}\`;
}
export class ErrorOverlay {}
`);
    });

    app.use(vite.middlewares);
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`PhotoBooth THNS52 server listening on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start PhotoBooth THNS52 server:', err);
  process.exit(1);
});
