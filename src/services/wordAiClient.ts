import { Capacitor } from '@capacitor/core';
import { processLocalWordAi } from '../utils/localArabicDocumentAi';
import { plainTextToPrintHtml, sanitizeAiPrintHtml } from '../utils/aiHtmlSanitizer';
import { isOfflineModeActive } from './offlineModeManager';

export interface WordAiRequestPayload {
  action:
    | 'rewrite'
    | 'enhance_text'
    | 'format_paragraphs'
    | 'create_table'
    | 'clean_spaces'
    | 'custom_command'
    | 'proofread'
    | 'restructure'
    | 'tashkeel'
    | 'summarize'
    | 'expand'
    | 'correct_numbers'
    | 'excel_formula'
    | 'excel_explain_formula'
    | 'excel_clean_data'
    | 'excel_smart_fill'
    | 'excel_analyze'
    | 'draft'
    | 'continue'
    | 'extract'
    | 'chat';
  text?: string;
  style?: 'legal' | 'formal' | 'eloquent' | 'simplified' | 'concise';
  prompt?: string;
  category?: 'legal_petition' | 'legal_memo' | 'official_letter' | 'contract' | 'report' | 'custom';
  documentContext?: string;
  messages?: Array<{ role: 'user' | 'model'; content: string }>;
}

export interface WordAiResult {
  result: string;
  resultHtml?: string;
  action: string;
  metadata?: Record<string, any>;
  error?: string;
}

export interface WordAiChunkProgress {
  partialText: string;
  partialHtml: string;
  completedChunks: number;
  totalChunks: number;
  percent: number;
}

export function splitTextIntoSmartChunks(rawText: string, maxChunkChars: number = 2600): string[] {
  const clean = (rawText || '').trim();
  if (!clean || clean.length <= maxChunkChars) {
    return clean ? [clean] : [];
  }

  const blocks = clean.split(/\n{2,}/);
  const chunks: string[] = [];
  let current = '';

  const pushCurrent = () => {
    if (current.trim()) {
      chunks.push(current.trim());
      current = '';
    }
  };

  for (const block of blocks) {
    const trimmedBlock = block.trim();
    if (!trimmedBlock) continue;

    if (trimmedBlock.length > maxChunkChars) {
      pushCurrent();
      const lines = trimmedBlock.split('\n');
      for (const line of lines) {
        if ((current + '\n' + line).length > maxChunkChars && current.trim()) {
          pushCurrent();
        }
        current = current ? `${current}\n${line}` : line;
      }
      pushCurrent();
      continue;
    }

    if (current && (current.length + trimmedBlock.length + 2) > maxChunkChars) {
      pushCurrent();
    }
    current = current ? `${current}\n\n${trimmedBlock}` : trimmedBlock;
  }

  pushCurrent();
  return chunks.length > 0 ? chunks : [clean];
}

let serverAiUnavailableUntil = 0;

export async function callWordAi(
  payload: WordAiRequestPayload,
  options?: { timeoutMs?: number; preferLocalFast?: boolean }
): Promise<WordAiResult> {
  // Deterministic structural & numeric operations execute locally in <10ms
  if (
    options?.preferLocalFast ||
    payload.action === 'clean_spaces' ||
    payload.action === 'correct_numbers'
  ) {
    return processLocalWordAi(payload);
  }

  if (isOfflineModeActive() || Capacitor.isNativePlatform()) {
    return processLocalWordAi(payload);
  }

  if (serverAiUnavailableUntil > Date.now()) {
    return processLocalWordAi(payload);
  }

  const maxAttempts = 2;
  for (let attempt = 0; attempt < maxAttempts; attempt++) {
    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timeoutMs = options?.timeoutMs ?? 12000;
    const timerId =
      controller && typeof window !== 'undefined'
        ? window.setTimeout(() => controller.abort(), timeoutMs)
        : null;

    try {
      const response = await fetch('/api/ai/document', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify(payload),
        signal: controller?.signal,
      });

      const data = await response.json().catch(() => null);

      if (response.ok && data && typeof data.result === 'string' && !data.error) {
        serverAiUnavailableUntil = 0;
        return {
          ...data,
          resultHtml: data.resultHtml ? sanitizeAiPrintHtml(data.resultHtml) : undefined,
        };
      }

      if (response.status === 400 && data?.error) {
        return {
          result: '',
          resultHtml: '',
          action: payload.action,
          error: String(data.error),
        };
      }

      // إذا كان المفتاح غير مهيأ في الخادم (503) ننتقل فوراً للمحرك المحلي دون انتظار أو إعادة محاولة لكل دفعة
      if (response.status === 503 && /GEMINI_API_KEY|API_KEY|غير مهيأ/i.test(String(data?.error || ''))) {
        serverAiUnavailableUntil = Date.now() + 3 * 60 * 1000;
        break;
      }

      // Auto-retry once on transient server pressure (503/UNAVAILABLE/429/502)
      if ((response.status === 503 || response.status === 502 || response.status === 429) && attempt === 0) {
        await new Promise((r) => setTimeout(r, 420));
        continue;
      }
      break;
    } catch {
      if (attempt === 0) {
        await new Promise((r) => setTimeout(r, 320));
        continue;
      }
      // Seamless offline / built-in fallback when backend endpoint is unreachable, unconfigured, or timed out
    } finally {
      if (timerId !== null && typeof window !== 'undefined') {
        window.clearTimeout(timerId);
      }
    }
  }

  return processLocalWordAi(payload);
}

export async function callWordAiChunked(
  payload: WordAiRequestPayload,
  onProgress?: (progress: WordAiChunkProgress) => void
): Promise<WordAiResult> {
  const sourceText = (payload.text || '').trim();
  const canChunk =
    sourceText.length > 2800 &&
    payload.action !== 'summarize' &&
    payload.action !== 'draft' &&
    payload.action !== 'chat' &&
    payload.action !== 'extract';

  if (!canChunk) {
    const single = await callWordAi(payload);
    if (!single.error && single.result) {
      const html = single.resultHtml
        ? sanitizeAiPrintHtml(single.resultHtml)
        : plainTextToPrintHtml(single.result);
      onProgress?.({
        partialText: single.result,
        partialHtml: html,
        completedChunks: 1,
        totalChunks: 1,
        percent: 100,
      });
    }
    return single;
  }

  const chunks = splitTextIntoSmartChunks(sourceText, 2400);
  const accumulatedTexts: string[] = [];
  const accumulatedHtmls: string[] = [];
  let lastMeta: Record<string, any> | undefined;

  for (let i = 0; i < chunks.length; i++) {
    const chunkText = chunks[i];
    const chunkRes = await callWordAi({
      ...payload,
      text: chunkText,
    });

    if (chunkRes.error) {
      // Fallback locally on failed chunk to keep sequential processing uninterrupted
      const localChunk = processLocalWordAi({
        ...payload,
        text: chunkText,
      });
      const localHtml = localChunk.resultHtml
        ? sanitizeAiPrintHtml(localChunk.resultHtml)
        : plainTextToPrintHtml(localChunk.result);
      accumulatedTexts.push(localChunk.result);
      accumulatedHtmls.push(localHtml);
    } else {
      const chunkHtml = chunkRes.resultHtml
        ? sanitizeAiPrintHtml(chunkRes.resultHtml)
        : plainTextToPrintHtml(chunkRes.result);
      accumulatedTexts.push(chunkRes.result);
      accumulatedHtmls.push(chunkHtml);
      if (chunkRes.metadata) {
        lastMeta = chunkRes.metadata;
      }
    }

    const partialText = accumulatedTexts.join('\n\n');
    const partialHtml = accumulatedHtmls.join('');
    onProgress?.({
      partialText,
      partialHtml,
      completedChunks: i + 1,
      totalChunks: chunks.length,
      percent: Math.round(((i + 1) / chunks.length) * 100),
    });

    // Yield briefly to keep UI interactive during multi-chunk streams
    if (i < chunks.length - 1) {
      await new Promise((r) => setTimeout(r, 15));
    }
  }

  return {
    result: accumulatedTexts.join('\n\n'),
    resultHtml: accumulatedHtmls.join(''),
    action: payload.action,
    metadata: {
      ...(lastMeta || {}),
      chunksCount: chunks.length,
      summaryNote: `تمت معالجة المستند على ${chunks.length} دفعات متتابعة بتحديث مباشر ✓`,
    },
  };
}

export async function rewriteWordText(
  text: string,
  style: 'legal' | 'formal' | 'eloquent' | 'simplified' | 'concise' = 'legal',
  documentContext?: string
): Promise<string> {
  const res = await callWordAi({
    action: 'rewrite',
    text,
    style,
    documentContext,
  });
  return res.result;
}

export async function tashkeelWordText(text: string): Promise<string> {
  const res = await callWordAi({
    action: 'tashkeel',
    text,
  });
  return res.result;
}

export async function summarizeWordText(text: string, documentContext?: string): Promise<string> {
  const res = await callWordAi({
    action: 'summarize',
    text,
    documentContext,
  });
  return res.result;
}

export async function expandWordText(text: string): Promise<string> {
  const res = await callWordAi({
    action: 'expand',
    text,
  });
  return res.result;
}

export async function draftWordDocument(
  prompt: string,
  category: 'legal_petition' | 'legal_memo' | 'official_letter' | 'contract' | 'report' | 'custom' = 'custom',
  documentContext?: string
): Promise<string> {
  const res = await callWordAi({
    action: 'draft',
    prompt,
    category,
    documentContext,
  });
  return res.result;
}

export async function continueWordWriting(text: string): Promise<string> {
  const res = await callWordAi({
    action: 'continue',
    text,
  });
  return res.result;
}

export async function extractWordEntities(text: string): Promise<string> {
  const res = await callWordAi({
    action: 'extract',
    text,
  });
  return res.result;
}

export async function chatWordDocument(
  prompt: string,
  documentContext: string,
  messages?: Array<{ role: 'user' | 'model'; content: string }>
): Promise<string> {
  const res = await callWordAi({
    action: 'chat',
    prompt,
    documentContext,
    messages,
  });
  return res.result;
}
