import { processLocalWordAi } from '../utils/localArabicDocumentAi';
import { sanitizeAiPrintHtml } from '../utils/aiHtmlSanitizer';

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

export async function callWordAi(payload: WordAiRequestPayload): Promise<WordAiResult> {
  try {
    const response = await fetch('/api/ai/document', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
      },
      body: JSON.stringify(payload),
    });

    const data = await response.json().catch(() => null);

    if (response.ok && data && typeof data.result === 'string' && !data.error) {
      return {
        ...data,
        resultHtml: data.resultHtml ? sanitizeAiPrintHtml(data.resultHtml) : undefined,
      };
    }

    if (response.status !== 404 && data?.error) {
      return {
        result: '',
        resultHtml: '',
        action: payload.action,
        error: String(data.error),
      };
    }
  } catch {
    // Seamless offline / built-in fallback only when backend endpoint is unreachable (e.g. standalone APK)
  }

  return processLocalWordAi(payload);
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
