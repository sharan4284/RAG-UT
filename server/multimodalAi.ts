import { GoogleGenAI, Type } from '@google/genai';

export const GEMINI_MULTIMODAL_MODEL = 'gemini-4-hydrogen';

export interface GeminiSignalItem {
  signal_id: string;
  signal_type: string;
  signal_aspect: string;
  signal_status: string;
  light_position: string;
  indicators: string;
  annotations: string;
  confidence: number;
  verification_status: 'VERIFIED' | 'REVIEW_REQUIRED';
  reasoning: string;
}

export interface GeminiTableItem {
  title: string;
  table_kind: string;
  headers: string[];
  rows: string[][];
}

export interface GeminiCostItem {
  item_no: string;
  description: string;
  specification: string;
  quantity: string;
  unit: string;
  rate: string;
  amount: string;
  tax: string;
  total: string;
  remarks: string;
}

export interface GeminiKeyValueItem {
  field_name: string;
  value: string;
  unit: string;
  confidence: number;
  category: string;
}

export interface GeminiDocumentAnalysis {
  document_type:
    | 'railway_signal_diagram'
    | 'cost_sheet'
    | 'invoice'
    | 'quotation'
    | 'technical_diagram'
    | 'table_document'
    | 'handwritten_note'
    | 'general_document';
  domain: string;
  summary: string;
  extracted_text: string;
  signals: GeminiSignalItem[];
  tables: GeminiTableItem[];
  cost_items: GeminiCostItem[];
  cost_currency: string;
  cost_subtotal: string;
  cost_tax_total: string;
  cost_grand_total: string;
  key_values: GeminiKeyValueItem[];
}

export function isGeminiConfigured(): boolean {
  return Boolean((process.env.GEMINI_API_KEY || '').trim());
}

function getGeminiClient(): GoogleGenAI {
  const apiKey = (process.env.GEMINI_API_KEY || '').trim();
  if (!apiKey) {
    throw new Error('GEMINI_API_KEY environment variable is not configured.');
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: { headers: { 'User-Agent': 'aistudio-build' } },
  });
}

async function runWithTimeoutAndRetry<T>(
  operationName: string,
  fn: () => Promise<T>,
  opts: { timeoutMs?: number; maxAttempts?: number } = {}
): Promise<T> {
  const timeoutMs = opts.timeoutMs ?? 45000;
  const maxAttempts = opts.maxAttempts ?? 3;
  let lastError: unknown;

  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    let timer: ReturnType<typeof setTimeout> | undefined;
    try {
      const timeoutPromise = new Promise<never>((_, reject) => {
        timer = setTimeout(() => {
          reject(new Error(`${operationName} timed out after ${timeoutMs}ms`));
        }, timeoutMs);
      });
      return await Promise.race([fn(), timeoutPromise]);
    } catch (err: any) {
      lastError = err;
      const msg = String(err?.message || err);
      const retryable =
        attempt < maxAttempts &&
        (/429|500|502|503|504|rate|quota|timeout|ETIMEDOUT|ECONNRESET|unavailable/i.test(msg));
      if (!retryable) {
        throw new Error(`${operationName} failed: ${msg}`);
      }
      const backoffMs = 500 * 2 ** (attempt - 1);
      await new Promise((r) => setTimeout(r, backoffMs));
    } finally {
      if (timer) clearTimeout(timer);
    }
  }

  throw new Error(`${operationName} failed after ${maxAttempts} attempts: ${String((lastError as any)?.message || lastError)}`);
}

const ANALYSIS_RESPONSE_SCHEMA = {
  type: Type.OBJECT,
  properties: {
    document_type: {
      type: Type.STRING,
      description:
        'One of: railway_signal_diagram, cost_sheet, invoice, quotation, technical_diagram, table_document, handwritten_note, general_document',
    },
    domain: {
      type: Type.STRING,
      description: 'Concise domain category such as railway_signaling, finance_costing, invoice, engineering, or general.',
    },
    summary: {
      type: Type.STRING,
      description: 'Factual 1-3 sentence summary of what the document or image actually shows.',
    },
    extracted_text: {
      type: Type.STRING,
      description: 'Clean readable text, annotations, labels, and handwritten content visible in the document. Do not include URLs or file paths.',
    },
    signals: {
      type: Type.ARRAY,
      description: 'Every individual railway signal visible in the image or diagram.',
      items: {
        type: Type.OBJECT,
        properties: {
          signal_id: { type: Type.STRING, description: 'Exact visible signal ID/number (or UNREAD if illegible — never invent).' },
          signal_type: { type: Type.STRING, description: 'Signal type e.g. 4-Aspect Colour Light, Main Signal, Home, Starter, Shunt, Distant.' },
          signal_aspect: { type: Type.STRING, description: 'Aspect color: Red, Green, Yellow, Double Yellow, Unlit, or Unknown.' },
          signal_status: { type: Type.STRING, description: 'Meaning: Stop (Red), Proceed (Green), Caution (Yellow), Preliminary Caution (Double Yellow), or Verify Required.' },
          light_position: { type: Type.STRING, description: 'Lit lamp position: TOP, UPPER_MIDDLE, LOWER_MIDDLE, BOTTOM, MULTIPLE, or UNKNOWN.' },
          indicators: { type: Type.STRING, description: 'Visible route/junction/calling-on/shunt indicators if any.' },
          annotations: { type: Type.STRING, description: 'Technical annotations or abbreviations preserved verbatim (e.g. RE, AXC, TR).' },
          confidence: { type: Type.NUMBER, description: 'Confidence score from 0.0 to 1.0.' },
          verification_status: { type: Type.STRING, description: 'VERIFIED if unambiguous, otherwise REVIEW_REQUIRED.' },
          reasoning: { type: Type.STRING, description: 'Brief factual visual evidence.' },
        },
        required: ['signal_id', 'signal_type', 'signal_aspect', 'signal_status', 'light_position', 'confidence', 'verification_status'],
      },
    },
    tables: {
      type: Type.ARRAY,
      description: 'Structured tables detected in the document or image.',
      items: {
        type: Type.OBJECT,
        properties: {
          title: { type: Type.STRING },
          table_kind: { type: Type.STRING },
          headers: { type: Type.ARRAY, items: { type: Type.STRING } },
          rows: {
            type: Type.ARRAY,
            items: { type: Type.ARRAY, items: { type: Type.STRING } },
          },
        },
        required: ['headers', 'rows'],
      },
    },
    cost_items: {
      type: Type.ARRAY,
      description: 'Line items if this document is a cost sheet, estimate, BOQ, quotation, or invoice.',
      items: {
        type: Type.OBJECT,
        properties: {
          item_no: { type: Type.STRING },
          description: { type: Type.STRING },
          specification: { type: Type.STRING },
          quantity: { type: Type.STRING },
          unit: { type: Type.STRING },
          rate: { type: Type.STRING },
          amount: { type: Type.STRING },
          tax: { type: Type.STRING },
          total: { type: Type.STRING },
          remarks: { type: Type.STRING },
        },
        required: ['description'],
      },
    },
    cost_currency: { type: Type.STRING },
    cost_subtotal: { type: Type.STRING },
    cost_tax_total: { type: Type.STRING },
    cost_grand_total: { type: Type.STRING },
    key_values: {
      type: Type.ARRAY,
      description: 'Other structured facts, metadata fields, or measurements (never URLs, temporary file paths, or raw JSON).',
      items: {
        type: Type.OBJECT,
        properties: {
          field_name: { type: Type.STRING },
          value: { type: Type.STRING },
          unit: { type: Type.STRING },
          confidence: { type: Type.NUMBER },
          category: { type: Type.STRING },
        },
        required: ['field_name', 'value'],
      },
    },
  },
  required: ['document_type', 'domain', 'summary', 'extracted_text', 'signals', 'tables', 'cost_items', 'key_values'],
};

export function inferMimeTypeFromFilename(filename: string): string {
  const lower = filename.toLowerCase();
  if (lower.endsWith('.pdf')) return 'application/pdf';
  if (lower.endsWith('.png')) return 'image/png';
  if (lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'image/jpeg';
  if (lower.endsWith('.webp')) return 'image/webp';
  if (lower.endsWith('.bmp')) return 'image/bmp';
  if (lower.endsWith('.tif') || lower.endsWith('.tiff')) return 'image/tiff';
  if (lower.endsWith('.csv')) return 'text/csv';
  return 'application/octet-stream';
}

export async function analyzeDocumentWithGemini(params: {
  fileBuffer: Buffer;
  mimeType: string;
  filename: string;
  ocrTextHint?: string;
}): Promise<GeminiDocumentAnalysis> {
  const ai = getGeminiClient();

  // Gemini inlineData supports PDF, PNG, JPEG, WEBP cleanly (up to ~20MB)
  const supportedInline = new Set([
    'application/pdf',
    'image/png',
    'image/jpeg',
    'image/webp',
  ]);
  const effectiveMime = supportedInline.has(params.mimeType) ? params.mimeType : 'image/png';

  const systemInstruction = [
    'You are an expert multimodal document, engineering diagram, cost sheet, and railway signalling inspection AI.',
    'STRICT ACCURACY RULES:',
    '1. Understand visual content directly from the document/image, not just raw text.',
    '2. Never invent or guess missing values. If something is unclear or illegible, mark UNREAD or REVIEW_REQUIRED.',
    '3. Preserve technical abbreviations and codes verbatim (for example "RE", "AXC", "kV", "TR", "Nos"). Do NOT randomly expand them unless expanded in the document.',
    '4. For RAILWAY SIGNALS: extract EVERY visible signal separately. Distinguish Red (Stop), Green (Proceed), Yellow (Caution), Double Yellow (Preliminary Caution), indicators, signal ID/number, signal type, and technical annotations without confusing colours or aspects.',
    '5. For COST SHEETS / QUOTATIONS / INVOICES / BOQs: extract item_no, description, specification, quantity, unit, rate, amount, tax, total, remarks and preserve exact decimal values and units.',
    '6. NEVER output file paths, storage URLs, temporary paths, or JSON strings inside extracted field values or table cells.',
  ].join('\n');

  const promptText = [
    `Analyze uploaded document "${params.filename}" (${params.mimeType}).`,
    params.ocrTextHint && params.ocrTextHint.trim()
      ? `Supplementary digital text extracted from file (verify visually against layout/diagrams):\n${params.ocrTextHint.slice(0, 6000)}`
      : 'No supplementary OCR text was extracted; inspect the visual document content directly.',
    'Return complete structured extraction JSON conforming strictly to the schema.',
  ].join('\n\n');

  const response = await runWithTimeoutAndRetry(
    'Gemini multimodal document analysis',
    async () =>
      ai.models.generateContent({
        model: GEMINI_MULTIMODAL_MODEL,
        contents: [
          {
            role: 'user',
            parts: [
              { text: promptText },
              {
                inlineData: {
                  mimeType: effectiveMime,
                  data: params.fileBuffer.toString('base64'),
                },
              },
            ],
          },
        ],
        config: {
          systemInstruction,
          responseMimeType: 'application/json',
          responseSchema: ANALYSIS_RESPONSE_SCHEMA,
          temperature: 0.1,
        },
      }),
    { timeoutMs: 45000, maxAttempts: 3 }
  );

  const rawText = response.text || '';
  if (!rawText.trim()) {
    throw new Error('Gemini returned an empty response during document analysis.');
  }
  const parsed = JSON.parse(rawText) as Partial<GeminiDocumentAnalysis>;
  return {
    document_type: (parsed.document_type as any) || 'general_document',
    domain: String(parsed.domain || 'general'),
    summary: String(parsed.summary || ''),
    extracted_text: String(parsed.extracted_text || ''),
    signals: Array.isArray(parsed.signals) ? parsed.signals : [],
    tables: Array.isArray(parsed.tables) ? parsed.tables : [],
    cost_items: Array.isArray(parsed.cost_items) ? parsed.cost_items : [],
    cost_currency: String(parsed.cost_currency || ''),
    cost_subtotal: String(parsed.cost_subtotal || ''),
    cost_tax_total: String(parsed.cost_tax_total || ''),
    cost_grand_total: String(parsed.cost_grand_total || ''),
    key_values: Array.isArray(parsed.key_values) ? parsed.key_values : [],
  };
}

export async function answerRagQueryWithGemini(params: {
  query: string;
  excerpts: Array<{ filename: string; page_number: number; text: string }>;
  structuredFacts: string[];
}): Promise<string> {
  const ai = getGeminiClient();
  const contextParts: string[] = [];
  if (params.excerpts.length > 0) {
    contextParts.push(
      'DOCUMENT EXCERPTS:\n' +
        params.excerpts
          .slice(0, 6)
          .map((e, i) => `[${i + 1}] ${e.filename} (Page ${e.page_number}): ${e.text.slice(0, 1200)}`)
          .join('\n')
    );
  }
  if (params.structuredFacts.length > 0) {
    contextParts.push('STRUCTURED RECORDS:\n' + params.structuredFacts.slice(0, 25).join('\n'));
  }

  const response = await runWithTimeoutAndRetry(
    'Gemini RAG synthesis',
    async () =>
      ai.models.generateContent({
        model: GEMINI_MULTIMODAL_MODEL,
        contents: `${contextParts.join('\n\n')}\n\nUSER QUESTION: ${params.query}`,
        config: {
          systemInstruction:
            'Answer the user question strictly using the provided document excerpts and structured records. Cite filenames and exact values/codes. Do not fabricate information not present in the context.',
          temperature: 0.1,
        },
      }),
    { timeoutMs: 25000, maxAttempts: 2 }
  );

  return String(response.text || '').trim();
}
