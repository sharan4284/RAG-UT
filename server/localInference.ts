import os from 'node:os';

export interface SelfHostedInferenceStatus {
  mode: 'self_hosted_open_weight' | 'local_deterministic_cpu';
  inference_endpoint: string;
  vision_model: string;
  reasoning_model: string;
  embedding_model: string;
  ocr_engine: string;
  external_paid_ai_apis: 'DISABLED_ZERO_EXTERNAL_CALLS';
  hardware: {
    cpu_cores: number;
    total_memory_mb: number;
    free_memory_mb: number;
    platform: string;
    arch: string;
  };
}

export interface SelfHostedVisionExtraction {
  summary: string;
  document_type: string;
  extracted_text: string;
  signals: Array<{
    signal_id: string;
    signal_type: string;
    signal_aspect: string;
    indication: string;
    location: string;
    direction: string;
    technical_code: string;
    indicators: string;
    annotations: string;
    light_position: string;
    confidence: number;
  }>;
  tables: Array<{
    title: string;
    headers: string[];
    rows: string[][];
  }>;
}

export function getSelfHostedInferenceConfig() {
  const endpoint = String(
    process.env.SELF_HOSTED_INFERENCE_URL || process.env.OLLAMA_BASE_URL || ''
  )
    .trim()
    .replace(/\/+$/, '');
  const visionModel = String(process.env.SELF_HOSTED_VLM_MODEL || 'qwen2.5-vl:7b-q4').trim();
  const reasoningModel = String(process.env.SELF_HOSTED_LLM_MODEL || 'qwen2.5:7b-instruct-q4').trim();
  const embeddingModel = String(process.env.SELF_HOSTED_EMBED_MODEL || 'BAAI/bge-small-en-v1.5 (384d-hash-local)').trim();
  const ocrEngine = String(process.env.OCR_ENGINE || 'local_pdfjs_cv_ocr').trim();
  return {
    configured: Boolean(endpoint && /^https?:\/\//i.test(endpoint)),
    endpoint,
    visionModel,
    reasoningModel,
    embeddingModel,
    ocrEngine,
  };
}

export function getLocalInferenceStatus(): SelfHostedInferenceStatus {
  const cfg = getSelfHostedInferenceConfig();
  return {
    mode: cfg.configured ? 'self_hosted_open_weight' : 'local_deterministic_cpu',
    inference_endpoint: cfg.configured ? cfg.endpoint : 'in_process_cpu_engine',
    vision_model: cfg.configured ? cfg.visionModel : 'local_cv_hsv_sharp + schematic_parser',
    reasoning_model: cfg.configured ? cfg.reasoningModel : 'grounded_hybrid_bm25_cosine_rrf',
    embedding_model: cfg.embeddingModel,
    ocr_engine: cfg.ocrEngine,
    external_paid_ai_apis: 'DISABLED_ZERO_EXTERNAL_CALLS',
    hardware: {
      cpu_cores: os.cpus().length,
      total_memory_mb: Math.round(os.totalmem() / (1024 * 1024)),
      free_memory_mb: Math.round(os.freemem() / (1024 * 1024)),
      platform: process.platform,
      arch: process.arch,
    },
  };
}

async function fetchWithRetry(url: string, init: RequestInit, timeoutMs = 45000): Promise<Response> {
  const attempts = 3;
  let lastErr: unknown = null;
  for (let i = 0; i < attempts; i++) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), timeoutMs);
    try {
      const resp = await fetch(url, { ...init, signal: controller.signal });
      clearTimeout(timer);
      if (resp.ok || (resp.status >= 400 && resp.status < 500 && resp.status !== 429)) {
        return resp;
      }
      lastErr = new Error(`Self-hosted inference HTTP ${resp.status}`);
    } catch (err) {
      clearTimeout(timer);
      lastErr = err;
    }
    if (i < attempts - 1) {
      await new Promise((r) => setTimeout(r, 350 * Math.pow(2, i)));
    }
  }
  throw lastErr instanceof Error ? lastErr : new Error('Self-hosted inference unreachable');
}

/**
 * Optional self-hosted Open-Weight VLM call (Qwen2.5-VL via vLLM / Ollama / TGI OpenAI-compatible API).
 * Returns null cleanly when no external self-hosted inference URL is configured so CPU-only deployments
 * execute 100% locally with zero errors and zero paid API calls.
 */
export async function analyzeImageWithSelfHostedVlm(params: {
  imageBuffer: Buffer;
  mimeType: string;
  filename: string;
  ocrHint?: string;
}): Promise<SelfHostedVisionExtraction | null> {
  const cfg = getSelfHostedInferenceConfig();
  if (!cfg.configured) return null;

  const authHeaders: Record<string, string> = { 'Content-Type': 'application/json' };
  const token = String(process.env.SELF_HOSTED_INFERENCE_TOKEN || '').trim();
  if (token) authHeaders.Authorization = `Bearer ${token}`;

  const base64 = params.imageBuffer.toString('base64');
  const prompt = [
    'Analyze this technical document, cost sheet, or railway signal image strictly from visible evidence.',
    'Return valid JSON with keys: summary, document_type, extracted_text, signals (array of {signal_id, signal_type, signal_aspect, indication, location, direction, technical_code, indicators, annotations, light_position, confidence}), tables (array of {title, headers, rows}).',
    'Do NOT invent missing IDs; use UNREAD when an ID is illegible. Preserve abbreviations verbatim.',
    params.ocrHint ? `Local OCR hint:\n${params.ocrHint.slice(0, 1500)}` : '',
  ]
    .filter(Boolean)
    .join('\n');

  try {
    const resp = await fetchWithRetry(`${cfg.endpoint}/v1/chat/completions`, {
      method: 'POST',
      headers: authHeaders,
      body: JSON.stringify({
        model: cfg.visionModel,
        temperature: 0.05,
        response_format: { type: 'json_object' },
        messages: [
          {
            role: 'user',
            content: [
              { type: 'text', text: prompt },
              { type: 'image_url', image_url: { url: `data:${params.mimeType};base64,${base64}` } },
            ],
          },
        ],
      }),
    });
    if (!resp.ok) return null;
    const data = (await resp.json().catch(() => null)) as any;
    const content = data?.choices?.[0]?.message?.content;
    if (!content || typeof content !== 'string') return null;
    const parsed = JSON.parse(content) as Partial<SelfHostedVisionExtraction>;
    return {
      summary: String(parsed.summary || ''),
      document_type: String(parsed.document_type || 'general_technical'),
      extracted_text: String(parsed.extracted_text || ''),
      signals: Array.isArray(parsed.signals) ? parsed.signals : [],
      tables: Array.isArray(parsed.tables) ? parsed.tables : [],
    };
  } catch {
    return null;
  }
}
