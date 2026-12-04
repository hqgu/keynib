// 模型上下文窗口（Context Window）上限：用于输入区的"上下文占用"圆环
// 优先级：用户在设置中填写 > 向接口查询（fetchContextWindow）> 型号对照表（guessContextWindow）> 未知（只显示 tokens，不显示百分比）

import { anthropicHeaders } from './anthropic.ts';
import type { ProviderConnection } from './types.ts';

// 只收录长期稳定、公开文档写明的型号族；拿不准的宁可留空
const KNOWN: [RegExp, number][] = [
  [/^claude-/i, 200_000],
  [/^gpt-4\.1/i, 1_047_576],
  [/^gpt-4o|^gpt-4-turbo/i, 128_000],
];

export function guessContextWindow(model: string): number | undefined {
  const id = model.replace(/^.*\//, ''); // 去掉 "openai/gpt-4o" 这类网关前缀
  return KNOWN.find(([re]) => re.test(id))?.[1];
}

// 各家模型列表里表示上限的字段（OpenRouter: context_length；vLLM: max_model_len；Gemini 原生: inputTokenLimit 等）
export function contextFromModelInfo(info: any): number | undefined {
  if (!info || typeof info !== 'object') return undefined;
  for (const k of ['inputTokenLimit', 'max_input_tokens', 'context_length', 'context_window', 'max_model_len', 'max_context_length']) {
    const v = Number(info[k]);
    if (Number.isFinite(v) && v > 0) return v;
  }
  return undefined;
}

// 向接口查询（不抛错）：数字 = 查到；null = 接口正常响应但没有该字段（可缓存，不必再查）；undefined = 请求失败（下次再试）
export async function fetchContextWindow(conn: ProviderConnection, model: string, signal?: AbortSignal): Promise<number | null | undefined> {
  const base = conn.baseUrl.replace(/\/$/, '');
  const get = async (url: string, headers: Record<string, string>) => {
    const res = await fetch(url, { headers, signal });
    if (!res.ok) throw new Error(String(res.status));
    return res.json();
  };
  const found = (n: number | undefined) => n ?? null;
  try {
    // Gemini：OpenAI 兼容端点的模型列表不带上限，改查原生接口
    if (/generativelanguage\.googleapis\.com/.test(base)) {
      const origin = new URL(base).origin;
      const info = await get(`${origin}/v1beta/models/${encodeURIComponent(model.replace(/^models\//, ''))}`, { 'x-goog-api-key': conn.apiKey });
      return found(contextFromModelInfo(info));
    }
    if (conn.protocol === 'anthropic') {
      return found(contextFromModelInfo(await get(`${base}/models/${encodeURIComponent(model)}`, anthropicHeaders(conn.apiKey))));
    }
    const list = await get(`${base}/models`, { Authorization: `Bearer ${conn.apiKey}` });
    const items: any[] = Array.isArray(list?.data) ? list.data : Array.isArray(list) ? list : [];
    return found(contextFromModelInfo(items.find((x) => x?.id === model)));
  } catch {
    return undefined;
  }
}
