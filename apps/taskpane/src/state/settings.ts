// 设置存储：厂商配置、当前模型、执行模式、Key 存储方式
// Key 存储（v0.2 §8.1）：'local' 记住在本机（localStorage，防不住本机恶意软件）；'session' 仅存内存

import { useSyncExternalStore } from 'react';
import { guessContextWindow, guessVision, PROVIDER_PRESETS, type Effort, type Protocol } from '@keynib/providers';
import type { RunMode } from '@keynib/core';
import { DEFAULT_PROFILE, normalizeDeckProfile, type DeckProfile } from '../hosts/powerpoint/profile';
import { DEFAULT_WRITING, normalizeWriting, type WritingProfile } from '../hosts/word/profile';
import { DEFAULT_ANALYSIS, normalizeAnalysis, type AnalysisProfile } from '../hosts/excel/profile';
import type { SlashCommand } from './commands';
import { resolveLang, setLang, t, type LangSetting } from '../i18n';
import { setProviderLang } from '@keynib/providers';
import { setCoreLang } from '@keynib/core';

export interface ProviderConfig {
  apiKey: string;
  baseUrl: string;
  model: string;
  models: string[];
  vision: boolean;
  name?: string; // 自定义端点的名称
  protocol?: Protocol; // 覆盖厂商默认协议（所选接口地址为 Anthropic 兼容，或自定义端点选择的格式）
  userContextWindows?: Record<string, number>; // 用户填写的各模型上下文上限（tokens），优先于自动查询
  contextWindows?: Record<string, number>; // 自动查询到的各模型上限（缓存；0 = 查过但接口没有提供）
}

export interface Settings {
  activeProviderId: string | null;
  providers: Record<string, ProviderConfig>;
  keyStorage: 'local' | 'session';
  mode: RunMode;
  maxSteps: number;
  profiles: DeckProfile[]; // 演示规范档案
  activeProfileId: string | null;
  pubmed: boolean; // 允许联网到 PubMed 检索 / 核对文献（只发送检索词）
  customCommands: SlashCommand[]; // 自定义快捷指令
  language: LangSetting; // 界面语言：auto 跟随 Office
  recentModels: string[]; // 最近用过的模型，"厂商id::模型"，输入区模型菜单置顶
  effort: 'auto' | Effort; // 推理强度；auto = 不发送，用模型默认
  writing: WritingProfile; // Word 写作规范
  analysis: AnalysisProfile; // Excel 分析规范
  commandPrefs: Record<string, { chip?: boolean; hidden?: boolean }>; // 内置指令的显示偏好（按指令 id）
}

// 补齐新字段、迁移旧默认（加载本地设置与导入配置码时都要经过这里；可重复执行）
export function normalizeSettings(s: Settings): Settings {
  const profiles = (s.profiles?.length ? s.profiles : [DEFAULT_PROFILE]).map((p) => normalizeDeckProfile(p));
  return { ...s, profiles, writing: normalizeWriting(s.writing), analysis: normalizeAnalysis(s.analysis), commandPrefs: s.commandPrefs ?? {} };
}

// 当前程序是否启用了规范（"规范检查"指令的前提）
export function hostHasProfile(s: Settings, host: string): boolean {
  return host === 'PowerPoint' ? !!s.activeProfileId : host === 'Word' ? s.writing.enabled : host === 'Excel' ? s.analysis.enabled : false;
}

export const CUSTOM_ID = 'custom';
const STORAGE_KEY = 'keynib.settings.v1';

const defaults: Settings = {
  activeProviderId: null,
  providers: {},
  keyStorage: 'local',
  mode: 'auto',
  maxSteps: 25,
  profiles: [DEFAULT_PROFILE],
  activeProfileId: null,
  pubmed: false,
  customCommands: [],
  language: 'auto',
  recentModels: [],
  effort: 'auto',
  writing: DEFAULT_WRITING,
  analysis: DEFAULT_ANALYSIS,
  commandPrefs: {},
};

export function activeProfile(s: Settings): DeckProfile | null {
  return s.profiles.find((p) => p.id === s.activeProfileId) ?? null;
}

export function providerMeta(id: string): { name: string; vendor: string; protocol: Protocol; keyUrl?: string } {
  if (id === CUSTOM_ID) return { name: t('自定义'), vendor: t('OpenAI 兼容端点'), protocol: 'openai' };
  const p = PROVIDER_PRESETS.find((x) => x.id === id)!;
  return { name: p.name, vendor: p.vendor, protocol: p.protocol, keyUrl: p.keyUrl };
}

export function emptyConfig(id: string): ProviderConfig {
  const preset = PROVIDER_PRESETS.find((p) => p.id === id);
  return { apiKey: '', baseUrl: preset?.baseUrls[0].url ?? 'http://localhost:11434/v1', model: '', models: [], vision: false };
}

function load(): Settings {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) return normalizeSettings({ ...defaults, ...JSON.parse(raw) });
  } catch {
    /* 存储不可用时用默认值 */
  }
  return normalizeSettings(structuredClone(defaults));
}

let state: Settings = load();
const listeners = new Set<() => void>();

// 界面语言与厂商错误提示语言跟随设置
function applyLang() {
  const l = resolveLang(state.language);
  setLang(l);
  setProviderLang(l);
  setCoreLang(l);
}
applyLang();

function persist() {
  const toSave: Settings =
    state.keyStorage === 'session'
      ? {
          ...state,
          providers: Object.fromEntries(Object.entries(state.providers).map(([k, v]) => [k, { ...v, apiKey: '' }])),
        }
      : state;
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(toSave));
  } catch {
    /* 忽略 */
  }
}

export function getSettings() {
  return state;
}

export function updateSettings(patch: Partial<Settings> | ((s: Settings) => Settings)) {
  state = typeof patch === 'function' ? patch(state) : { ...state, ...patch };
  applyLang();
  persist();
  listeners.forEach((l) => l());
}

export function updateProvider(id: string, patch: Partial<ProviderConfig>) {
  updateSettings((s) => ({
    ...s,
    providers: { ...s.providers, [id]: { ...(s.providers[id] ?? emptyConfig(id)), ...patch } },
  }));
}

export function clearAllKeys() {
  updateSettings((s) => ({
    ...s,
    providers: Object.fromEntries(Object.entries(s.providers).map(([k, v]) => [k, { ...v, apiKey: '' }])),
  }));
}

export function useSettings(): Settings {
  return useSyncExternalStore(
    (l) => {
      listeners.add(l);
      return () => listeners.delete(l);
    },
    () => state,
  );
}

// 当前可用的连接（未配置完整时返回 null）
export function activeConnection(s: Settings) {
  const id = s.activeProviderId;
  if (!id) return null;
  const cfg = s.providers[id];
  if (!cfg?.apiKey || !cfg.model) return null;
  return { id, cfg, meta: providerMeta(id), conn: connectionOf(id, cfg) };
}

// 在输入区直接切换模型：设为当前，并记入"最近使用"（最多 5 个）
export function selectModel(providerId: string, model: string) {
  updateSettings((s) => ({
    ...s,
    activeProviderId: providerId,
    providers: { ...s.providers, [providerId]: { ...(s.providers[providerId] ?? emptyConfig(providerId)), model, vision: guessVision(model) } },
    recentModels: [`${providerId}::${model}`, ...s.recentModels.filter((x) => x !== `${providerId}::${model}`)].slice(0, 5),
  }));
}

// 当前模型的上下文上限及来源：用户填写 > 接口查询 > 型号对照表
export function contextLimit(cfg: ProviderConfig): { limit?: number; source?: 'user' | 'api' | 'table' } {
  const user = cfg.userContextWindows?.[cfg.model];
  if (user) return { limit: user, source: 'user' };
  const api = cfg.contextWindows?.[cfg.model];
  if (api) return { limit: api, source: 'api' };
  const guess = guessContextWindow(cfg.model);
  return guess ? { limit: guess, source: 'table' } : {};
}

// 已填 Key 的厂商（模型菜单只列这些）
export function configuredProviders(s: Settings): { id: string; name: string; cfg: ProviderConfig }[] {
  return Object.entries(s.providers)
    .filter(([, c]) => c.apiKey)
    .map(([id, cfg]) => ({ id, cfg, name: id === CUSTOM_ID && cfg.name ? cfg.name : providerMeta(id).name }));
}

export function connectionOf(id: string, cfg: ProviderConfig) {
  return { protocol: cfg.protocol ?? providerMeta(id).protocol, baseUrl: cfg.baseUrl, apiKey: cfg.apiKey.trim() };
}

// ———— 配置码（Config Code）：在 PPT / Word / Excel 之间迁移设置（M0 发现三者存储不共享） ————
// 格式：KEYNIB1.<plain|enc>.<base64>
// 含 Key 时必须口令加密：PBKDF2(SHA-256, 200k) → AES-GCM-256

const enc = new TextEncoder();
const dec = new TextDecoder();
const b64 = (u: Uint8Array) => btoa(String.fromCharCode(...u));
const unb64 = (s: string) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));

async function deriveKey(pass: string, salt: Uint8Array) {
  const base = await crypto.subtle.importKey('raw', enc.encode(pass), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey(
    { name: 'PBKDF2', salt: salt as BufferSource, iterations: 200000, hash: 'SHA-256' },
    base,
    { name: 'AES-GCM', length: 256 },
    false,
    ['encrypt', 'decrypt'],
  );
}

export async function exportConfigCode(includeKeys: boolean, passphrase?: string): Promise<string> {
  const payload: Partial<Settings> = {
    ...state,
    providers: Object.fromEntries(
      Object.entries(state.providers).map(([k, v]) => [k, includeKeys ? v : { ...v, apiKey: '' }]),
    ),
  };
  const data = enc.encode(JSON.stringify(payload));
  if (!includeKeys) return `KEYNIB1.plain.${b64(data)}`;
  if (!passphrase) throw new Error(t('包含 Key 时必须设置口令'));
  const salt = crypto.getRandomValues(new Uint8Array(16));
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const key = await deriveKey(passphrase, salt);
  const cipher = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, key, data));
  return `KEYNIB1.enc.${b64(salt)}.${b64(iv)}.${b64(cipher)}`;
}

export function configCodeNeedsPassphrase(code: string) {
  return code.trim().startsWith('KEYNIB1.enc.');
}

export async function importConfigCode(code: string, passphrase?: string): Promise<void> {
  const parts = code.trim().split('.');
  if (parts[0] !== 'KEYNIB1') throw new Error(t('不是有效的配置码'));
  let json: string;
  if (parts[1] === 'plain') {
    json = dec.decode(unb64(parts[2]));
  } else if (parts[1] === 'enc') {
    if (!passphrase) throw new Error(t('请输入口令'));
    try {
      const key = await deriveKey(passphrase, unb64(parts[2]));
      json = dec.decode(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: unb64(parts[3]) as BufferSource }, key, unb64(parts[4]) as BufferSource));
    } catch {
      throw new Error(t('口令错误或配置码已损坏'));
    }
  } else {
    throw new Error(t('不是有效的配置码'));
  }
  const incoming = JSON.parse(json) as Settings;
  // 合并：导入的非空 Key 覆盖本地，空 Key 保留本地已有的
  updateSettings((s) => normalizeSettings({
    ...s,
    ...incoming,
    providers: Object.fromEntries(
      [...new Set([...Object.keys(s.providers), ...Object.keys(incoming.providers ?? {})])].map((k) => {
        const a = s.providers[k];
        const b = incoming.providers?.[k];
        return [k, { ...(a ?? emptyConfig(k)), ...(b ?? {}), apiKey: b?.apiKey || a?.apiKey || '' }];
      }),
    ),
  }));
}
