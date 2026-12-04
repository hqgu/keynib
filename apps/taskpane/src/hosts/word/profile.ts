// Word 写作规范（Writing Profile）：交给模型遵守的写作约定；纯逻辑，可单元测试

import type { RefStyle } from '@keynib/core';

export interface WritingProfile {
  enabled: boolean;
  refStyle: RefStyle; // 文末参考文献格式
  tone: 'academic' | 'formal' | 'plain';
  bilingualTerms: boolean; // 术语首次出现补英文全称及缩写
  cjkTypography: boolean; // 中文全角标点；数字与单位之间空格
  notes: string; // 其他自由规则
}

// 默认值按用户习惯：参考文献 GB/T 7714-2015、正文按出现顺序编号；术语首次出现给中英文及缩写
export const DEFAULT_WRITING: WritingProfile = {
  enabled: true,
  refStyle: 'gbt7714',
  tone: 'academic',
  bilingualTerms: true,
  cjkTypography: true,
  notes: '',
};

export function normalizeWriting(p?: Partial<WritingProfile> | null): WritingProfile {
  return { ...DEFAULT_WRITING, ...(p ?? {}) };
}

const REF: Record<RefStyle, string> = {
  gbt7714: 'GB/T 7714-2015（顺序编码制：正文按首次引用顺序用方括号编号，如 [1]、[2-4]；文末参考文献表按编号排列）',
  vancouver: 'Vancouver（顺序编码制：正文按首次引用顺序编号；文末参考文献表按编号排列）',
  apa: 'APA 第 7 版（著者-出版年制：正文标注如 (Schulz et al., 2002)；文末参考文献表按第一作者姓氏字母排序）',
};

const TONE: Record<WritingProfile['tone'], string> = {
  academic: '学术：术语准确统一、句式严谨、去口语化，避免主观夸大',
  formal: '正式：书面、清晰、礼貌，避免口语和网络用语',
  plain: '通俗：短句、少术语，必要的术语给出简短解释',
};

export function writingPrompt(p: WritingProfile, opts: { pubmed?: boolean } = {}): string {
  const lines = [
    '# 写作规范（必须遵守）',
    `- 语言风格：${TONE[p.tone]}。`,
    `- 参考文献：${REF[p.refStyle]}。` +
      (opts.pubmed
        ? '文献必须来自 pubmed_search，文末条目原样使用其返回的 reference，不要自行改写；已有引用用 verify_citation 核对。'
        : '只引用你确定存在的文献；无法确定的条目标注"[待核实]"，不要编造作者、期刊、卷期或页码。'),
    p.bilingualTerms ? '- 专业术语首次出现时给出中文、英文全称及缩写，如"随机对照试验（Randomized Controlled Trial, RCT）"；之后可只用中文或缩写。' : '',
    p.cjkTypography ? '- 中文排版：中文语境用全角标点；数字与单位之间保留一个空格（如 20 mg、5 mL；百分号和角度符号紧跟数字，如 95%、30°）。' : '',
    p.notes ? `- 其他要求：${p.notes}` : '',
  ];
  return lines.filter(Boolean).join('\n');
}
