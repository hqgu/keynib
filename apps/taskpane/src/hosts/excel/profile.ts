// Excel 分析规范（Analysis Profile）：小数位、P 值写法、统计量呈现、图表字体与配色；纯逻辑，可单元测试
// 小数位与 P 值通过 format_output 的预设数字格式落实；图表字体与配色由 create_chart 直接设置

export interface AnalysisProfile {
  enabled: boolean;
  decimals: number; // 统计量小数位
  pFormat: 'threshold' | 'exact'; // threshold：P < 0.001 显示为 "<0.001"，其余 3 位小数；exact：一律 3 位小数
  summary: 'auto' | 'meanSD' | 'medianIQR'; // 连续变量的描述方式
  chartFont: string;
  palette: 'default' | 'colorblind' | 'grayscale';
  notes: string;
}

// 字体沿用用户习惯（微软雅黑）；小数位、P 值、统计量为医学统计常用约定
export const DEFAULT_ANALYSIS: AnalysisProfile = {
  enabled: true,
  decimals: 2,
  pFormat: 'threshold',
  summary: 'auto',
  chartFont: '微软雅黑',
  palette: 'default',
  notes: '',
};

export function normalizeAnalysis(p?: Partial<AnalysisProfile> | null): AnalysisProfile {
  const n = { ...DEFAULT_ANALYSIS, ...(p ?? {}) };
  n.decimals = Math.max(0, Math.min(6, Math.round(Number(n.decimals) || 0)));
  return n;
}

// Okabe-Ito 色盲友好配色；灰阶适合黑白打印
export const PALETTES: Record<AnalysisProfile['palette'], string[] | null> = {
  default: null, // 不改，用 Excel 主题色
  colorblind: ['#0072B2', '#E69F00', '#009E73', '#D55E00', '#CC79A7', '#56B4E9', '#F0E442', '#000000'],
  grayscale: ['#1A1A1A', '#666666', '#999999', '#C8C8C8', '#404040', '#808080'],
};

export function statFormat(p: AnalysisProfile): string {
  return p.decimals > 0 ? `0.${'0'.repeat(p.decimals)}` : '0';
}

// Excel 条件数字格式：单元格仍是公式算出的数值，只是显示为 "<0.001"
export function pValueFormat(p: AnalysisProfile): string {
  return p.pFormat === 'threshold' ? '[<0.001]"<0.001";0.000' : '0.000';
}

// format_output 的 numberFormat 预设：stat / pvalue 由规范决定，其他原样
export function resolveNumberFormat(fmt: string, p: AnalysisProfile | null): string {
  if (!p?.enabled) return fmt === 'stat' ? '0.00' : fmt === 'pvalue' ? '[<0.001]"<0.001";0.000' : fmt;
  return fmt === 'stat' ? statFormat(p) : fmt === 'pvalue' ? pValueFormat(p) : fmt;
}

const SUMMARY: Record<AnalysisProfile['summary'], string> = {
  auto: '近似正态的连续变量报告均数 ± 标准差，偏态的报告中位数（四分位数间距，IQR）；在结果中注明判断依据',
  meanSD: '连续变量一律报告均数 ± 标准差',
  medianIQR: '连续变量一律报告中位数（四分位数间距，IQR）',
};

export function analysisPrompt(p: AnalysisProfile): string {
  return [
    '# 分析规范（必须遵守）',
    `- 数字格式：统计量保留 ${p.decimals} 位小数——对结果区域调用 format_output，numberFormat 填 "stat"；P 值列填 "pvalue"（${p.pFormat === 'threshold' ? 'P < 0.001 显示为 "<0.001"，其余 3 位小数' : '一律 3 位小数'}）。计数与百分比按常规格式。`,
    `- 描述统计：${SUMMARY[p.summary]}；分类变量报告 n (%)。`,
    `- 图表：字体与配色由 create_chart 按规范自动设置（字体 ${p.chartFont}${p.palette === 'default' ? '' : p.palette === 'colorblind' ? '，色盲友好配色' : '，灰阶配色'}），不要另行修改。`,
    p.notes ? `- 其他要求：${p.notes}` : '',
  ]
    .filter(Boolean)
    .join('\n');
}
