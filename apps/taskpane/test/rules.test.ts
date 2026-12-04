// Word 写作规范、Excel 分析规范：每个设置都要真正改变提示词或格式
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { DEFAULT_WRITING as W, normalizeWriting, writingPrompt } from '../src/hosts/word/profile.ts';
import { DEFAULT_ANALYSIS as A, analysisPrompt, normalizeAnalysis, pValueFormat, resolveNumberFormat, statFormat } from '../src/hosts/excel/profile.ts';

test('写作规范默认：GB/T 7714-2015 顺序编码、学术风格、术语中英对照、中文排版', () => {
  const p = writingPrompt(W);
  assert.match(p, /GB\/T 7714-2015（顺序编码制/);
  assert.match(p, /学术/);
  assert.match(p, /Randomized Controlled Trial, RCT/);
  assert.match(p, /全角标点/);
  assert.match(p, /\[待核实\]/);
});

test('写作规范：每个开关都改变提示词', () => {
  assert.match(writingPrompt({ ...W, refStyle: 'apa' }), /APA 第 7 版（著者-出版年制/);
  assert.match(writingPrompt({ ...W, refStyle: 'vancouver' }), /Vancouver/);
  assert.match(writingPrompt({ ...W, tone: 'plain' }), /通俗/);
  assert.doesNotMatch(writingPrompt({ ...W, bilingualTerms: false }), /RCT/);
  assert.doesNotMatch(writingPrompt({ ...W, cjkTypography: false }), /全角标点/);
  assert.match(writingPrompt({ ...W, notes: '目标期刊 BMJ' }), /目标期刊 BMJ/);
  assert.match(writingPrompt(W, { pubmed: true }), /原样使用其返回的 reference/);
});

test('写作规范：补齐缺失字段', () => {
  assert.deepEqual(normalizeWriting({ refStyle: 'apa' }), { ...W, refStyle: 'apa' });
  assert.deepEqual(normalizeWriting(undefined), W);
});

test('分析规范：小数位与 P 值格式', () => {
  assert.equal(statFormat(A), '0.00');
  assert.equal(statFormat({ ...A, decimals: 0 }), '0');
  assert.equal(statFormat({ ...A, decimals: 3 }), '0.000');
  assert.equal(pValueFormat(A), '[<0.001]"<0.001";0.000');
  assert.equal(pValueFormat({ ...A, pFormat: 'exact' }), '0.000');
  assert.equal(resolveNumberFormat('stat', { ...A, decimals: 1 }), '0.0');
  assert.equal(resolveNumberFormat('pvalue', A), '[<0.001]"<0.001";0.000');
  assert.equal(resolveNumberFormat('0.0%', A), '0.0%', '普通格式原样');
  assert.equal(resolveNumberFormat('stat', null), '0.00', '未启用规范时预设仍可用');
});

test('分析规范：提示词随设置变化；小数位被限制在 0–6', () => {
  assert.match(analysisPrompt(A), /保留 2 位小数/);
  assert.match(analysisPrompt(A), /均数 ± 标准差，偏态的报告中位数/);
  assert.match(analysisPrompt({ ...A, summary: 'medianIQR' }), /一律报告中位数/);
  assert.match(analysisPrompt({ ...A, palette: 'colorblind' }), /色盲友好/);
  assert.equal(normalizeAnalysis({ decimals: 12 } as any).decimals, 6);
  assert.equal(normalizeAnalysis({ decimals: -1 } as any).decimals, 0);
});
