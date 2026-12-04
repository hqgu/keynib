// 快捷指令单元测试
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { availableCommands, filterCommands, lintPrompt, slashQuery, type SlashCommand } from '../src/state/commands.ts';

const ctx = { host: 'PowerPoint', hasProfile: true, pubmed: true };

test('只有以 / 开头且未输入空白时才触发', () => {
  assert.equal(slashQuery('/'), '');
  assert.equal(slashQuery('/rs'), 'rs');
  assert.equal(slashQuery('/润色'), '润色');
  assert.equal(slashQuery('/rs 第三页'), null);
  assert.equal(slashQuery('请 /rs'), null);
  assert.equal(slashQuery(''), null);
});

test('按名称、拼音首字母、英文别名、描述筛选', () => {
  const all = availableCommands([], ctx);
  assert.equal(filterCommands(all, '精简')[0].id, 'bullets');
  assert.equal(filterCommands(all, 'jj')[0].id, 'bullets');
  assert.equal(filterCommands(all, 'diagram')[0].id, 'diagram');
  assert.equal(filterCommands(all, 'gf')[0].id, 'lint');
  assert.ok(filterCommands(all, 'PubMed').some((c) => c.id === 'cite'));
  assert.equal(filterCommands(all, 'zzzz').length, 0);
  assert.equal(filterCommands(all, '').length, all.length);
});

test('按宿主与前置条件过滤', () => {
  const word = availableCommands([], { host: 'Word', hasProfile: true, pubmed: false });
  assert.ok(word.some((c) => c.id === 'shorten'));
  assert.ok(word.some((c) => c.id === 'academic'));
  assert.ok(!word.some((c) => c.id === 'bullets')); // PPT 专用
  assert.ok(!availableCommands([], ctx).some((c) => c.id === 'academic')); // Word 专用
  assert.ok(!word.some((c) => c.id === 'outline')); // PPT 专用
  assert.ok(!word.some((c) => c.id === 'cite')); // 需要 PubMed
  const noProfile = availableCommands([], { host: 'PowerPoint', hasProfile: false, pubmed: true });
  assert.ok(!noProfile.some((c) => c.id === 'lint'));
});

test('自定义指令同名覆盖内置，并追加到列表', () => {
  const mine: SlashCommand[] = [
    { id: 'u1', name: '精简要点', aliases: ['jj'], description: '我的精简', prompt: '按我的风格精简', autoSend: true },
    { id: 'u2', name: '课堂提问', aliases: ['tw'], description: '每页加一个思考题', prompt: '为每页加一个思考题', autoSend: true },
  ];
  const all = availableCommands(mine, ctx);
  assert.equal(all.filter((c) => c.name === '精简要点').length, 1);
  assert.equal(all.find((c) => c.name === '精简要点')!.prompt, '按我的风格精简');
  assert.equal(filterCommands(all, 'tw')[0].id, 'u2');
});

test('规范检查指令随 PubMed 开关包含引用核对', () => {
  assert.match(lintPrompt(true), /verify_citation/);
  assert.doesNotMatch(lintPrompt(false), /verify_citation/);
});

test('快捷按钮：按宿主与前置条件筛选，自定义指令可勾选', async () => {
  const { chipCommands } = await import('../src/state/commands.ts');
  const names = (host: string, hasProfile = false, custom: any[] = []) =>
    chipCommands(availableCommands(custom, { host, hasProfile, pubmed: false }), host).map((c) => c.name);
  assert.deepEqual(names('PowerPoint'), ['按大纲生成', '检查排版', '精简要点', '转为图示']);
  assert.deepEqual(names('PowerPoint', true), ['按大纲生成', '检查排版', '精简要点', '转为图示', '规范检查']);
  assert.deepEqual(names('Word'), ['学术润色', '精简', '检查逻辑', '统计报告检查']);
  assert.deepEqual(names('Excel'), ['数据概览', '基线表', '分组比较', '画图']);
  const mine = { id: 'x', name: '我的', aliases: [], description: '', prompt: 'p', autoSend: true, chip: true };
  assert.deepEqual(names('Excel', false, [mine]).at(-1), '我的');
});

test('Word 规范检查：启用写作规范时出现在快捷按钮；显示偏好可隐藏或取消快捷按钮', async () => {
  const { chipCommands } = await import('../src/state/commands.ts');
  const names = (o: any) => chipCommands(availableCommands([], { host: 'Word', pubmed: false, ...o }), 'Word').map((c) => c.name);
  assert.deepEqual(names({ hasProfile: false }), ['学术润色', '精简', '检查逻辑', '统计报告检查']);
  assert.deepEqual(names({ hasProfile: true }), ['学术润色', '精简', '检查逻辑', '统计报告检查', '规范检查']);
  assert.deepEqual(names({ hasProfile: true, prefs: { logic: { chip: false } } }), ['学术润色', '精简', '统计报告检查', '规范检查']);
  assert.deepEqual(names({ hasProfile: true, prefs: { translate: { chip: true } } }), ['学术润色', '精简', '检查逻辑', '统计报告检查', '翻译', '规范检查']);
  const menu = availableCommands([], { host: 'Word', hasProfile: true, pubmed: false, prefs: { translate: { hidden: true } } }).map((c) => c.id);
  assert.ok(!menu.includes('translate'), '隐藏后不出现在菜单');
  const all = availableCommands([], { host: 'Word', hasProfile: false, pubmed: false, prefs: { translate: { hidden: true } }, includeUnavailable: true }).map((c) => c.id);
  assert.ok(all.includes('translate') && all.includes('wlint') && all.includes('cite'), '设置页列出全部');
  assert.ok(!all.includes('lint'), 'PPT 专用指令不出现在 Word');
});

test('自定义指令按适用程序筛选；同名覆盖只在适用的程序生效', () => {
  const mine = { id: 'x', name: '精简', aliases: [], description: '', prompt: 'p', autoSend: true, hosts: ['Excel'] };
  const word = availableCommands([mine], { host: 'Word', hasProfile: false, pubmed: false });
  assert.equal(word.find((c) => c.name === '精简')?.builtin, true, 'Word 中仍是内置精简');
  const excel = availableCommands([mine], { host: 'Excel', hasProfile: false, pubmed: false });
  assert.equal(excel.filter((c) => c.name === '精简').length, 1);
  assert.equal(excel.find((c) => c.name === '精简')?.builtin, undefined);
});

test('内置指令按程序区分：文字类指令不出现在 Excel，数据类不出现在 PPT / Word；每个英文都有翻译', () => {
  const ids = (host: string) => availableCommands([], { host, hasProfile: true, pubmed: true, includeUnavailable: true }).map((c) => c.id);
  assert.deepEqual(ids('PowerPoint'), ['outline', 'layout', 'bullets', 'diagram', 'split', 'table', 'summary', 'lint', 'terms', 'cite']);
  assert.deepEqual(ids('Word'), ['academic', 'shorten', 'logic', 'stats', 'guideline', 'rebuttal', 'translate', 'wlint', 'terms', 'cite']);
  assert.deepEqual(ids('Excel'), ['overview', 'describe', 'table1', 'compare', 'crosstab', 'corr', 'chart', 'pivot', 'interpret']);
  const en = availableCommands([], { host: 'Excel', hasProfile: true, pubmed: true, lang: 'en' });
  assert.ok(en.every((c) => /^[\x00-\x7F–→·]+$/.test(c.name + c.description)), '英文界面下名称与说明均为英文');
});
