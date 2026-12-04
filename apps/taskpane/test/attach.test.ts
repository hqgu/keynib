// "插入到文档"：Markdown 回答转为纯文本段落
import { test } from 'node:test';
import assert from 'node:assert/strict';

test('markdownToParagraphs：去掉标题井号、加粗、行内代码，列表改为圆点，跳过表格分隔行与空行', async () => {
  const { markdownToParagraphs } = await import('../src/hosts/markdown.ts');
  const md = '## 结论\n\n**主要发现**：效应显著\n- 第一点 `p < 0.05`\n* 第二点\n\n| a | b |\n|---|---|\n| 1 | 2 |';
  assert.deepEqual(markdownToParagraphs(md), ['结论', '主要发现：效应显著', '• 第一点 p < 0.05', '• 第二点', '| a | b |', '| 1 | 2 |']);
});
