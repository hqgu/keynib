// 输入区附件：把当前选区 / 当前页截图作为上下文标签附在下一条消息上；以及把回答插入文档。
// 读取逻辑复用各宿主已有的只读工具，保持与模型自己调用工具时看到的内容一致。

import type { ImagePart } from '@keynib/providers';
import { m, t } from '../i18n';
import { createPptTools } from './powerpoint/tools';
import { PptChangeset } from './powerpoint/changeset';
import { createWordTools } from './word/tools';
import { createExcelTools } from './excel/tools';
import { ExcelChangeset } from './excel/changeset';
import { markdownToParagraphs } from './markdown';

export interface Attachment {
  id: string;
  kind: 'selection' | 'screenshot';
  label: string; // 标签上显示的简短说明
  text?: string; // 发给模型的上下文
  image?: ImagePart;
}

const tool = (list: { name: string; run: (a: any) => Promise<{ text: string; summary?: string; images?: ImagePart[] }> }[], name: string) =>
  list.find((x) => x.name === name)!;

// 读取当前选区（点击按钮那一刻的快照）
export async function captureSelection(host: string): Promise<Attachment> {
  const id = crypto.randomUUID();
  if (host === 'PowerPoint') {
    const r = await tool(createPptTools(() => new PptChangeset()), 'get_selection').run({});
    return { id, kind: 'selection', label: r.summary ?? t('当前选择'), text: m('用户当前选中：') + r.text };
  }
  if (host === 'Word') {
    const r = await tool(createWordTools(), 'get_selection').run({});
    return { id, kind: 'selection', label: r.summary ?? t('当前选择'), text: m('用户当前选中：') + r.text };
  }
  if (host === 'Excel') {
    // 选中整列 / 整表时选区可达上百万行：先与已用区域取交集，再截到最多 50 行，避免一次读入整列
    const info = await Excel.run(async (ctx) => {
      const sel = ctx.workbook.getSelectedRange();
      sel.load('address');
      const ws = sel.worksheet;
      ws.load('name');
      const inter = sel.getIntersectionOrNullObject(ws.getUsedRange(true));
      inter.load('rowCount');
      await ctx.sync();
      const short = sel.address.split('!').pop()!;
      if (inter.isNullObject) return { sheet: ws.name, short, bounded: '', rows: 0 };
      const bounded = inter.rowCount > 50 ? inter.getRow(0).getResizedRange(49, 0) : inter;
      bounded.load('address');
      await ctx.sync();
      return { sheet: ws.name, short, bounded: bounded.address.split('!').pop()!, rows: inter.rowCount };
    });
    if (!info.bounded) return { id, kind: 'selection', label: info.short, text: m('用户当前选中的区域 {a} 是空的。').replace('{a}', `${info.sheet}!${info.short}`) };
    const r = await tool(createExcelTools(() => new ExcelChangeset()), 'read_range').run({ sheet: info.sheet, address: info.bounded, maxRows: 50 });
    const note = info.rows > 50 ? m('（共 {n} 行有数据，这里只附前 50 行）').replace('{n}', String(info.rows)) : '';
    return { id, kind: 'selection', label: info.short, text: m('用户当前选中的区域 {a}{note}：').replace('{a}', `${info.sheet}!${info.short}`).replace('{note}', note) + r.text };
  }
  throw new Error(t('当前程序不支持读取选区'));
}

// 当前页截图（仅 PowerPoint，且模型支持看图）
export async function captureSlide(): Promise<Attachment> {
  const tools = createPptTools(() => new PptChangeset());
  const sel = JSON.parse((await tool(tools, 'get_selection').run({})).text) as { slides: number[] };
  const slide = sel.slides[0] ?? 1;
  const r = await tool(tools, 'screenshot_slide').run({ slide });
  return { id: crypto.randomUUID(), kind: 'screenshot', label: t('第 {n} 页截图', { n: slide }), text: m('附图为第 {n} 页的截图。').replace('{n}', String(slide)), image: r.images?.[0] };
}

// Word：在光标所在段落之后插入，并以修订痕迹呈现（插入期间强制开修订，结束后恢复原设置）
export async function insertIntoWord(md: string): Promise<number> {
  const paras = markdownToParagraphs(md);
  if (!paras.length) return 0;
  await Word.run(async (ctx) => {
    ctx.document.load('changeTrackingMode');
    await ctx.sync();
    const original = ctx.document.changeTrackingMode;
    ctx.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
    try {
      let anchor = ctx.document.getSelection().paragraphs.getLast();
      for (const p of paras) anchor = anchor.insertParagraph(p, 'After');
      await ctx.sync();
    } finally {
      ctx.document.changeTrackingMode = original;
      await ctx.sync();
    }
  });
  return paras.length;
}
