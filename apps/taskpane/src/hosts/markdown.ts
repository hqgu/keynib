// 纯文本处理（不依赖 Office.js，可单元测试）

// 把 Markdown 回答粗略转成纯文本段落（去掉标题井号、列表符号、加粗记号）
export function markdownToParagraphs(md: string): string[] {
  return md
    .replace(/```[\s\S]*?```/g, (b) => b.replace(/```\w*\n?/g, ''))
    .split('\n')
    .map((l) =>
      l
        .replace(/^#{1,6}\s+/, '')
        .replace(/^\s*[-*+]\s+/, '• ')
        .replace(/\*\*(.+?)\*\*/g, '$1')
        .replace(/`([^`]+)`/g, '$1')
        .trimEnd(),
    )
    .filter((l) => l.trim() && !/^\s*\|?\s*:?-{3,}/.test(l));
}
