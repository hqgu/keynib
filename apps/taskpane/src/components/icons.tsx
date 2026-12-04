// 自绘小图标（Fluent 图标库没有合适的）：20×20 网格、1px 线宽，与 Fluent Regular 系列一致，颜色跟随文字

export function TextCursorIcon({ size = 20 }: { size?: number }) {
  // I 字形文本光标：表示"引用当前选中的文字"
  return (
    <svg width={size} height={size} viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1" strokeLinecap="round" aria-hidden>
      <path d="M7.5 3.5h5M7.5 16.5h5M10 3.5v13" />
    </svg>
  );
}
