// 设置页公共组件：分组卡片（Group）与设置行（Row），各页签共用以保持样式一致

import type { ReactNode } from 'react';
import { makeStyles, tokens } from '@fluentui/react-components';
import { ChevronRightRegular } from '@fluentui/react-icons';

export const useSettingStyles = makeStyles({
  group: { display: 'flex', flexDirection: 'column', gap: '6px' },
  groupTitle: { fontSize: '12px', fontWeight: 600, color: tokens.colorNeutralForeground3, padding: '0 4px' },
  card: {
    display: 'flex',
    flexDirection: 'column',
    borderRadius: '10px',
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
    overflow: 'hidden',
  },
  srow: {
    display: 'flex',
    alignItems: 'center',
    gap: '10px',
    minHeight: '44px',
    padding: '6px 12px',
    boxSizing: 'border-box',
    borderTop: `1px solid ${tokens.colorNeutralStroke3}`,
    ':first-child': { borderTop: 'none' },
    width: '100%',
    textAlign: 'left',
    color: tokens.colorNeutralForeground1,
    fontFamily: 'inherit',
  },
  srowBtn: { border: 'none', borderTop: `1px solid ${tokens.colorNeutralStroke3}`, background: 'transparent', cursor: 'pointer', ':hover': { backgroundColor: tokens.colorNeutralBackground1Hover } },
  rowText: { flex: 1, minWidth: 0, display: 'flex', flexDirection: 'column', gap: '1px' },
  rowLabel: { fontSize: '13px' },
  rowHint: { fontSize: '11px', color: tokens.colorNeutralForeground3 },
  footnote: { fontSize: '11px', color: tokens.colorNeutralForeground3, padding: '0 4px', lineHeight: '16px' },
  compact: { width: '120px', flexShrink: 0 },
  num: { width: '64px', flexShrink: 0 },
  panel: { display: 'flex', flexDirection: 'column', gap: '8px', padding: '4px 12px 12px', backgroundColor: tokens.colorNeutralBackground2 },
  panelBtn: { alignSelf: 'flex-start' },
  wide: { width: '150px', flexShrink: 0 },
  err: { color: tokens.colorPaletteRedForeground1 },
  chev: { color: tokens.colorNeutralForeground3, flexShrink: 0 },
});

// 设置分组：小标题 + 圆角卡片，卡片内各行以细线分隔
export function Group({ title, children, footnote }: { title: string; children: ReactNode; footnote?: string }) {
  const s = useSettingStyles();
  return (
    <div className={s.group}>
      <span className={s.groupTitle}>{title}</span>
      <div className={s.card}>{children}</div>
      {footnote && <span className={s.footnote}>{footnote}</span>}
    </div>
  );
}

// 设置行：左侧名称与说明，右侧控件；可点击的行（onClick）右侧显示箭头
export function Row({ label, hint, control, onClick, open, danger }: { label: string; hint?: string; control?: ReactNode; onClick?: () => void; open?: boolean; danger?: boolean }) {
  const s = useSettingStyles();
  const body = (
    <>
      <span className={s.rowText}>
        <span className={`${s.rowLabel} ${danger ? s.err : ''}`}>{label}</span>
        {hint && <span className={s.rowHint}>{hint}</span>}
      </span>
      {control}
      {onClick && <ChevronRightRegular className={s.chev} style={{ transform: open ? 'rotate(90deg)' : undefined, transition: 'transform .15s' }} />}
    </>
  );
  return onClick ? (
    <button className={`${s.srow} ${s.srowBtn}`} onClick={onClick} aria-expanded={open}>
      {body}
    </button>
  ) : (
    <div className={s.srow}>{body}</div>
  );
}

