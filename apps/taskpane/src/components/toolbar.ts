// 输入区工具条的统一样式：所有控件同高（28px）、同圆角、同颜色；图标 20px，文字 12px 常规字重

import { makeStyles, tokens } from '@fluentui/react-components';

export const useToolStyles = makeStyles({
  tool: {
    display: 'inline-flex',
    alignItems: 'center',
    justifyContent: 'center',
    gap: '4px',
    height: '28px',
    minWidth: '28px',
    padding: '0 6px',
    border: 'none',
    borderRadius: '6px',
    backgroundColor: 'transparent',
    color: tokens.colorNeutralForeground2,
    fontFamily: 'inherit',
    fontSize: '12px',
    fontWeight: 400,
    lineHeight: '28px',
    whiteSpace: 'nowrap',
    cursor: 'pointer',
    flexShrink: 0,
    ':hover': { backgroundColor: tokens.colorNeutralBackground1Hover, color: tokens.colorNeutralForeground1 },
    ':disabled': { cursor: 'default', color: tokens.colorNeutralForegroundDisabled, backgroundColor: 'transparent' },
  },
  icon: { padding: 0, width: '28px', fontSize: '20px' },
  text: { minWidth: 0, flexShrink: 1, overflow: 'hidden' },
  label: { overflow: 'hidden', textOverflow: 'ellipsis' },
});
