// 消息下方的操作行：时间 · 复制 · 插入到文档 · 重新生成 / 编辑后重发

import { useState, type ReactElement } from 'react';
import { Button, makeStyles, tokens, Tooltip } from '@fluentui/react-components';
import { ArrowClockwiseRegular, CheckmarkRegular, CopyRegular, DocumentArrowDownRegular, EditRegular } from '@fluentui/react-icons';
import { t } from '../i18n';
import { copyText } from './copy';

const useStyles = makeStyles({
  row: { display: 'flex', alignItems: 'center', gap: '0px', fontSize: '11px', color: tokens.colorNeutralForeground4, minHeight: '22px' },
  right: { justifyContent: 'flex-end' },
  time: { marginRight: '4px' },
  btn: { minWidth: '22px', height: '22px', color: tokens.colorNeutralForeground3 },
  note: { marginLeft: '4px', color: tokens.colorNeutralForeground3 },
});

export function formatTime(ts?: number): string {
  if (!ts) return '';
  const d = new Date(ts);
  const hm = d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', hour12: false });
  return d.toDateString() === new Date().toDateString() ? hm : `${hm} ${d.toLocaleDateString([], { month: '2-digit', day: '2-digit' })}`;
}

interface Props {
  ts?: number;
  text: string;
  align?: 'left' | 'right';
  onInsert?: () => Promise<string>; // 返回给用户看的结果说明
  onRegenerate?: () => void;
  onEdit?: () => void;
}

export function MessageActions({ ts, text, align = 'left', onInsert, onRegenerate, onEdit }: Props) {
  const s = useStyles();
  const [note, setNote] = useState('');
  const flash = (msg: string) => {
    setNote(msg);
    setTimeout(() => setNote(''), 2500);
  };
  const icon = (label: string, el: ReactElement, onClick: () => void) => (
    <Tooltip content={label} relationship="label">
      <Button className={s.btn} size="small" appearance="transparent" icon={el} onClick={onClick} />
    </Tooltip>
  );
  return (
    <div className={`${s.row} ${align === 'right' ? s.right : ''}`}>
      {ts ? <span className={s.time}>{formatTime(ts)}</span> : null}
      {text && icon(t('复制'), note === t('已复制') ? <CheckmarkRegular /> : <CopyRegular />, async () => flash((await copyText(text)) ? t('已复制') : t('复制失败，请手动选择文字复制')))}
      {onInsert &&
        icon(t('插入到文档（以修订痕迹呈现）'), <DocumentArrowDownRegular />, async () => {
          try {
            flash(await onInsert());
          } catch (e: any) {
            flash(`${t('插入失败：')}${e?.message ?? e}`);
          }
        })}
      {onEdit && icon(t('编辑后重发'), <EditRegular />, onEdit)}
      {onRegenerate && icon(t('重新生成（先撤销这一轮的修改）'), <ArrowClockwiseRegular />, onRegenerate)}
      {note && note !== t('已复制') && <span className={s.note}>{note}</span>}
    </div>
  );
}
