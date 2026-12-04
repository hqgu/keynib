// 快捷按钮行末尾的"+ 自定义"：就地新建一条自定义指令（默认只用于当前程序、显示为快捷按钮）
// 输入框已有内容时自动填为指令内容，方便把刚写好的要求存成指令

import { useState } from 'react';
import { Button, Field, Input, makeStyles, Popover, PopoverSurface, PopoverTrigger, Switch, Textarea, tokens } from '@fluentui/react-components';
import { AddRegular } from '@fluentui/react-icons';
import { t } from '../i18n';
import { updateSettings } from '../state/settings';
import type { SlashCommand } from '../state/commands';

const useStyles = makeStyles({
  chip: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '2px',
    border: `1px dashed ${tokens.colorNeutralStroke1}`,
    borderRadius: '999px',
    padding: '2px 10px',
    fontSize: '12px',
    backgroundColor: 'transparent',
    color: tokens.colorNeutralForeground3,
    cursor: 'pointer',
    whiteSpace: 'nowrap',
    ':hover': { color: tokens.colorNeutralForeground1, border: `1px dashed ${tokens.colorNeutralStroke1Hover}` },
    ':disabled': { cursor: 'default', color: tokens.colorNeutralForegroundDisabled },
  },
  form: { display: 'flex', flexDirection: 'column', gap: '8px', width: '260px', maxWidth: '86vw' },
  btns: { display: 'flex', gap: '6px', justifyContent: 'flex-end' },
});

export function CustomCommandButton({ host, draft, disabled }: { host: string; draft: string; disabled?: boolean }) {
  const s = useStyles();
  const [open, setOpen] = useState(false);
  const [name, setName] = useState('');
  const [prompt, setPrompt] = useState('');
  const [autoSend, setAutoSend] = useState(true);

  const onOpen = (o: boolean) => {
    setOpen(o);
    if (o) {
      setName('');
      setPrompt(draft.startsWith('/') ? '' : draft.trim());
      setAutoSend(true);
    }
  };

  const save = () => {
    const c: SlashCommand = {
      id: crypto.randomUUID(),
      name: name.trim().replace(/\s/g, ''),
      aliases: [],
      description: prompt.trim().replace(/\s+/g, ' ').slice(0, 40),
      prompt: prompt.trim(),
      autoSend,
      hosts: host === 'Unknown' ? undefined : [host],
      chip: true,
    };
    updateSettings((st) => ({ ...st, customCommands: [...st.customCommands, c] }));
    setOpen(false);
  };

  return (
    <Popover open={open} onOpenChange={(_, d) => onOpen(d.open)} positioning="above-start" trapFocus>
      <PopoverTrigger disableButtonEnhancement>
        <button className={s.chip} disabled={disabled} title={t('新建自定义指令')}>
          <AddRegular fontSize={12} />
          {t('自定义')}
        </button>
      </PopoverTrigger>
      <PopoverSurface>
        <div className={s.form}>
          <Field label={t('名称')} required>
            <Input size="small" value={name} placeholder={t('如：改成三线表')} onChange={(_, d) => setName(d.value)} />
          </Field>
          <Field label={t('指令内容（发给 AI 的话）')} required>
            <Textarea value={prompt} onChange={(_, d) => setPrompt(d.value)} textarea={{ rows: 4 }} placeholder={t('如：把当前表格改成三线表，表头加粗，数字右对齐')} />
          </Field>
          <Switch checked={autoSend} onChange={(_, d) => setAutoSend(d.checked)} label={t('点击即执行（关闭则填入输入框，补充后再发送）')} />
          <div className={s.btns}>
            <Button size="small" onClick={() => setOpen(false)}>{t('取消')}</Button>
            <Button size="small" appearance="primary" disabled={!name.trim() || !prompt.trim()} onClick={save}>{t('保存')}</Button>
          </div>
        </div>
      </PopoverSurface>
    </Popover>
  );
}
