// 设置页：快捷指令（内置指令的显示偏好；自定义指令的增删改与适用程序）

import { useState, type ReactElement } from 'react';
import { Button, Checkbox, Field, Input, makeStyles, Switch, Textarea, tokens, Tooltip } from '@fluentui/react-components';
import { AddRegular, DeleteRegular, EditRegular, EyeOffRegular, EyeRegular, PinFilled, PinRegular } from '@fluentui/react-icons';
import { hostHasProfile, updateSettings, useSettings } from '../state/settings';
import { getLang, t } from '../i18n';
import { availableCommands, type SlashCommand } from '../state/commands';
import { currentHost } from '../probes/env';
import { Group, Row, useSettingStyles } from './settingsUi';

const HOSTS = ['PowerPoint', 'Word', 'Excel'];

const useStyles = makeStyles({
  editor: { display: 'flex', flexDirection: 'column', gap: '8px', padding: '8px 12px 12px', backgroundColor: tokens.colorNeutralBackground2 },
  hosts: { display: 'flex', gap: '4px', flexWrap: 'wrap' },
  dim: { opacity: 0.5 },
  add: { alignSelf: 'flex-start' },
});

export function CommandSection() {
  const s = useStyles();
  const u = useSettingStyles();
  const settings = useSettings();
  const host = currentHost();
  const [editing, setEditing] = useState<string | null>(null);
  const prefs = settings.commandPrefs;

  // 本程序可用的内置指令（含已隐藏、前提未满足的，便于在这里统一管理）
  const builtins = availableCommands([], {
    host,
    hasProfile: hostHasProfile(settings, host),
    pubmed: settings.pubmed,
    lang: getLang(),
    prefs,
    includeUnavailable: true,
  });
  // 自定义指令：适用于本程序的（未指定程序的视为全部适用）
  const custom = settings.customCommands.filter((c) => !c.hosts?.length || c.hosts.includes(host));

  const setPref = (id: string, patch: { chip?: boolean; hidden?: boolean }) =>
    updateSettings((st) => ({ ...st, commandPrefs: { ...st.commandPrefs, [id]: { ...st.commandPrefs[id], ...patch } } }));
  const save = (c: SlashCommand) => updateSettings((st) => ({ ...st, customCommands: st.customCommands.map((x) => (x.id === c.id ? c : x)) }));
  const add = () => {
    const c: SlashCommand = { id: crypto.randomUUID(), name: t('新指令'), aliases: [], description: '', prompt: '', autoSend: false, hosts: [host] };
    updateSettings((st) => ({ ...st, customCommands: [...st.customCommands, c] }));
    setEditing(c.id);
  };
  const remove = (id: string) => updateSettings((st) => ({ ...st, customCommands: st.customCommands.filter((x) => x.id !== id) }));

  const isChip = (c: SlashCommand) => (Array.isArray(c.chip) ? c.chip.includes(host) : !!c.chip);
  const toggle = (label: string, on: boolean, onIcon: ReactElement, offIcon: ReactElement, onClick: () => void) => (
    <Tooltip content={label} relationship="label">
      <Button size="small" appearance="transparent" icon={on ? onIcon : offIcon} aria-pressed={on} onClick={onClick} />
    </Tooltip>
  );

  return (
    <>
      <Group title={t('内置指令')} footnote={t('图钉：显示为输入框上方的快捷按钮；眼睛：在 / 菜单中显示。')}>
        {builtins.map((c) => {
          const hidden = !!prefs[c.id]?.hidden;
          const needs = c.requires === 'profile' && !hostHasProfile(settings, host) ? t('需先启用规范') : c.requires === 'pubmed' && !settings.pubmed ? t('需开启联网核对文献') : '';
          return (
            <Row
              key={c.id}
              label={`/${c.name}`}
              hint={needs || c.description}
              control={
                <span className={hidden ? s.dim : undefined}>
                  {toggle(t('快捷按钮'), isChip(c), <PinFilled />, <PinRegular />, () => setPref(c.id, { chip: !isChip(c) }))}
                  {toggle(hidden ? t('已从菜单隐藏') : t('在菜单中显示'), !hidden, <EyeRegular />, <EyeOffRegular />, () => setPref(c.id, { hidden: !hidden }))}
                </span>
              }
            />
          );
        })}
      </Group>

      <Group title={t('自定义指令')} footnote={t('与内置指令同名时，以自定义为准。')}>
        {custom.length === 0 && <Row label={t('还没有自定义指令')} hint={t('把常用的要求存成指令，输入 / 即可调用')} />}
        {custom.map((c) => (
          <div key={c.id}>
            <Row
              label={`/${c.name}`}
              hint={[c.autoSend ? t('直接执行') : t('填入后补充'), isChip(c) ? t('快捷按钮') : ''].filter(Boolean).join(' · ')}
              control={
                <span>
                  <Button size="small" appearance="transparent" icon={<EditRegular />} aria-label={t('编辑')} onClick={() => setEditing(editing === c.id ? null : c.id)} />
                  <Button size="small" appearance="transparent" icon={<DeleteRegular />} aria-label={t('删除')} onClick={() => remove(c.id)} />
                </span>
              }
            />
            {editing === c.id && <CommandEditor cmd={c} onChange={save} />}
          </div>
        ))}
        <div className={u.panel}>
          <Button size="small" icon={<AddRegular />} className={s.add} onClick={add}>
            {t('新建指令')}
          </Button>
        </div>
      </Group>
    </>
  );
}

function CommandEditor({ cmd: c, onChange }: { cmd: SlashCommand; onChange: (c: SlashCommand) => void }) {
  const s = useStyles();
  const hosts = c.hosts?.length ? c.hosts : HOSTS;
  const setHost = (h: string, on: boolean) => {
    const next = on ? [...new Set([...hosts, h])] : hosts.filter((x) => x !== h);
    if (next.length) onChange({ ...c, hosts: next.length === HOSTS.length ? undefined : next });
  };
  return (
    <div className={s.editor}>
      <Field label={t('名称（输入 / 后显示）')}>
        <Input size="small" value={c.name} onChange={(_, d) => onChange({ ...c, name: d.value.replace(/\s/g, '') })} />
      </Field>
      <Field label={t('别名（逗号分隔，建议填拼音首字母，如 kt）')}>
        <Input size="small" value={c.aliases.join(', ')} onChange={(_, d) => onChange({ ...c, aliases: d.value.split(/[,，]\s*/).filter(Boolean) })} />
      </Field>
      <Field label={t('说明')}>
        <Input size="small" value={c.description} onChange={(_, d) => onChange({ ...c, description: d.value })} />
      </Field>
      <Field label={t('指令内容（发给 AI 的话）')}>
        <Textarea value={c.prompt} onChange={(_, d) => onChange({ ...c, prompt: d.value })} resize="vertical" textarea={{ rows: 4 }} />
      </Field>
      <Field label={t('适用程序')}>
        <div className={s.hosts}>
          {HOSTS.map((h) => (
            <Checkbox key={h} label={h} checked={hosts.includes(h)} onChange={(_, d) => setHost(h, !!d.checked)} />
          ))}
        </div>
      </Field>
      <Switch checked={c.autoSend} onChange={(_, d) => onChange({ ...c, autoSend: d.checked })} label={t('选中后直接执行（关闭则填入输入框，补充后再发送）')} />
      <Switch checked={!!c.chip} onChange={(_, d) => onChange({ ...c, chip: d.checked })} label={t('显示为输入框上方的快捷按钮')} />
    </div>
  );
}
