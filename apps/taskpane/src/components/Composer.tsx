// 输入区（参考 LLM-for-Zotero）：快捷按钮行 + 输入卡片（模式 · 上下文标签 / 输入框 / 工具条）+ 状态行

import { useEffect, useRef, useState, type KeyboardEvent, type RefObject } from 'react';
import {
  Button,
  makeStyles,
  Menu,
  MenuDivider,
  MenuGroup,
  MenuGroupHeader,
  MenuItemRadio,
  MenuList,
  MenuPopover,
  MenuTrigger,
  Spinner,
  tokens,
  Tooltip,
} from '@fluentui/react-components';
import { ArrowUpFilled, Camera20Regular, CameraRegular, ChevronDownRegular, DismissRegular, DocumentRegular, SlashForward20Regular, StopFilled } from '@fluentui/react-icons';
import { TextCursorIcon } from './icons';
import { useToolStyles } from './toolbar';
import { CustomCommandButton } from './CustomCommandButton';
import { t } from '../i18n';
import { filterCommands, slashQuery, type SlashCommand } from '../state/commands';
import { updateSettings, useSettings } from '../state/settings';
import type { Attachment } from '../hosts/attach';
import { SlashMenu } from './SlashMenu';
import { ModelPicker } from './ModelPicker';
import { ContextRing, kTokens, type ContextInfo } from './ContextRing';

const useStyles = makeStyles({
  root: { padding: '4px 10px 6px', display: 'flex', flexDirection: 'column', gap: '6px', position: 'relative', flexShrink: 0 },
  chips: { display: 'flex', gap: '6px', flexWrap: 'wrap' },
  chip: {
    border: 'none',
    borderRadius: '999px',
    padding: '3px 10px',
    fontSize: '12px',
    backgroundColor: tokens.colorNeutralBackground3,
    color: tokens.colorNeutralForeground1,
    cursor: 'pointer',
    whiteSpace: 'nowrap',
    ':hover': { backgroundColor: tokens.colorNeutralBackground3Hover },
    ':disabled': { cursor: 'default', color: tokens.colorNeutralForegroundDisabled },
  },
  card: {
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: '12px',
    backgroundColor: tokens.colorNeutralBackground1,
    boxShadow: tokens.shadow2,
    padding: '8px 10px 6px',
    display: 'flex',
    flexDirection: 'column',
    gap: '4px',
    ':focus-within': { border: `1px solid ${tokens.colorBrandStroke1}` },
  },
  top: { display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap', minWidth: 0 },
  mode: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '2px',
    border: 'none',
    background: 'transparent',
    padding: '1px 2px',
    fontSize: '12px',
    fontWeight: 700,
    color: tokens.colorNeutralForeground1,
    cursor: 'pointer',
    borderRadius: '4px',
    whiteSpace: 'nowrap',
    ':hover': { backgroundColor: tokens.colorNeutralBackground1Hover },
  },
  ctx: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '3px',
    maxWidth: '100%',
    minWidth: 0,
    fontSize: '12px',
    color: tokens.colorNeutralForeground2,
    padding: '1px 4px',
    borderRadius: '4px',
  },
  ctxDoc: { color: tokens.colorBrandForeground1 },
  ctxAttach: { backgroundColor: tokens.colorBrandBackground2 },
  ctxText: { overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: '170px' },
  x: { border: 'none', background: 'transparent', padding: 0, display: 'inline-flex', cursor: 'pointer', color: tokens.colorNeutralForeground3 },
  input: {
    border: 'none',
    outline: 'none',
    resize: 'none',
    fontFamily: 'inherit',
    fontSize: '13px',
    lineHeight: '19px',
    padding: '2px 0',
    backgroundColor: 'transparent',
    color: tokens.colorNeutralForeground1,
    width: '100%',
    '::placeholder': { color: tokens.colorNeutralForeground4 },
  },
  bar: { display: 'flex', alignItems: 'center', gap: '2px', minWidth: 0 },
  spacer: { flex: 1 },
  round: { minWidth: '28px', width: '28px', height: '28px', marginLeft: '2px' },
  status: { display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px', fontSize: '11px', color: tokens.colorNeutralForeground3, padding: '0 4px' },
  statusText: { display: 'inline-flex', alignItems: 'center', gap: '4px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' },
});

interface Props {
  host: string;
  input: string;
  setInput: (v: string) => void;
  inputRef: RefObject<HTMLTextAreaElement>;
  placeholder: string;
  commands: SlashCommand[];
  chips: SlashCommand[];
  onCommand: (c: SlashCommand) => void;
  docName: string;
  attachments: Attachment[];
  onAddSelection: () => void;
  onAddScreenshot?: () => void; // 省略则不显示截图按钮
  onRemoveAttachment: (id: string) => void;
  attaching: boolean;
  running: boolean;
  status: string;
  totalTokens: number;
  context?: ContextInfo;
  onSend: () => void;
  onStop: () => void;
  onOpenSettings: () => void;
}

export function Composer(p: Props) {
  const s = useStyles();
  const ts = useToolStyles();
  const settings = useSettings();
  const isPpt = p.host === 'PowerPoint';
  const [menuIndex, setMenuIndex] = useState(0);
  const [menuClosed, setMenuClosed] = useState(false); // Esc 关闭后，直到输入变化前不再弹出

  const query = slashQuery(p.input);
  const menuItems = query !== null && !menuClosed ? filterCommands(p.commands, query) : null;

  // 输入框随内容增高（2–8 行）
  useEffect(() => {
    const el = p.inputRef.current;
    if (!el) return;
    el.style.height = 'auto';
    el.style.height = `${Math.min(el.scrollHeight, 8 * 19 + 4)}px`;
  }, [p.input]);

  const pick = (c: SlashCommand) => {
    setMenuIndex(0);
    p.onCommand(c);
  };

  function onKey(e: KeyboardEvent<HTMLTextAreaElement>) {
    if (menuItems && !e.nativeEvent.isComposing) {
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        e.preventDefault();
        const n = menuItems.length || 1;
        setMenuIndex((i) => (i + (e.key === 'ArrowDown' ? 1 : n - 1)) % n);
        return;
      }
      if ((e.key === 'Enter' || e.key === 'Tab') && menuItems[menuIndex]) {
        e.preventDefault();
        pick(menuItems[menuIndex]);
        return;
      }
      if (e.key === 'Escape') {
        e.preventDefault();
        setMenuClosed(true);
        return;
      }
    }
    if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent.isComposing) {
      e.preventDefault();
      p.onSend();
    } else if (e.key === 'Escape' && p.running) {
      p.onStop();
    }
  }

  const effortLabel = { auto: t('自动'), low: t('低'), medium: t('中'), high: t('高') };
  const isWord = p.host === 'Word';
  const isExcel = p.host === 'Excel';
  const profile = settings.profiles.find((x) => x.id === settings.activeProfileId);
  const ruleOn = isWord ? settings.writing.enabled : isExcel ? settings.analysis.enabled : false;
  const modeLabel =
    (settings.mode === 'auto' ? t('自动执行') : t('每步确认')) +
    (isPpt && profile ? ` · ${profile.name}` : (isWord || isExcel) && ruleOn ? ` · ${isWord ? t('写作规范') : t('分析规范')}` : '');

  return (
    <div className={s.root}>
      <div className={s.chips}>
        {p.chips.map((c) => (
          <button key={c.id} className={s.chip} disabled={p.running} title={c.description} onClick={() => pick(c)}>
            {c.name}
          </button>
        ))}
        <CustomCommandButton host={p.host} draft={p.input} disabled={p.running} />
      </div>

      {menuItems && <SlashMenu items={menuItems} index={Math.min(menuIndex, Math.max(menuItems.length - 1, 0))} onHover={setMenuIndex} onPick={pick} />}

      <div className={s.card}>
        <div className={s.top}>
          <Menu
            checkedValues={{ mode: [settings.mode], profile: [settings.activeProfileId ?? ''], rule: [ruleOn ? 'on' : 'off'] }}
            onCheckedValueChange={(_, d) => {
              if (d.name === 'mode') updateSettings({ mode: d.checkedItems[0] as 'auto' | 'confirm' });
              if (d.name === 'profile') updateSettings({ activeProfileId: d.checkedItems[0] || null });
              if (d.name === 'rule') {
                const enabled = d.checkedItems[0] === 'on';
                updateSettings((st) => (isWord ? { ...st, writing: { ...st.writing, enabled } } : { ...st, analysis: { ...st.analysis, enabled } }));
              }
            }}
          >
            <MenuTrigger disableButtonEnhancement>
              <button className={s.mode} title={t('执行模式')}>
                {modeLabel}
                <ChevronDownRegular fontSize={11} />
              </button>
            </MenuTrigger>
            <MenuPopover>
              <MenuList>
                <MenuGroup>
                  <MenuGroupHeader>{t('执行模式')}</MenuGroupHeader>
                  <MenuItemRadio name="mode" value="auto" secondaryContent={t('可撤销的操作直接执行')}>{t('自动执行')}</MenuItemRadio>
                  <MenuItemRadio name="mode" value="confirm" secondaryContent={t('每次修改前先问我')}>{t('每步确认')}</MenuItemRadio>
                </MenuGroup>
                {(isWord || isExcel) && (
                  <>
                    <MenuDivider />
                    <MenuGroup>
                      <MenuGroupHeader>{isWord ? t('写作规范') : t('分析规范')}</MenuGroupHeader>
                      <MenuItemRadio name="rule" value="on">{t('使用')}</MenuItemRadio>
                      <MenuItemRadio name="rule" value="off">{t('不使用')}</MenuItemRadio>
                    </MenuGroup>
                  </>
                )}
                {isPpt && (
                  <>
                    <MenuDivider />
                    <MenuGroup>
                      <MenuGroupHeader>{t('演示规范')}</MenuGroupHeader>
                      <MenuItemRadio name="profile" value="">{t('无规范')}</MenuItemRadio>
                      {settings.profiles.map((x) => (
                        <MenuItemRadio key={x.id} name="profile" value={x.id}>{x.name}</MenuItemRadio>
                      ))}
                    </MenuGroup>
                  </>
                )}
              </MenuList>
            </MenuPopover>
          </Menu>
          <span className={`${s.ctx} ${s.ctxDoc}`} title={p.docName}>
            <DocumentRegular fontSize={14} />
            <span className={s.ctxText}>{p.docName}</span>
          </span>
          {p.attachments.map((a) => (
            <span key={a.id} className={`${s.ctx} ${s.ctxAttach}`} title={a.label}>
              {a.kind === 'screenshot' ? <CameraRegular fontSize={14} /> : <TextCursorIcon size={14} />}
              <span className={s.ctxText}>{a.label}</span>
              <button className={s.x} aria-label={t('移除')} onClick={() => p.onRemoveAttachment(a.id)}>
                <DismissRegular fontSize={12} />
              </button>
            </span>
          ))}
        </div>

        <textarea
          ref={p.inputRef}
          className={s.input}
          rows={2}
          value={p.input}
          placeholder={p.placeholder}
          onChange={(e) => {
            p.setInput(e.target.value);
            setMenuIndex(0);
            setMenuClosed(false);
          }}
          onKeyDown={onKey}
          aria-autocomplete="list"
          aria-expanded={!!menuItems}
          aria-label={t('输入消息')}
        />

        <div className={s.bar}>
          <Tooltip content={t('快捷指令')} relationship="label">
            <button
              className={`${ts.tool} ${ts.icon}`}
              onClick={() => {
                p.setInput('/');
                setMenuIndex(0);
                setMenuClosed(false);
                requestAnimationFrame(() => p.inputRef.current?.focus());
              }}
            >
              <SlashForward20Regular />
            </button>
          </Tooltip>
          <Tooltip content={t('引用当前选区')} relationship="label">
            <button className={`${ts.tool} ${ts.icon}`} disabled={p.attaching} onClick={p.onAddSelection}>
              <TextCursorIcon />
            </button>
          </Tooltip>
          {p.onAddScreenshot && (
            <Tooltip content={t('附上当前页截图')} relationship="label">
              <button className={`${ts.tool} ${ts.icon}`} disabled={p.attaching} onClick={p.onAddScreenshot}>
                <Camera20Regular />
              </button>
            </Tooltip>
          )}
          <ModelPicker onOpenSettings={p.onOpenSettings} disabled={p.running} />
          <Menu
            checkedValues={{ effort: [settings.effort] }}
            onCheckedValueChange={(_, d) => updateSettings({ effort: d.checkedItems[0] as typeof settings.effort })}
          >
            <MenuTrigger disableButtonEnhancement>
              <button className={ts.tool} title={t('推理强度')} disabled={p.running}>
                {effortLabel[settings.effort]}
              </button>
            </MenuTrigger>
            <MenuPopover>
              <MenuList>
                <MenuGroup>
                  <MenuGroupHeader>{t('推理强度')}</MenuGroupHeader>
                  <MenuItemRadio name="effort" value="auto">{t('自动')}</MenuItemRadio>
                  <MenuItemRadio name="effort" value="low">{t('低')}</MenuItemRadio>
                  <MenuItemRadio name="effort" value="medium">{t('中')}</MenuItemRadio>
                  <MenuItemRadio name="effort" value="high">{t('高')}</MenuItemRadio>
                </MenuGroup>
              </MenuList>
            </MenuPopover>
          </Menu>
          <span className={s.spacer} />
          {p.context && <ContextRing info={p.context} />}
          {p.running ? (
            <Tooltip content={t('停止')} relationship="label">
              <Button className={s.round} size="small" appearance="secondary" shape="circular" icon={<StopFilled />} onClick={p.onStop} />
            </Tooltip>
          ) : (
            <Tooltip content={t('发送')} relationship="label">
              <Button className={s.round} size="small" appearance="primary" shape="circular" icon={<ArrowUpFilled />} disabled={!p.input.trim()} onClick={p.onSend} />
            </Tooltip>
          )}
        </div>
      </div>

      <div className={s.status}>
        <span className={s.statusText}>
          {p.running && <Spinner size="extra-tiny" />}
          {p.status}
        </span>
        <span>{p.totalTokens > 0 ? t('本会话 ≈ {n} tokens', { n: kTokens(p.totalTokens) }) : ''}</span>
      </div>
    </div>
  );
}
