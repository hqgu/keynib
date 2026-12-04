// 应用外壳：顶栏（参考 LLM-for-Zotero：新对话 · 历史 · 对话类型 … 导出 · 设置 · 删除）+ 页面切换
// 模型切换已移到输入区

import { useEffect, useState } from 'react';
import { Button, makeStyles, Popover, PopoverSurface, PopoverTrigger, Textarea, tokens, Tooltip } from '@fluentui/react-components';
import { AddRegular, ArrowDownloadRegular, ArrowLeftRegular, DeleteRegular, HistoryRegular, SettingsRegular } from '@fluentui/react-icons';
import { t } from './i18n';
import { activeConnection, useSettings } from './state/settings';
import { deleteSession, sessionToMarkdown, type Session } from './state/sessions';
import { currentHost } from './probes/env';
import { copyText } from './components/copy';
import { ChatView } from './views/ChatView';
import { SettingsView } from './views/SettingsView';
import { HistoryView } from './views/HistoryView';
import { Diagnostics } from './views/Diagnostics';

const useStyles = makeStyles({
  root: {
    display: 'flex',
    flexDirection: 'column',
    height: '100vh',
    fontFamily: `${tokens.fontFamilyBase}, "PingFang SC", "Microsoft YaHei", sans-serif`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  header: {
    display: 'flex',
    alignItems: 'center',
    gap: '4px',
    padding: '6px 8px',
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
    flexShrink: 0,
  },
  pill: {
    minWidth: 0,
    borderRadius: '999px',
    padding: '2px 12px',
    fontSize: '13px',
    fontWeight: 600,
    background: tokens.colorNeutralBackground1,
    boxShadow: tokens.shadow4,
    color: tokens.colorNeutralForeground1,
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap',
    marginLeft: '4px',
  },
  title: { fontSize: '13px', fontWeight: 600, marginLeft: '4px', flex: 1 },
  spacer: { flex: 1 },
  confirm: { display: 'flex', flexDirection: 'column', gap: '8px', maxWidth: '220px', fontSize: '13px' },
  confirmBtns: { display: 'flex', gap: '6px', justifyContent: 'flex-end' },
  manual: { display: 'flex', flexDirection: 'column', gap: '6px', width: '260px', fontSize: '12px' },
  body: { flex: 1, minHeight: 0 },
});

type View = 'chat' | 'history' | 'settings' | 'diagnostics';

export function App() {
  const s = useStyles();
  const settings = useSettings();
  const active = activeConnection(settings);
  const [view, setView] = useState<View>(active ? 'chat' : 'settings');
  const [chatKey, setChatKey] = useState(0); // 变化即重开对话
  const [openSession, setOpenSession] = useState<Session | undefined>();
  const [chat, setChat] = useState<{ session: Session | null; running: boolean }>({ session: null, running: false });
  const [deleteOpen, setDeleteOpen] = useState(false);
  const [exportNote, setExportNote] = useState<{ open: boolean; text: string; ok: boolean }>({ open: false, text: '', ok: false });
  const host = currentHost();
  const chatLabel = host === 'PowerPoint' ? t('幻灯片对话') : host === 'Word' ? t('文档对话') : host === 'Excel' ? t('表格对话') : t('对话');

  // 开发测试通道：新对话
  useEffect(() => {
    if (!import.meta.env.DEV) return;
    import('./dev/bridge').then(({ devApi }) => {
      devApi.view = (v: View) => {
        setView(v);
        return v;
      };
      devApi.newChat = () => {
        setOpenSession(undefined);
        setChatKey((k) => k + 1);
        setView('chat');
        return 'ok';
      };
    });
  }, []);

  const newChat = () => {
    setOpenSession(undefined);
    setChatKey((k) => k + 1);
    setView('chat');
  };
  const hasChat = !!chat.session && chat.session.messages.length > 0;

  async function exportChat() {
    if (!chat.session) return;
    const md = sessionToMarkdown(chat.session);
    const ok = await copyText(md);
    setExportNote({ open: true, text: ok ? '' : md, ok });
    if (ok) setTimeout(() => setExportNote((n) => ({ ...n, open: false })), 2000);
  }

  async function deleteChat() {
    setDeleteOpen(false);
    if (chat.session) await deleteSession(chat.session.id).catch(() => {});
    newChat();
  }

  const viewTitle = view === 'history' ? t('历史') : view === 'settings' ? t('设置') : view === 'diagnostics' ? t('诊断') : '';

  return (
    <div className={s.root}>
      <div className={s.header}>
        {view === 'chat' ? (
          <>
            <Tooltip content={t('新对话')} relationship="label">
              <Button appearance="subtle" size="small" icon={<AddRegular />} onClick={newChat} />
            </Tooltip>
            <Tooltip content={t('历史')} relationship="label">
              <Button appearance="subtle" size="small" icon={<HistoryRegular />} onClick={() => setView('history')} />
            </Tooltip>
            <span className={s.pill} title={chat.session?.title ?? chatLabel}>{chatLabel}</span>
            <span className={s.spacer} />
            <Popover open={exportNote.open} onOpenChange={(_, d) => setExportNote((n) => ({ ...n, open: d.open }))} positioning="below-end">
              <PopoverTrigger disableButtonEnhancement>
                <Tooltip content={t('导出对话（复制为 Markdown）')} relationship="label">
                  <Button appearance="subtle" size="small" icon={<ArrowDownloadRegular />} disabled={!hasChat} onClick={exportChat} />
                </Tooltip>
              </PopoverTrigger>
              <PopoverSurface>
                {exportNote.ok ? (
                  <span style={{ fontSize: '12px' }}>{t('已复制为 Markdown')}</span>
                ) : (
                  <div className={s.manual}>
                    {t('无法自动复制，请全选后手动复制（⌘C / Ctrl+C）：')}
                    <Textarea value={exportNote.text} readOnly textarea={{ rows: 8, onFocus: (e) => e.currentTarget.select() }} />
                  </div>
                )}
              </PopoverSurface>
            </Popover>
            <Tooltip content={t('设置')} relationship="label">
              <Button appearance="subtle" size="small" icon={<SettingsRegular />} onClick={() => setView('settings')} />
            </Tooltip>
            <Popover open={deleteOpen} onOpenChange={(_, d) => setDeleteOpen(d.open)} positioning="below-end" trapFocus>
              <PopoverTrigger disableButtonEnhancement>
                <Tooltip content={t('删除当前对话')} relationship="label">
                  <Button appearance="subtle" size="small" icon={<DeleteRegular />} disabled={!hasChat || chat.running} />
                </Tooltip>
              </PopoverTrigger>
              <PopoverSurface>
                <div className={s.confirm}>
                  {t('删除这段对话记录？文档中已做的修改不受影响。')}
                  <div className={s.confirmBtns}>
                    <Button size="small" onClick={() => setDeleteOpen(false)}>{t('取消')}</Button>
                    <Button size="small" appearance="primary" style={{ color: tokens.colorPaletteRedForeground1, background: tokens.colorNeutralBackground1 }} onClick={deleteChat}>
                      {t('确认删除')}
                    </Button>
                  </div>
                </div>
              </PopoverSurface>
            </Popover>
          </>
        ) : (
          <>
            <Button appearance="subtle" size="small" icon={<ArrowLeftRegular />} onClick={() => setView(view === 'diagnostics' ? 'settings' : 'chat')} aria-label={t('返回')} />
            <span className={s.title}>{viewTitle}</span>
          </>
        )}
      </div>
      <div className={s.body}>
        {/* 对话页常驻，切走时隐藏而不卸载，避免中断正在运行的任务 */}
        <div style={{ display: view === 'chat' ? 'block' : 'none', height: '100%' }}>
          <ChatView key={chatKey} initialSession={openSession} onOpenSettings={() => setView('settings')} onState={setChat} />
        </div>
        {view === 'history' && (
          <HistoryView
            onOpen={(x) => {
              setOpenSession(x);
              setChatKey((k) => k + 1);
              setView('chat');
            }}
          />
        )}
        {view === 'settings' && <SettingsView welcome={!active} onOpenDiagnostics={() => setView('diagnostics')} />}
        {view === 'diagnostics' && (
          <div style={{ height: '100%', overflowY: 'auto' }}>
            <Diagnostics />
          </div>
        )}
      </div>
    </div>
  );
}
