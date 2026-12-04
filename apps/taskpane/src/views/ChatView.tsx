// 对话页：消息流 + 步骤时间线 + 确认卡片 + 本轮变更 + 输入区（Composer）

import { useEffect, useMemo, useRef, useState } from 'react';
import { Button, makeStyles, MessageBar, MessageBarBody, tokens } from '@fluentui/react-components';
import { pubmedTools, runAgent, type ToolDef } from '@keynib/core';
import { fetchContextWindow, type ChatMessage, type Usage } from '@keynib/providers';
import { activeConnection, activeProfile, contextLimit, getSettings, hostHasProfile, updateProvider, useSettings } from '../state/settings';
import { currentDoc, newSessionId, saveSession, type Session } from '../state/sessions';
import { PptChangeset } from '../hosts/powerpoint/changeset';
import { WordRevisions } from '../hosts/word/revisions';
import { createWordTools, wordContext } from '../hosts/word/tools';
import { wordSystemPrompt } from '../hosts/word/prompt';
import { ExcelChangeset } from '../hosts/excel/changeset';
import { createExcelTools, excelContext } from '../hosts/excel/tools';
import { excelSystemPrompt } from '../hosts/excel/prompt';
import { createPptTools, pptContext } from '../hosts/powerpoint/tools';
import { pptSystemPrompt } from '../hosts/powerpoint/prompt';
import { ChangeCard, ConfirmCard, Reasoning, RevisionCard, StepList, type StepView } from '../components/Cards';
import { Markdown } from '../components/Markdown';
import { getLang, m, t } from '../i18n';
import { availableCommands, chipCommands, filterCommands, type SlashCommand } from '../state/commands';
import { currentHost } from '../probes/env';
import { Composer } from '../components/Composer';
import { MessageActions } from '../components/MessageActions';
import { captureSelection, captureSlide, insertIntoWord, type Attachment } from '../hosts/attach';

const useStyles = makeStyles({
  root: { display: 'flex', flexDirection: 'column', height: '100%', minHeight: 0 },
  scroll: { flex: 1, overflowY: 'auto', padding: '8px 12px', minHeight: 0 },
  user: {
    alignSelf: 'flex-end',
    backgroundColor: tokens.colorBrandBackground2,
    borderRadius: '10px 10px 2px 10px',
    padding: '6px 10px',
    margin: '8px 0 4px auto',
    maxWidth: '88%',
    width: 'fit-content',
    whiteSpace: 'pre-wrap',
    wordBreak: 'break-word',
  },
  userChips: { display: 'flex', justifyContent: 'flex-end', flexWrap: 'wrap', gap: '4px', marginTop: '2px' },
  userChip: { fontSize: '11px', color: tokens.colorNeutralForeground2, backgroundColor: tokens.colorNeutralBackground3, borderRadius: '4px', padding: '0 6px' },
  assistant: { margin: '4px 0', fontSize: '14px' },
  empty: { padding: '16px 4px', display: 'flex', flexDirection: 'column', gap: '8px' },
  hello: { fontSize: '13px', color: tokens.colorNeutralForeground3, lineHeight: '20px' },
});

interface Props {
  initialSession?: Session;
  onOpenSettings: () => void;
  onState?: (st: { session: Session | null; running: boolean }) => void; // 顶栏的导出 / 删除需要
}

export function ChatView({ initialSession, onOpenSettings, onState }: Props) {
  const s = useStyles();
  const settings = useSettings();
  const active = activeConnection(settings);
  const host = currentHost();
  const isPpt = host === 'PowerPoint';
  const isWord = host === 'Word';
  const isExcel = host === 'Excel';

  const [session, setSession] = useState<Session | null>(initialSession ?? null);
  const [messages, setMessages] = useState<ChatMessage[]>(initialSession?.messages ?? []);
  const [steps, setSteps] = useState<Record<string, StepView>>({});
  const [live, setLive] = useState<{ text: string; reasoning: string } | null>(null);
  const [running, setRunning] = useState(false);
  const [error, setError] = useState('');
  const [confirm, setConfirm] = useState<{ description: string; resolve: (ok: boolean) => void } | null>(null);
  const [changesets, setChangesets] = useState<Record<number, PptChangeset | WordRevisions | ExcelChangeset>>({});
  const [, force] = useState(0);
  const [input, setInput] = useState('');
  const [attachments, setAttachments] = useState<Attachment[]>([]);
  const [attaching, setAttaching] = useState(false);
  const [docName, setDocName] = useState('');
  const [lastCtx, setLastCtx] = useState<Session['lastContext']>(initialSession?.lastContext);
  // 编辑上一条：先只填回输入框；真正发送时才撤销上一轮（用户反悔时文档不受影响）
  const [pendingEdit, setPendingEdit] = useState(false);
  const inputRef = useRef<HTMLTextAreaElement>(null);
  const abortRef = useRef<AbortController | null>(null);
  // 下一轮要告诉模型的事件（如用户撤销了某一轮）
  const eventsRef = useRef<string[]>([]);
  const scrollRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    scrollRef.current?.scrollTo({ top: scrollRef.current.scrollHeight });
  }, [messages, live, steps, confirm]);

  useEffect(() => {
    currentDoc()
      .then((d) => setDocName(d.docId === 'unsaved' ? t('未保存的文档') : d.docName))
      .catch(() => setDocName(t('未保存的文档')));
  }, []);

  useEffect(() => {
    onState?.({ session, running });
  }, [session, running]);

  // 当前模型的上下文上限：没查过就向接口查一次，结果缓存在设置里（0 = 接口没有提供）
  useEffect(() => {
    if (!active || active.cfg.contextWindows?.[active.cfg.model] !== undefined) return;
    const { id, cfg, conn } = active;
    const ctrl = new AbortController();
    fetchContextWindow(conn, cfg.model, ctrl.signal).then((n) => {
      if (ctrl.signal.aborted || n === undefined) return; // 请求失败不缓存，下次打开再查
      updateProvider(id, { contextWindows: { ...(getSettings().providers[id]?.contextWindows ?? {}), [cfg.model]: n ?? 0 } });
    });
    return () => {
      ctrl.abort();
    };
  }, [active?.id, active?.cfg.model]);

  // 最近一个有变更的轮次（只允许撤销它）
  const lastChangeTurn = useMemo(() => {
    // 已撤销的轮次跳过，这样撤销后还能继续撤销更早的一轮
    const idx = Object.keys(changesets).map(Number).filter((k) => !changesets[k].isEmpty && !changesets[k].undone).sort((a, b) => b - a);
    return idx[0];
  }, [changesets, messages, running]);

  const toolLabels = useMemo(
    () => Object.fromEntries([...createPptTools(() => new PptChangeset()), ...createWordTools(), ...createExcelTools(() => new ExcelChangeset()), ...pubmedTools()].map((x) => [x.name, t(x.label)])),
    [settings.language],
  );

  // base：在其之后追加（重新生成 / 编辑重发时为截掉最后一轮的历史）；userMsg：重新生成时沿用原消息（含附件）
  async function send(text: string, opts: { base?: ChatMessage[]; userMsg?: ChatMessage; attach?: Attachment[] } = {}): Promise<unknown> {
    if (!text.trim() || running) return { error: running ? 'running' : 'empty' };
    if (!active) {
      onOpenSettings();
      return { error: 'no model' };
    }
    setError('');
    if (pendingEdit && !opts.base) {
      const base = await rewindLastTurn();
      setPendingEdit(false);
      if (!base) return { error: 'rewind' };
      opts = { ...opts, base };
    }
    setInput('');
    const att = opts.attach ?? [];
    if (att.length) setAttachments([]);
    const ctxText = att.filter((a) => a.text).map((a) => a.text).join('\n\n');
    const images = att.flatMap((a) => (a.image ? [a.image] : []));
    const userMsg: ChatMessage = opts.userMsg?.role === 'user'
      ? { ...opts.userMsg, ts: Date.now() }
      : {
          role: 'user',
          content: ctxText ? `${text.trim()}\n\n${m('【附加上下文】')}\n${ctxText}` : text.trim(),
          ...(images.length ? { images } : {}),
          ts: Date.now(),
          ...(att.length ? { ui: { text: text.trim(), chips: att.map((a) => a.label) } } : {}),
        };
    const history = [...(opts.base ?? messages), userMsg];
    const turnIndex = history.length - 1;
    setMessages(history);
    setRunning(true);
    const ctrl = new AbortController();
    abortRef.current = ctrl;

    const doc = await currentDoc().catch(() => ({ docId: 'unsaved', docName: t('未保存的文档') }));
    const sess: Session =
      session ?? {
        id: newSessionId(),
        docId: doc.docId,
        docName: doc.docName,
        host,
        title: text.trim().replace(/\s+/g, ' ').slice(0, 40),
        providerId: active.id,
        model: active.cfg.model,
        createdAt: Date.now(),
        updatedAt: Date.now(),
        messages: [],
        usage: { inputTokens: 0, outputTokens: 0 },
      };

    let cs: PptChangeset | WordRevisions | ExcelChangeset | null = null;
    let tools: ToolDef[] = [];
    let system = m('你是"妙笔 Keynib"，一个 Office 助手。当前宿主暂未开放编辑工具，请直接用文字回答。');
    if (isPpt) {
      const ppt = new PptChangeset();
      cs = ppt;
      tools = createPptTools(() => ppt, () => activeProfile(getSettings()));
      if (settings.pubmed) tools = [...tools, ...pubmedTools()];
      const ctx = await pptContext().catch(() => m('（无法读取文档概况）'));
      system = pptSystemPrompt(ctx, active.cfg.vision, eventsRef.current, activeProfile(settings), settings.pubmed);
      eventsRef.current = [];
    } else if (isExcel) {
      const xl = new ExcelChangeset();
      cs = xl;
      tools = createExcelTools(() => xl, () => getSettings().analysis);
      const ctx = await excelContext().catch(() => m('（无法读取工作簿概况）'));
      system = excelSystemPrompt(ctx, eventsRef.current, settings.analysis);
      eventsRef.current = [];
    } else if (isWord) {
      tools = createWordTools();
      if (settings.pubmed) tools = [...tools, ...pubmedTools({ refStyle: settings.writing.enabled ? settings.writing.refStyle : undefined })];
      const ctx = await wordContext().catch(() => m('（无法读取文档概况）'));
      system = wordSystemPrompt(ctx, eventsRef.current, settings.pubmed, settings.writing);
      eventsRef.current = [];
      const rev = new WordRevisions();
      try {
        await rev.begin(); // 打开修订模式；结束时在 finally 中恢复
        cs = rev;
      } catch (e: any) {
        setRunning(false);
        setError(`${t('无法开启修订模式：')}${e?.message ?? e}`);
        return { error: 'tracking' };
      }
    }
    if (cs) setChangesets((c) => ({ ...c, [turnIndex]: cs! }));

    let added: ChatMessage[] = [];
    const usage = { ...sess.usage };
    let lastContext = sess.lastContext;
    setLive({ text: '', reasoning: '' });
    let result: Awaited<ReturnType<typeof runAgent>>;
    try {
      result = await runAgent({
      conn: active.conn,
      model: active.cfg.model,
      effort: settings.effort === 'auto' ? undefined : settings.effort,
      system,
      history,
      tools,
      vision: active.cfg.vision,
      mode: settings.mode,
      maxSteps: settings.maxSteps,
      signal: ctrl.signal,
      hooks: {
        onText: (d) => setLive((l) => ({ text: (l?.text ?? '') + d, reasoning: l?.reasoning ?? '' })),
        onReasoning: (d) => setLive((l) => ({ text: l?.text ?? '', reasoning: (l?.reasoning ?? '') + d })),
        onAssistantMessage: (m) => {
          added = [...added, m];
          setMessages([...history, ...added]);
          setLive({ text: '', reasoning: '' });
        },
        onToolStart: (call, tool) =>
          setSteps((st) => ({ ...st, [call.id]: { id: call.id, label: tool ? t(tool.label) : call.name, status: 'running', args: call.arguments } })),
        onToolEnd: (call, msg, meta) => {
          added = [...added, msg];
          setMessages([...history, ...added]);
          setSteps((st) => ({
            ...st,
            [call.id]: {
              ...st[call.id],
              status: meta.denied ? 'denied' : msg.isError ? 'error' : 'ok',
              summary: meta.summary ?? (msg.isError ? msg.content : undefined),
              ms: meta.ms,
              result: msg.content,
            },
          }));
          force((n) => n + 1); // 变更卡片依赖 changeset 内部状态
        },
        confirm: (_call, _tool, _args, description) => new Promise<boolean>((resolve) => setConfirm({ description, resolve })),
        beforeWrite: async (tool, args) => {
          if (cs instanceof PptChangeset && tool.targets) await cs.beforeWrite(tool.targets(args));
        },
        onUsage: (u: Usage) => {
          usage.inputTokens += u.inputTokens ?? 0;
          usage.outputTokens += u.outputTokens ?? 0;
          // 上下文大小看最近一次请求（下一次请求会带上本次的输出），不是累计计费量
          if (u.inputTokens) {
            lastContext = { tokens: u.inputTokens + (u.outputTokens ?? 0), input: u.inputTokens, cacheRead: u.cacheReadTokens };
            setLastCtx(lastContext);
          }
        },
      },
    });
    } finally {
      // Word：无论成功、出错还是停止，都恢复用户原来的修订模式并统计本轮修订
      if (cs instanceof WordRevisions) await cs.end().catch(() => {});
    }
    setLive(null);
    setRunning(false);
    setConfirm(null);
    abortRef.current = null;
    if (result.stoppedBy === 'errors') setError(t('连续 3 步操作全部失败，已暂停。可以补充说明后让我继续。'));
    else if (result.error) setError(result.error);
    else if (result.stoppedBy === 'maxSteps') setError(t('已达到单轮最多 {n} 步，回复"继续"可接着做。', { n: settings.maxSteps }));

    const now = Date.now();
    const finalMessages = [...history, ...result.messages.map((x) => (x.role === 'assistant' && !x.ts ? { ...x, ts: now } : x))];
    setMessages(finalMessages);
    const saved = { ...sess, messages: finalMessages, usage, lastContext, updatedAt: now, model: active.cfg.model, providerId: active.id };
    setSession(saved);
    saveSession(saved).catch(() => {});
    return {
      stoppedBy: result.stoppedBy,
      error: result.error,
      changes: !cs || cs.isEmpty ? null : cs instanceof WordRevisions ? { revisions: cs.count } : cs.summary(),
      reply: result.messages.filter((m) => m.role === 'assistant').map((m) => m.content).join('\n').trim(),
      steps: result.messages.flatMap((m) => (m.role === 'tool' ? [`${m.isError ? '✗' : '✓'} ${m.name}: ${m.content.slice(0, 160)}`] : [])),
      usage: { input: usage.inputTokens - sess.usage.inputTokens, output: usage.outputTokens - sess.usage.outputTokens },
    };
  }

  // 开发测试通道：发消息、撤销最近一轮、读取状态（每次渲染更新，拿到最新闭包）
  // 注意：确认卡片不经通道，必须由用户在面板上点击
  useEffect(() => {
    if (!import.meta.env.DEV) return;
    import('../dev/bridge').then(({ devApi }) => {
      devApi.chat = (text: string) => send(text);
      devApi.undoLast = async () => {
        if (lastChangeTurn === undefined) return 'nothing to undo';
        await undoTurn(lastChangeTurn);
        return 'ok';
      };
      devApi.slashMenu = (q: string) => filterCommands(commands, q).map((c) => `/${c.name} (${c.autoSend ? 'auto' : 'fill'})`);
      devApi.acceptLast = async () => {
        if (lastChangeTurn === undefined) return 'nothing pending';
        await acceptTurn(lastChangeTurn);
        return 'ok';
      };
      devApi.chatState = () => ({ running, error, messages: messages.length, waitingForUserConfirm: confirm?.description ?? null });
    });
  });

  async function undoTurn(turnIndex: number, silent = false) {
    const cs = changesets[turnIndex];
    await cs.undo();
    if (silent) return;
    const req = messages[turnIndex];
    const what = req?.role === 'user' ? `“${req.content.replace(/\s+/g, ' ').slice(0, 30)}”` : '';
    eventsRef.current.push(
      cs instanceof WordRevisions
        ? m('用户拒绝了请求{what}那一轮的全部修订，相关段落已恢复原文。').replace('{what}', what)
        : m('用户撤销了请求{what}那一轮的全部修改，文档已恢复到该轮之前的状态。').replace('{what}', what),
    );
    setChangesets((c) => ({ ...c }));
  }

  async function acceptTurn(turnIndex: number) {
    const cs = changesets[turnIndex];
    if (cs instanceof WordRevisions) await cs.acceptTurn();
    setChangesets((c) => ({ ...c }));
  }

  // 重新生成 / 编辑重发：只允许最后一轮。先撤销该轮未撤销的修改（Word 为拒绝修订），避免修改被重复执行；
  // 再丢掉该轮及之后的变更记录（变更记录按轮次下标存放）
  const lastUserIdx = useMemo(() => messages.map((x) => x.role).lastIndexOf('user'), [messages]);
  async function rewindLastTurn(): Promise<ChatMessage[] | null> {
    const u = lastUserIdx;
    if (u < 0 || running) return null;
    const cs = changesets[u];
    try {
      if (cs && !cs.isEmpty && !cs.undone) await undoTurn(u, true);
    } catch (e: any) {
      setError(`${t('无法撤销上一轮的修改，已取消：')}${e?.message ?? e}`);
      return null;
    }
    setChangesets((c) => Object.fromEntries(Object.entries(c).filter(([k]) => Number(k) < u)));
    const base = messages.slice(0, u);
    setMessages(base);
    return base;
  }

  async function regenerate() {
    const msg = messages[lastUserIdx];
    if (msg?.role !== 'user') return;
    const base = await rewindLastTurn();
    if (base) send(msg.ui?.text ?? msg.content, { base, userMsg: msg, attach: [] });
  }

  function editLast() {
    const msg = messages[lastUserIdx];
    if (msg?.role !== 'user') return;
    setPendingEdit(true);
    setInput(msg.ui?.text ?? msg.content);
    requestAnimationFrame(() => inputRef.current?.focus());
  }

  // 清空输入框即取消编辑
  useEffect(() => {
    if (!input.trim()) setPendingEdit(false);
  }, [input]);

  async function attach(kind: 'selection' | 'screenshot') {
    setAttaching(true);
    try {
      const a = kind === 'selection' ? await captureSelection(host) : await captureSlide();
      setAttachments((list) => [...list.filter((x) => !(x.kind === a.kind && kind === 'screenshot')), a]);
    } catch (e: any) {
      setError(`${t('读取失败：')}${e?.message ?? e}`);
    } finally {
      setAttaching(false);
      inputRef.current?.focus();
    }
  }

  function stop() {
    abortRef.current?.abort();
    if (confirm) {
      confirm.resolve(false);
      setConfirm(null);
    }
  }

  // "/" 快捷指令
  const commands = useMemo(
    () =>
      availableCommands(settings.customCommands, {
        host,
        hasProfile: hostHasProfile(settings, host),
        pubmed: settings.pubmed,
        lang: getLang(),
        prefs: settings.commandPrefs,
      }),
    [settings.customCommands, settings.activeProfileId, settings.writing, settings.analysis, settings.commandPrefs, settings.pubmed, settings.language, host],
  );
  const chips = useMemo(() => chipCommands(commands, host), [commands, host]);

  function pickCommand(c: SlashCommand) {
    if (c.autoSend) {
      send(c.prompt, { attach: attachments });
      setAttachments([]);
      return;
    }
    setInput(c.prompt);
    requestAnimationFrame(() => {
      const el = inputRef.current;
      if (!el) return;
      el.focus();
      el.setSelectionRange(c.prompt.length, c.prompt.length);
    });
  }

  // 由 tool 消息还原步骤（加载历史会话时没有实时状态）
  const resultById = useMemo(() => {
    const m: Record<string, ChatMessage & { role: 'tool' }> = {};
    for (const msg of messages) if (msg.role === 'tool') m[msg.toolCallId] = msg;
    return m;
  }, [messages]);

  // 一轮的回答文字（复制 / 插入用）
  const turnText = (u: number) => {
    const out: string[] = [];
    for (let j = u + 1; j < messages.length && messages[j].role !== 'user'; j++) {
      const x = messages[j];
      if (x.role === 'assistant' && x.content.trim()) out.push(x.content.trim());
    }
    return out.join('\n\n');
  };

  const rendered = [];
  for (let i = 0; i < messages.length; i++) {
    const m = messages[i];
    if (m.role === 'user') {
      const isLast = i === lastUserIdx;
      rendered.push(
        <div key={i}>
          <div className={s.user}>{m.ui?.text ?? m.content}</div>
          {m.ui?.chips.length ? (
            <div className={s.userChips}>
              {m.ui.chips.map((c, k) => (
                <span key={k} className={s.userChip}>{c}</span>
              ))}
            </div>
          ) : null}
          <MessageActions ts={m.ts} text={m.ui?.text ?? m.content} align="right" onEdit={isLast && !running ? editLast : undefined} />
        </div>,
      );
    } else if (m.role === 'assistant') {
      const stepViews: StepView[] = (m.toolCalls ?? []).map((c) => {
        const r = resultById[c.id];
        return (
          steps[c.id] ?? {
            id: c.id,
            label: toolLabels[c.name] ?? c.name,
            status: r ? (r.isError ? (/拒绝/.test(r.content) ? 'denied' : 'error') : 'ok') : 'error',
            args: c.arguments,
            result: r?.content,
          }
        );
      });
      rendered.push(
        <div key={i} className={s.assistant}>
          {m.reasoning && <Reasoning text={m.reasoning} />}
          {m.content && <Markdown text={m.content} />}
          <StepList steps={stepViews} />
        </div>,
      );
    }
    // 一轮结束（下一条是 user 或到末尾且未运行）时显示变更卡片与操作行
    const isTurnEnd = messages[i + 1]?.role === 'user' || (i === messages.length - 1 && !running);
    if (isTurnEnd) {
      let start = i;
      while (start > 0 && messages[start].role !== 'user') start--;
      const cs = changesets[start];
      if (cs instanceof WordRevisions && !cs.isEmpty) {
        rendered.push(
          <RevisionCard
            key={`cs${start}`}
            count={cs.count}
            state={cs.state}
            canSettle={start === lastChangeTurn && !running}
            onAccept={() => acceptTurn(start)}
            onReject={() => undoTurn(start)}
          />,
        );
      } else if (cs instanceof ExcelChangeset && !cs.isEmpty) {
        const sum = cs.summary();
        rendered.push(
          <ChangeCard
            key={`cs${start}`}
            label={[
              sum.createdSheets.length ? t('新建 {list}', { list: sum.createdSheets.map((n) => `「${n}」`).join('') }) : '',
              sum.overwritten.length ? t('修改原表 {list}', { list: sum.overwritten.join(', ') }) : '',
            ].filter(Boolean).join(' · ')}
            undone={cs.undone}
            canUndo={start === lastChangeTurn && !running}
            onUndo={() => undoTurn(start)}
          />,
        );
      } else if (cs instanceof PptChangeset && !cs.isEmpty) {
        rendered.push(
          <ChangeCard
            key={`cs${start}`}
            {...cs.summary()}
            undone={cs.undone}
            canUndo={start === lastChangeTurn && !running}
            onUndo={() => undoTurn(start)}
          />,
        );
      }
      if (messages[start]?.role === 'user' && i > start) {
        const text = turnText(start);
        const ts = [...messages.slice(start + 1, i + 1)].reverse().find((x): x is ChatMessage & { role: 'assistant' } => x.role === 'assistant' && !!x.ts)?.ts;
        rendered.push(
          <MessageActions
            key={`act${start}`}
            ts={ts}
            text={text}
            onInsert={
              isWord && text && !running
                ? async () => t('已插入 {n} 段（修订痕迹）', { n: await insertIntoWord(text) })
                : undefined
            }
            onRegenerate={start === lastUserIdx && !running ? regenerate : undefined}
          />,
        );
      }
    }
  }

  const totalTokens = (session?.usage.inputTokens ?? 0) + (session?.usage.outputTokens ?? 0);

  // 上下文圆环：最近一次请求的大小 / 当前模型上限
  const limit = active ? contextLimit(active.cfg) : {};
  const contextInfo = lastCtx ? { ...lastCtx, limit: limit.limit, limitSource: limit.source } : undefined;

  // 状态行
  const runningStep = Object.values(steps).find((x) => x.status === 'running');
  const status = !running
    ? pendingEdit
      ? t('正在编辑上一条：发送后会先撤销上一轮的修改再重新执行；清空输入框可取消')
      : active
      ? t('就绪')
      : t('未配置模型')
    : confirm
      ? t('等待你确认')
      : runningStep
        ? t('正在执行：{step}', { step: runningStep.label })
        : live?.text
          ? t('正在回答…')
          : t('正在思考…');

  return (
    <div className={s.root}>
      <div className={s.scroll} ref={scrollRef}>
        {!isPpt && !isWord && !isExcel && host !== 'Unknown' && (
          <MessageBar intent="info">
            <MessageBarBody>{t('{host} 的编辑工具将在后续版本开放，目前只能对话。', { host })}</MessageBarBody>
          </MessageBar>
        )}
        {messages.length === 0 && (
          <div className={s.empty}>
            {!active ? (
              <MessageBar intent="warning">
                <MessageBarBody>
                  {t('还没有配置模型。')}
                  <Button size="small" appearance="transparent" onClick={onOpenSettings}>
                    {t('去设置')}
                  </Button>
                </MessageBarBody>
              </MessageBar>
            ) : (
              <div className={s.hello}>
                {isPpt
                  ? t('可以让妙笔生成、修改和检查幻灯片。点下方快捷按钮，或输入 / 查看全部指令。')
                  : isWord
                    ? t('可以让妙笔润色、检查和修改文档，所有修改都以修订痕迹呈现。点下方快捷按钮，或输入 / 查看全部指令。')
                    : isExcel
                      ? t('可以让妙笔做描述统计、分组比较和画图，结果放在新工作表。点下方快捷按钮，或输入 / 查看全部指令。')
                      : t('输入问题开始对话。')}
              </div>
            )}
          </div>
        )}
        {rendered}
        {live && (live.text || live.reasoning) && (
          <div className={s.assistant}>
            <Reasoning text={live.reasoning} live={!live.text} />
            {live.text && <Markdown text={live.text} />}
          </div>
        )}
        {confirm && (
          <ConfirmCard
            description={confirm.description}
            onAnswer={(ok) => {
              confirm.resolve(ok);
              setConfirm(null);
            }}
          />
        )}
        {error && (
          <MessageBar intent="error">
            <MessageBarBody>{error}</MessageBarBody>
          </MessageBar>
        )}
      </div>

      <Composer
        host={host}
        input={input}
        setInput={setInput}
        inputRef={inputRef}
        placeholder={
          isPpt
            ? t('告诉妙笔要对幻灯片做什么… 输入 / 调出快捷指令')
            : isWord
              ? t('告诉妙笔要怎么改这篇文档… 输入 / 调出快捷指令')
              : isExcel
                ? t('告诉妙笔要分析什么、画什么图… 输入 / 调出快捷指令')
                : t('输入问题… 输入 / 调出快捷指令')
        }
        commands={commands}
        chips={chips}
        onCommand={pickCommand}
        docName={docName}
        attachments={attachments}
        onAddSelection={() => attach('selection')}
        onAddScreenshot={isPpt && active?.cfg.vision ? () => attach('screenshot') : undefined}
        onRemoveAttachment={(id) => setAttachments((l) => l.filter((x) => x.id !== id))}
        attaching={attaching}
        running={running}
        status={status}
        totalTokens={totalTokens}
        context={contextInfo}
        onSend={() => send(input, { attach: attachments })}
        onStop={stop}
        onOpenSettings={onOpenSettings}
      />
    </div>
  );
}
