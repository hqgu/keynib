// 设置页：厂商列表 → 详情（Key、Base URL、拉取模型、测试连接）；配置码；隐私与安全

import { useState, type ReactNode } from 'react';
import {
  Badge,
  Button,
  Field,
  Input,
  Link,
  makeStyles,
  MessageBar,
  MessageBarBody,
  Radio,
  RadioGroup,
  Select,
  Spinner,
  Switch,
  Tab,
  TabList,
  Text,
  Textarea,
  tokens,
} from '@fluentui/react-components';
import { AddRegular, ArrowLeftRegular, ChevronRightRegular, EyeOffRegular, EyeRegular } from '@fluentui/react-icons';
import { PROVIDER_PRESETS, friendlyError, guessContextWindow, guessVision, listModels, testConnection, type TestStep } from '@keynib/providers';
import {
  clearAllKeys,
  configCodeNeedsPassphrase,
  connectionOf,
  CUSTOM_ID,
  emptyConfig,
  exportConfigCode,
  importConfigCode,
  providerMeta,
  updateProvider,
  updateSettings,
  useSettings,
} from '../state/settings';
import { clearSessions } from '../state/sessions';
import { ProfileSection } from './ProfileSection';
import { copyText } from '../components/copy';
import { m, t, type LangSetting } from '../i18n';
import { CommandSection } from './CommandSection';
import { AnalysisSection, WritingSection } from './RuleSections';
import { ProviderLogo } from '../components/ProviderLogo';
import { currentHost } from '../probes/env';
import { Group, Row, useSettingStyles } from './settingsUi';

const useStyles = makeStyles({
  shell: { display: 'flex', flexDirection: 'column', height: '100%', minHeight: 0 },
  tabs: { padding: '2px 6px 0', borderBottom: `1px solid ${tokens.colorNeutralStroke2}`, flexShrink: 0 },
  root: { padding: '12px', display: 'flex', flexDirection: 'column', gap: '16px', overflowY: 'auto', flex: 1, minHeight: 0, boxSizing: 'border-box' },
  itemActive: { border: `1px solid ${tokens.colorBrandStroke2}`, backgroundColor: tokens.colorBrandBackground2 },
  itemName: { fontSize: '13px', fontWeight: 600 },
  chev: { color: tokens.colorNeutralForeground3, flexShrink: 0 },
  rowBetween: { display: 'flex', alignItems: 'center', justifyContent: 'space-between' },
  grid: { display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(92px, 1fr))', gap: '8px' },
  tile: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    gap: '4px',
    padding: '12px 4px 10px',
    borderRadius: '10px',
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
    cursor: 'pointer',
    color: tokens.colorNeutralForeground1,
    ':hover': { backgroundColor: tokens.colorNeutralBackground1Hover, border: `1px solid ${tokens.colorNeutralStroke1Hover}` },
  },
  tileName: { fontSize: '12px', fontWeight: 600, textAlign: 'center' },
  tileSub: { fontSize: '10px', color: tokens.colorNeutralForeground3, textAlign: 'center' },
  add: { alignSelf: 'flex-start' },
  about: { display: 'flex', flexDirection: 'column', alignItems: 'center', gap: '2px', fontSize: '11px', color: tokens.colorNeutralForeground4, textAlign: 'center', padding: '4px 0 8px' },
  danger: { color: tokens.colorPaletteRedForeground1 },
  section: { display: 'flex', flexDirection: 'column', gap: '8px' },
  h: { fontSize: '13px', fontWeight: 600, color: tokens.colorNeutralForeground2 },
  item: {
    display: 'flex',
    alignItems: 'center',
    gap: '8px',
    padding: '10px 12px',
    borderRadius: '10px',
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
    cursor: 'pointer',
    textAlign: 'left',
    color: tokens.colorNeutralForeground1,
    ':hover': { backgroundColor: tokens.colorNeutralBackground1Hover },
  },
  grow: { flex: 1, minWidth: 0 },
  sub: { fontSize: '11px', color: tokens.colorNeutralForeground3 },
  row: { display: 'flex', gap: '6px', alignItems: 'center', flexWrap: 'wrap' },
  step: { fontSize: '12px', display: 'flex', gap: '6px' },
  ok: { color: tokens.colorPaletteGreenForeground1 },
  err: { color: tokens.colorPaletteRedForeground1 },
  code: { fontFamily: tokens.fontFamilyMonospace, fontSize: '11px' },
});

declare const __BUILD_ID__: string;

const ALL_IDS = [...PROVIDER_PRESETS.map((p) => p.id), CUSTOM_ID];

type Tab = 'models' | 'commands' | 'general';

export function SettingsView({ onOpenDiagnostics, welcome }: { onOpenDiagnostics: () => void; welcome?: boolean }) {
  const s = useStyles();
  const settings = useSettings();
  const [detail, setDetail] = useState<string | null>(null);
  const [tab, setTab] = useState<Tab>('models');
  const [adding, setAdding] = useState(false);
  const host = currentHost();

  if (detail)
    return (
      <ProviderDetail
        id={detail}
        onBack={() => {
          setDetail(null);
          setAdding(false);
        }}
      />
    );

  const configured = ALL_IDS.filter((id) => settings.providers[id]?.apiKey);
  const available = ALL_IDS.filter((id) => !configured.includes(id));
  const showGrid = adding || configured.length === 0;

  return (
    <div className={s.shell}>
      <TabList className={s.tabs} size="small" selectedValue={tab} onTabSelect={(_, d) => setTab(d.value as Tab)}>
        <Tab value="models">{t('模型')}</Tab>
        <Tab value="commands">{t('指令与规范')}</Tab>
        <Tab value="general">{t('通用')}</Tab>
      </TabList>

      <div className={s.root}>
        {tab === 'models' && (
          <>
            {welcome && (
              <MessageBar intent="info">
                <MessageBarBody>
                  {t('欢迎使用妙笔！先选一家模型厂商并填入你自己的 API Key。已在其他 Office 程序里配置过？用"通用"页的"配置码"一键导入。')}
                </MessageBarBody>
              </MessageBar>
            )}

            {configured.length > 0 && (
              <div className={s.section}>
                <span className={s.h}>{t('已配置的服务')}</span>
                {configured.map((id) => {
                  const meta = providerMeta(id);
                  const cfg = settings.providers[id]!;
                  const isActive = settings.activeProviderId === id && !!cfg.model;
                  return (
                    <button key={id} className={`${s.item} ${isActive ? s.itemActive : ''}`} onClick={() => setDetail(id)}>
                      <ProviderLogo id={id} size={32} />
                      <span className={s.grow}>
                        <div className={s.itemName}>{id === CUSTOM_ID && cfg.name ? cfg.name : meta.name}</div>
                        <div className={s.sub}>{cfg.model || t('尚未选择模型')}</div>
                      </span>
                      {isActive && <Badge color="brand" shape="rounded">{t('使用中')}</Badge>}
                      <ChevronRightRegular className={s.chev} />
                    </button>
                  );
                })}
              </div>
            )}

            {showGrid ? (
              <div className={s.section}>
                <div className={s.rowBetween}>
                  <span className={s.h}>{configured.length ? t('添加服务') : t('选择一家服务开始')}</span>
                  {configured.length > 0 && (
                    <Button size="small" appearance="transparent" onClick={() => setAdding(false)}>
                      {t('收起')}
                    </Button>
                  )}
                </div>
                <div className={s.grid}>
                  {available.map((id) => {
                    const meta = providerMeta(id);
                    return (
                      <button key={id} className={s.tile} onClick={() => setDetail(id)} title={meta.vendor}>
                        <ProviderLogo id={id} size={36} />
                        <span className={s.tileName}>{meta.name}</span>
                        <span className={s.tileSub}>{t(meta.vendor)}</span>
                      </button>
                    );
                  })}
                </div>
              </div>
            ) : (
              available.length > 0 && (
                <Button className={s.add} appearance="secondary" icon={<AddRegular />} onClick={() => setAdding(true)}>
                  {t('添加服务')}
                </Button>
              )
            )}
          </>
        )}

        {tab === 'commands' && (
          <>
            {host === 'PowerPoint' && <ProfileSection />}
            {host === 'Word' && <WritingSection />}
            {host === 'Excel' && <AnalysisSection />}
            <CommandSection />
          </>
        )}

        {tab === 'general' && <GeneralTab onOpenDiagnostics={onOpenDiagnostics} />}
      </div>
    </div>
  );
}

function ProviderDetail({ id, onBack }: { id: string; onBack: () => void }) {
  const s = useStyles();
  const settings = useSettings();
  const meta = providerMeta(id);
  const preset = PROVIDER_PRESETS.find((p) => p.id === id);
  const cfg = settings.providers[id] ?? emptyConfig(id);
  const [showKey, setShowKey] = useState(false);
  const [loading, setLoading] = useState(false);
  const [modelErr, setModelErr] = useState('');
  const [testing, setTesting] = useState(false);
  const [steps, setSteps] = useState<TestStep[] | null>(null);
  const conn = connectionOf(id, cfg);

  async function fetchModels() {
    setLoading(true);
    setModelErr('');
    try {
      const models = await listModels(conn);
      const model = cfg.model || models[0] || '';
      updateProvider(id, { models, model, vision: model ? guessVision(model) : cfg.vision });
    } catch (e) {
      setModelErr(friendlyError(e));
    }
    setLoading(false);
  }

  async function test() {
    setTesting(true);
    setSteps(null);
    setSteps(await testConnection(conn, cfg.model));
    setTesting(false);
  }

  return (
    <div className={s.root}>
      <div className={s.row}>
        <Button appearance="subtle" icon={<ArrowLeftRegular />} onClick={onBack} aria-label={t('返回')} />
        <ProviderLogo id={id} size={28} />
        <Text weight="semibold" size={400}>{id === CUSTOM_ID && cfg.name ? cfg.name : meta.name}</Text>
        <Text size={200} className={s.sub}>{t(meta.vendor)}</Text>
      </div>

      {id === CUSTOM_ID && (
        <Field label={t('名称')}>
          <Input value={cfg.name ?? ''} placeholder={t('如：本地 Ollama / 公司网关')} onChange={(_, d) => updateProvider(id, { name: d.value })} />
        </Field>
      )}

      <Field
        label="API Key"
        hint={meta.keyUrl ? <Link href={meta.keyUrl} target="_blank">{t('去 {vendor} 获取 Key ↗', { vendor: meta.vendor })}</Link> : t('本地模型可随便填，如 ollama')}
      >
        <Input
          type={showKey ? 'text' : 'password'}
          value={cfg.apiKey}
          onChange={(_, d) => updateProvider(id, { apiKey: d.value })}
          contentAfter={
            <Button size="small" appearance="transparent" icon={showKey ? <EyeOffRegular /> : <EyeRegular />} onClick={() => setShowKey(!showKey)} aria-label={t('显示 Key')} />
          }
        />
      </Field>

      <Field label={t('接口地址（Base URL）')} hint={preset?.notes ? t(preset.notes) : undefined}>
        {preset && preset.baseUrls.length > 1 && (
          <Select
            value={preset.baseUrls.some((b) => b.url === cfg.baseUrl) ? cfg.baseUrl : ''}
            onChange={(_, d) => {
              const opt = preset.baseUrls.find((b) => b.url === d.value);
              if (opt) updateProvider(id, { baseUrl: opt.url, protocol: opt.protocol, models: [] });
            }}
          >
            {preset.baseUrls.map((b) => (
              <option key={b.url} value={b.url}>{b.label}：{b.url}</option>
            ))}
            <option value="">{t('自定义')}</option>
          </Select>
        )}
        <Input value={cfg.baseUrl} onChange={(_, d) => updateProvider(id, { baseUrl: d.value.trim() })} />
      </Field>

      {id === CUSTOM_ID && (
        <Field label={t('接口格式')}>
          <Select value={cfg.protocol ?? 'openai'} onChange={(_, d) => updateProvider(id, { protocol: d.value as 'openai' | 'anthropic' })}>
            <option value="openai">{t('OpenAI 兼容（/chat/completions）')}</option>
            <option value="anthropic">{t('Anthropic 兼容（/messages）')}</option>
          </Select>
        </Field>
      )}

      <Field label={t('模型')} validationMessage={modelErr || undefined}>
        <div className={s.row}>
          {cfg.models.length > 0 && (
            <Select
              value={cfg.models.includes(cfg.model) ? cfg.model : ''}
              onChange={(_, d) => d.value && updateProvider(id, { model: d.value, vision: guessVision(d.value) })}
              style={{ flex: 1, minWidth: 0 }}
            >
              <option value="">{t('（手动填写）')}</option>
              {cfg.models.map((m) => (
                <option key={m} value={m}>{m}</option>
              ))}
            </Select>
          )}
          <Button size="small" disabled={!cfg.apiKey || loading} onClick={fetchModels} icon={loading ? <Spinner size="extra-tiny" /> : undefined}>
            {t('拉取模型')}
          </Button>
        </div>
        <Input value={cfg.model} placeholder={t('模型名，如 deepseek-chat')} onChange={(_, d) => updateProvider(id, { model: d.value.trim() })} />
      </Field>

      <Switch
        checked={cfg.vision}
        onChange={(_, d) => updateProvider(id, { vision: d.checked })}
        label={t('模型支持看图（开启后可截图检查排版）')}
      />

      {cfg.model && (
        <Field
          label={t('上下文上限（tokens）')}
          hint={(() => {
            const auto = cfg.contextWindows?.[cfg.model] || guessContextWindow(cfg.model);
            return auto ? t('留空则用自动获取的 {n}', { n: auto.toLocaleString() }) : t('接口未提供，留空则只显示用量、不显示百分比');
          })()}
        >
          <Input
            type="number"
            min={1000}
            value={String(cfg.userContextWindows?.[cfg.model] ?? '')}
            placeholder={String(cfg.contextWindows?.[cfg.model] || guessContextWindow(cfg.model) || '')}
            onChange={(_, d) => {
              const n = Math.round(Number(d.value));
              const next = { ...(cfg.userContextWindows ?? {}) };
              if (n > 0) next[cfg.model] = n;
              else delete next[cfg.model];
              updateProvider(id, { userContextWindows: next });
            }}
          />
        </Field>
      )}

      <div className={s.row}>
        <Button disabled={!cfg.apiKey || !cfg.model || testing} onClick={test} icon={testing ? <Spinner size="extra-tiny" /> : undefined}>
          {t('测试连接')}
        </Button>
        <Button
          appearance="primary"
          disabled={!cfg.apiKey || !cfg.model}
          onClick={() => {
            updateSettings({ activeProviderId: id });
            onBack();
          }}
        >
          {settings.activeProviderId === id ? t('使用中') : t('设为当前使用')}
        </Button>
      </div>

      {steps && (
        <div className={s.section}>
          {steps.map((st) => (
            <div key={st.name} className={s.step}>
              <span className={st.ok ? s.ok : s.err}>{st.ok ? '✓' : '✗'}</span>
              <b>{t(st.name)}</b>
              <span>{st.detail}</span>
              <span className={s.sub}>{st.ms}ms</span>
            </div>
          ))}
          {steps.length === 3 && steps[1].ok && !steps[2].ok && (
            <Text size={200} className={s.err}>{t('该模型无法调用工具，只能聊天，不能编辑文档。请换一个支持工具调用的模型。')}</Text>
          )}
        </div>
      )}

      {settings.providers[id]?.apiKey && (
        <div className={s.row}>
          <ConfirmButton
            label={t('移除此服务')}
            onConfirm={() => {
              updateSettings((st) => {
                const providers = { ...st.providers };
                delete providers[id];
                return {
                  ...st,
                  providers,
                  activeProviderId: st.activeProviderId === id ? null : st.activeProviderId,
                  recentModels: st.recentModels.filter((r) => !r.startsWith(`${id}::`)),
                };
              });
              onBack();
            }}
          />
        </div>
      )}
    </div>
  );
}

// 配置码：在 PowerPoint / Word / Excel 之间迁移设置（三者存储互不共享）
function ConfigExport() {
  const s = useStyles();
  const u = useSettingStyles();
  const [includeKeys, setIncludeKeys] = useState(true);
  const [pass, setPass] = useState('');
  const [code, setCode] = useState('');
  const [msg, setMsg] = useState<{ ok: boolean; text: string } | null>(null);

  async function doExport() {
    setMsg(null);
    try {
      const c = await exportConfigCode(includeKeys, pass);
      setCode(c);
      const copied = await copyText(c);
      setMsg({
        ok: true,
        text: copied
          ? t('配置码已复制。到另一个 Office 程序的设置页粘贴导入。')
          : t('配置码已生成。浏览器不允许自动复制，请点下方文本框、全选后按 ⌘C / Ctrl+C。'),
      });
    } catch (e: any) {
      setMsg({ ok: false, text: e.message });
    }
  }

  return (
    <div className={u.panel}>
      <Switch checked={includeKeys} onChange={(_, d) => setIncludeKeys(d.checked)} label={t('包含 API Key（需设置口令加密）')} />
      {includeKeys && <Input size="small" type="password" placeholder={t('设置口令（导入时需要）')} value={pass} onChange={(_, d) => setPass(d.value)} />}
      <Button size="small" appearance="primary" className={u.panelBtn} onClick={doExport} disabled={includeKeys && pass.length < 4}>
        {t('生成并复制')}
      </Button>
      {code && <Textarea readOnly value={code} textarea={{ className: s.code, rows: 3 }} />}
      {msg && <Text size={200} className={msg.ok ? s.ok : s.err}>{msg.text}</Text>}
    </div>
  );
}

function ConfigImport() {
  const s = useStyles();
  const u = useSettingStyles();
  const [importCode, setImportCode] = useState('');
  const [importPass, setImportPass] = useState('');
  const [msg, setMsg] = useState<{ ok: boolean; text: string } | null>(null);

  async function doImport() {
    setMsg(null);
    try {
      await importConfigCode(importCode, importPass);
      setImportCode('');
      setImportPass('');
      setMsg({ ok: true, text: t('导入成功。') });
    } catch (e: any) {
      setMsg({ ok: false, text: e.message });
    }
  }

  return (
    <div className={u.panel}>
      <Textarea placeholder={t('粘贴配置码以导入')} value={importCode} onChange={(_, d) => setImportCode(d.value)} textarea={{ className: s.code, rows: 2 }} />
      {configCodeNeedsPassphrase(importCode) && (
        <Input size="small" type="password" placeholder={t('输入口令')} value={importPass} onChange={(_, d) => setImportPass(d.value)} />
      )}
      <Button size="small" appearance="primary" className={u.panelBtn} onClick={doImport} disabled={!importCode.trim()}>
        {t('导入')}
      </Button>
      {msg && <Text size={200} className={msg.ok ? s.ok : s.err}>{msg.text}</Text>}
    </div>
  );
}

function GeneralTab({ onOpenDiagnostics }: { onOpenDiagnostics: () => void }) {
  const s = useStyles();
  const u = useSettingStyles();
  const settings = useSettings();
  const [panel, setPanel] = useState<'export' | 'import' | null>(null);
  const toggle = (p: 'export' | 'import') => setPanel(panel === p ? null : p);

  return (
    <>
      <Group title={t('界面')}>
        <Row
          label={m('语言 / Language')}
          control={
            <Select size="small" className={u.compact} value={settings.language} onChange={(_, d) => updateSettings({ language: d.value as LangSetting })}>
              <option value="auto">{t('跟随 Office')}</option>
              <option value="zh">{m('中文')}</option>
              <option value="en">English</option>
            </Select>
          }
        />
      </Group>

      <Group title={t('隐私')} footnote={t('文档内容和 Key 只从本机直接发往你选择的服务；妙笔没有服务器，不收集数据。')}>
        <Row
          label={t('记住 API Key')}
          hint={settings.keyStorage === 'local' ? t('保存在本机，下次打开无需重填') : t('仅本次使用，关闭面板即清除')}
          control={<Switch checked={settings.keyStorage === 'local'} onChange={(_, d) => updateSettings({ keyStorage: d.checked ? 'local' : 'session' })} />}
        />
        <Row
          label={t('联网核对文献（PubMed）')}
          hint={t('只发送检索词，不发送文档内容')}
          control={<Switch checked={settings.pubmed} onChange={(_, d) => updateSettings({ pubmed: d.checked })} />}
        />
      </Group>

      <Group title={t('在其他 Office 程序中使用')} footnote={t('PowerPoint、Word、Excel 的设置互不共享，用配置码一键迁移。')}>
        <Row label={t('导出配置码')} onClick={() => toggle('export')} open={panel === 'export'} />
        {panel === 'export' && <ConfigExport />}
        <Row label={t('导入配置码')} onClick={() => toggle('import')} open={panel === 'import'} />
        {panel === 'import' && <ConfigImport />}
      </Group>

      <Group title={t('数据')}>
        <Row label={t('清除所有 Key')} control={<ConfirmButton label={t('清除')} onConfirm={clearAllKeys} />} />
        <Row label={t('清除会话历史')} control={<ConfirmButton label={t('清除')} onConfirm={() => clearSessions()} />} />
      </Group>

      <Group title={t('高级')}>
        <Row
          label={t('单轮最多步数')}
          hint={t('超过后暂停，回复"继续"可接着做')}
          control={
            <Input
              size="small"
              type="number"
              className={u.num}
              value={String(settings.maxSteps)}
              onChange={(_, d) => updateSettings({ maxSteps: Math.max(1, Math.min(100, Number(d.value) || 25)) })}
            />
          }
        />
        <Row label={t('诊断工具')} hint={t('环境、直连、往返测试')} onClick={onOpenDiagnostics} />
      </Group>

      <div className={s.about}>
        <span>{t('妙笔 Keynib v0.1.0（预览版）· MIT 开源')} · build {typeof __BUILD_ID__ === 'string' ? __BUILD_ID__ : 'dev'}</span>
        <span>{t('厂商名称与标志为各自所有者的商标，仅用于标明兼容的服务。')}</span>
      </div>
    </>
  );
}

// Office 加载项里不能用 window.confirm，改为"再点一次确认"
function ConfirmButton({ label, onConfirm }: { label: string; onConfirm: () => unknown }) {
  const [armed, setArmed] = useState(false);
  const [done, setDone] = useState(false);
  return (
    <Button
      size="small"
      appearance={armed ? 'primary' : 'subtle'}
      style={armed ? undefined : { color: tokens.colorPaletteRedForeground1 }}
      onClick={async () => {
        if (!armed) {
          setArmed(true);
          setTimeout(() => setArmed(false), 4000);
          return;
        }
        await onConfirm();
        setArmed(false);
        setDone(true);
        setTimeout(() => setDone(false), 2000);
      }}
    >
      {done ? t('已清除') : armed ? t('再点一次确认') : label}
    </Button>
  );
}
