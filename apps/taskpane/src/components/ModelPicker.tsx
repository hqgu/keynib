// 输入区的模型切换：最近使用置顶；按厂商分组列出已配置厂商的模型；可筛选

import { useMemo, useState } from 'react';
import { Input, makeStyles, Popover, PopoverSurface, PopoverTrigger, tokens } from '@fluentui/react-components';
import { CheckmarkRegular, ChevronDownRegular, SearchRegular, SettingsRegular } from '@fluentui/react-icons';
import { t } from '../i18n';
import { configuredProviders, selectModel, useSettings } from '../state/settings';
import { ProviderLogo } from './ProviderLogo';

const useStyles = makeStyles({
  trigger: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '4px',
    minWidth: 0,
    maxWidth: '160px',
    border: 'none',
    background: 'transparent',
    padding: '2px 4px',
    borderRadius: '4px',
    fontSize: '12px',
    fontWeight: 600,
    color: tokens.colorNeutralForeground1,
    cursor: 'pointer',
    ':hover': { backgroundColor: tokens.colorNeutralBackground1Hover },
  },
  name: { overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' },
  surface: { padding: '6px', width: '260px', maxWidth: '90vw' },
  list: { maxHeight: '260px', overflowY: 'auto', marginTop: '6px' },
  group: { display: 'flex', alignItems: 'center', gap: '6px', fontSize: '11px', color: tokens.colorNeutralForeground3, padding: '8px 6px 2px', fontWeight: 600 },
  item: {
    display: 'flex',
    alignItems: 'center',
    gap: '6px',
    width: '100%',
    border: 'none',
    background: 'transparent',
    textAlign: 'left',
    padding: '4px 6px',
    borderRadius: '4px',
    fontSize: '12px',
    color: tokens.colorNeutralForeground1,
    cursor: 'pointer',
    ':hover': { backgroundColor: tokens.colorNeutralBackground1Hover },
  },
  check: { width: '14px', flexShrink: 0, color: tokens.colorBrandForeground1 },
  itemName: { overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', flex: 1 },
  sub: { fontSize: '11px', color: tokens.colorNeutralForeground3, flexShrink: 0 },
  empty: { fontSize: '12px', color: tokens.colorNeutralForeground3, padding: '6px' },
});

export function ModelPicker({ onOpenSettings, disabled }: { onOpenSettings: () => void; disabled?: boolean }) {
  const s = useStyles();
  const settings = useSettings();
  const [open, setOpen] = useState(false);
  const [q, setQ] = useState('');
  const providers = configuredProviders(settings);
  const activeId = settings.activeProviderId;
  const activeModel = activeId ? settings.providers[activeId]?.model : '';

  const groups = useMemo(() => {
    const k = q.trim().toLowerCase();
    const match = (x: string) => !k || x.toLowerCase().includes(k);
    const recent = settings.recentModels
      .map((r) => r.split('::') as [string, string])
      .filter(([p, mdl]) => providers.some((x) => x.id === p) && match(mdl));
    const byProvider = providers.map((p) => ({
      ...p,
      // 当前选中的模型即使不在拉取到的列表里也要显示
      models: [...new Set([p.cfg.model, ...p.cfg.models].filter(Boolean))].filter(match),
    }));
    return { recent, byProvider };
  }, [q, settings.recentModels, settings.providers]);

  const pick = (p: string, mdl: string) => {
    selectModel(p, mdl);
    setOpen(false);
    setQ('');
  };
  const nameOf = (id: string) => providers.find((p) => p.id === id)?.name ?? id;

  const row = (p: string, mdl: string, key: string, sub?: string) => (
    <button key={key} className={s.item} onClick={() => pick(p, mdl)} role="menuitemradio" aria-checked={p === activeId && mdl === activeModel}>
      <span className={s.check}>{p === activeId && mdl === activeModel ? <CheckmarkRegular /> : null}</span>
      <span className={s.itemName}>{mdl}</span>
      {sub && <span className={s.sub}>{sub}</span>}
    </button>
  );

  return (
    <Popover open={open} onOpenChange={(_, d) => setOpen(d.open)} positioning="above-start" trapFocus>
      <PopoverTrigger disableButtonEnhancement>
        <button className={s.trigger} disabled={disabled} title={activeModel ? `${nameOf(activeId!)} · ${activeModel}` : t('选择模型')}>
          {activeId && activeModel && <ProviderLogo id={activeId} size={16} />}
          <span className={s.name}>{activeModel || t('选择模型')}</span>
          <ChevronDownRegular fontSize={12} />
        </button>
      </PopoverTrigger>
      <PopoverSurface className={s.surface}>
        <Input size="small" contentBefore={<SearchRegular />} placeholder={t('筛选模型')} value={q} onChange={(_, d) => setQ(d.value)} style={{ width: '100%' }} />
        <div className={s.list} role="menu">
          {groups.recent.length > 0 && (
            <>
              <div className={s.group}>{t('最近使用')}</div>
              {groups.recent.map(([p, mdl]) => row(p, mdl, `r:${p}:${mdl}`, nameOf(p)))}
            </>
          )}
          {groups.byProvider.map((p) =>
            p.models.length ? (
              <div key={p.id}>
                <div className={s.group}>
                  <ProviderLogo id={p.id} size={16} />
                  {p.name}
                </div>
                {p.models.map((mdl) => row(p.id, mdl, `${p.id}:${mdl}`))}
              </div>
            ) : null,
          )}
          {providers.length === 0 && <div className={s.empty}>{t('还没有配置模型。')}</div>}
          <button
            className={s.item}
            onClick={() => {
              setOpen(false);
              onOpenSettings();
            }}
          >
            <span className={s.check}><SettingsRegular /></span>
            <span className={s.itemName}>{t('管理模型与 Key…')}</span>
          </button>
        </div>
      </PopoverSurface>
    </Popover>
  );
}
