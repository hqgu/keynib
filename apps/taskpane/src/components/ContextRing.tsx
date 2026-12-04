// 上下文占用圆环：最近一次请求的上下文大小 / 模型上限；悬停显示明细与缓存命中率
// 上限未知时只显示 tokens，不显示百分比（避免拿猜的上限误导用户）

import { makeStyles, tokens, Tooltip } from '@fluentui/react-components';
import { t } from '../i18n';

const useStyles = makeStyles({
  ring: { display: 'inline-flex', alignItems: 'center', justifyContent: 'center', width: '28px', height: '28px', cursor: 'default', flexShrink: 0 },
  tip: { display: 'flex', flexDirection: 'column', alignItems: 'center', gap: '2px', fontSize: '12px', lineHeight: '16px' },
  tipHead: { fontWeight: 600 },
  tipNote: { fontSize: '11px', color: tokens.colorNeutralForeground3 },
});

export const kTokens = (n: number) => (n >= 1000 ? `${n >= 100_000 ? Math.round(n / 1000) : (n / 1000).toFixed(1).replace(/\.0$/, '')}k` : String(n));

export interface ContextInfo {
  tokens: number; // 上下文大小（最近一次请求的输入 + 输出）
  input: number; // 其中输入
  cacheRead?: number;
  limit?: number; // 模型上限
  limitSource?: 'user' | 'api' | 'table';
}

export function ContextRing({ info }: { info: ContextInfo }) {
  const s = useStyles();
  const pct = info.limit ? Math.min(100, (info.tokens / info.limit) * 100) : undefined;
  const r = 7;
  const c = 2 * Math.PI * r;
  const color = pct === undefined ? tokens.colorNeutralForeground3 : pct >= 90 ? tokens.colorPaletteRedForeground1 : pct >= 70 ? tokens.colorPaletteDarkOrangeForeground1 : tokens.colorBrandForeground1;
  const hit = info.cacheRead !== undefined && info.input > 0 ? Math.round((info.cacheRead / info.input) * 100) : undefined;
  const tip = (
    <div className={s.tip}>
      <span className={s.tipHead}>{t('上下文窗口')}</span>
      {pct !== undefined && <span>{t('已用 {used}%（剩余 {left}%）', { used: Math.round(pct), left: 100 - Math.round(pct) })}</span>}
      <span>{info.limit ? `${kTokens(info.tokens)} / ${kTokens(info.limit)} tokens` : t('{n} tokens（模型上限未知）', { n: kTokens(info.tokens) })}</span>
      {hit !== undefined && <span>{t('缓存命中 {n}%', { n: hit })}</span>}
      {info.limitSource === 'table' && <span className={s.tipNote}>{t('上限按型号估计，可在设置中修改')}</span>}
      {!info.limit && <span className={s.tipNote}>{t('可在设置中填写该模型的上下文上限')}</span>}
    </div>
  );
  return (
    <Tooltip content={tip} relationship="description" positioning="above-end">
      <span className={s.ring} tabIndex={0} aria-label={t('上下文窗口')}>
        <svg width="18" height="18" viewBox="0 0 18 18" aria-hidden>
          <circle cx="9" cy="9" r={r} fill="none" stroke={tokens.colorNeutralStroke2} strokeWidth="2.5" />
          <circle
            cx="9"
            cy="9"
            r={r}
            fill="none"
            stroke={color}
            strokeWidth="2.5"
            strokeLinecap="round"
            strokeDasharray={`${((pct ?? 100) / 100) * c} ${c}`}
            strokeOpacity={pct === undefined ? 0.35 : 1}
            transform="rotate(-90 9 9)"
          />
        </svg>
      </span>
    </Tooltip>
  );
}
