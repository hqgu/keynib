// 设置页：Word 写作规范、Excel 分析规范（分组卡片样式，与"通用"页一致）

import { Input, Select, Switch, Textarea } from '@fluentui/react-components';
import { t } from '../i18n';
import { updateSettings, useSettings } from '../state/settings';
import type { WritingProfile } from '../hosts/word/profile';
import type { AnalysisProfile } from '../hosts/excel/profile';
import { Group, Row, useSettingStyles } from './settingsUi';

export function WritingSection() {
  const u = useSettingStyles();
  const w = useSettings().writing;
  const set = (patch: Partial<WritingProfile>) => updateSettings((s) => ({ ...s, writing: { ...s.writing, ...patch } }));
  return (
    <Group title={t('写作规范')} footnote={t('启用后，妙笔按此规范写作与修改；输入 /规范检查 可检查全文。')}>
      <Row label={t('使用写作规范')} control={<Switch checked={w.enabled} onChange={(_, d) => set({ enabled: d.checked })} />} />
      {w.enabled && (
        <>
          <Row
            label={t('参考文献格式')}
            control={
              <Select size="small" className={u.wide} value={w.refStyle} onChange={(_, d) => set({ refStyle: d.value as WritingProfile['refStyle'] })}>
                <option value="gbt7714">GB/T 7714-2015</option>
                <option value="vancouver">Vancouver</option>
                <option value="apa">{t('APA 第 7 版')}</option>
              </Select>
            }
          />
          <Row
            label={t('语言风格')}
            control={
              <Select size="small" className={u.compact} value={w.tone} onChange={(_, d) => set({ tone: d.value as WritingProfile['tone'] })}>
                <option value="academic">{t('学术')}</option>
                <option value="formal">{t('正式')}</option>
                <option value="plain">{t('通俗')}</option>
              </Select>
            }
          />
          <Row label={t('术语中英对照')} hint={t('首次出现时给出英文全称及缩写')} control={<Switch checked={w.bilingualTerms} onChange={(_, d) => set({ bilingualTerms: d.checked })} />} />
          <Row label={t('中文排版')} hint={t('全角标点；数字与单位之间空格')} control={<Switch checked={w.cjkTypography} onChange={(_, d) => set({ cjkTypography: d.checked })} />} />
          <div className={u.panel}>
            <Textarea placeholder={t('其他要求（可选），如：目标期刊、字数限制')} value={w.notes} onChange={(_, d) => set({ notes: d.value })} textarea={{ rows: 2 }} />
          </div>
        </>
      )}
    </Group>
  );
}

export function AnalysisSection() {
  const u = useSettingStyles();
  const a = useSettings().analysis;
  const set = (patch: Partial<AnalysisProfile>) => updateSettings((s) => ({ ...s, analysis: { ...s.analysis, ...patch } }));
  return (
    <Group title={t('分析规范')} footnote={t('小数位与 P 值通过单元格数字格式实现，单元格里仍是公式算出的原值。')}>
      <Row label={t('使用分析规范')} control={<Switch checked={a.enabled} onChange={(_, d) => set({ enabled: d.checked })} />} />
      {a.enabled && (
        <>
          <Row
            label={t('小数位数')}
            hint={t('统计量')}
            control={
              <Input
                size="small"
                type="number"
                className={u.num}
                value={String(a.decimals)}
                onChange={(_, d) => set({ decimals: Math.max(0, Math.min(6, Math.round(Number(d.value) || 0))) })}
              />
            }
          />
          <Row
            label={t('P 值')}
            control={
              <Select size="small" className={u.wide} value={a.pFormat} onChange={(_, d) => set({ pFormat: d.value as AnalysisProfile['pFormat'] })}>
                <option value="threshold">{t('<0.001，其余 3 位')}</option>
                <option value="exact">{t('一律 3 位小数')}</option>
              </Select>
            }
          />
          <Row
            label={t('连续变量')}
            control={
              <Select size="small" className={u.wide} value={a.summary} onChange={(_, d) => set({ summary: d.value as AnalysisProfile['summary'] })}>
                <option value="auto">{t('按分布自动选择')}</option>
                <option value="meanSD">{t('均数 ± 标准差')}</option>
                <option value="medianIQR">{t('中位数（IQR）')}</option>
              </Select>
            }
          />
          <Row label={t('图表字体')} control={<Input size="small" className={u.wide} value={a.chartFont} onChange={(_, d) => set({ chartFont: d.value })} />} />
          <Row
            label={t('图表配色')}
            control={
              <Select size="small" className={u.wide} value={a.palette} onChange={(_, d) => set({ palette: d.value as AnalysisProfile['palette'] })}>
                <option value="default">{t('Excel 默认')}</option>
                <option value="colorblind">{t('色盲友好')}</option>
                <option value="grayscale">{t('灰阶（黑白打印）')}</option>
              </Select>
            }
          />
          <div className={u.panel}>
            <Textarea placeholder={t('其他要求（可选），如：分类变量的排序')} value={a.notes} onChange={(_, d) => set({ notes: d.value })} textarea={{ rows: 2 }} />
          </div>
        </>
      )}
    </Group>
  );
}
