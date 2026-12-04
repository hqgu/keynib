// 快捷指令（Slash Commands）：在输入框开头输入 "/" 调出
// 纯逻辑，不依赖 Office.js / React，可单元测试。

export interface SlashCommand {
  id: string;
  name: string; // 显示名，如 "润色"
  aliases: string[]; // 拼音首字母 / 英文，方便不切输入法筛选
  description: string;
  prompt: string;
  autoSend: boolean; // true：选中即发送；false：填入输入框供补充
  hosts?: string[]; // 仅在这些宿主显示；省略为全部
  requires?: 'profile' | 'pubmed';
  builtin?: boolean;
  chip?: boolean | string[]; // 显示为输入区上方的快捷按钮；数组 = 只在这些宿主显示
}

export const WORD_LINT_PROMPT =
  '按当前写作规范检查全文：引用标注与文末参考文献格式、术语首次出现的中英文对照、标点与空格。格式问题直接修改（以修订呈现）；涉及内容取舍的用批注提出；不要改写本身没有问题的句子。最后汇总改了什么。';

export function lintPrompt(pubmed: boolean, lang: 'zh' | 'en' = 'zh'): string {
  if (lang === 'en') {
    return (
      'Check the whole deck against the current style profile. Fix only the formatting issues it reports (font, size, bold, off-slide, citation format); do not add, delete or rewrite content. For hints such as "too much white space", just list suggestions. ' +
      (pubmed ? 'Verify each existing footer citation with verify_citation: correct wrong ones per PubMed; mark ones that cannot be found as "[to verify]" and tell me—do not replace them with other papers. ' : '') +
      'Re-check after fixing, then list what you changed.'
    );
  }
  return (
    '按当前演示规范检查整套幻灯片，只修正检查发现的格式问题（字体、字号、加粗、超出页面、引用格式），不要新增、删除或改写内容；“留白较多”等提示只需列出建议，不要动手。' +
    (pubmed ? '已有的页脚引用逐条用 verify_citation 核对：写法有误的按 PubMed 更正，查不到的标注“[待核实]”并告诉我，不要自行替换成别的文献。' : '') +
    '修正后再检查一遍，最后列出改了什么。'
  );
}

const PPT = ['PowerPoint'];
const WORD = ['Word'];
const XL = ['Excel'];
const PPT_WORD = ['PowerPoint', 'Word'];
const SEL = '当前选中的内容（没有选中时为光标所在段落）';
const SLIDE = '当前页（或选中的文本框）';

// 英文界面下的名称、说明与指令（发给模型的指令也用英文，模型会用英文回复）
const SEL_EN = 'the current selection (if nothing is selected, the paragraph at the cursor)';
const SLIDE_EN = 'the current slide (or the selected text box)';
const EN_CMDS: Record<string, { name: string; description: string; prompt: string }> = {
  // PowerPoint
  outline: { name: 'Outline to slides', description: 'Paste an outline; one slide per heading', prompt: 'Create slides from the outline below, one slide per top-level heading, using suitable layouts:\n' },
  layout: { name: 'Check layout', description: 'Fix overflow, overlap and alignment on this slide', prompt: 'Check the layout of the current slide—text overflow, overlapping elements, alignment and white space—fix any problems, then explain what you changed.' },
  bullets: { name: 'Tighten bullets', description: 'Cut the slide text to 3–6 short bullets', prompt: `Condense the text of ${SLIDE_EN} into 3–6 bullets, one line each where possible: remove filler, keep key numbers and terms, do not change fonts or sizes; then check nothing overflows.` },
  diagram: { name: 'Make a diagram', description: 'Turn bullets into a flow, cards or comparison', prompt: 'Turn the bullets on the current slide into a diagram. First decide how the points relate (steps → flow with arrows; parallel items → cards; contrast → two columns; hierarchy → pyramid or tree), then rebuild them with shapes and text boxes in place of the bullet text. Keep the title; align elements, keep spacing even and stay within the slide.' },
  split: { name: 'Split slide', description: 'Split an overloaded slide into two', prompt: 'The current slide has too much content: split it into two slides grouped by logic and balanced in length. The second slide uses the same layout and the title with "(cont.)".' },
  table: { name: 'Comparison table', description: 'Insert a comparison table slide after this one', prompt: 'Insert a comparison table slide after the current slide, comparing: ' },
  summary: { name: 'Summary slide', description: 'Add a summary slide at the end', prompt: 'Read the whole deck and append a "Summary" slide with 3–5 key points.' },
  lint: { name: 'Style check', description: 'Check and fix formatting against the style profile', prompt: '' },
  // Word
  academic: { name: 'Academic polish', description: 'Polish for academic writing', prompt: `Polish ${SEL_EN} for academic writing: precise and consistent terminology, rigorous sentences, no colloquialisms; keep all data, statistics and citations; make only necessary edits.` },
  shorten: { name: 'Tighten', description: 'Remove redundancy and tighten', prompt: `Tighten ${SEL_EN}: remove redundant modifiers and repetition while keeping all key information and data; do not change formatting.` },
  logic: { name: 'Check logic', description: 'Find contradictions and inconsistencies; add comments', prompt: 'Read the whole document and find contradictions, inconsistent numbers or sample sizes, inconsistent terminology, and conclusions not supported by results. Do not edit; add comments at the relevant places with suggestions, then summarize them.' },
  stats: { name: 'Check statistics', description: 'Effect sizes, 95% CI, P values, sample sizes', prompt: 'Check how statistical results are reported throughout: main results give effect sizes with 95% confidence intervals (CI); P values are written properly (three decimals, "P < 0.001" rather than "0.000"); sample sizes and percentages are consistent and add up; the methods name the statistical tests used. Do not edit; add comments with the problem and a suggestion at each place, then summarize.' },
  guideline: { name: 'Reporting guideline', description: 'Check against CONSORT / STROBE / PRISMA…', prompt: 'Check this manuscript item by item against the reporting guideline below. For missing or insufficient items, add a comment at the most relevant place with the item number and a suggestion; finish with a checklist (reported / missing / insufficient). Guideline: ' },
  rebuttal: { name: 'Reply to reviewers', description: 'Locate each comment and draft a response letter', prompt: 'Below are the reviewer comments. For each one: (1) find the relevant passage and add a comment with a concrete revision suggestion (do not edit the text); (2) at the end of the document insert a draft "Response to reviewers", comment → response → where revised, polite and professional. Reviewer comments:\n' },
  translate: { name: 'Translate', description: 'Translate the selection (Chinese ↔ English)', prompt: `Translate ${SEL_EN} into Chinese (or into English if it is Chinese), with accurate terminology, replacing the original.` },
  wlint: { name: 'Style check', description: 'Check and fix the document against the writing profile', prompt: 'Check the whole document against the current writing profile: citation markers and reference list format, bilingual terms at first mention, punctuation and spacing. Fix formatting problems directly (as tracked changes); raise content decisions as comments; do not rewrite sentences that have no problem. Then summarize what you changed.' },
  // PowerPoint + Word
  terms: { name: 'Bilingual terms', description: 'Add English names and abbreviations at first mention', prompt: 'Check the whole document; at the first mention of each technical term add the English full name and abbreviation, e.g. "随机对照试验（Randomized Controlled Trial, RCT）". Only add annotations; change nothing else.' },
  cite: { name: 'Verify citations', description: 'Verify existing citations on PubMed', prompt: 'Find all citations in the document and verify each with verify_citation: correct wrong ones per PubMed; mark ones that cannot be found as "[to verify]" and list them—do not replace them with other papers.' },
  // Excel
  overview: { name: 'Data overview', description: 'Types, missing values, ranges, outliers', prompt: 'Give an overview of the current data: for each variable its type, non-missing count and missing %, range or number of categories, distribution shape (skewed or not) and suspicious values (out of plausible range or beyond mean ± 3 SD). Put the results on a new "Data overview" sheet computed with formulas; do not change the original data. Finish with a few sentences on variables that need attention.' },
  describe: { name: 'Descriptive stats', description: 'Descriptive statistics with Excel formulas', prompt: 'Run descriptive statistics on the current data: for numeric variables report n, missing, mean ± SD, median (IQR), min/max; for categorical variables report counts and percentages. Put the results on a new "Descriptive statistics" sheet, all computed with formulas.' },
  table1: { name: 'Table 1', description: 'Baseline characteristics by group with P values', prompt: 'Create a baseline characteristics table (Table 1) by the grouping variable below, on a new results sheet: continuous variables as mean ± SD or median (IQR) by distribution, categorical variables as n (%); the last column is the P value for the group comparison (T.TEST for two-group continuous variables; CHISQ.TEST for categorical, with expected counts computed alongside), all with formulas. Grouping variable: ' },
  compare: { name: 'Group comparison', description: 'Compare variables by a grouping variable', prompt: 'Compare the variables by the following grouping variable (new results sheet, formulas only, plus grouped box plots): ' },
  crosstab: { name: 'Crosstab', description: 'Two categorical variables with chi-square P', prompt: 'Make a crosstab of the two categorical variables below (new results sheet): counts, row % and column %, and the chi-square P value with CHISQ.TEST (compute expected counts with formulas and flag cells below 5), all with formulas. Variables: ' },
  corr: { name: 'Correlation', description: 'Pearson / Spearman correlation matrix', prompt: 'Compute the pairwise correlation matrix of the variables below (new results sheet, formulas): Pearson (CORREL) for roughly normal variables, otherwise Spearman (rank helper columns with RANK.AVG, then CORREL); state the method and sample size. Variables: ' },
  chart: { name: 'Chart', description: 'Draw a suitable chart for given variables', prompt: 'Draw suitable charts for the following variables (on a new results sheet, with clear titles and axis units): ' },
  pivot: { name: 'Pivot table', description: 'Create a pivot table for given fields', prompt: 'Create a pivot table: rows = , values = (average / count)' },
  interpret: { name: 'Interpret results', description: 'Explain the results on this sheet', prompt: 'Read the statistical results on the current sheet and explain them in 2–3 short paragraphs in the chat: main findings, effect sizes with confidence intervals or P values, and caveats (sample size, multiple comparisons, causal inference). Interpret only numbers already in the table; do not compute new ones and do not change the workbook.' },
};

// 内置指令按程序分开（设计师 / 编辑 / 分析师各自的高频操作）；chip 为默认快捷按钮
export function builtinCommands(opts: { pubmed: boolean; lang?: 'zh' | 'en' }): SlashCommand[] {
  const c = (o: Omit<SlashCommand, 'builtin'>): SlashCommand => {
    const en = opts.lang === 'en' ? EN_CMDS[o.id] : undefined;
    return en ? { ...o, ...en, prompt: o.id === 'lint' ? lintPrompt(opts.pubmed, 'en') : en.prompt, builtin: true } : { ...o, builtin: true };
  };
  return [
    // —— PowerPoint：版面与内容组织 ——
    c({ id: 'outline', chip: true, name: '按大纲生成', aliases: ['dg', 'outline'], hosts: PPT, autoSend: false,
      description: '粘贴大纲，每个标题生成一页', prompt: '按下面的大纲生成幻灯片，每个一级标题一页，使用合适的版式：\n' }),
    c({ id: 'layout', chip: true, name: '检查排版', aliases: ['pb', 'layout'], hosts: PPT, autoSend: true,
      description: '检查当前页溢出、重叠、对齐并修正', prompt: '检查当前页的排版：文字溢出、元素重叠、对齐与留白，发现问题直接修正，最后说明改了什么。' }),
    c({ id: 'bullets', chip: true, name: '精简要点', aliases: ['jj', 'yd', 'bullets'], hosts: PPT, autoSend: true,
      description: '把本页文字压缩为 3–6 条短要点', prompt: `把${SLIDE}的文字压缩为 3–6 条要点：每条尽量一行，去掉冗余修饰，保留关键数据和术语；不改字体字号，改完检查是否溢出。` }),
    c({ id: 'diagram', chip: true, name: '转为图示', aliases: ['ts', 'tu', 'diagram'], hosts: PPT, autoSend: true,
      description: '把要点改成流程、卡片或对比图示', prompt: '把当前页的要点改成图示：先判断内容之间的关系（步骤 → 带箭头的流程；并列 → 卡片；对比 → 左右两栏；层级 → 金字塔或树形），再用形状和文本框重新排版，替换原来的项目符号文字。标题不变；元素对齐、间距一致、不超出页面。' }),
    c({ id: 'split', name: '拆分页面', aliases: ['cf', 'split'], hosts: PPT, autoSend: true,
      description: '内容过多时拆成两页', prompt: '当前页内容过多：按逻辑分组、篇幅均衡地拆成两页；第二页沿用相同版式，标题加"（续）"。' }),
    c({ id: 'table', name: '加对比表', aliases: ['dbb', 'table'], hosts: PPT, autoSend: false,
      description: '在当前页后插入一页对比表', prompt: '在当前页后面插入一页对比表，比较：' }),
    c({ id: 'summary', name: '小结页', aliases: ['xj', 'summary'], hosts: PPT, autoSend: true,
      description: '根据全部内容生成一页小结', prompt: '通读整套幻灯片，在最后追加一页“小结”，用 3–5 条要点概括核心内容。' }),
    c({ id: 'lint', chip: true, name: '规范检查', aliases: ['gf', 'lint', 'check'], hosts: PPT, autoSend: true, requires: 'profile',
      description: '按演示规范检查并修正格式', prompt: lintPrompt(opts.pubmed) }),

    // —— Word：学术写作与投稿 ——
    c({ id: 'academic', chip: true, name: '学术润色', aliases: ['xs', 'rs', 'academic'], hosts: WORD, autoSend: true,
      description: '按学术论文规范润色选中段落', prompt: `按学术论文写作规范润色${SEL}：术语准确统一、句式严谨、去口语化；保留全部数据、统计量和引用，只做必要修改。` }),
    c({ id: 'shorten', chip: true, name: '精简', aliases: ['jj', 'short'], hosts: WORD, autoSend: true,
      description: '去掉冗余，压缩篇幅', prompt: `精简${SEL}：去掉冗余修饰和重复表达，保留全部关键信息和数据，不改格式。` }),
    c({ id: 'logic', chip: true, name: '检查逻辑', aliases: ['lj', 'logic'], hosts: WORD, autoSend: true,
      description: '找出前后矛盾、数据不一致之处并批注', prompt: '通读全文，找出前后矛盾、数字或样本量不一致、术语不统一、结论与结果不符之处；不要直接改动，在相应位置用批注指出并给出修改建议，最后汇总列出。' }),
    c({ id: 'stats', chip: true, name: '统计报告检查', aliases: ['tj', 'stats'], hosts: WORD, autoSend: true,
      description: '效应量与 95% CI、P 值写法、样本量一致性', prompt: '检查全文的统计结果报告：主要结果是否给出效应量及 95% 置信区间（CI）；P 值写法是否规范（保留三位小数，P < 0.001 不写成 0.000）；各处样本量和百分比是否一致、加总是否正确；方法部分是否说明了所用的统计检验。不要直接改动，在相应位置用批注指出问题和建议，最后汇总。' }),
    c({ id: 'guideline', name: '对照报告规范', aliases: ['bg', 'gf', 'consort', 'strobe', 'prisma'], hosts: WORD, autoSend: false,
      description: '按 CONSORT / STROBE / PRISMA 等逐条查缺项', prompt: '按以下报告规范逐条检查本文报告是否完整：缺失或不充分的条目，在最相关的位置用批注注明条目编号和建议；最后列出清单（已报告 / 缺失 / 不充分）。报告规范：' }),
    c({ id: 'rebuttal', name: '回复审稿意见', aliases: ['sg', 'hf', 'rebuttal'], hosts: WORD, autoSend: false,
      description: '逐条定位修改处，并起草回复信', prompt: '下面是审稿意见。请逐条：① 在文中找到相关段落，用批注给出具体修改建议（不直接改正文）；② 在文末插入"对审稿意见的回复"草稿，按"意见 → 回复 → 修改位置"逐条撰写，语气礼貌、专业。审稿意见：\n' }),
    c({ id: 'translate', name: '翻译', aliases: ['fy', 'translate'], hosts: WORD, autoSend: false,
      description: '中英互译选中内容', prompt: `把${SEL}翻译成英文（若原文是英文则译成中文），术语准确，直接替换原文。` }),
    c({ id: 'wlint', chip: WORD, name: '规范检查', aliases: ['gf', 'lint', 'check'], hosts: WORD, autoSend: true, requires: 'profile',
      description: '按写作规范检查并修正全文', prompt: WORD_LINT_PROMPT }),

    // —— PowerPoint 与 Word 共用 ——
    c({ id: 'terms', name: '术语中英对照', aliases: ['sy', 'terms'], hosts: PPT_WORD, autoSend: true,
      description: '专业术语首次出现补英文及缩写', prompt: '检查全文，专业术语首次出现时补充英文全称及缩写，如“随机对照试验（Randomized Controlled Trial, RCT）”。只加注释，不改其他内容。' }),
    c({ id: 'cite', name: '核对引用', aliases: ['hd', 'cite', 'verify'], hosts: PPT_WORD, autoSend: true, requires: 'pubmed',
      description: '在 PubMed 逐条核对已有引用', prompt: '找出文档中所有文献引用，逐条用 verify_citation 核对：写法有误的按 PubMed 更正，查不到的标注“[待核实]”并列出，不要替换成别的文献。' }),

    // —— Excel：数据分析与图表（先看数据 → 基线表 → 组间比较 → 作图 → 解读） ——
    c({ id: 'overview', chip: true, name: '数据概览', aliases: ['gl', 'sj', 'overview'], hosts: XL, autoSend: true,
      description: '变量类型、缺失、范围、异常值', prompt: '对当前数据做概览：每个变量的类型、非缺失数与缺失比例、取值范围或类别数、分布形态（是否偏态）、可疑值（超出合理范围或超出均数 ± 3 倍标准差）；结果放到新建的"数据概览"表，用公式计算，不改动原表。最后用几句话指出需要关注的变量。' }),
    c({ id: 'describe', name: '描述统计', aliases: ['ms', 'describe', 'stats'], hosts: XL, autoSend: true,
      description: '对当前数据做描述统计（公式计算）', prompt: '对当前数据做描述统计：数值变量报告 n、缺失、均数 ± 标准差、中位数（四分位数）、最小 / 最大值，分类变量报告频数与百分比；结果放到新建的“描述统计”表，全部用公式计算。' }),
    c({ id: 'table1', chip: true, name: '基线表', aliases: ['jx', 'table1'], hosts: XL, autoSend: false,
      description: '按分组生成 Table 1，含组间 P 值', prompt: '按以下分组变量生成基线特征表（Table 1），放在新建结果表：连续变量按分布报告均数 ± 标准差或中位数（四分位数间距），分类变量报告 n (%)；最后一列为组间比较 P 值（两组连续变量用 T.TEST；分类变量用 CHISQ.TEST，并在旁边用公式算出期望频数），全部用公式。分组变量：' }),
    c({ id: 'compare', chip: true, name: '分组比较', aliases: ['fz', 'compare', 'group'], hosts: XL, autoSend: false,
      description: '按分组变量比较各指标', prompt: '按以下分组变量比较各指标（新建结果表，公式计算，并画分组箱线图）：' }),
    c({ id: 'crosstab', name: '交叉表', aliases: ['jc', 'crosstab', 'chisq'], hosts: XL, autoSend: false,
      description: '两个分类变量的交叉表与卡方检验', prompt: '为以下两个分类变量做交叉表（新建结果表）：频数、行百分比、列百分比，并用 CHISQ.TEST 计算卡方检验 P 值（期望频数用公式算出，标出小于 5 的格子），全部用公式。变量：' }),
    c({ id: 'corr', name: '相关分析', aliases: ['xg', 'corr'], hosts: XL, autoSend: false,
      description: 'Pearson / Spearman 相关矩阵', prompt: '计算以下变量两两之间的相关系数矩阵（新建结果表，公式计算）：近似正态用 Pearson（CORREL），否则用 Spearman（先用 RANK.AVG 建秩次辅助列，再用 CORREL），并注明所用方法和样本量。变量：' }),
    c({ id: 'chart', chip: true, name: '画图', aliases: ['ht', 'chart', 'plot'], hosts: XL, autoSend: false,
      description: '为指定变量画合适的图', prompt: '为以下变量画合适的图（放在新建结果表，写清标题和坐标轴单位）：' }),
    c({ id: 'pivot', name: '数据透视', aliases: ['ts', 'pivot'], hosts: XL, autoSend: false,
      description: '按指定字段生成数据透视表', prompt: '生成数据透视表：行 = ，值 = （平均值 / 计数）' }),
    c({ id: 'interpret', name: '解读结果', aliases: ['jd', 'interpret'], hosts: XL, autoSend: true,
      description: '用几段话解读当前表的统计结果', prompt: '读取当前工作表的统计结果，在对话中用 2–3 段话解读：主要发现、效应量与置信区间或 P 值、需要谨慎的地方（样本量、多重比较、因果推断等）。只解读表中已有的数字，不要自行计算新数字，也不要改动工作簿。' }),
  ];
}

// 快捷按钮：可用指令中标了 chip 的，按出现顺序
export function chipCommands(list: SlashCommand[], host: string): SlashCommand[] {
  return list.filter((c) => (Array.isArray(c.chip) ? c.chip.includes(host) : c.chip));
}

// 合并内置与自定义（同名时自定义覆盖），按宿主和前置条件过滤
// prefs：内置指令的显示偏好（chip 覆盖是否显示为快捷按钮；hidden 从菜单与快捷按钮中隐藏）
// includeUnavailable：设置页列出全部（含隐藏、前提未满足的），菜单与快捷按钮不传
export function availableCommands(
  custom: SlashCommand[],
  ctx: {
    host: string;
    hasProfile: boolean;
    pubmed: boolean;
    lang?: 'zh' | 'en';
    prefs?: Record<string, { chip?: boolean; hidden?: boolean }>;
    includeUnavailable?: boolean;
  },
): SlashCommand[] {
  const custNames = new Set(custom.filter((c) => !c.hosts?.length || c.hosts.includes(ctx.host)).map((c) => c.name));
  const builtins = builtinCommands({ pubmed: ctx.pubmed, lang: ctx.lang })
    .filter((b) => !custNames.has(b.name))
    .map((b) => {
      const p = ctx.prefs?.[b.id];
      return p?.chip === undefined ? b : { ...b, chip: p.chip ? (Array.isArray(b.chip) ? b.chip : true) : false };
    });
  return [...builtins, ...custom].filter(
    (c) =>
      (!c.hosts?.length || c.hosts.includes(ctx.host)) &&
      (ctx.includeUnavailable ||
        (!(c.builtin && ctx.prefs?.[c.id]?.hidden) && (c.requires !== 'profile' || ctx.hasProfile) && (c.requires !== 'pubmed' || ctx.pubmed))),
  );
}

// 输入框内容是否处于"正在输入指令"状态：以 / 开头且尚未输入空白
export function slashQuery(input: string): string | null {
  const m = /^\/(\S*)$/.exec(input);
  return m ? m[1] : null;
}

// 筛选：名称包含 > 别名前缀 > 描述包含；空查询返回全部
export function filterCommands(list: SlashCommand[], q: string): SlashCommand[] {
  const k = q.trim().toLowerCase();
  if (!k) return list;
  const score = (c: SlashCommand) =>
    c.name.toLowerCase().startsWith(k) ? 0 :
    c.name.toLowerCase().includes(k) ? 1 :
    c.aliases.some((a) => a.toLowerCase().startsWith(k)) ? 2 :
    c.description.toLowerCase().includes(k) ? 3 : -1;
  return list
    .map((c) => [c, score(c)] as const)
    .filter(([, s]) => s >= 0)
    .sort((a, b) => a[1] - b[1])
    .map(([c]) => c);
}
