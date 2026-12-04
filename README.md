# 妙笔 Keynib

自带密钥（BYOK）的 Office AI 助手，支持 PowerPoint、Word、Excel。开源免费（MIT）。
Bring-your-own-key AI assistant for PowerPoint, Word and Excel. Free and open source (MIT).

**安装 / Install：<https://hqgu.github.io/keynib/>** · [隐私说明 / Privacy](https://hqgu.github.io/keynib/privacy.html)

> 测试版。Mac 桌面版与网页版（PowerPoint / Word / Excel）已实测；Windows 桌面版尚未实测。
> Preview. Tested on Mac desktop and Office on the web; Windows desktop not yet tested.

## 功能

| 程序 | 高频指令 | 规范（设置一次，每轮遵守） | 安全网 |
|---|---|---|---|
| PowerPoint | 按大纲生成、检查排版、精简要点、转为图示、拆分页面、加对比表、小结页 | **演示规范**：字体、标题 / 正文 / 最小字号、页脚学术短引；`/规范检查` 检查并修正 | 每轮修改可一键撤销 |
| Word | 学术润色、精简、检查逻辑、统计报告检查、对照报告规范（CONSORT / STROBE / PRISMA）、回复审稿意见、翻译 | **写作规范**：参考文献 GB/T 7714-2015 / Vancouver / APA（开启 PubMed 时由检索字段生成）、术语中英对照、中文排版 | 所有修改以**修订痕迹**呈现，只标出改动的词句；可按轮接受 / 拒绝 |
| Excel | 数据概览、描述统计、基线表（Table 1）、分组比较、交叉表、相关分析、画图、数据透视、解读结果 | **分析规范**：小数位、P 值写法（<0.001）、连续变量描述方式、图表字体与配色 | 统计量全部写成 Excel 公式；结果放新工作表，撤销即删除；改原表需确认 |

通用：快捷按钮与 `/` 快捷指令（内置指令可设为快捷按钮或隐藏；"+ 自定义"就地新建指令）、输入区切换模型与推理强度、上下文占用与缓存命中显示、引用选区 / 附当前页截图、PubMed 引用检索与核对（可选）、会话历史与导出、配置码（在三个程序间同步设置）、中英双语界面。
删除、覆盖原表等破坏性操作必须由用户在面板上确认。

## 安装

需要 Microsoft 365 版 Office。完整说明见安装页 <https://hqgu.github.io/keynib/>。

- **Mac**：在"终端"运行 `curl -fsSL https://hqgu.github.io/keynib/install-mac.sh | bash`，然后 ⌘Q 退出并重新打开 Office，在"开始"选项卡点"妙笔助手"。若 macOS 隐私保护拦截 Word / Excel 的写入，给"终端"开通"完全磁盘访问权限"后重跑，或按脚本提示手动拖入清单。
- **网页版 Office（任何电脑）**：下载 `manifest.xml`，开始 → 加载项 → 更多加载项 → 我的加载项 → 上传我的加载项。
- **Windows 桌面版**：尚未实测，建议先用网页版。

## 支持的模型服务

内置多家大模型服务的接口预设，并支持任意 OpenAI 兼容接口（含本地模型，如 Ollama）。你填写自己的 API Key，文档内容从本机直接发送到你选择的服务，妙笔没有服务器、不收集数据。

## 开发

```bash
npm install
npm run certs          # 安装本地 HTTPS 开发证书（一次）
npm run dev            # https://localhost:3000
npm run sideload:mac   # 把开发版清单装进 Mac 版 Office
npm test               # 单元测试
npm run typecheck
npm run manifest       # 由 scripts/gen-manifest.mjs 生成开发版 / 正式版清单
```

目录：`apps/taskpane`（面板）、`packages/providers`（模型接口适配）、`packages/core`（Agent 循环、PubMed）、`docs/`（规划与各阶段测试记录）。详见 [docs/开发指南.md](docs/开发指南.md)。

推送到 `main` 后由 GitHub Actions 自动测试、构建并发布到 GitHub Pages；面板启动时检查 `version.json`，有新版自动重载。

开发版与正式版可同时安装：开发版在功能区显示为"妙笔助手 (Dev)"，页面来自本机 `npm run dev`（不运行时面板会报"无法加载"）；正式版为"妙笔助手"，页面来自 GitHub Pages。设置 → 通用页底部的 build 号：正式版为发布时间，开发版为开发服务器启动时间（均为 UTC）。

其他文档：公众号介绍文章与配图见 [docs/wechat/](docs/wechat/)。

## License

MIT. 第三方名称与商标说明见 [NOTICE.md](NOTICE.md)。
