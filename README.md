# AnyView（轻量社区版）

AnyView 是一个 Obsidian 插件，用于在标签页、笔记嵌入、阅读模式和实时预览中打开库内的文本、CSV、HTML、Word、Excel、PowerPoint 与 PDF 文件。

社区版按 Obsidian 官方社区市场的三文件安装机制交付：**只包含 `main.js`、`manifest.json`、`styles.css`**，不依赖 `assets/` 目录，不在运行时下载或安装任何引擎、字体、依赖或更新包。

## 格式能力

| 格式 | 扩展名 | 能力 | 编辑 / 保存 |
| --- | --- | --- | --- |
| 文本 / 日志 | `txt` `log` | 查看、编辑、查找替换、编码处理、自动/手动保存 | 允许 |
| 代码 / 配置 | `js` `ts` `py` `json` `yaml` `xml` `css` 等 | 按文本查看与编辑，不执行 | 允许 |
| CSV | `csv` | 按单元格查看与编辑、排序筛选、冲突处理、恢复稿 | 允许 |
| HTML | `html` `htm` | 源码编辑、静态沙箱预览；内联脚本与外部脚本均不执行 | 允许 |
| Word | `docx` | 只读预览：段落、标题、列表、表格、图片、基础样式、页眉页脚 | 禁止 |
| Excel | `xlsx` | 只读预览：工作表切换、单元格值、基础格式、合并单元格、公式缓存结果 | 禁止 |
| PowerPoint | `pptx` | 只读预览：按页查看、文本、图片、基础形状、表格与布局 | 禁止 |
| PDF | `pdf` | 由 Obsidian 原生 PDF 阅读器打开，只读阅读 | 禁止；插件不接管 |

### 只读格式说明

- DOCX、XLSX、PPTX 只提供只读预览：没有“预览/编辑”切换、撤销/重做、保存、另存或修改入口，不会创建编辑会话、保存会话或恢复稿，也不会写入、重命名或修改原文件。
- PDF 不注册扩展名、不注册命令或文件菜单入口、不加载 PDF 引擎资源；普通点击 PDF 始终进入 Obsidian 原生阅读器。设置页中的 PDF 项只说明原生打开方式。
- 只读预览不渲染宏、不执行嵌入对象脚本、不播放动画、不访问远程字体或远程图片；只渲染文件中内嵌的图片（PNG/JPEG/GIF/WebP）。
- 只读渲染器在打开对应格式时初始化，关闭视图时释放 Blob URL、事件监听、定时器、观察器和 DOM。

### HTML 预览说明

- 预览是静态的：页面的脚本（无论内联还是外部）都不会执行，事件处理属性会被移除，依赖脚本生成内容的页面只会显示源码里本来就有的标记。预览状态栏会在页面含脚本时提示“社区版不执行脚本”。
- 预览显示在一个没有脚本权限、内容安全策略禁止任何脚本源的沙箱框中；页面节点由插件逐个通过安全 DOM 接口构建，文件内容从不作为可执行网页注入。
- 源码始终按原始字节保存，预览只是源码的只读展示，不会写回文件。编辑器提供“源码 / 预览 / 并排”三种视图。

## 安装

将以下三个文件放入 `<库>/.obsidian/plugins/anyview/`：

```text
anyview/
  main.js
  manifest.json
  styles.css
```

不需要也不存在 `assets/` 目录、zip 压缩包、字体或其它外部文件。在 Obsidian 的“第三方插件”中启用 AnyView 即可，断网环境下可以正常启动和打开全部支持的格式。

## 设置与网络行为

插件默认不发起任何网络请求，不包含遥测、统计、云端转换、远程编辑器、AI 服务或自动更新。

- **格式启用开关**：可单独关闭文本、CSV、HTML、DOCX、XLSX、PPTX 的注册；切换后需要重新加载插件。PDF 项仅说明由 Obsidian 原生阅读器打开。
- **自动保存 / 文本自动换行 / 本地恢复稿**：仅用于文本、代码、CSV 与 HTML 等可编辑格式；只读格式不会进入自动保存队列，也不会生成恢复稿。
- **默认嵌入高度**：笔记内嵌入预览的初始高度。
- **允许 HTTPS 静态资源（默认关闭）**：这是插件唯一可能发起网络请求的场景。开启后，仅有用户当前查看的 HTML 页面中声明的 HTTPS 图片、样式表、字体与音视频静态资源会被加载；只允许 HTTPS，请求前校验主机并拒绝 localhost、环回、私有、链路本地、保留地址与单标签主机名，拒绝重定向与凭据；任何脚本都不会执行。远端服务器可以看到这些资源请求和用户的网络地址。DOCX、XLSX、PPTX、PDF 以及其它格式不会请求远程资源。
- 库内 HTML 页面声明的本地静态资源从当前库读取；不会读取插件目录之外的系统文件。

## 体积与限制

- 主脚本 `main.js` 约 0.85 MB（本次构建 854,123 字节，以 `npm run build` 后为准），远低于建议的 8 MB 目标；其中不含任何 WebAssembly 模块、脚本运行时或动态模块加载。
- 只读 Office 预览与静态 HTML 预览都使用打包进主脚本的纯浏览器端 JavaScript 实现，不使用 Office/PDF 编辑引擎、脚本虚拟机、CJK 字体或 `assets/` 目录；压缩包读取使用浏览器原生解压流（备有纯 JavaScript 回退），不加载 WebAssembly 模块，也不启动后台线程。
- 只读文件大小上限：桌面端 64 MB、移动端 32 MB；压缩包解压总量、条目数、单部件大小与图片数量/大小也有独立上限，超限时给出明确提示，不修改原件。
- XLSX 只读预览最多显示桌面端前 1000 行 × 100 列、移动端前 500 行 × 60 列，并提示其余内容未加载；不提供公式重算、编辑、排序筛选、图表编辑或透视表刷新。
- PPTX 只读预览不播放动画与切换效果，不提供母版编辑、形状拖动、文本编辑或导出图片/Markdown。
- 复杂版式、图表、公式、SmartArt 或特殊字体无法完全还原：图表显示为占位标记，缺少的字体按设备字体回退。只读预览定位为“内容查看”，优先保证文本、表格、图片与基础布局正确。
- 损坏、加密、宏格式或超限文件会给出明确的错误提示，不崩溃、不写入原件。
- 移动端兼容：主脚本不依赖原生扩展或 `assets/`，`manifest.json` 中 `isDesktopOnly` 为 `false`；自动化测试在桌面浏览器环境运行，真机上的输入法、触控、旋转与低内存表现仍需人工实测。

## 安全

- 解析 OOXML 包时进行有界读取：检查 ZIP 路径越界、重复路径、条目数与解压总量，检测加密与宏包并拒绝打开。
- 解析不可信 XML 前直接拒绝 `DOCTYPE` / `ENTITY` 声明，不启用外部实体。
- 只读渲染仅通过安全 DOM 接口（`textContent`、`setAttribute` 等）构建界面，不将文件内容注入为可执行 HTML，不使用 `innerHTML`。
- 只读格式不调用文件写入、重命名或自动保存逻辑；打开、浏览、切换、关闭后原文件字节保持不变。
- 视图关闭、插件卸载时清理 Blob URL、定时器、事件监听与渲染容器；社区版不启动任何后台线程。

## 开发与验证

需要 Node.js 24 与 npm。

```bash
npm ci
npm run typecheck
npm test              # 单元测试（含只读 Office 渲染、安全限制与交付检查）
npm run build         # 生成 main.js、manifest.json、styles.css 三文件
npm run build:check   # 在隔离目录构建并与仓库产物逐字节比对，检查三文件交付，并用打包后的只读预览实际打开三种样本
npm run pack          # dist/anyview-<version>/ 三文件交付目录
```

`npm run build` 只生成并复制三个发布文件；配置了 `ANYVIEW_VAULT_PLUGIN_DIR` 或 `.deploy-target` 时会把三个文件复制到测试库的插件目录。仓库中保留了旧完整编辑版的源码与浏览器测试（`npm run test:legacy-browser`），包括旧的网页内联脚本运行时；它们仅供历史开发使用，不被社区版引用或打包，并会为旧版测试页重新生成 `assets/`，不属于社区版的构建与验收流程。

### 开发热重载

```bash
npm ci
npm run dev
```

`npm run dev` 监视 `src/`，每次保存后重新构建，并把三个文件自动复制到 `.deploy-target`（或环境变量 `ANYVIEW_VAULT_PLUGIN_DIR`）指定的测试库插件目录，不需要手动同步。在 Obsidian 中重新加载插件（或使用热重载插件）即可加载新构建。

### 发布新版本

```bash
npm version patch    # 或 minor / major
git push --follow-tags
```

版本命令会同步更新 `manifest.json` 与 `versions.json`（插件版本 → 最低 Obsidian 版本），生成提交并创建**签名标签**（`.npmrc` 开启了 `sign-git-tag`）。本仓库的本地 Git 配置设置了 `tag.gpgSign=false`，因此手动创建轻量标签（`git tag 1.2.3`）照常可用；需要手动创建签名标签时使用 `git tag -s -m "1.2.3" 1.2.3`。

推送标签会触发发布工作流：在全新环境安装依赖、构建并执行 `npm run build:check`（隔离目录重建并逐字节比对、三文件交付检查、打包形态冒烟测试），为三个文件生成构建来源证明，然后创建一个附带 `main.js`、`manifest.json`、`styles.css` 的**草稿** GitHub Release，由维护者核对后发布。

### 项目结构

```text
src/main.ts           插件入口：生命周期、格式注册、命令与菜单
src/core/             基础类型与通用工具：格式判定、字节与文本处理、保存会话与恢复稿
src/host/             标签页视图、设置页、打开入口、库适配与笔记内嵌入
src/embeds/           笔记内的嵌入：容器、链接解析、阅读模式与实时预览
src/formats/          文本、CSV、HTML 的查看与编辑
src/office/           Office 文件：社区版的只读预览在 readonly/
scripts/              构建、交付检查、冒烟测试、打包与第三方声明脚本
tests/                单元测试与测试样本
docs/                 验收记录与实现说明
version-bump.mjs      发布时同步 manifest.json 与 versions.json
```

`src/formats/pdf/`、`src/office/` 中只读预览以外的部分、`src/formats/html/` 中的脚本运行时相关文件以及 `src/workers/` 属于旧完整编辑版，仅供历史开发测试使用：社区版入口不引用，构建不打包。

### 命名

- 插件 ID：`anyview`（发布后必须保持不变）
- 显示名称：`AnyView`

## 许可证与第三方声明

- 验收记录与真机待测清单见 [社区版验收记录](docs/community-edition-acceptance.md)。
- 插件自身代码采用 [MIT License](LICENSE)。
- 打包进 `main.js` 的第三方包及其版本、许可证与许可证文本见 [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md) 和 `licenses/` 目录；它们均为允许再分发与打包的宽松许可证（MIT、BSD、CC0）。
- 不再交付或依赖原完整编辑版的 BetterOffice、EmbedPDF、PDFium、HarfBuzz 编辑引擎、字体资源，以及网页内联脚本运行时（QuickJS）。
