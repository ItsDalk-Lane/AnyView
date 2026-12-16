# AnyView 轻量社区版验收记录

日期：2026-12-16
环境：macOS（darwin 27.2.0 arm64），Node.js 24，无头单元测试与本地构建；**未在 Obsidian 客户端真机上执行**。

## 1. 交付与打包

默认构建命令：`npm run build`（`tsc -noEmit -skipLibCheck` + `esbuild.config.mjs production`）。

Release 目录只包含三个文件：

| 文件 | 字节数 | SHA-256 |
| --- | ---: | --- |
| `main.js` | 854,123 | `c748760b6f10c561096caa389655f680b69db9661cbc3a88f09409f7f0948945` |
| `manifest.json` | 272 | `29f634a8e16b8da17d513b3372732899d191946b9063b5a27e2be001e8a42572` |
| `styles.css` | 20,605 | `477bd18b6ca8d483fe84831d16faadd80cba921ecbf2bfa160eb862b29fcbb7d` |

- `npm run build:check`：在隔离目录重新构建，三个文件与仓库产物逐字节一致，交付检查通过，随后用与正式构建相同补丁打包的只读预览实际打开 DOCX/XLSX/PPTX 各一个样本（冒烟测试）；整包摘要 `55ce56f613674dbe30023e5a58268c5e0b59a12caaca6368aff53ea991628672`。
- `npm run pack`：`dist/anyview-1.0.1/` 只含 `main.js`、`manifest.json`、`styles.css`。
- 默认构建不再生成、也不依赖 `assets/`；仓库中旧的生成资源目录（约 114 MB）已删除，重新构建后不会出现。
- `main.js` 体积 854,123 字节（约 0.85 MB）≤ 8 MB 建议目标，≤ 15 MB 硬性目标。
  - 放弃“网页内联脚本可运行”后，脚本运行时（QuickJS 及其 WebAssembly 核心、沙箱 DOM 实现）整体移出主脚本，体积由 2,270,573 字节降至 854,123 字节。
- `main.js` 静态扫描（命中次数均为 0）：`assets/`、`node_modules/`、`sourceMappingURL`、`127.0.0.1:4173`、本机绝对路径；`@betteroffice`、`@embedpdf`、`pdfium`、`embedpdf`、`harfbuzz`、`NotoSansSC`、`xlsx_wasm_bg`、`zlib-streams.wasm`、`zlib-wasm`、`docxWorker`、`xlsxSessionWorker`、`pptxSessionWorker`、`PdfEditor`、`OfficeEditor`、`quickjs`、`QuickJS`、`linkedom`、`WebAssembly`、`import(`；`eval` 与 `new Function` 同样为 0。
  - `fetch(` 仅 1 处：HTML 远程静态资源加载器的默认实现，只有用户主动开启“允许 HTTPS 静态资源”（默认关闭）后才会被调用。
  - 主脚本中没有任何 WebAssembly 模块、脚本运行时或动态模块加载，也不启动任何后台线程（压缩包读取库已被配置为不使用工作线程）。
  - 唯一形似动态执行的片段是 CSS 解析库的方法调用 `this.Function(…)`（共 6 处，位于产物第 46 行）：它对应 CSS 函数记号（如 `rgb(`）的解析方法，返回语法树节点，不是 JavaScript 构造器，也不执行字符串。安全扫描器按 `Function(` 名称匹配时会把它报为“动态执行”，属误报；依据是该库源码中该方法的定义只读取记号并构建节点。
- `manifest.json`：id `anyview`，名称 `AnyView`，`minAppVersion` `1.15.1`，`isDesktopOnly: false`；描述 109 字符、以句号结尾、无 emoji，只描述实际交付的编辑与只读预览能力。
- 压缩包读取改用依赖库的原生解压流入口（备有纯 JavaScript 回退），不加载 WebAssembly 模块，并配置为不使用工作线程。构建期对该库做两处补丁（`scripts/zip-native-defaults-plugin.mjs`）：把配置表中未使用的默认 WebAssembly/工作线程地址常量置空；把“按宿主登记的地址动态加载压缩编解码模块”的那条 `import` 语句替换为空值——本插件从不登记这类模块，该地址永远是空的，这条路径原本就不可达，替换后产物里不再有任何动态模块加载。交付检查与冒烟测试（`scripts/bundle-smoke.mjs`）对这两点做严格断言。
- 第三方声明：打包进主脚本的运行时依赖共 7 个包（MIT、BSD-2/3、CC0），见 `THIRD-PARTY-NOTICES.md` 与 `licenses/`。

## 2. 自动化检查

| 命令 | 结果 |
| --- | --- |
| `npm run typecheck` | 通过 |
| `npm run lint` | 0 errors（25 条既有风格 warning，均为非本次新增功能的建议性规则） |
| `npm test` | 58 个测试文件，396 项全部通过 |
| `npm run build:check` | 通过，3 个交付文件；打包形态的只读预览成功渲染 3 个样本 |
| `npm run pack` | 通过，3 个交付文件 |
| `npm ci --dry-run` | 锁文件与 `package.json` 一致 |
| 按提交的文件集在全新目录 `npm ci` → 构建 → 交付检查 → 测试（模拟发布工作流） | 通过：551 个包，396 项测试，产物摘要一致 |

新增/更新的重点用例：

- `tests/unit/community-static-html.test.ts`（3 项）
  - 预览、编辑器、格式入口与社区版构建配置都不再引用脚本运行时；编辑器不再提供“重新运行/停止脚本”。
  - 含脚本的页面会提示“社区版不执行脚本”；脚本与事件处理属性只被读取出来，不会留在页面节点或属性中。
  - 预览框没有脚本权限（`sandbox` 不含 `allow-scripts`），内容安全策略为 `default-src 'none'` 与 `script-src 'none'`。
- `tests/unit/office-readonly.test.ts`（7 项）
  - DOCX：段落、标题、列表编号、表格跨列、图片（Blob URL）、页眉页脚；无编辑按钮；预览前后文件 SHA-256 不变。
  - DOCX 错误：损坏、加密、宏、超限文件；`edit` 抛出 `unsupported`；`verify` 拒绝写入。
  - DOCX 安全：文本中的 `<script>` 只作为文本；`DOCTYPE/ENTITY` 在解析前被拒绝；外部图片关系不加载。
  - XLSX：可见工作表切换、共享字符串、公式缓存结果（`20`）、数字/百分比/日期/布尔格式；隐藏工作表不显示；无编辑/保存按钮；文件哈希不变。
  - PPTX：按页渲染文本与图片、`paging.pageCount/page/goTo`、页码跳转夹取、无编辑/保存/撤销/重做按钮、关闭后 DOM 清理与文件哈希不变。
- `tests/unit/community-security.test.ts`（5 项）
  - 设置默认关闭 HTML 远程静态资源，旧版作者设置被移除。
  - Office 格式只读标记、PDF 不注册、不接受扩展名。
  - HTML 远程资源在发请求前拒绝 localhost、回环、私网、链路本地、保留地址、IPv4 映射 IPv6、单标签主机与 HTTP；用户开启后公网 HTTPS 静态资源仍可加载。
  - OLE 加密容器返回 `encrypted` 错误。
- `tests/unit/delivery-check.test.ts`（5 项）
  - 严格三文件交付、摘要稳定性、`assets/` 与多余文件拒绝、manifest 规则、禁用引擎/路径/WebAssembly/脚本运行时标记扫描。
- 既有可编辑格式回归：文本、CSV、HTML 源码编辑与保存、冲突处理、恢复稿、嵌入等原有单元测试继续通过。

## 3. 已部署到测试库

构建按 `.deploy-target` 把三个文件复制到 Scribe 库的插件目录，已核对与仓库产物逐字节一致（哈希同上表）。

- 完整版遗留的 `assets/`（103 个文件，约 109 MB）已于 2026-12-16 经作者确认后删除。插件目录现在只有三个交付文件、设置文件 `data.json` 与系统生成的 `.DS_Store`，与“仅三文件”的安装形态一致；删除后再次核对，三个文件与仓库产物仍逐字节一致。
- `data.json` 中的旧设置键（例如旧版的作者名）会被忽略，插件下次保存设置时自然消失。
- 需要在 Obsidian 中重新加载插件（关闭再开启，或重启应用）才会运行新的主脚本。

## 4. 人工/真机验收清单（尚未执行）

- 干净库仅放 `main.js`、`manifest.json`、`styles.css`，断网启动并启用插件。
- 桌面端与移动端分别打开 TXT/代码/CSV/HTML，确认编辑、保存、冲突、恢复稿与旧版一致。
- 打开含内联脚本的 HTML，确认预览为静态、状态栏提示不执行脚本、源码仍可编辑保存。
- 在文件列表、内链、笔记嵌入、阅读模式、实时预览中打开 DOCX/XLSX/PPTX，确认工具栏无编辑/保存/撤销/重做入口，关闭后无控制台异常。
- 打开 PDF 确认进入 Obsidian 原生阅读器，命令面板与文件菜单无“编辑 PDF”。
- 打开大文件、损坏文件、加密文件，确认提示明确且原件哈希不变。
- 开启/关闭 HTML 远程静态资源设置，分别确认无网络请求与仅请求页面声明的 HTTPS 静态资源。
- 桌面端与移动端输入法、触控、旋转、低内存场景下的交互与释放检查。

## 5. 已知限制

- HTML 预览不执行任何脚本：依赖脚本生成内容的页面只显示源码里本来就有的标记。
- 只读 Office 预览为内容查看，不还原完整版式计算、图表、SmartArt、动画或特殊字体排版；PPTX 不播放动画/切换，图表显示占位标记。
- 旧完整编辑版源码与开发依赖保留在仓库中（仅供历史开发测试，包括 Office/PDF 编辑模块与旧的网页脚本运行时），社区版入口、默认构建和交付产物均不引用或打包它们。旧版浏览器测试套件改名为 `npm run test:legacy-browser`，会为旧完整版测试页重新生成 `assets/`；其中依赖网页脚本运行的用例已不再适用。
- 插件自身许可证按 Obsidian 社区插件的通行做法暂定为 MIT（仓库根目录 `LICENSE`），可由作者改定。

## 6. 发布记录：1.0.1

- 提交：`730bc7f`（社区版改动，304 个文件）与 `98d6056`（版本 1.0.1），均带 SSH 签名；标签 `1.0.1` 是带签名的注释标签，指向 `98d6056`。
- 发布工作流：<https://github.com/ItsDalk-Lane/AnyView/actions/runs/49820652900>，成功，用时 42 秒：全新环境安装依赖 → 构建 → 交付检查与打包形态冒烟测试 → 生成构建来源证明 → 创建 Release。
- Release：<https://github.com/ItsDalk-Lane/AnyView/releases/tag/1.0.1>，2026-12-16 14:34 UTC 由草稿发布为正式版，标记为 Latest；附件恰为 `main.js`、`manifest.json`、`styles.css`。
- 附件核对：从 Release 下载三个附件，与本机构建逐字节一致（哈希同第 1 节表）；不登录直接下载主脚本同样一致。云端构建与本机构建逐字节相同。
- 来源证明：工作流为三个文件生成了同一条构建来源证明，记录的构建者是本仓库的发布工作流（标签 `1.0.1`），带有证书、时间戳与透明日志记录。
- 安全审计：推送前（`scan-2026-12-16T14-23-02.385Z-a19ae34f444d`）与发布后（`scan-2026-12-16T14-35-30.608Z-718e76834e5f`）各在完整代码树上做一次深度静态审计，均为 0 项发现，依赖风险 0 个受影响的包。审计范围是静态分析，不含运行时检测。提交与推送前的即时扫描两次因扫描器错误（`scanner_enobufs`）未得到完整结论，以完整审计为准。
- 发布时第 4 节的真机验收清单尚未执行；作者知悉后决定发布。
- 未入库：`docs/testing/`（旧完整版的测试证据，截图含测试库的文件夹与笔记名）经作者决定保留在本机并加入忽略列表。
- 发布后已把 1.0.1 的三个文件复制到测试库的插件目录，与仓库产物逐字节一致；在 Obsidian 中重新加载插件后生效。
