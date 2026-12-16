# 07　打包离线 Office 引擎并检查文件保真

[总入口](README.md) · [保存约定](03-save.md) · [下一章](08-docx.md)

先实现一个最小的 DOCX、XLSX、PPTX 打开与导出实验，再做工具栏。Office 文件使用 OOXML，即把正文、样式、图片等多个部件和它们的关系打包进一个 ZIP 文件的标准。只有新建的同格式文件能在其他软件中正确重开，并且未修改的内容得到保留，才进入自动覆盖测试。

## 07.1　确定版本与可编译入口

本手册选择 [BetterOffice](https://github.com/openooxml/betteroffice) 的浏览器编辑器。它用 WebAssembly 在设备上运行编译好的文档引擎，React 提供编辑界面。以下是编写时对照过实际发布包的版本，锁定它们可避免照抄开发分支里尚未发布的 API。

```sh
npm install --save-exact react@19.3.1 react-dom@19.3.1 \
  @betteroffice/docx@0.6.1 @betteroffice/docx-react@0.6.1 \
  @betteroffice/xlsx@0.6.1 @betteroffice/xlsx-react@0.6.1 \
  @betteroffice/pptx@0.6.1 @betteroffice/pptx-react@0.6.1 \
  @betteroffice/fonts@0.5.0 @betteroffice/fonts-latin@0.5.0 \
  @betteroffice/fonts-cjk@0.5.0 @zip.js/zip.js@2.27.0
npm install -D --save-exact @types/react@19 @types/react-dom@19
```

1. 将 TypeScript 的模块查找方式设置为 `"moduleResolution": "bundler"`，保留 `"module": "ESNext"`，增加 `"jsx": "react-jsx"`、`"src/**/*.tsx"`。让 ESLint 同样检查 TSX。继续输出宿主需要的 CommonJS 主入口，浏览器平台构建。不要打包第二份 Obsidian 或宿主 CodeMirror。
2. 先创建独立浏览器测试入口。三种编辑器用有明确高度的独立根节点挂载，只有 DOCX 需要额外导入 `@betteroffice/docx-react/styles.css`。用构建脚本把这份 CSS 隔离到编辑区域，例如单独导入为文本，注入专有 ShadowRoot 或作用域限定后的样式文件。测试弹出菜单、工具提示、输入法、跨窗口和字体能否正常使用。防止宿主样式污染文档，也防止文档工具栏覆盖笔记。
3. 先在加载任何文档之前关闭网络字体。`@betteroffice/fonts@0.5.0` 的配置类型只接受地址和超时等字段。DOCX 的远程字体还有单独开关，XLSX 需要传组件参数。PPTX 传入本地字体字节或本地字库描述，检查 Worker 中也使用离线配置。断网与联网抓取请求两种场景都要零远程请求，不能只靠断网时页面看似正常。

下列片段用于对接编辑器。`wire` 代表宿主提供的五个回调，分别记录版本、进入统一保存队列、注册导出函数、处理错误与释放失效实例。每个文件的输入字节对象在一次挂载期间保持同一引用。渲染次数变化不能重复加载文档。

```tsx
import { configureFontCdn } from '@betteroffice/fonts'
import { setRemoteFontProvider } from '@betteroffice/docx'
import { DocxEditor, type DocxEditorRef } from '@betteroffice/docx-react'
import { XlsxEditor, type XlsxAsyncEditorApi } from '@betteroffice/xlsx-react'
import { PptxEditor, type PptxAsyncEditorApi } from '@betteroffice/pptx-react'

configureFontCdn({ baseUrl: false })
setRemoteFontProvider('off')

type Wire = {
    changed(): void
    save(): Promise<void>
    useExporter(fn: () => Promise<Uint8Array>): void
    fail(error: unknown): void
    expired(): boolean
}

export function officePanel(kind: 'docx' | 'xlsx' | 'pptx', bytes: Uint8Array,
                            readOnly: boolean, wire: Wire) {
    const shared = {
        readOnly, showToolbar: !readOnly, downloadOnSave: false,
        onError: (e: unknown) => wire.fail(e),
        onDocumentChange: () => {
            if (!readOnly && !wire.expired()) wire.changed()
        },
        onSaveRequest: async () => {
            if (!readOnly && !wire.expired()) await wire.save()
            return false
        },
    }
    if (kind === 'docx') return <DocxEditor {...shared} documentBuffer={bytes}
        mode={readOnly ? 'viewing' : 'editing'}
        onReady={(api: DocxEditorRef) => {
            if (readOnly || wire.expired()) return
            wire.useExporter(async () => {
                await api.flushPendingInput()
                const data = await api.save()
                if (!data) throw new Error('DOCX_EXPORT_FAILED')
                return new Uint8Array(data)
            })
        }} />
    if (kind === 'xlsx') return <XlsxEditor {...shared} file={bytes} remoteFonts="off"
        onReady={(api: XlsxAsyncEditorApi) => {
            if (readOnly || wire.expired()) return
            wire.useExporter(async () => { await api.whenHydrated(); return api.save() })
        }} />
    return <PptxEditor {...shared} file={bytes} fonts={[]}
        onReady={(api: PptxAsyncEditorApi) => {
            if (!readOnly && !wire.expired()) wire.useExporter(() => api.save())
        }} />
}
```

示例中演示文稿的空字体数组只适合接口连通测试，实际交付传已加载的本地字体。给每个组件的就绪事件另挂初始化状态同步，禁止将初次展示、切换文档和重载版本当作用户编辑。`wire.changed` 先比较引擎版本和初始化标记。导出返回后仍按第 03 章校验会话身份。不要再用 `onSave` 写一次，部分组件的主动导出也会触发这个回调。关闭时调用 React 根的 `unmount()`，撤销登记并丢弃旧回调。

## 07.2　打包真正用到的后台线程、字体和二进制

当前构建只交付三个文件。直接导入组件可以编译，却不保证内部的相对资源地址在 Obsidian 可用。先做一个能从隔离产物启动的打包实验。

1. 扫描实际安装包。三个 Worker 入口分别是 `docxWorker.mjs`、`xlsxSessionWorker.mjs`、`pptxSessionWorker.mjs`。扫描它们和各自依赖里所有 `new URL(相对路径, import.meta.url)`，列出 `.wasm`、字体包、压缩字体、字库解码器和动态模块。不要写死带构建散列的文件名。以包名和包内路径组合为资源键，记录字节数与摘要。
2. 用一个 esbuild 构建插件仅处理这几个固定依赖。先单独构建浏览器 Worker，`bundle: true`、`platform: 'browser'`、`write: false`、关闭拆包。用 TypeScript 语法树找到以上静态 URL 表达式，按位置从后向前替换为等价的 `new URL(assetUrl(key))`。Worker 入口也这样处理。遇到未知资源、路径逃出依赖目录或残留未解析的导入就使构建失败。不要编辑安装目录的文件。
3. 避免把大字库分别复制进三个线程。构建时把资源去重后作为压缩数据放入主包，输出清单。运行时按格式和实际字形解压，用合适 MIME 创建临时 Blob 地址。Worker 脚本前加构建器生成的固定初始化段，内含该线程已准备的资源地址表和同步查表函数，再把后台代码做成 JavaScript Blob。主线程和后台线程不共享普通全局变量。若字库按需请求同步地址，先为其提供已准备的本地清单或改用包的异步字体提供器。禁止回退到公共 CDN。
4. 区分二进制、字体、脚本和 CSS。WebAssembly 使用 `application/wasm`，线程使用 `text/javascript`，Worker 启动方式保留库所要求的模块类型。使用者都卸载后再释放共享 URL。每次开发重建同时生成资源，禁止靠开发服务器在运行期供给资产。浏览器加载不需要也不得调用 Node 或 Electron。
5. 若单一脚本在手机上解析时内存过高，改做完整离线安装包。把纯字体、WASM 等二进制分开存到插件自己的资源目录，构建时固定摘要和版本，安装时整体复制，运行时从已校验的插件目录读取并按需创建 Blob。主入口中保留受信代码，禁止远程下载执行。必须同步修改部署、发布工作流、校验脚本和安装说明。Obsidian 的[标准插件安装](https://github.com/obsidianmd/obsidian-releases/blob/master/README.md)只自动取主脚本、清单和可选样式，不能把额外资产假装成已自动安装。两种交付方式都必须能离线工作。
6. 在真实 WebView 检测 Worker、WebAssembly、Blob URL 和 `OffscreenCanvas`。最后一项让后台线程能绘制画面。若设备缺少必需能力，先验证同版本的本地同步核心加主线程绘制是否可用，分段调度、让出界面线程。不能静默降为仅阅读并标记移动编辑已通过。某设备无法达到要求时保留失败项及复现条件。

## 07.3　为读写建立独立的结构检查

使用 [zip.js](https://github.com/gildas-lormeau/zip.js) 与 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) 的封装和标记规则。归档检查运行在可终止的后台任务中。

1. 不信任扩展名。校验 ZIP 目录、`[Content_Types].xml` 和 `_rels/.rels`，从根关系找到实际主部件并核对类型。区分加密容器、损坏文件、宏格式和受保护区域。未知或不可编辑的文件复用兼容性面板。禁止执行宏、链接外部模板、刷新远端数据或启动嵌入对象。
2. 在解压前拒绝重复的规范路径、逃出包根的路径和超额条目。初始上限为 8,000 项，桌面解压合计 256 MiB，手机 80 MiB。逐项用受限 `WritableStream` 累计实际字节并启用CRC 完整性校验，超出即中断。限制 XML 深度、图像解码像素与处理时间。关闭 ZIP 读取器。不得先无界解压再判断。
3. 对每个部件记录内容类型、解压字节摘要、关系及是否可理解。关系文件的目标相对所属部件解析，例如 `word/_rels/document.xml.rels` 中的 `media/a.png` 指向 `word/media/a.png`。允许包内合法的上级目录引用。用命名空间 URI 识别节点，不依靠固定前缀。拒绝 DTD、实体声明和解析错误。
4. 每类操作声明预期改变哪些内容。例如修改正文文字可影响正文、相应修订和修改时间，不能删掉页眉图片。导出后重新开包，逐个检查关系目标、内容类型、内容数量、未涉部件摘要与语义。压缩顺序、XML 属性顺序和关系编号可能改变，比较关系的类型与实际目标。未知部件保持解压后的原始字节。签名文档不得普通写回。
5. 使用全新引擎或独立工具重开候选，检查用户实际修改的段落、图表、单元格、对象和样式。把差异分为预期变化、可证明等价、未解释和损坏。仅前两类可通过。表面能打开但丢了未知内容时，明确指出丢失部件并限制另存。

## 07.4　补足引擎没有的操作

下三章中部分高级功能需要补充实现。按本流程实现每一个缺口，禁止想当然调用不存在的 API。

1. 先查当前安装的类型声明与命令表，再用小样本实测内置界面。记录“可读、可改、可导出、可复读”。已有功能直接复用。只显示或只保留的功能继续以下步骤。
2. 用本地参考软件制作只相差一个动作的前后两个样本。对照解压后的部件、关系、标识符和缓存，把最小有效结构作为受控模板和测试预期。模板只放自行构造的开放样本，清除个人信息与外部引用。
3. 建立额外操作事务。等待输入结束，临时阻止并发编辑与保存，取得当前模型导出的基线 A 和选择位置，在副本 B 上用命名空间感知的 XML 操作修改相关节点。新部件分配未占用路径、关系 ID 和内容类型。删除时检查仍被引用的资源。禁止正则替换整份 XML。
4. 检查 B、重新挂载、恢复选区并验证结果。失败则保持 A 和原编辑器。成功才登记一个历史操作。若基础编辑器不绘制这个对象，按实际文件模型提供插件绘制层及选中、调整和属性面板。禁止只在插件设置里记一份效果。
5. 后续保存时按真实对象标识和关系重新应用受控修改，防止引擎再次导出时丢弃。遇到同一对象被双方改动则报告冲突。撤销顺序以插件统一操作时间为准，先撤销当前引擎内操作，再越过重载边界恢复 A。用内存受限的快照与差分保留必要历史。
6. 每项都做“原始 → 编辑 → 保存 → 重开 → 再改无关文字 → 再保存 → 独立复核”。第二次保存后高级对象仍能继续编辑才通过。

## 07.5　验收 O01–O05

对三种格式各做一次下列测试。记录桌面、iOS 与 Android 的首屏时间、首次可编辑时间、峰值内存和包体大小。首次可编辑以输入、撤销并成功导出为准。

- **O01**　从隔离产物离线冷启动，删除测试用 Worker 后能明确指出缺失的资源，补齐后重开成功。
- **O02**　带网和断网各测一次中英文混排与中文输入。没有远程字体请求，缺字时显示真实替代情况。
- **O03**　浏览后直接关闭，文件写入为零。做一次真实编辑、导出、重开，候选只含预期的语义差异。
- **O04**　损坏关系和超限压缩包分别能够被拒绝，原文件未改变。
- **O05**　有未知部件的样本经过两轮保存仍保留其字节。若未能保留，验证限制另存和差异提示，同时登记对应的保真缺口。
