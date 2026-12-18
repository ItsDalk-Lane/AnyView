# 02　从文件列表和链接打开

[总入口](README.md) · [上一步](01-setup.md) · [下一章](03-save.md)

先完成一种格式从点击到关闭的最短路径。只注册已实现或正在开发并明确显示状态的格式。最终登记以下清单。

## 02.1　一个入口识别全部格式

| 处理方式 | 小写扩展名，不带点 |
| --- | --- |
| 纯文本 | `txt log` |
| 代码，仍走普通文本 | `js jsx mjs cjs ts tsx py pyw java c h cpp hpp cc cs go rs rb php swift kt kts scala lua r dart sh bash zsh fish ps1 bat cmd sql css scss less vue svelte json jsonc xml yaml yml toml ini conf` |
| 网页 | `html htm` |
| 表格 | `csv`、`xlsx` 分别处理 |
| 文字和演示 | `docx`、`pptx` 分别处理 |
| PDF | `pdf` 只登记能力，跳过默认扩展名注册 |

1. 用一张映射表生成格式识别、设置清单、菜单可用性和嵌入匹配。仅对最后一个扩展名转小写。保留路径大小写和全部中文。不要抢占 Markdown、Canvas、图片等已有格式。不要访问库配置目录或库外文件。检查 `TExternalFile`，它也会通过普通文件的类型检查。
2. 启动先加载并校验设置，再注册文件视图，最后逐个注册可用扩展名。单项调用失败要记录该项冲突并继续其他项，不能移除其他插件的注册。提供文件菜单兜底。用户停用某格式时保存偏好并说明需要重新加载插件，避免使用内部注册表强行解绑。
3. 一个文件视图继承 `EditableFileView`，由宿主管理当前文件、导航记录和改名。格式库自管模型。统一按字节读取，避免另一个文本基类再启动一套自动保存。开发初期仅让 TXT 显示原文。临时状态不能进入最终验收。
4. 普通点击、双链 `[[资料/项目.docx]]`、别名和标准 Markdown 链接沿用 Obsidian 路由。不要全局拦截点击。菜单和“在新标签页编辑”才显式创建新标签。无法看到未注册格式时检查“文件与链接”里的全部文件类型显示选项，不能擅自修改用户设置。
5. 默认 PDF 路由仍打开原生阅读器。文件菜单、活动 PDF 的命令面板和插件提供的文件操作入口都能打开自有编辑页。使用范围检查过的目标页，未给页码时从第一页进入。原生阅读器当前滚动页无法从公开 API 获取时，保留原标签页并提供手动跳页。不要猜内部对象名。

实施接口示意。片段中的工厂、清单和消息处理是需自己实现的胶合代码，不能原样当作独立程序。

```ts
const viewType = 'anyview-file'
this.registerView(viewType, leaf => new AnyViewFileView(leaf, services))
for (const ext of enabledExtensions) {
    if (ext === 'pdf') continue
    try {
        this.registerExtensions([ext], viewType)
    } catch (error) {
        services.reportRegistrationFailure(ext, error)
    }
}
```

显式编辑走下列路径。目标先经过 `vault.getFileByPath(file.path) === file`、格式与库内检查。文件菜单由 `registerEvent(workspace.on('file-menu', ...))` 绑定。命令用 `checkCallback`，检查阶段只判断是否可用。

```ts
const leaf = app.workspace.getLeaf('tab')
await leaf.setViewState({
    type: 'anyview-file',
    active: true,
    state: { file: file.path, mode: 'edit', page: targetPage },
})
await app.workspace.revealLeaf(leaf)
```

### 第一次接入的可编译样例

下面是一份独立的最小入口，适合从仓库骨架开始验证文件列表、链接和快速切页。如果已有实现，把对应逻辑接入现有代码，不要整份覆盖。它只为小型 UTF-8 样本验证读取和卸载。通过 B01、B02 后，把读取和展示移入公共会话与格式处理器，再引入上方多格式登记，移除样例的单独注册。

```ts
import { EditableFileView, Plugin, TExternalFile, TFile } from 'obsidian'

const TYPE = 'anyview-file'

class FirstFileView extends EditableFileView {
    private epoch = 0

    override getViewType() { return TYPE }

    override canAcceptExtension(ext: string) {
        return ext.toLowerCase() === 'txt'
    }

    override async onLoadFile(file: TFile) {
        const run = ++this.epoch
        const host = this.contentEl
        host.empty()
        if (file instanceof TExternalFile || this.app.vault.getFileByPath(file.path) !== file) {
            host.createEl('p', { text: '仅支持当前库内文件' })
            return
        }
        const status = host.createEl('p', { text: '正在读取' })
        try {
            const bytes = await this.app.vault.readBinary(file)
            if (run !== this.epoch || this.file !== file) return
            const body = new TextDecoder('utf-8', { fatal: true }).decode(bytes)
            status.remove()
            host.createEl('pre', { text: body })
        } catch {
            if (run === this.epoch) status.setText('读取失败，请检查文件或编码')
        }
    }

    override async onUnloadFile(file: TFile) {
        this.epoch++
        this.contentEl.empty()
        await super.onUnloadFile(file)
    }

    protected override async onClose() {
        this.epoch++
        this.contentEl.empty()
        await super.onClose()
    }
}

export default class AnyViewPlugin extends Plugin {
    override onload() {
        this.registerView(TYPE, leaf => new FirstFileView(leaf))
        this.registerExtensions(['txt'], TYPE)
    }
}
```

在没有其他 TXT 处理插件的测试库重新加载，再点击 `中文.txt`。若文字不出现，先检查是否使用了本次构建产物、扩展名是否已被占用、宿主传入的文件是否属于当前库。不要尝试直接调用宿主私有的文件注册表。

## 02.2　文件视图的时序

1. 在 `getViewType` 返回已注册的标识。在 `canAcceptExtension` 对照表判断，PDF 允许这个视图显式处理。不要要求同一扩展名在全局重新注册。
2. `onOpen` 调用父实现后，在 `contentEl` 下创建唯一根节点、按需提示条容器与内容区；不创建顶部操作栏、内容区标题或状态区。头部路径、可改名标题与 ⋯ 菜单完全交给宿主：视图类不得声明与宿主基类同名的 `titleEl` 字段，`getDisplayText` 返回不带扩展名的文件名（basename），标签图标只在主区用 CSS 隐藏（侧栏与堆叠标签仍需要 `getIcon`）。界面节点用所在窗口的 `ownerDocument` 创建。独立窗口和手机不能假定只有一个全局窗口。
3. `setState` 先暂存合法模式、页码和缩放，再等待父实现读取文件。`onLoadFile` 只负责开启新任务、请求快照、决定是否获得编辑权、挂载处理器。有些恢复路径会重复调用，按“文件身份＋代号”去重。`getState` 合并父状态，只存文件路径和可序列化的显示偏好，不存正文与未保存草稿。
4. 文件变化通过库的 `modify / rename / delete` 事件进入统一协调器。改名保持同一身份并更新草稿索引和订阅；头部标题由宿主自己跟随文件名，插件不写标题、不提示“已改名”。父目录改名要同步后代。扩展名换成其他类型时，先保留修改，停止旧格式写入，再请求重新打开。删除后显示文件已移除，禁止普通自动保存重建原路径。历史版本叠加出的重复扩展名（如 `a.txt.txt.txt`）由“修复重复扩展名”命令列出清单、经用户确认后改名。
5. `onUnloadFile` 和 `onClose` 共用幂等清理流程。先停止输入、冻结本次会话、移交保存和恢复，再卸载渲染器。等待需要的父实现。插件卸载时清除自己创建的订阅、后台线程和临时地址，不强拆全部标签页。宿主退出不保证等待异步善后，恢复不能依赖最后一刻的回调。

## 02.3　做一套能在手机操作的界面

- 正文区只有内容：无工具条、无标题、无上下描边、无底部状态行。头部右侧只留一个原生动作图标：文本为阅读/编辑切换（编辑态 `book-open`、预览态 `pencil`），CSV 为网格/源码（`code`/`table`），HTML 为源码/预览（`eye`/`code`），只读格式为灰色 `lock`。图标用 `title` 而非 `aria-label` 标注，避免宿主把 `aria-label` 显示成悬停气泡。
- 撤销、重做、保存走编辑器内快捷键（⌘Z / ⇧⌘Z / ⌘S）与插件命令；查找 ⌘F、替换 ⌥⌘F 打开浮层面板，Esc 关闭。另存、恢复记录、重新加载、编码、自动换行、筛选、标题行、源码视图、并排、查看诊断、兼容性说明并入宿主的 ⋯ 菜单（覆写 `onPaneMenu`，AnyView 项在上段，宿主原生项在下段）。
- 状态文字分流：成功类（已保存、已改名）静默；进行中（正在读取、装载引擎）为内容区中央的淡色加载指示；需要决定（版本冲突、编码只能读、恢复稿待处理、文件在另一标签编辑、排序待写入、引擎失败、资源被拦截）为正文顶部细提示条，带操作按钮，处理后消失；偶发错误用 Notice。行列、行数、编码、页码等移到窗口右下角状态栏（`addStatusBarItem`，监听 `active-leaf-change`，只在 AnyView 标签激活时显示）；关闭自动保存且有改动时多一项“● 未保存”。手机无状态栏时，行列信息在 ⋯ 菜单“文件信息”里查看。
- 小于 600 CSS 像素时触控区域建议至少 44×44 CSS 像素。弹层避开软键盘与安全区域。提示条使用 `role="alert"`，状态栏使用 `aria-live="polite"`，错误不能一闪而过。文本与网格内容可独立滚动。深浅主题使用宿主变量，纸张保留文档自身颜色。文本字号跟随 `--font-text-size`（⌘+/⌘− 调整），不再单独做字号滑块；开启可读行宽时正文跟随 `--file-line-width` 居中。
- 初始设置仅含启用格式、自动保存、文本换行、默认嵌入高度、HTTPS 静态资源开关、恢复记录管理。用 `PluginSettingTab.getSettingDefinitions` 提供声明式设置，`loadData/saveData` 只存版本化、经过范围校验的配置。不要把文档字节存进配置。保存设置也要顺序执行。
- 在焦点属于自有编辑器时处理常用保存与撤销快捷键。优先让引擎处理并接收保存请求。若宿主已处理同一次事件就不再执行。不要注册全应用默认快捷键。手机用可见按钮覆盖相同操作。

## 02.4　验收 B01–B05

- **B01**　从文件列表、两种链接和文件菜单打开带空格及中文的样本，标题与正文匹配。
- **B02**　快速切换 A→B，让 A 故意晚返回，只显示 B。切到另一个窗口再回来，显示和关闭均正常。
- **B03**　对同名不同目录的文件分别开页，移动父目录后仍指向正确文件。
- **B04**　模拟某一类型注册失败，其他类型仍可打开，原生 PDF、Markdown、图片行为不变。
- **B05**　同一窗口并排打开 `x.md` 与 `x.txt`：标签、头部、正文边距与字体肉眼一致；`.txt` 标签无图标、无扩展名。点头部标题改名 3 次，文件名始终只有一个扩展名。正文区除内容外无任何工具条、标题、描边、状态行；只有冲突等需要决定的情况才出现提示条。⌘F / ⌥⌘F / ⌘S / ⌘Z 全部可用；⋯ 菜单包含原“更多”的全部功能。深色主题与手机（无状态栏时行列信息在 ⋯ 菜单“文件信息”里）表现正常。

参考 [文件视图与插件 API](https://github.com/obsidianmd/obsidian-api/blob/master/obsidian.d.ts)、[视图生命周期](https://github.com/obsidianmd/obsidian-developer-docs/blob/main/en/Plugins/User%20interface/Views.md) 与 [插件开发指南](https://github.com/obsidianmd/obsidian-developer-docs/blob/main/en/Plugins/Releasing/Plugin%20guidelines.md)。
