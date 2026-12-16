# 00　先约定数据怎样流动

[总入口](README.md) · [下一章](01-setup.md)

每个格式都完成相同的四件事。读取原始字节，从字节建立可操作的文档模型，导出候选文件，验证候选文件。把文件写回笔记库的权限集中给一处。这样内嵌预览、工具栏的保存按钮和自动保存不会争着写同一份文件。

## 00.1　分清四种对象

| 对象 | 生命周期 | 可以做什么 | 不能做什么 |
| --- | --- | --- | --- |
| 文件记录 | 库内一个真实文件，改名时保持身份 | 提供当前路径、原件摘要、最近验证版本 | 用路径替代身份，误把同名新文件认成旧文件 |
| 编辑会话 | 从开始编辑到安全关闭 | 持有未保存的模型、版本、历史和恢复信息 | 保存过一次就销毁撤销历史 |
| 显示实例 | 一个标签页或一个笔记内嵌块 | 自己记页码、缩放、滚动、选区，按需释放资源 | 把界面状态写入用户文档，沿用上一个文件的历史 |
| 保存协调器 | 一个库内的插件实例 | 串行写入、比较基线、备份、回读、处理冲突 | 让格式库、预览或备用下载按钮直接覆写原件 |

“摘要”是对完整字节计算出的 SHA-256 指纹，用于检测变化。相同大小和修改时间不能证明内容相同。“版本”是一次编辑会话中的递增数字，撤销、重做也是新版本，不能倒退。它和 Office 自己的版本字符串分开维护。

```text
列表 / 普通链接 / 文件菜单 → 宿主文件视图 → 格式判定 → 读取快照
                                                       ├─ 编辑会话 → 导出候选 → 验证 → 保存协调器
笔记阅读 / 实时预览  ────────→ 只读容器 → 已保存快照 ────┘                         │
                                     ↑────── 保存成功或外部文件变化通知 ───────────┘
```

同一文件只允许一个可写会话。第二个标签页可看已保存版本，提供“返回编辑页”。同一标签里的源码和预览共享当前草稿。笔记内仅订阅已成功保存的版本。切换笔记、滚动和翻页都不能触发写入。

## 00.2　固定代码边界

以下路径从仓库根目录算起。目录按阶段创建，禁止提前生成一堆空处理器。

```text
src/main.ts                       插件装配与注册
src/host/{view,open,settings}.ts  对接 Obsidian 文件、命令和设置
src/core/{contracts,formats}.ts   数据类型、格式登记与能力查询
src/core/{session,save,draft}.ts   编辑权、写入队列与恢复
src/core/{bytes,text}.ts          摘要、编码、换行、字节检查
src/formats/{text,csv,html}/      每种格式的读取、界面、导出、复读检查
src/office/                       引擎挂载、资源、压缩包与关系检查
src/formats/{docx,xlsx,pptx,pdf}/ 各格式独有的操作
src/embeds/                       阅读模式、实时预览与共用只读容器
src/workers/                      隔离执行和大文件处理
scripts/                          构建、样本、测试与发布检查，允许 Node.js
tests/{unit,fixtures,browser}/    逻辑测试、合成样本、浏览器交互
styles.css                        交付样式，所有宿主规则限于本插件
```

数据和算法层不导入 Obsidian。只有宿主适配层持有库文件对象和写入能力。将以下接口放进公共类型文件。具体实现可增加字段，保留语义与单向依赖。

```ts
export type Format = 'text' | 'html' | 'csv' | 'docx' | 'xlsx' | 'pptx' | 'pdf'
export type Mode = 'edit' | 'preview' | 'embed'
export type Snapshot = {
    id: string
    path: string
    format: Format
    bytes: Uint8Array
    hash: string
}
export type Candidate = {
    revision: number
    bytes: Uint8Array
    changedParts: readonly string[]
}
export type Verdict =
    | { kind: 'safe' }
    | { kind: 'copy-only' | 'invalid'; reasons: string[] }
export interface Display {
    dispose(): void
    resize(): void
}
export interface EditSession extends Display {
    flushInput(): Promise<void>
    revision(): number
    serialize(): Promise<Candidate>
    undo(): Promise<void>
    redo(): Promise<void>
}
export interface Context {
    host: HTMLElement
    signal: AbortSignal
    warn(message: string): void
}
export interface Handler {
    preview(file: Snapshot, ctx: Context, mode: 'embed' | 'preview'): Promise<Display>
    edit(file: Snapshot, ctx: Context, changed: () => void): Promise<EditSession>
    verify(base: Snapshot, next: Candidate): Promise<Verdict>
}
```

实现细则如下。

1. 已保存快照一旦发布不得修改。传给可能取得缓冲区所有权的后台线程之前复制所需范围。写回只取有效字节，可用 `Uint8Array.from(bytes).buffer`，避免子视图携带相邻数据。
2. 编辑器在一次有效操作提交后通知变更。加载、光标、选择、分页、缩放和预览运行都不算编辑。导出必须注明实际捕获的版本，验证还需要该版本的操作记录。把操作记录与候选对象绑定，验证期间不读取变化中的界面。
3. 每次挂载都新建取消信号和递增代号。读取、引擎初始化和渲染完成后都核对代号。旧任务即使不能取消，也只能释放自身结果。销毁函数允许重复调用。关闭文件时先移交未保存工作，再销毁编辑器。
4. 预览拿不到写入、另存、执行命令和全库查找能力。HTML 所需的本地静态资源由宿主在构建页面前按清单准备，脚本没有按路径读取接口。
5. 每个处理器返回三种校验结果。通过才允许覆盖，能生成合法文件但保真存疑时允许用户知情后另存，损坏或无法复读时仅保留恢复信息。新增格式必须先有测试，再向用户开放。

## 00.3　统一界面状态

| 状态 | 用户看到什么 | 可以执行什么 |
| --- | --- | --- |
| 正在读取或初始化 | 文件名与当前步骤，超过 300 毫秒出现进度提示 | 取消，切换文件 |
| 已保存 | 文件名、格式、预览或编辑状态 | 编辑、预览、另存 |
| 有改动或正在保存 | 显示真实状态，输入继续 | 再次保存汇入同一队列 |
| 已保存恢复稿 | 明示原件未更新及具体原因 | 比较、另存、恢复 |
| 版本冲突 | 原件已变化，本地改动仍保留 | 看差异、另存、放弃本地并重载 |
| 只读或部分支持 | 说明受限对象、位置和可行操作 | 安全浏览，返回可写页，必要时导出副本 |
| 读取或保存失败 | 短原因与可用动作 | 重试、恢复、复制可提取文字，禁止伪报成功 |

错误要有稳定类别。至少区分文件不存在、无权限、格式不符、已加密、资源超限、引擎不可用、冲突、导出失败、验证失败、写入失败、回读不一致。测试按类别断言，界面用中文说明。调试日志只保留阶段、错误类别、耗时和大小区间，避免写入正文、绝对路径、密码或资源查询串。

**本章检查**　让实现 AI 先用自己的话说明谁能写文件、输入法组合中按保存会怎样、过期加载结果如何处理。回答不出来时重读本章和 [03 章](03-save.md)。下一步去搭测试环境。
