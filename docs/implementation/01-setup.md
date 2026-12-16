# 01　建立不会碰到个人笔记的测试环境

[总入口](README.md) · [公共约定](00-contracts.md) · [下一章](02-host.md)

本章先让测试和构建可重复。产出包括样本、测试入口、隔离构建与基线记录。不要开局就安装全部文档引擎。

## 01.1　核对仓库并建立基线

1. 在仓库根运行下方命令。记录已有改动，保留其他人的工作和工作区私有文件。仓库说明写 Node.js 18 起，本手册的测试工具链选用与发布工作流相同的 Node.js 24，优先 24.16 或更新的 24.x。它只用于开发。
2. 在新检出目录使用 `npm ci`。已有工作目录先用 `npm ls --depth=0` 确认依赖齐全。缺失或锁文件漂移时记录原因后修复，避免顺带升级所有包。
3. 身份保持 `anyview`、名称 `AnyView`、最低 Obsidian `1.15.1`、允许移动端。当前锁文件的开发类型是 `1.16.0`。代码提示能通过不保证老版本可运行，按[变更记录](https://github.com/obsidianmd/obsidian-api/blob/master/CHANGELOG.md)核对新增接口。

```sh
git status --short --branch
git rev-parse --short HEAD
node --version
npm --version
npm ls --depth=0
node -p "require('./node_modules/obsidian/package.json').version"
./node_modules/.bin/tsc --noEmit --skipLibCheck
npm run lint
```

当前构建在成功后自动复制文件。环境变量优先于仓库里被忽略的 `.deploy-target`。把变量设成空串仍会读那个文件。第一次验证在 macOS 或 Linux 使用下列子进程，避免污染之后的终端。Windows 用 Node 脚本完成同样的临时目录创建、环境变量传递和逐文件比较。

```sh
(
  set -eu
  target="$(mktemp -d)"
  test -n "$target"
  ANYVIEW_VAULT_PLUGIN_DIR="$target" npm run build
  for file in main.js manifest.json styles.css; do
    cmp "$file" "$target/$file"
  done
  printf '隔离产物目录 %s\n' "$target"
)
```

要检查复制结果，因为现有构建会捕获部署错误并打印日志，构建进程的返回值不能单独证明复制成功。监听开发模式也必须显式指定专门测试库的插件目录。禁止把用户的真实库复制成测试数据。

## 01.2　建立四条可以执行的检查

在依赖清单添加脚本，更新锁文件。保留原开发、构建、发版与代码检查脚本。

```sh
npm install --save-dev --save-exact vitest@5.1.2 @playwright/test@1.66.0
```

| 新命令 | 脚本内容或实现步骤 | 第一条通过条件 |
| --- | --- | --- |
| `npm run typecheck` | `tsc --noEmit --skipLibCheck` | 严格选项和数组越界检查保留 |
| `npm test` | `vitest run tests/unit` | 用下方样例证明比较字节的规则正确，禁止空测试通过 |
| `npm run test:browser` | `playwright test tests/browser` | 用独立页面加载真实控件，按键、聚焦、销毁，检查未处理异常 |
| `npm run build:check` | `node scripts/build-check.mjs` | 和上面隔离构建等价，任一比对失败返回非零 |

隔离脚本用 `mkdtemp(join(tmpdir(), 'anyview-'))`，将新路径写入子进程环境。用 `process.execPath` 启动 `process.env.npm_execpath` 指向的 npm，参数为 `['run','build']`。显式检查启动错误、信号与退出码。只清理这次脚本自己创建的临时目录。保留仓库根的构建产物。若后续增加本地资源，比较也要覆盖它们。

```ts
import { expect, it } from 'vitest'

it('从子视图复制文件时只保留有效范围', () => {
    const source = Uint8Array.of(90, 65, 66, 91).subarray(1, 3)
    expect([...new Uint8Array(Uint8Array.from(source).buffer)]).toEqual([65, 66])
})
```

下一步把样例里的复制逻辑替换成调用项目自己的字节工具。逻辑测试提供内存文件库，至少能控制读取延迟、外部变更、写入失败、回读结果和事件顺序。浏览器测试用仓库现有 esbuild 打包测试入口到临时目录，在本机回环地址提供页面，由 Playwright 配置的 `webServer` 负责启动和关闭。不要让浏览器测试依赖实际 Obsidian 模块。需要浏览器二进制时优先复用可用环境，确实缺少才在开发环境准备 Chromium 与 WebKit。浏览器测试无法替代真实应用测试。

## 01.3　制作固定样本

用 `scripts/fixtures.mjs` 生成可公开的文本样本。目录约定为 `tests/fixtures/source`，测试每次复制到新的运行目录。以下字符串中的转义按 JavaScript 解析。

```js
const files = {
  '空白.txt': '',
  '中文.txt': '\uFEFF第一行\r\n\t第二行 😀\r\n',
  '混合.txt': 'A\r\nB\nC\rD',
  '示例.py': 'print("只显示文本")\n',
  '客户.csv': '编号,姓名,备注\r\n001,李明,"西安,南"\r\n002,王红,"一行\r\n二行 ""好"""\r\n',
  '交互.html': '<!doctype html><button id="n">0</button><script>const b=document.querySelector("#n");b.addEventListener("click",()=>b.textContent=String(Number(b.textContent)+1))</script>',
  '重复/中文.txt': '另一份',
}
```

再准备以下样本。可用本地办公软件手工制作，或用生成库制作后在独立阅读器确认真实结构。没有办公软件时先做结构测试，把原软件复核记录为待验。不能用空文件改后缀。

| 文件 | 固定内容 | 复查基准 |
| --- | --- | --- |
| `项目.docx` | 两节，第一页标题“计划甲”，第二节横向，页眉“内测”，页码域，一张图、合并表格、一张可编辑柱图、一条批注和未接受的修订 | 记录总页数、图表数据、节与批注位置 |
| `销量.xlsx` | “明细”和“汇总”两表，按 09 章填数据，有合计公式、图表、透视表与合并标题 | 记录原公式表达式、缓存结果、透视表源范围 |
| `演示.pptx` | 16∶9 三页，标题分别为甲乙丙，同母版两种布局，图、形状、分组、备注、一次单击动画与一次切换 | 记录页序、每页截图、动画目标和触发方式 |
| `合同.pdf` | 三页，第一页独立文本 ABC 和 PNG，第二页旋转 90°，第三页表单、批注与书签 | 记录可搜索文本、图像数、旋转、表单值与书签目的地 |
| `边界/` | 各一种已签名或加密样本、损坏副本、故意缺失的引用、扫描页、超限输入 | 原件摘要始终不变，失败可解释 |

保留样本生成方法、参考图、原件 SHA-256 与预期结构。加密样本只用人工构造的测试密码，禁止保留真实秘密。参考图需写清软件、系统、字体、缩放和窗口尺寸。

**验收 A01**　在全新目录按锁文件安装，四个新命令和原有检查能实际运行。故意使一个断言失败，确认测试会返回非零，再恢复正确断言。在干净测试库启停插件两次，确认没有产生用户文件。记录基线已有的报错，不得通过放宽全局规则消除报错。
