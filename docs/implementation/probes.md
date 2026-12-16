# 附录　先独立验证三条技术路径

[总入口](README.md) · [HTML](06-html.md) · [Excel](09-xlsx.md) · [PDF](11-pdf.md)

以下程序只使用合成内容。在独立空目录分别保存成对应名称，使用 Node.js 24。第三项另使用 Python 3 标准库生成和检查压缩包。这里只试验引擎，不需要启动 Obsidian。不要将这里的 Node 文件 API、测试字节或硬编码数据复制到插件运行时代码。

```sh
npm init -y
npm install --ignore-scripts --save-exact esbuild@0.25.5 \
  quickjs-emscripten-core@0.32.0 @jitl/quickjs-singlefile-cjs-release-sync@0.32.0 \
  linkedom@0.18.15 @embedpdf/pdfium@2.15.1 @betteroffice/xlsx@0.6.1
```

## 实验一　虚拟页面按钮

把以下内容保存为 `probe-html.mjs`，运行 `node probe-html.mjs`。这个版本的虚拟 DOM 初始化时需要 Base64 解码与一个数字格式化函数，故先在虚拟机内部补齐最小能力。这里只载入自己构造的固定脚本。实际插件还必须实现第 06 章的双向检查、资源清单、Worker 终止和事件转发。

```js
import assert from 'node:assert/strict'
import { build } from 'esbuild'
import variant from '@jitl/quickjs-singlefile-cjs-release-sync'
import { newQuickJSWASMModuleFromVariant } from 'quickjs-emscripten-core'

function bootstrap() {
    globalThis.atob = input => {
        const chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/'
        let result = '', bits = 0, acc = 0
        for (const ch of input.replace(/\s/g, '').replace(/=+$/, '')) {
            const value = chars.indexOf(ch)
            if (value < 0) throw new TypeError('bad base64')
            acc = (acc << 6) | value
            bits += 6
            if (bits >= 8) {
                bits -= 8
                result += String.fromCharCode((acc >>> bits) & 255)
            }
        }
        return result
    }
    globalThis.Intl ??= { NumberFormat: class {
        format(n) { return String(Number(Number(n).toFixed(6))) }
    } }
}

const bundle = await build({
    stdin: {
        contents: 'import {parseHTML} from "linkedom/worker"; globalThis.parsePage = parseHTML',
        resolveDir: process.cwd(),
    },
    bundle: true, write: false, platform: 'browser',
    target: 'es2021', format: 'iife', minify: true,
})
const mod = await newQuickJSWASMModuleFromVariant(variant)
const rt = mod.newRuntime()
rt.setMemoryLimit(32 * 1024 * 1024)
rt.setMaxStackSize(1024 * 1024)
const vm = rt.newContext()
function run(source) {
    const deadline = Date.now() + 2000
    rt.setInterruptHandler(() => Date.now() > deadline)
    const result = vm.evalCode(source)
    const value = result.error ?? result.value
    try {
        if (result.error) throw new Error(JSON.stringify(vm.dump(value)))
        return vm.dump(value)
    } finally { value.dispose() }
}
try {
    run('(' + bootstrap.toString() + ')()')
    run(bundle.outputFiles[0].text)
    run("const {document, window} = parsePage('<html><body><button id=\"n\">0</button></body></html>')")
    run("const b = document.querySelector('#n'); b.addEventListener('click', () => b.textContent = String(+b.textContent + 1))")
    assert.equal(run('b.click(); b.click(); document.body.textContent'), '2')
    assert.deepEqual(run('[typeof fetch,typeof require,typeof postMessage,typeof app]'),
        ['undefined','undefined','undefined','undefined'])
    console.log('HTML OK')
} finally { vm.dispose(); rt.dispose() }
```

预期输出 `HTML OK`。若提示缺少 Buffer 或 Intl，检查兼容初始化是否早于虚拟 DOM 库。四个对象为未定义只证明此实验没有主动赋予这些接口，不能推导出整个插件已满足隔离要求。

## 实验二　改写原 PDF 文字

保存为 `probe-pdf.mjs`，运行 `node probe-pdf.mjs`。本例生成只含一个 Helvetica 文字对象的单页 PDF，序列化后重开，将原对象 ABC 改为 XYZ，再次重开提取文字。它验证了原内容编辑的最小路径，中文字体、混杂文字、表单和图片要另测。

```js
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { init } from '@embedpdf/pdfium'

const wasmBinary = await readFile('./node_modules/@embedpdf/pdfium/dist/pdfium.wasm')
const pdf = await init({ wasmBinary })
pdf.PDFiumExt_Init()
const mem = pdf.pdfium
const { malloc, free } = mem.wasmExports
function must(value) {
    if (!value) throw new Error('PDFium operation failed')
    return value
}
function setText(object, text) {
    const size = 2 * (text.length + 1)
    const ptr = must(malloc(size))
    try {
        mem.stringToUTF16(text, ptr, size)
        must(pdf.FPDFText_SetText(object, ptr))
    } finally { free(ptr) }
}
function save(doc) {
    const writer = must(pdf.PDFiumExt_OpenFileWriter())
    try {
        must(pdf.FPDF_SaveAsCopy(doc, writer, 2))
        const n = must(pdf.PDFiumExt_GetFileWriterSize(writer))
        const ptr = must(malloc(n))
        try {
            assert.equal(pdf.PDFiumExt_GetFileWriterData(writer, ptr, n), n)
            return mem.HEAPU8.slice(ptr, ptr + n)
        } finally { free(ptr) }
    } finally { pdf.PDFiumExt_CloseFileWriter(writer) }
}
function initial() {
    const doc = must(pdf.FPDF_CreateNewDocument())
    try {
        const page = must(pdf.FPDFPage_New(doc, 0, 612, 792))
        try {
            const obj = must(pdf.FPDFPageObj_NewTextObj(doc, 'Helvetica', 18))
            pdf.FPDFPage_InsertObject(page, obj)
            setText(obj, 'ABC')
            pdf.FPDFPageObj_Transform(obj, 1, 0, 0, 1, 100, 200)
            must(pdf.FPDFPage_GenerateContent(page))
            return save(doc)
        } finally { pdf.FPDF_ClosePage(page) }
    } finally { pdf.FPDF_CloseDocument(doc) }
}
function reopen(raw, expected, replacement) {
    const ptr = must(malloc(raw.length))
    try {
        mem.HEAPU8.set(raw, ptr)
        const doc = must(pdf.FPDF_LoadMemDocument(ptr, raw.length, ''))
        try {
            const page = must(pdf.FPDF_LoadPage(doc, 0))
            try {
                const textPage = must(pdf.FPDFText_LoadPage(page))
                try {
                    const buf = must(malloc(32))
                    try {
                        must(pdf.FPDFText_GetText(textPage, 0, 3, buf))
                        assert.equal(mem.UTF16ToString(buf), expected)
                    } finally { free(buf) }
                } finally { pdf.FPDFText_ClosePage(textPage) }
                if (replacement) {
                    setText(must(pdf.FPDFPage_GetObject(page, 0)), replacement)
                    must(pdf.FPDFPage_GenerateContent(page))
                    return save(doc)
                }
            } finally { pdf.FPDF_ClosePage(page) }
        } finally { pdf.FPDF_CloseDocument(doc) }
    } finally { free(ptr) }
}
const edited = reopen(initial(), 'ABC', 'XYZ')
reopen(edited, 'XYZ')
console.log('PDF OK')
```

预期输出 `PDF OK`。若保存后仍为 ABC，检查是否对正确的原对象设置文字、重新生成页内容并读取了新字节。测试进程退出后释放整个运行时，正式插件要释放每个文件实例并终止专用线程。

## 实验三　Excel 公式与缓存

先将下面的样本生成器保存为 `fixture.py`。它只创建一个合成工作簿，拒绝覆盖已有同名文件。

```python
from zipfile import ZipFile

base = "http://schemas.openxmlformats.org/"
rel = base + "officeDocument/2006/relationships"
def link(kind, target):
    return (f'<Relationships xmlns="{base}package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{rel}/{kind}" Target="{target}"/></Relationships>')

with ZipFile("input.xlsx", "x") as z:
    z.writestr("[Content_Types].xml", f'''<Types xmlns="{base}package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>''')
    z.writestr("_rels/.rels", link("officeDocument", "xl/workbook.xml"))
    z.writestr("xl/_rels/workbook.xml.rels", link("worksheet", "worksheets/sheet1.xml"))
    ns = base + "spreadsheetml/2006/main"
    z.writestr("xl/workbook.xml", f'<workbook xmlns="{ns}" xmlns:r="{rel}"><sheets><sheet name="明细" sheetId="1" r:id="rId1"/></sheets></workbook>')
    z.writestr("xl/worksheets/sheet1.xml", f'''<worksheet xmlns="{ns}">
<sheetData><row r="2"><c r="C2"><v>2</v></c><c r="D2"><v>10</v></c>
<c r="E2"><f>C2*D2</f><v>20</v></c></row></sheetData></worksheet>''')
```

再保存为 `probe-xlsx.mjs`。

```js
import assert from 'node:assert/strict'
import { readFile, writeFile } from 'node:fs/promises'
import { initWasm, openWorkbook } from '@betteroffice/xlsx'

await initWasm(await readFile('./node_modules/@betteroffice/xlsx/dist/generated/xlsx_wasm_bg.wasm'))
const book = openWorkbook(new Uint8Array(await readFile('input.xlsx')))
try {
    assert.equal(book.editCell(0, 1, 2, '4').applied, true)
    const status = book.recalculate()
    assert.equal(status.limitedCells.length, 0)
    assert.equal(status.unevaluatedCells?.length ?? 0, 0)
    await writeFile('output.xlsx', book.save(), { flag: 'wx' })
} finally { book.dispose() }
```

最后保存为 `verify.py`，直接检查导出部件，避免同一个引擎既负责写入又负责证明自身正确。

```python
from zipfile import ZipFile
from xml.etree import ElementTree as xml

for path, qty, result in [("input.xlsx", "2", "20"), ("output.xlsx", "4", "40")]:
    with ZipFile(path) as z:
        sheet = xml.fromstring(z.read("xl/worksheets/sheet1.xml"))
        cells = {c.attrib["r"]: c for c in sheet.findall(".//{*}c")}
        assert cells["C2"].findtext("{*}v") == qty
        assert cells["E2"].findtext("{*}f") == "C2*D2"
        assert cells["E2"].findtext("{*}v") == result
print("XLSX OK")
```

在同一空目录依次运行 `python3 fixture.py`、`node probe-xlsx.mjs`、`python3 verify.py`，应看到 `XLSX OK`。重复实验请换新目录。本例不覆盖图表、工作表保护、透视表与手机环境。下一步仍须按第 09 章逐项测试。
