# 11　PDF 阅读、批注、表单、页面和原内容编辑

[总入口](README.md) · [保存约定](03-save.md) · [下一章](12-embeds.md) · [原文字改写实验](probes.md)

PDF 保存的是页面上的绘制对象与位置，通常没有完整可重排的段落。修改原有文字、添加自由文本批注、填写表单和在扫描页上加说明是四个独立动作，界面与测试都要分开。

## D01　接入编辑页与页面绘制

1. 保留原生打开方式。执行第 02 章的“用 AnyView 编辑 PDF”，先验证文件身份、权限、加密与签名。允许输入打开密码时只在当前会话短暂使用，禁止落盘或记录日志。权限不允许的操作应禁用。已签名文件默认保留原件，另存前说明签名有效性可能改变。
2. 安装 `npm install --save-exact @embedpdf/engine@3.6.0 @embedpdf/pdfium@2.15.1`。前者处理查看、批注、表单、页面与日常保存，后者仅在需要修改原页面对象时在独立 Worker 内按字节往返。二者版本不同，禁止相互传递内部句柄、对象 ID 或内存地址。不要混入 2.x 版查看器插件示例。
3. 采用前者的便携入口，将运行时和 Worker 随包提供。后者通过构建器按二进制读取 `@embedpdf/pdfium/pdfium.wasm`，`init({wasmBinary})` 后调用一次 `PDFiumExt_Init()`。仅需要原对象编辑时才加载。配置本地中文字体，禁止脚本、启动动作、自动打开链接或提取执行附件。
4. 下列片段验证第一页能渲染且可取得完整文件。实际视图在关闭时才清理文档和引擎，保存交给协调器，渲染返回的临时资源按其接口释放。

```ts
import { localEngine } from '@embedpdf/engine/portable'

export async function inspectPdf(bytes: ArrayBuffer) {
    const engine = localEngine({ defaultFallbackFonts: false })
    try {
        const doc = await engine.open({ kind: 'bytes', bytes: bytes.slice(0) })
        try {
            const { pages } = await doc.pages.list()
            const first = pages[0]
            if (!first) throw new Error('EMPTY_PDF')
            await doc.page(first.ref).render.image({ viewport: { kind: 'width', width: 800 } })
            if (!doc.security.allows('doc.download')) throw new Error('PDF_READ_ONLY')
            return await doc.download()
        } finally {
            await doc.close()
        }
    } finally {
        await engine.destroy()
    }
}
```

5. 以页引用为主键维护缩略图、页面、文字选择、搜索命中、批注和表单控件。手机挂载当前页与相邻页，桌面按可视范围加前后一页。离开窗口立即释放大图。提供连续滚动、上一页下一页、跳页、缩放、适宽、适页、目录与文本查找。视图旋转和实际保存页面旋转是不同命令。
6. 高层引擎的[坐标](https://www.embedpdf.com/docs/engine/concepts/coordinates)从可见页面左上角起，单位为 1/72 英寸，向下为正。把指针减去显示矩形原点，再按绘制比例、裁剪和显示旋转逆变换。低层 PDFium 使用自己的页面坐标，借 `FPDF_DeviceToPage` 等接口转换，禁止套用一个固定的“页高减 y”。测 0°、90°、180°、270° 和裁剪框非零原点。

## D02　批注与表单

1. 通过文本选择接口取得每行的四角区域。高亮、下划线、删除线和波浪线分别存成原生批注。搜索后高亮第一处可以先这样验证。每次写入先判断该类操作权限，完成后更新编辑版本。

   ```ts
   const { matches } = await doc.search.query({ text: 'ABC' })
   const hit = matches[0]
   if (hit) {
       await doc.page(hit.page).annotations.create({
           subtype: 'highlight',
           quadPoints: hit.segments.map(segment => segment.quad),
       })
   }
   ```

2. 增加便签、回复、自由文本、手绘、矩形、箭头、颜色、透明度、移动、调整大小、删除与侧栏定位。笔迹用页面坐标记录，抬笔合成一次操作。读回原有批注时避免既画进底图又在浮层重复显示。默认导出保留可选中的批注。
3. 按[表单接口](https://www.embedpdf.com/docs/engine/forms)读取字段与控件。字段代表数据，控件代表它在页面上的出现位置。同名字段按真实关联同步。支持文本、复选、单选、下拉、必填、只读、清空与重置。提交当前输入后再保存，文本按 `doc.forms.setValue(field.ref, {value: text})` 写入。选项使用实际导出值。检查外观流，避免独立软件只在点中字段时才能看见值。
4. 新建与修改表单字段时分配唯一名称、类型、页面矩形、默认值和合法选项，允许移动、重命名和删除。复杂动态表单与需要 JavaScript 计算的表单标明限制，不执行文档脚本。普通手绘签名不能宣称完成数字签名。
5. 用[变更事务](https://www.embedpdf.com/docs/engine/documents/changes)把一次操作组合，记录操作标识支持撤销重做。对无法安全逆转的跨引擎操作使用前后文件快照。重复保存后按批注引用去重，不能因刷新把旧批注再次创建。

## D03　页面组织

1. 缩略图多选后提供拖动重排、旋转、复制、插入空白页、插入本地 PDF、删除、提取指定页为新文件和拆分。用 `doc.pages.list()` 取得有序引用。`rotate`、`reorder`、`copy`、`insert`、`delete` 和 `extract` 的参数遵循[页面接口](https://www.embedpdf.com/docs/engine/documents/pages)。重排后重新读取引用，不用旧数组下标继续操作。
2. 删除前提示受影响的书签、链接、批注与表单。不能把文件删成零页。提取和拆分使用新建文件路径，原文件不变。合并同名表单字段要明确是否独立，默认避免意外联动。
3. 验收时把第 3 页移到第 1 页之前、旋转原第 2 页、复制并删除一页，再提取一页。书签、页内跳转、表单和批注仍跟随正确的内容。只编辑批注时不得无意改变页序。

## D04　修改已有文字

1. 先跑[附录中的 ABC → XYZ 实验](probes.md)。在正式界面选择“编辑原内容”时锁住当前版本，提交表单和批注，导出基线 A。将 A 的副本传给独立 PDFium Worker。保存本次页面序号、页面特征、对象序号、类型、矩阵与文字摘要，不能沿用高层引擎的引用。
2. 遍历 `FPDFPage_CountObjects / FPDFPage_GetObject`。按真实类型、边界和变换矩阵建立可点击对象。文字通过文本页与 `FPDFTextObj_GetText` 读取。展示对象边界、字体、字号、颜色和原文。多个候选重叠时允许选择。按行聚合供用户阅读，但必须知道改动对应哪些真实对象。
3. 先支持普通单一文本对象。核验目标未变、字体具备新字符、文字仍在适当区域。使用 UTF-16LE 且以零结尾的缓冲调用 `FPDFText_SetText`，检查返回值并调用 `FPDFPage_GenerateContent`。重新绘制并提取文字，核实目标已替换。覆盖新文字前不能留下旧文字对象。
4. 增加插入、移动、删除和属性修改。需要替换字体时使用允许嵌入的本地字体，建立新文字对象，恢复原变换矩阵、字号、颜色与层序，验证后再移除旧对象。多对象同一行先做字形测宽与重排预览，逐项修改后统一生成页面。无法确认编码、出现缺字、超出范围、复杂剪裁或共享嵌套表单对象时停止覆盖并说明原因。扫描图片没有可直接编辑的文字，不能以 OCR 结果覆盖整页冒充原件。
5. 导出 B 后释放原生资源，用高层引擎重新打开 B。重新绑定批注、选区和页面。验证其他页、表单值、元数据、链接及注释未丢，再把 B 交给第 03 章。失败时回到 A。此功能没有提供安全脱敏保证。

## D05　修改已有图片

1. 用相同事务定位图片对象，保存对象矩阵、边界、透明度、裁剪、层级和共享引用。文件选择只取库内合法图片，验证尺寸。提供插入、移动、等比缩放、旋转、替换、移除。明确“完整放入”和“裁满区域”两种结果。
2. 解码为受限像素缓冲。用 `FPDFBitmap_CreateEx` 建立约定像素格式和步幅的位图，处理 RGBA 到 BGRA 的通道顺序与透明度。用 `FPDFImageObj_SetBitmap` 设置目标。若同一图片在多处使用，创建独立图像对象并在目标位置替换，不能改动其他页的共享资源。
3. 用 `FPDFPageObj_SetMatrix` 写回位置和比例，插入新对象时维持原对象序号与层级。变更内容后重新生成页内容并导出。释放位图、缓冲区和已从页移除且不再属于文档的对象。仍由页面持有的对象不得重复释放。检查 [PDFium 原内容编辑接口](https://pdfium.googlesource.com/pdfium/%2B/main/public/fpdf_edit.h) 的所有权说明。
4. 原因不明的透明度丢失、图像翻转、蒙版改变、邻近文本消失或表单损坏都阻止回写。不能通过把整页截图替代原有图文混排来“修复”。

**验收 D01–D05**　在合成样本将唯一的 ABC 改为 XYZ，普通搜索和独立文本提取都读到 XYZ。替换原 PNG，其他页面不变。给第二页旋转后的文本加高亮并回复，第三页填中文。更改页序、保存、重开，再改一处并另存。用独立阅读器确认批注可选、表单可编辑、文本可查、页序正确。另测签名、权限限制、扫描页和字体子集，确保原件不被错误覆盖。
