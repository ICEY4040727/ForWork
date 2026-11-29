---
description: "面向模型的文档工具，通过实时编辑器命令桥、Host 文件服务与 Office Exchange 读取器读取、编辑、创建、导出并检视已保存的 Office 文件。"
kind: "package-reference"
---

# @forwork/tool-office

[English](README.md) | 中文

## 概述

面向 agent Office 文档工具的 Host 插件包。它注册 `document_read`、`document_edit_cells`、`document_edit_paragraph`、`document_convert`、`document_create`、`document_export_pdf` 与 `document_read_saved`。读取与编辑通过关联的 `document/command` 桥进入实时编辑器；Host 为每次接受的编辑执行唯一一次版本守卫保存，并记录带逆操作的 `document/edit`。创建与 PDF 导出是 Host 侧文件操作：它们通过 `ctx.fs` 写入，从不打开编辑器 tab，并由工具事件与该 turn 的工作区变更记录记录。已保存文件读取通过 `ctx.officeExchange.read` 解析字节，不打开 tab，也不追加 `document/*` 事实。

## 目录

- [使用这个包](#use-this-package)
- [理解实现](#understand-the-implementation)
- [延伸阅读](#further-exploration)
- [模型体验](#model-experience)
- [已知限制与延后工作](#known-limitations-and-deferred-work)
- [开发备注](#dev-note)

-----

<a id="use-this-package"></a>
## 使用这个包

在同时提供 `ctx.tools`、`ctx.officeDocument`、`ctx.fs` 与 `ctx.officeExchange` 的 Host 组合中挂载该插件。PDF 导出还会使用已挂载的 `ctx.officeToPdf`，未挂载时以 `unavailable` 拒绝：

```ts
import * as ToolOffice from '@forwork/tool-office'

declare const ctx: import('@forwork/cordis').Context

await ctx.plugin(ToolOffice, {
  summaryCells: 200,
  maxEditSteps: 2_000,
  maxCreateBytes: 26_214_400,
  maxReadCells: 200,
  maxReadParagraphs: 200,
  maxReadBytes: 26_214_400,
})
```

`ctx.officeDocument` 必须与其提供方一起挂载，因为读取、编辑与转换工具通过提供方的 `officeCommandBroker` 分发命令。只挂载 Remote 而不挂载 broker 的组合仍可读取文件，但每条命令都以 `conversion-failed` 拒绝，而不是编辑一份脱离的副本。创建与 PDF 导出不使用该 broker；创建与已保存文件读取分别使用 `ctx.officeExchange` 的写入器与读取器。

模型可见的工具是：

- `document_read({ documentId })` —— 读取实时单元的结构（工作表、单元格、公式、段落、表格），从不保存。
- `document_edit_cells({ documentId, fromVersion, operations })` —— 替换单元格值或公式、插入或删除行或列，或设置区域样式，然后保存一次。
- `document_edit_paragraph({ documentId, fromVersion, operations })` —— 替换段落，然后保存一次。
- `document_convert({ path })` —— 把旧版 `.doc` 或 `.xls` 文件转换为工作区内的可编辑副本。
- `document_create({ path, sheets?, paragraphs? })` —— 写入新的 `.xlsx` 工作簿（具名工作表，其单元格持有字面值或公式）或 `.docx` 文档（有序段落）。路径扩展名决定格式。它从不覆盖已有文件，限制在工作区内，且不打开 tab。
- `document_export_pdf({ source, destination?, overwrite? })` —— 把已保存的工作区 Office 文件（包括旧版 `.doc`、`.xls` 与 `.ppt`）转换为源文件旁的 PDF 或指定目标的 PDF。它只转换磁盘上已保存的字节，从不修改源文件，并报告任何缺失字体族。
- `document_read_saved({ path, maxCells?, maxParagraphs? })` —— 按工作区路径读取已保存的 `.xlsx`、`.xlsm`、`.docx` 或 `.docm` 文件，不打开它。返回检测到的格式、源字节数、有界摘要（工作表名、非空单元格总数，以及带行、列与字面值或公式的单元格；或按顺序的段落文本与段落总数）、编辑可能无法保留或能原样携带的构造类，以及 `truncated` 标志。它从不修改文件、不打开 tab，也不追加文档事实。

文档 id 是 Session 作用域的：`<sessionId>:<path>`，即 Office 编辑器已用于草稿的身份。命令发送前，路径按 Session 的工作区根解析并用 `assertWithinRoots` 限制范围。

`fromVersion` 是文档的数字内容版本：文档打开时为 `0`，每次接受的保存加一。`document_read` 返回实时值；调用方版本不一致的编辑会以带 `currentVersion` 的 `conflict` 拒绝。

每次拒绝都是带稳定 `code` 的结构化结果：`conflict`、`unsupported-feature`、`out-of-scope`、`document-missing`、`document-not-open`、`pending-edits`、`bound-exceeded`、`timeout`、`invalid-request` 或 `conversion-failed`。

`document_create` 另增 `out-of-scope`（解析后的目标越出 Session 工作区，或沙箱拒绝写入）、`destination-exists`（目标已存在，或并发创建赢得了写入守卫）、`unsupported-format`（路径既非 `.xlsx` 也非 `.docx`）、`invalid-request`（payload 与扩展名不一致、工作表为空、工作表名或单元格坐标重复、工作表名或 A1 坐标无效、单元格同时缺少 value 与 formula 或两者都有，或段落包含换行或 `\x1A`）、`bound-exceeded`（生成的字节超过 `maxCreateBytes`）、`conversion-failed`（序列化写入器失败）与 `write-failed`（目标处的 fs I/O 失败）。`document_export_pdf` 另增 `document-missing`、`unsupported-format`、`destination-exists`（未显式请求覆盖）、`conflict`（显式覆盖在版本守卫上失败）、`source-changed`、`bound-exceeded`（输入上限）、`output-too-large`、`conversion-failed`（含引擎原因）、`timeout`、`unavailable`（转换服务未挂载）与 `write-failed`。`document_read_saved` 另增 `document-missing`、`out-of-scope`、`unsupported-format`（路径不是 `.xlsx`、`.xlsm`、`.docx` 或 `.docm`；旧版 `.doc` 或 `.xls` 文件必须先经过 `document_convert`）、`malformed-document`（包无法解析或其内容与扩展名不一致）、`bound-exceeded`（文件报告的字节数超过 `maxReadBytes`）、`unsupported-feature`（Exchange 读取器遇到无法表示的构造）与 `unavailable`（Exchange 读取器在此部署中无法服务该格式）。每次调用的 `maxCells` 或 `maxParagraphs` 不是正整数或超过部署上限时为 `invalid-request`；路径指向目录而非普通文件时也是如此。每次拒绝都保持工作区字节不变。

-----

<a id="understand-the-implementation"></a>
## 理解实现

<details>
<summary>实现内部细节——点击展开</summary>

`src/index.ts` 注册七个工具定义并从 `ctx.officeDocument`、`ctx.officeExchange` 与 `ctx.fs` 构建 Host 运行时；部署上限来自经验证的插件 `Config`（`summaryCells`、`maxEditSteps`、`maxCreateBytes`、`maxReadCells`、`maxReadParagraphs`、`maxReadBytes`）。`src/read.ts` 分发 `{ kind: 'read' }` 命令，并通过 `src/summary.ts` 总结返回的快照。`src/edit.ts` 拥有共享编辑路径：按身份中的工作区相对路径读取文件，使编辑器 tab 与打开事实保持同一个文档 id；从编辑前快照计算逆操作、分发 `{ kind: 'edit', steps }`，然后用命令前观察到的 filesystem 版本与智能体当前的打开 turn 保存返回的快照，并追加一条 `actor: 'agent'` 的 `document/edit` 事实。`src/edit-cells.ts` 验证单元格、公式、行、列与样式步骤，并在逆操作中恢复被删除的单元格与先前的样式；`src/edit-paragraph.ts` 验证段落替换；`src/convert.ts` 位于 Host 侧。`src/create.ts` 从 payload 构建工作簿或文档快照，执行受限的存在性检查，并以 `createIfAbsent` 写入一次；`src/export.ts` 解析并限制源文件与目标，校验转换器的扩展名集合，通过 `ctx.officeToPdf.render` 取得已保存字节，并以 `createIfAbsent` 或版本守卫的替换写入 PDF。`src/read-saved.ts` 按扩展名选择预期格式、限制路径、在解析前依据文件系统元数据约束源大小、通过 `ctx.officeExchange.read` 读取，并把工作簿或文档快照整理成有界摘要。`src/errors.ts` 把 Remote、Exchange、转换器与 fs 失败映射为模型面向的代码。

命令事件不携带快照。被拒绝、未应答或超时的命令不写入任何内容，也不追加编辑事实，因此只有被接受的保存才能改变持久文档内容。创建与导出以工具的执行 actor 触发 `fs/write-intent` waterfall，因此该 turn 的工作区变更记录会捕获每个写入的文件；两者都不打开 tab，也不追加 `document/*` 事实。已保存文件读取只观察文件：不打开 tab、不追加文档事实，也不触发写入意图。

</details>

-----

<a id="further-exploration"></a>
## 延伸阅读

- [Office Exchange](../office-exchange/README.zh.md) —— 这些工具消费的转换能力、Remote 表面、读取器与命令 broker。
- [Document group](../README.zh.md) —— 该组中的 Office 转换包。
- [工具目录](../../../docs/tool-catalog.zh.md) —— 生成的模型面向工具参考。

-----

<a id="model-experience"></a>
## 模型体验

### 文档工具

#### 模型看到什么

七个工具 schema。`document_read` 返回有界的结构摘要，包含工作表与单元格计数、按行优先的单元格预览、公式、段落与表格尺寸。`document_edit_cells` 接受单元格值、公式、行／列插入或删除步骤以及区域样式，并返回新的 `contentVersion` 与编辑器应用的操作。`document_edit_paragraph` 返回新的 `contentVersion` 与它替换的段落。`document_convert` 返回转换后的路径与可编辑格式。`document_create` 接受目标路径以及 `sheets` payload 或有序 `paragraphs` payload，并返回工作区相对路径、格式与字节数。`document_export_pdf` 接受源路径以及可选的 destination 与 overwrite 标志，并返回源与目标路径、PDF 字节数与缺失字体族。`document_read_saved` 接受工作区路径以及每次调用可选的单元格与段落上限，并返回格式、字节数、有界的工作簿或文档摘要、无法保留与原样携带的构造类，以及截断标志。拒绝返回 `status: "error"`、稳定的 `code` 以及可操作的说明。

#### Token 影响

实时读取摘要与已保存文件读取摘要是此包产生的仅有的可变大小模型输入。`summaryCells`、`maxReadCells`（两者默认 200）与 `maxReadParagraphs`（默认 200）限制预览，而计数与总数描述完整单元，因此大型工作簿或文档永远不会淹没请求；被截断的摘要会标记为 `truncated`。

#### KV Cache 影响

无；此包既不组装也不发送 provider 请求。

## 已知限制与延后工作

<a id="known-limitations-and-deferred-work"></a>

- 稳定文档 id 目前等于 `<sessionId>:<path>`。`document` projection（US3）拥有稳定 id 映射与模型面向的打开文档集合；在它落地之前，模型必须从编辑器或先前的读取中获得该 id。
- 这些工具暴露单元格、公式、行、列与区域样式电子表格编辑以及段落编辑。行或列删除会在记录的逆操作中恢复被删除的单元格，但不会恢复步骤联合无法表达的结构数据，例如合并区域或行高；运行时撤销仍通过编辑器的原生历史恢复实时单元。
- `document_convert` 返回工作区下的转换副本；没有任何机制自动清理 `.dsh/office-tmp/` 转换目录。
- `document_create` 只从纯单元格值、公式与段落文本创建 `.xlsx` 与 `.docx` 文件。PowerPoint 创建、旧版 `.doc` 或 `.xls` 目标、样式、图表、图像、合并单元格、页眉与脚注不在范围内，生成文件受 `maxCreateBytes`（默认 26,214,400 字节）限制。创建的文件不会自动打开；用户像打开任何其他工作区文件一样打开它。
- `document_export_pdf` 只转换磁盘上已保存的字节。未保存的编辑器状态与实时单元的内存预览不会包含在内，且 PDF 提供方限制输出大小。
- `document_read_saved` 报告单元格字面值与公式文本，但不报告计算结果、格式、合并区域、图像、批注或脚注；段落文本为纯文本，不含样式。工作簿读取只列出携带值或公式的单元格，Exchange 读取器只能原样携带的构造会出现在 `unsupported` 或 `preserved` 中，而不是让整次读取失败。源文件受 `maxReadBytes`（默认 26,214,400 字节）限制。
- 编辑需要实时编辑器实例。无头 Session 以 `document-not-open` 拒绝，而不是编辑并保存脱离的文件。

<a id="dev-note"></a>
### 开发备注

<details>
<summary>维护者工作上下文——点击展开</summary>

测试挂载真实的 Host 组合（`LocalFileSystem`、`LocalOfficeExchange`、`ToolRuntime`、`AgentLoop`），只 spy `officeDocument.dispatchCommand`，因此保存路径、事件追加与文件限制都真实运行。`tests/harness.ts` 拥有该组合。创建与导出测试套件挂载本地 fs 服务与可控渲染端口，因此受限写入、拒绝映射与缺失字体报告都真实运行。已保存文件读取套件挂载真实 Exchange 读取器与本地 fs 服务，因此路径限制、格式检测、上限与拒绝映射都真实运行。

</details>