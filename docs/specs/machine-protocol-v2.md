# Machine Protocol v2 and Artifact Bundle v3 / 机器协议与产物包

DocWen's public process boundary is JSON-RPC 2.0 over Content-Length framed stdio. It returns a
consumer-neutral artifact graph and does not expose internal route objects, argv, runtime manifests, or a
consumer's storage model. The normative source is [`contracts/`](../../contracts/README.md).

DocWen 的公开进程边界采用 JSON-RPC 2.0 + Content-Length stdio，返回消费者无关的产物图；内部 route
对象、argv、Runtime Manifest 以及消费者存储模型均不属于 wire contract。权威定义位于
[`contracts/`](../../contracts/README.md)。

## Current authority / 当前权威

`docwen.machine.v2`, `docwen.artifact_bundle.v3`, and the schemas and fixtures under `contracts/` are
the current wire authority. The in-process CLI/GUI and external `DocWenCLI serve --stdio` share one
plan-first Application Service; the CLI JSON presentation envelope and private provider paths do not enter this wire.

`docwen.machine.v2`、`docwen.artifact_bundle.v3` 以及 `contracts/` 下的 schema 与 fixture 是当前
wire 权威。进程内 CLI/GUI 与外部 `DocWenCLI serve --stdio` 共用同一个 plan-first Application
Service；CLI JSON 展示 envelope 与私有 provider 路径不进入该 wire。

## Windows managed process lifetime / Windows 受管进程生命周期

On Windows, `DocWenCLI serve --stdio --managed --parent-pid PID` runs a small supervisor
inside the installed CLI and starts that same executable as the ordinary stdio worker.
The private Job is assigned atomically at suspended worker creation, disallows breakaway,
and kills its members when its last non-inherited handle closes. The supervisor waits on
an identity-stable caller handle and the worker handle. Worker exit or caller exit triggers
Job termination and a bounded zero-active-process check before normal supervisor exit.
Cancelling the held supervisor process also closes the Job. No temporary EXE is created.

Windows 下，`DocWenCLI serve --stdio --managed --parent-pid PID` 在已安装 CLI 内运行监督逻辑，
并以同一可执行文件启动普通 stdio 工作进程。私有 Job 在挂起进程创建时原子绑定，禁止脱离；最后一个
不继承的 Job 句柄关闭时终止其成员。监督进程等待绑定身份的调用方句柄及工作进程句柄；任一退出后终止
Job，并在有界时间内确认活动进程为零后退出。取消当前持有的监督进程也会关闭 Job，不创建临时 EXE。

Before resuming the worker, stderr receives `DOCWEN_PROCESS_OWNER_READY:1` followed by LF.
Consumers wait for this record before sending Machine initialization. Stdout remains framed
Machine v2. Exit 125 means cleanup was not confirmed; 126/128 are pre-creation failures with
a bounded `DOCWEN_OWNER_CREATE_ERROR:<Win32 code>` stderr record. Worker exits matching
reserved controller statuses are mapped to 127. Only creation errors 32/33 retry, for at most
five seconds while the caller remains alive. The parent PID grants liveness observation only,
never authority to terminate that parent or any unrelated process. Plain `serve --stdio` is unchanged.

工作进程恢复执行前，stderr 输出 `DOCWEN_PROCESS_OWNER_READY:1` 及 LF；消费者收到后才发送
Machine 初始化，stdout 仍仅承载 Machine v2。125 表示清理未确认；126／128 是创建前失败，并附
有界 `DOCWEN_OWNER_CREATE_ERROR:<Win32 code>`。工作进程与控制器保留值重合的退出码映射为 127。
仅创建错误 32／33 在调用方存活期间重试，最长五秒。父 PID 仅用于取得存活观察句柄，不授予终止父进程
或其他进程的权限。普通 `serve --stdio` 行为不变。

## Compatibility and template metadata / 兼容性与模板元数据

The handshake selects exactly 2.0 or 2.1 for the lifetime of one process. The server echoes the requested
version. A second initialize cannot change this choice. Only 2.1 can discover or plan
`analyze.markdown_source.resources` and `convert.markdown_bound.to_docx` when available.
Clients must verify discovery before planning. Execution requires an unused plan from this session.
The preferred version in mismatch diagnostics is 2.1. Template resources require `origin` (`builtin|custom`) and
`is_default` (boolean), alongside canonical `id`, `name`, `description`, and `target` (`docx|xlsx`).
The target matches the ID format segment. Consumers preserve the server's enabled-template order and
execute by ID. Product version numbers cannot substitute for negotiation. Update the server and consumer
together; v1 and unknown minors fail at initialization, with no silent downgrade. An
`incompatible_protocol` initialization error includes the bounded protocol identity actually received by
DocWen, the protocol DocWen supports, and the running server product identity so consumers can present
actionable diagnostics without inferring either side from a filename or folder name. This typed mismatch
is emitted only for a structurally valid protocol descriptor whose identity is unsupported; malformed
descriptors remain ordinary JSON-RPC `-32602 Invalid params` and are not mislabeled as version conflicts.

握手精确选择 2.0 或 2.1，服务端原样回显，同一进程不能二次协商。资源分析及绑定导出只在 2.1 可见，
使用前须检查能力，执行只接受本会话尚未消费的计划。不匹配时返回的首选版本是 2.1。模板必须返回来源 `origin`、布尔默认标志 `is_default`，以及规范 ID、显示名、
说明和目标格式；ID 中的格式必须与 `target` 一致。消费者保留服务端的启用模板顺序，执行时只用 ID。
产品版本号不能代替协议协商；服务端和客户端需要一起更新，旧协议和未知次版本在初始化时明确失败。
`incompatible_protocol` 初始化错误会返回 DocWen 实际收到的有界协议身份、服务端支持的协议以及正在运行的
服务端产品身份，消费者无需从文件名或目录名推断任一方版本。只有结构合法但身份不受支持 的协议描述符才使用
这一类型化不兼容错误；结构畸形的描述符继续返回普通 JSON-RPC `-32602 Invalid params`，不会伪装成版本冲突。
Artifact Bundle v3 的图结构不变；因生产者协议标识也是闭合字段，产物包同步升级主版本，
当前唯一生产者协议身份为 `docwen.machine.v2`，旧版不进入执行路径。

### Reference images / 引用式图片

For Machine 2.1 Markdown exports, verify the captured analysis file against the delivered byte count and SHA-256
before reading any attachment. Use the [reference label projection](../../contracts/README.md) from Core.
Each use of a shared definition includes its continuation widths in the 8 MiB analysis limit.
If the report exceeds that limit, split the export or shorten the repeated multiline labels.

Machine 2.1 导出 Markdown 时，宿主先按交付清单核对分析文件的字节数与 SHA-256，再读取附件。
引用式图片的 `reference_prefixes` 和 `definition_prefixes` 分别记录标记标签和定义标签每次换行后由容器消耗的码点数。
单行标签使用空数组。完整引用取第二个标签，折叠和快捷引用取第一个。按原文位置跳过指定的行首空格、制表符和引用符号，
保留换行后再规范化比较。共享定义的每次引用均计入 8 MiB 分析上限。超限时可拆分导出或缩短重复的多行标签。

## Boundaries / 边界

`convert.html.to_markdown` and `convert.enex.to_markdown` expose the existing markup routes with a
Markdown document entry and owned resources. Original embedded attachments remain resources with
`resource_of` relations; discovery retains the required `markdownify` and optional OCR dependency
states. Embedded HTML blocks do not change an otherwise Markdown input into an HTML document;
actual HTML content under a Markdown filename still requires explicit mismatch acceptance.

`convert.html.to_markdown` 与 `convert.enex.to_markdown` 将现有 markup 路由映射为 Markdown 文档入口
及其资源；原始嵌入附件保持资源身份与 `resource_of` 关系，能力发现保留必需 `markdownify` 和可选 OCR
依赖的真实状态。Markdown 中的嵌入 HTML 块不使整个输入变为 HTML；实际 HTML 使用 Markdown 文件名时，
仍须明确接受格式不一致。

- DocWen owns `docwen.machine.v2`, `docwen.artifact_bundle.v3`, capability discovery, task lifecycle, and
  conformance fixtures.
- GUI, Assistant, OpenClaw, and external consumers use the same Machine Protocol.
- A consumer maps `document`, `fragment`, `resource`, entry roles, and relations into its own domain only after
  path and integrity validation.
- Provider-specific capability IDs and local locators stop at the adapter boundary.
- Bundle relations are semantic facts, never Page/Node/Workspace placement commands.
- Markdown→DOCX accepts no independent bibliography or `citation_style` slot. Its exact two inputs are the neutral
  document and numbering/export plan; any already-presented closed bibliography is embedded and authenticated inside
  that neutral document. DocWen renders typed runs but does not run CSL.
- Physical-page relations carry closed one-based page/source semantics while relation ordinals remain zero-based;
  `page_nodes` is a consumer-owned import strategy, not a Bundle command.
- Fixed-layout PDF/OFD/XPS and multi-frame TIFF Markdown capabilities declare a many-artifact shape with
  `relation_payloads=[page_fragment,page_resource]`; this advertises closed Bundle facts only and carries no
  consumer placement or Node instruction.
- Semantic Markdown parsing directly resolves only targets in the supplied document. Workspace/page lookup and
  citation-record lookup belong to an external resolver, which must lower resolved facts into the neutral DocWen
  boundary before conversion. Machine `options` cannot carry resolver state, source text, or a hidden metadata bag.
  Any resolver resource requires its own typed schema, fixtures, capability slot, and consumer contract.
- Markdown→DOCX structured numbering accepts a provider-neutral resolved document plus a separately versioned,
  closed resolved numbering/export plan. The upstream owner chooses profiles, counters, enablement, scope, reset,
  format, label, chapter inclusion, and separator. DocWen validates one source identity/hash and materializes only
  resolved Heading list/`numbering.xml`, caption `SEQ`, bookmark/`REF`/cached-result, and managed-style facts.
  Consumer Workspace/Node data, WikiLink resolver instructions, counter rules, and an opaque plan string are forbidden.
- The v4 resolved-plan path does not expose or emulate the legacy source-authoring controls `remove_numbering`,
  `add_numbering`, `numbering_scheme`, or regex Heading cleanup. Those controls mutate/interpret authored Markdown
  and are not inputs to the resolved-plan Conversion Port.

DocWen 拥有两份契约及其发现、任务和验收语义。消费者在完成路径与完整性校验后自行映射；Bundle
中的关系只是语义事实，不能解释为 Page、Node 或 Workspace 放置指令。完整样式/参考文献合同见
[`templates-and-styles.md`](templates-and-styles.md)，物理页合同见
[`physical-page-ocr.md`](physical-page-ocr.md)。

## Optimization capabilities / 优化能力

An executable optimizer is a `transform` capability with an `optimization_id` matching a resource from
`resource/list` (`kind=optimizations`). Consumers select a unique available capability by that ID, the typed
input shape, and output media type. Capability IDs are opaque; resource discovery alone does not establish
executability. Ordinary conversion excludes capabilities carrying `optimization_id`.

Document-to-Markdown optimizers, including Gongwen, accept DOCX and the declared DOC/WPS/RTF/ODT preconversion
chains. Discovery, planning, and acceptance check every route in the chain. The selected optimizer supplies
its own closed option schema; it does not inherit unsupported options from ordinary conversion. Other
optimizer families remain resource metadata until they have an explicit Machine input/output contract.
Machine `resource/list` (`kind=numbering-schemes`) offers the enabled schemes visible in the requested display
language. A task resolves an explicitly selected ID even when its output language differs. Gongwen accepts
built-in and custom scheme IDs and defaults to `gongwen_standard` when adding numbering without an explicit ID.

可执行优化以 `transform` 能力公开，通过 `optimization_id` 绑定优化资源。消费者按资源 ID、输入形状和
输出媒体类型选择唯一可用能力，不解析能力 ID 的命名，也不把资源列表当作可执行保证。公文优化及普通
文档转 Markdown 都检查完整预转换链；优化参数来自实际优化路线，不能套用普通转换独有的参数。
Machine 的 `resource/list`（`kind=numbering-schemes`）按请求的显示语言列出已启用的方案。任务输出语言与显示语言不同时，仍按选中的 ID 执行。公文优化可使用内置或自定义方案，添加序号时若省略方案 ID，则使用 `gongwen_standard`。

## Source-native Markdown-to-DOCX / 源 Markdown 转 DOCX

Machine also exposes the separate capability `convert.markdown_source.to_docx` for consumers that own authored
Markdown rather than a pre-resolved numbering plan. It accepts exactly one required `source` document with media
type `text/markdown` plus zero or more declared `linked_resource` image resources. Undeclared roles remain
rejected. Resource lookup is limited to those typed inputs; the converter does not scan a consumer workspace or
filesystem namespace to find a matching image.

An inline Base64 image in Markdown is part of the source document and needs no separate `linked_resource`.
The declared-source converter accepts `data:image/<type>;base64,...` in Markdown image syntax for PNG,
JPEG (including `image/jpg`), GIF, BMP, and TIFF. The decoded bytes must match the declared image type and
fit within 10 MiB per image. The converter materializes valid inline images in its task workspace. Remote
images remain outside the declared-source capability. Word-to-Markdown emits standard embedded Markdown image
syntax for inline Base64 data and images within a hyperlink. The `image_link_style` option controls standalone
references to separate image files.

Markdown 图片语法中的 Base64 内联图像属于源文档，无需另行声明 `linked_resource`。支持 PNG、JPEG
（含 `image/jpg`）、GIF、BMP、TIFF。图像内容须与声明的类型一致，每张解码后不得超过 10 MiB。
转换器在任务工作区处理有效的内联图像。此入口不下载远程图片。Word 转 Markdown 时，Base64 图片和链接内的
图片均使用标准 Markdown 嵌图语法。`image_link_style` 决定指向独立图片文件的普通引用写法。

Input array order does not select the main document: the `source` role owns routing, source identity and
resource-relative paths even when one or more `linked_resource` handles precede it. The declared role, kind,
media type and cardinality checks still apply before execution; no source-first constraint is imposed.

输入数组顺序不决定主文档：即使一个或多个 `linked_resource` 位于前面，路由、源身份和资源相对路径仍由
`source` 角色确定。执行前继续校验声明的角色、kind、媒体类型和基数，不要求 source 排在第一项。

This source-native capability owns authored-source interpretation. `markdown_extensions` follows the ordinary
request/config override rules. Its closed option schema additionally exposes `remove_numbering`, `add_numbering`,
`numbering_scheme`, and `heading_numbering_render_mode`. The selected numbering scheme is resolved from DocWen's
numbering registry at execution time. These options describe the current conversion request; a consumer must not
derive them implicitly from an editor plugin's private display/counter state.

该能力与下面的 resolved-v4 能力并存而不是替代后者。源 Markdown 路径由 DocWen 自己解释公开方言，
编号由本次请求和 DocWen 的编号方案注册表决定；是否安装某个编辑器插件不能成为转换结果的隐藏输入。
resolved-v4 路径仍由上游提供完整已解析计划，并继续拒绝 authored-source 编号控制。

## Resolved-numbering inputs / 已解析编号输入

The v4 plan-aware Markdown→DOCX capability requires exactly two input resources; neither is optional or repeatable:

| Role | Media type | Cardinality | Schema identity |
|---|---|---:|---|
| `neutral_document` | `application/vnd.docwen.resolved-document+json` | exactly 1 | `docwen.resolved_document.v1` / `urn:docwen:schema:resolved-document:v1` |
| `numbering_export_plan` | `application/vnd.docwen.numbering-export-plan+json` | exactly 1 | `docwen.numbering_export_plan.v1` / `urn:docwen:schema:numbering-export-plan:v1` |

These two handles may appear in either order. `neutral_document` identifies the document used for routing and
source presentation; `numbering_export_plan` remains its required semantic resource. Reordering does not relax
the exact-one or authenticated-pair requirements.

这两个 handle 可以按任意顺序提供。`neutral_document` 决定路由及源文档显示身份，`numbering_export_plan`
仍是必需的语义资源；顺序变化不放宽各自唯一及配对认证要求。

The successful output contains one preferred DOCX `document` and one primary entry. It carries the final byte count, SHA-256 and relative logical path; its result directory includes no automatic node JSON. Capability cardinality and artifact kinds describe business outputs. No `.docwen` companion or original-source reconstruction payload is produced or consumed. See [result-directory output](document-node-output.md) for naming, explicit audit exports and consumer publication.

The `neutral_document` input handle's `logical_path` names the authored document in the virtual input root.
Its filename stem supplies the default title and suggested DOCX filename; an authored YAML title takes precedence.
Consumers preserve the user-visible source path here even when the physical input is an isolated JSON snapshot.
The declared media type identifies the JSON payload independently of its logical suffix. `input_id` only binds
the semantic envelopes and must never appear as a generated document title or filename.

成功输出是单文档 Artifact Bundle：一个首选 DOCX `document`，不带关系或 `.docwen` 伴随文件。
逆向转换只读取当前 DOCX；Bundle 继续校验 DOCX 本身的字节数和 SHA-256。

Both are strict UTF-8 JSON, at most 8 MiB each, reject duplicate keys/non-finite numbers, and are closed at every
object. Each envelope requires exactly `$schema,schema,input_id,source_sha256,plan_sha256` plus its schema-owned
payload (`document` or `plan`). The identity strings equal the table above; both resources carry the same `input_id`,
`source_sha256`, and `plan_sha256`. `input_id` is 1..256 characters and matches byte-for-string; `source_sha256` is
the same lowercase digest of the authenticated authored Markdown.
`plan_sha256` is the lowercase SHA-256 of RFC 8785 canonical UTF-8 bytes of the closed `plan` member only, excluding
both envelopes, so it is acyclic. The producer writes that same digest into both envelopes; DocWen recomputes it and
validates all three pointers before reading a target. Bundle/resource file SHA-256 remains a separate byte identity.

The `document` payload is exactly
`authored_markdown,targets,references,resource_occurrences,citations,resources`. It contains provider-neutral authored
content, semantic target occurrences and already-resolved facts, never a private Workspace path/Node object. The closed
dependency records are normative in
[Resolved document dependencies](structured-numbering-phases.md#resolved-document-dependencies--已解析文档依赖).
The closed `plan` materialization grammar is normative in
[Resolved structured numbering and export plan](structured-numbering-phases.md#closed-portable-materialization--闭合可移植物化形式).
Because `authored_markdown` uses CommonMark ATX levels 1..6 plus DocWen ATX extension levels 7..9, a resolved Heading
target and every used `heading_list`, caption restart, or caption chapter binding has level 1..9. All nine levels map
one-to-one to Word Heading styles and outline levels.
Missing `numbering_export_plan` emits
`docwen.numbering_export_plan.missing`; malformed schema, duplicate/mismatched pointer, stale hash, or contradictory
target emits `docwen.numbering_export_plan.invalid`; a valid but non-portable Word form emits
`docwen.numbering_export_plan.unsupported_materialization`. These admission diagnostics have no Markdown source
range/fix and publish no partial artifact. They are distinct from a valid disabled target.
Missing or invalid `neutral_document` independently uses `docwen.resolved_document.missing` or
`docwen.resolved_document.invalid`; it is never disguised as a numbering state either.

A valid disabled target accepts a reference with an empty `cached_number`. The visible reference uses its Alias
or current target title and contains no invented number. No unnumbered-target error is emitted. Missing, invalid,
or unsupported plans remain admission errors, independently of this display state.

## OCR-capable option schemas / OCR 能力选项 schema

The DOCX-to-Markdown capability also accepts the shared `markdown_extensions` policy (input/output objects with
four independent booleans; defaults are false). Its image/resource properties are: `recognize_text` (boolean, default `false`),
`preserve_resources` (boolean, default `true`), `ocr_language` (the eight-value language enum, default `auto`),
`image_mode` (`file|base64|embed|omit`, default `file`), `ocr_placement` (`image_md|main_md`, default `main_md`),
`image_link_style` (`wiki_embed|wiki_link|markdown_embed|markdown_link`, default `wiki_embed`),
and `table_merge_strategy` (`fill|empty|marker`, default `fill`). Its schema has `required=[]` and
`additionalProperties=false`. For source-document conversion, omitted `remove_numbering`, `add_numbering`, and
`numbering_scheme` inherit `document.to_md_remove_numbering`, `document.to_md_add_numbering`, and
`document.to_md_default_scheme` from the request configuration snapshot. Explicit options take precedence.
Resolved-plan Markdown-to-DOCX uses the numbering authority supplied in the typed plan. The schema, manifest,
fixtures, source/package capability output, and consumers change atomically.

DOCX is a `document_with_resources` route, not a physical-page route. Let `K` be the number of preserved embedded
image resources and `R` the number of non-empty OCR results produced from eligible embedded images. The two public
booleans remain independent. With the default `ocr_placement=main_md`, OCR text is written into the primary
Markdown and creates no fragment; with explicit `ocr_placement=image_md`, each of the `R` results is one Markdown
`fragment` with one `fragment_of/ocr_text` relation to the primary. `preserve_resources=true` independently emits
exactly `K` image `resource` artifacts, each with one `resource_of/image` relation to the primary; `false` emits
none. In every combination there is exactly one `primary` entry and no page fragment, page relation, or consumer
Node instruction. `image_mode` controls Markdown presentation only and does not override either boolean or whether
an exported image is a Bundle resource.

Base64 images use `ocr_placement=main_md`. Specify `image_md` with a separate-file image mode to receive OCR fragments.
An image inside a hyperlink keeps its reference in the link label when resources are preserved. OCR in the
primary Markdown follows the containing paragraph or table at the same list or quote level, or follows the content
control. If hiding the image leaves its paragraph empty, the recognized text occupies that paragraph's place,
including its list position or quote depth. For a table with a block ID, the ID stays attached to the table before any
recognized text. With `image_md`, the separate
OCR fragment contains the recognized content and the primary Markdown keeps the linked image.

With the default `image_mode=file`, authenticated DOCX captions bound to images and ordinary image anchors keep their image owner in
the primary Markdown in all six observable combinations (`recognize_text=false` with either preservation value, plus
`recognize_text=true` with either preservation value under each OCR placement). With preservation on, that owner is
the exported image reference. With preservation off, it is the exact resource-less carrier `![image omitted]()`.
For a hyperlinked image the carrier stands on its own line, followed by any remaining link text. A
different presentation mode remains independent of resource preservation, but if it cannot retain the authenticated
image owner the task fails closed; it cannot coerce either boolean, replace the owner with a comment, or silently move
the owner. Under `main_md`, a
non-empty OCR result follows that primary owner and produces no fragment. Under `image_md`, the primary owner is never
replaced by an OCR-sidecar embed: the sidecar is OCR-only and contributes one `fragment_of/ocr_text` relation. Thus an
OCR fragment can never inherit a Figure declaration or ordinary image ID. Every result containing at least one such
carrier includes one primary-artifact-bound warning with code `DOCX2MD-IMAGE-OWNER-RESOURCE-OMITTED`. This artifact
warning does not set `evidence_schema`, `source`, `range`, `related_ranges`, or `fixes`.

The two common boolean controls are independently negotiated by capability discovery. PDF/OFD/XPS-to-Markdown each have
the exact property set `recognize_text`, `preserve_resources`, `ocr_language`, `image_mode`, and `render_dpi`;
TIFF-to-Markdown has exactly `recognize_text`, `preserve_resources`, and `ocr_language`. Every route has
`required=[]` and `additionalProperties=false`. `recognize_text` is boolean with default `false` and
`preserve_resources` is boolean with default `true`. The full enum, bounds, defaults, and exact four Bundle matrices
are normative in [Physical-page OCR](physical-page-ocr.md#closed-machine-options--闭合机器选项). Public
`to_md_enable_ocr` and `to_md_keep_images` are rejected; unrelated route-specific controls are not removed by the
rename.

## Source diagnostic evidence / 源码诊断证据

Machine diagnostics retain the required base fields `severity`, `code`, and `message` and optional `artifact_id`.
Source-backed diagnostics may additionally use `docwen.machine.diagnostic_evidence.v1`, schema ID
`urn:docwen:schema:machine-diagnostic-evidence:v1`, through the direct optional fields `evidence_schema`, `source`,
`range`, `related_ranges`, and `fixes`. If any evidence field is present, `evidence_schema`, `source`, and `range` are
all required. Nested objects are closed; `related_ranges` has at most 16 entries, `fixes` at most 8, each fix has
1..16 ordered non-overlapping edits, and each replacement has at most 4096 Unicode code points.

`source` is exactly `{input_id,sha256,encoding,coordinate_system,offset_base,range_end}` with lowercase SHA-256,
`encoding=utf-8`, `coordinate_system=unicode_code_point`, `offset_base=0`, and `range_end=exclusive`. A range/edit
range is exactly `{start,end}` with non-negative integer endpoints; the primary range is non-empty, while an
insertion edit may be zero-width. A fix is exactly `{fix_id,edits}` and an edit exactly `{range,replacement}`.
Consumers verify the authenticated input hash and all bounds before applying all edits atomically. This wire evidence
is distinct from a source oracle, packaged observation, round-trip result, or host observation; one layer cannot be
cited as another. The exact Markdown codes and coordinate rules are in
[Markdown compatibility](markdown-compatibility.md#diagnostics-and-single-document-rewrites--诊断与单文档重写).

Fenced-source preservation is not a Machine diagnostic extension and does not add resolver context or a consumer
identity to task options. Its source observation is the required `fenced_sources` array in the closed
`docwen.markdown_semantics.v3` projection: each record points to the authenticated input SHA-256 and exact Unicode-
code-point range and authenticates complete authored-block and logical-body hashes. Its packaged observation is the
separate canonical `document-fenced-source-map/v1` custom XML part plus one complete inline carrier SDT per record.
Its round-trip observation is the recovered primary Markdown bytes, including container prefixes, LF/CRLF, closer
spelling, and omitted-EOF state. Source-oracle records cannot prove package bytes; package inspection cannot prove
returned Markdown; neither is `task/completed.params.diagnostics` wire evidence.

A candidate record for this feature declares exactly one of `source_oracle`, `packaged`, `headless_ooxml`,
`roundtrip`, `word_host`, `wps_host`, or `libreoffice_host` and binds the relevant source projection or oracle-
manifest identity, package artifact identity, and evidence path/bytes/SHA-256. The candidate receipt binds those
records to the final spec and implementation commit/tree and packaged executable identity. It must not replace the
fenced-source source hash/range with a consumer page/node ID, infer the record from paragraph order, or cite an
unpackaged source fixture as wire/package evidence.

Nested ordinary-anchor topology is layered the same way but remains independent of fenced-source occurrence evidence.
Its source-oracle observation is each anchor's required closed `container_path` plus authenticated source identity and
range. Its packaged/headless-OOXML observation is the separate canonical
`document-anchor-topology-map/v1`, the unchanged `document-target-map/v1` ordinary-anchor records, and the exact
outer-parent/inner-child tag-only block-SDT nesting. Its round-trip observation is recovered Markdown with both IDs at
their authenticated container paths. None of these is a Machine option, Bundle relation, consumer hierarchy, or
`task/completed.params.diagnostics` wire observation. Candidate evidence must bind the source-oracle projection and
manifest identity separately from package bytes and returned Markdown; an equal visible block range, block kind, or
consumer parent/child record is not evidence of the DocWen topology edge.

Resolved numbering evidence is also layered. `source_oracle` binds exact Markdown bytes, the fresh semantic/plan
schema and manifest identity, five-kind enable/disable plus Heading-template-empty expectations, and zero Markdown
diff. `packaged` proves the installed converter consumes that exact closed plan. `headless_ooxml` proves Heading
`numbering.xml`/list bindings, caption `SEQ`, navigation bookmarks, `REF`, cached results, managed styles, and their
required absence. `roundtrip` proves neutral extraction and canonical Markdown bytes. `word_host`, `wps_host`, and
`libreoffice_host` independently prove open/save/reopen. Upstream-provider write/read observations remain provider evidence;
they cannot be relabeled as Machine wire, DocWen package, OOXML, round-trip, or host evidence. Every record and the
candidate receipt bind the final spec/implementation commit and tree, plan/schema/corpus manifest identity, and exact
package manifest/binary digest.

## Required gates / 必须门禁

- `python tools/validate_contracts.py` passes offline and rejects every declared negative fixture.
- Source and packaged servers emit identical initialization/capability shapes and terminal semantics.
- A success is valid only after every Bundle locator stays under the request-owned staging root and every
  `size_bytes`/`sha256` matches the bytes.
- Accepted tasks produce one terminal notification; failure/cancellation never publish a partial Bundle.
- Accepted tasks emit progress with strictly increasing per-task sequence numbers. Machine v2 retains
  `phase=conversion` for convert, validate, render, transform, and merge. Only bounded integer percentage facts are
  projected through closed server-owned messages; duplicate, regressing, boolean, non-finite, or late Runtime values
  are ignored. Paths, locators, document text, sheet names, and diagnostic locations never enter progress phase or
  message. Success emits server-owned 100 percent before the terminal; failure/cancellation do not fabricate it, and
  the terminal uses the next sequence.
- Capability discovery exposes output cardinality, artifact kinds, possible relations, options schema, dependency
  availability, and limitations without requiring a conversion.

The 0.9.0 package and the 2.0.0 consumer releases record the hosted release evidence for this contract. Any schema,
capability, consumer, adapter, or packaging-input change invalidates the affected result and requires the corresponding
gate to rerun.

0.9.0 包与两个 2.0.0 消费者 Release 已记录本合同的托管发布证据。schema、capability、消费者、adapter
或打包输入变化后，受影响结果立即失效并须重跑相应门。

## Optional source-document proofreading / 可选生成文档校对

`convert.markdown_source.to_docx` accepts an optional `proofread` object in `options`.
It is closed (`additionalProperties=false`, `required=[]`) and contains only four optional booleans:
`enable_symbol_pairing`, `enable_symbol_correction`, `enable_typos_rule`, and `enable_sensitive_word`.
There are no schema defaults for the object or its members. Omission preserves the historical conversion,
without proofreading. An empty object explicitly requests proofreading with the request-scoped DocWen
configuration; each supplied boolean overrides that rule's configuration. Four explicit `false` values
skip proofreading and emit `POSTPROCESS_PROOFREAD_SKIPPED`. Four explicit values make rule selection
independent of saved configuration. Non-booleans, unknown nested keys, top-level rule switches and private
Application intent keys are rejected.

This is a post-render operation: the admitted Markdown and declared image resources first produce a private
DOCX, then the existing DOCX validator annotates that document. The authored Markdown is never rewritten or
pre-validated. The final output remains one DOCX document with one preferred primary entry, with hashes and
byte counts calculated from the final annotated bytes. No intermediate DOCX or report sidecar is returned.
Render/proofread failure or cancellation never returns a successful partial bundle. Input admission, declared
resource restrictions and cancellation ownership remain unchanged. Planning and acceptance check the DOCX
validator route when rules may run; a missing/unavailable route fails with
`proofread_postprocess_unavailable`, without preventing old requests or an explicit all-false request.

This option is capability-discovered within Machine 2.0; it does not add envelope fields or change Bundle v3.
Consumers must check the selected source capability's schema before sending it. An older server may reject
it; clients must not silently discard an explicitly requested check. Disabling the feature omits the object
and remains compatible with older source-native servers. The frozen resolved-v4
`convert.markdown.to_docx` capability does not expose or accept `proofread`; its exact two authenticated
inputs, source-preserving semantics and output contract are unchanged. `validate.markdown` remains a
separate source-validation capability, not an implementation of this operation.

`proofread` 只对源 Markdown→DOCX 能力开放。省略对象保持旧行为；空对象启用配置默认四规则；成员逐项覆盖配置，
四项全 false 则明确跳过。校对发生在生成 DOCX 后，通过批注提示，不改源 Markdown；失败或取消不返回部分成功产物。
客户端须按发现的 schema 判断支持，不能静默丢弃用户开启的校对。resolved-v4 和独立 Markdown 校对保持原合同。

## Proofreading an existing DOCX / 校对已有 DOCX

Discover `validate.docx` to proofread one native DOCX (`kind=document`, `role=source`).
The runtime route requires `python.docx`. Its closed options object accepts the same four rule
switches listed above, directly as optional booleans. Supplied values override `proofread.engine`;
omitted values inherit the configuration. A successful plan lists all four effective booleans.
Acceptance rechecks them. A changed effective selection requires a new plan. If all four are off,
planning or acceptance returns `invalid_request / proofread_no_rules_enabled`: no task runs.
An untrusted configuration returns `unavailable / proofread_config_unavailable` at admission.

With any rule enabled, successful execution delivers one DOCX document as the preferred primary
Bundle v3 entry, including when the validator finds zero issues. The validator reviews main-story
text, including table cells, and annotates findings with Word comments. Existing text and comments
stay in the copy. Where a finding cannot be anchored, inspect the validator's diagnostics (including
`PROOFREAD-COMMENTS-PARTIAL`). The input is never overwritten. No report or intermediate file is
delivered. Consumers discover this capability independently of Markdown report generation and
source Markdown export.

通过 `validate.docx` 对一个已有 DOCX 执行校对。四项布尔开关直接放在 `options` 内，省略项继承配置。
计划返回实际开关，接受时复核。全部关闭会在派发前以 `proofread_no_rules_enabled` 拒绝；
已执行且零问题仍交付一份 DOCX 副本。原文、原有批注和原件均保留，无法精确加批注时须检查诊断。
