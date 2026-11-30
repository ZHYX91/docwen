# Templates and styles / 模板与样式

This specification is normative for every Markdown-to-DOCX conversion. Template discovery and selection remain
owned by `TemplateRegistry`; style completion happens only in the request-owned output document and never mutates a
shipped or user template in place.

本文是每次 Markdown→DOCX 转换的正式样式合同。模板发现和选择仍由 `TemplateRegistry` 负责；完整样式
只注入请求拥有的输出文档，不原地修改随包模板或用户模板。

## Template catalog / 模板目录与管理

Bundled templates are immutable resources. User templates live in the platform user-data directory
(%LOCALAPPDATA%/docwen/templates on Windows); MSIX package paths are never a user editing destination.
template-state.json beside that directory owns stable custom IDs, enablement, separate DOCX/XLSX order,
and per-format defaults. It does not store an installation-version path as the selected identity.

内置模板只读；自定义模板放在用户可写目录。内置模板的 canonical ID 不随安装版本路径变化，
自定义模板使用独立持久 ID。重命名、排序和替换内容保留身份；复制内置模板创建独立副本，
软件升级不覆盖副本。外部文件重命名可通过文件身份重新关联；原子保存沿用原文件名对应的 ID。

The registry validates actual DOCX/XLSX content and merges both sources. Management serializes discovery and
mutations with a process lock. File-plus-state changes use the shared durable transaction journal;
unreadable state fails closed without resetting user preferences. Deletion uses the OS trash backend and
fails without permanently deleting when trash is unavailable. A default is initialized once by GUI locale,
even when runtime discovery has already created the catalog state.

设置 → 模板集中提供启停、排序、默认模板、导入、复制并编辑、重命名、导出和回收站删除。
本页修改即时生效；设置的取消或还原不会回滚模板文件与目录状态。DOCX/XLSX 分页分别排序，
内置和自定义模板可混排；新增导入排到末尾，副本排在原模板之后。同名导入默认保留两者，
明确选择替换时保留既有自定义模板的 ID、顺序和启停状态。

Template file-plus-state compensation uses the same durable `PREPARED` re-publication as configuration
writes. If it cannot be made durable, no before-image is restored and later catalog operations must recover
or fail closed. After `COMMITTED` is confirmed, a journal deletion or directory-sync failure is a cleanup
warning: import/copy/rename/delete retain their committed result, identity and ordering. The management UI
counts a committed import as successful and presents the warning separately, so cleanup retries through
catalog refresh do not repeat the import. Mutation and prepare failures still fail the operation.

模板文件与状态补偿复用配置写入的可靠 `PREPARED` 重申；无法持久化时不恢复任何前像，后续目录操作
必须先恢复或失败关闭。确认 `COMMITTED` 后，日志删除或目录同步失败属于清理警告；导入、复制、
重命名和删除仍保留已提交的结果、身份及顺序。管理界面将已提交导入计为成功并单独提示警告，刷新目录
重试清理不会重复导入。变更或准备阶段失败仍将操作报告为失败。

The main selector shows enabled templates in saved order and uses canonical IDs for selection and dispatch.
Both lists show a leading source badge with a locale-consistent width. The main selector opens template
management. When a template has a source path, its context menu can also open the file location. Removing or
disabling the current template clears selection, shows guidance, and disables template-dependent conversion
until the user selects another template. Refresh preserves the current format tab. A missing or disabled default is cleared without selecting an alternative.

## Managed identity / 受管身份

The twelve interface locales each ship a dedicated DOCX template with the complete managed style registry.
Arabic uses `{{العنوان}}` and `{{المتن}}`, RTL paragraph/list layout and RTL table order; code and formula
styles retain LTR layout. Title/body remain the two built-in insertion placeholders. Custom templates can
still omit managed styles: conversion completes missing styles without replacing existing user formatting.
Newly supplied styles use the current translations without additional old-translation aliases. Recognized styles
already present in a custom template retain their authored identity.

十二种界面语言各有独立的 DOCX 模板，并预置完整受管样式。阿拉伯语使用 `{{العنوان}}`、`{{المتن}}`，
段落、列表和表格采用从右到左的布局，代码及公式样式保持从左到右。内置插入占位符仍为标题、正文两个。
自定义模板缺少样式时仍自动补全；已识别的模板样式保留原有身份及格式。新提供的样式使用现行译名，
不增加旧译名别名。

### XLSX template preservation / XLSX 模板信息保留

XLSX template exports use `docwen_plugin_markdown.xlsx_template` for loading, cloning and saving.
The original package is the output base. A snapshot taken after loading identifies subsequent
conversion changes; only those changes are applied to the original worksheet XML. Unchanged
parts retain their original bytes, including extensions that the workbook library does not model.
Row height values and their fixed-height flags remain independent. Conditional-format instructions,
including explicit false values, are retained when the conversion does not change those rules.

The same writer serves ordinary template fills and structured clipboard exports. Filled values,
number formats, merges, images and comments are explicit changes; original style and relationship
identities remain stable when new resources are added. Template-derived sheets retain their source
layout and related parts. Each clone's local defined names and direct formulas use its own cloned table
identities. Filling cells removes their inherited hyperlinks even when the original link covers a range;
links on untouched cells retain their original target and attributes. Explicit empty strings remain strings; placeholder cleanup explicitly
clears the cell instead of depending on serialization to discard an empty string.
Changes that can affect calculation invalidate cached formula and chart reference results and request recalculation
on opening; an unchanged workbook retains its caches. This behavior uses the existing generation
action and does not require an additional option or user step.

XLSX 模板导出由 `docwen_plugin_markdown.xlsx_template` 统一读取、复制和保存，以原文件包为输出底稿。
加载后的对象快照用于识别转换实际修改的内容，仅将这些修改写回原工作表 XML；未修改部件保留原始字节，
包括工作簿库无法表达的扩展。行高数值与是否固定行高分别保留；未修改的条件格式保留明确的 false 设置。

普通模板填充与结构化剪贴板导出使用同一保存入口。填充值、数字格式、合并、图片和批注属于明确修改，
添加资源时保持原有样式和关系身份。模板派生工作表保留原型布局及关联部件。明确的空字符串保持为字符串；
占位符清理明确清空单元格，不再依赖保存器丢弃空字符串。
每份派生工作表的局部名称与直接公式共同引用该副本自己的表身份。填充单元格会清除继承的区域超链接，
区域中未填充单元格的链接目标和属性仍保留。
可能影响计算的修改会清除旧公式和图表引用结果缓存并请求打开时重算；无修改工作簿保留缓存。用户仍使用原生成操作，
不增加设置或步骤。

### XLSX image references and protected fills / XLSX 图片引用与保护格填充

XLSX image markers resolve relative files beside the actual selected template (or the source Markdown for an ordinary table export). That neighbor takes priority over a same-named working-directory file, even when the neighbor is not a valid image. Only an absent neighbor permits the legacy CWD fallback; absolute paths keep their own identity. A protected cell consumes its input without overwriting its value or inserting a drawing. Its explanatory comment shows readable image basenames instead of internal transport markers or encoded paths and is limited to 500 characters.

XLSX 图片标记中的相对文件首先在实际选中模板旁解析，普通表格导出则在源 Markdown 旁解析。同名工作目录文件不能覆盖该邻居，即使邻居不是有效图片；只有邻居缺席才使用既有 CWD 兼容查找，绝对路径保持自身身份。保护格仍消费输入，但不覆盖原值或插图；说明注释显示可读图片文件名，不输出内部传输标记或转义路径，最长 500 个字符。

### XLSX scalar types / XLSX 标量类型

Whole-cell YAML fills preserve booleans and ordinary numbers as native cell values. Integers with more than
fifteen decimal digits are written as exact decimal strings before serialization; setting a numeric cell's
display format to text is insufficient. Authored numeric strings remain text, including leading zeros.
This does not recover precision already lost when YAML parses a floating-point value.

整个单元格的 YAML 填充保留布尔值及普通数值的实际类型。超过十五位十进制数字的整数在保存前转为精确
十进制字符串，不能仅把数值单元格的显示格式改为文本。原本为字符串的数字仍为文本，并保留前导零。
浮点值在 YAML 解析时已经损失的精度不在此处恢复。

### DOCX style identity / DOCX 样式身份

Every managed style has one identity chain:

```text
semantic key -> request-resolved OOXML styleId -> exact visible w:name
```

- An existing style with the same semantic identity and OOXML type retains its actual `styleId`, direct `w:name`,
  `w:aliases` and formatting. This includes host-specific numeric IDs, localized names, and aliases used to
  recognize a template style. Completion does not rename that style or rewrite its dependent field instructions.
- A newly injected built-in Word style uses its canonical English ID/name when available; an occupied identity
  receives a request-local collision-free ID. A newly injected DocWen style uses the `DocWen...` ID below and the
  exact request locale's name. New styles have no aliases. All twelve shipped locales are required.
- If a managed `styleId` or visible name is occupied by a different identity or OOXML type, DocWen preserves the
  user's style and allocates a request-local collision-free `styleId` for the managed identity. The resolved
  semantic-key-to-styleId map is the only map used by renderers and is recorded with a stable conflict diagnostic.
  DocWen never deletes, renames, retypes, or rewrites the conflicting user style.

语义键通过本次请求解析出的真实样式 ID 绑定样式。已识别且类型相符的模板样式保留原 `styleId`、
`w:name`、`w:aliases` 和格式；本地化名称、宿主生成的数字 ID 及用于识别的别名均不强制规范化。
这样，页眉、目录等域代码中对原样式名称的引用仍指向同一样式。只有缺失样式才按上述注册表补齐，
新增样式不带别名。身份或类型冲突时保留用户样式，并为新增受管样式分配请求内不冲突的 ID。

`Normal`, `DefaultParagraphFont` and `TableNormal` are dependencies of the 43 managed entries. Missing definitions
are completed in the output copy, using a compatible template-owned ID where one exists. Completion preserves an
existing default style of each OOXML type; an injected foundation becomes the default only when that type has no
default. Final validation covers these foundation identities in both `styles.xml` and `stylesWithEffects.xml`.

The primary and parallel registries, their reference stories and the numbering registry are selected by OPC
relationship roles and content types. Completion, saved-package proof and fresh recovery consume the actual part
names; valid relocated registries do not need renaming. Template-owned style references keep their exact physical
provenance when the package is completed and reopened.

主样式、并行样式、引用区域及编号注册表按 OPC 关系角色与内容类型定位。补全、保存后证明和独立恢复都使用
真实部件路径，合法的自定义路径不必改名；模板既有样式引用在补全和重开后仍保持原有物理归属。
`Title` and `Subtitle` are optional template styles, not prerequisites or injected dependencies. The shipped blank
template includes `Title` and therefore produces 47 physical styles after completion; this count is not a requirement
for other templates. Source template bytes and existing style formatting remain unchanged.

Final style validation is scoped to managed identities and newly written direct references. Missing or duplicate
unused template style IDs and wrong-type visible-name collisions are preserved; an ambiguous ID is never reused for
new managed output. Every generated `pStyle`, `rStyle` and `tblStyle` must target one definition of the correct type.
Existing invalid direct references may survive only while the original physical reference element remains unchanged
and attached to the same original paragraph, run or table in the same live request-owned part root. Moving the old
reference into a new owner does not carry its exemption. Its current owner snapshot is used at final
serialization, so filling YAML text on that owner does not reject an untouched bad style reference. Removed or copied
references cannot donate an exemption, even when the replacement has identical XML. Blob-only generic parts retain
allowances only while the same reachable part still owns its original bytes. This provenance is kept in memory,
without persisted bypass attributes. Managed and foundation
identities themselves remain unique and type-checked in both style registries. Note rendering consumes the resolved
managed binding rather than the first visible-name match.

## Complete registry / 完整注册表

### Built-in styles (16)

| Semantic key | styleId | OOXML type | Canonical w:name |
|---|---|---|---|
| `heading_1` ... `heading_9` | `Heading1` ... `Heading9` | paragraph | `heading 1` ... `heading 9` |
| `footnote_text` | `FootnoteText` | paragraph | `footnote text` |
| `footnote_reference` | `FootnoteReference` | character | `footnote reference` |
| `endnote_text` | `EndnoteText` | paragraph | `endnote text` |
| `endnote_reference` | `EndnoteReference` | character | `endnote reference` |
| `caption` | `Caption` | paragraph | `caption` |
| `bibliography` | `Bibliography` | paragraph | `Bibliography` |
| `hyperlink` | `Hyperlink` | character | `Hyperlink` |

### DocWen styles (27)

| Semantic key | Stable styleId | Type | English w:name | 简体中文 w:name | Based on |
|---|---|---|---|---|---|
| `body_paragraph` | `DocWenBodyParagraph` | paragraph | Body Paragraph | 正文段落 | `Normal` |
| `image_paragraph` | `DocWenImageParagraph` | paragraph | Image Paragraph | 图片段落 | `Normal` |
| `code_block` | `DocWenCodeBlock` | paragraph | Code Block | 代码块 | `Normal` |
| `inline_code` | `DocWenInlineCode` | character | Inline Code | 行内代码 | `DefaultParagraphFont` |
| `formula_block` | `DocWenFormulaBlock` | paragraph | Formula Block | 公式块 | `Normal` |
| `inline_formula` | `DocWenInlineFormula` | character | Inline Formula | 行内公式 | `DefaultParagraphFont` |
| `list_block` | `DocWenListBlock` | paragraph | List Block | 列表块 | `Normal` |
| `horizontal_rule_1` ... `horizontal_rule_3` | `DocWenHorizontalRule1` ... `DocWenHorizontalRule3` | paragraph | Horizontal Rule 1 ... 3 | 分隔线 1 ... 3 | `Normal` |
| `table_content` | `DocWenTableContent` | paragraph | Table Content | 表格内容 | `Normal` |
| `table_header` | `DocWenTableHeader` | paragraph | Table Header | 表格表头 | `Normal` |
| `three_line_table` | `DocWenThreeLineTable` | table | Three Line Table | 三线表 | `TableNormal` |
| `table_grid` | `DocWenTableGrid` | table | Table Grid | 网格表 | `TableNormal` |
| `quote_1` ... `quote_9` | `DocWenQuote1` ... `DocWenQuote9` | paragraph | Quote 1 ... 9 | 引用 1 ... 9 | `Normal` |
| `figure_caption` | `DocWenFigureCaption` | paragraph | Figure Caption | 图题 | `Caption` |
| `table_caption` | `DocWenTableCaption` | paragraph | Table Caption | 表题 | `Caption` |
| `equation_caption` | `DocWenEquationCaption` | paragraph | Equation Caption | 公式题注 | `Caption` |
| `code_block_caption` | `DocWenCodeBlockCaption` | paragraph | Code Block Caption | 代码块题注 | `Caption` |

The other nine locale names are stored in their corresponding `i18n/locales/*.toml` `[styles]` registry. Missing
or blank names are contract errors; falling back to another language would change visible output identity.

`FollowedHyperlink`, `In-text Citation`, `Cross Reference`, `Bibliography Heading`, and caption-label character
styles are deliberately outside this registry. Visit state, fields/anchors, citation presentation, and bibliography
headings have separate owners.

## Body placement and sections / 正文插入与分节

Replacing a supported standalone body anchor preserves its section boundary and attached bookmark, comment and
other range markers, including an empty body or a body ending in a table. The same splice is used for structured
clipboard DOCX output. Section properties remain attached to the content they describe; deleting the placeholder
text does not merge its section with the next one.

A generated section break inherits the complete section properties at the insertion position, including header
and footer references, page size and margins, columns, page borders and first-page settings. It does not copy the
document's last section as a default. The requested break type belongs to the new section; an explicit page-number
start remains on the original section and is not duplicated onto its continuation. Repeated breaks apply the same
rule to the current section.

替换受支持的独立正文占位段时，保留其分节边界以及附着的书签、批注和其他范围标记；正文为空或以表格
结束也遵守同一规则。结构化剪贴板生成 DOCX 使用相同插入逻辑。删除占位文字不应合并前后两节。
新增分节从插入位置所在节继承完整节属性，包括页眉页脚引用、纸张、页边距、分栏、页面边框及首页设置，
不使用文档末节代替。分节类型写在新节上；显式页码起始值保留在原节，不在连续的新节上重复重启。

## Placeholder ownership / 占位符所有权

Template filling admits placeholders in ordinary text in supported document stories. A placeholder inside or
crossing a Word-managed region—complex-field instructions or results, a simple field, or a data-bound content
control—fails before rendering with `MD2DOCX-TEMPLATE-PLACEHOLDER-OWNERSHIP`. Nested fields and zero-width field
boundaries retain their ownership. A tab or line break interrupts a placeholder; it cannot join otherwise
separate text into a fill target. The scanner and filler use the same text-span rules.

Body, header and footer stories are identified by their internal OPC relationships and content types, not by
`word/header*.xml` or `word/footer*.xml` filenames. All placeholder, ownership and YAML-link consumers share this
inventory; default, first-page and even-page stories keep their actual part names and hyperlink owners. Invalid or
ambiguous related parts fail before rendering, while unrelated orphan members gain no story ownership.

Fields and bound controls without placeholders retain their instructions, results and bindings. DocWen does not
lock or unlink them, and does not replace only a cached result that Word could overwrite on update. Ordinary
placeholders outside those regions continue to fill through the existing template-selection and conversion flow.

模板填充只处理受支持文档区域中的普通文字占位符。占位符位于或跨过 Word 自动管理区域时，在渲染前
返回 `MD2DOCX-TEMPLATE-PLACEHOLDER-OWNERSHIP`：包括复杂域的指令与结果、简单域以及绑定数据的内容控件。
嵌套域和无可见文字的域边界同样受保护；制表符或换行会打断占位符，不把两侧文字拼成填充目标。
扫描与替换共用同一文本范围规则。没有占位符的域或绑定控件保留原指令、结果和绑定，不锁定或解除域。
这些区域之外的占位符继续按原流程填充，用户选择模板和生成文档的操作不增加步骤。
正文、页眉和页脚以内部 OPC 关系和内容类型确定身份，不依赖惯用文件名。占位符、所有权检查和 YAML
链接共用同一清单，保留默认、首页和偶数页区域的真实部件路径及链接所属部件；歧义或错误的关系在渲染前
拒绝，未被引用的同名文件不会被当作文档区域。

## Completion and rendering / 注入与渲染

The body anchor's direct paragraph and run formatting is projected as OOXML properties, including properties
outside python-docx's high-level API: tab stops, borders, shading, paragraph-mark formatting, highlight, character
spacing, small caps and language. Paragraph style, numbering, section identity, range markers and revision records
are not copied as visual defaults. A target's semantic formatting, explicit inline properties and character style
take precedence; an anchor character style is inherited only when the target has no character style of its own.
Quotes, lists, tables, code and other semantic containers keep their own formatting rules.

正文锚点的直接段落和字符格式按 OOXML 属性继承，包括制表位、边框、底纹、段落标记格式、高亮、字符
间距、小型大写和语言等。段落样式、编号、分节身份、范围标记及修订记录不作为视觉默认值复制。
目标段落的语义格式、显式行内格式及字符样式优先；只有目标没有自己的字符样式时，才继承锚点字符样式。
引用、列表、表格、代码等语义容器继续使用各自格式规则。

Ordinary Markdown body paragraphs carry only explicitly authored direct
paragraph properties from the standalone `{{body}}` anchor. Indentation is
projected from its complete direct `w:ind` attribute set, including
`hangingChars` / `firstLineChars` / `leftChars` / `rightChars`, without
converting character units to fixed lengths. Inherited style indentation is
left unset on the generated paragraph. A custom body style keeps the original
direct attributes and their existing inheritance rules. When Normal maps to
the managed body style, only axes explicitly declared by the anchor are
protected against newly introduced competing style values. This may add a
related source character value, a zero character-unit cancellation, or the
source length fallback for an authored character zero. Character zero cancels
earlier character indentation; it does not unconditionally erase inherited
length indentation. These rules follow
[Office's documented style hierarchy](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/138732dc-507a-4164-af66-808c2fd9f2f9).
The authored attributes remain intact. Unspecified axes keep managed defaults;
other paragraph properties and all template style definitions retain their
inheritance. Semantic structures (lists, tables,
quotes, etc.) retain their own indentation and numbering contracts.

Attachment expansion has its own column layout. The standalone `{{附件说明}}` anchor's effective
first-line origin combines the effective left/start and first-line/hanging indents, resolving
direct formatting, paragraph-style ancestors and document defaults;
paired physical lengths retain the measured geometry saved by Word. Recomputing that geometry
from character metadata and font size can move a real template's label outside its authored origin.
Character-only axes use the attachment font size as a fallback; this coordinate policy is specific
to generated attachment columns and does not rewrite the template's styles or general body inheritance.
Generated paragraphs cancel competing inherited character indents locally with character zeroes,
then set physical hanging indents and literal number padding. The configured
`template_fill.attachment_alignment` chooses `tab` (default) or `spaces`; it applies only while
Gongwen field formatting is enabled, and both Word conversion routes consume the same request snapshot.
The `tab` layout places one left tab stop at the continuation indent and one tab before each name,
replacing the ordinary separator after the period. Earlier authored stops are cancelled locally;
later unrelated stops and shared styles remain intact. No automatic numbering is introduced.
The leading padding loses one half-character cell for every additional number digit; full-width spaces
and half-em EN SPACE express those cells. In `spaces` mode the period is followed by exactly one ordinary U+0020 space.
The generated number prefix suppresses pair kerning (including inherited `11` contraction), while
attachment names retain the template's original run formatting.
An authored hanging indent wider than the required prefix is retained, rounding up only to the next
half-character padding cell. Template styles and unrelated paragraph properties remain intact. A single attachment has no number;
multiple attachments compensate the number width across 9/10 and 99/100. The `tab` layout anchors
the first name line and its continuations to the same coordinate. The `spaces` alternative retains
ordinary editable text and space padding; proportional spacing, mixed scripts and justification
can introduce small differences between its calculated indent and rendered name start.

附件说明按独立列布局处理：从直接格式、段落样式及文档默认值解析左侧与首行／悬挂缩进，保留Word已保存的配对物理长度及实际首行起点；
仅缺少物理长度的字符轴按附件字号换算。该坐标策略仅用于生成附件列，不改写模板样式或正文继承。原悬挂量大于前缀所需宽度时保留，
只按半字宽补位单元向上取整。生成段落局部抵消冲突的继承字符缩进，再设置物理悬挂缩进。
`template_fill.attachment_alignment`提供`tab`（默认）与`spaces`两种布局，仅在公文字段优化启用时生效，两条Word路线读取同一请求配置。
制表位方式仅在名称前插入一个制表符，并将左制表位设在续行缩进处；编号仍用空白补位，不添加编号右制表位或自动编号。
可能截获该制表符的较早模板制表位仅在生成段落中取消，较晚制表位与共享样式保留。空格方式点后固定一个普通半角空格，
序号每增加一位，前置补位减少半字宽；复杂混排和两端对齐可能使实际名称起点与估算缩进略有差别。
单附件不编号；字体、两端对齐及其他模板段落格式保持原样。

`text.heading_numbering_render_mode` is the single renderer choice for newly added heading numbers:
`text` (default) or `word_native`. It never enables `add_numbering` or rewrites existing template numbering.
Native heading numbering writes direct list properties only on headings created by the current render. Its
numbering definitions do not bind the template's shared Heading styles; existing template headings and their style
numbering remain unchanged. The saved package is checked against the captured generated paragraphs rather than
all paragraphs that happen to use the same style.

Numbering parts are selected by the document's unique internal numbering relationship. Existing part paths and
relationships are preserved rather than assuming `word/numbering.xml`; ambiguous or dangling relationships fail
before writeback. Generated headings carry their source outline level directly, without changing the template style.

Every list/heading writer uses the same ordered append operation: picture bullets, abstract definitions, instances,
then the optional `numIdMacAtCleanup`. Existing definitions are preserved. Global package/relationship and numbering
ID ambiguity checks remain strict; semantic heading proof decodes only the instances and definitions actually
referenced by the paragraphs being proved. Unrelated valid full level overrides are retained, while an unmodeled
override in a generated heading's dependency still fails proof before publication.

原生标题编号只写入本次渲染生成的标题段落，不把新编号关联到模板共用的标题样式。模板原有标题及其
样式编号保持不变；保存后的检查定位实际生成的段落，不通过同名样式把模板原有标题算入本次输出。
编号部件按文档唯一的内部编号关系定位，保留原部件路径及关系，不假定文件一定名为 `word/numbering.xml`；
歧义或悬空关系在写回前拒绝。新增标题直接记录源标题级别，不修改模板样式的原大纲级别。
普通列表和标题写入共用编号子元素顺序规则，保留可选 `numIdMacAtCleanup` 在最后。包、关系和编号 ID
歧义仍严格拒绝；标题语义证明只解析被证明段落实际依赖的编号实例及定义，不因无关合法模板的完整层级
覆盖而拒绝转换。生成标题依赖的不受支持覆盖仍须拒绝，不降低为警告。v4 的候选文件由创建作用域在
校验或发布失败后清理，次级清理失败单独报告且不掩盖原始诊断。

`template_fill.gongwen_numbering_comments` is an independent review preference, off by default. Native numbering does not
materialize a text-number anchor, so its comments anchor the first visible heading character instead.
Selecting either mode does not erase the saved comment preference. New text-numbered headings locally
suppress inherited native numbering with `ilvl=0,numId=0`, retaining inherited numbering indentation on
the output paragraph.

The retired `template_fill.gongwen_numbering_text` flag no longer overrides request options or clears comments.
A one-time user-profile migration preserves its old effective output: a legacy native renderer combined with
an enabled (or absent, historically enabled by default) text flag becomes text mode. A disabled legacy flag
preserves the selected renderer. The sparse `text.toml` stores `heading_numbering_migration_version = 1`,
when migrating an existing renderer preference or saving a new renderer choice, so later deliberate native
choices survive restart. Reading a fresh profile does not create user files. Runtime/request overrides
remain authoritative and are not persisted. See the [heading numbering guide](../guides/heading-numbering.md).

Text-mode comments cover only the exact newly inserted number, with the fixed review text; custom Markdown prefixes
without an exact text anchor are preserved and reported as skipped comments. Existing comment attributes and
resources remain untouched. ID reservation shares the note parser's XML integer identity, including XML
whitespace and arbitrarily long leading zeros, while rejecting Python-only or Unicode digit spellings.

The standalone `{{body}}` run may author direct font/character overrides
separate from its paragraph style. Ordinary body text receives only these
explicit run properties (including script-specific fonts and sizes), not
fully resolved/inherited defaults; Markdown's explicit run properties win
per attribute, including child runs inside hyperlinks and semantic wrappers.
Dedicated character styles, including inline code and Hyperlink, retain
control over the properties they explicitly declare; an undefined character-style
property may inherit the anchor's direct property. Script font names and their
theme alternatives are treated as one attribute source. Block semantics retain their separate paragraph
styles; the body anchor does not restyle headings/tables/code blocks.

Body text appended to a Heading uses the same effective font source as an
ordinary body paragraph: the selected body style (including its `basedOn` chain
and document defaults), followed by the anchor's authored direct overrides.
That font is materialized only on the appended runs, preserving explicit inline
properties and character-style declarations. Style emphasis toggles are resolved
before materialization; an undeclared body color uses `auto`, and absent body
emphasis/strike toggles reset Heading inheritance. An unselected-template fallback authors no direct body
font overrides, allowing the request locale's managed body defaults to apply.

Before any Markdown renderer writes content, it completes all 43 styles for the exact request locale. It does not
limit completion to styles observed in the source. Every resulting `w:pStyle`, `w:rStyle`, and `w:tblStyle` reference
must resolve to a style of the correct type.

- Figure/Table/Equation/Code authored declarations use their four dedicated paragraph styles. Renaming
  `listing_caption` to `code_block_caption` changes one identity in place: the registry remains exactly 43 entries,
  and no `List Caption` style or semantic key is reserved.
- `Equation:` and `Code:` mean explicit authored declarations; each may have caption text, an `^id`, or both. Their
  empty-text forms require an ID. Figure and Table declarations require non-empty visible caption text, but
  their IDs are optional. Every valid declaration receives its caption style. It receives a derived field number
  only when the provider-neutral resolved numbering/export plan enables that kind and supplies the exact number;
  disabled captions retain authored content/style and contain no `SEQ`. Only a declaration with an ID is
  addressable. Caption semantic kind and native carrier structure are independent. DOCX order follows the semantic
  kind: a Figure-labelled carrier directly precedes its request-resolved `figure_caption` paragraph, while resolved
  `table_caption`, `equation_caption`, and `code_block_caption` paragraphs directly precede their carrier, including
  cross-type pairs such as Figure plus a native table. The order is not profile-configurable; canonical Markdown
  recovery writes every declaration above its carrier.

  题注使用本次请求解析出的实际样式身份，不要求模板采用固定样式 ID。DOCX 中图题紧随对象，表题、公式题注
  和代码块题注在对象之前；语义种类与对象结构独立。回读 Markdown 时统一恢复题注声明在对象之前的顺序。
- A declaration ID and its structure-owned numbered target semantics follow
  [Markdown compatibility](markdown-compatibility.md). When enabled, its target bookmark belongs to the caption
  paragraph and encloses either the simple `SEQ` field or the complete chapter `STYLEREF`+separator+`SEQ` composite,
  with exact cached result. When disabled, an ID-bearing caption instead has a zero-width navigation bookmark at
  paragraph start and no number/`SEQ`/`REF`. The required `docwen-target-v1:` outer SDT binds exactly that styled caption
  paragraph and one authenticated native carrier; it is internal pairing, not an authored marker or second target. A
  generic object/block anchor is styled as its underlying object and retained by an opaque block-level SDT plus
  custom XML mapping; it receives no bookmark, hyperlink target, caption style, `SEQ`, or `REF` semantics.
- Generated captions require explicit occurrence ownership, as defined by
  [Markdown compatibility](markdown-compatibility.md#generated-caption-ownership--生成题注的所有权). The
  `document-paired-caption-map/v2` records the complete generated caption count and request-owned native SEQ scope;
  each enabled ID-less paired caption
  has a matching `docwen-caption-pair-v1:` SDT. Its fixed direct adjacency, exact resolved style, one closed
  simple-`SEQ` or chapter-`STYLEREF`+separator+`SEQ` materialization, and cached result must also agree. A disabled
  ID-less paired caption retains its independent `document-numbering-occurrence-map/v1` and exact two-block
  occurrence SDT; it has no field, number, target, bookmark, or hidden ID. A fixed template caption remains template
  content even if it shares that style and has a valid `SEQ` field. Missing ownership, reversed/opposite-side
  placement, an intervening block, missing/unproved carrier, mismatched field/occurrence map, or multiple pairing
  claims fail closed; style and adjacency alone never establish ownership.

  本次生成的题注必须有明确的出现所有权，所有权表记录完整题注总数，启用编号且无 ID 的配对题注由对应摘要
  SDT 绑定题注和对象；顺序、真实样式、域及缓存结果也须相符。禁用且无 ID 的配对题注继续由独立出现表和
  两块 SDT 证明，不产生编号或隐藏 ID。模板固定题注即使采用同一样式并含合法 `SEQ`，仍属于模板内容。
  缺失所有权、错误顺序或对象、域及配对证据不符均失败，不靠样式或相邻位置认领题注。
- The exact caption style means the request-resolved style ID, not a requested-ID prefix. If any caption is rendered,
  a separate `document-caption-style-binding-map/v1` custom XML item persists exactly four ordered bindings
  (`figure_caption`, `table_caption`, `equation_caption`, `code_block_caption`) with each semantic key, resolved
  style ID, and visible name. This is style identity only, never pairing/target/ID metadata. On save/reopen, every
  bound style must be one exact paragraph style with one exact direct name; existing aliases are preserved but
  never used to rebind its identity. Every caption must
  carry the matching exact direct `pStyle`. A non-destructive collision may therefore use, for example,
  `DocWenTableCaptionDocWen1`; the preserved conflicting `DocWenTableCaption` never regains authority through prefix
  matching or its visible name.
- A soft semantic reference that uniquely selects an ID-less Heading uses static cached number text in the required
  non-target soft-reference SDT/map. It never auto-writes an ID or creates a bookmark/REF. The Alias retains the
  surrounding paragraph's character formatting; no `Cross Reference` named style is injected. If that metadata
  cannot be emitted and recovered exactly, conversion fails rather than flattening the authored token.
- Ordinary Markdown links use the request-resolved `hyperlink` character style while retaining explicit rich-run
  formatting. Each hyperlink run has exactly one `rStyle` targeting that style's actual ID, including a preserved
  template ID or a collision-free injected ID. Code, highlight, superscript, and subscript labels use direct run
  properties so they do not create competing character-style references. Code properties are projected from the
  request-resolved `inline_code` style and its inheritance chain; configured defaults are used only when no
  compatible style exists. Until clickable OMML is a separately frozen interoperability contract, inline math
  inside a link is preserved visibly as `$...$` text rather than silently flattened or emitted as an ambiguous
  hyperlink/math structure.

  普通 Markdown 链接使用本次请求解析出的 `hyperlink` 字符样式，保留显式行内格式。每个链接 run 只有一个
  `rStyle`，指向模板保留或新补齐样式的真实 ID，不要求固定为 `Hyperlink`。代码、高亮、上标和下标通过直接
  属性呈现，不叠加第二个字符样式；代码属性来自已解析的 `inline_code` 样式及继承链，仅无兼容样式时使用
  配置默认值。链接内公式保留为可见的 `$...$` 文字，不生成尚无独立互操作合同的可点击 OMML。
- Table header paragraphs use `DocWenTableHeader`; table body paragraphs use `DocWenTableContent`.
- Markdown quotes use Quote styles for prose. Heading, Code Block, List Block and Table children retain their
  semantic styles and native numbering; an optional left-border accent on paragraph children follows the
  effective Quote style inheritance and respects the child's direct or inherited border, including `none`/`nil`.
  A list item has one native marker; continuation paragraphs explicitly disable inherited numbering.
  Ordered starts and native numbering overrides determine their visible ordinals.
  Nested branches with conflicting marker formats receive independent native definitions.
- Markdown and DOCX structures are not one-to-one. DOCX-to-Markdown uses currently recognizable paragraphs,
  numbering, tables and code to produce readable content. Quote/list nesting and Markdown spelling may change;
  this normal mapping needs no conversion-loss warning. Body content, order, literal code and list/table data
  remain meaningful validation targets. Existing authored-ID, navigation and fenced-source contracts keep their
  independent integrity checks; ordinary quotes add no container ledger or mechanical bookmark protocol.
- For the explicitly selected built-in `three_line_table` key, multi-row column headers project their complete
  lower boundary and wide group headings' lower edges after native merges are finished. A group ends above the
  complete header boundary and spans more than one column; single-column intermediate headings get no added line.
  The renderer walks physical `w:tc` cells, including the last `vMerge` continuation, rather than merged proxy aliases.
  It copies all separator attributes from the resolved style's `firstRow` cell-bottom rule, following `basedOn`
  when needed. A missing, ambiguous or cyclic rule grants no fallback line; explicit template `none`/`nil` opts out
  of this projection and keeps its exact declaration. Existing direct bottom edges win. Only non-boundary rectangle
  bottoms receive `nil` to suppress an inherited first-row line; interior vertical-merge edges remain untouched.
  Word treats direct `none` as style fallback and `nil` as suppression, so these spellings are not interchangeable
  ([Microsoft's cell-border behavior](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/7c791c5d-44c3-4fe8-abdd-8f136761bb93)).
  Template/style definitions and outer borders remain intact. Zero/one-row headers, other table styles and selection
  by visible name alone keep their existing behavior. Header roles and native `tblHeader` repetition are unchanged.
  Projection also opts out when the resolved style or its `basedOn` chain declares other horizontal cell edges
  (including conditional rules), table `insideH`, or nonzero/unknown cell spacing. Those declarations, including
  explicit `none`/`nil`, express independent template intent that a new direct `nil` could suppress; keeping the
  style XML alone would not protect its appearance. Outer table top/bottom borders do not prevent projection.
  The known DocWen direct fallback can supply its own separator only when the selected style is unavailable;
  the actual default table style still undergoes the same conflict and explicit opt-out checks.
- Existing compatible custom formatting wins over DocWen defaults. Defaults are applied only when a style is
  newly created.

显式选择内置 `three_line_table` 时，多行列表头在完成原生合并后绘制完整下边界；提前结束且跨多列的分组标题另有
底线，单列中间标题不新增线。边框落到实际物理单元格的矩形底边，包括 `vMerge` 的末行续格，不使用合并代理别名。
线型、颜色、粗细及其他属性来自已解析样式的 `firstRow` 单元格底线，并按需沿 `basedOn` 继承；规则缺失、歧义或
循环时不猜测默认线。模板显式 `none`/`nil` 不参与本次投射，原声明保留；已有直接底边优先。仅非边界矩形底部写入
`nil` 以屏蔽首行条件误线，跨行合并内部边缘不改。Word 的直接 `none` 会回退样式，`nil` 表示抑制，不能互换。
模板样式定义和外框不变；零／单行表头、其他表格样式、仅按可见名称选择的路径保持既有行为。表头角色与跨页重复策略
仍独立于这些边框。
若已解析样式或 `basedOn` 链另有横向单元格边框（包括条件规则）、表级 `insideH` 或非零／未知单元格间距，
则保守跳过投射。这些声明包括显式 `none`/`nil`，不能由新增直接 `nil` 抑制；仅保留样式 XML 不足以保护其外观。
表级外框上／下边不阻止投射。
仅目标样式不可用时，已知的 DocWen 直接回退可提供自身分隔线；实际默认表格样式仍接受相同的冲突与显式禁用检查。

## Existing note parts / 既有注释部件

With the typed-note input extension enabled, `[^id]` and `[^footnote:id]` are footnotes, while
`[^endnote:id]` is an endnote. `[^endnote-id]` is an ordinary footnote ID, never an implicit endnote.
Disabled input treats all labels as ordinary footnotes. DOCX → Markdown emits the canonical colon form when the
typed-note output extension is enabled; disabled output uses ordinary `endnote-` footnote IDs and reports the lost
note kind. Input and output are independent request-scoped policies. Footnotes and endnotes are numbered independently from 1 in first-reference
order, and repeated references reuse the first number. Missing definitions, duplicate definitions, and collisions
between default and explicit footnote IDs fail closed. Continuation content indented by two spaces or a tab remains
inside the definition and is not reinterpreted as a heading, caption, or semantic reference. Normalization is scoped
to the conversion request and never rewrites the source Markdown or its authored IDs.

The four built-in note styles (`FootnoteText`, `FootnoteReference`, `EndnoteText`, and `EndnoteReference`) are always
completed, even when the source contains no new note. Their presence is not evidence that note content survived.

Template notes are preserved without imposing a whole-template compliance gate. When no new note is materialized
(including metadata-only templates), DocWen does not audit the template's existing note graph. When extending one note
domain, it checks that domain's part ownership, content type, root and unambiguous integer IDs. Separator,
continuation-separator and continuation-notice identity comes from `w:type`, independently of the numeric ID: positive
special-note IDs are occupied IDs, not normal notes to overwrite. All existing IDs and numeric reference IDs across
package stories are reserved; the lowest unused positive ID is allocated independently in each domain. OOXML note IDs
use the signed 32-bit XML Schema integer lexical contract (XML whitespace is collapsed, ASCII signed digits are accepted);
Python-only underscore or Unicode-digit spellings never join a new note's identity. Missing or
noncanonical separators and unrelated broken template references/resources are preserved without repair. Ambiguous
IDs or part ownership that prevent safe append still fail closed, without auditing the untouched opposite domain.
The new normal body and its main-document native reference use the same ID and are checked again before atomic
replacement. Repeated new references use the existing NOTEREF projection; final output must contain exactly one native
reference per new body. A failure cannot publish only one side of a new note.

Existing rich note bodies are preserved as OOXML, including blocks, runs, hyperlinks, drawings, and every reachable
note-part relationship. Resources unreachable from the package relationship graph remain outside python-docx's save
contract; preserving an existing defect does not promise to recover an already orphaned ZIP member. DocWen neither flattens the body to text nor deletes, renumbers, or recreates existing notes.
Relationship IDs are allocated against the complete existing part, not only relationships created during the current
request. Word, WPS, and LibreOffice must each open, save, reopen, and retain the note body, reference, relationship,
and ID graph; a headless check that only sees the four styles is not a host-fidelity gate.

## Bibliography placeholder / 参考文献占位符

`{{ bibliography }}` must be the sole visible content of one direct main-document paragraph. A bibliography input
is already presented data, not raw CSL: DocWen does not select a citation style or run a CSL processor.

The closed bibliography payload uses media type
`application/vnd.docwen.semantic-bibliography+json` and contains ordered entries. Each entry has a portable
`item_id` and one or more typed runs; each run contains non-empty `text` and optional `bold`, `italic`, and absolute
`http`/`https` `href`. On the active v4 `convert.markdown.to_docx` route it is not an independent Machine input: at
most one payload is embedded as a `role=bibliography` resource inside the exact-one `neutral_document`, alongside
the exact-one `numbering_export_plan`. An optional independent `role=bibliography` input belongs only to separately
identified legacy/other capabilities that still declare that slot. `citation_style` remains undeclared and is
rejected until it participates in an implemented citation-processing contract.

The resource is strict UTF-8 JSON, at most 8 MiB, rejects duplicate keys and non-finite numbers, and has this exact
closed shape (all unshown properties are forbidden):

```json
{
  "schema": "docwen.semantic_bibliography.v1",
  "entries": [
    {
      "item_id": "smith2025",
      "runs": [
        {"text": "Smith, A. "},
        {"text": "Neutral documents", "italic": true, "href": "https://example.org/neutral-documents"},
        {"text": "."}
      ]
    }
  ]
}
```

An explicit `{{ bibliography }}` paragraph is authoritative. Built-in templates contain title/body placeholders;
a non-empty resource may synthesize a bibliography paragraph only immediately after one unique direct-body
body marker from the frozen shipped-locale alias set (`body`, `Inhalt`, `cuerpo`, `Corps`, `本文`, `본문`, `Corpo`,
`Текст`, `Nội dung`, `正文`, `المتن`) in the request-owned document. If neither marker is unique, conversion fails; no
template filename, ID, or hash may be used to guess placement. An absent or empty resource with no bibliography
marker is a no-op. An explicit marker with an absent or empty resource is removed by the bibliography owner.

Replacement is atomic and follows these rules:

1. Validate the complete resource, all item IDs/runs/links, and the unique direct-body placeholder before changing
   the DOCX tree.
2. Empty input removes only the placeholder. A `sectPr` on that paragraph must be safely transferred to the
   immediately preceding direct-body paragraph; otherwise conversion fails rather than losing section semantics.
3. Non-empty input creates one paragraph per entry, deep-copies the placeholder's complete `pPr`, and renders the
   typed bold/italic/hyperlink runs. A copied `sectPr` appears only on the final entry.
4. A custom placeholder style is preserved. Only an unstyled generic fallback may use built-in `Bibliography`.
5. The preceding “References”/“参考文献” heading is outside the fragment and is never restyled or replaced.

## Resolved structured numbering boundary / 已解析结构化编号边界

The normative boundary is [Resolved structured numbering and export plan](structured-numbering-phases.md). The
upstream semantic provider owns the selected profile and the five independent
enable/counter/format/label/start/reset/scope/chapter/separator rules. DocWen accepts the already-resolved document and plan, materializes enabled Heading `numbering.xml`/list
semantics, enabled caption simple `SEQ` or chapter `STYLEREF`+separator+`SEQ`, navigation bookmarks, numbered `REF`
cached results, and this managed style registry, and never becomes the rule owner.
Font, position, and spacing remain Export Style concerns.

No title-text or language heuristic may infer a number or phase. `## 2.3 标题` keeps the indivisible authored title
`2.3 标题`; if Heading numbering is enabled, the derived prefix and that title coexist. Disabled numbering and an
empty Heading-level template both mean no materializable number and semantic references fail with
`docwen.markdown.cross_reference.unnumbered_target`; ordinary links still navigate. Changing enablement/profile is a
zero-Markdown-diff operation. Source-mutating add/remove/regex-cleanup controls are not part of this port.

## Acceptance / 验收

- blank four-style mother template, all twelve shipped templates, and a user template missing managed styles;
- exactly 43 managed identities, exactly 47 total styles for the blank mother template, correct types and no
  aliases on newly injected styles;
- preserved recognized template IDs, names, aliases, formatting and dependent style fields; canonical IDs/names
  and exact locale names for newly injected styles;
- deterministic conflict mapping and diagnostics without deleting or rewriting user formatting;
- each caption, table header/body, inline formula/code, link, and bibliography run references a real style;
- enabled semantic caption bookmark/field/`REF` plus its required two-object outer SDT, disabled ID-bearing
  zero-width navigation bookmark, disabled ID-less occurrence map/SDT, and ordinary-anchor SDT/target-map
  projections, survive save/reopen; the separate closed four-entry caption-style binding map authenticates exact
  resolved styles for both addressable and ID-less captions, including request-local conflict IDs; Markdown emits
  no extra pairing token, ID-less captions create no target bookmark; enabled ID-less captions use proved fields and
  disabled ID-less captions use only their independent pairing authority. All retain fixed physical order; ordinary
  anchors create no bookmark or
  field, 128-character IDs round-trip, and deterministic
  bookmark/tag collisions fail;
- five-kind enable on/off plus Heading-level-template-empty: enabled Headings use exact `numbering.xml`/list
  semantics and enabled captions use matching simple/chapter field forms; disabled cases retain styles/navigation
  but create no number or
  `REF`. The authored Heading `2.3 标题` is never split or cleaned, and toggling the plan yields byte-identical
  Markdown;
- DOCX-to-neutral separates numbering only from proved list/`SEQ`/`REF`/bookmark semantics. An ambiguous visible
  prefix remains authored text plus diagnostic, and canonical Markdown never receives a materialized number;
- bibliography empty/non-empty, custom pPr, `sectPr`, bold/italic/link, save/reopen and heading independence;
- empty/paragraph/table-ending body insertion, original range markers and current-section inheritance, including
  header/footer references, margins, first-page settings and page-number continuation;
- direct body paragraph/run formatting and semantic precedence; empty official-field cleanup retains containers
  with bookmarks, comments, content controls or other non-text structure;
- ordinary and nested fields, split field instructions, simple fields, data-bound controls, placeholders crossing
  their boundaries, and unaffected ordinary placeholders; ownership failures produce no document artifact;
- pre-existing footnote/endnote ID collisions, rich bodies, hyperlinks/drawings/relationships, atomic reference/body
  allocation, and unchanged reserved separator entries;
- source and packaged conversion, headless OOXML inspection, round-trip, then separately bound Word, WPS, and
  LibreOffice open/save/reopen.

模板保真验收检查最终保存再打开的文档：原样式身份、别名及相关域引用不变，新增标题编号不影响原标题；
空正文、表格结尾及多次分节均保留页面设置与范围标记；正文直接格式遵守语义优先级；空字段清理保留非文字
结构；域或绑定控件中的非法占位符明确失败且不生成产物。XML 检查与宿主软件打开、保存、重开分别验收，
不能用 XML 断言代替视觉与域更新验证。

Template-generation scripts are maintenance tools, not runtime evidence. Any registry, localization, placeholder,
anchor, bookmark, or rendering change requires focused OOXML tests, packaged-resource verification, and the Word,
WPS, and LibreOffice three-viewer open/save/reopen gate.
