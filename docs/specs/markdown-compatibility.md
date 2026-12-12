# Markdown compatibility / Markdown 兼容

## Leading YAML properties and thematic breaks / 开头的属性与分隔线

A properties block starts on the first physical line with `---` and ends at the first unindented
`---` or `...` line. Both markers allow trailing spaces or tabs. A leading BOM is accepted.
The text between the markers must be a YAML mapping or contain only whitespace. Prose, headings
alone, lists, and malformed YAML remain Markdown. An empty properties block ends at the adjacent
closer. All following text, including a later thematic break, belongs to the body.

The heading, proofreading, link and table readers use this boundary. A complete, unquoted image
value such as `cover: ![[照片.png]]` belongs to its property. Template fields read supported YAML
values, and an opaque tag or a complex property key does not invalidate unrelated fields.

属性块须从第一行的 `---` 开始，以第一个独占一行且未缩进的 `---` 或 `...` 结束。标记后允许空格或制表符，
文件开头允许 BOM。两行之间必须是 YAML 映射或空白。普通正文、单独的标题、列表和语法损坏的 YAML 按 Markdown
处理。紧挨着的结束标记关闭空属性块，后面的分隔线仍属于正文。标题编号、校对、链接和表格转换共用同一边界。
类似 `cover: ![[照片.png]]` 的完整图片属性值留在属性块内。模板可继续读取有效字段，即使同一块还含有不支持的标签或复杂键。


DocWen supports a documented Markdown subset for conversion to and from office formats. Route options freeze syntax, link, image, numbering and template behavior per request.

DocWen 为 Office 双向转换支持一组明确的 Markdown 子集。语法、链接、图片、编号和模板行为在每个请求开始前冻结。

## Callout presentation / 提示块呈现

In the main document story, a blockquote's initial `[!type]` header is rendered as ordinary quote content. The custom title remains a separate editable paragraph; the type and optional `+`/`-` source state move to a native Word comment on the title or first content paragraph. Unknown nonempty type identifiers are retained. Nested quotes, lists and tables keep their native content; Word always displays the expanded body. Escaped markers, inline/fenced code and markers elsewhere in prose remain literal. Footnote/endnote callouts use readable type labels instead of comments, with a `CALLOUT-NOTE-TEXT` diagnostic identifying the notes; this does not introduce comments in note stories.

DOCX export back to Markdown does not infer callouts from comments or textboxes. Ordinary source block IDs remain recoverable, but a converted callout returns as a regular blockquote, without regenerating its type/folding marker. This is intentionally not a lossless callout round trip.

Note-story fallback preserves code text and formula leaves as readable LaTeX (`$…$` / `$$…$$`), including formulas in ordinary note paragraphs. This is text preservation, not native OMML formula formatting in footnotes/endnotes.

正文引用块首行的 `[!type]` 转为 Word 普通引用内容，自定义标题保留为可编辑段落，类型和可选 `+`／`-` 状态放入标题或首个内容段落的原生批注。未知非空类型保留；正文始终展开。转义、代码及普通文本中的标记不变；脚注／尾注中的提示块降级为可读的类型文字，并通过 `CALLOUT-NOTE-TEXT` 指明受影响的注释，不伪造批注。Word 回转不从批注或文本框推断 callout，普通块 ID 仍保留，但类型和折叠标记不再生成。

## Spreadsheet image text / 表格图片与文本

Markdown-to-XLSX treats template-declared images and images produced by the active link policy as drawings separate from the final cell text. Temporary scoped/quoted image markers remain outside openpyxl while YAML, row/column filling and merges are planned. Only surviving cell drafts are consumed, then the actual text is checked against Excel's 32,767 UTF-16-unit limit before assignment and again before save. Internal marker length does not reduce a user's text capacity. A genuine overflow still fails without replacing an earlier published workbook. Authored marker-like text does not acquire permission to read an image, and repeated trusted image occurrences retain separate drawings.

Markdown→XLSX 将模板自身声明的图片及当前链接策略生成的图片作为独立 drawing 处理。YAML、纵横填充及合并阶段的临时图片标记保存在工作簿外；只处理最终仍存在的单元格草稿，再对实际文本执行赋值前和保存前的 32767 UTF-16 单元检查。内部标记长度不挤占正文容量，真实超限仍明确失败并保留既有产物。正文中的字面标记不获得读图权限，重复的受信任图片分别保留 drawing。

## Ordinary links and heading navigation / 普通链接与标题导航

Authored ordinary Wiki and Markdown links independently support `keep`, `extract_text`, `extract_address`,
`remove` and `hyperlink`. The main mode defaults to `hyperlink`; each syntax has its own fallback setting,
`wiki_hyperlink_fallback` or `markdown_hyperlink_fallback`, defaulting to `extract_text`. Fallback choices are limited to
`keep`, `extract_text` and `extract_address`. Keeping preserves the whole original syntax, extracting an address
keeps the source destination and fragment rather than a resolved absolute path, and removal includes the display
text. Unsupported or unresolved hyperlink destinations use the selected fallback, not an implicit removal.
These policies cover the existing parser-owned ordinary inline Wiki/Markdown constructs. Reference-definition
and autolink syntax keep their existing handling; bare-URL conversion remains a separate default-off option.
Text extraction in used YAML fields and spreadsheet cells projects Markdown label formatting as visible text,
while kept source syntax and literal Wiki alias punctuation remain unchanged.
Wiki recognition follows backslash parity at the opening punctuation: `\![[Note]]`
and `\\\![[Note]]` contain ordinary navigation after a literal exclamation mark,
while `![[Note]]` and `\\![[Note]]` contain an embed. An escaped opening bracket
such as `\[[Note]]` stays literal. Conversion, embed recursion, source ownership
and authenticated Machine bindings share this boundary; escaped text does not
authorize a resource read or become an image binding.

Wiki 识别在起始标点处按反斜线奇偶判断：`\![[Note]]` 与 `\\\![[Note]]`
表示字面感叹号后的普通导航，`![[Note]]` 与 `\\![[Note]]` 才是嵌入；
`\[[Note]]` 这样的转义起始方括号保持字面内容。转换、嵌入递归、源码归属
和经过认证的 Machine 绑定共用此边界；字面转义内容不会获得读取资源或图片绑定权限。

Plain labels in fields, cells and heading-link fallbacks use the same inline text rules as DOCX hyperlinks:
formulas retain readable LaTeX, line breaks become spaces, and unhandled inline syntax stays literal. Leading heading
or list markers within a label remain part of its text.

For authored Markdown-to-DOCX, an ordinary same-document fragment can target a unique rendered heading. The
decoded fragment can match its exact title or a lowercase form with punctuation removed and spaces replaced by
hyphens. When DocWen removes or replaces an existing number, the original and cleaned titles both qualify if
they identify a single heading. The newly generated numbering is presentation only. Inline formulas contribute
their readable LaTeX without the surrounding dollar signs. For example, `# Project $x^2$` can be linked as
`[Jump](#project-x2)`. A matched heading receives a Word bookmark. The link opens that bookmark after saving
and reopening the DOCX. Missing and ambiguous matches use the configured fallback.

When combining Markdown with repeated titles, give each ATX heading a different ID. For example, write
`# Overview {#overview-one}` and `# Overview {#overview-two}`, then link to them with
`[First overview](#overview-one)` and `[[#overview-two|Second overview]]`. Both Word headings display
“Overview”. Add the ID after the title, separated by a space. The ID uses 1 to 128 ASCII letters, digits or
hyphens and is case-sensitive. A declared ID takes precedence over a matching title or slug. If the same ID
is declared twice, links to that ID use the configured fallback. A thematic break is a visual separator. The
exporter uses the IDs to distinguish the combined headings.

合编中有同名标题时，在每个 ATX 标题的文字后加空格和不同的 ID，例如 `# 概览 {#overview-one}` 和
`# 概览 {#overview-two}`。`[第一处概览](#overview-one)` 和 `[[#overview-two|第二处概览]]` 分别跳转到对应位置，
Word 中两个标题都显示为“概览”。ID 由 1 至 128 个 ASCII 字母、数字或连字符组成，区分大小写。显式 ID 优先于
标题文字和由标题生成的链接地址。同一个 ID 声明两次时，链接按所选的回退方式处理。Markdown 分隔线只用于分隔显示。

This heading ID syntax is available on authored Markdown-to-DOCX exports. The resolved numbering route and
the optional Number Suite captions/references dialect retain their own semantic input syntax. When the export
can load embedded local Markdown, any `![[` spelling disables title-based jumps. Declared IDs work for the
main Markdown because the converter checks heading ownership before expanding the embeds. Ordinary links to
`^block` IDs use the configured fallback.
Generated ordinary navigation links carry their original fragment as a standard Word tooltip. On DOCX-to-Markdown,
that hint is used for a readable ordinary-link projection after proving a unique, balanced whole-heading bookmark
and a unique visible heading matching the hint.
Foreign/missing hints, explicit IDs that differ from the heading title or slug, ambiguous or changed headings,
partial or crossing ranges and unsupported title structures fall back to visible text.

For XLSX, only a final cell consisting entirely of one supported hyperlink receives a native cell hyperlink.
Any surrounding text or multiple links uses each occurrence's fallback, preserving text and order rather than
choosing the first target, making unrelated text clickable, or splitting the workbook structure. CSV has no
native hyperlink representation and uses the fallback for every hyperlink-mode occurrence. Links are not emitted
as `HYPERLINK` formulas. Final restored text still passes the existing Excel capacity checks before publication.
YAML values used in templates follow the same independent policies and the same final-cell rule; existing template
text is not reparsed as Markdown. Conversion does not rewrite the source files or fetch link destinations.
XLSX-to-Markdown also retains display text and allowed external native hyperlink destinations with escaped labels
and URI targets. An external hyperlink can store the URL and its fragment separately. Export joins them so the
link opens the same section. Conflicting fragment values fall back to the display text.
It does not evaluate `HYPERLINK` formulas or guess worksheet-location/relative targets; unsupported
native destinations remain visible text. This does not promise lossless import of every foreign Office link form.

普通 Wiki 与 Markdown 链接各自支持 `keep`（保留原样）、`extract_text`（提取文字）、`extract_address`
（提取地址）、`remove`（连同显示文字删除）和 `hyperlink`（生成超链接）。主模式默认 `hyperlink`；
`wiki_hyperlink_fallback` 与 `markdown_hyperlink_fallback` 各自默认 `extract_text`，可选值仅为 `keep`、
`extract_text`、`extract_address`。保留原样保存完整源语法；提取地址保留源目标和锚点，不替换为解析后的
绝对路径。无法生成超链接时遵守对应回退，不隐式删除链接。
字段、单元格和标题链接回退中的纯文本标签使用与 DOCX 超链接一致的行内文字规则：公式保留可读的
LaTeX，换行转为空格，未解析的行内语法保留原文。标签开头的井号或列表标记仍是标签文字的一部分。

源 Markdown→DOCX 的同文档片段可跳转至唯一已渲染标题：解码后的片段须精确匹配可见标题，或匹配简单
slug（转为小写、去除标点、空格换为连字符）。输出使用独立的 Word 书签和原生内部链接，保存并重开后仍
有效；缺失或重名目标按回退方式处理，不按出现顺序猜选，也不搜索其他文件制造文内目标。

当前嵌入来源保护采用保守策略：正文含 Wiki 嵌入拼写 `![[` 时，本次转换的普通标题内部跳转均使用回退，
包括 Wiki 图片和字面示例中的该拼写。在来源身份未得到证明前，不将嵌入文档中的标题误作根文档片段的目标。
普通 `^block` 链接仍不可导航；已有块 ID 恢复、语义 `@[[...]]`、冻结 v3 以及独立验证的 resolved-v4
输入合同不变。因此尚不支持完整的跨嵌入标题／块导航，也不新增普通链接 Markdown 无损往返承诺。
生成的普通导航链接以标准 Word tooltip 保留原始片段；反向导入只在书签完整唯一、实际可见标题唯一且与提示
匹配时投影回 Markdown 链接。提示及书签均是不可信文档内容，不是认证或冻结恢复证据；外来、缺失、含糊、
已改写或无法证明的结构仅保留可见文字。XLSX 反向转换也保留受支持的原生外链文字和目标，但不执行
`HYPERLINK` 公式，不猜工作表内部位置或相对目标；不承诺任意外来 Office 链接无损往返。
如果工作簿把外链网址和章节锚点分开保存，导出的链接仍会跳到原章节。两处记录的锚点冲突时仅保留显示文字。

XLSX 只为最终完整单元格中的一个受支持链接生成原生超链接；混合正文或多个链接时逐个采用回退，保留
文字和顺序，不选取首个目标、不让无关文字可点击，也不拆分工作簿结构。CSV 没有原生超链接，始终采用
回退；不生成 `HYPERLINK` 公式。恢复后的最终文字仍须通过既有 Excel 容量检查。模板实际使用的 YAML
值遵守同一独立策略和最终单元格规则，模板原有正文不作为 Markdown 重解析。转换不改写源文件，也不访问
链接目标内容。

## Supported structures / 支持结构

- headings, paragraphs, emphasis, code, quotes and horizontal rules;
- ordered and unordered lists with nested continuation handling;
- tables, including the documented merge markers;
- links, wiki links, embedded resources and request-scoped link policies;
- YAML front matter and template field projection;
- inline/block formulas and supported note forms;
- local images, optional Base64 output and OCR sidecars where the route declares them.
- authored `Figure:`, `Table:`, `Equation:`, and `Code:` declarations with distinct DOCX paragraph styles, plus
  structure-owned Heading and caption semantic targets;
- one exclusive `{{ bibliography }}` template paragraph when an already-presented typed bibliography resource is supplied.

Inline formatting containers, including highlight, underline, superscript and subscript, recursively retain their
supported formulas, images, hyperlinks and note references. Image descriptions belong to each authored occurrence,
including mixed Wiki/Markdown images, repeated resources and explicit empty Markdown alt text. Task-list items
retain their visible `[ ]` / `[x]` state, child blocks and order using native lists; the state markers are text,
not interactive Word controls.

高亮、下划线与上下标等行内样式容器递归保留受支持的公式、图片、超链接及注释引用。图片描述按源码中的
每次出现绑定，覆盖 Wiki/Markdown 混排、重复资源及显式空 alt。任务项使用原生列表保留可见的 `[ ]` / `[x]`
状态、子块与顺序；状态标记为文本，不承诺 Word 交互控件。

The supported inline HTML formatting tags are `<u>`, `<sub>`, `<sup>`, `<del>`, `<mark>`, `<strong>` and `<em>`,
without attributes. They accept nested supported inline content and are recognized before generic HTML. Code and
escaped tags remain literal. Markdown export keeps the configured marker choices where those delimiters are
unambiguous; adjacent different emphasis runs, intraword underscores and formatted boundary whitespace use the
equivalent HTML tags instead of adding spaces or losing formatting. Body, table, list, quote and note text use the
same run-property resolver and serializer. Character styles follow their explicit `basedOn` chain; direct off values
override inherited formatting. Paragraph/default presentation and recognized code/quote character-style defaults do
not invent authored emphasis. Unknown style IDs and independent style roots do not inherit unrelated Normal properties.

无属性的 `<u>`、`<sub>`、`<sup>`、`<del>`、`<mark>`、`<strong>`、`<em>` 作为行内格式解析，支持嵌套；
代码和转义标签保持字面量。导出在合法位置使用已配置的 Markdown 标记，在相邻强调、词内下划线或格式化首尾
空白等无法无歧义表达的位置使用等价 HTML，不通过增删文字修补标记。正文、表格、列表、引用及注释共用行内属性
解析和序列化；字符样式按明确的继承链求值，直接关闭优先。段落／默认外观和代码／引用字符样式的默认装饰不冒充
作者强调；独立根样式、无效样式 ID 不猜测继承 Normal。

ATX Heading levels 1..6 follow CommonMark; levels 7..9 are DocWen extensions that map one-to-one to Word
`Heading 7`..`Heading 9`. Ten or more leading `#` markers remain visible paragraph text. DOCX import resolves both
direct `outlineLvl=0..8` values and outline levels inherited through paragraph styles.

When extended headings are enabled, the same H7–H9 grammar applies at the document root and inside quotes,
list items and their supported nesting, with or without an authored ID. When disabled, those lines remain
paragraph text in every container. Empty ATX headings still count as headings; adding a number retains the
required separator after the opening hashes and preserves closing hashes, container prefixes and line endings.
A single initial UTF-8 BOM remains part of authored-source identity and offsets; the AST projection consumes
that encoding signature before interpreting the first block. A BOM inside document content remains literal text.

扩展标题开启时，H7–H9 在文档顶层、引用、列表项及受支持的嵌套中使用同一语法，不以是否带作者 ID 区分。
关闭时，这些行在各类容器中都保持普通段落。空 ATX 标题仍参与标题计数；添加编号保留开启井号后的必要
分隔空格，以及关闭井号、容器前缀和原换行。
单个起始 UTF-8 BOM 保留在源文件身份和坐标中；AST 投影先消费这个编码标记再识别首块，正文内部的 BOM
仍保持字面文字。

Setext headings use the parser's complete paragraph and underline grammar, including multiline titles. Code
examples, lists and ATX headings cannot be reclassified by a text preprocessor. Heading/body merging applies only
to an actual heading followed immediately by an ordinary paragraph; blank lines and other block types stop it.
The punctuation policy reads the heading's inline text. A trailing formula or image is not discarded to find an
earlier punctuation mark. Each thematic break retains its own marker and adjacency at parsing time, so literal
examples and Setext underlines cannot shift another break's action. Inline `<br>`, `<br/>` and `<br />` remain
line breaks inside their heading, table cell or link; code and formula contents stay literal.
DOCX import serializes line breaks inside a heading as `<br>` so a second conversion retains one heading. Formula
paragraphs use the same text renderer as ordinary paragraphs, preserving inline code, accepted revisions, links,
notes and text on both sides of a run's break or tab under the selected formatting policy.

Setext 标题按解析器的完整段落及下划线语法识别，支持多行标题；代码示例、列表及 ATX 标题不会被预处理改成
另一种块。标题合并只作用于实际相邻的标题与普通段落，空行和其他块类型会阻止合并。标点策略读取标题行内
文本，标题末尾的公式或图片不会被忽略以寻找更早的标点。分隔线在解析时绑定自身标记与相邻关系，代码和
Setext 下划线不会错移其动作。行内 `<br>` 在标题、表格单元格和链接中仍是换行，不会提前拆分物理行；
代码和公式中的字面内容不改写。
DOCX 导入把标题内换行表示为 `<br>`，再次转换仍保持一个标题。公式段落复用普通段落的文本渲染器，按所选
格式策略保留行内代码、接受的修订、链接、注释，以及同一文本片段换行或制表符两侧的内容。

Page breaks are read in native run order by the shared rich-text walker. Section breaks come from the current
paragraph's `sectPr`, not a revision-history copy. Horizontal rules resolve paragraph-style borders, including
inherited edges and explicit `none`/`nil` resets. A standalone rule is emitted at its own paragraph position, including
before tables and at document end. These structures use the configured, distinct output separators.
Native quote paragraphs retain paragraph separators, while line breaks within one paragraph stay within it. A return
to a shallower quote must not become lazy continuation of the preceding deeper quote.

分页符按当前 run 内的位置读取；分节符只读取当前段落属性，不把修订历史当成现有分节。水平线沿段落样式继承边框，
直接 `none`／`nil` 可关闭继承边。独立水平线在自己的段落位置输出，包括表格之前和文末；三种结构分别使用所配置的
输出分隔符。
引用的原生段落边界保留为段间分隔，段内换行仍留在同一段；返回较浅引用层级时，不作为前一个深层引用的续行。

## Rules / 规则

Valid link-reference definitions, including continued destinations and titles, do not keep a paragraph open. An immediately following type-7 HTML block therefore retains its literal source ownership. Numbering and proofreading must agree on these boundaries, preserve code/HTML contents, and retain source coordinates and line endings.

有效链接引用定义（包含续行的目标和标题）不会使普通段落保持打开；紧随其后的第七类 HTML 块仍属于字面源码。编号与校对必须共享这些边界，保护代码／HTML 内容，并保留源码坐标及换行。

Declared image bindings support inline, full-reference, collapsed-reference and shortcut-reference image tokens. Reference labels use the same normalization and first-definition precedence throughout declaration validation and rendering. Resolved images still require an authenticated source token and a declared resource; accepting a reference form does not permit filesystem discovery. Code, raw HTML and undefined references do not introduce image bindings.

声明式图片绑定支持行内、完整引用、折叠引用和快捷引用图片标记。声明验证与渲染对引用标签采用一致的规范化及首个定义优先规则。解析后的图片仍须绑定经过认证的原文标记和已声明资源；接受引用式语法不授予文件系统扫描权限。代码、raw HTML 和未定义引用不产生图片绑定。

- Parsers must not fetch remote content implicitly.
- Missing or unsafe local resources produce diagnostics instead of traversal.
- Source syntax and target rendering are compared semantically unless exact text is the contract.
- Unsupported constructs remain visible as text or emit a warning; they must not disappear silently.
- Configuration and per-request options have one precedence chain and no process-global fallback after admission.

Authored-source numbering, embedded heading/block selection and Markdown proofreading share full-source lexical
ownership. YAML front matter, HTML blocks/comments and literal code examples cannot introduce headings or anchor IDs.
Inline code pairs equal-length backtick runs within its inline block; a closing fence must use the same character,
at least the opening length and only trailing whitespace. An unclosed fence inside a list or quote ends when that
container ends, so later top-level links remain eligible for the requested policy. Numbering applies edits only to
actual heading content ranges and preserves all other source characters, BOM and line endings. Proofreading keeps
zero-based Unicode-code-point coordinates, including through CRLF and multiline literals; visible link labels remain
eligible for text checks while their syntax and destinations do not.
Inline scopes use the frozen input dialect. Standalone numbering and proofreading use their declared
configuration surface; this does not add request options to either route. H7–H9 interrupt a paragraph only when
extended headings are enabled; otherwise a legal multiline code span may include those literal lines. The source
runtime adapter honors the same ownership before inserting semantic markers, while the frozen v3 oracle and
resolved-v4 input contracts remain separate. Separate ordinary table cells cannot form a code span across
their boundary; a table-like construct that the selected Structural Tables grammar leaves as a paragraph retains
that paragraph's literal code span instead.

Paragraph eligibility and container continuation are shared block facts. A nonempty ordered item starting at
`1.` or `1)` can interrupt a paragraph; a different start remains paragraph text there, while genuine siblings
inside an established list keep their separate blocks. Lazy paragraph continuation does not discard its list
owner. Fenced and HTML literals retain that owner until the actual container boundary, without reopening a
paragraph merely because their body contains ordinary-looking text. A thematic break is not paragraph content
for a following Setext underline. A Setext heading owns all its eligible title lines, then closes the inline
scope at its underline: backticks cannot pair with the next paragraph.

Heading navigation compares visible inline text. URL and email autolinks contribute their visible address;
valid HTML tags do not contribute tag spelling. Escaped angles and code spans retain their literal text. The
existing first-actual-match rule applies only after this visible title has been determined.

源文件编号、嵌入标题／块选择与 Markdown 校对共享完整源码的词法所有权。YAML 头部、HTML 块／注释与字面
代码示例不产生标题或锚点 ID。行内代码在所属行内块中以等长反引号配对；关闭围栏须使用相同字符、长度不短于
开启围栏且末尾仅有空白。列表或引用内未闭合的围栏在容器结束时结束保护，后续顶层链接仍执行请求中的策略。
编号仅修改真实标题的内容范围，其余源码字符、BOM 与换行保持不变。校对在 CRLF 和跨行字面区域中仍保留
零基 Unicode-code-point 坐标；可见链接标签参与文字检查，链接语法和目标不参与。
行内作用域采用本次冻结的输入方言；独立编号和校对使用各自已声明的配置面，不因此新增请求选项。
H7–H9 仅在扩展开启时中断段落，关闭时合法跨行代码可包含这些字面行。源文件运行时适配层在插入语义标记前
遵守同一所有权；冻结 v3 oracle 与 resolved-v4 输入合同继续独立。
普通表格的不同单元格不能跨界配对代码；所选 Structural Tables
语法未识别为表格而保留成段落的内容，继续保留该段落中的字面代码区域。

段落资格和容器续行由共享块状态决定。非空有序项只有以 `1.` 或 `1)` 开始时才能中断现有段落；其他起点
在该位置仍是段落文字，已建立列表中的真实同级项则各自拥有块边界。段落的 lazy 续行不丢失列表所有者；
围栏与 HTML 字面块保留所有者直到实际容器边界，正文看似普通文字也不重新开启段落。分隔线不能成为
后续 Setext 下划线的标题正文。Setext 拥有完整的合法多行标题，并在下划线处关闭行内作用域，反引号不能
跨到下一段落配对。

标题导航比较可见行内文字。URL／邮箱自动链接贡献可见地址，合法 HTML 标签不贡献标签拼写；转义尖括号
及代码区间保留字面文字。既有“首个真实匹配”规则在确定可见标题之后应用。

## Mermaid document rendering / Mermaid 文档渲染

For the ordinary Markdown -> DOCX source route, `conversion.md_to_docx.mermaid_mode` controls how a
```mermaid``` fenced block is presented. `code` is the compatibility default and preserves the existing
fenced-source code-block behavior. `image` invokes a local Mermaid CLI (`mmdc`) and embeds the generated PNG in
the document. DocWen does not download Mermaid or call an online rendering service; `DOCWEN_MERMAID_CLI` may point
to an explicit executable when `mmdc` is not on `PATH`. The saved `conversion.md_to_docx.mermaid_cli_path` takes
precedence over that environment fallback. CLI and Mermaid must both be 11.16+ within 11.x. Settings distinguishes
package detection from a successful browser test, supports path selection and repeat detection, and preserves the mode.
See [installation and verified versions](../mermaid.md). Each render is bounded and cancellable; external/local-file
diagram images are rejected. PNGs fit the body section/columns and paragraph indents while preserving aspect ratio;
large reductions emit `MD2DOCX-MERMAID-SCALED` to prompt a readability check.

Image rendering is best-effort per diagram. An unavailable CLI, invalid Mermaid source, timeout, or renderer failure
produces `MD2DOCX-MERMAID-FALLBACK` only after confirmed process cleanup; that occurrence remains a visible code block and other diagrams continue. Cancellation is control flow, never a successful fallback. If process-family cleanup is unconfirmed, the task fails with `EXTERNAL_PROCESS_CLEANUP_UNCONFIRMED` and retains its registered workspace, including through `cleanup_all`. Linux uses an isolated subreaper/pidfd owner and kernel ECHILD proof; Windows retains Job ownership. macOS cancellation, timeout and nonzero renderer exit remain conservatively unconfirmed, with retained scratch and an explicit native-acceptance limitation. Normal macOS success is unchanged.
A successfully rendered diagram is an ordinary document image and does not carry the fenced-source recovery
carrier, so DOCX -> Markdown treats it as an image rather than reconstructing Mermaid source. The original Markdown
file is never rewritten. The exact resolved-v4 input route remains source-preserving and does not opt into this
presentation transform.

普通 Markdown -> DOCX 源文件路径可通过 `conversion.md_to_docx.mermaid_mode` 选择 Mermaid 围栏块的呈现方式。
`code` 为兼容默认值，继续按代码块保留源码；`image` 使用本地 Mermaid CLI（`mmdc`）生成 PNG 并插入文档。
DocWen 不会为此下载 Mermaid，也不会调用在线渲染服务；当 `mmdc` 不在 `PATH` 中时，可通过
`DOCWEN_MERMAID_CLI` 指定可执行文件。单个图表渲染失败时会产生 `MD2DOCX-MERMAID-FALLBACK`，并将该图表
在确认进程回收后回退为可见代码块，不影响其他图表继续转换；无法确认回收则明确失败并保留本请求工作目录，取消不伪装成成功。macOS 的取消、超时和非零退出尚无等价回收证明，按未确认处理。成功渲染的图表按普通文档图片处理，DOCX -> Markdown 不承诺
还原 Mermaid 源码；原始 Markdown 文件始终不被改写。

## Obsidian extension interoperability / Obsidian 扩展互通

DOCX→Markdown always reconstructs the document's current content and supported semantics. The reverse converter
needs only the DOCX and never loads the original Markdown, a `.docwen` companion, or a saved source snapshot.
Users retain their originals. Round-trip tests use the original solely as an independent test oracle, inspect the
intermediate OOXML, and repeat reverse conversion with an isolated DOCX, including after document edits.
BOM, line endings, whitespace and equivalent Markdown spellings are normalized; byte-identical restoration is not
a product promise. Images and OCR resources remain ordinary output resources.

DOCX→Markdown 始终从当前文档重建内容和可表达的语义，不读取原 Markdown、`.docwen` 伴随文件或原文快照。
原文件由用户自行保留。往返测试把原文仅用作独立期望，检查中间 DOCX，并用隔离的 DOCX 验证回转和编辑后回转。
BOM、换行、空白和等价语法可以规范化，不承诺逐字节还原。图片、OCR 资源和通用 Artifact Bundle 清单不受影响。

### Optional dialect policy / 可选扩展策略

New installations disable all four optional dialects. Settings → Parse Markdown controls input recognition; Settings → Generate Markdown controls
output syntax. Each page has an independent Obsidian preset. Persisted values live under
`conversion.markdown_extensions.input` and `.output`; request option `markdown_extensions` uses the same two
objects and overrides only explicitly supplied booleans. The four keys are `structural_tables`,
`captions_references`, `extended_headings`, and `typed_endnotes`.

| Extension | Disabled input recognition | Disabled Markdown output |
|---|---|---|
| Structural Tables | Ordinary pipe tables; merge-marker cells stay literal | Ordinary tables; merged cells, header roles and enabled repeating-header policy are flattened with a warning |
| Number Suite captions/references | Caption declarations and `@[[...]]` remain visible text | Current caption/reference presentation becomes ordinary text, with a warning for lost semantics |
| H7–H9 | Seven to nine leading hashes remain visible text | Heading levels 7–9 become H6 with a warning |
| Typed notes | Labels such as `endnote:id` belong to ordinary footnotes | Endnotes become ordinary footnotes with distinct `endnote-` IDs and a warning |

With typed-note input enabled, `[^id]` and `[^footnote:id]` identify footnotes and `[^endnote:id]` identifies an
endnote. `[^endnote-id]` remains an ordinary footnote ID; its spelling never selects an endnote or a legacy mode.
Input and output switches are independent. Preserving note kinds on a round trip requires typed-note recognition
on input and typed-note syntax on output. Definitions, repeated references and formatted note bodies are rebuilt from
the current native note parts; renumbering by first reference does not change note identity.

开启输入 typed notes 时，`[^id]`／`[^footnote:id]` 为脚注，`[^endnote:id]` 为尾注；`[^endnote-id]` 始终是普通
脚注 ID，不推测旧版本含义。输入识别和输出语法独立配置，往返保留类型时两端均须启用。定义、重复引用和正文格式
均读取当前原生注释部件；按首次引用重新编号不改变引用关系。

Ordinary pipe tables inside quote and list containers remain available when Structural Tables input is disabled.
The opt-in controls advanced table roles and merge syntax; it does not gate ordinary nested table recognition.
Fenced examples remain literal under either setting.

关闭 Structural Tables 输入时，仍识别引用和列表内的普通管道表格。该开关控制高级表头角色和合并语法，
不限制普通嵌套表格的识别；两种设置下的围栏示例都保持字面代码。

The neutral-document port is already resolved semantic input: its explicit heading/caption/reference records are
authoritative, like Word's explicit structures, rather than inferred from Markdown spellings. Its untyped tables
and note syntax use the input dialect policy. Markdown output always uses the selected output policy.

DocWen accepts the Structural Tables pipe-table dialect in addition to ordinary GFM tables:

- consecutive equal-width rows before the delimiter are column-header rows; the delimiter may be the first row,
  which represents zero column-header rows;
- one adjacent `||` inside the delimiter marks the columns to its left as row headers and adds no column;
- an exact `<` merges left and an exact `^` merges up; `\<` and `\^` are literal cell text;
- escaped pipes and pipes inside code spans do not split cells; and
- invalid widths or structures remain visible source text instead of being guessed.

Standalone Obsidian comment blocks delimited by lines containing only `%%` are not
table input. When Structural Tables input is enabled, DOCX omits their visible content;
spreadsheet extraction ignores their tables. With that input dialect disabled, DOCX
retains the block as visible literal text.
Fenced code still owns its literal `%%` examples. This table boundary does not promise
general Obsidian comment rendering or note transclusion.

独立 `%%` 行包围的 Obsidian 注释块不作为表格输入。启用 Structural Tables 输入时，
DOCX 不呈现其正文，表格提取忽略其中的表格；关闭该输入方言时 DOCX 保留其可见字面正文。
围栏代码中的 `%%` 仍由代码语法处理。此边界不承诺
完整 Obsidian 注释呈现或链接笔记内容转置。

DOCX export maps merge rectangles to native table geometry and writes conditional style hints. Because Word
recalculates `cnfStyle` on save, tables with multiple column-header rows or any row-header columns also use a
private `urn:docwen:table-roles:v1` custom XML map; ordinary one-row headers keep their native representation. Each record binds a unique balanced `_DWT_` bookmark inside its physical table and a SHA-256 of the
normalized merge geometry; table position and cell text are not identities. Text edits and table moves preserve
the binding. Changed geometry or deleted bindings produce a warning and use native information; ambiguous
bookmarks or malformed metadata fail explicitly. With a verified carrier, its authored role counts are independent
of `tblLook` first-row/first-column formatting: turning either style option off does not delete the corresponding
header role. Native `tblHeader` pagination markers remain live and cannot enlarge verified role counts.
Without a verified carrier, existing compatibility inference from native conditional-style/repeat hints and the
first-row fallback remains unchanged; this inference is not a native authored header-role record. Ordinary-anchor bookmark
exceptions require a declared, globally unique, balanced pair in the exact first-cell slot; a matching name
alone grants no exception, and undeclared auxiliary pairs in a document with a role map are rejected.
This carrier does not retain Markdown source or restore old cell content. It is implemented in
both Markdown export routes and structured clipboard DOCX export; final candidate Word-save acceptance is
recorded separately from source regression results. When Structural Tables is enabled, both source analyzers
recognize multi-row headers and row-header delimiters within their actual quote/list container before binding
captions or standalone anchors. Disabling the dialect does not activate this ownership rule.

Header roles and repeating rows on later pages are separate choices. A table's following attribute line may use
`{repeat-header=true}` to write enabled native `tblHeader` markers for its column-header rows, or
`{repeat-header=false}` to write disabled markers. Omitting the attribute uses the internal `inherit` policy:
DocWen writes no `tblHeader` markers and does not request repetition by default. There is no separate global
repeat-header setting. These choices do not change the header-role counts or merge rectangles. DOCX import reads
the current native repeat policy independently and, with Structural Tables output enabled, writes `true`/`false`
attributes for tables with or without captions; the omitted policy stays omitted. Actual page breaks and repeated
row layout remain the document editor's pagination behavior and require native-host acceptance. Explicit `false`
and omitted `inherit` both request no repetition. Direct file conversion can preserve an existing disabled marker,
but Word may normalize `tblHeader` with `val=0` to absence when saving. After that normalization, import uses the
omitted policy; it does not promise to recover the former three-state spelling or let that distinction affect roles.
With Structural Tables output disabled, an enabled repeating-header policy is omitted with the same visible loss
warning as flattened header roles/merges, even for an ordinary unmerged table. Disabled and omitted repeat policies
both mean no repetition; omitting the disabled spelling alone does not add a semantic-loss warning.

The built-in three-line table presentation also uses the complete header region for its lower separator, including
row-spanning corner headings. Wide group headings ending earlier receive a separate line; native cell borders use
the selected template's separator attributes. See [template/style rules](templates-and-styles.md) for source,
inheritance and explicit no-border protection. This presentation does not enable repeating headers.

DOCX import emits the canonical
Structural Tables spelling when native table metadata requires zero or multiple column-header rows, or row-header
columns; a one-row column header without row headers remains ordinary GFM. Number Suite dialect interoperation is
source-defined for ordinary conversion: DocWen reads authenticated
heading/caption/reference syntax from the Markdown source and applies the explicit conversion numbering policy.
An Obsidian adapter may supply declared image resources, but Number Suite plugin state is not conversion authority.
The separate resolved-provider route remains available for consumers that intentionally supply a complete resolved plan.
DocWen never imports Number Suite code or scans a Vault.

The GUI-internal structured clipboard source follows the same request-scoped output policy rather than enabling this
dialect globally. With `markdown_extensions.output.structural_tables=true`, a flat clipboard table is emitted in
Structural Tables syntax only when its contiguous header rows/columns and merge rectangles are representable by that
dialect. With the extension disabled, or when recursive/nested structure or a richer HTML header-association graph has
no lossless spelling, the output uses an explicit visible structure projection and a loss diagnostic instead of
inventing a first header row, deleting associations, or embedding raw HTML.

Clipboard cell values are authored text, not Markdown source. Before a representable table is written, characters
that can activate the shipping inline grammar are backslash-escaped, including pipes/backslashes, code/emphasis
markers, `$...$` math, `==...==` mark syntax, HTML-like angle brackets, and literal `<`/`^`. The only unescaped
`<` and `^` cells generated by this exporter are merge carriers for covered cells; authored literal markers remain
escaped and reparse as text. This escaping is an output transport rule only: parsing ordinary user-authored Markdown
continues to use the selected input dialect and is not globally made literal.

除普通 GFM 表格外，DocWen 还接受 Structural Tables 管道表格语法：分隔行前连续且等宽的行是多行列表头；
分隔行也可以直接作为第一行，此时表示零行列表头；
分隔行内唯一相邻的 `||` 标记其左侧为行表头且不增加列；严格匹配的 `<` 向左合并、`^` 向上合并，`\<` 与
`\^` 表示字面量；转义管道和代码跨度中的管道不会切分单元格；无效宽度或结构保持为可见源码而不猜测。
DOCX 导出把矩形合并映射为原生表格几何，并写入条件样式提示；复杂表格的表头角色另由绑定物理表格及合并几何的
可读 custom XML 保存。载体有效时，关闭 Word 的首行或首列样式不删除列表头或行表头角色，原生 `tblHeader`
分页标记也不能扩大角色计数。文字编辑、整体移动表格保留角色；几何变化或绑定删除会警告并回退，绑定歧义或载体损坏
明确失败。缺少有效载体时保留现有原生提示推断及首行兼容回退，这种推断不是原生的作者表头角色记录。
导入在已验证角色或原生兼容推断要求零行或多行列表头、或存在
行表头列时输出规范 Structural Tables 写法；只有一行列表头且没有行表头列的普通表格继续输出普通 GFM。

表头角色与后续页重复显示是独立选择。表后属性行 `{repeat-header=true}` 为列表头行写入启用的原生 `tblHeader`；
`{repeat-header=false}` 写入关闭标记。省略属性使用内部 `inherit` 策略：不写 `tblHeader`，默认不请求跨页重复；
没有另设全局重复表头设置。这些选择不改变表头角色和合并矩形。DOCX 导入独立读取当前原生重复策略，开启
Structural Tables 输出时，有无题注的表都输出对应的 `true`/`false` 属性，省略策略仍省略。实际分页与重复行布局由
文档编辑器处理，需要真实宿主验收。显式 `false` 与省略的 `inherit` 都不请求重复；直接文件转换可保留已有关闭
标记，但 Word 保存可能把 `tblHeader val=0` 规范化为缺失，此时回转采用省略策略，不承诺恢复此前三态的字面写法，
也不让这种区别影响表头角色。
关闭 Structural Tables 输出时，启用的重复表头策略会被省略，并提示与表头角色/合并展平相同的表达损失，即使表格
只有一行列表头且没有合并。关闭与省略策略都表示不重复，仅省略关闭的字面写法不增加语义损失警告。

普通转换中的 Number Suite 方言由 Markdown 源码本身
定义：DocWen 识别标题、题注、引用语法，并按本次显式转换编号策略输出；Obsidian 适配器可声明图片资源，
但 Number Suite 插件安装状态或私有配置不是转换 authority。完整 resolved plan 仍可通过独立 provider route
显式提供。DocWen 不导入 Number Suite 代码，也不扫描 Vault。

GUI 内部的结构化剪贴板来源也遵守同一个 request-scoped 输出策略，不会全局开启该方言。当
`markdown_extensions.output.structural_tables=true` 时，只有其连续行/列表头和 merge 矩形能够被该方言表达的
平面剪贴板表格才输出 Structural Tables 语法；关闭扩展，或递归/嵌套结构、较丰富的 HTML 表头关联没有无损
写法时，输出改用明确可见的结构投影并附损失诊断，而不是发明首行表头、删除关联或塞入原始 HTML。

剪贴板单元格值是作者文字，不是待二次解释的 Markdown 源码。可表达表格输出前，会对可能激活发货版 inline
grammar 的字符做反斜杠转义，包括管道/反斜杠、代码/强调标记、`$...$` 公式、`==...==` 高亮语法、
HTML 样尖括号以及字面 `<`/`^`。本导出器生成的未转义 `<`/`^` 只用于 covered cell 的 merge carrier；
作者输入的同字符保持转义并在再次解析时仍是文字。这个转义只属于输出传输规则；普通用户 Markdown 输入仍按
所选 input dialect 解释，不会被全局改成字面模式。

### Repeated DOCX note references / DOCX 重复脚尾注引用

Each generated note has one native Word reference. Further occurrences use a `NOTEREF` field pointing to a
bookmark around that first reference; they must not duplicate the native reference or drop the occurrence.
The writer uses a complex field with superscript formatting on its instruction, boundary and cached-result runs,
so Word saving the document does not turn the repeated mark into baseline text. Bookmark allocation considers
the complete package, including template headers, and avoids case-insensitive name and numeric-ID collisions.

Cached marks follow the template's document/section numbering settings where they can be computed exactly.
Page-dependent numbering, formats not implemented by the cache writer, and values outside its exact formatting
range keep their `NOTEREF` identity but display `?` until the document editor updates fields. Such fields are
marked dirty and the conversion returns `MD2DOCX-NOTE-FIELD-UPDATE-REQUIRED`; it does not silently substitute
decimal numbering. Update fields after pagination and before printing or PDF export. The dirty flag requests
an update but cannot guarantee one when the editor asks for confirmation or the reader does not calculate fields.

DOCX import resolves simple and complex `NOTEREF` fields only when their bookmark uniquely proves a native note
target and their supported instruction/visible payload is intact. Ordinary cached text remains the fallback for
unproven targets, unsupported switches, nested or malformed fields. Hidden runs remain hidden. Empty Word
spelling/grammar proofing markers may cross the field boundary without changing the reference identity.

生成的每条脚尾注只保留一个 Word 原生引用；后续引用通过指向首次引用书签的 `NOTEREF` 域表达，不能复制原生引用，
也不能删除重复出现。复杂域各 run 保留上标格式，书签名称与编号避开整个模板包中的冲突。导入时只有唯一且可证明的
脚尾注目标及完整的受支持域结构才恢复成 Markdown 引用；其他情况保留可见缓存文字，隐藏内容不因域识别重新出现。
Word 的空拼写/语法检查标记不改变引用身份。

### Inline source ownership / 行内源码所有权

Direct Number Suite semantics and typed-note normalization share the Core link lexer's exact source ranges.
Code, math, valid HTML/autolinks, and the complete destination/title of a balanced Markdown link or image protect
their literal contents. Ordinary link-label text and angle-bracket comparisons remain visible. An orphan `](...)`
has no link-metadata ownership. WikiLink metadata owns its internal comment delimiters while the WikiLink itself
remains eligible for the direct consumer's link projection; the notes consumer treats it as literal metadata.
Generated DOCX Wiki/embed display text and missing-link placeholders escape their literal punctuation, so converting
metadata into presentation text cannot introduce new comments or note references.
An empty standard Markdown label extracted from its destination follows the same literal transport rule;
authored nonempty labels retain their inline formatting. Comment shielding cannot create HTML block authority
over adjacent ordinary lines. Direct references/citations and typed-note references use odd/even backslash
escape parity: an odd run escapes the token, while an even run leaves it active.
YAML fields that extract plain text keep the literal display value without Markdown transport escapes; hyperlink
fields decode their escaped label before materializing Word text.
The source-file DOCX link pipeline protects original comments with the same owner scan before display rewriting;
notes are still validated after recursive embeds have expanded into the request's combined document.

The first real comment opener owns its original closer, even when that closer occurs inside a later-looking
link, URL, code or math atom. Invalidated atoms cannot own the remaining suffix. HTML `<!--` follows Markdown
backslash escape parity. The existing `%%` rule in these semantic projections is separate: a preceding backslash
does not disable its delimiter recognition. These projection rules do not promise general Obsidian comment rendering.

Bare HTTP(S) URL ownership uses the same left-boundary, hostname validation and trailing-punctuation rules as the
Core inline lexer. The direct consumer ends a URL's literal prefix at the first `@[[` so the following semantic
reference remains eligible; notes protect the complete URL. Block ownership is resolved first; masking preserves
authored Unicode offsets, CRLF and indentation without rewriting the input.

直接 Number Suite 语义与 typed notes 归一化复用 Core 链接词法器的精确源码范围。代码、公式、合法 HTML/
autolink，以及合法平衡 Markdown 链接或图片的完整目标和标题拥有其中的字面内容；普通标签正文及角括号
比较表达式仍可见，孤立的 `](...)` 不获得链接元数据所有权。WikiLink 内部的注释标记由其元数据拥有，
但 direct consumer 仍投影真实 WikiLink；notes 路径则把整个 WikiLink 视作字面元数据。
DOCX 的 Wiki/嵌入展示文字与缺失链接占位文字对字面标点转义，不让元数据改写成展示文字后再引入注释或 notes。
标准 Markdown 空标签提取目标文字时遵循同一字面传输规则，非空的作者标签保留行内格式。注释保护不能使相邻
普通行获得 HTML 块所有权。直接引用、文献引用及脚尾注引用按反斜杠奇偶性转义：奇数转义 token，偶数仍有效。
YAML 字段提取纯文字时保留字面显示值，不写入 Markdown 传输转义；超链接字段先解码转义标签再生成 Word 文字。
源文件 DOCX 链接处理在展示改写前用同一所有权扫描保护原始注释；notes 仍在递归嵌入完成后校验请求合并内容。

先出现的真实注释起始符拥有原始关闭符，后出现的链接、URL、代码或公式不能夺取它；失效的 atom 也不能
继续拥有注释结束后的源码。HTML `<!--` 遵循 Markdown 反斜杠转义奇偶性；这些语义投影原有的 `%%` 规则
独立处理，前置反斜杠不关闭其分隔识别，不因此承诺完整 Obsidian 注释呈现。裸 HTTP(S) URL 与 Core 共用
左边界、hostname 校验及尾部标点规则；direct 在首个 `@[[` 结束字面前缀，notes 保护完整 URL。
块级所有权先确定；投影保留原始 Unicode 坐标、CRLF 和缩进，不改写输入文件。

## Anchors and semantic targets / 锚点与语义目标

DocWen's canonical semantic Markdown is self-contained and has no Pandoc dependency. It uses the
Obsidian-compatible suffix `^id` for a stable Markdown block anchor. An ID is 1 to
128 ASCII characters from `[A-Za-z0-9-]`. All IDs share one document-local, case-sensitive namespace. ID spelling
does not encode kind: `fig-`, `tbl-`, `eq-`, and `code-` are neither reserved nor interpreted specially. IDs
containing `.`, `_`, or `/`, empty IDs, and IDs longer than 128 characters are invalid. IDs are generated only when
a user operation requires one. An external record, file, workspace, or node identity is never projected as a
Markdown anchor merely because it exists.

Ordinary heading embeds retain the first matching real heading when the same visible title occurs more than once;
literal examples do not participate. The unique authored-title selector of semantic references is a separate contract.
普通标题嵌入在多个真实可见标题同名时仍选择首个匹配，字面示例不参与；语义引用的唯一 authored-title 选择规则
是独立合同，不套用于普通标题嵌入。

Placement follows the [Obsidian block-link rules](https://obsidian.md/help/links). Only a simple paragraph or a
paragraph containing exactly one Markdown image/Obsidian image embed uses one space plus `^id` at the end of its
content line. An individual list item may likewise carry the ID on that item. A table, block quote, callout, whole
list, `$$` display-math block, or fenced code block uses a following anchor-only line at the same CommonMark
container path and sibling depth. Canonical output places one blank line between the complete block and the marker;
the parser accepts zero or more blank lines, including at EOF, because blank lines do not create an intervening
block. A non-empty intervening block or container/depth change breaks attachment and produces a dangling-anchor
diagnostic. An ID is never appended to the closing `$$` or closing code fence. The parser records the complete
list/quote/callout container path. A caption declaration retains its own inline `^id`; an object's distinct ordinary
anchor remains attached to the object.

On the production source-native route, an ordinary paragraph that is a list item's first nonblank child may carry
the inline ID for the complete item. After an earlier content block, an inline ID on a later ordinary paragraph
owns only that paragraph and retains the enclosing list and item in its `container_path`. A preceding table, code
block, formula, heading or paragraph must not expand that later paragraph's anchor to the complete item.
The leading item's anchor and a later paragraph anchor may coexist with their distinct identities and parent-child
relationship; the later anchor does not prevent the leading anchor from owning the complete item.
This includes checked and unchecked task items: the visible task state and all child blocks remain inside the
complete-item owner. Its DOCX carrier begins with a paragraph and may contain paragraph or table continuations;
table-only, table-first and unauthenticated wrapper shapes remain invalid.

生产原文路线中，列表项的首个非空子块若为普通段落，该段落可用行内 ID 标识完整列表项。已有正文块之后的
普通段落，其行内 ID 仅标识该段落，`container_path` 仍保留外围列表与列表项。前置表格、代码、公式、标题或
段落不能把后续段落的锚点扩大为完整列表项。
首段的列表项锚点可与后续段落锚点共存，分别保留身份和父子关系；后续锚点不使首段丢失完整列表项所有权。
该规则同样适用于已完成和未完成的任务项：可见任务状态及全部子块都属于完整列表项。其 DOCX 载体以段落
开头，后续可含段落或表格；只有表格、以表格开头或含未认证包装节点的形状仍拒绝。

An ordinary anchor identifies only its Markdown block:

```md
![[image.png]] ^image-system
```

It participates in ordinary Markdown navigation or embedding through `[[Page#^image-system]]` or
`![[Page#^image-system]]`. It is not a Figure, is not addressable as a semantic cross-reference, and never enters a
caption counter or Word bookmark/`SEQ`/`REF` projection. The same rule applies to ordinary anchors on paragraphs,
tables, equations, fenced-code blocks, lists, block quotes, and callouts. DocWen preserves this source navigation for
Markdown round-trip; it does not manufacture a Word-native target where the source has no semantic owner.
An authenticated paragraph ID inside a quote is retained on its prose when exporting to Markdown, independently
of the caption/reference output switch. Native line breaks in that paragraph use the existing `<br>` form so the
inline ID still identifies one paragraph; literal code text is not rewritten. Page or section separators remain
outside the inline ID, while complete-container IDs keep their post-block placement.

引用内已认证的段落 ID 在导出 Markdown 时仍附在正文上，不受题注／引用输出开关影响。该段落的原生行换行
使用既有 `<br>` 形式，使行内 ID 继续标识一个段落；代码字面文字不被改写。分页或分节分隔符不接收该行内
ID，完整容器的 ID 仍保持块后位置。

Every object in the closed source-oracle `anchors` array additionally requires `container_path`. It is an ordered
outermost-to-innermost array of closed source-only segments. A segment has exactly `block_kind` and `block_range`;
`block_kind` is one of `list`, `list_item`, `block_quote`, or `callout`, and `block_range` is exactly
`{start,end}` in the projection source's zero-based Unicode-code-point, exclusive-end coordinate system. A top-level
anchor has `container_path=[]`. The path contains only strict structural container ancestors in this dialect, never
the anchor's own block, a file/Workspace path, a consumer ID, or a renderer ordinal. If the anchor's own `block_kind`
is one of those four container kinds, its `block_range` is the complete structural-container range, including every
continuation block; the identical container range is used in every descendant's corresponding path segment. An
inline multi-paragraph `list_item` anchor therefore never contracts its owner range to the first source line.

For topology, an anchor's *owner path* is a comparison-only sequence: its stored `container_path` pairs followed by
one terminal owner coordinate made from that anchor record's own `block_kind` and `block_range`. The terminal
coordinate is not another serialized `container_path` segment, and its `block_kind` uses the complete ordinary-anchor
kind enum rather than the four container-segment kinds. Ordinary anchor P is the direct source parent of ordinary
anchor C exactly when P's owner path is the longest proper prefix of C's owner path among ordinary anchors in the
authenticated source.
Source ranges along a path are laminar and may be strictly contained or equal; equal ranges do not collapse distinct
structural levels. Crossing ranges, a self segment, an unknown segment kind, or a parent inferred only from range,
block kind, or output order fails closed. This source-only path is how the neutral runtime derives nesting before any
DOCX element exists.
The ordered ancestor positions preserve depth, including consecutive quote ancestors with identical coordinates.
The terminal owner is checked separately: repeating its own container coordinate as the final ancestor is invalid.
Already-bound structural owners are not marker carriers to lift into another enclosing container.

路径中祖先的位置保留结构深度，包括连续且坐标相同的不同引用层。终端 owner 单独检查：把它自身的容器坐标
再写作最后一个祖先仍属非法。已经绑定的结构 owner 不再作为待提升的标记载体移到外层容器。

DOCX recovery has one exact resource-less image carrier: `![image omitted]()`. The ASCII-lowercase alt text
`image omitted` and empty destination are both fixed; no other empty-destination image is this carrier. When an
authenticated DOCX Figure or ordinary image anchor owns an image but `preserve_resources=false`, recovery emits this
carrier in the original image-owner position instead of coupling resource preservation to source validity. A Figure
declaration binds the carrier as its image object, while an ordinary image ID remains on the same carrier line, for
example `![image omitted]() ^image-system`. The lossless authored-source parser also recognizes the exact token as an
`image` block without performing a filesystem, Workspace, or network lookup. Close spellings remain ordinary authored
Markdown and do not receive recovery semantics.

The carrier asserts only that an authenticated image owner was recovered without an exported resource. It is not a
resource locator, fragment locator, OCR sidecar link, or invitation to reconstruct bytes. With `main_md`, any OCR
presentation follows the carrier and cannot take ownership of its ID. With `image_md`, the primary Markdown retains
the carrier and all Figure/ordinary-anchor ownership; the sidecar contains OCR presentation only. Moving the carrier,
declaration, or ordinary ID into the sidecar is an owner change and is forbidden. Each successful recovery that emits
one or more carriers adds the artifact-bound warning `DOCX2MD-IMAGE-OWNER-RESOURCE-OMITTED`; because the warning
describes output recovery rather than an authored-source defect, it has no Markdown `range`, `fixes`, or source
evidence claim.

A captioned semantic object exists when one exact declaration has one unique adjacent captionable object. The
semantic declaration kind (`Figure`, `Table`, `Equation`, or `Code`) and the carrier's native structure are
independent: any declaration kind may own an image paragraph, native table, block equation, or fenced code block.
The declaration may be above or below the carrier in authored input, with zero or one blank line between them; two
or more blank lines break ownership. A carrier on both sides of one declaration, or declarations on both sides of
one carrier, is ambiguous and fails closed. Canonical DOCX recovery always writes the declaration above the carrier.

Its ID is optional, except that Equation and Code with empty caption text must have an ID. The ID may be the trailing
token on the declaration line or an ID-only line immediately after it; a blank or intervening line is not the same
target. In `resolved_document.v1`, the authenticated target range remains the short physical declaration line and
the adapter separately authenticates the immediately following ID line against the typed `target_id` and complete
source hash. Only a declaration that carries an ID is addressable by `@[[...#^id]]`, has a Word bookmark, or receives
an entry in the semantic-target map:

```md
Figure: System architecture ^system-architecture

![[image.png]]
```

The four closed kinds are:

| Declaration | IR kind | Caption text and ID rule |
|---|---|---|
| `Figure:` | `figure` | non-empty text; type-neutral ID optional |
| `Table:` | `table` | non-empty text; type-neutral ID optional |
| `Equation:` | `equation` | text may be empty; an empty-text declaration requires a type-neutral ID |
| `Code:` | `code_block` | text may be empty; an empty-text declaration requires a type-neutral ID |

`Equation: ^energy` and `Code: ^snippet` are therefore valid; bare `Equation:` and bare `Code:` are not. Figure and
Table always require visible caption text. A caption without an ID is still styled and numbered,
but is not an addressable target. The declaration binds the complete declaration-plus-object pair.
`@[[#^system-architecture]]`, for example, is a semantic cross-reference, while
`[[Page#^system-architecture]]` is ordinary navigation whose source and Word landing position is the declaration
line. If the raw object also needs its own navigation target, it may carry a different ordinary ID; DocWen does not
generate that second ID by default and the declaration ID must not be repeated on the object.

A Heading with an inline or immediately following ID-only `^id` is also an addressable semantic target. A Heading
without an ID remains a heading and may be numbered, but is not addressable through the stable semantic-reference grammar. Paragraph and raw-object
anchors never become semantic targets merely because their spelling resembles a historical typed prefix.

After stripping only an already-parsed CommonMark container prefix, the declaration matcher recognizes exactly the
four ASCII-case-insensitive words `Figure`, `Table`, `Equation`, and `Code`, immediately followed by the literal
colon. It does not use a prefix match: `Figures:`, `Figure :`, a bare `:`, `Listing:`, and `List:` are ordinary source,
not declarations. A normal lossless save preserves the authored keyword spelling; newly created or explicitly
canonicalized declarations write exactly `Figure:`, `Table:`, `Equation:`, or `Code:`. `listing`, `lst-`, a `list`
semantic kind, and `list-` are not accepted as a second canonical vocabulary.

### Links, cross-references, and citations / 链接、交叉引用与引文

The parser preserves five observable source constructs as different IR variants:

- `[[Page#^id]]` is an ordinary navigation link;
- `![[Page#^id]]` is an ordinary embed;
- `@[[#^id]]` and `@[[Page#^id]]` are stable-ID semantic cross-references;
- `@[[#Heading]]`, `@[[Page#Parent#Heading]]`, and `@[[#Figure: Title]]` are authored-name semantic cross-references; and
- narrative `@citation-key` and parenthetical `[@first; @second]` are citations.

The soft form contains non-empty authored Heading path segments or one canonical caption name such as
`Figure: System overview`. Within the supplied document it resolves only when the exact selector has one semantic
target: zero matches is `missing`, multiple Heading/caption matches is `ambiguous`. Ordinary anchors are not name
targets. A cross-document selector stays `external_unresolved` until its owner supplies one neutral resolution
record; DocWen does not choose the first match or scan another file.

Semantic cross-references allow an optional Alias, for example `@[[Page#^id|Short title]]` or
`@[[Page#Parent#Heading|Short title]]`. When the resolved numbering/export plan supplies a materializable number,
presentation contains that derived number and then the authored Alias; Alias never replaces the number or rewrites
the target. If numbering is disabled or a Heading-level template is empty, the resolved reference displays its Alias or current
target title without inventing a number. The exact-two port encodes this case with an empty `cached_number`.
Target kind comes from the resolved Heading or bound caption declaration, never from the ID or reference spelling.
A semantic reference to an ordinary anchor fails as `docwen.markdown.cross_reference.non_semantic_target`; it does
not silently degrade to an ordinary WikiLink. `@[[...]]`, ordinary WikiLinks/embeds, and citations are recognized
before generic link preprocessing and retain authored-source ranges. They are not recognized in code spans/blocks,
raw URLs, or HTML attributes.

A citation key is 1 to 128 ASCII characters matching `[A-Za-z0-9][A-Za-z0-9_-]*` and is case-sensitive. The `@`
before a narrative citation must not be immediately preceded by an ASCII letter, digit, or one of `._%+-`, so an
email local-part is not parsed as a citation. The authored key is a mutable lookup key, not a stable bibliography,
node, or provider record identity.

### Consumer-neutral resolution boundary / 消费者无关解析边界

DocWen's direct Markdown parser resolves only targets contained in the supplied document. It does not scan sibling
files, interpret a Workspace page name, resolve a consumer's WikiLink, choose a bibliography scope, or search for a
citation key. The source projection keeps authored syntax separate from resolution facts. A semantic-reference
record has `selector_kind=stable_id|heading_path`; optional authored `page_locator`; exactly one of stable
`target_id` or a non-empty ordered `heading_path`; optional authored `alias`; and `resolution_status` exactly
`resolved`, `missing`, `ambiguous`, `non_semantic`, `unnumbered`, or `external_unresolved`. Resolved document
identity, resolved kind, and cached number remain separate optional facts. A resolved title selector may select a unique heading or a unique caption name such as `Figure: System overview`.
Heading and caption matches share one ambiguity boundary:

This semantic-target rule is separate from direct raw-file image materialization. For CLI/GUI conversion of a raw
Markdown file, a short image basename may resolve only beside that file, in its sibling same-name directory, or in
configured source-local convention directories (`.`, `assets`, `images`, and `attachments` by default). The resolver
supports spaces but performs no recursive, Workspace, Vault, parent-tree, CWD, or drive search. Absolute or traversal
search directories cannot enlarge this boundary. Explicit authored absolute and relative paths remain exact locators.
Machine `neutral_document` requests do not use this fallback at all: their authenticated resource bytes and Unicode
occurrence ranges are complete, and DocWen never consults the source filesystem for them.

- a semantic target records explicit `kind`, optional `id`, source form, title/caption content, and optional derived
  number;
- a cross-reference records selector kind/payload, authored page locator and Alias, resolved document identity,
  resolved kind, resolution status, and cached number as separate fields; and
- each citation item records authored key, optional resolved stable record identity, lossless token/range, and
  presentation data separately. A citation occurrence also records `narrative` or `parenthetical` form.

An adapter that owns an external resolver must lower its result into these consumer-neutral records before invoking
the neutral DocWen conversion API. DocWen validates the supplied input identity and content SHA-256 but neither
replays nor imports the external resolver. Page paths, workspace/node IDs, private domain types, and resolver
instructions are forbidden neutral inputs. Machine options never carry semantic context as opaque strings. If a
Machine route needs external resolution data, that data requires a separately versioned typed resource and complete
Machine/schema/fixture/consumer re-freeze; no such undeclared input is accepted by this baseline.

### Derived numbering authority / 派生编号权威

Only Structured Numbering creates numbers. A number-like prefix inside authored Heading text is opaque title text:
`## 2.3 标题` has the complete title `2.3 标题`. Normal parse, Live/Read presentation, cross-reference resolution,
export, and import never split, delete, hide, migrate, or reuse `2.3`, `第二章`, `一、`, Roman numerals, or localized
lookalikes as a number. When automatic Heading numbering is enabled, the derived prefix and the complete authored
title may both be visible. Figure/Table/Equation/Code declarations likewise have no authored-number source; a
derived number is never written into declaration content.

For each of `heading`, `figure`, `table`, `equation`, and `code_block`, enabled means that the upstream numbering
owner supplies a materializable derived number; disabled means none exists. An empty selected template disables that
Heading level. There is no hidden-display mode that retains a semantic number. Toggling any state or profile causes
zero Markdown changes. Ordinary WikiLinks continue to navigate an unnumbered target, while semantic `@[[...]]`
fails with the unnumbered-target diagnostic.

Ordinary Markdown→DOCX uses the source-native capability: DocWen parses the selected public Markdown dialect directly,
accepts only explicitly declared linked raster resources, and applies request-scoped `remove_numbering`, `add_numbering`,
`numbering_scheme`, and `heading_numbering_render_mode` without rewriting the source file. These choices belong to
the conversion request, not to any installed editor plugin. Number Suite installation/configuration therefore cannot change
an otherwise identical source-native conversion.

The Machine source capability advertises `markdown_resource_bindings` with shape
`{authored_sha256, images: [{authored_token, logical_path}], wiki_links?: [{authored_token, href}]}`.
The SHA-256 binds the complete UTF-8 source. Image tokens must be visible authored images and point to declared
resource bytes. Wiki navigation tokens must be visible authored non-embed WikiLinks and use an allowed external
navigation URI (`http`, `https`, `mailto`, or `obsidian`). A bound local WikiLink is resolved only from that
authenticated URI; DocWen never probes the request host's filesystem or rewrites the source. Unbound local Wiki
navigation still fails closed when hyperlink/resolve policy requires a target. Wiki and Markdown image policies remain
independent, and text-only `keep`/`extract_text`/`remove` policies do not consume the navigation binding.
Markdown note transclusion remains a separate declared-resource contract.

Machine 原文入口通过 `markdown_resource_bindings` 将完整 UTF-8 原文 SHA-256、可见图片标记、已声明图片资源以及可选的
普通 Wiki 导航标记绑定。普通 Wiki 导航只能使用已认证的外部导航 URI（包括 `obsidian://`），DocWen 不枚举或搜索
Vault/本地文件；需要目标的未绑定本地 Wiki 链接仍失败关闭。纯文本链接策略不消费导航绑定。Markdown 笔记嵌入展开
仍属于独立的声明资源合同。

A separate provider-neutral route consumes `resolved_document` plus `numbering_export_plan` under
[Resolved structured numbering and export plan](structured-numbering-phases.md). On that exact-two route the upstream
provider already owns profile selection, counter scope/reset/format/label/chapter inclusion and WikiLink resolution;
DocWen neither parses private consumer models nor derives a replacement plan. The source-authoring controls above remain
undeclared and rejected there.

Provider-neutral authored Markdown Heading targets use ATX levels 1..9; levels 7..9 are DocWen extensions to
CommonMark. Heading target materialization, caption restart binding, and chapter-number binding accept the same 1..9
range and map to Word `Heading 1`..`Heading 9`.

Source-native heading numbering and direct semantic reference caches consume the same ordered inventory of
actual headings. Setext and empty headings advance the appropriate counters even when they do not introduce
an addressable Heading target, and an empty formatting template does not remove a heading from that inventory.
The configured visible prefix and the semantic cache therefore share the same preceding headings and hierarchy.
This does not add Setext semantic targets or Word bookmarks for ordinary source anchors.

原文路线的标题编号与 direct 语义引用缓存消费同一个有序真实标题库存。Setext 与空标题即使不产生可寻址
Heading 目标，也推进对应计数；格式模板为空不意味着该标题从库存中消失。因此可见编号和引用缓存共享
前置标题与层级状态。本规则不新增 Setext 语义目标，也不为普通源锚点新增 Word 书签。

### Fenced code serialization / 围栏代码序列化

A CommonMark fenced code block always remains one code block. Fence-looking lines inside its literal body do not
create nested blocks, nested named styles, or a second `Code Block`; only an external `Code:` declaration may create
the separate `Code Block Caption` paragraph. The body itself uses the existing `Code Block` style.

When a lossless Markdown source fence is available and remains safe for the current literal body, a normal save
preserves its authored fence character, length, indentation/container prefix, info string, and closing spelling. It
does not normalize a safe authored backtick fence to tildes, or vice versa. When a new fence must be serialized, or
an authored fence would conflict after an edit, the writer computes both candidates independently:

- opener and closer use the same character, either backtick or tilde;
- the length is at least three and strictly greater than every potentially closing run of that same character in
  the literal body at the relevant CommonMark container depth; and
- candidate selection is deterministic: choose the shorter safe fence, break equal length in favor of backticks,
  and retain that choice for both opener and closer.

Literal runs of the other fence character do not increase a candidate's length. If the body contains both fence
characters, the same comparison still chooses one safe candidate; the body bytes remain unchanged. List and
blockquote container markers/indentation are applied outside the chosen fence and may not cause an inner literal
run to be reparsed as a sibling fence. Markdown→DOCX→Markdown must return exactly one fenced code block with the
same literal body and, where a lossless source form was retained, the same safe authored fence.

### Fenced source occurrence authority / 围栏源码出现权威

Every authored fenced block also produces one required `fenced_sources` record in
`docwen.markdown_semantics.v3`, including unanchored blocks, captioned Code objects, ordinary-anchored blocks, and
specialized Mermaid/query/view forms. This occurrence carrier does not change the source IR kind: a specialized
block remains `fenced_block`, while the DOCX ordinary-anchor projection remains the closed `code_block` kind. It is
not an ordinal match inferred after AST normalization. The parser binds the complete Unicode-code-point source range
before generic Markdown or link processing and authenticates the exact opener, info suffix, logical body, per-line
container prefixes, closer, and EOLs.

Each record is closed and has this canonical member order:
`tag, source_sha256, source_start, source_end, identity_sha256, block_sha256, body_sha256, fence_character,
opening_length, opening_prefix_b64, info_b64, opening_eol, body_prefix_count, body_prefixes_b64, closing_state,
closing_length, closing_prefix_b64, closing_suffix_b64, closing_eol`. Decimal values are canonical non-negative
integers. Hashes are lowercase SHA-256 over UTF-8. The five `*_b64` values are strict RFC 4648 base64 of exact UTF-8
text except `body_prefixes_b64`, which encodes the NUL-separated exact prefix for each logical body line;
`body_prefix_count` is authoritative. EOL values are only empty, LF, or CRLF. `closing_state` is `present` or
`omitted_eof`; the latter requires zero closing length and empty closing prefix, suffix, and EOL, so recovery never
manufactures a closer at EOF.

`block_sha256` authenticates the complete authored slice `[source_start,source_end)` and `body_sha256` authenticates
the exact de-containerized logical body, including its mixed EOLs and final-EOL state. The identity preimage is exact
UTF-8
`docwen-fenced-source-map-v1\0<source_sha256>\0<source_start>\0<source_end>\0<block_sha256>\0<body_sha256>`.
`identity_sha256` is its SHA-256 and `tag` is `docwen-fenced-source-v1:` plus its first 32 lowercase hex characters.
Records sort by `(source_start,source_end,tag)`, may not overlap, share one source SHA within a document, and have
unique tags. Decoded small fields are bounded to 16,384 bytes; body-prefix payload to 1,048,576 bytes; prefix count
and either fence length to 65,536; the map to 16,384 records and 16,777,216 decoded payload bytes. Non-canonical
base64, decimal, EOL, prefix, ordering, range, hash, or bound fails closed.

DOCX uses a separate custom XML map with namespace
`https://docwen.dev/schema/document-fenced-source-map/v1`, root
`documentFencedSourceMap version="1"`, and one empty `fencedSource` element per record using exactly that attribute
order. It uses the same independently allocated `itemN.xml`/`itemPropsN.xml`/relationship/content-type topology,
canonical byte framing, deterministic properties UUID, and collision rules as every owned map. Every record has
exactly one inline `w:sdt` tagged with its `tag` inside the Code Block paragraph; that SDT contains the complete
visible payload and no run outside it. It may nest under an ordinary-anchor SDT and/or addressable Code target SDT.
The fenced map and inline SDT contain no source ID, target ID, anchor ID, bookmark name, target kind, or consumer
identity and create zero bookmark, `SEQ`, or `REF` facts by themselves.

Import proves closed package topology, canonical map content, one-to-one tag ownership, exact non-overlapping source
inventory, complete visible body topology/hash, and reconstruction of the complete authored block. Missing,
duplicate, unmapped, swapped, overlapping, partially wrapped, moved, host-stripped, or tampered data fails closed;
the reader does not fall back to AST ordinals or synthesize a fence. Direct/top-level, blockquote, and list-container
forms must round-trip their exact prefixes and LF/CRLF/omitted-EOF state. If a full container form cannot satisfy this
authority, conversion is unsupported rather than weakened.

### Diagnostics and single-document rewrites / 诊断与单文档重写

Every source diagnostic uses the Machine evidence identity `docwen.machine.diagnostic_evidence.v1` (schema ID
`urn:docwen:schema:machine-diagnostic-evidence:v1`). The diagnostic object adds the optional members
`evidence_schema`, `source`, `range`, `related_ranges`, and `fixes`. If any one is present, `evidence_schema`, `source`,
and `range` are all required; the identity value is exact, `related_ranges` contains at most 16 ranges, `fixes`
contains at most 8 fixes, and every nested object is closed. Diagnostics without these members retain the base
Machine diagnostic shape and make no source-coordinate or fix claim.

`source` contains the exact `input_id`, lowercase 64-hex content SHA-256, `encoding="utf-8"`,
`coordinate_system="unicode_code_point"`, `offset_base=0`, and `range_end="exclusive"`. Primary and related ranges
are `{start,end}` pairs into the authenticated authored source. A primary range is non-empty; an ID-token range
includes its leading `^`, and a semantic cross-reference range includes its leading `@`. Missing required Figure or
Table content, or a missing ID on empty Equation/Code, selects the non-empty declaration keyword without its colon.
Only a fix edit insertion may be zero-width.

Fixes are closed objects `{fix_id,edits}`. `edits` contains 1..16 ordered, non-overlapping objects
`{range,replacement}`; `replacement` is at most 4096 Unicode code points and every range uses the diagnostic's same
authenticated source coordinates. The consumer must recheck `input_id`, source SHA-256, range bounds, non-overlap,
and applicability before staging all edits, then reparse and commit all or none. Diagnostics for this semantic
series use the following exact codes:

| Diagnostic code | Condition and primary range | Permitted fix-it ID |
|---|---|---|
| `docwen.markdown.anchor.dangling` | an anchor-only line has no attachable preceding block in the same container/depth; range is that `^id` | none; DocWen does not search farther backward |
| `docwen.markdown.anchor.duplicate` | an ID already has an owner in the shared namespace; primary range is the later `^id`, with the first owner as related range | `docwen.markdown.fix.rename_anchor` when the caller supplies one conflict-free replacement |
| `docwen.markdown.anchor.invalid_id` | a `^id` has an empty suffix, illegal character, invalid placement, or exceeds 128 characters; range is the complete candidate token | `docwen.markdown.fix.rename_anchor` only with one preselected valid replacement |
| `docwen.markdown.caption.content_required` | Figure/Table has empty trimmed caption content; primary range is the non-empty declaration keyword | none; DocWen does not invent prose |
| `docwen.markdown.caption.object_mismatch` | no unique adjacent captionable object exists within zero or one blank line, including two-sided ambiguity or an intervening block/container boundary; primary range identifies the declaration/boundary | none; DocWen does not guess ownership |
| `docwen.markdown.caption.empty_equation_target_required` | Equation or Code has both empty trimmed caption content and no ID; primary range is the declaration keyword | `docwen.markdown.fix.add_semantic_id`, whose insertion edit alone has a zero-width range at declaration end |
| `docwen.markdown.cross_reference.missing` | the supplied locator has no target; range is the complete `@[[...]]` | `docwen.markdown.fix.add_semantic_id` only when one intended ID-less semantic object is already uniquely selected by the caller |
| `docwen.markdown.cross_reference.ambiguous` | a same-document authored-name selector selects more than one semantic target; range is the complete `@[[...]]` and related ranges identify all matching Heading/caption declarations | none; the caller must select a full path or establish a stable ID |
| `docwen.markdown.cross_reference.non_semantic_target` | the resolved ID belongs only to an ordinary block anchor; range is the complete `@[[...]]` | `docwen.markdown.fix.move_anchor_to_declaration` only for one adjacent, matching, ID-less declaration; otherwise none |
| `docwen.markdown.cross_reference.alias_stale` | Alias differs from current resolved title/caption; warning over the complete Alias | none; an explicit custom title remains valid |

All codes above have severity `error` except `alias_stale`, which is `warning`. There is no generic “caption ID
missing” diagnostic: Figure/Table/Equation/Code captions may omit an ID under the rules above. A fix is offered only
when the declaration, object, replacement ID, and supplied in-document reference set are unambiguous. A DocWen
rewrite plan is limited to one supplied Markdown document. It may update a declaration, Heading, ordinary anchor,
and matching `@[[...#^id]]`/`[[...#^id]]`/`![[...#^id]]` occurrences in that document. It does not scan a Workspace,
resolve `Page`, or rename other files; an external multi-document transaction owner must apply its own resolver and
journal. Neither layer may convert an ordinary object anchor into a semantic target by inference or generate anchors
for unrelated blocks.

Disabled numbering is a valid resolved target state. A reference carries an empty `cached_number` and displays its
Alias or current target title; it is not an error diagnostic. Plan admission separately uses
`docwen.numbering_export_plan.missing`, `docwen.numbering_export_plan.invalid`, and
`docwen.numbering_export_plan.unsupported_materialization`. These have no Markdown range/fix: missing, malformed,
contradictory, or non-portable plan input must not be disguised as disabled numbering.

An adapter mapping is total rather than string passthrough. It maps the ten diagnostic and three fix suffixes above
one by one, preserves severity, source identity/hash, primary/related ranges and edit preconditions, and has no
default branch. Consumer-only resolver diagnostics do not enter this table. An unknown code/fix or invalid evidence
envelope fails the structured handoff instead of being coerced or dropped. Coordinate conversion, when needed by a
consumer, happens only after evidence validation; DocWen never reports UTF-8 byte offsets, UTF-16 units, inferred
line/column locations, normalized text, or inclusive ends.

### DOCX projection / DOCX 投影

An addressable semantic target uses the deterministic 40-character Word bookmark name `DW_T_<digest>`, where `<digest>`
is the first 35 lowercase hexadecimal characters of SHA-256 over the exact UTF-8 byte sequence
`docwen-target-map-v1\0<kind>\0<source-id>`. `<kind>` is exactly `heading`, `figure`, `table`, `equation`, or
`code_block`; the
separators are single NUL bytes and the source ID is not normalized. Before rendering, DocWen compares complete
64-hex hashes, source IDs, exact bookmark names, and Word's case-insensitive bookmark namespace. A full or truncated
digest collision, pre-existing bookmark conflict, duplicate mapping, or inconsistent metadata fails before package
commit; no suffix guessing is allowed.

For an enabled simple caption target, the bookmark is in the caption paragraph. Its range begins immediately before
that caption's `SEQ` complex field and ends immediately after the field end, so it encloses the field and its cached
numeric result only—not the localized label, punctuation, caption text, or object. An enabled chapter caption instead
encloses the complete `STYLEREF` field, chapter separator run, and `SEQ` field as one contiguous bookmark; both cached
field results plus the separator exactly equal the plan's derived number. An ID-bearing disabled caption
retains navigation through the same deterministic bookmark name, but that bookmark is zero-width at the start of the
caption paragraph before all visible runs and there is no `SEQ`. The four field counter names are exactly `Figure`,
`Table`, `Equation`, and `Code`. A Heading target binds its bookmark to the heading paragraph; when enabled, it also
binds the plan-supplied list/heading numbering. A numbered
Heading cross-reference uses the Word equivalent of `REF DW_T_<digest> \n \h` so only the heading number is
materialized. Other semantic cross-references use `REF DW_T_<digest> \h` with a cached numeric result. New REF
fields append `\* MERGEFORMAT` so native field updates retain the result's text formatting. Readers continue to
accept the existing form without this switch; both forms require the same authenticated bookmark, Heading-number
and hyperlink switches, and permit no other format switch. The switch does not change occurrence-map identities
or cached-number authority. Alias rich runs are appended outside the REF field. An unnumbered semantic reference
fails before rendering and creates no `REF`. Ordinary navigation to a semantic ID lands in the declaration/Heading
paragraph regardless of numbering enablement. A caption or Heading without an ID may still be numbered, but creates
no bookmark or target-map entry.

#### Heading-style binding map / 标题样式绑定表

Every generated addressable Heading records its source ID, source level (1–9), actual template `styleId`, and
primary style name in `https://docwen.dev/schema/document-heading-style-binding-map/v1`. The closed
`documentHeadingStyleBindingMap` root has `version="1"`; its `binding` children are ordered by `source_id`
and contain exactly `source_id,level,resolved_style_id,visible_name`. The map is present exactly when the
request generates addressable Headings. The usual owned custom-XML package and deterministic UUID proofs apply.
The recorded target set must equal the Heading target-map set. Each paragraph retains exactly its recorded
`pStyle`, which resolves one existing paragraph style with the exact recorded ID and primary name. Duplicate,
missing or wrong-type styles and missing, extra or changed bindings fail closed. Template aliases remain opaque.

Generated Headings also carry their source level as direct `outlineLvl`, including Headings without an ID.
This does not change the template's shared style. On Markdown export, an authenticated Heading level or explicit
direct outline level takes precedence over style-name, quote/code-style and shading heuristics. Original template
Headings are not registered as new request targets.

每个本次生成且有 ID 的标题都记录源码 ID、1–9 级标题级别、模板的真实 `styleId` 和直接主名称；
绑定表与目标表的标题集合必须完全一致。实际段落必须引用记录的唯一段落样式，不凭默认 ID、名称前缀或别名猜测。
本次生成的标题也写入直接 `outlineLvl`，包括无 ID 标题，但不改模板共享样式；回读优先采用已证明的源码级别或
明确的直接大纲级别，灰底和代码／引用样式启发式不能将其改成其他块。模板原有标题不被认作新生成目标。

#### Generated caption ownership / 生成题注的所有权

Every package with generated captions also contains
`https://docwen.dev/schema/document-paired-caption-map/v2`. Its closed `documentPairedCaptionMap` root has
`version="2"`, `source_sha256`, positive `caption_count`, and `sequence_scope` (24 lowercase hexadecimal characters).
The count includes all generated addressable,
ID-less, paired, and standalone captions. Each enabled ID-less paired caption has one `pair` record containing
exactly `ordinal,kind,tag`; records follow their positions in that complete caption inventory. The pair tag is
`docwen-caption-pair-v1:` plus the lowercase SHA-256 of UTF-8
`docwen-caption-pair-v1\0<source_sha256>\0<ordinal>\0<kind>`. Empty pair records are valid when all generated
captions already have target, disabled-occurrence or standalone ownership.

The logical numbering plan retains `Figure`, `Table`, `Equation`, and `Code`. Generated native fields instead use
`DW_F_<sequence_scope>`, `DW_T_<sequence_scope>`, `DW_E_<sequence_scope>`, and `DW_C_<sequence_scope>` respectively.
The writer allocates one scope per request after checking all existing package fields, including split complex
instructions and simple fields in non-default story paths. Proof and recovery require that exact persisted scope.
Visible labels, numbering switches and REF bookmarks retain their meanings. Template counters remain independent
before and after generated content; no reset is added to a shared template counter. Neutral captions use the same
allocation rule, but their physical identifier alone never establishes caption ownership.

题注显示标签和逻辑编号计划保持不变；原生 SEQ 使用本请求独立标识，所有权表必须记录并严格证明该标识。
模板正文前后的原有序列保持独立，不能通过重置模板同名计数器来修正生成题注。

Each pair owns one closed block SDT containing its caption and one logical native object in the order below.
Ordinary v3 pairs belong directly to the main body; resolved pairs may additionally occupy a proven container
position. Pair tags, order, cardinality, complete caption count, style, field materialization and native object
evidence must agree. The caption-style and caption-ownership maps are both required when captions exist.
Removing an entire ownership map, unwrapping or duplicating a pair, or damaging its field cannot turn a generated
caption into silently ignored prose. A fixed template caption remains ordinary template content even when it
shares the same style or contains a valid `SEQ` field. Style and physical adjacency do not establish ownership.
Before saving, the writer separately tracks original template nodes and explicitly bound generated captions.
Only surviving original nodes receive a template allowance; new unbound paragraphs and replacement copies fail.
Template metadata can be filled before final capture; surviving template paragraphs must then remain identical
through save and reopen.

凡生成题注，同时保存题注所有权表；总数涵盖本次全部有 ID、无 ID、配对及独立题注。启用编号且无 ID 的配对题注
用独立摘要 SDT 包住题注和原生对象，其出现顺序、完整总数、样式、域及对象证据必须一致。已有目标、禁用出现或
独立题注证据继续负责相应结构。删除整张所有权表、剥离／复制配对结构或损坏新题注的域都会失败；模板固定题注即使
同样式、也有合法 `SEQ`，仍保持模板内容，不因样式或相邻位置而被认作本次生成题注。这不创建源码 ID 或书签。
写出时另行区分原模板节点与明确绑定的新题注：新增但未绑定的段落、替换原段落的副本不能继承模板豁免。
最终捕获前允许模板元数据填充和锚点消费，捕获后保存重开须保持存活的模板段落原样。

DOCX caption/object order is fixed by the declaration's semantic kind and is not selected by a profile or Export
Style. A Figure-labelled carrier is immediately followed by its resolved `figure_caption` paragraph. A resolved
`table_caption`, `equation_caption`, or `code_block_caption` paragraph is immediately followed by its
one native carrier. Semantic kind and carrier structure are independent: the carrier may be an image paragraph,
native table, block equation, or fenced code block; Figure plus a native multi-image table therefore remains a
Figure-labelled native table rather than becoming a Table caption or rasterized image. A fenced Code carrier's
consecutive Word paragraphs count as one logical object. Direct adjacency is measured between logical blocks; an
ordinary-anchor SDT that wraps the carrier is the same carrier, not an intervening block. DOCX-to-Markdown always
restores the canonical source order of declaration followed by carrier.

An ID-less caption is recovered only from its explicit occurrence ownership, fixed direct adjacency, and the one
exact request-resolved managed caption style authenticated by the caption-style binding map below. When enabled, it additionally requires exactly
one closed simple-`SEQ` or chapter-`STYLEREF`+separator+`SEQ` materialization and matching cached result under the
resolved numbering/export plan. A disabled ID-less declaration requires the independent occurrence authority below;
style plus adjacency alone is never proof of a declaration. An ID-less caption has no
`docwen-target-v1:` pairing SDT, target-map or reference-occurrence-map record, hidden/generated ID, bookmark,
hyperlink target, or `REF`. Import fails closed when the semantic-kind-defined DOCX order is reversed, a logical block
intervenes, the native carrier proof is absent, the style or `SEQ` kind/count/cached number is inconsistent, or one
caption/carrier participates in multiple pairing claims, including claims from both sides. It never guesses a pair,
coerces the carrier structure to the semantic kind, or invents an ID.

#### Caption-style binding map / 题注样式绑定表

Whenever a request renders at least one Figure/Table/Equation/Code caption, including an ID-less caption, it emits
one independent closed custom XML item in namespace
`https://docwen.dev/schema/document-caption-style-binding-map/v1`. This item authenticates request-local style
identity only. It is not a caption/object pairing claim, semantic target, source anchor, hidden ID, bookmark, or
authorization to infer a target. No such item is emitted when the request renders no caption.

The exact root is
`<documentCaptionStyleBindingMap xmlns="https://docwen.dev/schema/document-caption-style-binding-map/v1" version="1">`.
It has exactly four empty `binding` children in this fixed order: `figure_caption`, `table_caption`,
`equation_caption`, `code_block_caption`. Every child has attributes in exact order
`semantic_key,resolved_style_id,visible_name`; there are no other elements, attributes, text, or tails. The four
semantic keys, case-insensitively unique resolved style IDs, and case-insensitively unique managed visible names are
closed. XML byte framing, escaping, `itemN.xml`/`itemPropsN.xml`/relationships/content-types topology, and
deterministic UUID use the same rules as the target map, with this caption-style namespace in the UUID preimage.

On import, each binding must select exactly one `w:style` in `word/styles.xml` by exact `w:styleId`; that style must
be a paragraph style and contain exactly one direct `w:name` equal to `visible_name`. Existing template aliases
are preserved but never supply identity or fallback authority. A resolved ID may contain any supported nonempty
OOXML style-ID text, including localized characters; canonical map serialization escapes its XML value.
Preserving an unrelated conflicting user style may leave the same visible name elsewhere; only the collision-free
resolved style ID is identity. If the recorded ID is absent after Office renumbers styles, import may rebind it
only to one style with the exact recorded `visible_name`; duplicate names, a conflicting existing ID, or
duplicate current IDs fail closed. The original custom XML and its UUID remain unchanged. This is an explicit
name-to-current-ID binding, not localized-name or prefix inference. Every addressable and ID-less caption paragraph must contain exactly one direct
`w:pPr/w:pStyle`, and its value must equal the binding selected by the caption's structural kind. Prefix matching,
the canonical requested style ID after it was displaced by a conflict, localized-name guessing, `SEQ`-kind
guessing, and cross-kind fallback are forbidden. A missing/extra/reordered map record, changed content/UUID/topology,
missing/duplicate/wrong-type/wrong-name style, absent/duplicate/mismatched `pStyle`, or style-map stripping
fails closed. The renderer binds the same complete four-entry request-local style table before it records any
caption and proves the reopened map and `styles.xml` before artifact registration.

题注绑定使用真实且唯一的 `styleId` 及精确的直接名称。模板已有别名保留，但别名不提供身份或回退依据；
非空、受支持的本地化样式 ID 按 XML 值转义保存。宿主重编 ID 后，只允许按唯一的原记录名称重新绑定，
类型、名称、ID 唯一性、实际段落 `pStyle` 和绑定表的完整性检查保持严格。

#### Disabled ID-less caption occurrence authority / 禁用且无 ID 题注出现权威

Every disabled Figure/Table/Equation/Code declaration without an ID has exactly one independent block-level
`w:sdt` tagged `docwen-numbering-occurrence-v1:<digest32>`. Its `w:sdtContent` contains exactly the caption paragraph
and one authenticated native carrier in the semantic-kind-defined physical order above, with no third block. A
fenced Code carrier's paragraphs count as one carrier; an ordinary-anchor SDT may wrap the carrier and still occupies
that one slot. This
wrapper is source-recovery pairing only. It creates no target, hidden ID, bookmark, `SEQ`, `REF`, or number.

The full digest is lowercase SHA-256 over exact UTF-8
`docwen-numbering-occurrence-map-v1\0<source_sha256>\0<source_start>\0<source_end>\0<kind>\0false\0\0\0<plan_sha256>`;
`digest32` is its first 32 hexadecimal characters. Ranges use the authenticated source's zero-based Unicode-code-
point, exclusive-end system and cover the complete declaration-plus-object pair. `kind` is exactly
`figure|table|equation|code_block`; the two consecutive empty fields are the canonical null encodings for target ID
and derived number.

All records live in one custom XML item with namespace
`https://docwen.dev/schema/document-numbering-occurrence-map/v1`. The exact root is
`documentNumberingOccurrenceMap` with attributes in order `version,plan_sha256`, where version is `1` and the plan
digest matches both required input envelopes. Its only children are empty `occurrence` elements with attributes in
exact order
`tag,source_sha256,source_start,source_end,kind,enabled,target_id,derived_number,plan_sha256,sha256`.
`enabled` is exactly `false`; `target_id` and `derived_number` are exactly empty strings; `sha256` is the full digest.
Records sort by integer `(source_start,source_end)` then kind/tag and may not overlap or duplicate a range/tag. The map
is emitted if and only if at least one such occurrence exists and is never emitted empty. The zero values in the
following canonical item line are field-shape placeholders; a real writer recomputes every digest:

```xml
<documentNumberingOccurrenceMap xmlns="https://docwen.dev/schema/document-numbering-occurrence-map/v1" version="1" plan_sha256="0000000000000000000000000000000000000000000000000000000000000000"><occurrence tag="docwen-numbering-occurrence-v1:00000000000000000000000000000000" source_sha256="0000000000000000000000000000000000000000000000000000000000000000" source_start="0" source_end="20" kind="table" enabled="false" target_id="" derived_number="" plan_sha256="0000000000000000000000000000000000000000000000000000000000000000" sha256="0000000000000000000000000000000000000000000000000000000000000000"/></documentNumberingOccurrenceMap>
```

The map owns an independently allocated canonical custom-XML trio:
`/customXml/itemN.xml`, `/customXml/itemPropsN.xml`, and `/customXml/_rels/itemN.xml.rels`, plus one document
relationship and the two content-type Overrides. It uses the target map's exact relationship types, `rId`/`itemN`
collision rules, lexical Override insertion, UTF-8/no-BOM declaration-one-LF-single-root-one-final-LF framing, and
UUIDv5 formula, substituting this namespace as the sole `ds:schemaRef/@ds:uri` and UUID namespace preimage. No trio
part or relationship may be shared with another owned map.

Import recomputes every digest, proves one-to-one record/SDT ownership, exact plan/source hashes and ranges, exact
managed caption style, exact kind and physical two-block order, and absence of bookmark/`SEQ`/`REF`. Missing, extra,
enabled/non-null, overlapping, reordered, wrong-kind, wrong-plan, host-stripped, partially wrapped, reversed-pair,
map-byte/UUID/relationship/content-type, or visible-content tamper fails closed. It never falls back to style,
adjacency, paragraph order, or a historical numbering-cleanup heuristic.

#### REF-based semantic-reference occurrences / 基于 REF 的语义引用出现位置

Every semantic-reference occurrence rendered with a `REF` field has a separate reversible source-recovery record.
This includes a stable-ID or authored-name selector that resolves to an enabled ID-bearing Heading or caption. The
occurrence is wrapped in exactly one inline `w:sdt` tagged `docwen-ref-occurrence-v1:<digest32>`. The SDT contains
exactly one `REF` field followed by any authored Alias rich runs; the Alias is outside `REF` but inside this SDT, so
the visible presentation remains number plus Alias. This occurrence wrapper is not a target, bookmark, second ID, or
authorization to rewrite Markdown.

`digest32` is the first 32 lowercase hexadecimal characters of SHA-256 over the exact UTF-8 byte sequence
`docwen-ref-occurrence-map-v1\0<source-sha256>\0<start>\0<end>\0<authored-token>\0<resolved-bookmark-name>\0<cached-number>`.
`source-sha256` is the complete lowercase 64-hex source digest; `start` and `end` are decimal zero-based Unicode
code-point offsets with an exclusive end. `authored-token` is the exact range from the leading `@` through the
closing `]]`, including the authored page locator, stable-ID or Heading-path selector, and optional Alias.
`resolved-bookmark-name` is the exact `DW_T_` bookmark referenced by the field, and `cached-number` is the exact
cached numeric result inside that `REF` field. None of these values is normalized.

The records live in one separate custom XML item with namespace
`https://docwen.dev/schema/document-reference-occurrence-map/v1`. The item is emitted if and only if at least one
REF-based semantic-reference occurrence exists. Its closed root is
`<documentReferenceOccurrenceMap xmlns="https://docwen.dev/schema/document-reference-occurrence-map/v1" version="1">`;
its only children are empty `referenceOccurrence` records with attributes in exact order
`tag,source_sha256,source_start,source_end,authored_token,resolved_bookmark_name,cached_number`. Records sort by integer
`(source_start,source_end)` and then `tag`. Unknown elements, attributes, text, order, or duplicate tags/ranges are
invalid. XML escaping applies to attribute values.

This separate item uses the target map's collision-free `itemN.xml`/`itemPropsN.xml`/relationships/content-types
topology and exact byte framing. Its one `ds:schemaRef/@ds:uri` is the reference-occurrence namespace above, and its
deterministic item UUID uses that namespace in the target-map UUID formula. It never enters the semantic target map
or the ID-less soft-reference map. Import recomputes the complete digest and verifies one matching inline SDT, exact
source identity/range/token, exact `REF` bookmark/instruction/cached result, and exact visible number-plus-Alias runs.
Missing, duplicate, overlapping, changed, host-stripped, or cross-linked SDT/map data fails closed; the importer does
not flatten the occurrence or infer a selector from the target.

When an authored-name reference resolves uniquely to an ID-less Heading or caption, DocWen must not write an ID back to Markdown,
invent a bookmark, add a target-map entry, or emit a `REF`/hyperlink field. The DOCX occurrence is static cached
number text followed by any authored Alias, wrapped in exactly one inline non-target SDT. Its tag is
`docwen-soft-ref-v1:<digest32>`, where `digest32` is the first 32 lowercase hex characters of SHA-256 over exact UTF-8
`docwen-soft-ref-map-v1\0<source-sha256>\0<start>\0<end>\0<authored-token>`; offsets are decimal zero-based Unicode
code-point offsets with an exclusive end, and the authored token includes its leading `@` and optional Alias.

The complete token is stored outside target metadata in one closed custom XML item with namespace
`https://docwen.dev/schema/document-soft-reference-map/v1`. Its root is
`<documentSoftReferenceMap xmlns="https://docwen.dev/schema/document-soft-reference-map/v1" version="1">`; each
empty `softReference` record has attributes in exact order `tag,source_sha256,source_start,source_end,authored_token,cached_number`,
and records sort by integer `(source_start,source_end)` then tag. XML escaping applies. This item uses the same
collision-free `itemN.xml`/`itemPropsN.xml`/relationships/content-types allocation, byte framing, deterministic item
UUID, and one-schemaRef rules as the target map, but its schemaRef URI is this soft-reference namespace. It is a
source-recovery map, never a target/bookmark map.

Import verifies the complete digest, unique inline SDT, authenticated source coordinates/token, and exact static
cached-number text before restoring the authored semantic token. Missing, duplicate, changed, or host-stripped
SDT/map data fails closed. If export cannot emit this reversible projection, conversion fails with a structured
cross-reference diagnostic. An enabled ID-bearing target uses the addressable bookmark/REF projection even when
selected by name.

A valid disabled target, including one with a stable ID, uses the inline soft-reference carrier. Its map record has
an empty `cached_number` and an additional non-empty `fallback_text` attribute containing Alias or current title.
Numbered records have a non-empty `cached_number` and no `fallback_text`. Import validates this exclusive choice
and the actual visible text. It creates no numeric bookmark or REF field for an unnumbered occurrence. These
semantic records contain no original Markdown document snapshot.

#### Resolved citation item and occurrence authority / 已解析引文条目与出现权威

A resolved Citation keeps three identities separate: the authored `citation_key` is a mutable lookup key,
`record_id` plus `record_sha256` is the provider's stable/versioned record identity, and the Word-safe tag below is
an opaque package-local address. DocWen never truncates a record identity into a field, treats the key as identity,
queries a citation database, or accepts a third input. The provider-supplied `presentation` and complete
`cached_result` remain authoritative; DocWen does not run CSL or recompute either string.

For each unique `(record_id,record_sha256,presentation)` in the authenticated source document, let
`presentation_sha256` be lowercase SHA-256 of exact UTF-8 `presentation`. The item full digest is lowercase SHA-256
of exact UTF-8
`docwen-citation-item-map-v1\0<source_sha256>\0<record_id>\0<record_sha256>\0<presentation_sha256>`.
Its Word field tag is exactly `DWCIT_<digest32>`, where `digest32` is the first 32 lowercase hexadecimal characters;
the complete tag is therefore exactly 38 ASCII characters matching `DWCIT_[0-9a-f]{32}`. One `record_id` may occur
under different authored keys, versions, or occurrence-specific presentations. Only an exact three-field tuple is
deduplicated; every distinct tuple receives its own authenticated item record and opaque tag, without changing the
stable `record_id`. A different full preimage with the same full digest, the same truncated Word tag, or an existing
non-owned CITATION tag is a collision and fails before package mutation.

Item authority lives in one custom XML item with namespace
`https://docwen.dev/schema/document-citation-item-map/v1`. Its exact root is
`documentCitationItemMap` with attributes in order `version,source_sha256`, where version is `1`. Its only children
are empty `item` records with attributes in exact order
`word_tag,record_id,record_sha256,presentation_base64,presentation_sha256,sha256`; `sha256` is the full item digest
and `presentation_base64` is canonical padded RFC 4648 base64 of exact UTF-8 presentation with no whitespace.
Records are unique and sort by Unicode code-point `word_tag`. The item map is emitted if and only if at least one
resolved Citation exists and is never emitted empty.

For each Citation item reference, `item_ref_sha256` is lowercase SHA-256 of exact UTF-8
`docwen-citation-item-ref-v1\0<citation_key>\0<word_tag>\0<item_sha256>`. Let `cached_result_sha256` be lowercase
SHA-256 of exact UTF-8 `cached_result`, and let `<item_ref_sha256_csv>` be the ordered lowercase full item-reference
digests joined by a single comma with no spaces. The Citation occurrence full digest is lowercase SHA-256 of exact
UTF-8
`docwen-citation-occurrence-map-v1\0<source_sha256>\0<source_start>\0<source_end>\0<source_slice_sha256>\0<form>\0<cluster_id>\0<cached_result_sha256>\0<item_ref_sha256_csv>`.
Its inline SDT tag is `docwen-citation-occurrence-v1:<digest32>` and its bookmark name is `_DWC_<digest35>`, using
the first 32 and 35 lowercase hexadecimal characters respectively. The bookmark is exactly 40 ASCII characters;
neither physical name encodes or replaces `cluster_id`.

Occurrence authority lives in a separate custom XML item with namespace
`https://docwen.dev/schema/document-citation-occurrence-map/v1`. Its exact root is
`documentCitationOccurrenceMap` with attributes in order `version,source_sha256`, where version is `1`. Its
`citationOccurrence` children sort by integer `(source_start,source_end)` then tag, do not overlap, and have
attributes in exact order
`tag,bookmark_name,source_sha256,source_start,source_end,source_slice_sha256,authored_token_base64,form,cluster_id,cached_result_base64,cached_result_sha256,sha256`.
Each occurrence has 1..64 empty `itemRef` children in authored order with attributes in exact order
`citation_key,word_tag,item_sha256,sha256`; the last value is `item_ref_sha256`. The two base64 attributes are
canonical padded RFC 4648 encodings of exact UTF-8 strings. There are no other elements, attributes, text, or tails.
If and only if the document contains at least one resolved Citation, it has exactly one item map and exactly one
non-empty occurrence map. Every item record is referenced by at least one `itemRef`, and every `itemRef` resolves to
exactly one item record with the same `word_tag` and full `item_sha256`; orphan, dangling, or unused records fail
closed.

Every occurrence is one inline direct-paragraph `w:sdt` with the exact occurrence tag. Its `w:sdtContent` contains
only the complete `_DWC_` bookmark and one locked, clean complex field: begin `w:fldChar` has
`w:fldCharType="begin"` and `w:fldLock="true"` with no `w:dirty`; then exact `xml:space="preserve"` instruction
` CITATION <word_tag_1> \m <word_tag_2> ... `, separator, the exact provider `cached_result`, field end, and bookmark
end. A one-item occurrence omits every `\m`. The SDT, bookmark, field, occurrence record, and ordered itemRefs are
one-to-one. The bookmark/SDT is source recovery only, not a bibliography record identity, semantic target, or
authorization to rewrite the authored Citation.

Both maps independently allocate the target map's canonical `itemN.xml`/`itemPropsN.xml`/relationships/content-
types trio. Each uses its own namespace as the sole `ds:schemaRef/@ds:uri` and UUID preimage, plus the same
UTF-8/no-BOM declaration-one-LF-single-root-one-final-LF framing and lexical allocation rules; no trio, relationship,
UUID, or item number is shared. Before mutation, DocWen compares all full preimages/digests and rejects full or
truncated item-tag, SDT-tag, bookmark-name, case-insensitive existing bookmark, record-version/presentation map
mismatch, source-range, or custom-part collision.

Import accepts a Citation only when both canonical maps and their OPC trios, the exact inline SDT/bookmark/locked
CITATION field, every mapped Word tag and ordered `\m`, provider cache, source hash/range/token, keys, record IDs,
record hashes, and presentations agree. It restores the authenticated authored token and neutral identities; it
does not derive identity from the Word tag or cached display. Missing, extra, reordered, duplicated, unlocked/dirty,
tampered, host-stripped, cross-linked, or collision-injected evidence fails closed. Headless XML and round-trip gates
are separate from Word, WPS, and LibreOffice Update Fields/open-save-reopen observations; host parity is required
before this lowering may enter a packaged candidate.

Every addressable semantic target also has exactly one outer block-level `w:sdt`. Its `w:tag/@w:val` is
`docwen-target-v1:<pair-digest>`, where `<pair-digest>` is the first 32 lowercase hexadecimal characters of the same
complete target digest used for its `DW_T_` bookmark. A Heading target SDT contains exactly one heading paragraph. A
caption target SDT contains exactly one caption paragraph and exactly one authenticated native carrier, in the
semantic-kind-defined physical order frozen above, with direct adjacency and no third block. A fenced code carrier's
Word paragraphs collectively count as that one carrier. If the carrier has a distinct ordinary anchor, that anchor's
SDT may occupy the carrier slot inside this outer SDT and still counts as one carrier. The outer
SDT is required reversible internal pairing, not a source anchor, public target, or optional extra marker; it never
emits a Markdown token. Import rejects a missing, duplicate, mistagged, wrong-kind, or wrong-cardinality pairing SDT.

An ordinary `^id` never receives a Word bookmark or a `SEQ`/`REF` field. For reversible Markdown recovery, DocWen
wraps the corresponding block in one block-level `w:sdt`. Its opaque tag is
`docwen-anchor-v1:<digest>`, where `<digest>` is the first 32 lowercase hexadecimal characters of SHA-256 over exact
UTF-8 `docwen-anchor-map-v1\0anchor\0<source-id>`. The tag does not reveal the source ID. The wrapper must contain
exactly one corresponding block and may not be used as a Word hyperlink target. Import verifies unique tags, exact
single-block containment, the complete hash, source ID, tag, and block kind against the custom XML map; missing,
duplicated, moved, or changed data fails closed rather than guessing an anchor location.

#### Nested ordinary-anchor topology map / 嵌套普通锚点拓扑表

The closed four attributes of each ordinary-anchor record in `document-target-map/v1` remain
`block_kind,source_id,tag,sha256`, and each ordinary-anchor SDT remains tag-only. Nested ordinary anchors therefore use
one independent consumer-neutral custom XML item; this does not revise or alias the target-map identity. Its namespace
is `https://docwen.dev/schema/document-anchor-topology-map/v1`, its root is
`documentAnchorTopologyMap version="1"`, and its only children are empty `edge` records with attributes in exact order
`child_tag,parent_tag,sha256`.

An edge records only the direct ordinary-anchor parent derived from the source owner-path rule above. Its `sha256` is
the lowercase SHA-256 over exact UTF-8
`docwen-anchor-topology-edge-v1\0<child_tag>\0<parent_tag>`. Edges sort by `(child_tag,parent_tag)` Unicode code-point
order. Each child appears at most once, neither endpoint may equal the other, and the complete graph must be an
acyclic forest. Both tags must select exactly one ordinary `docwen-anchor-v1:` record in the same
`document-target-map/v1` and exactly one block SDT in `word/document.xml`; `docwen-target-v1:` and
`docwen-fenced-source-v1:` tags are never topology vertices. The map contains no source ID, Markdown path, consumer
identity, visible text, bookmark, or target kind.

The exact canonical item body is:

```xml
<documentAnchorTopologyMap xmlns="https://docwen.dev/schema/document-anchor-topology-map/v1" version="1"><edge child_tag="docwen-anchor-v1:11111111111111111111111111111111" parent_tag="docwen-anchor-v1:22222222222222222222222222222222" sha256="28a486c7939e34bd8d6654ec694c0a7fdbf3f1af2aceb37d76db22d6b01124de"/></documentAnchorTopologyMap>
```

This item is emitted if and only if the source projection has at least one direct ordinary-anchor parent edge. Two or
more unrelated ordinary anchors, nesting under only a semantic-target SDT, or an ordinary anchor containing only a
fenced-source carrier emits no topology item, relationship, property part, or content-type override. When emitted,
the item independently allocates the lowest collision-free `itemN.xml` trio and uses the target map's exact document
relationship, item-properties relationship, content types, XML declaration/LF/final-LF byte framing, and
`UUIDv5(NAMESPACE_URL, UTF-8(map_namespace + "\0" + sha256(itemN.xml-bytes).lowercase_hex))` formula, substituting the
topology namespace as both `map_namespace` and the sole `ds:schemaRef/@ds:uri`. Existing target-map bytes and UUID do
not change.

Every edge has one and only one physical nesting observation: the parent ordinary-anchor SDT is outside the child,
and the child is its nearest ordinary-anchor descendant in the corresponding `w:sdtContent`. No unrecorded ordinary
anchor SDT may intervene. Recursively flattened logical body-element ranges must be laminar: the child's ordered range
is either a proper contiguous subset of the parent's (*strict*) or the same ordered range (*equal*). Equal physical
ranges are legal only with the authenticated source owner path, edge, and outer-parent/inner-child XML order; block
kind or an equal element set never chooses direction. Missing or extra edges/maps, a second parent, cycle, unknown
endpoint, swapped tags, reversed wrappers, partial overlap, changed edge/hash/order/bytes/UUID/relationship, or a map
stripped by a host fails closed.

For this quote containing only one fenced block and its inner anchor, both ordinary wrappers cover the same visible
Code Block paragraph even though source ownership is nested. The exact physical order is outer quote ordinary SDT,
inner `code_block` ordinary SDT, inline fenced-source carrier SDT, then visible payload; recovery reports ordinary
groups inner-to-outer and restores the authenticated source prefixes:

````md
> ```mermaid
> graph TD
> ```
>
> ^inner-fence

^outer-quote
````

The inverse container orders are also source-authoritative, not a hard-coded kind ranking:

````md
> - one
> - two
>
> ^inner-list

^outer-quote
````

````md
- > quoted
  > continued

  ^inner-quote

^outer-list
````

### Reversible target-map package parts / 可逆 target-map 包部件

Semantic targets and ordinary-anchor SDTs share one consumer-neutral custom XML map. No map part is emitted when both
sets are empty. Otherwise, the writer allocates the lowest
positive `N` for which none of `/customXml/itemN.xml`, `/customXml/itemPropsN.xml`, and
`/customXml/_rels/itemN.xml.rels` exists. It then emits all of these package facts:

- `/word/_rels/document.xml.rels` has one relationship with the lowest unused numeric `rIdK`, from
  `/word/document.xml` to
  `../customXml/itemN.xml`, with type
  `http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml`;
- `/customXml/_rels/itemN.xml.rels` has exactly one relationship, `Id="rId1"`, target `itemPropsN.xml`, and type
  `http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps`;
- `[Content_Types].xml` has an `Override` for `/customXml/itemN.xml` with content type `application/xml` and an
  `Override` for `/customXml/itemPropsN.xml` with content type
  `application/vnd.openxmlformats-officedocument.customXmlProperties+xml`; and
- `/customXml/itemPropsN.xml` is UTF-8 XML with root `ds:datastoreItem`, namespace
  `http://schemas.openxmlformats.org/officeDocument/2006/customXml`, one deterministic braced UUID in
  `ds:itemID`, and exactly one `ds:schemaRefs/ds:schemaRef` whose `ds:uri` is the target-map namespace below.

The newly owned relationship, properties, and content-type records have these exact structures; `K`, `N`, and
`{DETERMINISTIC-UPPERCASE-BRACED-GUID}` are the only placeholders. `TargetMode` is absent. Existing unrelated records
retain their relative order; the new document relationship is inserted without reordering them, the two new
Overrides are inserted in `PartName` lexical order without reordering unrelated entries, and the item relationship
has no other siblings.

On import, equivalent host serialization may use ASCII XML whitespace and a
unique `Default Extension="xml" ContentType="application/xml"` in place of a
redundant item Override. A host may also preserve exactly one empty
`ds:schemaRefs` element. That shape is accepted only with the actual closed
owned-map root namespace, its canonical content and recomputed deterministic
UUID, the exact properties envelope, unique document/item relationships and
correct content types. A wrong URI, multiple schema references, missing parts,
extra properties content or mismatched UUID still fails. This serialization
compatibility does not bypass authored-ID, navigation or fenced-source proofs.

Fenced-source character streams also accept a single leading empty `w:rPr`, including a run containing only
that empty properties element, and `w:br w:type="textWrapping"` as the default line break. These nodes add no
different source characters. Non-empty run properties, page/column/clear breaks and attributed tabs or carriage
returns remain outside this lexical compatibility; visible-body and reconstructed-block hashes are still required.
Empty `w:proofErr` grammar/spelling anchors between runs also contribute no source characters. They must have
exactly one `w:type` attribute, with value `gramStart`, `gramEnd`, `spellStart` or `spellEnd`, and no text, tail or
children. Unknown types, extra attributes and payload-bearing proofing markers remain invalid. Run splitting and
these zero-character anchors do not bypass the body/block hashes, source length, package identity or carrier proof.

Hosts may also normalize CRLF and LF in the fenced carrier's break nodes or its two framing EOL attributes.
The reader first proves the complete closed carrier and physical inventory. If the visible body already matches
its original hash, that exact body is authoritative; otherwise only the two uniform LF/CRLF spellings are tried.
Non-empty framing EOLs have the same two candidates, with at most eight combinations per record. Exactly one
combination must match the original body hash, reconstructed-block hash and source length. Its recovered framing
is used on the parsed map copy before the original deterministic customXML UUID check, followed by the normal
document binding. Text, indentation, tabs, line count, final-EOL state and other map fields are never repaired.
A host-normalized mixed-EOL body that cannot pass these hashes remains outside this compatibility.

```xml
<!-- in /word/_rels/document.xml.rels -->
<Relationship Id="rIdK" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/itemN.xml"/>

<!-- complete /customXml/_rels/itemN.xml.rels -->
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemPropsN.xml"/></Relationships>

<!-- owned records in [Content_Types].xml -->
<Override PartName="/customXml/itemN.xml" ContentType="application/xml"/>
<Override PartName="/customXml/itemPropsN.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>

<!-- complete /customXml/itemPropsN.xml -->
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="{DETERMINISTIC-UPPERCASE-BRACED-GUID}"><ds:schemaRefs><ds:schemaRef ds:uri="https://docwen.dev/schema/document-target-map/v1"/></ds:schemaRefs></ds:datastoreItem>
```

The two new Overrides are inserted in `PartName` lexical order without reordering unrelated entries. Each of the
three complete new XML parts—`itemN.xml`, `itemPropsN.xml`, and `_rels/itemN.xml.rels`—has the same exact byte framing:
UTF-8 without BOM; the exact declaration `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` as the first
line; one LF; its complete root element on one line with no comments or indentation; one final LF; then immediate
EOF with no additional byte. A conflicting part, relationship, property part, or override fails before mutation.
The deterministic UUID is `UUIDv5(NAMESPACE_URL, UTF-8(map_namespace + "\0" +
sha256(itemN.xml-bytes).lowercase_hex))`, where the digest is the complete 64-character lowercase hexadecimal digest.
It is serialized as uppercase hexadecimal in braced RFC 4122 `8-4-4-4-12` form and must not collide with another
`ds:itemID` in the package.

These byte framing and attribute-order rules define **DocWen's deterministic writer**, for every owned map in this
specification. The reader accepts equivalent XML serialization after an Office save: XML declaration spelling,
standalone value, BOM, line endings, insignificant element whitespace, namespace prefixes, attribute order, and
empty-element spelling are not semantic identity. It parses the closed map, reconstructs the writer's canonical
bytes, and recomputes the UUID from those canonical bytes. Expanded element/attribute names, exact attribute
values, child/record order, scalar spelling, hashes, and one-to-one ownership still must match. DTDs, comments,
processing instructions, unknown content and non-whitespace text remain invalid. No document body is restored
from these maps.

The reader also accepts the OPC-equivalent `Default Extension="xml" ContentType="application/xml"` when Word
removes a redundant item override. An explicit override takes precedence; missing, duplicate or wrong effective
content types fail. Properties still require their specific content-type override. Part renumbering is valid when
the complete item/properties/relationship topology and deterministic map UUID remain consistent.

Office may add one signed 32-bit `w:sdtPr/w:id` to an owned content control. This host-local UI identifier is
accepted alongside the exact authenticated `w:tag`; it creates no semantic identity. An ordinary unlocked `REF`
field may have its dirty flag cleared after update, and its cache run may carry valid Word revision IDs and
`w:rPr/w:noProof`. These save annotations are ignored only after the field instruction, bookmark, exact cached
number, authored Alias, carrier count and order have all been verified. They never authorize altered visible text
or a different reference target. Locked citation fields retain their separate lock/dirty rules.

One `w:sdtPr/w:rPr` may contain the recognized, unique, leaf run-formatting defaults validated by
`docx_host_metadata`. These defaults describe replacement text and do not change existing `sdtContent` or prove
ownership. Their attribute types follow the ECMA-376 Part 4 (2016) Transitional XSD, not additional Office SDK
application limits: `color/@val` is required; tint/shade values are one byte (two hex digits); unsigned measures
use `unsignedLong` or the permitted unit syntax; font/language strings have no SDK-only length cap. Decimal
formatting IDs use XML Schema integer, while the separate host control `sdtPr/id` retains the signed 32-bit
identity contract above. Text scale accepts the schema's 0–600 integer and percentage forms. Unsupported
properties, unknown attributes, nested content, duplicate properties and invalid values still fail ownership
validation. This is a closed metadata profile, not a general DOCX schema validator or an Office rendering promise.
Owned block and inline SDTs also accept one `w:sdtEndPr` between `w:sdtPr` and `w:sdtContent`, as added by native
Word save. It has no attributes, text or tail, and may contain only `w:rPr` sets validated by the same closed
run-default profile above. Each set independently rejects duplicate properties, invalid values, nested revisions,
fields and visible payload. A duplicate or misplaced end-properties container still fails. Boundary formatting is
neither applied to nor counted as control content; the authenticated tag, field/bookmark topology and complete
content remain required.
The source schemas are `wml.xsd` and `shared-commonSimpleTypes.xsd` in the
[official ECMA-376 Part 4 archive](https://ecma-international.org/publications-and-standards/standards/ecma-376/).
Lexical validation follows each member type: unsigned decimal measures contain digits without a sign; integer,
boolean and hexBinary members collapse surrounding XML whitespace, while string members such as unit measures,
percentage forms, `auto`, `on` and `off` retain it. A union does not trim its string members as if they were numeric.

Native note target proofs use the same rendered wrapper vocabulary as paragraph import. A target may contain
an inline SDT, hyperlink, tracked insertion/move destination, smart tag, custom XML or simple field, but its only
body payload remains one visible native note marker. Wrapper structure is checked separately from metadata.
Run properties (including nested format revisions), SDT properties/end properties, and smart-tag/custom-XML
properties are validated with the offline Transitional schema subset shipped by the document plugin. An arbitrary
descendant of `rPr` is not automatically trusted. Simple and complex NOTEREF cache runs use the same metadata
validation. This does not authorize extra visible text, deleted/hidden markers, malformed SDT bodies or a second
native reference. Unknown metadata outside the shipped namespace/types cannot establish a trusted target.
Schema validation is supplemented by two explicit portable metadata rules: each individual `rPr` contains
at most one occurrence of a property, including previous properties inside `rPrChange`; separate `rPr`
sets in `sdtEndPr` remain valid. Unsigned numeric attributes reject signs independently of libxml2's version:
this applies to `sz`, `szCs`, `kern`, `fitText`, `tabIndex` values and border size/spacing. Core and document
import retain the XML Schema 1.0 no-sign lexical contract even where a validator accepts `+2` or `-0`.
The metadata profile therefore means the pinned schema plus these rules, not every value accepted by any
particular libxml2 build. `rFonts/@hint` accepts only the pinned Transitional values `default` and `eastAsia`.

`/customXml/itemN.xml` is UTF-8 without a BOM, begins with the exact XML declaration
`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`, has no comments or insignificant indentation, and uses
this closed element order and attribute order (XML escaping applies to attribute values):

```xml
<documentSemanticMap xmlns="https://docwen.dev/schema/document-target-map/v1" version="1"><targets><target kind="figure" source_id="example" bookmark_name="DW_T_00000000000000000000000000000000000" sha256="0000000000000000000000000000000000000000000000000000000000000000"/></targets><anchors><anchor block_kind="image" source_id="image-example" tag="docwen-anchor-v1:00000000000000000000000000000000" sha256="0000000000000000000000000000000000000000000000000000000000000000"/></anchors></documentSemanticMap>
```

Both `targets` and `anchors` are always present; an empty container is serialized exactly as
`<targets></targets>` or `<anchors></anchors>`, never as a self-closing element. Target entries sort by
`(kind, source_id)` Unicode code-point order; anchor entries sort by
`(block_kind, source_id)` Unicode code-point order. Legal target kinds are exactly `heading`, `figure`, `table`,
`equation`, and `code_block`. `block_kind` is the closed DOCX anchor projection of the parser block kind, not a path
or consumer type.
No part contains a Workspace path, external node/record ID, private source text, or a second ordinary-anchor locator.
Ordinary-anchor `block_kind` values are exactly `paragraph`, `image`, `table`, `equation`, `code_block`, `list`, `list_item`, `block_quote`, and
`callout`. Every ordinary anchor on a CommonMark fenced block uses `code_block`, including Mermaid, query, view, and
any other info-string specialization; `fenced_block` is never serialized in this DOCX map. Readers reject unknown
elements/attributes, order violations, duplicate relationships, wrong content
types, mapping entries without the corresponding bookmark and semantic outer SDT or ordinary-anchor SDT, and
bookmarks/owned SDTs without a mapping entry. The semantic outer tag is recomputed from the target entry's complete
`sha256`; it is not a second map attribute. DOCX-to-Markdown recreates the
Heading/declaration-line ID for a semantic target and a valid Obsidian placement for an ordinary anchor of that block kind. A
normal Markdown-to-Markdown lossless save, by contrast, preserves the authored anchor placement and whitespace. Word, WPS Writer,
and LibreOffice Writer must each preserve the bookmark or SDT, complete part trio, relationship, and content-type
facts through save/readback before that host is accepted as reversible.

## Semantic-oracle identity / 语义 oracle 身份

The sole candidate-eligible DocWen source-oracle identity for this grammar is `docwen.markdown_semantics.v3`.
Its projection schema ID is `urn:docwen:schema:markdown-semantics:v3`; its diagnostic schema identity is
`docwen.markdown_diagnostics.v3` with schema ID `urn:docwen:schema:markdown-diagnostics:v3`. The immutable
manifest is `contracts/oracles/docwen.markdown_semantics.v3/manifest.json`, with projection and diagnostic
schemas below that oracle's `schemas/` directory. These DocWen identities are independent of every consumer's IR
version and do not alias or synchronize another project's major number.

`{#id}`, `Listing:`/`listing`/`lst-`, `List:`/`list-`, and resolver-aware WikiLink citations are not canonical v3
input. A bare `@fig-legacy` is a v3 Citation whose key is `fig-legacy`; ID-like spelling never changes that lexical
ownership. DocWen exposes no migration mode or alternate legacy grammar.

This semantic series retains the Machine Protocol v2 identity and requires Artifact Bundle v3. Its optional source-backed
diagnostic evidence and physical-route options are governed by the current schema and conformance set. A release
candidate must be rebuilt whenever the parser, writer, IR projection,
style registry, bookmark mapping, corpus, or schema changes.

## Image export / 图片导出

Layout, presentation and markup routes use the shared Markdown image-export contract only where their capabilities
declare it. DOCX-to-Markdown supports image modes `file`, `base64`, `embed`, and `omit` plus OCR placement
`image_md`/`main_md`. Physical PDF/OFD/XPS supports only `image_mode=file`, and TIFF has no `image_mode`; those
physical routes expose no OCR-placement option because their page fragments and resources use the Bundle matrix.
The public booleans are `recognize_text` and `preserve_resources`; old public boolean names are rejected. A route
advertises only values it consumes.

The visible Export settings own the global file-to-Markdown image and OCR-placement defaults (`file` and `main_md`).
A request-level CLI/GUI option overrides them; category TOML sections do not provide alternate defaults. The `kind`
argument to `get_markdown_export_modes` identifies the route and does not change precedence.

Layout、presentation 与 markup 路由在 manifest 声明后使用共享的 Markdown 图片导出契约。图片模式为 `file`、`base64`、`embed`、`omit`，OCR 放置模式为 `image_md` 或 `main_md`；每条路由只公开 converter 实际消费的值。

固定版式与多帧 TIFF 的正式交接语义见
[Physical-page OCR and artifact relations](physical-page-ocr.md)。物理页数不得由提取图片数或旧
`image_md` sidecar 数量推断。

可见的“导出”设置页唯一拥有文件→Markdown 的全局图片与 OCR 放置默认（`file`、`main_md`），请求级 CLI/GUI 选项优先覆盖。各类别 TOML 不接受同名默认键；`get_markdown_export_modes` 的 `kind` 只标识 route，不参与优先级选择。

## Regression entrypoints / 回归入口

- `tests/golden/test_md_to_docx_old_baseline.py`
- `packages/plugins/markdown/tests/test_md_to_docx_*.py`
- `packages/plugins/markdown/tests/test_md_to_docx_formatting.py`
- `packages/plugins/markdown/tests/test_md_to_spreadsheet_*.py`
- `packages/core/tests/test_links_markdown_orchestrator.py`

## Authored Markdown template body placement / Markdown 模板正文插入

Authored Markdown inserts body content only at a single, standalone main-document body placeholder (including the supported localized aliases and markers split across text runs). A custom template with no body marker is metadata-only: YAML fields and explicit bibliography placement remain available, but body links/resources, notes, numbering, semantic body sessions and rendering are not materialized. Existing template notes are preserved; their unrelated defects do not trigger a note-compliance audit. An empty body leaves no visible marker.

Inline markers, table-cell/textbox/header/footer markers and duplicate body markers fail with `MD2DOCX-TEMPLATE-BODY-PLACEMENT`, rather than being mistaken for a metadata-only template. The same rejection applies when XML scanning finds a marker hidden in an unsupported inline content control or split within its alias by a structural break: every accepted marker must also be recognizable by the body-placement finder. Invalid source semantic syntax remains invalid even when the body is omitted. Source and template bytes are never rewritten.

The separately validated resolved-v4 port retains its explicit full-document rendering contract, including its existing append behavior without a body marker; this authored-Markdown rule does not redirect or weaken that port.

Body insertion preserves the anchor's section boundary and range markers; generated breaks inherit the current
section's complete page and header/footer settings. Field-owned and data-bound-control placeholders are rejected
before filling. These rules and their formatting precedence are defined by
[Templates and styles](templates-and-styles.md#body-placement-and-sections--正文插入与分节).

普通 Markdown 只在唯一、独占主文档段落的正文标记处插入正文；没有正文标记的自定义模板仅填充元数据
及显式参考文献，不渲染正文。空正文清除可见标记并保留原分节和范围标记。行内、表格、文本框、页眉页脚
或重复正文标记返回 `MD2DOCX-TEMPLATE-BODY-PLACEMENT`。新增分节继承当前位置的完整页面及页眉页脚设置。
域及绑定数据内容控件内的占位符在填充前拒绝，详细所有权和格式优先级遵守“模板与样式”规范。
resolved-v4 保持其独立的全文渲染及缺少正文标记时追加规则，不受元数据模式规则改写。

## Generated YAML strings

DOCX title, subtitle and alias values, and invoice metadata values, are string fields. After each writer's existing title and whitespace normalization, the shared Core scalar encoder preserves their text and string type when YAML is read again. This includes leading-zero identifiers, long numbers, dates, booleans written as text, quotes and backslashes. Numeric-looking and date-looking text remains string data.

The writers retain their existing empty-field policies: DOCX metadata uses an empty YAML scalar for a missing title/subtitle; invoice metadata omits empty values unless `include_empty` requests an empty string. Core's explicitly boolean extra fields remain booleans. Parsing user-authored YAML and its typed values is unchanged.

DOCX 的标题、副标题、别名以及发票元数据均按字符串字段输出。保留各写入器既有的标题与空白规范化规则，再由 Core 的统一标量编码器保留文字及字符串类型；前导零编号、长数字、日期或布尔外观的文字、引号和反斜杠不会因再次读取 YAML 而改变含义。缺省字段和用户自写 YAML 的类型处理规则保持不变。

## YAML field links

Authored Markdown-to-DOCX applies ordinary Wiki and Markdown link policies independently to string leaves used by template fields, before field-specific list/punctuation formatting. `keep` retains literal syntax, `extract_text` inserts display text, `extract_address` inserts the source target, `remove` removes the whole link, and `hyperlink` produces a real DOCX relationship or a proven ordinary heading anchor. When a hyperlink cannot be produced, the syntax-specific fallback applies. Numbers, booleans, dates, keys and container structure are preserved; embedded resources are not expanded from YAML.

Only links explicitly selected by the policy are materialized. Existing template text is not reparsed as Markdown. Split text runs, run breaks and special attachment fields retain their surrounding structure and formatting. An inserted hyperlink inside an existing hyperlink is rejected rather than nesting invalid OOXML. Declared-input requests retain their no-local-lookup boundary; unused fields do not trigger resolution. DOCX metadata receives display text, never internal projection markers. Spreadsheet YAML uses the same ordinary-link modes and independent fallbacks. XLSX materializes a native link only when the final cell contains exactly one complete supported link; mixed/multiple content and CSV use the selected fallback.


## Native resource and table text export / 原生资源与表格文本导出

Native resource extraction uses one request-owned collision-free name inventory. Generated image `wiki_link` output keeps target left and occurrence alias right, including explicit empty alt; Wiki delimiters are encoded. Existing `wiki_embed` spelling and embed semantics are unchanged. Image producers distinguish a raw resource path (literal percent signs are encoded once) from an already formed reference (existing percent escapes, query and fragment remain intact apart from Wiki syntax delimiters). The same serializer preserves each structured-clipboard occurrence alias, including the empty string. Native PPTX chart/table cells use one final literal-encoding boundary for pipes, backslashes, line breaks and inline syntax. Embedded workbooks retain their bytes.

原生资源提取使用本请求的不冲突命名库存。生成图片的 `wiki_link` 输出中，目标在左、occurrence alias 在右，显式空 alt 保持为空，Wiki 分隔符编码；已有 `wiki_embed` 写法与嵌入语义保持不变。图片生产者明确区分原始资源路径（字面百分号只编码一次）与既成引用（除 Wiki 语法分隔符外，保留已有百分号转义、query 与 fragment）；结构化剪贴板使用同一序列化入口，逐 occurrence 保留 alias，包括空字符串。原生 PPTX 图表和表格在最终单元格边界统一编码 pipe、反斜线、换行与行内语法；内嵌 workbook 保留原字节。


## Native DOCX content and numbering / 原生 DOCX 内容与编号

Native DrawingML and VML textboxes retain their real paragraph occurrences in document order, including equal text at the same anchor or in different boxes. `mc:AlternateContent` contributes one supported Choice representation, or its Fallback when no supported Choice yields textbox text; equal paragraph text is not a deduplication key.

原生 DrawingML 与 VML 文本框按实际 XML 顺序保留每次段落出现；同一锚点、同框或不同框中的相同文字均不是去重理由。`mc:AlternateContent` 只贡献一个受支持的 Choice 表示；没有受支持的 Choice 文本时再使用 Fallback。

Native list and Heading prefixes use the effective level of the bound concrete `numId`, including level/start overrides and explicit paragraph-style `numPr`. Each concrete instance owns its counters, shared by its direct and style-bound paragraphs. A style association without a unique concrete binding is not permission to guess the first abstract-numbering instance. An explicit empty `lvlText` emits no number; an absent template may use the format's default number. A placeholder above the current level contributes no counter text, while literal punctuation and the level suffix remain. Supported parent placeholders use the same concrete instance's effective format and start. A proven ordinary-list marker owning a Heading precedes its Markdown hashes; it does not enter the Heading text, and that list counter advances once.

原生列表与标题前缀读取所绑定 concrete `numId` 的有效层级，包括层级/start override 与段落样式的显式 `numPr`。每个 concrete 实例单独计数，同实例的直接绑定与样式绑定段落共享该计数；无法唯一确定实例的样式关联不得任取 abstract 的首实例。显式空 `lvlText` 不生成数字，缺失模板才可使用格式的缺省数字。高于当前层级的 placeholder 不贡献计数文字，模板字面标点与层级 suffix 保留；合法祖先 placeholder 从同一 concrete 实例读取有效格式及起始值。已证明的普通列表拥有 Heading 时，列表标记位于 Markdown 标题井号之前，不进入标题正文，同一项的列表计数只推进一次。

The supported visible projection suppresses directly enabled `w:vanish` runs in body paragraphs and notes. An empty visible result stays empty; it must not revive raw hidden text. `w:vanish w:val="false"`/`"0"` remain visible. This does not promise all style-inherited visibility or revision semantics. Native code-style paragraph groups keep their literal body (with line-ending normalization) and choose one safe fence using the complete body, following the documented fence serialization policy; a following normal paragraph or page/section separator remains outside the code block.

受支持的可见投影在正文段落和脚尾注中排除直接启用 `w:vanish` 的 run。可见结果为空即保持为空，不得回退原始隐藏文字；`w:vanish w:val="false"`/`"0"` 仍可见。此约定不扩张为全部样式继承可见性或修订语义。原生代码样式连续段落保留字面正文（换行统一），按照完整正文与既有围栏序列化规则选择一个安全围栏；其后普通段落及页/节分隔仍位于代码块之外。


## Text and math source ownership / 文本与公式的源所有权

Dollar-math boundaries are shared by the Markdown parser and source protection. `$...$` is inline math;
`$$...$$` is display math in paragraphs, lists and table cells. Display delimiters may share the first/last
content line or occupy their own lines. A complete formula owns its body before heading numbering, so a matrix's
standalone `=` is never a Setext heading and its `\\` row separators stay literal. Code spans, code blocks,
escaped dollars and amounts such as `$5 and $10` remain ordinary content.

Markdown 解析和源保护共用美元符号数学边界。`$...$` 为行内公式，`$$...$$` 为块公式，正文、列表和
表格单元格采用相同身份。块公式围栏可以与首尾内容同行，也可以独占一行。完整公式先于标题编号拥有
内部原文，矩阵的独立 `=` 不得成为 Setext 标题，`\\` 行分隔符不得被普通 Markdown 转义处理。
代码、转义美元符和 `$5 and $10` 这样的金额保持字面内容。

DOCX writes inline math as `m:oMath` and display math as `m:oMathPara`. Reading uses that explicit structure,
including formula-only paragraphs, instead of guessing from the absence of ordinary text. Multiline display
output uses separate fence lines; a table cell uses one physical line while preserving TeX row separators.
List display equations are left aligned with their real list content and marker. Ordinary body display math
uses the formula paragraph style (centered by default); alignment never changes formula identity.
Visible braces, dollar signs and underscores are escaped on math export, so `\{x\}`, `\$5` and `a\_b`
cannot become an invisible group, a Markdown delimiter or a subscript on re-import.
The final fragment join checks the same dollar grammar and adds visible whitespace where adjacent native
formulas or ordinary digits would otherwise merge their delimiters; formatting and code boundaries remain literal.

DOCX 分别用 `m:oMath` 与 `m:oMathPara` 表示行内和块公式。回读直接依据这一结构，纯公式段落也不再按
“没有普通文字”猜为块公式。多行块公式输出独立围栏；表格单元格保持单行 Markdown，同时保留 TeX 行分隔符。
列表中的块公式与真实列表内容、编号左对齐；正文块公式采用公式段落样式，默认居中。对齐不会改变公式身份。
公式回读转义可见花括号、美元符号和下划线，`\{x\}`、`\$5`、`a\_b` 不得在再次导入时变为不可见分组、
Markdown 分隔符或下标。
最终片段拼接使用同一美元符号语法，原生相邻公式或后接普通数字会粘连分隔符时添加必要的可见空白；
格式和代码以最终序列化后的真实边界判断。

Square roots explicitly hide their empty root degree; indexed roots retain the complete degree and radicand.
Ordinary named functions retain token order and side scripts (for example `\sin^2 x` and `\log_2 x`); the
writer does not infer a function argument from adjacent presentation tokens. Thus `\sin x \cos y` remains
a product and `\sin(x)y` does not become `\sin((x)y)`. A limit uses an explicit native function with its
limit scripts only when a fraction or group establishes its operand; ambiguous ungrouped operands/factors
preserve source with a diagnostic. N-ary operands keep a following product, including named-function
factors, together up to a sum or relation. Use explicit TeX grouping for a whole sum as the operand.

平方根明确隐藏空根指数；有根指数的根式完整保留根指数和被开方项。普通命名函数保留原记号顺序和侧标，
如 `\sin^2 x` 和 `\log_2 x`；不根据相邻展示记号猜测函数参数。因此 `\sin x \cos y` 保持乘积，
`\sin(x)y` 不会变为 `\sin((x)y)`。极限仅在分式或分组明确参数范围时采用原生函数及上下限结构；未分组的
参数、后续因子范围有歧义时保留原文并诊断。求和、积分等 n 元运算的连续乘积保持完整，包含命名函数因子，
至加减或关系符结束；对整个和式运算应使用显式 TeX 分组。

MathML `mtext` retains literal text and whitespace, including units and conditions. DOCX output marks these as normal-text math runs and preserves their spacing. Native formula import keeps TeX control words lexically separate from following ASCII identifiers in ordinary groups, scripts and matrix cells. An unsupported MathML leaf on Markdown-to-DOCX export preserves the original LaTeX as visible text with `MD2DOCX-FORMULA-TEXT-FALLBACK`; a nonempty partial formula is not success. This defines a supported subset, not every LaTeX command.

MathML `mtext` 保留字面文本及空白，包括单位与条件；DOCX 写出普通文本数学 run 并保留空格。原生公式导入在普通分组、上下标与矩阵单元格中保留 TeX 控制词和后续 ASCII 标识符的词法边界。Markdown→DOCX 导出遇到无法表示的 MathML 叶节点时，保留原 LaTeX 为可见文本并发出 `MD2DOCX-FORMULA-TEXT-FALLBACK`，不得以非空的残缺公式报告成功；此能力不覆盖全部 LaTeX 命令。

Unknown mathematical containers are also refused as a whole, including unmodeled accents/enclosures. Export
fallback keeps the original dollar delimiters and LaTeX, and identifies the XML paragraph/cell occurrence in
the diagnostic. Import fallback retains the complete original OMML as a JSON string in a Markdown code span
and reports `DOCX2MD-FORMULA-SOURCE-FALLBACK` with its package/XML location. The pinned TeX parser erases ASCII
upright-identifier information from `\mathrm`/`\rm`; those commands therefore use explicit source fallback.
This supported subset does not flatten an unknown operation or claim a partial expression as successful math.

未知数学容器同样整式拒绝，包括尚未建模的重音、外框。导出失败保留原美元分隔符和 LaTeX，并报告所在
XML 段落／单元格。导入失败把完整原 OMML 作为 JSON 字符串保存在 Markdown 代码片段中，发出带包内 XML
位置的 `DOCX2MD-FORMULA-SOURCE-FALLBACK`。锁定的 TeX 解析器会丢失 `\mathrm`／`\rm` 的 ASCII 正体信息，
这两类命令也明确采用原文回退。受支持子集不得把未知运算摊平后将残缺表达式当作成功公式。

Gongwen extraction owns text and math occurrences in XML order. Text before, between and after inline formulas survives regardless of paragraph length; an outer `oMathPara` owns its nested math once. Combined copy/document-number recognition and extraction share one full-line parse, before request heading cleanup can claim a leading copy ID. Consume the paragraph only after both fields represent its source completely; conflicting or uncertain combined fields and formula-bearing metadata remain visible with a precise source-preservation diagnostic. Existing missing-field warnings still apply. Copy IDs retain leading zeros as strings. These rules do not add rich formula extraction to Gongwen's existing plain-text table projection.

公文提取按 XML 顺序拥有文本与公式 occurrence。行内公式前、中、后的正文不因段落字数消失；外层 `oMathPara` 只消费一次嵌套公式。合并份号／文号的识别与提取共用完整行解析，并先于请求中的标题编号清理确定原文归属，避免把前导份号当作标题前缀剥离；两个字段完整表示原文后才消费段落。字段冲突、不完整或含公式的元数据保留正文，并给出精确的源保留诊断；既有缺字段提示继续生效，份号的前导零保持字符串。此约定不把现有公文表格的纯文本投影扩张为富公式提取。

Authenticated quote references project only their proven XML ranges into the shared run renderer. Actual `w:br`/`w:cr` inside an anchored paragraph use `<br>` with reference output enabled or disabled; literal text and code remain literal, and the shared renderer's default newline behavior is unchanged. Closing paragraph and container IDs precede trailing native page/section separators, so the recovered source remains a valid semantic input. This does not create heading IDs, ordinary-anchor Word bookmarks or table citation support.

已认证 quote 引用只按证明过的 XML 范围交给共享 run renderer。带锚点段落中的真实 `w:br`／`w:cr` 在引用输出开关两态均使用 `<br>`；字面文本与代码不改写，共享 renderer 默认换行不变。收束的段落及容器 ID 位于尾部原生页／节分隔符之前，恢复源仍可合法进入语义计划；不补造标题 ID、不新增普通锚点 Word bookmark 或表内 citation。


## Shared visible text and container boundaries / 共享可见文字与容器边界

Supported semantic references preserve their authenticated reference spelling while surrounding paragraph text follows the same visible-run projection as ordinary prose. A directly hidden suffix must not return through reference recovery, including page-separated paragraphs and the existing legacy reference reader. Visibility-disabled (`<w:vanish w:val="0"/>`) runs remain visible.

受支持的语义引用保留已认证的引用写法；引用周围的段落文字仍遵循普通正文使用的可见 run 投影。直接隐藏的后缀不得因恢复引用而重现，分页段落和已有旧版引用读取也遵守此规则。`<w:vanish w:val="0"/>` 的 run 仍可见。

Native code-style paragraph groups treat visible characters as literal code: checkbox glyphs and hyperlink labels do not acquire Markdown checkbox/link decorations. Direct hidden-run filtering and native break handling still apply. Ordinary body paragraphs retain their existing checkbox projection. Fence selection uses the complete resulting literal body.

原生代码样式段落组把可见字符视作字面代码：复选框字符和超链接的可见标签不新增 Markdown 复选框或链接装饰。直接隐藏 run 的过滤及原生换行处理仍生效；普通正文继续使用已有的复选框投影。安全围栏根据最终完整字面正文选择。

Trailing native page/section separators follow closing source IDs at the depth of the containers that remain open. Closing an inner quote must not split an authenticated outer quote into separate Markdown blocks or narrow its recovered source range. When every enclosing container closes, the separator is emitted at the document root. An inline paragraph ID is not another list/quote layer.

原生段落尾的分页/分节分隔跟随已收口的源码 ID，并处于仍未结束的容器深度。内层引用结束时，不得把已认证的外层引用拆成多个 Markdown 块或缩窄它恢复后的源码范围。全部外层容器结束后，分隔位于文档顶层。行内段落 ID 不是额外的列表或引用结构层。


### Native reference and resource boundaries / 原生引用与资源边界

Complex REF substitution owns the actual begin/end XML nodes, including when boundary markers share a run with visible text or real `w:br`/`w:cr` nodes. Content outside that field retains its order, formatting/link context and existing page/section projection. Authenticated reference proof requirements are unchanged. Literal/code content is not rewritten as a semantic reference.

复杂 REF 替换只拥有实际 begin/end XML 节点，即使边界标记与可见文字或真实 `w:br`／`w:cr` 共 run，也保留字段外内容、顺序、格式／链接上下文及既有页／节投影。已认证引用 proof 要求不变，字面／代码内容不改成语义引用。

Generated Markdown links encode raw resource filenames at the path-to-reference boundary. Literal percent signs, spaces and hash characters remain distinct filename identities; an already formed reference keeps its encoding, query and fragment. Wiki target/alias ordering and explicit empty descriptions retain their existing contract. A resource's existence or the total artifact count does not prove occurrence-to-resource identity.

生成 Markdown 链接在“原始资源路径→引用”边界编码；字面百分号、空格与井号保持不同文件身份，已成形引用保留原编码、query 和 fragment。Wiki target／alias 顺序与显式空描述沿用既有合同。资源存在或总数量本身不足以证明 occurrence 对应正确资源。
