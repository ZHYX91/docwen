# Changelog / 更新日志

- 本文档只记录版本演进和对外可见变更，不作为当前功能边界、架构约束或规范条款的事实源。
- 长期有效的项目说明以 README 体系为准，设计与维护边界以 `docs/architecture.md` 为准，强约束规则以 `docs/specs/` 为准。

## Unreleased / 未发布

## 1.0.0

- Machine 2.1 lets integrations analyze Markdown attachments before conversion and bind them to the exact text used for export.
- Machine 2.1 允许插件在转换前分析 Markdown 附件，并将附件与本次导出的原文绑定。
- The Chinese interface and guides now use DocWen · 博文简记 (Simplified Chinese) and DocWen · 博文簡記 (Traditional Chinese). The `docwen` command and executable names stay the same.
- DocWen 的正式中文名为“博文简记”（繁体为“博文簡記”）。中文界面和文档已采用新名称，`docwen` 命令及可执行文件名保持不变。
- Keep inline images in the surrounding text and preserve image hyperlinks when converting between Word and Markdown. The Machine interface can round-trip inline Base64 images.
- Word 与 Markdown 往返转换时，行内图片留在原文位置，带超链接的图片保留链接。Machine 接口支持内嵌 Base64 图片往返转换。
- Apply the specified image dimensions in block quotes even when the image markup spans multiple lines.
- 识别引用块中跨行书写的图片尺寸，并按指定尺寸插入图片。
- Use explicit heading IDs to link to the intended heading in Word when multiple headings share a title.
- 多个标题同名时，可用显式标题 ID 在 Word 中跳转到指定标题。
- Preserve the association between figures, tables and their anchors when exporting image OCR to Markdown.
- 导出含图片 OCR 的 Markdown 时，保留图表与各自锚点的关联。
- Keep OCR text for ordinary and hyperlinked images inside the original list item when exporting Word to Markdown, preserving numbering and nested items.
- Word 导出 Markdown 时，普通图片和带超链接图片的 OCR 文本留在原列表项内，保留列表编号和嵌套层级。
- Keep batch file status text fully visible when cards wrap in narrow layouts.
- 批量文件卡片在窄布局中换行时，完整显示状态文字。

- When a conversion stops after saving some files, the CLI lists the files already delivered. Batch reports distinguish skipped work after an error from cancellation or timeout.
- 转换中途停止时，命令行会列出已保存的文件。批量报告可区分前项失败、用户取消和超时导致的未启动任务。
- Upgrade existing user profiles with their OCR, list separator and optimizer preferences. For versions 0.7 and 0.8, keep the original installation and transfer your changes manually because those versions stored edits and bundled defaults together. Back up the profile and templates before upgrading.
- 升级已有用户配置时保留 OCR、列表分隔符及优化器偏好。升级前请备份配置和模板。0.7 和 0.8 将自定义选项与安装默认值混存，请保留原安装目录，对照原版本逐项转移个人设置。
- PDF partitioning delivers a pair of files containing the selected pages and the remaining pages. An incomplete pair is reported as a failure.
- 按指定页拆分 PDF 时，分别输出所选页和其余页。缺少任一份都会报告失败。

## 0.24.2

- Read long vertically merged Word tables without recursive lookup during conversion, proofreading, and official-document extraction.
- 文档转换、校对及公文提取可读取跨多行纵向合并的 Word 表格，避免递归查找失败。
- Preserve ordinary titles during numbering cleanup, including Japanese text, year-led titles, and recognizable dates or version labels. Use enabled numbering schemes for text labels, with common handwritten numbering available as an opt-in.
- 清理编号时保留普通标题，包括日文、年份开头的标题及可辨识的日期和版本标签。按启用的编号方案识别文本序号，常见手写编号可另行开启。
- Back up retired custom cleanup rules and report where to recover the original configuration.
- 备份已停用的自定义清理规则，并提示如何查找原配置。
- Respond to cancellation while loading Excel worksheets or templates for spreadsheet export. Cancelled conversions leave source files unchanged and publish no output.
- 表格导出在读取 Excel 工作表或模板时响应取消。取消后保留原文件，不发布转换结果。
- Reject incomplete protective copies before submitting documents and page-layout files to downstream converters. Compute the source checksum while copying.
- 文档和版式文件转换前拒绝不完整的保护副本，并在复制过程中计算源文件摘要。
- Lead with the first Markdown-to-Word conversion in all twelve guides and keep documentation and license links usable in the distributed packages.
- 十二种语言的使用指南均从首次 Markdown 转 Word 开始。发行包中的文档和许可链接已修复。

## 0.24.1

- Upgrade PyMuPDF Layout and ship the matching source and third-party license notices with the packages.
- 更新 PyMuPDF Layout，并随包提供对应源码入口和第三方许可证说明。
- Recover reading order on affected plain-text PDF pages. Preserve internal destinations during PDF merge and split, and reject unsafe cross-page form splits.
- 修复受影响的纯文字 PDF 页读序，保留 PDF 合并和拆分后的内部跳转，对无法安全拆分的跨页表单明确报错。
- Keep diagnostic output out of CLI JSON and Machine frames, improve DOCX cancellation, and fix a desktop shutdown race.
- 保持 CLI JSON 和 Machine 消息完整，改进 DOCX 校对取消，并修复桌面退出竞态。

## 0.24.0

- Expose standalone DOCX proofreading through Machine capability discovery. The result is a separate document that retains the original content and existing comments.
- Machine 能力发现支持独立 DOCX 校对，返回保留原文与已有批注的独立文档。
- Release finished Machine task data, verify the identity of inspected files, and preserve cancellation and temporary-file cleanup across converters.
- 完成后释放 Machine 任务数据，核对文件检查的输入身份，并修复取消提示和临时文件清理。
- Share duplicate OCR models in installed packages and improve spreadsheet, image, and document conversion.
- 安装包共享重复的 OCR 模型，并改进表格、图像和文档转换。

## 0.23.2

- Honor saved heading numbering settings for Word-to-Markdown conversions and resolve enabled custom numbering schemes across display and output languages.
- Word 转 Markdown 沿用已保存的标题编号设置，界面语言和输出语言不同时也能使用已启用的自定义方案。
- Preserve Word hyperlink fields and Excel hyperlink fragments in Markdown output.
- 导出 Markdown 时保留 Word 超链接域和 Excel 超链接的章节锚点。
- Keep opening horizontal rules, note properties, and Markdown body content distinct when converting notebooks to Word or spreadsheets.
- 笔记转 Word 或表格时，正确区分开头的分隔线、笔记属性和 Markdown 正文。

## 0.23.1

- Read structured invoice attachments and match visible fields by page and column. Keep scanned and text pages in source order, preserve discount and tax-exempt rows, and report missing or inconsistent data.
- 从发票附件读取结构化数据，按页和列匹配票面字段。混合 PDF 按原顺序合并扫描页和文字页，保留折扣及免税行，提示缺失或不一致的数据。
- Preserve OFD page order, referenced images and searchable Chinese text. Image export also handles spaces in PDF and OFD paths.
- 普通 OFD 导出按声明顺序保留页面、引用图片和可检索中文。PDF 和 OFD 路径中含空格时也能导出图片。
- Keep meeting introductions and numbered decisions in the body of official minutes, preserve meeting numbers, and report the scoring round and threshold used.
- 公文纪要保留完整文号、导语和议定事项，识别诊断显示实际评分轮次和阈值。
- Detect recipients in official Word documents from their position between the title and body.
- 按标题与正文之间的段落版式识别 Word 公文的主送机关。
- Preserve inline revisions in official Word text and export each attachment table once.
- 公文正文保留行内插入修订，附件表格只输出一次。
- Update the bundled Mistune parser to 3.3.4 to fix excessive processing time on crafted Markdown links and images.
- 随包 Mistune 升至 3.3.4，修复特制 Markdown 链接和图片导致解析耗时过长的问题。
- Keep Word note text and links, Excel time values during merges, and in-cell line breaks when exporting Markdown tables. Improve recognition of delimited and markup inputs.
- 保留 Word 注释中的文字与链接、Excel 合并时的时间值，以及 Markdown 表格导出到 Excel 时的单元格换行。改进分隔文本和标记文档的识别。
- Exclude unused Tk and Cython build components from frozen packages while retaining offline OCR models.
- 发布包排除未使用的 Tk 与 Cython 构建组件，保留离线 OCR 模型。

## 0.23.0

- Expose HTML and ENEX conversion capabilities to Machine clients with their real dependency status and attachment resources. Keep Markdown containing embedded HTML classified as Markdown while preserving detection of complete HTML documents.
- Machine 接口公开 HTML 与 ENEX 转换能力及其真实依赖状态和附件资源；含嵌入 HTML 的 Markdown 保持 Markdown 分类，完整 HTML 文档仍按 HTML 检测。
- Protect HTML blocks immediately following Markdown reference definitions from heading numbering and proofreading edits.
- 保护 Markdown 引用定义后紧接的 HTML 块，避免编号和校对误改字面内容。
- Support authenticated full, collapsed and shortcut reference images through declared-resource validation and DOCX rendering.
- 声明资源验证与 DOCX 渲染贯通完整式、折叠式及快捷式引用图片，并保留原文认证和资源边界。
- Proofread DOCX body tables and nested tables, count merged cells once, and include their real comments and paragraphs in the result statistics.
- DOCX 校对覆盖正文表格及嵌套表格，合并格只检一次，结果统计纳入其段落与真实批注。
- Keep POSIX filenames containing literal backslashes distinct throughout GUI selection, inspection and task source mapping; retain Windows path aliases.
- GUI 选择、检查及任务源映射保持 POSIX 字面反斜杠文件名独立，同时保留 Windows 路径别名。
- Start Windows Mermaid renderers inside their managed Job before a launcher can create child processes, preserving process-family cleanup on timeout and cancellation.
- Windows Mermaid 渲染器在启动器能够创建子进程前加入受管 Job，确保超时及取消时能够清理完整进程族。
- Complete missing GUI translations and check code-referenced translation keys. Declare Core's existing document-library dependencies and align CSV-template and clear-button documentation with supported behavior.
- 补齐 GUI 缺失翻译并检查代码引用键；声明 Core 现有文档库依赖，同步 CSV 模板和清空按钮文档。

- Update the bundled Soup Sieve dependency to 4.0.1, including upstream fixes for pathological selector processing and deeply nested document matching.
- 随包 Soup Sieve 升至 4.0.1，包含上游对异常选择器处理和深层文档匹配耗时的修复。

- Defer Markdown conversion engines during desktop startup, avoid reapplying the initial window font/theme, and load CLI composition factories only for the selected operation.
- 桌面启动时按需加载 Markdown 转换引擎，避免主窗口重复应用初始字体与主题；CLI 仅在对应操作需要时加载组合工厂。
- Add Windows `serve --stdio --managed --parent-pid PID`: the installed CLI owns worker lifetime and descendant cleanup without extracting an auxiliary executable.
- 新增 Windows `serve --stdio --managed --parent-pid PID`：由正式 CLI 管理工作进程及后代清理，无需释放辅助可执行文件。
- Initialize the optional numeric backend before Windows Machine starts reading its input pipe, preventing first spreadsheet or OCR conversions from hanging after lazy loading.
- Windows Machine 开始读取输入管道前初始化可用的数值计算依赖，避免延迟加载后首次表格或 OCR 转换卡住。
- Default Markdown and wiki hyperlink fallbacks to extracted text, and vertically center file-list folder buttons with their path labels.
- Markdown 与 Wiki 超链接默认回退为提取文本；文件列表中的文件夹按钮与路径文字垂直居中。
- Give repeated desktop/file launches one 30-second forwarding budget while the primary window starts or accepts the file, without shortening each response to one second.
- 重复双击程序或关联文件时，共用 30 秒预算等待主窗口就绪及接收文件，不再将每次响应限制为 1 秒。

- Reduce startup work by loading document, spreadsheet, presentation, image and layout converters when used, applying initial appearance once, and copying only requested configuration values. Template discovery runs in the background and reuses one validated state per scan.
- 文档、表格、演示、图片和版式转换实现改为使用时加载；初始外观一次应用，配置按需复制。模板目录后台扫描并在单次扫描内复用已验证状态。
- Accelerate sparse table alignment, avoid creating empty cells during comparisons, reject merges beyond Excel worksheet limits, and preserve PDF self-links without duplication when splitting pages.
- 优化稀疏表格对齐，比较时不创建空白单元格，拒绝超出 Excel 行列上限的合并结果；PDF 拆分不再重复插入同页链接。

- Preserve the selected output folder's inherited access permissions when publishing result directories, so outputs created by an elevated conversion remain accessible through the ordinary desktop.
- 发布结果目录时继承所选输出父目录的访问权限，提升权限的转换进程生成的结果仍可通过普通桌面访问。

- Preserve worksheet row heights and more template features when generating XLSX from Markdown or structured clipboard input. Clone worksheet, Table and local-name references together, and retain only the intended cells when changing a range hyperlink.
- Markdown 与结构化剪贴板生成 XLSX 时保留工作表行高及更多模板特征；克隆工作表时同步重定位 Table 和局部名称引用，区域超链接局部修改仅保留应有的链接单元格。
- Write long integer identifiers as actual text before XLSX serialization, preserving their exact digits instead of relying on a text display format.
- XLSX 序列化前将长整数编号写成真正的文本，保留完整数字，不再依赖文本显示格式保护精度。
- Share CSV worksheet selection and sparse traversal across conversion routes. Skip chart sheets, enforce cumulative export limits, and respond to cancellation within wide rows without publishing incomplete outputs.
- CSV 转换共用工作表筛选与稀疏遍历，跳过图表页、检查累计导出上限，并在宽行处理中响应取消，避免交付不完整结果。
- Preserve DOCX section settings, header/footer relationships and body boundaries while filling templates. Protect placeholders inside dynamic fields and bound controls, and resolve header, footer, style and numbering parts by their package relationships.
- DOCX 模板填充保留分节设置、页眉页脚关系和正文范围；保护动态域及绑定控件中的占位符，按包关系定位页眉、页脚、样式与编号部件。
- Keep generated styles and numbering identities separate from existing template content, write numbering nodes in schema order, and restrict saved-output validation to the content owned by the conversion.
- 生成的样式与编号使用独立于模板内容的身份，编号节点按格式规范排序，保存后校验限定在本次转换所属内容。
- Preserve body formatting on visible references and aliases, including REF result colors after Word updates fields and saves the document, while retaining strict field identity checks.
- 可见引用和别名继承正文格式，Word 更新域并保存后仍保留 REF 结果颜色，同时保持严格的域身份校验。
- Retain ordinary complex-field hyperlinks from WPS and continue automatic heading and template numbering across intervening body paragraphs when reading DOCX back to Markdown.
- DOCX 回转 Markdown 时保留 WPS 保存的普通复杂超链接域；标题和模板自动编号跨普通正文段落继续计数。
- Give generated captions independent Word numbering sequences so template captions do not change their numbers or references when fields are updated. Restore captions from verified current document content rather than treating template captions as generated content.
- 生成题注使用独立的 Word 编号序列，避免更新域时被模板题注改变序号和引用；回读依据已核验的当前文档内容恢复题注，不把模板题注当作生成内容。
- Track Office subprocess ownership through completion, timeout and cancellation, and require confirmed process cleanup before reporting success. Keep task cancellation tied to its original request even when an identifier is reused.
- Office 外部进程在完成、超时及取消期间保持明确归属，确认进程收尾后才报告成功；任务标识复用时，取消操作仍绑定原请求。
- Pass the selected QA workspace consistently to subprocesses, and clean up conversion-owned candidate files on failed validation.
- QA 工作区选择一致传递给子进程，校验失败时清理本次转换所属的候选文件。
- Declare all twelve shipped interface languages in the Microsoft Store package, correct remaining French and Portuguese interface text, and refresh localized conversion screenshots with consistent dimensions while preserving template names.
- 微软商店包声明全部十二种界面语言，修正法语和葡语界面文字，并更新同尺寸的本地化转换截图；模板名称保持原样。

## 0.22.0

- Ship twelve complete localized Word templates, including Arabic title/body placeholders, RTL paragraphs, lists and table order. Correct several style translations without adding aliases for former translations; keep stable style IDs and preserve existing custom formatting during missing-style completion.
- 内置十二种语言的完整 Word 模板，新增阿拉伯语标题／正文占位符及 RTL 段落、列表和表格顺序；修正部分样式译名，不增加旧译名别名，保留稳定样式 ID 及补全缺失样式时的用户格式保护。
- Improve heading spacing and prevent inherited document grids from doubling Korean and Russian line height in general templates.
- 改善通用模板的标题间距，避免继承的文档网格导致韩语、俄语行距翻倍。
- Include available Arabic-capable system fonts in the GUI's fallback registration when Qt cannot enumerate system fonts, avoiding missing-glyph boxes in offscreen rendering.
- Qt 无法枚举系统字体时，GUI 回退注册包含系统现有的阿拉伯语字体，避免离屏渲染显示缺字方框。
- Hide start and completion lifecycle events from activity details, keep actionable notices, and label warnings consistently in the interface language; each activity record now selects its own primary output instead of inheriting the previous selection.
- 活动详情不再显示开始、完成类生命周期事件，保留可操作提示，警告标签统一跟随界面语言；每条活动记录默认选中自己的主产物，不再沿用上一条的选择。
- Make the heading output mode the single authority: explain it in the info tooltip, remove the redundant text override checkbox, and migrate conflicting saved preferences once without changing the historical actual output.
- 标题输出方式成为唯一开关：说明移入信息提示，移除重复的文本覆盖选项；冲突的已存设置只迁移一次，历史实际输出保持不变。
- Keep inherited numbering indentation, from the numbering level or the heading style, when duplicate Word labels are suppressed in text mode, including merged small-heading and body paragraphs; anchor review comments to the generated number or the first visible heading character, and control comments with an independent setting; text-mode suppression leaves template numbering and styles unchanged.
- 文本模式抑制重复 Word 序号时，编号级或标题样式上的缩进都予保留（含小标题与正文合并段落）；审查批注锚定新序号（文本模式）或首个可见标题字符（原生模式），由独立开关控制；文本模式的抑制处理不改动模板编号与样式。
- Leave review comments for newly generated heading numbers off by default, including after resetting settings; preserve explicitly saved choices.
- 新增标题序号默认不加核对批注，恢复默认后也保持关闭；已明确保存的选择继续保留。
- Add the default-off `document.export_numbering_markers` setting (request option `export_numbering_markers`) to wrap newly generated DOCX-to-Markdown heading numbers in paired U+2060 markers that Number Suite can recognize, while protecting incomplete markers and avoiding duplicate numbering for headings that already carry a complete paired marker.
- 新增默认关闭的 `document.export_numbering_markers` 设置（请求选项 `export_numbering_markers`），为 DOCX 转 Markdown 新生成的标题序号加上成对的 U+2060 标记供 Number Suite 识别；不完整标记保持保护；已有完整成对标记的标题编号不重复添加。

- Choose separate keep, text, address, remove and hyperlink modes for Markdown and wiki links. Use independent fallbacks, and keep native Word heading links and eligible Excel hyperlinks.
- Markdown 链接与 Wiki 链接可分别选择保留、文本、地址、移除或超链接，并各自设定回退方式；支持 Word 标题跳转与符合条件的 Excel 原生超链接。
- Preserve more formulas, inline styles, footnotes, endnotes, separators and quote structure across Markdown and Word. Report identified losses with their locations and optional localized Word or Excel comments. For clipboard inputs, the original expression stays in the generated document comment.
- Markdown 与 Word 往返保留更多公式、行内样式、脚注、尾注、分隔线和引用结构；发生已识别的转换损失时报告位置，并可在 Word 或 Excel 添加本地化批注。剪贴板原文仅随生成文档的批注交付。
- Let source-native Machine Markdown-to-DOCX requests optionally proofread the generated Word file before publication. Rules can be selected independently.
- Machine 普通 Markdown 转 DOCX 可在交付前校对生成的 Word 文件，并独立选择校对规则。
- Bound temporary-folder preparation and transient Windows DOCX replacement retries, and recheck that retried outputs stay inside the selected folder. Show preparation, cancellation and saving progress, and add a CLI doctor check for safe publication to the chosen output folder.
- 临时目录准备及 Windows DOCX 暂时无法替换时采用有界重试，并在重试时重新核对输出目录边界；界面显示准备、取消与保存进度，CLI doctor 可检查指定目录是否支持安全保存。
- Keep actual-format notices readable in narrow layouts, clarify Structural Tables precedence and language selection, and explain the GUI language scope of specialized exports in all guides.
- 修复窄布局下实际格式提示被裁切的问题，明确结构化表格优先级及语言选择的作用，并在各语言指南说明专项导出的界面语言范围。
- Update ONNX Runtime on Linux and set its telemetry opt-out before initialization.
- 更新 Linux 上的 ONNX Runtime，并在初始化前关闭遥测。
- Validate Machine stdout as a framed protocol and retain bounded runtime logs on stderr. On affected Linux hosts, upgrade DocWen Assistant to 3.6.0 or newer before using this build with the plugin.
- Machine 继续严格校验 stdout 协议帧，并按上限保留 stderr 运行日志。在可能出现 ONNX Runtime 探测警告的 Linux 主机上，搭配本版使用前请先升级到 DocWen Assistant 3.6.0 或更新版本。

## 0.21.3 (2026-11-02)

- Update the OFD dependency pyasn1 to 0.6.5 for four upstream ASN.1 decoding CPU denial-of-service fixes, including paths used to extract OFD seal images.
- OFD 依赖 pyasn1 更新为 0.6.5，纳入上游四项 ASN.1 解码 CPU 拒绝服务修复，覆盖 OFD 签章图像提取所用的解码路径。
- Deliver complete Machine outcomes with more than 64 diagnostics; check the transport byte limit before completion and report an oversized response explicitly without suggesting an automatic retry.
- Machine 接口完整交付超过 64 条诊断的任务结果；完成通知前检查传输字节上限，超限时明确说明结果无法交付及输出可能已存在。
- Preserve non-finite-looking spreadsheet text during cell merges, reject numeric overflow, and avoid expanding sparse worksheets into blank rectangles.
- 表格按单元格汇总保留 `NaN`、`Infinity` 等文字，明确拒绝数值溢出，不再为稀疏工作表创建整片空单元格。
- Preserve every input image page and mixed-source transparency when merging TIFF files; bound decoded pages and pixels with an actionable failure. Use actual lossless WebP encoding when lossless is selected.
- 合并 TIFF 保留所有输入页及混合来源的透明度，页数或解码像素超限时明确提示分批处理；WebP 的无损选项使用真正的无损编码。
- Escape literal presentation text in Markdown and emit each title placeholder once while retaining separate shapes with the same text.
- 演示文稿转换保留字面文本，标题占位符只输出一次，内容相同的独立文本框继续保留。
- Localize template format hints without translating user names, and update twelve guides to the current output rules and parsing/generation settings.
- 模板格式提示跟随界面语言，用户名称保持原样；十二种语言指南同步当前输出规则及解析、生成设置入口。
- Show specialized GUI optimizations and settings only for their declared interface languages and available input routes. The built-in Chinese official-document and invoice optimizations apply only to Simplified Chinese; other interfaces retain saved defaults without applying them. Explicit CLI and Machine requests remain available.
- GUI 专项优化及设置页按声明的界面语言和可用输入路线显示；现有公文、中文发票优化仅适用于简体中文，其他界面保留已存默认但不应用。CLI 与 Machine 显式请求不受此界面筛选限制。
- Move the general heading-number text and review-comment controls to Incoming text, preserve their saved settings, and refresh twelve READMEs with matching document/Markdown screenshots and supported Word input formats.
- 将通用标题序号文本及批注开关移到“传入文本”，保留已有设置；十二种语言 README 更新同尺寸的文档／Markdown 截图及 Word 输入格式说明。

## 0.21.2

- Preserve the XML order of prose and embedded images in ordinary DOCX paragraphs and structured document controls, with unchanged resource ownership and OCR policy. Keep images reachable when a Word code paragraph is flattened to Markdown code plus adjacent resources.
- 普通 DOCX 段落及内容控件按原生 XML 顺序保留图文，继续遵守资源归属和 OCR 策略；代码段中的图片作为相邻资源保留，不再丢失引用。
- Preserve literal Markdown characters in DOCX prose, heading cleanup, unformatted note definitions and invoice detail cells, while keeping real formatting, generated math and authenticated references.
- DOCX 正文、标题去编号、关闭格式的注释及发票明细保留字面 Markdown 字符，真实格式、生成公式及认证引用继续保留。
- Accept correctly typed ODS cached strings containing `#REF!`, while rejecting mismatched values, true error cells, formulas and residual external links in flattened external-cell output.
- ODS 外链扁平化接受类型和值正确的 `#REF!` 字符串，继续拒绝错值、真实错误、公式和残余外部链接。
- Use the complete public source name for invoice and multi-note ENEX titles and aliases, instead of staged input names or shortened output filenames.
- 发票及多笔记 ENEX 的标题和别名使用完整公开来源名，不再采用中间输入名或缩短后的输出文件名。
- Validate ordinary-anchor ownership with an interval sweep while retaining strict nesting, duplicate-identity and missing-parent checks.
- 普通锚点归属改用区间扫描校验，继续严格检查嵌套、重复身份及缺失父级。
- Pin compatible macOS Qt bindings and retain the macOS 14 minimum-system package gate.
- 固定兼容的 macOS Qt 绑定，保留 macOS 14 最低系统打包门禁。

- Publish a single Markdown-to-document/spreadsheet result directly; keep grouped directories for multiple files or explicit audit exports, and document directories for Markdown outputs.
- Markdown 转文档／表格的单文件直接输出；多文件或显式审计导出保留结果目录，生成 Markdown 仍使用文档目录。
- Keep Gongwen attachment images and shared resources inside their owning attachment directory, with matching portable links and Bundle ownership.
- 公文附件图片及共享资源随各自附件目录保存，相对链接与 Bundle 归属保持一致，附件目录可单独复制。
- Share safe DOCX comment appending across numbering reviews, Gongwen field reviews and proofreading, preserving existing template comments and conflicting styles.
- 编号、公文字段与校对共用安全批注追加能力，保留模板原有批注与冲突样式。

## 0.21.1

- Reject merged spreadsheet cell text above Excel's 32767 UTF-16 limit before writing, with the sheet, cell and contributing input names in the diagnostic.
- 表格汇总在写入前拒绝超过 Excel 32767 UTF-16 单元上限的最终单元格文本，并报告工作表、单元格与参与输入名称。
- Recover readable EPUB chapters when a spine entry is missing, while retaining the chapter-order warning and original sources.
- EPUB spine 条目缺失时补齐可读取章节，保留章节顺序警告和原始输入。
- Treat dangling symbolic links as occupied output names and stop collision retries on cancellation; retain already published files with an explicit partial-result failure.
- 输出命名将悬空符号链接视为已占用，碰撞重试响应取消；已交付文件予以保留，并明确报告部分结果失败。
- Require owned COM processes to accept macro disabling before opening real inputs, inspect Excel inputs for the Excel 4.0 macro exception, and configure disposable LibreOffice profiles to disable macro execution. Unsupported or ambiguous COM inputs can continue only through another policy-controlled backend.
- COM 仅在确认进程归属并成功设置禁用宏后打开实际输入；Excel 输入增加针对 Excel 4.0 宏例外的检查，临时 LibreOffice 资料设置禁用宏执行。不支持或有歧义的 COM 输入只能继续尝试其他同样受策略保护的后端。
- Remove obsolete spreadsheet-template status labels from six translated guides.
- 移除六份翻译指南中过时的表格模板状态标题。
- Update development and build dependencies to filelock 4.2.1, virtualenv 21.14.13 and setuptools 84.1.0 for their upstream security fixes.
- 开发与构建依赖更新为 filelock 4.2.1、virtualenv 21.14.13 和 setuptools 84.1.0，纳入上游安全修复。

## 0.21.0

- Preserve complementary spreadsheet records, exact text identifiers and the distinction between literal error-code text and real Excel errors when comparing, aligning and writing row/column merges.
- 表格按行或列汇总保留互补记录、原样文本编号及文字错误码与真实 Excel 错误的区别，覆盖比较、自动对齐和写出使用一致的身份规则。
- Stop a merge before producing output when a required saved formula result is missing; distinguish valid empty-string caches, retain inactive reference chartsheets, and scan stored formula cells without filling sparse worksheet rectangles.
- 所需公式保存结果缺失时，在生成汇总产物前停止；区分有效空字符串缓存，保留基表的非活动图表工作表，扫描实际公式单元格时不再补齐稀疏工作表的外接矩形。
- Retain leading fields after negative alignment offsets and report per-source added, replaced, skipped and combined counts with bounded source positions and alignment details.
- 负向对齐为前方字段留出位置；按来源报告新增、替换、跳过和合并数量，并保留有界来源位置及对齐详情。
- Show frozen task options and merge results in the GUI and local activity details. Admission or startup failures show the failed request's own summary, while copyable diagnostics retain their redacted contract.
- GUI 与本地活动详情显示冻结的本次任务选项及汇总结果；准入或启动失败显示当前失败请求的摘要，可复制诊断继续遵循脱敏约定。
- Search templates by display name or usage hint and choose from up to five templates used by started tasks in the current session without changing the persisted default.
- 支持按显示名称或用途搜索模板，并从当前会话已启动任务使用的最多五个模板中选择，不改写已保存的默认模板。
- Preserve DOCX title, subtitle and alias strings and invoice metadata through YAML output and reading, including leading-zero identifiers, long numbers, date-like text, quotes, backslashes and embedded line breaks where the writer retains them.
- DOCX 标题、副标题、别名及发票元数据经 YAML 输出和读取后保留字符串类型与内容，涵盖前导零编号、长数字、日期外观文本、引号、反斜杠及写入器原本保留的内部换行。
- Let both Machine Markdown-to-DOCX capabilities inherit Core's frozen task output language when locale is omitted; explicit task overrides remain authoritative and interface language stays independent.
- 两条 Machine Markdown 转 DOCX 能力在省略 locale 时继承 Core 冻结的任务输出语言；显式任务覆盖继续优先，界面语言保持独立。
- Replace the complete route set when registering the same plugin ID again, and separate clipboard paste handling while retaining the existing admission and snapshot ownership paths.
- 重复注册相同插件 ID 时替换完整路由集合；剪贴板粘贴处理独立为专用模块，继续沿用既有准入与快照所有权路径。
- Refresh multilingual download/source-install instructions, macOS first-launch guidance and the spreadsheet merge guide; clarify proofreading on intermediate DOCX before supported DOC/DOCX/ODT/RTF/WPS delivery.
- 更新多语言下载与源码安装说明、macOS 首次启动指南及表格汇总指南；明确支持的 DOC/DOCX/ODT/RTF/WPS 交付前在中间 DOCX 执行校对。

## 0.20.0

- Honor existing bracketed input paths and include rejected batch members in text, quiet and JSON totals and exit codes.
- 优先按字面处理带方括号的真实路径；批处理在普通、静默、JSON 模式下统一统计被拒输入并返回失败状态。
- Export sparse CSV/XLSX cells once, retain distinct OCR sidecars across worksheets, and preserve case-sensitive EPUB image references.
- 修复稀疏 CSV/XLSX 单元格重复、跨工作表 OCR 配套文件重名及 EPUB 图片路径大小写混淆。
- Reject oversized Markdown-to-XLSX cell text with a cell location instead of silently truncating it, including template fills.
- Markdown 转 XLSX（含模板填充）超出单元格文本上限时明确失败并报告位置，不再静默截断。
- Compose XPS/OFD normalization with CLI PDF merge/split actions and use physical paths for application-owned layout intermediates.
- CLI 的 PDF 合并/拆分可组合 XPS/OFD 预转换；程序自有版式临时文件使用物理路径。
- Tolerate a vanished owned Unix control directory only after shutdown completes, while retaining permission, identity and cleanup failures.
- Unix 控制通道仅在安全关闭完成后容忍自有目录已消失，权限、身份和清理失败仍会上报。
- Refresh the multilingual workflow guides and bind candidate retirement to the complete published platform inventory.
- 更新多语言工作流说明，候选退役按完整平台资产清单校验。

- Add automatic Apple Silicon macOS 14+ app and CLI release archives, with ad-hoc signatures and first-launch instructions; Developer ID signing and Apple notarization are not enabled.
- 新增 Apple 芯片 macOS 14+ 应用与 CLI 自动发布包，保留 ad-hoc 签名并提供首次打开说明；暂不使用 Developer ID 签名或 Apple 公证。
- Enable primary macOS operations and keep packaged Mac settings outside the signed application so app replacement preserves the profile.
- 开放 macOS 主要操作；Mac 包配置保存在签名应用之外，整体替换应用时保留用户资料。

- Require virtualenv 21.14.9 or newer for development tooling to address upstream environment-creation and launcher security advisories.
- 开发工具依赖 virtualenv 最低版本提高至 21.14.9，修复上游环境创建和启动脚本安全问题。

## 0.19.2

- Upgrade bundled Pillow to 13.0.0 for upstream image-decoding security fixes and refresh the development virtualenv dependency to 21.14.7.
- 随包 Pillow 升级至 13.0.0，纳入上游图像解码安全修复；开发工具依赖 virtualenv 升级至 21.14.7。
- Keep integer TIFF-to-PNG exports and TIFF OCR page images working with Pillow 13 by explicitly retaining the existing 16-bit sample clipping behavior.
- 整数 TIFF 转 PNG 及 TIFF OCR 拆页显式沿用原有 16 位像素裁剪规则，适配 Pillow 13。
- Report a warning when integer samples exceed PNG's 0–65535 range; values within that range remain unchanged.
- 整数像素超出 PNG 的 0–65535 范围时显示裁剪提示；范围内像素值保持不变。

## 0.19.1

- Keep python-docx part modules available as physical files in frozen packages so Linux can resolve the library's default XML template paths during document generation.
- 冻结包保留 python-docx 部件模块的实体目录，修复 Linux 生成文档时无法解析库内默认 XML 模板路径的问题。

- Choose attachment alignment under Official documents → Field formatting: the default uses one name tab stop shared with hanging indentation; space padding remains available. Preserve template fonts and justification in both modes.
- 公文页的公文字段优化下新增附件说明对齐方式：默认以一个名称制表位和悬挂缩进共同定位，另可选择普通空格补位；两种方式均保留模板字体和两端对齐。

- Recognize standalone header retention markers such as `测试★1年` as security-classification metadata without requiring a fixed classification name; preserve stars in ordinary body content.
- 文首“测试★1年”等完整星号期限格式可归入“密级和保密期限”，支持自定义标识并保留原文，正文中的星号继续保留。

- Preserve ordered, repeated attachment entries when recognizing official documents and distinguish letterheads from printer/date pairs. Extract pure imprint tables into metadata while retaining body content in mixed tables.
- 公文回转保留附件原顺序及重复条目，按上下文区分红头与印发机关；纯版记表格提取为字段后不再残留正文，混合表格中的有效内容继续保留。

- Preserve uncertain recipient prose and explicitly labelled signer names when reading official documents. Keep multi-value field text and punctuation available for review.
- Preserve the template's effective first-line origin and compensate literal number widths across 9/10 and 99/100. The tab layout shares one name origin with wrapped lines; the space layout keeps one ordinary space after the period.
- Compact the input toolbar with grouped add/paste actions, an SVG paste chevron and a clear icon; preserve keyboard access and source files when clearing the list.
- Synchronize multilingual guides with current settings, conversion defaults, task output language and actual button labels; remove the obsolete template-management screenshot from display.
- 读取公文时保留不确定的主送正文及明确标注的签发人姓名，多项字段文本和标点保留供核对。
- 附件编号及长名称沿用模板有效首行位置，编号按位数补位；制表位方式统一名称首行和续行起点，空格方式保留编号点后的一个普通半角空格。
- 输入工具栏采用紧凑的添加／粘贴分体操作、SVG箭头和清空图标，保留键盘操作，清空列表不删除源文件。
- 多语言手册同步当前设置结构、转换默认值、任务输出语言和实际按钮名称，撤下过时的模板管理展示图。

## 0.19.0

- Restore built-in official-document field formatting in both Markdown-to-Word routes and frozen GUI/CLI packages. Render attachments as separate indented paragraphs in body and table cells; preserve literal values and valid content beside empty fields.
- Group settings into Basics, Input types, Content and Specialized pages. Add Official documents and Invoices pages, one optimization default per input category, and page-owned reset behavior.
- Separate shared Markdown output/input preferences from Word-specific mappings, and clarify the current coverage of other conversion routes. Remove obsolete dynamic field processors and optimization enable/type configuration without migration aliases.
- 恢复公文字段内置格式化及两条 Markdown 转 Word 路线、GUI/CLI 冻结包行为；附件在正文和表格中独立分段缩进，保护字面值和空字段旁的有效内容。
- 设置按基本设置、输入类型、内容处理和专项优化分组，新增公文／发票页，统一默认优化选择及本页还原归属。
- 区分共享 Markdown 生成／读取规则与 Word 专用映射，如实说明各转换路线的支持边界；删除旧动态字段处理器和优化 enable/type 配置，不提供兼容别名。

## 0.18.0 (2026-10-18)

- Add Arabic interface text and right-to-left layout across the desktop app and CLI help.
- Separate interface language from task output language. Preserve the saved output language when changing the interface; explicit task language still takes precedence. OCR Auto follows task output language.
- Remove nested native focus borders from template rows, retain keyboard focus, and restore Open file location in the template menu.
- Add an optional each-line paragraph policy for ordinary Markdown prose, including nested emphasis; retain explicit hard breaks and semantic-owned structures.
- Preserve visible raw HTML text without fetching resources; report flattened unsupported structures.
- Preserve Office bridge warnings, monotonic progress and explicitly requested intermediate files. Proofread Markdown-generated DOCX before exporting DOC, ODT, RTF or WPS.
- Normalize OFD/XPS inputs to temporary PDF for desktop/CLI PDF merge and split; the Machine PDF-only contract remains unchanged.
- Correct MSIX icon resource names to match the manifest's package-relative asset paths.
- 新增阿拉伯语界面、CLI 帮助及从右向左布局。
- 分离界面语言与任务输出语言；后续切换界面不改变已保存输出语言，显式任务语言优先，OCR 自动选项跟随任务输出语言。
- 去除模板行原生焦点黑白重框，保留键盘焦点，并恢复右键打开文件位置。
- 普通 Markdown 正文可选每行独立成段，保留跨行粗斜体、显式换行和语义结构。
- 保留原始 HTML 的可见文本，不访问外部资源，复杂结构降级时提供提示。
- Office 桥接保留警告、单调进度和显式中间产物；Markdown 导出 DOC、ODT、RTF、WPS 前先校对私有 DOCX。
- 桌面与 CLI 的 PDF 合并、拆分支持先将 OFD/XPS 转为临时 PDF；Machine 合同继续仅接收 PDF。
- 修复 MSIX 图标资源名与 Manifest 中包内路径不一致的问题。

## 0.17.4 (2026-10-14)

- Preserve heading, code and list styles within quotes, native list starting numbers and continuation paragraphs, and template border overrides.
- Keep inline code and authenticated reference tokens when exporting quotes to Markdown. Accept equivalent Office newline and custom XML serialization while retaining literal-content and identity checks.
- Keep fenced code readable after Word inserts spelling or grammar markers during save, without changing its authenticated literal content.
- Initialize document-generation proofreading switches from saved defaults. Keep per-task manual choices when settings are applied, and reload defaults for a new input.
- Place the output format before dependent generation options; keep the existing format-specific controls and Generate label.
- 保留引用内标题、代码和列表的语义样式、原生列表起始编号与续段，以及模板边框的显式覆盖。
- 引用导出 Markdown 时保留行内代码及已认证引用；兼容 Office 等价换行与 custom XML 序列化，继续校验代码字面内容和身份。
- 修复 Word 保存时加入拼写或语法校对标记后代码段无法回读的问题，继续严格校验代码字面内容。
- 文档生成的校对开关读取已保存默认值；应用设置时保留当前任务的手动选择，新输入重新读取默认值。
- 将目标格式放在依赖选项之前，保留按格式显示的控件和生成按钮文字。

## 0.17.3 (2026-10-13)

- Resolve template body formatting against the actual Normal style identity and emit managed style properties in schema order.
- Preserve authored paragraph indentation units and explicit zero overrides when managed body styles supply inherited character indentation.
- Apply body-placeholder character formatting by property, keeping explicit inline formatting and aligning ordinary body text with body text merged into headings. Let the built-in fallback template inherit the managed body defaults.
- 按模板实际 Normal 样式身份解析正文映射，并按 OOXML 顺序输出受管样式属性。
- 保留正文占位符的缩进单位及显式零值，正确覆盖受管正文样式继承的字符缩进。
- 按属性继承正文占位符字符格式，保护显式行内格式，统一普通正文与标题合并正文的字体来源；内置回退模板沿用受管正文默认值。

## 0.17.2 (2026-10-10)

- Preserve authored complex table header roles when Word's Header Row or First Column formatting is disabled, while reading edited text and native merge geometry from the current document.
- Render the complete multi-row three-line header boundary and nested group separators after native merges, using the resolved template's separator attributes and protecting independent custom borders.
- Keep table header roles separate from page repetition. Preserve explicit repeat-header choices in direct Markdown/DOCX conversion and warn when plain Markdown output drops enabled repetition; Word may normalize explicit false to omission.
- Harden managed cleanup and acceptance closeout for WSL links and reused protected Windows process IDs.
- Word 关闭标题行或第一列格式后，保留已绑定的复杂表格标题角色；文字与原生合并几何仍读取当前文档。
- 原生合并完成后绘制完整多行三线表表头底线及多层分组底线，沿用已解析模板的分隔线属性，保护独立自定义边框。
- 标题角色与跨页重复保持独立；直接 Markdown/DOCX 转换保留显式重复选择，普通 Markdown 输出丢失已启用重复时给出警告。Word 可能将显式 false 规范化为省略。
- 完善 WSL 链接、受保护 Windows 进程 PID 重用及受管验收收尾的安全清理。

## 0.17.1 (2026-10-09)

- Check the destination filesystem before conversion and explain when another output folder is required for atomic publication without overwriting existing results.
- Use the platform cache for default runtime work; keep explicit runtime directories independent of maintainer workspace layouts. Improve managed source launches, candidate cleanup and MSIX payload verification.
- Explain the opt-in Markdown input/output extensions and Word numbering boundaries.
- 转换前探测输出文件系统能力；无法保证原子不覆盖时提前失败并提示更换目录，不静默降级。
- 运行时默认采用平台缓存目录，与维护者工作区布局解耦；完善源码启动、候选清理及 MSIX 载荷核验。
- 补充 Markdown 输入/输出扩展及 Word 编号的配置边界说明。

## 0.17.0 (2026-10-07)

- Protect source files from implicit replacement and bind preconverted inputs to their actual bytes; align batch planning, results and source-backed warning diagnostics.
- Preserve Structural Tables spreadsheet input/output, falsy values, high-precision text and missing formula-cache warnings. CSV keeps zero or multiple header rows when the dialect is enabled.
- Improve Number Suite captions, aliases, heading-policy references, table-cell references and formatted footnote/endnote round trips. Preserve code literals during Markdown export and resource relocation.
- Accept source-hash-bound WikiLink navigation targets, including Obsidian URIs in DOCX hyperlinks, without importing linked note contents.
- Correct hyperlink proofreading coordinates, HTML/EPUB resource contexts, grouped presentation shapes and YAML, managed source locations and fractional GUI label widths. Recover release writes after explicit rate-limit rejection.
- 保护源文件、校验预转换输入真实字节，统一批量结果与成功警告；补齐结构化表格及电子表格数值、公式缓存诊断。
- 改善题注、别名、表内引用、脚注尾注及代码字面保真；新增原文摘要绑定的 WikiLink 导航，保留 DOCX 中的 Obsidian 超链接。
- 修复超链接校对坐标、HTML/EPUB 资源上下文、演示文稿分组及 YAML、受管源位置与分数宽度；补齐发布限流恢复。

## 0.16.0 (2026-10-04)

- Keep result-directory layout for plain and extension-only Markdown after content admission, including direct and declared-source conversion.
- 修复仅含普通段落或扩展语法的 Markdown 经内容准入后丢失结果目录布局，直接转换与声明源文档入口保持一致。
- Preserve Structural Tables document round trips, including zero or multiple header rows, row headers, rectangular merges and formatted literal markers. Keep direct and declared-source conversion table semantics aligned under the same effective configuration.
- 保留 Structural Tables 文档往返中的无表头、多行表头、行标题列、矩形合并及格式化字面标记；相同有效配置下，直接转换与声明源文档入口使用一致的表格语义。
- Align direct Markdown caption and reference parsing with Number Suite, including standalone captions, normalized identifiers and literal shielding. Preserve standalone caption recovery when importing generated DOCX.
- 对齐 Markdown 直接转换与 Number Suite 的题注、引用语义，覆盖独立题注、规范化标识和字面量保护；生成 DOCX 再导入时保留独立题注。
- Add source-hash-bound declared image mappings so consumers can preserve authored Markdown while resolving cross-folder image links to declared resources. Reject stale or conflicting mappings.
- 新增绑定源文件摘要的声明图片映射，消费者可保留 Markdown 原文并将跨目录图片链接解析到已声明资源；拒绝失效或冲突映射。
- Correct multilingual labels, accents, tooltips and documentation. Machine Protocol 2.0 and Artifact Bundle v3 remain unchanged.
- 修正多语言标签、重音、提示与文档；Machine Protocol 2.0 和 Artifact Bundle v3 保持不变。

## 0.15.0 (2026-10-02)

- Make TIFF Markdown results navigable: show preserved frames when OCR is off, or link ordered OCR pages and their images when OCR is on. Preserve links through result-directory relocation.
- 修复 TIFF 转 Markdown 首选笔记正文为空：关闭 OCR 时直接显示保留的帧图片，开启 OCR 时链接有序分页及其图片，结果目录重定位后链接仍有效。
- Import copied local files through the existing admission and deduplication rules. Single-file mode rejects multi-file input without replacing the current input and offers an explicit switch using the captured file list.
- Preserve ordered clipboard text and reliable basic or complex tables, including empty cells, leading zeros, line breaks, merged cells and nested tables. Keep complete plain text with diagnostics when structure cannot be bound reliably, and provide plain-only paste.
- Support standalone clipboard images and verified embedded images from supported Office representations. Preserve image positions and repeated-image identities; retain visible placeholders for missing or unsupported resources. Output semantics follow each format's documented capabilities.
- Prevent input action buttons from overlapping during window resize, large-font use and UI scaling; retain full labels and one native menu arrow. Use generic clipboard-content wording when choosing the output folder for text, tables or images.
- Populate structured-clipboard generation targets from their actual Runtime routes, expose MD export without requiring a template, and limit mixed batches to common targets.
- 复制本地文件走统一准入与去重规则；单文件模式拒绝多文件并保留原输入，可按本次捕获列表明确切换至批量添加。
- 粘贴内容保留正文与可靠表格顺序，支持空单元格、前导零、换行、合并和嵌套表格；无法可靠绑定时完整保留纯文本并提示，提供“仅粘贴文本”。
- 支持直接复制的图片及受支持 Office 表示中经验证的内嵌图片绑定，保留图片位置与重复资源身份；缺失或不支持资源显示占位，各输出格式按其能力呈现。
- 修复大字号、界面缩放和窗口重排时输入区操作按钮重叠，保留完整文字及单个原生菜单箭头；文本、表格和图片共用的输出文件夹提示统一称为“剪贴板内容”。
- 结构化剪贴板输入按实际 Runtime 路线列出目标，提供无需模板的 MD 导出；混合批次仅显示共同支持的目标。

- Add explicit GUI clipboard Markdown input: one user-triggered plain-text snapshot becomes exact UTF-8 Markdown, uses the normal admission/conversion pipeline, keeps an opaque profile-owned backing file out of Recent Files and source-location UI, and reuses the original snapshot for failed retry.
- Rework the input header to vertical Single File/Batch choices plus textual Add/Paste/Clear actions with responsive reflow. Source-mode clipboard input asks for a persistent output parent before execution; custom output remains unchanged and mixed batches redirect only synthetic inputs.
- Keep Ctrl+V scoped to the input area and preserve each admitted clipboard snapshot through background inspection, conversion and failed retry; reject changed input bytes before retrying.
- Bound clipboard previews and diagnostics, avoid exposing internal snapshot paths or authored link targets, and retain recoverable snapshots when cleanup fails. Preserve per-input output directories across mixed document batches.
- Fix Windows conversion result and error delivery when filesystem identity values exceed signed 64-bit integers.
- 新增 GUI 剪贴板 Markdown 输入：仅在用户触发时读取一次纯文本并原样物化为 UTF-8 Markdown，继续走既有准入/转换链；profile 所有的内部快照路径不进入最近文件或源位置界面，失败重试复用原快照。
- 输入区调整为左侧纵向“单文件/批量”和右侧完整文字“添加/粘贴/清空”，按可用宽度响应式重排。默认 source 输出遇到剪贴板输入时在执行前选择持久父目录；已有 custom 不变，混合批量只重定向合成输入。
- Ctrl+V 仅在输入区生效；后台检查、转换及失败重试期间保留每份已准入的剪贴板快照，重试前拒绝已变化的输入字节。
- 限制剪贴板预览和诊断的内容长度，避免暴露内部快照路径或原文链接目标；清理失败时保留可回收快照，混合文档批次继续保留逐输入输出目录。
- 修复 Windows 文件系统身份值超出有符号 64 位整数时，转换结果和错误无法正常传递的问题。

- Admit strictly parsed single-record multi-column CSV/TSV when the filename explicitly declares the table format, without relaxing generic text sniffing; align Core admission and Spreadsheet conversion on one BOM-first UTF-8/16/32 and GBK decoding contract.
- Preserve external/network Markdown, Wiki and HTML targets during document-node link relocation even when malformed or sharing a local basename; keep encoded local path/fragment structure intact while safely serializing relocated paths.
- 明确声明为 CSV/TSV 的中性文本可严格准入单条多列记录，不放宽通用文本嗅探；Core 准入与 Spreadsheet 转换统一使用 BOM 优先的 UTF-8/16/32 与 GBK 编码合同。
- 文档节点搬迁链接时保护外部 URI/网络目标（包括结构无效的外链），避免与本地产物同 basename 时误改写；本地编码路径仅用于匹配，保留原始片段编码并安全序列化搬迁路径。

## 0.14.1 (2026-09-27)

- Reject CSV/TSV rows beyond XLSX dimensions before writing cells, including spreadsheet hub conversions.
- Preserve downstream spreadsheet diagnostics and restore the requested system theme after cancelling settings previews.
- Cross-check packaged Office acceptance evidence against actual file sizes and hashes.
- 修复超界表格导入、下游诊断丢失和系统主题预览回滚；加强 Office 验收证据身份检查。

## 0.14.0 (2026-09-24)

- Compact desktop layout, three font presets and five relative UI scales with live preview/cancel; shared controls, transparent drop artwork and native window theme synchronization.
- 更紧凑的桌面布局、三档字号、五档应用缩放及预览/取消；统一控件、透明拖拽插图和原生窗口主题。默认/最小高度调整为 720/560 逻辑像素。
- Complete Windows package icon variants and SDK-generated resource index; installed Store display is a separate channel acceptance.
- Rejected artifact cleanup now anchors deletion to OS handles instead of following replaceable parent paths.
- CSV/TSV imports reject oversized cell text instead of silently truncating it; XLSX exports warn about unavailable formula caches while recognizing explicit empty-string results.
- Improve cancellation within wide rows and at save/publication boundaries; retain per-case Office acceptance identities and backend versions.
- 修复失败清理的目录链接边界、长单元格静默截断；补充公式缓存缺失警告、宽表取消及逐场景 Office 验收证据。

## 0.13.1 (2026-09-24)

- Route preflight rejection now replaces an earlier success summary and output shortcut while preserving activity history.
- 路线预检拒绝新请求时，不再残留旧成功摘要和输出入口，活动历史仍保留。
- Document the best-effort XLSX→ODS boundary: frozen and split panes are not guaranteed to survive conversion or round-trip export.
- 明确 XLSX→ODS 尽力保留的边界：冻结及拆分窗格不保证在转换或往返导出后保留。

## 0.13.0 (2026-09-21)

### 破坏性变化 / Breaking changes

- CLI 保持面向任务的 `convert / validate / number / merge / split / batch` 命令树，不恢复 `run --action`。Markdown→DOCX 的转换后校对现在必须显式使用 `convert ... --proofread`；`convert --check` 不再隐式启用校对，单独使用会直接报参数错误。
- Keep the task-oriented `convert / validate / number / merge / split / batch` CLI and do not restore `run --action`. Post-conversion proofreading for Markdown→DOCX now requires explicit `convert ... --proofread`; `convert --check` no longer enables proofreading implicitly and is rejected on its own.

### 修复与改进 / Fixed and changed

- 统一活动记录中的本地路径显示；Windows 使用本机分隔符，不改变内部路径身份或 Markdown 链接。
- OCR 成功不再把任务标成黄色警告；未识别到文字、模型/引擎不可用和识别失败仍保留明确警告，并提供本地化摘要。
- 新增轻量离线表格结构识别：复用同一次 OCR 的文字框和置信度，用 SLANet-plus 将表格恢复为 Markdown；不增加公式 OCR。
- 修复 WPS/DOC/RTF/ODT 选择公文优化后执行前被直接路由检查错误拒绝的问题；GUI 现在复用 Application 的完整预转换链。
- 路由预检失败记录输入文件与实际操作，活动记录可定位输入，不再显示“文件：— / 操作：提示”。
- 公文优化不再把普通表格中的数量误作份号；带明确标签或文首公文上下文的表格份号仍可提取。普通 Word 有序/无序列表保留编号、嵌套及续行，不受公文标题序号清理开关影响。

- Use native path spelling in Activity Records without changing internal path identity or Markdown links.
- Successful OCR no longer turns a completed task into a warning; no-text and operational degradation remain explicit and localized.
- Add lightweight offline table-structure recognition that reuses existing OCR geometry and emits Markdown tables with the pinned SLANet-plus model; formula OCR is not added.
- Fix Gongwen execution for WPS/DOC/RTF/ODT by using the same Application-owned preconversion plan that capability discovery already uses.
- Preserve source-file and operation context for preflight route failures so Activity Records can navigate to the input.
- Keep ordinary table quantities out of Gongwen copy identifiers while retaining labelled and official-header layout fields. Preserve ordinary Word list markers, nesting and continuation lines independently of heading-number cleanup.

- DOCX 四类校对批注支持全部 11 种界面语言并统一作者 DocWen；敏感词和符号配对提供核查提示，只有明确替换才显示箭头。修复 `([)]` 等交叉嵌套漏报，默认用户词典保持为空。
- Localize all four DOCX proofreading comment types in the eleven interface languages, use author DocWen, and reserve replacement arrows for explicit edits. Detect crossed symbol nesting such as `([)]`; user dictionaries remain empty by default.

- 修复 GUI 中 Markdown 转 DOCX 时校对复选项“显示但无效”的问题。Application 层现在编排“私有 DOCX 渲染 → 复用现有 DOCX 校对器 → 一次最终发布”，Markdown 插件与校对插件保持解耦；校对失败不会把未校对产物当成功结果发布。
- Fix the inert proofreading controls on Markdown→DOCX. The Application layer now composes private DOCX rendering, the existing DOCX validator, and one final publication without coupling the Markdown and proofreading plugins; proofreading failure cannot publish an unchecked document as success.
- `--proofread` 仅接受实际识别为 Markdown 的 DOCX 转换；省略 `--check` 时使用校对配置默认值。独立 `validate` 仍用于现有 DOCX/Markdown/旧 Word 家族内容。
- Restrict `--proofread` to admitted Markdown→DOCX conversion; omitting `--check` uses configured proofreading defaults. Standalone `validate` remains the command for existing DOCX, Markdown, and legacy Word-family content.
- Machine 协议不兼容错误现在返回实际收到的协议、支持协议和正在运行的服务端产品身份；普通初始化参数错误不再被误报成协议版本不兼容。
- Machine protocol mismatch errors now report the received protocol, supported protocol, and running server identity; ordinary invalid initialize parameters are no longer mislabeled as version incompatibility.
- 修复 Markdown 模板正文占位符/追加语义、YAML 与正文 Wiki/Markdown 链接策略、实际格式警示、帮助图标与浮层、统一 SVG 美术资源及设置窗口无改动关闭性能。
- Fix Markdown template body-placement semantics, YAML/body Wiki and Markdown link policies, actual-format warnings, help icon/popover behavior, shared SVG assets, and no-change Settings close performance.
- Mermaid 转文档继续支持代码/图片模式，并保留明确的依赖、失败和取消语义。
- Keep Mermaid-to-document code/image modes with explicit dependency, failure, and cancellation semantics.
- 发布版本提升至 0.13.0；Machine Protocol 仍为 2.0，Artifact Bundle 仍为 v3，CLI JSON presentation protocol 仍为 3。
- Bump the product release to 0.13.0 while retaining Machine Protocol 2.0, Artifact Bundle v3, and CLI JSON presentation protocol 3.

## 0.12.1 (2026-09-20)

0.12.0 候选在发布前撤回；0.12.1 包含以下全部变更。The 0.12.0 candidate was withdrawn before publication; 0.12.1 includes all changes below.

- 修复 Windows 同一资料目录从不同临时目录二次启动时的崩溃，文件交给已有窗口；实例退出后由系统释放所有权。
- Fix Windows second-launch crashes when the same profile is opened with a different temporary directory; hand files to the existing window and release ownership on process exit.

- Machine Protocol 升至 2.0、Artifact Bundle 升至 v3；模板使用规范 ID，并明确来源、默认状态、启停与顺序。集成需要 DocWen Assistant 3.0 或 DocWen OpenClaw 3.0，不接受旧协议。
- 便携包默认使用程序旁的 `data`，MSIX 使用用户可写资料目录；GUI、CLI、Machine 和单实例控制固定同一份资料选择，配置和日志覆盖只影响各自组件。
- 修复 Markdown 代码块、脚注/尾注和表格结构处理，严格保留 CSV/TSV 字面文本；在输出文档内补齐受管基础样式，不要求模板预先具有 Title 样式。
- 普通转换输出完整结果目录及关联资源，不再附送节点 JSON 或隐藏清单。发布前验证输入与目标身份，提交后的临时清理失败保留有效输出并报告警告。
- 文档优化按实际能力、输入形状和目标格式选择，GUI、CLI 与 Machine 共用同一执行策略；拆分请求构造、准入、任务编排和结果呈现职责。
- 统一 36 种格式的深浅色标，区分 DOC/DOCX、XLS/XLSX；补齐设置导航的可访问名称和键盘焦点，修复深色诊断页签与大字号模板底栏布局。诊断提供本地详情和有限字段的分享预览，复制后保留窗口。
- 简化发布为每平台一次构建并复用已验候选，发布后独立核验公开资产；MSIX 独立消费同一 Windows 便携包。

- Require Machine Protocol 2.0 and Artifact Bundle v3, with canonical template IDs, origin, default state, enablement and order. Integrations require DocWen Assistant 3.0 or DocWen for OpenClaw 3.0; older protocols are rejected.
- Bind GUI, CLI, Machine and single-instance control to one profile. Portable builds use sibling `data`; MSIX uses writable user storage. Configuration and log overrides affect only their own components.
- Correct Markdown code, note and table handling, preserve literal CSV/TSV text, and complete managed document styles in the output without requiring a Title style in templates.
- Publish complete result directories and linked resources without node JSON or hidden manifests. Recheck source and target identities before publication; retain valid outputs and report a warning when cleanup fails after commit.
- Select document optimizers by their real capability, input shape and output format, sharing execution policy across GUI, CLI and Machine. Separate request construction, admission, orchestration and result presentation.
- Give 36 formats distinct theme-aware colors, including DOC/DOCX and XLS/XLSX; improve accessible settings navigation, keyboard focus, dark diagnostic tabs and large-font template controls. Separate local diagnostic details from a bounded sharing preview and keep the dialog open after copying.
- Build once per platform, reuse verified candidates and independently verify public assets. Build MSIX separately from the same Windows portable archive.

## 0.11.0 (2026-09-14)

- 新增“设置 → 模板”，统一管理 DOCX/XLSX 的启停、排序、默认模板、导入导出、复制编辑、重命名和回收站删除。内置模板只读，自定义模板保存在用户可写目录，MSIX 无需修改 WindowsApps。
- 模板使用稳定身份及事务化存储；替换、重命名、并发修改与软件更新保持用户管理状态。主界面只负责选择，显示前置来源胶囊；停用或删除当前模板后要求重新选择。
- 移除旧模板定位入口、独立管理窗口、重复选择器及内部兼容排序和自动选择分支。改善深色主题、大字号布局和可复制的错误详情。
- 输入文件检查移到后台，过期结果不再覆盖新选择；重新添加同一路径会刷新检查结果。Linux 文件定位等待真实回复并在后台执行，失败时回退打开父目录。
- Office 转换只清理本次独立实例明确拥有、且创建身份仍匹配的进程，移除全局进程差集和共享实例回退。
- CSV/TSV 导入保留字面文本，包括长编号、前导零和公式样式文本；增量解码修复 UTF-8 多字节字符跨采样边界时的误判。
- 多帧图像转换保留帧序列、支持目标的时长与循环；静态目标导出全部帧并提示播放信息损失，TIFF 保留全部页。
- Linux 单文件无覆盖发布采用原子 renameat2，不再依赖目标文件系统的硬链接支持。

- Add Settings → Templates for DOCX/XLSX enablement, order, defaults, import/export, copy/edit, rename and recycle-bin deletion. Built-ins remain read-only; custom templates live in writable user storage, including MSIX installs.
- Use stable identities and transactional catalog updates. The main selector shows leading source badges and requires a fresh selection after the current template is disabled or deleted. Remove obsolete location actions, duplicate management surfaces and internal compatibility paths.
- Inspect interactive inputs in the background, discard superseded results and refresh metadata when a path is added again. Improve dark themes, large-font layouts, diagnostic feedback and asynchronous Linux file-location fallback.
- Bind Office cleanup to the independently created instance's exact process identity; remove global process-difference cleanup and shared-instance fallback.
- Preserve literal CSV/TSV text, including long identifiers, leading zeros and formula-like strings. Decode partial samples incrementally so valid UTF-8 boundaries are not mistaken for another encoding.
- Preserve image sequences and supported animation timing/loops; export every frame for static targets with a playback-loss warning, and retain multipage TIFF content.
- Publish Linux files atomically without replacement using renameat2, removing the hard-link requirement.

## 0.10.0 (2026-09-07)

- 修正错别字词典编辑器的列名与字段语义：正确写法对应错误写法列表，各语言一致，现有 TOML 内容保持不变。
- 修复 Word 另存并重编号题注样式 ID 后，扩展文档导回 Markdown 被错误拒绝的问题；保留样式身份与语义冲突检查。
- 按 OPC 标准解析文档主部件的内容类型，支持使用 Default 声明的 Word、电子表格和演示文稿，修复合法自定义表格模板被隐藏的问题。
- 升级 Markdown 解析依赖 Mistune 至 3.3.3，修复已知的嵌套强调解析崩溃风险（CVE-2026-76098）。
- 删除保存原始 Markdown 的 sidecar 和回放逻辑；Word 回转从实际文档结构重建，并修复 Word 保存后的语义 XML 兼容问题。请自行保留源文件。
- Markdown 扩展按传入识别、生成使用分别设置，默认关闭：Structural Tables、Number Suite 题注与交叉引用、H7–H9、类型化脚注/尾注；提供 Obsidian 预设，关闭时使用普通 Markdown 并提示表达损失。
- Markdown 转文档/电子表格以及其他格式转 Markdown，一律在所选父目录内生成结果文件夹。目录与主文件使用原文件名、统一时间戳和本次传入格式；CSV 工作表名位于时间戳之前，公文附件使用统一的“附件”子目录及文件名。
- 输出保持完整目录和资源链接；保护清理后重名的工作表、原始来源身份、可选审计清单与整组结果的原子发布。
- 单文件模式只保留当前输入，拖入、添加、重复打开和 Assistant 传入共用同一规则；批量切回单文件时确认保留项。运行中禁止替换输入，移除内部进程接收提示。
- 统一主题卡片标题及边框、按钮尺寸和间距；执行按钮铺满卡片并显示目标格式或实际批量范围。简化模板区和批量列表，改善深浅主题、特大字号、长标签及窄窗口布局。
- 保留拖拽区空状态的金字塔格式排列；窄窗口自适应缩进和换行高度，提示图标与文字空间不足时上下排列。
- 结果卡片用状态作标题，单文件显示实际主输出及定位图标，多个结果显示数量胶囊；批量在各条目定位输出，成功、跳过和失败图标提供对应快捷操作。启动失败会清除上一次输出入口。
- 活动记录使用可点击的胶囊入口，失败时显示警告色；统一窗口支持搜索、状态/操作筛选、排序、详情、复制和输入/输出定位。Windows 定位文件可正确处理中文、空格及逗号。
- 14 页设置按传入、内容处理、转换软件和保存流程重排；输入页采用“传入文本、传入文档、传入表格、传入图片、传入版式文件”等名称。复选框左置，字段与软件优先级列表对齐，避免滚轮误改数值。
- 校对编辑器使用清晰的规则名称，支持带校验预览的 TOML 导入、合并或替换和完整导出；保存保护并发修改及注释。共享 OCR 语言和模板填充分隔符有独立配置，文档 YAML 保留。
- PDF、图片及表格合并入口只在批量模式显示，并要求足够数量的匹配文件；单文件 PDF 保留拆分，改善页码范围输入和禁用原因说明。
- CLI 传入或生成 Markdown 的转换改用 `--output-dir` 选择父目录；原精确 `--output` 用于其他单文件转换。DocWen Assistant 2.4 使用目录发布；OpenClaw 2.0.0 尚不支持新的 MD→CSV 资源主输出与配套布局清单关系。

- Updated Mistune to 3.3.3 to fix the known nested-emphasis crash risk (CVE-2026-76098).
- Remove original-Markdown sidecars and replay. Rebuild reverse conversions from the actual Word structure, including documents reserialized by Word; keep your source files separately.
- Control Markdown extensions independently for input and output, off by default: Structural Tables, Number Suite captions and references, H7–H9, and typed footnotes/endnotes. Obsidian presets are available; ordinary Markdown output reports representation loss.
- Always publish a result folder for conversions from or to Markdown, including single-output document and spreadsheet exports. Folder and main-file names share the source name, timestamp and current input format; CSV sheet names precede the timestamp and official-document attachments use one consistent attachment directory.
- Preserve complete output trees and resource links, disambiguate sanitized sheet names, retain true source identity and publish optional audit manifests atomically with the results.
- Apply the same single-file selection rule to drag-and-drop, file picking, reopening and Assistant input. Confirm the retained file when leaving batch mode, protect running tasks and remove internal process-receipt notices.
- Unify themed card headers and borders, control geometry, spacing and full-width execution buttons. Simplify templates and batch lists, with improved dark themes, extra-large fonts, long labels and narrow windows.
- Preserve the empty drop area's pyramid format overview, adapting insets and row heights at narrow widths and stacking the prompt artwork when space is limited.
- Show semantic task states, actual primary output names, location icons and multiple-output counts. Batch rows expose their own results and status actions; failed starts clear stale output actions.
- Open the searchable, filterable and sortable activity window from a clearly clickable pill with failure colouring. Keep details, copying and file locations together; Windows file selection supports Unicode, spaces and commas.
- Reorganize all 14 settings pages by input, content, converter and saving responsibilities. Align fields and priority lists, place checkboxes before labels and prevent accidental value changes while scrolling.
- Rename proofreading editors clearly and support validated TOML import previews, merge or replacement, and complete export with comment and concurrent-edit protection. Separate shared OCR language and template-list separators without changing document YAML.
- Show PDF, image and spreadsheet merge actions only in batch mode, with an adequate matching-file count. Retain single-file PDF splitting and clarify page ranges and disabled actions.
- CLI conversions from or to Markdown now select a parent with `--output-dir`; exact `--output` remains for other single-file conversions. DocWen Assistant 2.4 publishes whole directories. OpenClaw 2.0.0 does not yet accept the new MD-to-CSV primary-resource/layout-manifest relationship.

## 0.9.1 (2026-08-30)

- 改进紧凑控件的几何布局，并增加 Structural Tables Markdown 互操作支持。
- 将 Figure、Table、Equation、Code 题注编号与具体载体类型解耦，支持跨类型题注载体。
- 增加经认证的 DOCX 往返 sidecar，使规范 Markdown 语义能够安全恢复，并记录 Obsidian 互操作合同。
- 发布后的治理维护改用 GitHub REST `immutable: true` 字段复核不可变 Release，避免依赖已移除的 GraphQL 字段，并为普通 CI 增加手动恢复入口。

- Improved compact control geometry and added Structural Tables Markdown interoperability.
- Decoupled Figure, Table, Equation, and Code caption numbering from carrier types so cross-type carriers remain representable.
- Added an authenticated DOCX round-trip sidecar for safe canonical-Markdown restoration and documented the Obsidian interoperability contract.
- Post-release governance now verifies immutable Releases through the GitHub REST `immutable: true` field instead of the removed GraphQL field and adds a manual recovery trigger for ordinary CI.

## 0.9.0 (2026-08-26)

### 破坏性变化（中文）

- CLI JSON 展示协议升级为 protocol 3；它独立于新的 Machine Protocol v1。旧命令、别名、flag 和 protocol 2 输出不再兼容。
  Markdown 目标只接受精确标识 `md`；`markdown` 不再重写。
- 顶层命令统一为 `info`、`inspect`、`doctor`、`resources`、`schema`、`convert`、`validate`、
  `number`、`merge`、`split`、`batch`、`gui`、`config`；其中编号入口为 `number markdown`，
  GUI 控制入口为 `gui open|activate|status`。
- JSON 输出采用严格 typed envelope、稳定错误码和退出码；stdout 只输出机器结果，诊断进入 stderr。
- 新增 `docwen.machine.v1`、`docwen.artifact_bundle.v2` 与 `docwen.proofread_report.v2` 正式契约；不接受旧 Bundle 或旧校对报告形状。
- Windows 与 Ubuntu 正式附件改用双干净构建逐字节比较、固定资产清单、证明和不可变 Release 读回校验；只有明确的 HTTP 404 才允许创建 Release，并在发布前后重验精确数字标签。
- GUI control 收敛为本机受控 runtime/control 边界，删除旧文件 IPC、PID 探测和双入口实现。
- CLI、GUI 与应用服务共享同一执行链；拆分请求构造、执行、展示和路径策略所有权。
- 明确移除 0.8 的 Python 导入面：`OfficeSoftwareNotFoundError`、`docwen.cli.api` 和
  `docwen.converter.docx.to_md.shared.docx_utils` 不再提供兼容 shim。Python 集成应迁移到当前
  `docwen_cli`/公开 protocol 3 边界与 typed outcomes（`dependency_missing`、`conversion_failed`、
  `operation_cancelled`），不再直接导入旧内部模块。
- Windows 打包 CLI 与源码 CLI 使用同一 fixture 验证；DocWen Assistant 2.0 和 OpenClaw 2.0
  已分别通过针对不可变 DocWen 0.9.0 Release 的组合发布门禁。
- 脚注/尾注 Markdown 合同统一为 `[^id]`、`[^footnote:id]` 与 `[^endnote:id]`；已废弃的
  `[^endnote-id]` 输入会被拒绝。两类注释按首次引用独立编号，缺失、重复或规范化冲突安全失败。

从 `0.8.x` 升级时，请更新所有 CLI 脚本和集成；不存在旧命令兼容层。正式附件、支持平台、
代码签名和已知边界以 `0.9.0` Release notes 为准。

### 其他变化（中文）

- 采用新的 DocWen 品牌图标：双文档与双向转换箭头、小型 60° 镜像折角；SVG 是唯一设计源，
  Windows ICO 与跨平台 PNG 由仓库脚本确定性生成并接受一致性检查。

### Breaking changes (English)

- The CLI JSON presentation protocol is now protocol 3 and is distinct from Machine Protocol v1. Legacy commands, aliases, flags, and protocol 2
  output are not supported. The Markdown target accepts only the exact `md` identifier; `markdown`
  is not rewritten.
- The canonical top-level commands are `info`, `inspect`, `doctor`, `resources`, `schema`, `convert`,
  `validate`, `number`, `merge`, `split`, `batch`, `gui`, and `config`. Numbering is exposed through
  `number markdown`; GUI control is exposed through `gui open|activate|status`.
- JSON mode uses a strict typed envelope with stable error and exit codes. Stdout is reserved for the
  machine result; diagnostics go to stderr.
- The formal contracts now include `docwen.machine.v1`, `docwen.artifact_bundle.v2`, and
  `docwen.proofread_report.v2`; old Bundle and proofread-report shapes are rejected.
- Windows and Ubuntu release assets use two byte-compared clean builds, a fixed asset inventory,
  provenance attestations, and immutable Release readback. Only an explicit HTTP 404 permits Release
  creation, and the exact numeric tag is revalidated immediately before and after publication.
- GUI control now uses one bounded local runtime/control boundary. Legacy file IPC, PID probing, and
  dual entry paths were removed.
- CLI, GUI, and application services share one execution path with explicit ownership for request
  construction, execution, presentation, and path policy.
- The 0.8 Python import surfaces `OfficeSoftwareNotFoundError`, `docwen.cli.api`, and
  `docwen.converter.docx.to_md.shared.docx_utils` were removed without compatibility shims. Python
  integrations must migrate to the current `docwen_cli`/public protocol 3 boundary and typed outcomes
  (`dependency_missing`, `conversion_failed`, and `operation_cancelled`) instead of importing legacy
  internal modules.
- Source and packaged CLIs use the same contract fixtures. DocWen Assistant 2.0 and OpenClaw 2.0
  each passed their combination release gates against the immutable DocWen 0.9.0 Release.
- Markdown notes now use `[^id]` or `[^footnote:id]` for footnotes and `[^endnote:id]` for endnotes;
  the retired `[^endnote-id]` input is rejected. Each note domain numbers by first reference and
  fails closed on missing, duplicate, or normalized-collision definitions.

Update all CLI scripts and integrations when upgrading from `0.8.x`; no legacy command compatibility
layer is provided. The final artifacts, supported platforms, code-signing status, and known boundaries
are listed in the `0.9.0` Release notes.

### Other changes (English)

- Adopted a new DocWen brand icon with two documents, bidirectional conversion arrows, and a small
  mirrored 60-degree fold. The SVG is the sole design source; the Windows ICO and cross-platform PNG
  are generated deterministically and checked for drift.

## v0.8.5 (2026-03-20)

### 更新日志（中文）

- 新增"一键还原设置"功能：设置对话框新增按选项卡或整体恢复默认值的按钮
- CLI 新增 `settings reset` 子命令，支持 `--tab`、`--yes`、`--json` 参数
- 修复 Windows CLI 中文输出乱码问题

### Changelog (English)

- Added one-click settings reset: new buttons in the settings dialog to reset the current tab or all settings to defaults.
- Added CLI `settings reset` subcommand with `--tab`, `--yes`, and `--json` support.
- Fixed garbled output in Windows CLI (UTF-8 encoding).

## v0.8.4 (2026-03-19)

### 更新日志（中文）

- 修复校对模块 `has_non_text_content()` 的 xpath 调用兼容性，避免所有段落误走降级路径
- 新增批注锚点分析报告工具（`anchor_report`），支持跨段/未闭合锚点检测与多语言脱敏
- 新增"标题+正文合并模式"设置，支持三种行为：有标点才合并（默认）、紧邻正文就合并、永不合并
- 修正 README 中对标题+正文合并行为的错误描述
- macOS 跨平台支持：LibreOffice 路径自动查找（适配 macOS `.app` 安装）、Release CI 补充 python-tk 安装、README 补充 macOS/Linux GUI 使用说明
- 公共 API 分层重构：各域新增 `api.py` 入口层，tests/tools 统一通过公开 API 访问，消除 reportPrivateUsage 告警
- ConfigManager 去除单例代理，改为普通类 + 模块级实例，提取 `deep_merge_dicts()` 为模块级函数
- `tools/qa.py` 新增私有符号边界扫描（AST 级别，检测 tests/tools 是否直接访问 `_xxx`）
- 新增 `docs/specs/public-api-boundaries.md` 规范文档

### Changelog (English)

- Fixed proofreading `has_non_text_content()` xpath call compatibility with python-docx, preventing all paragraphs from falling through to the degraded path.
- Added comment anchor analysis report tool (`anchor_report`) with cross-paragraph/unclosed anchor detection and multilingual redaction.
- Added `heading_merge_mode` setting for MD-to-DOCX conversion with three options: merge only when heading ends with punctuation (default), always merge when adjacent, or never merge.
- Fixed incorrect README description of heading+body merge behavior.
- macOS cross-platform: auto-locate LibreOffice soffice in macOS .app paths; fixed python-tk in CI; updated READMEs with macOS and Linux GUI notes.
- Public API layer refactor: added `api.py` entry point per domain; tests/tools now import only public APIs, eliminating reportPrivateUsage noise.
- ConfigManager: removed singleton proxy, converted to plain class with module-level instance; extracted `deep_merge_dicts()` as module-level function.
- `tools/qa.py`: added AST-based private symbol boundary scan for tests/tools directories.
- Added `docs/specs/public-api-boundaries.md` coding convention document.

## v0.8.3 (2026-03-15)

### 更新日志（中文）

- 修复 Release CI：Windows CLI 部署目录生成；Linux tar 校验 Broken pipe 假失败
- 构建去重：减少 Windows GUI/CLI 构建产物重复，降低包体积
- 日志系统增强：文件日志创建失败时自动重试并回退到临时目录
- 修复 Linux/macOS 窗口图标（改用 `iconphoto` + PNG）
- Release CI 新增 Linux GUI 发布产物，构建结构与 Windows 对称

### Changelog (English)

- Fixed Release CI: Windows CLI deploy dir generation; Linux tar verification false failure (Broken pipe).
- Build deduplication: reduced duplicate resources in Windows GUI/CLI outputs and shrank release size.
- Logging improvements: file logging retries on failure and falls back to a temp directory.
- Fixed Linux/macOS window icon (switched to `iconphoto` + PNG).
- Added Linux GUI release artifact; Linux build structure now mirrors Windows.

## v0.8.2 (2026-03-13)

### 更新日志（中文）

- 新增字段注册表与公文字段处理器，支持 YAML 处理器/占位符规则/特殊处理器的注册式管理
- 补充 OpenClaw 配套集成说明（CLI wrapper / Plugin + Skill）
- 新增 GitHub Actions CI/CD（release 自动构建 + tests lint/typecheck/pytest）
- 版本号迁移至纯 SemVer 格式

### Changelog (English)

- Added field registry and gongwen field processors with registration-based management for YAML processors, placeholder rules and special handlers.
- Added OpenClaw companion integration docs (CLI wrapper / Plugin + Skill).
- Added GitHub Actions CI/CD (release asset builds + tests with lint/typecheck/pytest).
- Migrated version numbering to pure SemVer format.

## v0.8.1 (2026-03-06)

### 更新日志（中文）

- 扩展 service 层，新增批量并发、错误注册表与统一转换请求模型
- 新增 CLI JSON 输出规范与 doctor 环境诊断命令
- 重构策略加载为显式注册表 + 按需加载
- 优化高 DPI 适配与 GUI 导出设置
- 移除试用期检查，统一结构化错误码体系
- 修复图片、版式文件、MD↔DOCX/XLSX 等大量转换 bug
- 大幅提升单元测试覆盖率（新增 100+ 测试文件）

### Changelog (English)

- Expanded service layer with batch concurrency, error registry and unified conversion request models.
- Added CLI JSON output schema and doctor diagnostics command.
- Refactored strategy loading to explicit registry + on-demand imports.
- Improved high-DPI adaptation and GUI export settings.
- Removed trial expiration check; unified structured error code system.
- Fixed numerous conversion bugs across image, layout, MD↔DOCX/XLSX, etc.
- Significantly expanded unit test coverage (100+ new test files).

## v0.7.0 (2025-02-06)

### 更新日志（中文）

- 修复校对规则与跳过逻辑，优化校对选项联动
- 增强表格样式注入与对齐，新增图片样式支持
- 优化 Emoji 和换行符处理
- 完善多语言翻译文件，新增 locale 验证器
- 修复模板选择与图片路径查找
- 优化 GUI 设置面板与界面交互
- 大幅提升单元测试覆盖率
- README 重构并添加界面截图

### Changelog (English)

- Fixed proofreading rules and skip logic, improved option linkage.
- Enhanced table style injection and alignment, added image style support.
- Improved Emoji and line break handling.
- Completed multilingual translation files, added locale validator.
- Fixed template selection and image path lookup.
- Optimized GUI settings panel and interface interaction.
- Significantly improved unit test coverage.
- Restructured README and added UI screenshots.

## v0.6.0 (2025-01-20)

### 更新日志（中文）

- 完整的国际化支持（GUI 和 CLI 支持 11 种语言）
- 使用 RapidOCR 替代 PaddleOCR，提升兼容性
- 新增多语言 Word/Excel 模板
- 模板样式自动检测与注入
- 其他优化和修复

### Changelog (English)

- Full internationalization support (GUI and CLI support 11 languages).
- Replaced PaddleOCR with RapidOCR for better compatibility.
- Added multilingual Word/Excel templates.
- Automatic template style detection and injection.
- Other optimizations and fixes.

## v0.5.1 (2025-01-01)

### 更新日志（中文）

- 新增数学公式双向转换（Word OMML ↔ Markdown LaTeX）
- 新增脚注/尾注双向转换
- 新增代码、引用等字符和段落样式
- 增强列表处理（多级嵌套、自动编号）
- 增强表格功能（样式检测/注入、三线表等）
- 优化小标题序号清理和添加
- 改进界面交互和设置联动

### Changelog (English)

- Added bidirectional math formula conversion (Word OMML ↔ Markdown LaTeX).
- Added bidirectional footnote/endnote conversion.
- Added character and paragraph styles for code, quotes, etc.
- Enhanced list processing (multi-level nesting, automatic numbering).
- Enhanced table functions (style detection/injection, three-line tables, etc.).
- Optimized cleaning and adding of subheading numbers.
- Improved interface interaction and settings linkage.

## v0.4.1 (2024-12-05)

### 更新日志（中文）

- 重构命令行界面，提升用户体验
- 添加对非公文文档转换的支持
- 实现更多选项配置化

### Changelog (English)

- Refactored CLI to improve user experience.
- Added support for more document types.
- Implemented more configurable options.
