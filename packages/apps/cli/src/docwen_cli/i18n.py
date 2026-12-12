"""CLI i18n adapter with inline fallbacks and an optional runtime bridge."""

from __future__ import annotations

from typing import Any

# ── Optional runtime i18n bridge ───────────────────────────────────

_runtime_i18n: Any = None  # I18nManager | None


def _try_runtime_i18n() -> Any:
    """Attempt to create an ``I18nManager`` from the runtime package.

    Falls back to ``None`` when the runtime (or its locale directory) is
    not available so that callers degrade gracefully.
    """
    try:
        from docwen_runtime.i18n import I18nManager
        from docwen_runtime.resources.registry import ResourceRegistry

        locales_dir = ResourceRegistry.default().locales_dir()
        return I18nManager(locales_dir)
    except Exception:
        return None


# Lazy-init singleton.
def _get_runtime_i18n() -> Any:
    global _runtime_i18n
    if _runtime_i18n is None:
        _runtime_i18n = _try_runtime_i18n()
    return _runtime_i18n


# ── Inline translation tables ─────────────────────────────────────

_DEFAULT_LOCALE = "zh_CN"
_current_locale = _DEFAULT_LOCALE

# Key → locale → translation
_TRANSLATIONS: dict[str, dict[str, str]] = {
    "common.app_name": {
        "zh_CN": "DocWen · 博文简记",
        "zh_TW": "DocWen · 博文簡記",
        "en_US": "DocWen",
    },
    # CLI description
    "cli.description": {
        "zh_CN": "DocWen · 博文简记命令行工具，可在本机转换文档、表格、图片和版式文件。",
        "zh_TW": "DocWen · 博文簡記命令列工具，可在本機轉換文件、試算表、圖片和固定版面檔案。",
        "en_US": "DocWen — Document conversion tool",
    },
    "cli.example": {
        "zh_CN": "示例",
        "en_US": "Example",
    },
    # Actions
    "cli.actions.convert": {
        "zh_CN": "转换单个文件并指定输出位置。",
        "en_US": "Convert one file to an explicit destination.",
    },
    "cli.actions.validate": {
        "zh_CN": "校对 DOCX、Markdown 或旧版 Word 文件，保留原文。",
        "en_US": "Check DOCX, Markdown or legacy Word files without modifying them.",
    },
    # Help texts
    "cli.help.files": {
        "zh_CN": "输入文件路径（支持通配符）",
        "en_US": "Input file paths (supports glob patterns)",
    },
    "cli.help.template": {
        "zh_CN": "模板资源 ID（来自 resources list templates）；请使用返回的 ID，不要填写显示名称、文件名或路径",
        "en_US": "Template resource ID from resources list templates; use the returned ID instead of a display name, filename, or path",
    },
    "cli.help.dry_run": {
        "zh_CN": "仅检查，不生成输出。",
        "en_US": "Validate without creating output.",
    },
    "cli.help.lang": {
        "zh_CN": "选择已提供翻译的命令行提示及受支持任务的输出语言；不会翻译文档正文。OCR 设为 auto 时，也按此语言选择识别模型。",
        "zh_TW": "選擇已提供翻譯的命令列提示及支援此選項之任務的輸出語言；不會翻譯文件本文。OCR 設為 auto 時，也依此語言選擇辨識模型。",
        "en_US": "Choose the language for translated CLI messages and supported task output. Does not translate document text. OCR in auto mode also uses this choice to select a recognition model.",
        "de_DE": "Sprache für übersetzte CLI-Meldungen und unterstützte Aufgabenausgaben wählen. Übersetzt keinen Dokumenttext. OCR verwendet diese Auswahl im Modus auto auch zur Wahl des Erkennungsmodells.",
        "es_ES": "Elige el idioma de los mensajes traducidos de la CLI y de la salida de las tareas compatibles. No traduce el texto del documento. El OCR en modo auto también usa esta elección para seleccionar el modelo de reconocimiento.",
        "fr_FR": "Choisit la langue des messages traduits de la CLI et des résultats des tâches compatibles. Ne traduit pas le texte du document. En mode auto, l’OCR utilise aussi ce choix pour sélectionner le modèle de reconnaissance.",
        "ja_JP": "翻訳済みの CLI メッセージと、対応する処理の出力に使う言語を選びます。文書本文は翻訳しません。OCR が auto の場合は、この言語を基に認識モデルも選びます。",
        "ko_KR": "번역이 제공되는 CLI 메시지와 지원되는 작업 출력의 언어를 선택합니다. 문서 본문은 번역하지 않습니다. OCR이 auto 모드이면 이 언어를 기준으로 인식 모델도 선택합니다.",
        "pt_BR": "Escolhe o idioma das mensagens traduzidas da CLI e da saída das tarefas compatíveis. Não traduz o texto do documento. O OCR no modo auto também usa essa escolha para selecionar o modelo de reconhecimento.",
        "ru_RU": "Выбор языка переведённых сообщений CLI и результатов задач, поддерживающих этот параметр. Не переводит текст документа. В режиме auto OCR также использует этот выбор для подбора модели распознавания.",
        "vi_VN": "Chọn ngôn ngữ cho các thông báo CLI đã được dịch và đầu ra của những tác vụ có hỗ trợ. Không dịch nội dung tài liệu. Khi ở chế độ auto, OCR cũng dùng lựa chọn này để chọn mô hình nhận dạng.",
        "ar_SA": "اختر لغة رسائل سطر الأوامر المترجمة ونتائج المهام التي تدعم هذا الخيار. لا يترجم نص المستند. في وضع auto، يستخدم OCR هذا الاختيار أيضًا لتحديد نموذج التعرّف.",
    },
    "cli.help.json": {
        "zh_CN": "输出一份协议 3 JSON 文档。",
        "en_US": "Produce one protocol 3 JSON document.",
    },
    "cli.help.quiet": {
        "zh_CN": "精简输出，隐藏进度。",
        "en_US": "Minimize output and hide progress.",
    },
    "cli.help.verbose": {
        "zh_CN": "显示每个文件的进度。",
        "en_US": "Show per-file progress.",
    },
    "cli.help.timing": {
        "zh_CN": "在 JSON 中包含每个文件的耗时。",
        "en_US": "Include per-file timing in JSON output.",
    },
    "cli.help.continue_on_error": {
        "zh_CN": "出错后继续处理其余文件。",
        "en_US": "Continue processing other files after errors.",
    },
    "cli.help.jobs": {
        "zh_CN": "并发任务数（1-32，默认 1）。",
        "en_US": "Parallel jobs (1-32, default: 1).",
    },
    "cli.help.inspect": {
        "zh_CN": "检查文件实际类型、格式和可用操作",
        "en_US": "Inspect the file type, format, and available operations",
    },
    "cli.help.schema": {
        "zh_CN": "从当前解析器导出命令架构。",
        "en_US": "Export a command schema from the active parser.",
    },
    "cli.help.doctor": {
        "zh_CN": "环境诊断",
        "zh_TW": "環境診斷",
        "en_US": "Environment diagnostics",
    },
    "cli.help.settings": {
        "zh_CN": "设置管理",
        "en_US": "Settings management",
    },
    "cli.help.settings_reset": {
        "zh_CN": "还原设置为默认值",
        "en_US": "Reset settings to defaults",
    },
    # Messages
    "cli.messages.error_prefix": {
        "zh_CN": "错误",
        "en_US": "Error",
    },
    "cli.messages.error_file_not_found": {
        "zh_CN": "未找到有效文件",
        "en_US": "No valid files found",
    },
    "cli.messages.error_no_valid_files": {
        "zh_CN": "所有文件均无效或格式不支持",
        "en_US": "All files are invalid or unsupported",
    },
    "cli.messages.warning_invalid_files": {
        "zh_CN": "检测到 {count} 个无效文件",
        "en_US": "Detected {count} invalid file(s)",
    },
    "cli.messages.program_interrupted": {
        "zh_CN": "程序已被用户中断",
        "en_US": "Program interrupted by user",
    },
    # Config reset messages are duplicated here intentionally.  Locale TOML
    # files provide the full 12-locale catalogue; this table is the documented
    # zh/en fallback when the runtime package or locale directory is missing.
    "cli.messages.invalid_tab": {
        "zh_CN": "未知设置选项卡：{tab}",
        "en_US": "Unknown settings tab: {tab}",
    },
    "settings.reset.success": {
        "zh_CN": "所有设置已还原为默认值",
        "en_US": "All settings have been reset to defaults",
    },
    "settings.reset.tab_success": {
        "zh_CN": "「{tab_name}」选项卡设置已还原为默认值",
        "en_US": '"{tab_name}" tab settings have been reset to defaults',
    },
    "settings.reset.failed": {
        "zh_CN": "设置还原失败，请查看日志",
        "en_US": "Failed to reset settings. Please check the logs.",
    },
    "cli.help.timeout": {
        "zh_CN": "总时限（秒，1-1800，默认 {seconds}）",
        "en_US": "Total deadline in seconds (1-1800, default: {seconds}).",
    },
    "cli.help.detected_format": {
        "zh_CN": "扩展名与内容不符时，允许按高置信度检测出的格式处理。",
        "en_US": "Use the format detected with high confidence when content conflicts with the filename extension.",
    },
    "cli.help.overwrite": {
        "zh_CN": "允许替换单个输出文件，不能覆盖结果目录。",
        "en_US": "Replace an individual output file. Result directories cannot be overwritten.",
    },
    "cli.help.proofread": {
        "zh_CN": "在交付前校对临时 DOCX。目标格式为 {targets}。",
        "en_US": "Proofread the private DOCX before delivery. Targets: {targets}.",
    },
    "cli.help.checks": {
        "zh_CN": "选择 --proofread 校对项，省略时使用配置中的默认项。",
        "en_US": "Select checks for --proofread. Defaults to the configured checks.",
    },
    "cli.help.tables": {
        "zh_CN": "使用 OCR 识别表格结构，--no-recognize-tables 仅保留纯文本。",
        "en_US": "Recognize table structure with OCR. --no-recognize-tables keeps plain text.",
    },
    "cli.help.output_file": {
        "zh_CN": "指定单个非 Markdown 结果的完整文件路径。",
        "en_US": "Exact output path for one non-Markdown file.",
    },
    "cli.help.output_dir": {
        "zh_CN": "输出父目录。Markdown 或多文件结果必填。",
        "en_US": "Parent directory required for Markdown or multiple output files.",
    },
    "cli.help.scheme": {
        "zh_CN": "--operation add 的编号方案（默认 hierarchical_standard）。",
        "en_US": "Numbering scheme for --operation add (default: hierarchical_standard).",
    },
    "cli.help.operation": {
        "zh_CN": "添加或移除标题编号。",
        "en_US": "Add or remove heading numbering.",
    },
    "cli.help.version": {
        "zh_CN": "显示 DocWen 和 CLI 协议版本。",
        "en_US": "Show DocWen and CLI protocol versions.",
    },
    "cli.result.success": {
        "zh_CN": "转换成功",
        "en_US": "Conversion succeeded",
    },
    "cli.result.failed": {
        "zh_CN": "转换失败",
        "en_US": "Conversion failed",
    },
    "cli.result.retained": {
        "zh_CN": "已保留",
        "en_US": "Retained",
    },
    "cli.result.warning": {
        "zh_CN": "警告",
        "en_US": "Warning",
    },
    "cli.result.summary": {
        "zh_CN": "总计: {total} 文件  |  成功: {success}  |  失败: {failed}",
        "en_US": "Files: {total}  |  Succeeded: {success}  |  Failed: {failed}",
    },
    "cli.result.previous_failure": {
        "zh_CN": "批次中已有文件处理失败，未启动此任务。",
        "en_US": "Not started because an earlier batch item failed.",
    },
    "cli.result.timeout": {
        "zh_CN": "批处理已超时，未启动此任务。",
        "en_US": "Not started because the batch deadline expired.",
    },
    "cli.result.interrupted": {
        "zh_CN": "批处理已中断，未启动此任务。",
        "en_US": "Not started because the batch was interrupted.",
    },
    "cli.result.unconfirmed": {
        "zh_CN": "已请求取消，等待超时，无法确认任务是否结束。",
        "en_US": "Cancellation requested. The wait expired before completion could be confirmed.",
    },
    "cli.result.placement": {
        "zh_CN": "已保存 {placed}/{total} 个文件到 {directory}",
        "en_US": "Saved {placed} of {total} files to {directory}",
    },
    "cli.actions.number": {
        "zh_CN": "调整文档编号。",
        "en_US": "Normalize document numbering.",
    },
    "cli.actions.merge": {
        "zh_CN": "合并多个文件。",
        "en_US": "Merge multiple inputs into one output.",
    },
    "cli.actions.pdf": {
        "zh_CN": "合并 PDF 文件。",
        "en_US": "Merge PDF files.",
    },
    "cli.actions.tables": {
        "zh_CN": "合并电子表格。",
        "en_US": "Merge spreadsheet tables.",
    },
    "cli.actions.images": {
        "zh_CN": "将图片合并为 TIFF。",
        "en_US": "Merge images into a TIFF file.",
    },
    "cli.actions.split": {
        "zh_CN": "拆分文件。",
        "en_US": "Split a file into multiple outputs.",
    },
    "cli.actions.split_pdf": {
        "zh_CN": "拆分所选 PDF 页面。",
        "en_US": "Split selected PDF pages.",
    },
    "cli.actions.batch": {
        "zh_CN": "批量处理多个文件。",
        "en_US": "Process multiple files in a batch.",
    },
    "cli.actions.batch_convert": {
        "zh_CN": "将多个文件转换到同一目录。",
        "en_US": "Convert multiple files to one directory.",
    },
    "cli.actions.batch_validate": {
        "zh_CN": "批量校对 DOCX、Markdown 或旧版 Word 文件。",
        "en_US": "Check multiple DOCX, Markdown or legacy Word files.",
    },
    "info_area.task_progress_detail": {
        "zh_CN": "已完成 {completed}/{total}，失败 {failed}",
        "en_US": "Completed {completed}/{total}, failed {failed}",
    },
    "info_area.task_state_success": {
        "zh_CN": "已完成",
        "en_US": "Completed",
    },
    "cli.messages.format": {
        "zh_CN": "格式",
        "en_US": "Format",
    },
    "cli.messages.category": {
        "zh_CN": "检测类别",
        "en_US": "Detected category",
    },
    "cli.messages.workflow": {
        "zh_CN": "工作流类别",
        "en_US": "Workflow category",
    },
    "cli.messages.admission": {
        "zh_CN": "准入决定",
        "en_US": "Admission decision",
    },
    "cli.messages.candidates": {
        "zh_CN": "路由候选（按顺序）",
        "en_US": "Route candidates in order",
    },
    "cli.messages.fallback": {
        "zh_CN": "类别回退",
        "en_US": "Fallback category",
    },
    "cli.messages.routing": {
        "zh_CN": "路由解析: 执行时由 runtime 确定",
        "en_US": "The route is chosen at runtime.",
    },
    "cli.messages.target": {
        "zh_CN": "目标输出",
        "en_US": "Target output",
    },
    "cli.messages.options": {
        "zh_CN": "有效选项",
        "en_US": "Effective options",
    },
    "cli.messages.action_hint": {
        "zh_CN": "用 {inspect} 查看文件支持的操作，用 {list} 查看优化方案。",
        "en_US": "Use {inspect} for supported operations and {list} for optimizations.",
    },
    "cli.help.info": {
        "zh_CN": "显示产品、协议、平台和功能信息。",
        "en_US": "Show product, protocol, platform and capability information.",
    },
    "cli.help.resources": {
        "zh_CN": "列出或查看 DocWen 资源。",
        "en_US": "List or inspect DocWen resources.",
    },
    "cli.help.gui": {
        "zh_CN": "控制 DocWen 图形界面。",
        "en_US": "Control the DocWen GUI.",
    },
    "cli.help.serve": {
        "zh_CN": "通过标准输入输出运行 DocWen Machine Protocol v2。",
        "en_US": "Run DocWen Machine Protocol v2 over stdio.",
    },
    "cli.help.stdio": {
        "zh_CN": "使用 Content-Length 分帧传输标准输入输出。",
        "en_US": "Use Content-Length framed stdin/stdout transport.",
    },
    "cli.help.managed": {
        "zh_CN": "使用 Windows CLI 作业监控程序。",
        "en_US": "Use the Windows CLI Job supervisor.",
    },
    "cli.help.parent_pid": {
        "zh_CN": "调用进程退出时终止受管工作进程。",
        "en_US": "Stop the managed worker when its caller exits.",
    },
    "cli.help.confirm_reset": {
        "zh_CN": "确认重置，原设置将丢失。",
        "en_US": "Confirm reset. Existing settings will be lost.",
    },
    "cli.help.show_help": {
        "zh_CN": "显示帮助并退出。",
        "en_US": "Show this help message and exit.",
    },
    "cli.help.positional": {
        "zh_CN": "位置参数",
        "en_US": "Positional arguments",
    },
    "cli.help.options": {
        "zh_CN": "选项",
        "en_US": "Options",
    },
    "cli.messages.file": {
        "zh_CN": "文件",
        "en_US": "File",
    },
    "cli.messages.declared_category": {
        "zh_CN": "扩展名类别",
        "en_US": "Extension category",
    },
    "cli.messages.declared_format": {
        "zh_CN": "扩展名格式",
        "en_US": "Extension format",
    },
    "cli.messages.actual_category": {
        "zh_CN": "实际类别",
        "en_US": "Actual category",
    },
    "cli.messages.actual_format": {
        "zh_CN": "实际格式",
        "en_US": "Actual format",
    },
    "cli.messages.method": {
        "zh_CN": "检测方式",
        "en_US": "Detection method",
    },
    "cli.messages.confidence": {
        "zh_CN": "置信度",
        "en_US": "Confidence",
    },
    "cli.messages.relation": {
        "zh_CN": "格式关系",
        "en_US": "Format relationship",
    },
    "cli.messages.blocked": {
        "zh_CN": "阻断原因",
        "en_US": "Reason blocked",
    },
    "cli.messages.discovery_failed": {
        "zh_CN": "操作发现不可用",
        "en_US": "Cannot list actions",
    },
    "cli.messages.supported": {
        "zh_CN": "支持的操作",
        "en_US": "Supported actions",
    },
    "cli.messages.no_file": {
        "zh_CN": "未指定文件",
        "en_US": "No file specified",
    },
    "cli.messages.missing_file": {
        "zh_CN": "文件不存在",
        "en_US": "File not found",
    },
    "cli.messages.read_error": {
        "zh_CN": "无法读取文件",
        "en_US": "Cannot read file",
    },
    "cli.messages.protocol": {
        "zh_CN": "CLI 协议",
        "en_US": "CLI protocol",
    },
    "cli.messages.platform": {
        "zh_CN": "平台",
        "en_US": "Platform",
    },
    "cli.messages.unavailable": {
        "zh_CN": "不可用",
        "en_US": "Unavailable",
    },
    "cli.messages.running": {
        "zh_CN": "运行中",
        "en_US": "running",
    },
    "cli.messages.stopped": {
        "zh_CN": "已停止",
        "en_US": "stopped",
    },
    "cli.messages.accepted": {
        "zh_CN": "请求已受理",
        "en_US": "accepted",
    },
    "cli.messages.resource_missing": {
        "zh_CN": "未找到资源",
        "en_US": "Resource not found",
    },
    "cli.messages.unknown_command": {
        "zh_CN": "未知命令路径",
        "en_US": "Unknown command path",
    },
    "cli.messages.configuration": {
        "zh_CN": "配置",
        "en_US": "Configuration",
    },
    "cli.messages.config_unavailable": {
        "zh_CN": "配置服务不可用。",
        "en_US": "Configuration service unavailable.",
    },
    "cli.messages.available": {
        "zh_CN": "{count}/{total} 可用",
        "en_US": "{count}/{total} available",
    },
    "cli.messages.capabilities": {
        "zh_CN": "运行时能力",
        "en_US": "Runtime capabilities",
    },
    "cli.messages.checks": {
        "zh_CN": "基础检查",
        "en_US": "Basic checks",
    },
    "cli.messages.checks_ok": {
        "zh_CN": "基础检查通过",
        "en_US": "Basic checks passed",
    },
    "cli.messages.checks_failed": {
        "zh_CN": "基础检查失败",
        "en_US": "Basic checks failed",
    },
    "cli.messages.guard": {
        "zh_CN": "第三方依赖出站保护",
        "en_US": "Dependency egress guard",
    },
    "cli.messages.external": {
        "zh_CN": "外部进程",
        "en_US": "External processes",
    },
    "cli.messages.routes": {
        "zh_CN": "路由",
        "en_US": "Routes",
    },
    "cli.messages.unsupported": {
        "zh_CN": "完全不可用的输入",
        "en_US": "Inputs with no available routes",
    },
    "cli.messages.temp_dir": {
        "zh_CN": "临时目录",
        "en_US": "Temporary directory",
    },
    "cli.messages.runtime_dir": {
        "zh_CN": "运行时工作目录",
        "en_US": "Runtime work directory",
    },
    "cli.messages.output_dir": {
        "zh_CN": "所选输出目录",
        "en_US": "Selected output directory",
    },
    "cli.messages.internal_error": {
        "zh_CN": "程序内部出错，请查看本地日志。",
        "en_US": "Internal error. Check the local logs.",
    },
    "cli.messages.initialization": {
        "zh_CN": "初始化失败",
        "en_US": "Initialization failed",
    },
    "cli.messages.gui_unavailable": {
        "zh_CN": "当前命令行无法控制图形界面。",
        "en_US": "GUI control is unavailable in this CLI.",
    },
    "cli.messages.absolute_path": {
        "zh_CN": "请用绝对路径打开文件。",
        "en_US": "Open the file using an absolute path.",
    },
    "cli.help.doctor_output_dir": {
        "zh_CN": "检查所选输出目录能否安全保存文件",
        "en_US": "Check whether the selected output folder supports safe saving",
    },
    "cli.messages.single_dry_run": {
        "zh_CN": "--dry-run 当前仅支持单文件请求。",
        "en_US": "--dry-run requires one input file.",
    },
    "cli.messages.need_input": {
        "zh_CN": "合并前必须通过所有输入文件的检查。",
        "en_US": "All inputs must pass validation before merging.",
    },
    "cli.messages.merge_route": {
        "zh_CN": "输入文件无法使用同一合并方式。",
        "en_US": "The inputs have no common merge route.",
    },
    "cli.messages.scheme_requires_add": {
        "zh_CN": "--scheme 仅适用于 --operation add。",
        "en_US": "--scheme is only valid with --operation add.",
    },
    "cli.messages.md_dir": {
        "zh_CN": "Markdown 转换请使用 --output-dir。",
        "en_US": "Use --output-dir for Markdown conversions.",
    },
    "cli.messages.missing_parent": {
        "zh_CN": "输出父目录不存在",
        "en_US": "Output parent directory does not exist",
    },
    "cli.messages.multiple_inputs": {
        "zh_CN": "多个输入文件请指定输出目录。",
        "en_US": "Use an output directory for multiple inputs.",
    },
    "cli.messages.in_place": {
        "zh_CN": "原地修改编号须明确指定一个 Markdown 文件。",
        "en_US": "In-place numbering requires one explicit Markdown file.",
    },
    "cli.messages.replace_input": {
        "zh_CN": "输出文件不能覆盖输入文件。",
        "en_US": "Output must not replace an input file.",
    },
    "cli.messages.exists": {
        "zh_CN": "输出目标已存在",
        "en_US": "Output target already exists",
    },
    "cli.messages.not_writable": {
        "zh_CN": "目录不可写",
        "en_US": "Cannot write to directory",
    },
    "cli.messages.directory_file": {
        "zh_CN": "输出目录指向了文件",
        "en_US": "Output directory is a file",
    },
    "cli.messages.collision": {
        "zh_CN": "多个输入文件将写入同一目标。",
        "en_US": "Multiple inputs share one output target.",
    },
    "cli.messages.batch_exists": {
        "zh_CN": "部分批处理输出目标已存在。",
        "en_US": "One or more batch output targets already exist.",
    },
    "cli.result.submitted": {
        "zh_CN": "已提交 {count}/{total}",
        "en_US": "Submitted {count}/{total}",
    },
    "cli.result.not_started": {
        "zh_CN": "未开始: {count}",
        "en_US": "Not started: {count}",
    },
    "cli.result.unconfirmed_count": {
        "zh_CN": "取消未确认: {count}",
        "en_US": "Cancellation unconfirmed: {count}",
    },
    "cli.messages.scan_failed": {
        "zh_CN": "目录扫描不完整，无法读取此路径。",
        "en_US": "Directory scan incomplete. Cannot read this path.",
    },
    "cli.messages.not_file": {
        "zh_CN": "不是文件",
        "en_US": "Not a file",
    },
    "cli.messages.blank_path": {
        "zh_CN": "路径不能为空。",
        "en_US": "Path cannot be blank.",
    },
    "common.error": {
        "zh_CN": "错误",
        "en_US": "Error",
    },
}


def init_cli_locale(lang: str | None = None) -> None:
    """Initialize the CLI locale.  Called early, before arg parsing."""
    global _current_locale
    if lang and lang in _AVAILABLE_CODES:
        _current_locale = lang
    # Also sync the runtime i18n instance if available
    runtime = _get_runtime_i18n()
    if runtime is not None:
        runtime.set_locale(_current_locale)


def get_cli_locale() -> str:
    """Return the currently active CLI locale code."""
    return _current_locale


_AVAILABLE_CODES = frozenset(
    {
        "zh_CN",
        "en_US",
        "de_DE",
        "es_ES",
        "fr_FR",
        "ja_JP",
        "ko_KR",
        "pt_BR",
        "ru_RU",
        "vi_VN",
        "zh_TW",
        "ar_SA",
    }
)


def cli_t(key: str, default: str = "", **fmt_kwargs: Any) -> str:
    """Translate *key* to the current locale.

    Tries the runtime ``I18nManager`` first; falls back to the inline
    translation table when the runtime is not available.

    Args:
        key: Translation key (e.g. ``"cli.help.template"``).
        default: Fallback when key or locale is missing.
        **fmt_kwargs: Format values for string interpolation.

    Returns:
        The translated string, or *key* itself if nothing is found.
    """
    # Try runtime i18n first
    runtime = _get_runtime_i18n()
    if runtime is not None:
        result = runtime.t(key, **fmt_kwargs)
        if result != key or default:
            return result

    # Fall back to inline table
    table = _TRANSLATIONS.get(key)
    if table is None:
        return default or key
    text = table.get(_current_locale) or table.get("zh_CN" if _current_locale == "zh_TW" else "en_US")
    if text is None:
        return default or key
    if fmt_kwargs:
        try:
            return text.format(**fmt_kwargs)
        except (KeyError, ValueError):
            return text
    return text
