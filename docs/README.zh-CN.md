# DocWen · 博文简记 文档

[English](README.md)

[English](https://github.com/ZHYX91/docwen/blob/main/README.md) · [简体中文](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.zh-CN.md) · [繁體中文](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.zh-TW.md) · [Deutsch](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.de-DE.md) · [Français](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.fr-FR.md) · [Español](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.es-ES.md) · [Português](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.pt-BR.md) · [Русский](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.ru-RU.md) · [日本語](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.ja-JP.md) · [한국어](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.ko-KR.md) · [Tiếng Việt](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.vi-VN.md) · [العربية](https://github.com/ZHYX91/docwen/blob/main/docs/i18n/README.ar.md)

本索引收录当前行为、支持范围和维护说明。

## 使用指南

- [产品手册](i18n/README.zh-CN.md)
- [概览](overview.zh-CN.md)
- [能力矩阵](capabilities.md)
- [命令行](cli.md)
- [配置](configuration.md)
- [表格汇总](guides/table-merge.zh-CN.md)
- [macOS 首次打开](guides/macos.zh-CN.md)
- [Mermaid 图片](mermaid.md)
- [故障排查](maintenance/troubleshooting.md)

## 开发与发布

- [开发指南](development.zh-CN.md)
- [架构](architecture.md)
- [运行产物](runtime-artifacts.md)
- [外部依赖](external-dependencies.md)
- [测试](testing.md)
- [打包与发布](packaging.md)
- [文档规范](maintenance/docs-style-guide.zh-CN.md)
- [版本记录](../CHANGELOG.md)
- [漏洞报告](../SECURITY.md)

## 规格

- [已拒绝产物的清理](specs/artifact-discard.md)
- [CSV 等分隔文本的导入导出规则](specs/delimited-spreadsheets.md)
- [转换结果的目录结构](specs/document-node-output.md)
- [DOCX 校对批注](specs/docx-proofread-comments.md)
- [样例回归测试](specs/golden-regression-suite.md)
- [图形界面交互](specs/gui-behavior.md)
- [JSON 数据契约](specs/json-contracts.md)
- [Machine Protocol v2 与 Artifact Bundle v3](specs/machine-protocol-v2.md)
- [Markdown 兼容范围](specs/markdown-compatibility.md)
- [离线 OCR 表格识别](specs/ocr-tables.md)
- [按物理页识别与输出文件关联](specs/physical-page-ocr.md)
- [插件清单](specs/plugin-manifest.md)
- [公开 API 的支持边界](specs/public-api-boundaries.md)
- [转换路径与操作](specs/routes-and-actions.md)
- [结构化编号的解析与导出](specs/structured-numbering-phases.md)
- [界面语言与任务输出语言](specs/task-language.md)
- [模板与样式](specs/templates-and-styles.md)
- [用户配置和数据目录](specs/user-profile.md)
- [网页归档与 HTML 图片引用](specs/web-archives.md)

> 使用已解析编号方案导出时，不会再解析手写标题前缀。该接口会拒绝 `remove_numbering`、`add_numbering` 和 `numbering_scheme`，并通过专项测试验证这一约束。

## 设计决策

- [将每行文本作为 Word 段落](architecture/decisions/each-line-paragraph.md)
- [将 Markdown 内嵌 HTML 导出到 DOCX](architecture/decisions/html-block-text-projection.md)
- [将 OFD、XPS 转换为 PDF 后处理](architecture/decisions/layout-pdf-action-composition.md)
- [Office 转换中间文件的完整性](architecture/decisions/office-bridge-stage-integrity.md)
- [生成旧版 Office 文档前的 Markdown 校对](architecture/decisions/proofread-legacy-document-pipeline.md)
- [设置页面的组织方式](architecture/decisions/settings-information-architecture.md)
- [查找模板文件的位置](architecture/decisions/template-location-affordance.md)
