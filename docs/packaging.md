# Packaging / 打包

DocWen packages one Windows x64 package and two Ubuntu 24.04 x64 packages, plus two
Apple Silicon macOS 14+ packages. The Mac desktop archive contains a complete `DocWen.app`
with its CLI; a separate archive contains only the CLI. Package verification uses extracted
release bytes. Mac packages retain ad-hoc signatures, with no Developer ID signing or Apple notarization.

DocWen 的发布目标为 Windows x64、Ubuntu 24.04 x64 和 Apple 芯片 macOS 14+ arm64。
Mac 提供 `.app`（含 CLI）和独立 CLI 包；保留 ad-hoc 签名，暂不做 Developer ID 签名或 Apple 公证。
首次打开说明见 [macOS 安装指南](guides/macos.md)。

| Platform / 平台 | Distribution status / 发行状态 | Required validation / 所需验证 |
| --- | --- | --- |
| Windows x64 | Release package / 正式发行包 | Exact packaged candidate and automated checks; selected native acceptance recorded separately / 精确打包候选及自动检查；所选原生验收另行记录 |
| Ubuntu 24.04 x64 | Release package / 正式发行包 | Exact manifest-bound package and post-extract automation; native desktop evidence is recorded separately / 精确清单绑定包与解压后自动化；原生桌面证据另行记录 |
| macOS 14+ arm64 | Ad-hoc signed app + CLI archives / ad-hoc 签名应用与 CLI 包 | Native arm64 build, deep signature verification, safe archive roundtrip and frozen functionality; interactive Finder/Gatekeeper evidence is separate / 原生构建、签名、归档及冻结功能；Finder/Gatekeeper 交互另验 |
| macOS Intel | No package / 不提供安装包 | Outside this release target / 不在本次发布范围 |

## Required contents / 必需内容

- `DocWen.exe` or `DocWenCLI.exe` and PyInstaller `_internal` content.
- `configs/`, `templates/`, `models/`, locale files and application assets.
- The table models are `models/rapidtable/slanet-plus.onnx` (structure) and `models/rapidtable/layout_table.onnx` (localisation). If they are not already present in the source model tree, the production build downloads only these hash-pinned build inputs before PyInstaller packaging, rejects size/digest mismatches, and copies the verified bytes into both GUI and CLI payloads. Packaged/runtime code never downloads models.
- The complete `pymupdf-layout` distribution resource manifest under `_internal/pymupdf/layout/resources`, including its ONNX models and YAML descriptors.
- License, third-party notices and the supported runtime metadata.

PyInstaller collection targets are import-package names, not necessarily distribution names. In particular, the `pymupdf-layout` distribution installs the `pymupdf.layout` package. The build preflight rejects missing or non-package collection targets, and post-package verification derives the expected Layout resource paths from the installed distribution instead of pinning one model-version filename.

PyInstaller 收集参数使用可导入包名，不一定等于发行包名；`pymupdf-layout` 发行包实际安装为 `pymupdf.layout`。构建前置检查会拒绝不存在或不是包的收集目标；产物检查则从当前已安装发行包清单推导全部 Layout 资源路径，要求 ONNX 模型与 YAML 描述文件完整、非空，而不是只写死某一个模型版本文件名。

`pymupdf-layout` 1.28.2 ships the same 19 model and descriptor files with identical bytes in all five locked Windows, Linux and macOS wheels. DocWen pins one raw-byte manifest and admits only these platform families. Upgrades must verify every locked wheel against its lock hash before updating the version and resource digests.

`pymupdf-layout` 1.28.2 的五个锁定 Windows、Linux 和 macOS wheel 包含 19 个逐字节一致的模型与描述文件。DocWen 固定一份原始字节清单，只接受这些平台。升级时先核对各 wheel 的锁文件哈希，再更新版本及资源摘要。

Installable packages include `SOURCE_CODE.txt` with the build commit and matching upstream source links, plus `licenses/` containing the key redistributed components' notice files. Use the same source notice from the GitHub Release and in Microsoft Store's Additional license terms field. Store text should grant the same software permissions as the included license.

安装包内的 `SOURCE_CODE.txt` 记录构建提交及对应上游源码，`licenses/` 保留主要随包组件的原始许可声明。GitHub Release 与 Microsoft Store 的附加许可字段使用同一版本的授权和源码说明。

The Windows production builder limits PyInstaller's DLL search path to the clean project environment, the manifest-verified CPython base directory, and the Windows system directories. Host-selected `api-ms-win-*` forwarders and `ucrtbase.dll` are forbidden in the payload; supported Windows supplies those system components. The four packaged MSVC runtime files are instead replaced from the locked `pikepdf` wheel before the actual payload inventory and SHA-256 hashes are recorded.

Windows 生产构建器把 PyInstaller 的 DLL 搜索路径限制为干净项目环境、清单验证过的 CPython 基础目录和 Windows 系统目录。载荷禁止包含由宿主偶然选中的 `api-ms-win-*` 转发 DLL 与 `ucrtbase.dll`，这些系统组件由受支持的 Windows 提供；随包发布的四个 MSVC 运行库文件统一替换为锁定 `pikepdf` wheel 中的副本，再记录本次实际文件清单和 SHA-256。

Windows builds once from the verified source and locked toolchain. Both Windows build entry points check `uv.lock` against the selected Git commit. The production build records its SHA-256 and the actual payload paths, sizes and hashes in the build receipt. Required entry points, resource/layout checks, path safety, packaged functionality, candidate provenance and hosted-byte verification remain required.

Windows 从已验证源码和锁定工具链构建一次。两个 Windows 构建入口均核对 `uv.lock` 与所选 Git 提交，正式构建在回执中记录锁文件 SHA-256，以及实际产物路径、大小与摘要。必需入口、资源与布局、路径安全、实包功能、候选来源和公开字节均须通过验证。

## Release gates / 发布门禁

The separate **Unattested native smoke** PR workflow waits for the ordinary full
source gate and verifies its exact source tree, lockfile, workflow and receipt.
It then uses the existing native builders on Windows, the fixed Ubuntu container,
and Apple Silicon. Its `UNATTESTED_NATIVE_SMOKE-*` artifacts are engineering
evidence, not publication candidates: there is no producer attestation, Release,
version/tag change, Store submission or installation qualification. The Windows
MSIX check uses the existing local `--payload-root` form and records no
`sourceCandidate`. Compact evidence is uploaded separately from the large packages.
The additional probe runs the actual frozen CLI on valid and ambiguous OPC case
variants, and the GUI on valid case variants. It verifies output content and original bytes, and compares the
collected module code and all twelve locale resources to the selected source.
Precise parsing/staged-image cancellation remains source-runtime evidence;
matching frozen code is not a claim to have replayed those native timing cases.

独立的 **Unattested native smoke** PR 工作流先绑定普通完整源门禁的精确 tree、锁、工作流与
回执，再调用现有原生构建命令。产物仅为 `UNATTESTED_NATIVE_SMOKE` 工程验收证据，没有可信
producer、发布、版本/标签修改、Store 提交或安装资格。Windows 使用已有本地 `--payload-root`
生成未签名 MSIX，元数据明确不含 `sourceCandidate`。紧凑证据与大程序包分别上传。新增探针实际
运行冻结 CLI 的合法/歧义 OPC 输入，以及 GUI 的合法大小写输入，核内容、原件完整性及模块/12 语言资源；解析和图片暂存时
精确取消仍按源码运行时证据记录，不能以编译代码相同冒称已重跑这些原生时机。

The Linux production build runs once in the digest-pinned Ubuntu 24.04 container declared in the release workflow and produces both archives. `scripts/release/install_linux_build_dependencies.sh` installs system dependencies from one dated Ubuntu archive snapshot and ignores other package repositories. Update the container digest and archive snapshot deliberately, then repeat the build and both extracted-package checks. The host runner's preinstalled libraries are not production build inputs.

Linux 生产构建在发布工作流声明的固定摘要 Ubuntu 24.04 容器内执行一次，生成两个压缩包。`scripts/release/install_linux_build_dependencies.sh` 从固定日期的 Ubuntu 仓库快照安装系统依赖，并忽略其他软件源。更新容器摘要或仓库快照后，必须重新执行构建及两个压缩包的解压后验证；宿主 runner 预装的库不作为生产构建输入。

Repository settings must enable Immutable Releases and an active no-update/no-delete ruleset for numeric `x.y.z`
tags before a version tag is pushed. 仓库设置必须在推送版本标签前启用 Immutable Releases，并启用禁止更新或
删除数字 `x.y.z` 标签的 ruleset。

The hosted GitHub Release workflow enforces this deterministic baseline before publishing one Windows archive, two Ubuntu 24.04 x64 archives and two macOS arm64 archives:

1. Shared required source checks (Ruff, test governance, Import-Linter, architecture checks and Pyright for all three targets), the complete Windows suite on two runners with combined source/core/GUI coverage reports, and the union of fast and release tests on Linux and macOS. Ordinary CI and release use this same gate.
2. Windows package resource/layout verification.
3. Packaged Windows CLI baseline doctor, conversion, and JSON checks.
4. Packaged Windows GUI settings-page construction smoke.
5. Manifest-bound deterministic Ubuntu archive construction with fixed `DocWen-<version>-linux-x64.tar.gz` and `DocWenCLI-<version>-linux-x64.tar.gz` names.
6. CLI and GUI verification against fresh directories extracted from those exact Ubuntu archives.
7. Native Apple Silicon app/CLI archive construction, ad-hoc signature and archive checks, and functionality on both extracted Mac payloads as detailed below.
8. One build per release platform, transported by the producing job's exact artifact ID with digest mismatch rejection, followed by Release SHA-256 generation over all five archives. Reproducibility comparisons are optional engineering checks, not a prerequisite for every release.

Selected native acceptance uses the exact candidate that will be published. Its scope is chosen for each release and can include: source/package CLI parity; OCR and successful-warning CLI paths; GUI startup, settings, notification/OCR, IPC, and successful-warning paths; plus Office, presentation, and SmartDoc routes on a machine where their external dependencies are actually configured. These environment-sensitive checks are recorded separately and are not falsely attributed to the hosted workflow. Visible notification presentation, target-device rendering, and manual UI inspection remain manual evidence.

托管的 GitHub Release 工作流在发布一个 Windows 压缩包、两个 Ubuntu 24.04 x64 压缩包和两个 macOS arm64 压缩包前执行以下确定性基线：

1. 先运行统一必需源码检查（Ruff、测试治理、Import-Linter、架构检查及三个目标平台的 Pyright）；Windows 全量测试按文件分给两台 runner，合并后生成源码/core/GUI 覆盖率报告，Linux 与 macOS 各运行 fast 和 release 测试的并集。普通 CI 与发布使用同一门禁。
2. 验证 Windows 打包资源与 Layout 资源。
3. 验证 Windows 打包 CLI 的基础 doctor、转换和 JSON 路径。
4. 验证 Windows 打包 GUI 的设置页构造。
5. 按受版本控制的生产清单确定性构造 Ubuntu 压缩包，并固定为 `DocWen-<version>-linux-x64.tar.gz` 与 `DocWenCLI-<version>-linux-x64.tar.gz`。
6. 从这两个精确 Ubuntu 压缩包解压到全新目录后，再分别验证 CLI 和 GUI。
7. 原生 Apple 芯片应用/CLI 归档构建、ad-hoc 签名和归档检查，以及两个 Mac 解压载荷的功能检查，详见下文。
8. 每个发布平台只构建一次，按构建任务输出的 artifact ID 交接并拒绝传输摘要不匹配，再为五个压缩包生成 Release SHA-256。可复现性比对按需研究，不作为每版前提。

原生验收使用将要发布的同一精确候选，按本版范围选择场景，可包括：源码/打包 CLI 一致性、CLI OCR 与成功警告、GUI 启动、设置、通知/OCR、IPC 与成功警告，以及在外部依赖已真实配置的机器上验证 Office、演示文稿和 SmartDoc 路径。这些环境相关结果单独记录，不能冒充托管工作流已经执行。通知中心可见性、目标设备渲染和人工 UI 检查仍属于人工证据。

Signing and publication are separate release operations. A successfully built unsigned package must not be described as signed or published.

### Candidate reuse and recovery / 候选复用与恢复

Hosted publishing uses `GITHUB_TOKEN` and does not read administration-only repository settings or require an additional PAT. Publication succeeds only after the hosted Release reports a complete immutable state. One independent read-only verification downloads all six hosted assets and compares their exact bytes and provenance; publishing itself checks the platform inventory, sizes and digests without repeating those downloads.

Push the numeric version tag at the accepted source commit on the default branch. This one `Release` run invokes the shared ordinary CI gate (including declared release cases), builds each platform once, verifies and attests the packages, publishes those exact bytes, then performs independent readback. The version comes from `pyproject.toml`; a selected numeric tag must match it. Failed, missing, cancelled or skipped required source/build jobs stop publication; configure `Required checks` as a required branch check. The candidate is identified by the producer job's artifact ID and archive digest, with no search of earlier runs. Artifacts are retained for 30 days.

The `publish` job uses the `release` environment and `GITHUB_TOKEN`. It verifies the candidate's exact run attempt, passed producer jobs, source, inventory and provenance, and confirms that the numeric tag points to that exact source commit. The overall run can still be active, or have failed only during a previous publication attempt. `scripts/release/publication.py` creates a draft, pins every draft asset by size and platform digest, publishes and confirms the complete immutable hosted state. The separate read-only `post-verify` job downloads and verifies all hosted bytes once. `published-awaiting-readback` distinguishes publication from the final `verified` receipt. `candidate.json` is a control record and is not a public Release asset.

When native acceptance must precede merging and publication, select the candidate branch in `Run workflow` and use `operation=verify` with no artifact ID. This runs the same source and package checks and creates an attested candidate without creating a tag or Release. Record its exact artifact ID, use `publication.py fetch-platform` for the selected local platform, and perform the affected native acceptance against those same bytes. After acceptance and merging, select a branch or numeric tag still pointing to that same source commit and run `operation=publish` with that artifact ID. The publisher requires the candidate commit to be on the default branch, an ancestor of it, or have the identical complete Git tree after a squash/rebase merge. It creates the numeric tag at the actual candidate commit, records the accepted default-branch commit and comparison basis, and never relabels or rebuilds the candidate. The manifest records the original build's branch/tag in `origin.sourceRef`, which remains the provenance source ref.

The default sequence is selected-platform local download and native acceptance, the unchanged cloud full-inventory publication gate, then one independent public readback. Local aggregate `fetch` followed by `inspect` remains available when a complete local inventory is needed for a specific investigation or review; it is not an additional routine release prerequisite. Download and provenance failures retain the artifact/asset subject, exit code (or timeout), and a bounded, redacted stderr reason. These diagnostics do not change verification gates, budgets, retries or reconciliation of uncertain writes.

For independent hosted verification, use `operation=verify` with the candidate `artifact_id` and a selected ref pointing to its source commit. For an interrupted publication, use `operation=publish`, that same candidate ID and the saved `docwen-publication-progress-RUN-ATTEMPT` ID in `resume_artifact_id`. The IDs retrieve their transport digests from GitHub; there is no manual version, run lookup or digest copying. The previous progress owner must have completed. Uncertain tag, draft, upload or publish writes are reconciled by reading before further action. Exact published releases are read-only; matching drafts upload only missing assets. Do not rerun build jobs to recover publication. A manual `publish` without an artifact ID performs the normal build chain from the selected ref and still requires default-branch acceptance before publication.

For a package-only test, optionally supply `prior_source_run_id` with `operation=verify` and leave `artifact_id` empty. The successful same-repository `tests` run must have an unexpired source receipt for the exact attempt and all required platform jobs. The checked Git tree, lockfile and test workflow must match. A matching run builds and checks the three packages under `docwen-package-only-*` artifact names. Release and Store candidate metadata are reserved for the regular verification route. Missing or mismatched checks fall back to the full checks.

For a local host, prefer `publication.py fetch-platform --platform windows` (or `linux`) with the same `--repository`, `--version`, `--commit`, `--artifact-id`, `--directory` and `--receipt` arguments. The workflow uploads a small `docwen-publication-metadata-RUN-ATTEMPT` artifact containing the attested `candidate.json` and checksums. The command resolves only the exact producer run/attempt's metadata and platform artifact IDs, checks every required producer job, verifies archive digests and the selected package against the full manifest, and verifies provenance. It downloads no other platform or aggregate archive. Missing metadata fails explicitly; there is no silent full-download fallback.

An existing complete platform directory is reusable: the command rechecks its bytes, current remote identities, jobs and provenance without downloading it again. Corrupt, partial or mixed directories fail without overwriting files. A `docwen-platform-candidate-v1` receipt proves only the selected platform identity, not native acceptance or a complete publication inventory. Reuse those same bytes across selected GUI and consumer checks. `fetch`/`inspect`, cloud publication and independent hosted verification retain their full-inventory checks; a platform-only directory cannot pass them. All local materialization still requires a caller-owned, leased directory.

Transient reads use bounded backoff and honor Retry-After. `fetch-platform` artifact transfers separately bound individual connection socket operations (30 seconds; DNS is bounded by the total deadline), read inactivity (120 seconds), and total transfer time (7200 seconds), configurable through `DOCWEN_PUBLICATION_CONNECT_TIMEOUT`, `DOCWEN_PUBLICATION_IDLE_TIMEOUT`, and `DOCWEN_PUBLICATION_ARTIFACT_TIMEOUT`. All overrides must be finite positive seconds. Transfers report byte progress every 30 seconds and retry up to five times within the total budget, obtaining a fresh signed URL and requesting only remaining bytes. Tokens and signed URLs are never written to the transfer journal or progress output. A server that ignores or contradicts a requested byte range fails closed. A separate, killable Python worker enforces the absolute total budget across DNS, TLS, response headers, body reads and retries. Storage reads honor HTTP CONNECT proxies discovered from environment/system settings, including proxy credentials, HTTPS_PROXY/ALL_PROXY precedence and port-qualified NO_PROXY; non-HTTP proxy transports are rejected explicitly. Proxy authorization is confined to CONNECT and GitHub authorization to the API request. Storage Retry-After is honored within the same budget. Verified archives extract through owned temporary members before atomic no-overwrite promotion; interrupted members are recreated without rewriting verified final members. Transfer journals and receipts use fixed-length temporary names bound to both target filename and content, with atomic no-overwrite promotion. Candidate and receipt storage must support hard links; receipt storage is probed before artifact downloads, with an explicit error for unsupported filesystems. The probe removes its own temporary files and never replaces an existing file. Transfer journals bind both sibling artifact IDs, digests and byte sizes and remain until the final receipt has been written.

An interrupted `fetch-platform` directory can be resumed with the exact same command only when its transfer journal and artifact identity match. Partial bytes are never accepted without the complete archive digest, package inventory, source and provenance checks. Unowned, corrupted or mixed directories remain errors; an already verified directory is revalidated without downloading again. Keep one active writer per candidate directory. This recovery applies to selected-platform retrieval; aggregate `fetch` retains its new-directory contract and 600-second default. Ordinary read recovery and uploads retain their existing 60/600-second defaults, configurable through `DOCWEN_PUBLICATION_READ_BUDGET` and `DOCWEN_PUBLICATION_DATA_TIMEOUT`.

在默认分支已接纳的提交推送数字版本标签，同一次运行完成统一 CI、每平台一次构建、候选签证、immutable 发布和一次独立资产下载回验。需先做原生验收时，在候选分支手动运行 `verify` 且不填 artifact ID，只构建候选，不写标签或 Release；默认用 `fetch-platform` 获取所选平台并验收同一字节，验收并合并后，以仍指向该候选源码的分支/标签运行 `publish` 并填写同一候选 ID，由云端执行完整清单发布门，再独立公开回验一次。本地全量 `fetch` 加 `inspect` 仅在特定调查或审查需要完整本地清单时使用，不新增为常规发布前提。发布前确认源码已被默认分支接纳：相同提交、祖先提交，或 squash/rebase 后完整 Git tree 相同。标签始终指向实际构建源码，原始 `sourceRef` 保留用于来源验证，不能把旧产物冒充新提交构建。

下载和来源验证失败保留 artifact/asset 对象、退出码（或超时标记）及经过脱敏、限长的 stderr 原因；不改变验收门、预算、重试及不确定写入的读回核实规则。

手动 `verify` 填候选 ID 是公开 Release 的只读回验。发布中断后用 `publish`、同一候选 ID 和原进度 `resume_artifact_id` 恢复；原所有者必须结束，结果不明的写入先读回核实，精确已发布资产不再写入，匹配草稿只补缺项。真实宿主验收按每版变更范围选择，单独记录证据，不增加永久人工审批门。

本机原生验收优先使用 `publication.py fetch-platform --platform windows`（或 `linux`），并提供同样的 repository、version、commit、artifact-id、directory、receipt 参数。只在指定候选的精确运行及 attempt 内解析小型元数据附件和平台包，核验所有生产任务、归档摘要、完整清单中的所选包身份和来源证明，不下载其他平台或全量归档。缺少元数据时明确失败，不自动改成全量下载。完整本地目录可经重验后复用；有匹配传输记录的中断目录可用原命令续传，未绑定身份、损坏或混杂目录仍拒绝覆盖。下载分别限制单次连接套接字操作30秒、读取停滞120秒和绝对总时限两小时；DNS解析由总时限兜底，最多尝试五次，并每30秒显示字节进度；支持上述环境变量调整，拒绝无限值。续传必须核对HTTP字节范围，完成后仍执行完整摘要及来源核验；传输记录不保存凭据或签名URL。同一候选目录只运行一个写入者。全量 `fetch` 暂保持新目录及600秒默认合同。平台回执只证明所选包身份；真实交互仍需另验，完整发布及公开回验保持全资产门禁。所有本地物化仍须进入调用者持有租约的受管目录。

### Independent MSIX channel / 独立 MSIX 渠道

The Windows producer now attests its ZIP and `windows-candidate.json` before
uploading separate package and metadata artifacts. `publication.py fetch-platform
--platform windows` also accepts the exact `docwen-windows-<run>-<attempt>` artifact
ID. It requires the same run's successful source gates and Windows package job,
checks the immutable artifact digests and both attestations, and emits a scoped
platform receipt with `candidateKind=windows-producer`. Linux/macOS package jobs
may still be pending or failed. This receipt supports native acceptance and MSIX;
it cannot be used as a full publication candidate. Older producers without the
independent metadata and attestations are rejected, not retroactively certified.

Windows 生产任务在上传前为 ZIP 和 `windows-candidate.json` 分别生成来源证明。
`fetch-platform --platform windows` 与 MSIX 工作流可直接使用该 Windows 制品的精确 ID，
核对同一次运行的源码检查、Windows 生产任务、制品摘要及两份来源证明，无需等待其他平台打包。
回执明确标为 `candidateKind=windows-producer`，只用于 Windows 验收和 MSIX，不满足正式发布门禁。
缺少独立元数据及证明的旧制品不能走此入口。

For a failed-jobs-only rerun, required jobs are resolved newest-first within the
same run and source commit (at most 20 attempts). A newer failure or skip never
falls back to an older success. Selected-platform fetching uses the exact producer
attempt's artifact. The final aggregate consumes the retained Windows artifact ID
and its producer manifest, and rejects changed Windows bytes. All platform checks
and the complete attested inventory remain mandatory for publication.

只重跑失败任务时，校验器只在同一运行、同一源码内按新到旧解析任务，最多20次；
新的失败或跳过不会被旧成功覆盖。全平台汇总继续按精确 ID 复用 Windows 制品，并核对独立清单中的
原始哈希；重新构建得到的不同字节不能冒充先前验收包。正式发布仍要求全部平台通过。
Linux 依赖获取保留固定快照和签名验证，增加每请求3次重试、30秒连接超时，以及索引刷新10分钟、
安装15分钟的总上限；任一索引刷新失败即退出，不静默使用陈旧索引。

`MSIX candidate` is a separate manual workflow. Select a ref at the portable candidate's source commit and supply its exact `artifact_id`. The workflow fetches and inspects that candidate, then builds the unsigned MSIX directly from its Windows ZIP; it does not rebuild DocWen or gate the portable Release. MSIX metadata binds the portable archive digest, candidate artifact, source commit and provenance receipt. The Store config's source version must match; its package version follows the independent Store channel. Signing, installation acceptance and Store submission are separate operations.

`build_msix.py` requires a new work directory, creates an ownership lease and removes that directory after success. It never resets an existing caller directory or overwrites an output package. Local raw work belongs below the governed workspace `temp`; failed or interrupted runs follow bounded retention.

The Store configuration must declare every shipped interface locale exactly once, using hyphenated language tags. The builder verifies this against `i18n/locales` and writes those declarations into the MSIX manifest. Store listing text and screenshots are managed separately in Partner Center. The screenshot renderer uses fictional Markdown/DOCX inputs in each interface language and preserves existing bundled template names; `--input document` and `--input file`, both with `--section none --width 900 --height 780 --device-pixel-ratio 2`, produce the two 1800×1560 showcase views without capturing a cursor. For the Markdown view, `--filter-selected-template` uses the real template search field to show only the selected template; `--show-recent-template` also populates the session history. Review the actual images for layout and language before upload.

`MSIX candidate` 为独立手动流程：选择 portable 候选源码提交对应的分支/标签，填写候选 artifact ID；获取并核验后直接从 Windows ZIP 制作未签名 MSIX，不重新构建产品，也不阻挡 portable 发布。元数据记录 portable 摘要、候选 artifact、源码和来源回执；Store 配置的源码版本必须匹配，包版本按 Store 独立管理。签名、安装验收与商店提交另行执行。工作目录必须全新且带租约，成功清理；不删除调用者原目录，也不覆盖已有包。

The Ubuntu archives are generated only by `scripts/release/linux_archive.py` under `release/linux-production-manifest.v1.json`. The contract fixes the top-level directory, entry order, owner, timestamp, modes, gzip header, generated `manifest.json` and payload `SHA256SUMS.txt`. It permits only manifest-declared relative symlinks to internal regular files and rejects absolute, escaping, dangling, directory-target and cyclic links. The archive helper verifies the completed bytes before publishing them without replacement. Hosted post-extract smoke is package evidence; visible desktop behavior and target-host integration remain separate acceptance evidence.

Ubuntu 压缩包只能由 `scripts/release/linux_archive.py` 按 `release/linux-production-manifest.v1.json` 生成。该契约固定顶层目录、条目顺序、属主、时间戳、权限、gzip 头、内置 `manifest.json` 和载荷 `SHA256SUMS.txt`；仅允许清单声明的、指向包内普通文件的相对符号链接，并拒绝绝对、越界、悬空、目录目标和循环链接。helper 会先校验完整压缩包字节，再以不覆盖已有目标的方式发布。托管的解压后 smoke 属于发布物证据；可见桌面行为与目标宿主集成仍需单独验收。

## Packaged GUI smoke boundaries / GUI 打包冒烟边界

The default GUI smoke uses `DOCWEN_GUI_TEST_AUTOCLOSE_MS` and disables IPC so it cannot prove the single-instance lock, second-launch file delivery, window activation, or semantic settings control. Use the optional `--ipc-smoke` for that boundary, with no DocWen GUI already running. It first requires the packaged `info --json` result to expose the exact protocol-3 `gui.settings` v1 contract (`runtime_check_required`, cold start, and only the `proofread` section). It then invokes packaged `DocWenCLI gui open-settings --section proofread` as the operation that cold-starts the GUI, verifies the runtime `open_settings`/`proofread` handshake, opens the same section again to prove singleton reuse, and forwards a file to that same primary instance. The verifier only terminates a failed test process after it has captured the exact PID created inside this run; a pre-existing GUI causes a fail-closed result and is never cleaned up. Deadline race and budget semantics remain source-level adversarial evidence: tests prove that an expired request cannot open settings later and that an explicit deadline is not shortened by the default 15-second queue budget. The packaged IPC gate does not inject delays into a release binary and therefore does not claim those two timing cases as package-level evidence. `--notification-smoke` and `--ocr-smoke` exercise the packaged application paths but do not prove that a Windows notification was visibly presented or that every OCR model/language works on the target device.

默认 GUI smoke 使用 `DOCWEN_GUI_TEST_AUTOCLOSE_MS` 并禁用 IPC，因此不证明单实例锁、二次启动文件投递或窗口激活，也不证明语义设置控制；该边界使用可选 `--ipc-smoke`，且运行前不能已有 DocWen GUI。该门先要求打包 `info --json` 精确声明 protocol 3 的 `gui.settings` v1 合同（`runtime_check_required`、允许冷启动且仅支持 `proofread`），随后直接以打包 `DocWenCLI gui open-settings --section proofread` 冷启动 GUI，核对运行时 `open_settings`/`proofread` 握手，再次打开同一页证明单例复用，并把文件投递到同一个主实例。只有本轮已取得的精确 PID 才允许在失败清理时终止；预先存在的用户 GUI 会让门禁安全失败，绝不会被清理。超时竞态与预算仍明确属于源码级对抗证据：测试证明已过期请求不会稍后打开设置，显式 deadline 也不会被默认 15 秒排队预算缩短；打包 IPC 门不会向发布二进制注入延迟，因此不把这两个时序场景冒充为包级证据。`--notification-smoke` 与 `--ocr-smoke` 验证打包应用调用链，但不证明 Windows 通知中心可见性，也不替代目标设备上的完整 OCR 模型与语言验收。

## Successful-warning smoke / 成功但有警告的冒烟

Both packaged verifiers accept `--successful-warning-smoke <input>`. The GUI verifier also accepts `--successful-warning-smoke` without an input and then creates the hash-pinned deterministic Gongwen fixture owned by `scripts/release/successful_warning_fixture.py`. Before starting the GUI, it runs the packaged `DocWenCLI` from the same candidate against the same input, action, target, `zh_CN` locale and isolated configuration; exactly one non-empty `GONGWEN-NEEDS-REVIEW` warning and a non-empty output are required. That canonical message is then required in the GUI warning row, tooltip, persistent warning-tone task summary and warning-row PNG, and the CLI/GUI output bytes must match. `--successful-warning-message` is only an additional business golden and cannot override the packaged CLI result. For an explicit input, use `--successful-warning-input-sha256` to pin its identity. This does not prove notification-center visibility.

CLI 与 GUI 打包验证器都支持 `--successful-warning-smoke <input>`；GUI 还支持省略 input，自动创建由 `scripts/release/successful_warning_fixture.py` 管理且哈希固定的 Gongwen 夹具。GUI 启动前，验证器先用同一候选内的打包 `DocWenCLI`，在同一输入、action、target、`zh_CN` locale 和隔离配置上取得唯一且非空的 `GONGWEN-NEEDS-REVIEW` warning，并要求 CLI 产物非空；随后 GUI 必须原样显示该 canonical message，保留 warning row、tooltip、persistent warning-tone task summary 与有效 PNG，并与 CLI 产物字节一致。`--successful-warning-message` 只能增加业务 golden，不能覆盖 CLI 实际结果；显式输入可用 `--successful-warning-input-sha256` 固定身份。不得外推为通知中心可见性。

## Proofread report smoke / 校对报告冒烟

The optional packaged CLI flag `--proofread-report-smoke` creates its own byte-stable Markdown fixture containing a UTF-8 BOM, CRLF, a non-BMP emoji, a combining sequence, a ZWJ sequence, fullwidth symbols, and an unmatched bracket. It invokes the packaged `DocWenCLI validate` command with an explicit report path and verifies `docwen.proofread_report.v2`, the raw-input SHA-256, zero-based Unicode code-point ranges with exclusive ends, source-slice identity for every issue, and machine-applicable `replace_text` fixes only where a rule supplied an explicit replacement. A second `--check none` invocation must successfully write an empty report; a typed CLI failure cannot satisfy that empty-result gate. The input bytes must remain unchanged throughout. This is packaged CLI contract evidence, not proof of Obsidian positioning or fix application.

可选的打包 CLI 参数 `--proofread-report-smoke` 会自行生成字节固定的 Markdown 夹具，覆盖 UTF-8 BOM、CRLF、非 BMP emoji、组合字符、ZWJ 序列、全角符号和未闭合括号。门禁通过显式 report 路径调用打包 `DocWenCLI validate`，核对 `docwen.proofread_report.v2`、原始输入 SHA-256、零基 Unicode code-point 且 exclusive-end 的坐标、每项 issue 与源文本切片一致，以及只有规则显式给出 replacement 时才出现可应用的 `replace_text` fix。随后以 `--check none` 再次执行，必须成功写出空报告；typed CLI failure 不能冒充该成功空结果。全过程还要求输入原始字节不变。该结果只属于打包 CLI 合同证据，不替代 Obsidian 定位和修复应用验收。

## Conversion fidelity smoke / 转换内容回归

`verify_packaged_cli.py --conversion-fidelity-smoke` adds nine synthetic content checks to the existing packaged gate. To run only these checks on Windows x64 or Ubuntu x64, use the same verified candidate directory with `python scripts/release/conversion_fidelity_smoke.py --binary-dir <PACKAGE_DIRECTORY> --candidate-id <EXACT_CANDIDATE_ID> --evidence-dir <NEW_OWNED_DIRECTORY>`. The verifier needs the existing Python QA environment with Pillow, openpyxl, python-pptx, markdown-it-py and lxml; it does not install dependencies. The standalone entry rejects source scripts, removes Python import-path overrides, and starts only that package's native `DocWenCLI`. Candidate provenance still comes from the native `fetch-platform` receipt; the optional `--expected-binary-sha256` also pins the executable.

The checks cover all diagnostics and a unique terminal for 64 merged XLSX inputs, non-finite numeric text, numeric overflow without output, bounded sparse-sheet content, all TIFF frames with mixed transparency and an explicit RGB control, exact RGB/RGBA WebP pixels, and literal PPTX text with one title and an independent same-text body. Merge cases use Machine v2; WebP/PPTX use the same executable's public `convert --json` entry because those generic routes are not Machine capabilities. Input bytes must remain unchanged. With the standalone entry, the new evidence directory retains the summary, input/output hashes, protocol messages and available CLI logs, including partial output on timeout; its native acceptance owner handles closeout. The combined verifier flag uses that verifier's existing temporary directory, which is removed on exit, so use the standalone entry when retained evidence is required. The 512×512 sparse case does not prove internal memory complexity. GUI, OCR, native Office, notes/SmartArt, cancellation and other platforms remain separate acceptance.

`verify_packaged_cli.py --conversion-fidelity-smoke` 在既有包门禁中增加九项合成内容检查。Windows x64 或 Ubuntu x64 只跑本组时，可对同一已核候选目录执行 `python scripts/release/conversion_fidelity_smoke.py --binary-dir <包目录> --candidate-id <精确候选标识> --evidence-dir <归本次验收所有的新目录>`。复用已具备 Pillow、openpyxl、python-pptx、markdown-it-py、lxml 的 Python QA 环境，脚本不会安装依赖。独立入口拒绝源码脚本、清除 Python 导入路径覆盖，只启动该包的原生 `DocWenCLI`；候选来源仍由原生 `fetch-platform` 回执证明，可另以 `--expected-binary-sha256` 固定可执行文件哈希。

检查覆盖 64 个 XLSX 合并的完整诊断与唯一终态、非有限数字文字、数值溢出无产物、有界稀疏表内容、TIFF 全帧与混合透明度及显式 RGB 对照、RGB/RGBA WebP 像素完全相等，以及 PPTX 字面文字、仅一次标题和独立同文正文。合并场景使用 Machine v2；WebP/PPTX 通用路线尚未公开为 Machine 能力，因此调用同一可执行文件的 `convert --json`。输入字节必须保持不变。独立入口的新证据目录保留摘要、输入输出哈希、协议消息和可获取的 CLI 日志（含超时前的部分输出），由原生验收所有者收尾。组合门禁参数沿用验证器的临时目录，退出时会清理；需要保留证据时请使用独立入口。512×512 稀疏样例不证明内部内存复杂度；GUI、OCR、原生 Office、备注/SmartArt、取消与其他平台仍需分别验收。

## Optional successful-run evidence / 可选成功证据保留

`verify_packaged_gui.py` places local raw runs below the governed workspace `temp` tree and writes an ownership lease. It removes the raw run after success; failure, interruption, or cleanup failure enters the shared bounded retention policy. Pass `--candidate-id ID --receipt-output <ABSOLUTE_JSON_BELOW_WORKSPACE_ACCEPTANCE>` to close a successful run into a compact receipt containing candidate identity, selected gates, binary hash, run-manifest hash, result, and limitations. Pass `--evidence-dir <ABSOLUTE_NEW_DIRECTORY>` only when the complete successful-run files are explicitly required for review. The full-evidence destination remains fail-closed and byte-verified; it is an intentional retained artifact, not default acceptance state.

When `--office-smoke` is selected, the verifier also writes a hash-bound `gui_office_smoke/office-smoke-evidence.json` inside the raw run before receipt projection. It records the native host system/release/machine, the actual backend reported by each DOCX/XLSX/Markdown→PDF route, and exact byte counts/SHA-256 values for each generated source fixture, conversion report, and verified PDF. The compact acceptance receipt retains the evidence-file hash, host/backend summary and every per-case source/report/PDF identity, selected backend executable/version identity, content checks and PDF page count. These remain reviewable after successful raw-run cleanup. Windows versions come from the selected backend registered COM executable FileVersion; LibreOffice uses its selected executable --version. Layout review is explicitly separate and not implied by content checks. This proves only the selected candidate on that host and does not generalize to other Office versions, machines, rendering paths, or unselected routes.

`verify_packaged_gui.py` 会把本地原始运行放入受治理的 workspace `temp` 并写入所有权租约。成功后删除原始目录；失败、中断或清理失败进入共享的有界保留策略。使用 `--candidate-id ID --receipt-output <位于 workspace/acceptance 下的绝对 JSON 路径>` 可把成功运行关闭为包含候选身份、所选门禁、二进制哈希、运行清单哈希、结果和限制的紧凑回执。只有明确需要完整现场供复核时才传入 `--evidence-dir <绝对且不存在的目录>`；完整现场属于显式保留物，不是默认验收状态。

## Source entrypoints / 源码入口

The release-gate source-tree smoke runs the installed `docwen --help` and `docwen-gui` console scripts from `tests/e2e/test_source_tree_entrypoints.py`. It uses `release_gate and (integration or gui_smoke or e2e)` and does not fall back to direct imports.

The two table models total 15,163,177 uncompressed bytes. They reuse the existing CPU ONNX Runtime, NumPy and OpenCV dependencies; neither RapidLayout nor RapidTable is added as a Python runtime dependency. Actual compressed-package and unpacked-payload deltas must be measured from the built candidate. `verify_packaged_cli.py --table-smoke` executes the actual models against the checked mixed-table corpus and verifies the independent off switch.

### Store packaging fixes for an existing portable candidate

The MSIX workflow accepts an optional full `portable_commit` SHA alongside the exact publication `artifact_id`. It defaults to the selected packaging source commit. A packaging-only fix can explicitly select the original portable commit; the normal publication provenance and byte verification still apply. MSIX metadata records `packagingCommit` separately from `sourceCandidate.sourceCommit`. This does not rebuild or replace the portable release.

PRI logical resource URIs use `/Files/assets/msix/...`, while physical candidate values must use Windows backslashes. The Windows SDK regression checks each unmodified PRI candidate against the native Appx package reader; a readable PRI dump alone does not establish that Store can resolve its images.

## macOS production packages / macOS 生产包

`release/macos-production-manifest.v1.json` fixes the arm64/macOS 14 target, two versioned
`tar.gz` assets, safe internal symlink policy and ad-hoc-only signing policy. The release
workflow builds the GUI and CLI once on native arm64 `macos-15` with the locked Python environment
and `MACOSX_DEPLOYMENT_TARGET=14.0`. The runner moved after GitHub's
[macOS 14 image retirement](https://github.com/actions/runner-images/issues/13518);
the product's minimum OS remains 14.0.
Its Office checks use LibreOffice 26.8.2.2 for Apple Silicon, installed from the
[official archive](https://downloadarchive.documentfoundation.org/libreoffice/old/26.8.2.2/mac/aarch64/LibreOffice_26.8.2.2_MacOS_aarch64.dmg).
The workflow checks the pinned SHA-256 against the downloaded bytes before mounting the DMG
and checks the installed executable's version before building. The digest comes from the
[official checksum](https://downloadarchive.documentfoundation.org/libreoffice/old/26.8.2.2/mac/aarch64/LibreOffice_26.8.2.2_MacOS_aarch64.dmg.sha256).
Update the version and digest together after reviewing the new official archive; the rolling
Homebrew cask and upstream `stable` directory are not the identity for this Office gate.
`scripts/release/macos_package.py` composes the app around that unchanged onedir payload.
The small native launcher forwards arguments by `execv` using its own location, so Finder
and a shell with a different working directory use the same executable and resource layout.
The app receives Info.plist metadata, an icon and a final ad-hoc resource seal. It does not
import a certificate, use Developer ID, run notarytool or require Apple account secrets.

Both archives preserve executable modes and validated relative links, and carry exact payload
inventories and checksums. Tests run after extraction, require arm64 Mach-O code and valid
signatures, and rerun conversion, proofreading, numbering, merge/split, output protection and
selected LibreOffice routes on each frozen CLI. The app launcher and settings smoke also run.
Before archiving and after extraction, every Mach-O file's arm64 slice is inspected with
`otool -arch arm64 -l`. Exactly one macOS deployment command must declare a minimum version
at or below 14.0; absent, ambiguous, non-macOS or higher requirements fail with the file path.
The build SDK version is independent of this minimum. Reports include the maximum actual
Mach-O minimum version. This check preserves the package contract; it does not establish
execution on a real macOS 14 host.
The app and CLI default to the shared user profile rather than writing inside the signed app.
The full candidate inventory, selected-platform retrieval, required producer jobs, provenance,
draft asset checks and independent public readback all include the Mac archives.

These checks do not establish browser quarantine handling, manual Gatekeeper approval, native
menu/drag-drop behavior or every macOS/Office version. Retain those limitations in the compact
package receipt. See [first launch](guides/macos.md) and Apple's linked per-app instructions.

For a Mac packaging repair, manual `verify` may select `macos_only=true`: it keeps the
same required static source checks (including all three Pyright targets), runs the macOS
platform test lane, and exercises the exact Mac build/package job while skipping
Windows/Linux builds. This mode produces only the Mac platform artifact, never a full
publication candidate, tag or Release, and cannot be combined with publish/recovery IDs.
It allows unaffected, already verified platform builds to remain unchanged. The normal
release path still requires all three successful producers from one exact source/run.

After PyInstaller COLLECT, Mac packaging signs framework bundles inside out so their
resource seals describe the collected framework. Verification uses the framework bundle
as its subject, checks every Mach-O architecture and the outer app seal, and repeats these
checks after extraction and execution. Native LaunchServices/Cocoa settings startup,
six GUI conversions and an isolated-HOME default-profile conversion supplement the
frozen CLI cases. Software versions and the actual source commit are retained in the receipt.


### Final package publication recovery / 最终包提交恢复

MSIX package bytes are copied into an owned staging directory on the destination filesystem and checked against the already built package before exclusive publication. Requested metadata, including the packaging commit, is part of the same completion boundary. The build lease cannot complete or remove its work before that receipt is committed. macOS similarly verifies both copied archives before exposing them and records the candidate as completed only after both archives and the requested report exist with their expected identities. These steps reuse existing builds; publication faults do not request a rebuild.

MSIX 在目标文件系统的带租约暂存目录中复制已构建包，核对字节数与摘要后排他提交。所请求的元数据及 packaging commit 属于同一完成边界；回执尚未提交时，构建租约不得先记成功或清理工作目录。macOS 同样先核对两份复制归档，再公开文件，并在两份归档与报告均具备预期身份后才记候选完成。提交故障复用现有构建，不要求重建。

Partial copies remain owned staging files and never occupy a final package name. A later receipt/report failure can leave complete final artifacts; the retained publication record identifies those exact destination paths, byte counts, hashes and intended receipt content. Failure remains a failed gate. Existing unknown outputs are not overwritten; recovery must reconcile the retained identities rather than blindly retry into occupied names. Source-level filesystem fault injection does not establish Windows SDK, native macOS signing, Store or Gatekeeper acceptance.

部分复制仅留在有主暂存区，不占最终包名。后续回执／报告失败可能留下完整最终文件；保留的提交记录给出精确目标、字节数、摘要和预期回执内容，门禁仍为失败。未知已有输出不覆盖；恢复必须核对留存身份，不能盲目向已占名称重试。源码级文件系统故障注入不代表 Windows SDK、macOS 原生签名、Store 或 Gatekeeper 已验收。

The optional successful-warning smoke selects the activity record by the conversion's operation ID and source path. It checks the exact raw warning among that record's warnings, and compares the displayed full details with the record's input, output, request summary and local details projection. An identical warning in another operation cannot satisfy this gate. This check is enabled only by the explicit successful-warning smoke or a nonempty expected-warning setting; it is not a default product rejection.

可选的 successful-warning smoke 按本次 operation ID 与源路径选择活动记录，核对该记录中的原始 warning，并将展示的完整详情与包含输入、输出、请求摘要及本地详情的记录投影全等比较。其它操作的同文警告不能满足本门禁。仅显式 successful-warning smoke 或非空 expected-warning 设置启用此检查，不属于默认产品拒绝条件。
