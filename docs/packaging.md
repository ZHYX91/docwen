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

The [Release workflow](../.github/workflows/release.yml) also ships the [Machine TypeScript client](../packages/machine-client-ts/README.md) as an independently versioned npm archive. Consumers pin the verified archive and its npm integrity. This workflow does not publish to a registry.

[发布工作流](../.github/workflows/release.yml)还提供独立版本的 [Machine TypeScript 客户端](../packages/machine-client-ts/README.md)。消费方固定已验归档和 npm integrity。此流程不向注册表发布。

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

The Windows workflow extracts `DocWen-windows-x64.zip` into a new leased directory after checking the archive against the production receipt. It checks the extracted files against the recorded inventory before each smoke test. The CLI checks proofreading and document fields. The two GUI runs check settings and document fields separately. After cleanup, the workflow rechecks the ZIP and pins its digest and the producer metadata digest in `windows-subjects.sha256` for attestation. Package-only runs perform the same tests and omit the producer metadata and attestation.

Windows 工作流先按生产回执核对 `DocWen-windows-x64.zip`，再解压到本次新建并持有租约的目录。每次冒烟测试前都按生产清单核对解压文件。CLI 检查校对报告和公文域，两次 GUI 测试分别检查设置和公文域。清理完成后再次核对 ZIP，将其摘要和生产元数据摘要写入 `windows-subjects.sha256`，供签发构建证明使用。仅打包模式执行相同测试，省略生产元数据和构建证明。

## Release gates / 发布门禁

Before the offline Windows production build, run `uv sync --frozen --extra dev` and `uv run --frozen --no-sync python scripts/build/build.py --prime-models <new-directory>` with network access. Set `DOCWEN_TABLE_LAYOUT_MODEL` and `DOCWEN_RAPIDTABLE_MODEL` to the absolute paths of `rapidtable/layout_table.onnx` and `rapidtable/slanet-plus.onnx` under that directory. The offline build checks both digests again and stops if either model is missing or changed. Repackaging an accepted portable ZIP as MSIX requires no model download.

Windows 离线生产构建前，先联网执行上述两条命令，使用新目录准备模型，并将两个环境变量分别指向该目录下对应模型的绝对路径。离线构建再次核对两份摘要，缺失或不符时停止。用已验收的便携 ZIP 制作 MSIX 无需重新下载模型。

The Linux production build runs once in the digest-pinned Ubuntu 24.04 container declared in the release workflow and produces both archives. `scripts/release/install_linux_build_dependencies.sh` installs system dependencies from one dated Ubuntu archive snapshot and ignores other package repositories. Update the container digest and archive snapshot deliberately, then repeat the build and both extracted-package checks. The host runner's preinstalled libraries are not production build inputs.

Linux 生产构建在发布工作流声明的固定摘要 Ubuntu 24.04 容器内执行一次，生成两个压缩包。`scripts/release/install_linux_build_dependencies.sh` 从固定日期的 Ubuntu 仓库快照安装系统依赖，并忽略其他软件源。更新容器摘要或仓库快照后，必须重新执行构建及两个压缩包的解压后验证；宿主 runner 预装的库不作为生产构建输入。

Repository settings must enable Immutable Releases and an active no-update/no-delete ruleset for numeric `x.y.z`
tags before a version tag is pushed. 仓库设置必须在推送版本标签前启用 Immutable Releases，并启用禁止更新或
删除数字 `x.y.z` 标签的 ruleset。

The full verification route runs the following checks before it assembles a release candidate.

1. Shared required source checks (Ruff, test governance, Import-Linter, architecture checks and Pyright for all three targets), the complete Windows suite on two runners with combined source/core/GUI coverage reports, and the union of fast and release tests on Linux and macOS. Ordinary CI and release use this same gate.
2. Windows package resource/layout verification.
3. Packaged Windows CLI baseline doctor, conversion, and JSON checks.
4. Packaged Windows GUI settings-page construction smoke.
5. Manifest-bound deterministic Ubuntu archive construction with fixed `DocWen-<version>-linux-x64.tar.gz` and `DocWenCLI-<version>-linux-x64.tar.gz` names.
6. CLI and GUI verification against fresh directories extracted from those exact Ubuntu archives.
7. Native Apple Silicon app/CLI archive construction, ad-hoc signature and archive checks, and functionality on both extracted Mac payloads as detailed below.
8. Build and test the client from its own package lock with the pinned Node and npm versions. Audit the dependency tree and pack once. Verify the original producer ZIP, its single tgz, the internal package metadata, MIT license, README and each pair of JavaScript and declaration files against the expected module inventory.
9. Transfer each of the four producers' outputs by exact artifact ID. Reject changed bytes and generate the six-line checksum file. Record the client's producer attempt, archive integrity and internal file hashes. Reproducibility comparisons remain optional.

原生验收前，完整候选流程依次完成以下检查。

1. 先运行统一必需源码检查（Ruff、测试治理、Import-Linter、架构检查及三个目标平台的 Pyright）；Windows 全量测试按文件分给两台 runner，合并后生成源码/core/GUI 覆盖率报告，Linux 与 macOS 各运行 fast 和 release 测试的并集。普通 CI 与发布使用同一门禁。
2. 验证 Windows 打包资源与 Layout 资源。
3. 验证 Windows 打包 CLI 的基础 doctor、转换和 JSON 路径。
4. 验证 Windows 打包 GUI 的设置页构造。
5. 按受版本控制的生产清单确定性构造 Ubuntu 压缩包，并固定为 `DocWen-<version>-linux-x64.tar.gz` 与 `DocWenCLI-<version>-linux-x64.tar.gz`。
6. 从这两个精确 Ubuntu 压缩包解压到全新目录后，再分别验证 CLI 和 GUI。
7. 原生 Apple 芯片应用/CLI 归档构建、ad-hoc 签名和归档检查，以及两个 Mac 解压载荷的功能检查，详见下文。
8. 使用客户端锁文件和固定的 Node、npm 版本安装、审计、构建和测试，只打一次包。核对原生产制品 ZIP 中的唯一 tgz，再核对包身份、MIT 许可、README 和逐模块配对的 JavaScript 及类型声明。
9. 按四个生产任务各自的精确制品 ID 交接，拒绝任何字节变化。生成六行校验文件，记录客户端生产尝试、归档 integrity 和内部文件摘要。可复现性比对按需进行。

### Candidate reuse and recovery / 候选复用与恢复

A full `docwen-publication-candidate-v3` ZIP contains exactly eight files. The first seven below become public GitHub Release assets. The workflow attests all eight.

完整的 `docwen-publication-candidate-v3` ZIP 只含下列八个文件，全部签发来源证明。前七项是 GitHub Release 公开资产。

| File / 文件 | Binding / 绑定 |
| --- | --- |
| `DocWen-windows-x64.zip` | Windows desktop and CLI / Windows 桌面与命令行 |
| `DocWen-<version>-linux-x64.tar.gz` | Ubuntu desktop and CLI / Ubuntu 桌面与命令行 |
| `DocWenCLI-<version>-linux-x64.tar.gz` | Ubuntu CLI / Ubuntu 命令行 |
| `DocWen-<version>-macos-arm64.tar.gz` | Apple Silicon app and CLI / Apple 芯片应用与命令行 |
| `DocWenCLI-<version>-macos-arm64.tar.gz` | Apple Silicon CLI / Apple 芯片命令行 |
| `zhyx91-docwen-machine-client-<client-version>.tgz` | Independent client version / 客户端独立版本 |
| `SHA256SUMS.txt` | SHA-256 of the six archives in filename order / 按文件名排序的六份归档摘要 |
| `candidate.json` | Candidate control record, retained in Actions / 候选控制记录，仅随 Actions 制品保留 |

The [manifest verifier](../scripts/release/publication_contract.py) checks seven source inputs against the selected commit. These are `uv.lock`, the Windows, Linux and macOS production manifests in `release/`, `packages/machine-client-ts/package.json`, its `package-lock.json` and `contracts/conformance-manifest.json`. The [client verifier](../scripts/release/publication_client.py) also checks the Git tree, referenced schemas and fixtures, client sources and toolchain projections. Core takes its version from `pyproject.toml`. The client uses its package version, `volta.node` and `packageManager`.

[清单校验器](../scripts/release/publication_contract.py)按所选提交核对七项输入，包括 `uv.lock`、`release/` 中三个原生平台的生产清单、客户端的 `package.json` 和 `package-lock.json`，以及 `contracts/conformance-manifest.json`。[客户端校验器](../scripts/release/publication_client.py)还核对 Git 树、引用的 schema 和夹具、客户端源码与工具链。Core 版本取自 `pyproject.toml`，客户端独立读取包版本、`volta.node` 和 `packageManager`。

#### Run the release / 执行发布

Before the first dispatch, merge the reviewed Release and Candidate acceptance workflows and their trusted validation code into the default branch. Keep a branch or matching numeric tag pointing at the exact candidate commit through acceptance, publication and recovery. If the candidate branch will move or disappear on merge, preserve a separate branch at that commit first. Dispatch Candidate acceptance only from the default branch.

首次派发前，先将审查通过的 Release 和 Candidate acceptance 工作流及其受信校验代码合入默认分支。验收、发布和恢复期间，须保留指向候选原提交的分支或对应数字标签。如果合并会移动或删除候选分支，先为该提交保留独立分支。完成上述准备后，仅从默认分支派发 Candidate acceptance。

Dispatch **Release** manually on a branch or matching numeric tag at the exact candidate commit. Pushing a tag never starts a release. Keep each Actions artifact ID with its original ZIP SHA-256. Use 64 lowercase hexadecimal digits, optionally prefixed with `sha256:`. The ZIP digest, manifest digest, package digests and npm integrity are separate values.

在指向候选提交的分支或同版本数字标签上手动运行 **Release**。推送标签不会触发发布。每个 Actions 制品 ID 都须与原 ZIP 的 SHA-256 成对保存和传入，摘要为 64 位小写十六进制，可带 `sha256:` 前缀。外层 ZIP、清单和各包的摘要以及 npm integrity 分别记录。

| Operation / 操作 | Inputs / 输入 | Outcome / 结果 |
| --- | --- | --- |
| Build / 构建 | `operation=verify`, no IDs or digests / 不填 ID 和摘要 | Full candidate with default options / 默认选项产出完整候选 |
| Read back / 公开回验 | `operation=verify`, `artifact_id`, `artifact_digest` | Verify the immutable public release / 只读核对不可变发行版 |
| Publish / 发布 | `operation=publish`, `artifact_id`, `artifact_digest`, `acceptance_artifact_id`, `acceptance_artifact_digest` | Publish the accepted bytes / 发布已验的原包 |
| Resume / 续发 | Same publish inputs plus `resume_artifact_id`, `resume_artifact_digest` / 原发布参数再加这两项 | Reconcile the interrupted attempt / 核实中断写入后续发 |

1. Run full verification. Save the ID and digest of `docwen-publication-RUN-ATTEMPT`, the source commit and the SHA-256 of the original `candidate.json`. Required jobs must pass. A package-only test may set `prior_source_run_id` on a fresh verify run. Matching, unexpired source checks for the same tree, lock and test workflow produce only `docwen-package-only-*` native outputs. A miss falls back to full checks. Leave this option and `macos_only` unset for a formal candidate.
2. Run the [required native scenarios](../release/acceptance-requirements.v1.json) against the exact candidate. Confirm native closeout for Windows, Linux, macOS and the client. Cover GUI, CLI, Machine, representative documents, upgrade and recovery, the separately built MSIX, and client installation, archive identity and both protocol views. Keep original receipts private. Supplement the baseline with affected OCR, Office, presentation, SmartDoc, IPC, notification and successful-warning paths. Record visible UI behavior and external dependencies separately.
3. Use the native evidence aggregator to check the actual files and original receipts. A repository maintainer with `maintain` or `admin` access dispatches [Candidate acceptance](../.github/workflows/candidate-acceptance.yml) on the default branch with the resulting compact JSON string in `declaration`. The [validator](../scripts/release/publication_acceptance.py) binds the repository, commit, tree, both versions, original candidate ID and digest, manifest digest, six archives, requirements digest, native closeout and all per-scenario receipt digests. Missing, failed or skipped results stop publication. The attestation establishes the origin of the maintainer's declaration. The private originals support the actual test claims. Save the ID and digest of `docwen-acceptance-RUN-ATTEMPT`.
4. After merge, select the original candidate commit again. The publisher checks that the default branch points to it, includes it as an ancestor or has the identical Git tree after a squash or rebase. It verifies all bytes, producer attempts, provenance, the successful acceptance workflow, its signer's run and both actor permissions. It preserves the original `origin.sourceRef` for provenance and creates a missing numeric tag at the original branch candidate commit. An existing tag must point there.
5. The `release` environment uses `GITHUB_TOKEN`. The publisher binds the draft to the candidate and acceptance record, checks every asset's size and digest and confirms immutability. The `post-verify` job independently downloads the seven hosted assets. Treat `published-awaiting-readback` as incomplete until the `verified` receipt confirms the public bytes and provenance.

1. 完整验证后保存 `docwen-publication-RUN-ATTEMPT` 的 ID、摘要、源码提交与原始 `candidate.json` 的 SHA-256。所有必需任务均须通过。仅测试原生包时，可在新验证中指定 `prior_source_run_id`。同一树、锁和测试工作流的有效源码回执命中后只生成 `docwen-package-only-*` 原生制品，未命中则回到完整检查。正式候选不填此项，也不选 `macos_only`。
2. 按候选提交中的[必测清单](../release/acceptance-requirements.v1.json)验证原包，确认 Windows、Linux、macOS 与客户端均已完成验收和原生收尾。覆盖 GUI、CLI、Machine、代表性文档、升级恢复、单独构建的 MSIX，以及客户端离线安装、归档身份和两个协议视图。原始回执私下保留。按影响补测 OCR、Office、演示文稿、SmartDoc、IPC、通知及成功警告，另记外部依赖与真实可见效果。
3. 原生验收汇总程序核对实际文件与原始回执后，由具备 `maintain` 或 `admin` 权限的维护者在默认分支触发 [Candidate acceptance](../.github/workflows/candidate-acceptance.yml)，把脱敏的紧凑 JSON 字符串传入 `declaration`。[校验器](../scripts/release/publication_acceptance.py)绑定仓库、提交、源码树、两个版本、原候选 ID 和摘要、清单摘要、六份归档、必测清单摘要、原生收尾及逐场景回执摘要。缺失、失败或跳过均阻断发布。来源证明覆盖维护者声明的来源和字节，实测结论仍须追溯私有原件。保存 `docwen-acceptance-RUN-ATTEMPT` 的 ID 与摘要。
4. 合并后仍选择原候选提交。默认分支须指向该提交、包含该祖先提交，或在压缩合并、变基后具有相同的完整 Git 树。发布器重验字节、生产尝试、来源证明、验收工作流结论、签名运行及发起人与重跑者权限。保留原始 `origin.sourceRef` 验证来源。分支候选缺少数字标签时在原提交创建，已有标签必须精确指向该提交。
5. `release` 环境使用 `GITHUB_TOKEN`。发布器把草稿绑定到候选和验收记录，检查各资产大小与摘要，确认公开后不可变。`post-verify` 独立下载七项公开资产。`published-awaiting-readback` 表示仍待回验，以 `verified` 回执确认公开字节和来源。

#### Recover without rebuilding / 不重建的恢复

For v3, public readback requires exactly one release body marker matching the SHA-256 of the original manifest. The automatic readback after publication also checks the original acceptance artifact ID and digest. A manually dispatched readback checks that the acceptance reference is well formed and remains unchanged across the tag and ID lookups. Identical package bytes cannot substitute for the candidate binding. A mismatch blocks verification and cleanup.

v3 公开回验要求发行说明中只有一条绑定标记，并与原清单的 SHA-256 匹配。发布后自动回验还核对原验收制品 ID 和摘要。手动回验检查验收引用格式，并确认按标签和 ID 两次查询的结果一致。即使各包字节相同，候选绑定不符也会阻断回验与清理。

A fresh publication cannot take over a matching draft. Before each creation request the publisher saves a random 128-bit `draftCreationId` with the pending operation and includes the same value in the release marker as `creation`. Recover the original progress containing that identifier and either its release ID or an unresolved draft creation. A different creation ID blocks recovery even when both sessions selected the same candidate and acceptance. Reconcile an interrupted upload or publish from that progress before any further write.

每次创建草稿前，发布器将随机生成的 128 位 `draftCreationId` 与待执行操作一同保存，再将同一标识写入发布正文标记的 `creation` 字段。恢复时必须使用含此标识的原始进度，其中还应有发行版 ID 或结果未明的草稿创建记录。即使两次运行选择了同一候选及准入记录，创建标识不同也不能接管草稿。上传或发布中断后，先按原进度核实结果，再决定能否继续写入。

Use a fresh receipt path for each inspection, publication and readback. Only explicit recovery can advance an unfinished progress record matching the original artifact byte for byte. Preserve terminal receipts unchanged. If draft creation lost its response before saving the ID, the publisher lists releases with draft access, finds a unique matching tag and reads back the ID to confirm the commit, candidate and acceptance binding. An unresolved write stays pending. Never repeat the creation request while its outcome is unknown.

每次检查、发布和回验都使用全新的回执路径。只有显式恢复才能续写与原进度制品内容逐字节一致的未完成记录。终态回执原样保留。创建草稿时若响应丢失且尚未记录 ID，发布器以可见草稿的权限分页查找唯一匹配标签，再按 ID 回读并核对提交、候选和准入绑定。结果不明时保留待核对状态，禁止重复创建。

Wait for the original progress owner to finish. Select its exact `docwen-publication-progress-RUN-ATTEMPT` ID and digest and reuse the original candidate and acceptance pairs. The [publication session](../scripts/release/publication_session.py) rechecks all three identities and reconciles uncertain tag, draft, upload and publish outcomes by reading first. It fills only missing files in the matching draft. Never overwrite public assets. If a required artifact expires, stop recovery. A replacement candidate needs fresh acceptance. The workflows request 30 days of artifact retention.

原进度所有者须已结束。使用精确的 `docwen-publication-progress-RUN-ATTEMPT` ID 和摘要，并保留原候选、原验收两组参数。[发布会话](../scripts/release/publication_session.py)复核三组身份，先读回结果不明的标签、草稿、上传和发布操作，只补齐匹配草稿缺失的文件。公开资产不得覆盖。所需制品过期即停止恢复，新候选重新验收。工作流申请保留制品 30 天。

每次发布或恢复都新建运行，禁止原地重跑。通过预检后，串行工作流以候选 ID 和上次进度 ID 标记本次使用，首次进度为 0。已有标记时必须找到最新的进度制品。标记和进度均需保留，标记中的 prepared.json 只证明预检，不能作为恢复输入。预检在登记前以硬链接初始化本次进度，登记成功后即使读取失败也上传进度。后续保存原子替换进度文件，预检文件保持原样。已登记使用但未保存新进度时按下述进度丢失流程停发。

进度和回读文件必须放在候选目录之外。恢复和公开回验核对版本标题、完整发布说明和对应源码链接，仅接受换行格式差异。自动回验从发布任务取得发布 ID 和草稿创建标识，读取远端前锁定两者。七项资产由独立回验任务使用 curl 从公开下载地址匿名取回，逐项核对长度和 SHA-256。下载后再次核对发布状态、说明和资产 ID，再签发回执。回执的 creationBasis 为 created 表示有原创建进度，已有公开版本或独立手动回验的 observed 仅证明观测一致。若运行器中断导致进度制品未保存，停止续发。保留草稿、标签和已上传资产，记录运行 ID、草稿 ID 和当前摘要，由仓库所有者核对原始运行与写入结果。没有可验证的原进度制品时不能接管草稿或重放创建请求，也不能通过修改标记继续发布。

Historical `docwen-publication-candidate-v2` inventories have four source inputs and five native archives. Use the compatible retrieval and readback tools for inspection only. The write path rejects v2, including interrupted v2 drafts. A platform receipt or `candidate-verified` inspection cannot authorize publication.

历史 `docwen-publication-candidate-v2` 含四项源输入和五份原生归档。使用相应的提取与公开回验工具只读核查。写入路径拒绝 v2，包括中断的旧草稿。单平台回执或 `candidate-verified` 检查结果均不能授权发布。

#### Retrieve candidate bytes / 取得候选原包

Run from the selected source checkout. Use a leased local directory with a separate receipt path. For the selected platform only, choose `windows`, `linux` or `macos`. The command verifies all required jobs, the attested manifest and checksum file, then the selected native archives. It retrieves the exact producer attempts without downloading the client or other platforms.

在所选源码检出中运行，使用带租约的本地目录，回执路径独立于该目录。单平台可选 `windows`、`linux` 或 `macos`。先核对全部必需作业和带来源证明的清单、校验文件，再按生产尝试提取并核对该平台原包，省去客户端和其他平台归档的下载。

```bash
python scripts/release/publication.py fetch-platform \
  --repository "$REPOSITORY" --version "$VERSION" --commit "$COMMIT" \
  --artifact-id "$ARTIFACT_ID" --artifact-digest "$ARTIFACT_DIGEST" \
  --platform "$PLATFORM" --directory "$PLATFORM_DIR" --receipt "$PLATFORM_RECEIPT"
```

For a complete local inventory including the client, use `fetch` with the same repository, version, commit, ID and digest and a new `--directory`. Run `inspect` with those inputs and a separate `--receipt`. A platform-only directory cannot pass full inspection. Download and provenance diagnostics identify the affected file, timeout or exit code and a bounded redacted error message.

如需包含客户端的完整本地清单，使用 `fetch`，传入同一仓库、版本、提交、ID 和摘要以及新的 `--directory`。用相同参数执行 `inspect` 并另传 `--receipt`。平台目录不能通过全量检查。下载和来源验证失败会记录对象、超时或退出码及脱敏、限长的错误原因。

Transient reads use bounded backoff and honor Retry-After. `fetch-platform` artifact transfers separately bound individual connection socket operations (30 seconds; DNS is bounded by the total deadline), read inactivity (120 seconds), and total transfer time (7200 seconds), configurable through `DOCWEN_PUBLICATION_CONNECT_TIMEOUT`, `DOCWEN_PUBLICATION_IDLE_TIMEOUT`, and `DOCWEN_PUBLICATION_ARTIFACT_TIMEOUT`. All overrides must be finite positive seconds. Transfers report byte progress every 30 seconds and retry up to five times within the total budget, obtaining a fresh signed URL and requesting only remaining bytes. Tokens and signed URLs are never written to the transfer journal or progress output. A server that ignores or contradicts a requested byte range fails closed. A separate, killable Python worker enforces the absolute total budget across DNS, TLS, response headers, body reads and retries. Storage reads honor HTTP CONNECT proxies discovered from environment/system settings, including proxy credentials, HTTPS_PROXY/ALL_PROXY precedence and port-qualified NO_PROXY; non-HTTP proxy transports are rejected explicitly. Proxy authorization is confined to CONNECT and GitHub authorization to the API request. Storage Retry-After is honored within the same budget. Verified archives extract through owned temporary members before atomic no-overwrite promotion; interrupted members are recreated without rewriting verified final members. Transfer journals and receipts use fixed-length temporary names bound to both target filename and content, with atomic no-overwrite promotion. Candidate and receipt storage must support hard links; receipt storage is probed before artifact downloads, with an explicit error for unsupported filesystems. The probe removes its own temporary files and never replaces an existing file. Transfer journals bind both sibling artifact IDs, digests and byte sizes and remain until the final receipt has been written.

An interrupted `fetch-platform` directory can be resumed with the exact same command only when its transfer journal and artifact identity match. Partial bytes are never accepted without the complete archive digest, package inventory, source and provenance checks. Unowned, corrupted or mixed directories remain errors; an already verified directory is revalidated without downloading again. Keep one active writer per candidate directory. This recovery applies to selected-platform retrieval; aggregate `fetch` retains its new-directory contract and 600-second default. Ordinary read recovery and uploads retain their existing 60/600-second defaults, configurable through `DOCWEN_PUBLICATION_READ_BUDGET` and `DOCWEN_PUBLICATION_DATA_TIMEOUT`.

单平台下载使用指定运行与尝试的 `docwen-publication-metadata-RUN-ATTEMPT` 和平台制品。元数据缺失时停止。完整目录重验后复用，中断目录只有传输日志和身份一致才能续传。每目录只允许一个写入者，候选与回执存储须支持硬链接。单次连接操作限 30 秒，读取停滞限 120 秒，总时限两小时，最多尝试五次。每 30 秒报告字节进度，续传核对 HTTP 字节范围，日志不保存凭据和签名 URL。上述环境变量可调整限时。全量 `fetch` 使用新目录，默认 600 秒。

### Independent MSIX channel / 独立 MSIX 渠道

The Windows producer attests its ZIP and `windows-candidate.json` before
uploading separate package and metadata artifacts. `publication.py fetch-platform
--platform windows` also accepts the exact `docwen-windows-<run>-<attempt>` artifact
ID and digest. It requires the same run's successful source gates and Windows package job,
checks the immutable artifact digests and both attestations, and emits a scoped
platform receipt with `candidateKind=windows-producer`. Linux/macOS package jobs
may still be pending or failed. This receipt supports native acceptance and MSIX;
it cannot be used as a full publication candidate. Older producers without the
independent metadata and attestations are rejected, not retroactively certified.

Windows 生产任务在上传前为 ZIP 和 `windows-candidate.json` 分别生成来源证明。
`fetch-platform --platform windows` 与 MSIX 工作流可直接使用该 Windows 制品的精确 ID 与摘要，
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

Dispatch [MSIX candidate](../.github/workflows/msix.yml) with the Windows producer or complete candidate's `artifact_id` and `artifact_digest`. The workflow verifies the portable bytes and builds the unsigned MSIX directly from the Windows ZIP. It records the archive digest, candidate identity, source commit and provenance receipt. The Store config's source version must match. The Store package has an independent version. Verify its build origin and installation for the required Windows `msix` scenario. Signing and Store submission are separate operations. The MSIX remains outside the seven public assets.

`build_msix.py` requires a new work directory, creates an ownership lease and removes that directory after success. It never resets an existing caller directory or overwrites an output package. Local raw work belongs below the governed workspace `temp`; failed or interrupted runs follow bounded retention.

The Store configuration must declare every shipped interface locale exactly once, using hyphenated language tags. The builder verifies this against `i18n/locales` and writes those declarations into the MSIX manifest. Store listing text and screenshots are managed separately in Partner Center. The screenshot renderer uses fictional Markdown/DOCX inputs in each interface language and preserves existing bundled template names; `--input document` and `--input file`, both with `--section none --width 900 --height 780 --device-pixel-ratio 2`, produce the two 1800×1560 showcase views without capturing a cursor. For the Markdown view, `--filter-selected-template` uses the real template search field to show only the selected template; `--show-recent-template` also populates the session history. Review the actual images for layout and language before upload.

手动运行 [MSIX candidate](../.github/workflows/msix.yml)，传入 Windows 生产制品或完整候选的 `artifact_id` 与 `artifact_digest`。核验后直接从原 Windows ZIP 构建未签名 MSIX，记录归档摘要、候选身份、源码提交和来源回执。Store 配置的源码版本须匹配，包版本独立管理。Windows 必测项 `msix` 须核实包来源与安装结果。签名和商店提交单独执行，MSIX 不列入七项公开资产。工作目录必须全新且带租约，成功后清理，拒绝重置已有目录或覆盖已有包。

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

### Store packaging fixes for an existing portable candidate / 复用便携包修复商店打包

The optional full `portable_commit` SHA defaults to the selected packaging commit. For packaging-only changes, supply the original portable SHA alongside the exact artifact ID and digest. A separate checkout supplies the original source inputs for v3 validation. Packaging still runs from the selected workflow commit. MSIX metadata records `packagingCommit` separately from `sourceCandidate.sourceCommit`.

可选的 `portable_commit` 默认为打包提交。仅修复商店打包时，除精确制品 ID 和摘要外，传入便携包原始完整 SHA。流程另行检出原提交供 v3 源输入校验，打包代码仍来自所选工作流提交。元数据分别记录 `packagingCommit` 和 `sourceCandidate.sourceCommit`。

The reserved package name (`Properties/DisplayName`) and application ID remain `DocWen`. Windows Shell reads `ms-resource:AppDisplayName` for the application and tile. The builder indexes only Shell icons and the generated `Resources.resw` strings, checks the detailed PRI dump and removes the temporary strings before packing. Each shipped language has a name. The default is `en-US`.

| Windows display language | Application and tile name |
| --- | --- |
| `zh-CN` | DocWen · 博文简记 |
| `zh-TW` | DocWen · 博文簡記 |
| Other supported languages and English fallback | DocWen |

PRI icon URIs use `/Files/assets/msix/...`. Physical paths use Windows backslashes. Run the Windows SDK tests in `tests/test_repo/test_msix_packaging.py` to check string candidates, icon qualifiers and native Appx access to every indexed icon. On installed candidates, check the Start menu name and icon under Simplified Chinese, Traditional Chinese and English. Confirm launch, the `docwen.exe` alias and the unchanged package identity. Review Store listing names separately in Partner Center.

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
It allows unaffected, already verified platform builds to remain unchanged. A full
candidate requires the three native producers and the TypeScript client producer from the same source and run.

After PyInstaller COLLECT, Mac packaging signs framework bundles inside out so their
resource seals describe the collected framework. Verification uses the framework bundle
as its subject, checks every Mach-O architecture and the outer app seal, and repeats these
checks after extraction and execution. Native LaunchServices/Cocoa settings startup,
six GUI conversions and an isolated-HOME default-profile conversion supplement the
frozen CLI cases. Both extracted packages run the Machine stdio checks using isolated profiles.
Each records the verified document digest. The receipt also identifies the software versions and actual source commit.

两个 Mac 原包解压后分别用隔离配置测试 Machine 标准输入输出协议，记录验证通过的文档摘要。桌面包另验原生 LaunchServices/Cocoa 设置启动、六个 GUI 转换和隔离 HOME 下的默认配置。任一失败均阻断候选。浏览器下载隔离、Gatekeeper 首启、菜单及拖放等交互须另验。仅选 `macos_only=true` 只能验证 Mac 包，不能生成完整候选或发布。


### Final package publication recovery / 最终包提交恢复

MSIX package bytes are copied into an owned staging directory on the destination filesystem and checked against the already built package before exclusive publication. Requested metadata, including the packaging commit, is part of the same completion boundary. The build lease cannot complete or remove its work before that receipt is committed. macOS similarly verifies both copied archives before exposing them and records the candidate as completed only after both archives and the requested report exist with their expected identities. Local recovery can reuse verified bytes while the original owned workspace and its records are intact.

MSIX 在目标文件系统的带租约暂存目录中复制已构建包，核对字节数与摘要后排他提交。所请求的元数据及 packaging commit 属于同一完成边界；回执尚未提交时，构建租约不得先记成功或清理工作目录。macOS 同样先核对两份复制归档，再公开文件，并在两份归档与报告均具备预期身份后才记候选完成。本地提交故障时，若原工作目录、所有权及记录均完整，可复用核验过的构建。

Partial copies remain owned staging files and never occupy a final package name. A later receipt/report failure can leave complete final artifacts; the retained publication record identifies those exact destination paths, byte counts, hashes and intended receipt content. Failure remains a failed gate. Existing unknown outputs are not overwritten; recovery must reconcile the retained identities rather than blindly retry into occupied names. Source-level filesystem fault injection does not establish Windows SDK, native macOS signing, Store or Gatekeeper acceptance.

部分复制仅留在有主暂存区，不占最终包名。后续回执／报告失败可能留下完整最终文件；保留的提交记录给出精确目标、字节数、摘要和预期回执内容，门禁仍为失败。未知已有输出不覆盖；恢复必须核对留存身份，不能盲目向已占名称重试。源码级文件系统故障注入不代表 Windows SDK、macOS 原生签名、Store 或 Gatekeeper 已验收。

On a hosted runner, a failed publication step attempts to save the staging record and package copies for seven days under `failed-msix-publication-<run>-<attempt>` or `failed-macos-publication-<run>-<attempt>`. For diagnosis, verify the run, commit and artifact digest, then compare each file's name, length and SHA-256 with `publication.json`. A copy may be partial. Never promote this evidence or recreate a success receipt from it. If the runner is lost or the original workspace cannot be reconciled, start a new packaging attempt and repeat acceptance for the new candidate. MSIX can still consume the same verified portable ZIP.

托管作业在提交失败后尝试将暂存记录与包副本单独保留七天。排查时先核对作业、提交和制品摘要，再按 `publication.json` 逐份核对文件名、长度和 SHA-256。副本可能不完整，仅用于排查，禁止直接发布或据此补写成功回执。运行器丢失或原工作目录无法核实时，需要重新打包并验收新候选。MSIX 仍可使用同一份已核验的便携 ZIP。

The optional successful-warning smoke selects the activity record by the conversion's operation ID and source path. It checks the exact raw warning among that record's warnings, and compares the displayed full details with the record's input, output, request summary and local details projection. An identical warning in another operation cannot satisfy this gate. This check is enabled only by the explicit successful-warning smoke or a nonempty expected-warning setting; it is not a default product rejection.

可选的 successful-warning smoke 按本次 operation ID 与源路径选择活动记录，核对该记录中的原始 warning，并将展示的完整详情与包含输入、输出、请求摘要及本地详情的记录投影全等比较。其它操作的同文警告不能满足本门禁。仅显式 successful-warning smoke 或非空 expected-warning 设置启用此检查，不属于默认产品拒绝条件。
