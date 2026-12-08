# llm-auto：纯文字 LLM 市场利率采集

使用本机 Ollama 读取银行网页文字、HTML 表格和 PDF 文本，生成调研表和彩虹表。模型请求只含文字；截图仅保留产品表、必要说明区域和 PDF 整页，供人工查看，同一表或 PDF 页的文字任务共用图片，不再逐行逐格截图。网页原文、原始 PDF 和校验值仍保存。图片型 PDF、没有可读文字的来源或未通过核对的结果会提示处理，不生成虚构的视觉结果。

完整流程保留 SGD 促销、挂牌、外币促销、Premier Rates、人工修正、历史滚动、两份 Excel 的插表适配，以及两套格式整理。结果一次交付四份文件：全量调研、全量彩虹表、格式对齐调研、格式对齐彩虹表。原模板和底稿不覆盖。

## 下载哪个文件

打开 [v0.2.1 发布页](https://github.com/ZeyuLi-ntu/llm-auto/releases/tag/v0.2.1)。交接到新电脑时，通常只需下载下面第一项。

| 文件 | 用途 |
| --- | --- |
| [框架与四份 Excel](https://github.com/ZeyuLi-ntu/llm-auto/releases/download/v0.2.1/llm-auto-v0.2.1-with-excel-20261203.zip) | 推荐安装包。附 2026-12-03 的四份 Excel，首次安装会自动选同一期两份全量表作为底稿。 |
| [截图和运行档案](https://github.com/ZeyuLi-ntu/llm-auto/releases/download/v0.2.1/llm-auto-run-records-20261203.zip) | 需要查看同一期银行截图、PDF、日志和核验报告时下载。可以单独解压。 |
| [SHA256SUMS.txt](https://github.com/ZeyuLi-ntu/llm-auto/releases/download/v0.2.1/SHA256SUMS.txt) | 两个 ZIP 的校验值。可以用 PowerShell 的 `Get-FileHash -Algorithm SHA256` 检查下载文件。 |

发布页的 `Source code (zip)` 和 `Source code (tar.gz)` 由 GitHub 自动生成，适合取版本源码。框架安装包包含交接用 Excel，模型由目标电脑自行下载。

## 在另一台电脑安装

GitHub 发布包的选择、校验及下载步骤见 [GitHub 下载与复现](docs/GitHub下载与复现.md)。

完整流程需要 Windows 10/11、Python 3.11+（本次测试使用 3.12）、桌面 Microsoft Excel、Google Chrome、Ollama 和可访问银行官网的网络。Chrome 用于 OCBC 外币挂牌，其他采集也会使用首次安装配置的 Playwright Chromium。电脑需要能在当前用户下启动桌面 Excel。框架独立运行，无需 Codex、Node.js 或 OpenAI API。

1. 下载仓库并解压到本地可写目录，例如 `D:\llm-auto`，不要放在压缩包内运行。
2. 安装 Python（启用 Python Launcher 或加入 PATH）、桌面 Excel（完成首次启动和激活）、Google Chrome 和 Ollama。
3. 双击 `首次安装.cmd`。它会找可用的 Python 3.11+，建立本项目的 `.venv`，按 `requirements.lock` 安装依赖和 Chromium，并创建本机配置。
4. 按下方教程安装 Ollama 和 `qwen3.5:4b`。已安装的同名权重可以复用。模型权重由 Ollama 在目标电脑下载。
5. 双击 `检查本机运行环境.cmd`。检查通过后运行 `一键运行.cmd`。环境检查会启动两种浏览器及桌面 Excel，并让本机模型返回一条结构化回答，记录在 `data/standalone-check.json`。
6. 用目标电脑的日常账号做一次完整实时采集，确认四份 Excel 可打开、资料日期正确，并阅读同目录的业务完整性报告。此步骤验证目标网络和当前官网，离线自测只验证 Excel 生成与适配。

也可以在项目目录打开 PowerShell：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/install.ps1
ollama pull qwen3.5:4b
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/run_all.ps1 -Check
```

Ollama 采用本机回环地址，默认 `http://127.0.0.1:11434`，禁止云端回退。模型目录位于其他磁盘时，仅在 `config/ollama.runtime.local.json` 设置本机路径；该文件不会上传。硬件性能影响速度，未承诺所有电脑使用相同耗时。

### Windows 安装 Ollama 和模型

1. 从 [Ollama 官方 Windows 下载页](https://ollama.com/download/windows) 下载并运行 `OllamaSetup.exe`，然后从开始菜单打开 Ollama。若需要复现实测版本，使用 [Ollama 0.34.4 官方发布页](https://github.com/ollama/ollama/releases/tag/v0.34.4)。
2. 打开一个新的 PowerShell 窗口，依次执行：

   ```powershell
   ollama --version
   ollama pull qwen3.5:4b
   ollama list
   ```

3. 在列表中确认有 `qwen3.5:4b`，再双击项目的 `检查本机运行环境.cmd`。检查会用模型转录一张测试利率表，通过后再运行 `一键运行.cmd`。
4. 若找不到 `ollama`，重新打开 PowerShell 并确认 Ollama 已安装。若提示找不到模型，确认 `ollama pull` 和框架连接的是同一个本机服务。若旧版服务占用端口，可退出旧版 Ollama，或在 `config/ollama.runtime.local.json` 中为框架指定 `binary` 和 `version`。模型需换盘时，先按 [Ollama Windows 文档](https://docs.ollama.com/windows#changing-model-location) 设置 `OLLAMA_MODELS` 并重启 Ollama，再下载模型。

默认模型为 [`qwen3.5:4b`](https://ollama.com/library/qwen3.5:4b)。框架只发送文字给本机服务。启动测试通过后，仍应在目标电脑验收一次银行实时采集。

模型服务能连接，不代表显卡已启用或复杂结构化输出已通过验证。2026-10-13 实际采集中，本机原安装的 Ollama 0.18.2 使用 CPU，并在报价表请求中返回了带 Markdown 外壳的非 JSON 响应；独立 Ollama 0.34.4 配合相同 `qwen3.5:4b` 权重，已确认使用 RTX 4060 并通过该来源核对。`scripts.probe_local_model` 可保存格式探测和实际 GPU 状态；还需要以真实银行表格做完整验证。独立运行程序可在本地配置的 `binary` 中使用相对于项目根目录的路径，运行程序和模型权重均不进入源码仓库。显卡诊断见 [Ollama 官方说明](https://docs.ollama.com/troubleshooting)。

## 模板、底稿与适配规则

| 文件 | 作用 |
| --- | --- |
| `inputs/bank-links.xlsx` | 银行来源链接 |
| `inputs/baseline-report.xlsx` | 完整调研历史底稿，包含业务结构及明细 |
| `inputs/baseline-rainbow.xlsx` | 完整彩虹历史底稿 |
| `templates/report-format.xlsx` | 调研展示样板 |
| `templates/rainbow-format.xlsx` | 彩虹展示样板 |
| `config/workbook-policy.json` | 银行、产品、币种、期限及展示口径 |
| `examples/expected/` | 历史格式示例，不能当作新采集结果 |

随附 Excel 是 2026-10-08 历史资料及指定样板；不代表当前利率，也不自动登记为用户批准的历史。`config/assets.json` 记录资产校验值。首次运行自动使用项目内底稿，不依赖旧项目的 `runs`、`outputs` 或 `latest` 指针。

环境检查会显示底稿中已有的错误值和外部工作簿链接。迁移实际业务时优先成对使用最近确认的全量工作簿。若外部引用仍需使用，请一同准备原文件，并核对引用。

更换底稿请双击 `选择处理文件.cmd`；更换样板编辑 `config/format-templates.local.json`。相对路径按项目根目录解析。下次采集应选择两份“全量”文件。格式对齐调研保留“本期专属明细”供 Premier 联动，但删除其他采集辅助明细，仍不适合继续作为采集底稿。

“沿用上次完整输出”只读取最近一次完成交付的两份全量 Excel。首次运行使用仓库底稿。要接续原电脑的历史，请同时带上最近一对已确认的全量 Excel，在新电脑通过“选择处理文件”指定。未完成任务的续跑依赖原路径和整套证据，在新电脑应使用选定底稿启动新任务。

## 修改利率链接与 Premier 明细

打开 `inputs/bank-links.xlsx`，在“工作表1”按银行、币种、促销/挂牌找到对应行，直接修改 **D 列网址**，保存并关闭 Excel，然后启动新采集。网址显示文字优先于单元格内旧超链接；清空网址会提示缺失，不会悄悄使用旧链接。A/B/C 列是来源身份，移动时请移动完整银行区块，勿单独排序网址列。程序不再依赖固定行号。

固定条款、产品说明等入口统一放在同一工作簿的 **“补充来源”D 列**，C 列来源编号保持不变。网页中每期更新的公告和条款附件，仍从表内登记的官方入口发现并记录到本次采集证据。更换网址不会自动改变页面结构适配；若新版页面找不到完整表格、币种或期限，程序会提示核实。继续旧任务使用其已有证据，改链接后要启动新任务。

全量调研和格式对齐调研的 `Premier Rates` 都以公式引用各自工作簿内的 **“本期专属明细”**。可在该页 **J 列**修改本期年利率，例如输入 `3.50%`；对应展示单元格会随 Excel 自动计算更新。空白显示 `-`，`0%` 保留为零；记录丢失或重复时显示“待核实”。公式按记录编号匹配，排序明细不会串客群。A 列编号不要手改；新增产品、改变金额档或资格后请重新生成。手动编辑输出表只影响该文件，需要跨期保留的修正仍走框架的人工修正流程。

保留的规则包括金额上下限及开闭边界、实际期限与展示期限映射、CNH/CNY、产品/客群/渠道区分、DBS 挂牌加点公式、Personal 主报价和排序、专属客群报价、同日更新与跨日插列、历史公式、涨跌箭头、同银行分块、Premier 同步、条款与公告日期。新增银行结构、未知币种或全新模板仍需要修改映射；不能自动适配任意 Excel。

## 日常操作

### 找回交付和历史记录

| 要找的内容 | 从哪里打开 |
| --- | --- |
| 随包的四份 Excel | `inputs/latest-20261203/`。两份全量版用于接续历史，两份格式对齐版用于查看和交付。 |
| 换电脑前的截图和日志 | 解压运行档案 ZIP，打开 `运行档案/20261203/打开运行档案.html`。保留档案的目录结构，路径会随解压位置自动匹配。 |
| 新一次运行的四份 Excel 和报告 | `outputs/all-日期-时间-编号/`。先看 `业务完整性检查.html`，再从 `查看运行记录.html` 查来源和阶段日志。 |
| 本次任务尚未完成的日志 | `runs/all-日期-时间-编号/`。同一天排除临时故障后，可双击 `继续上次全量任务.cmd`。 |

装到新目录时，安装程序会从包内的 `config/input-workbooks.example.json` 生成本机配置。覆盖已有安装时会保留原有设置，请用 `选择处理文件.cmd` 重新指定底稿。截图日志档案用于追溯，接续采集请从全量 Excel 启动新任务。

### 常见问题

| 现象 | 处理方法 |
| --- | --- |
| Ollama 已启动，环境检查仍失败 | 运行 `ollama list` 确认 `qwen3.5:4b` 在框架连接的同一服务上。查看 `data/standalone-check.json` 确认端口、模型和结构化测试结果。 |
| 提示彩虹表或调研表结构不同 | 在 `选择处理文件.cmd` 中成对选择同一期的两份全量 Excel。 |
| OCBC 外币挂牌取不到数据 | 确认 Google Chrome 可启动，检查官网能否加载利率区，并查看本次运行的 OCBC 日志。 |
| 文件生成，但报告有待核项 | 在业务完整性报告里核对涉及的银行、币种和期限。失效网址可改利率链接表，改好后启动新任务。 |

### 运行入口

- `一键运行.cmd`：访问官网并执行全部采集与输出。
- `继续上次全量任务.cmd`：从新项目中已有任务的失败阶段继续。
- `全部重新生成.cmd`：使用新项目已保存的来源重新生成，首次运行没有来源时会提示先采集。
- `人工修正入口.cmd`、`挂牌人工修正入口.cmd`、`外币促销人工修正.cmd`：核实来源后确认、修正、排除或补录。
- `确认本期作为历史底稿.cmd`：检查后主动登记历史；运行程序不会自动批准。
- `整理调研表格式.cmd`：独立整理已有的完整调研表。

原始来源、模型响应、核验结果及修正记录分别保留。取消 VLM 后采用文字与原文绑定、表格行列校验、金额和单位规则、重复/缺失检查及人工复核；单模型结果不能视为准确率保证。旧双路运行记录和旧模型缓存不作为纯 LLM 的通过记录。

网页和 PDF 遇到连接重置、超时或临时服务错误时，每个请求最多尝试 3 次。仍失败时，统一任务管理器保存进度，等待 15、30、60、120、180 秒自动续跑失败步骤；本地模型连接失败会尝试启动本项目模型服务。达到上限或关闭程序后，可双击“继续上次全量任务”。进度存入本轮 `tasks.sqlite3`，已完成银行和外币步骤复用保存资料；永久性错误不盲目重试。

BEA、CIMB 等挂牌来源在入口检查后更新时，程序按银行刷新本轮登记的来源、重新采集，再进入原有文字模型核验；不会把旧模型结果当作新资料的通过记录。每家银行每次运行最多刷新 2 次，持续变化则暂停并保留已成功银行的资料，稍后可继续。来源刷新沿用本次任务冻结的链接；要采用手动修改的新链接，请启动新采集。404、访问验证、页面结构无法识别等问题不会被当成断网无限重试。

恢复记录保存在本次任务的 `network-recovery.jsonl`、挂牌分银行目录的 `recovery.json` 和来源版本记录中；成功交付的“查看运行记录”会一并收录。当日未完成任务继续原进度；隔日继续仍会保留旧任务并重新采集当天资料，避免混合日期。

主要 HTML 挂牌采集按产品标题、币种及表头内容定位，容忍无关表格插入和表格顺序调整。业务完整性核验生成 `rates-ledger.json`、`business-completeness.json` 和 `业务完整性检查.html`：检查来源身份、记录冲突、资料日期、输入要求范围及未写入原因。未知期限、行列不完整或歧义结构不会被静默忽略。仍保留纯本机 Ollama、全部模板和两份 Excel 的业务适配；有缺项的结果明确显示 `completed_with_issues`。

## 独立验证

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests
.\.venv\Scripts\python.exe -m scripts.probe_local_model --out data/model-probe
.\.venv\Scripts\python.exe -m scripts.self_test
```

`self_test` 使用仓库内标明“测试专用”的历史数值，实际运行三种输入表生成、两份 Excel 插表、公式重算、保存回读、Premier 同步、格式整理与四份输出检查。结果位于 `data/self-test-*`，不能当作本期市场报价。它不联网采集，也不批准历史；真实模型和环境分别由前两类工具检查。完整官网实时采集是否通过，应以具体一次运行日志为准。

## 文件边界

代码、配置示例、模板、底稿、业务测试和小型历史测试资料纳入仓库。`.venv`、运行输出、缓存、日志、人工审计、本机配置、模型权重、旧视觉运行记录和旧项目快照不纳入。克隆后重新安装依赖；不要复制另一台电脑的虚拟环境。

详细使用见 [一键运行说明](一键运行说明.md)、[模型配置](docs/本地模型操作说明.md)、[调研格式规则](docs/调研格式整理程序.md)、[彩虹格式规则](docs/彩虹表格式整理程序.md)。
