# 仓库级合同技能

`hetong-craft`是统一入口和甲乙方条款的唯一内容真源；`hetong-review`承接深度审核；`hetong-fast-xqy-v1`是按XQY八项框架及甲乙方立场交付宋体Word报告的快审子技能。Word文件操作统一调用`hetong-word`子技能。四者共同位于`.agents/skills/`。独立`hetong-server`已撤并，不再维护或加载其副本。

## 本地开发版 2.1.0-dev.6

- [以本任务用户指令为准](hetong-craft/references/user-instructions.md)。按用户亲自提出的纠正、保留和例外反查成品。区分续改、合并为一轮及按人处理批注。主合同、补充协议和银行样函分别落实各自承担的事项。
- [每版建新目录，按明确指令收尾](hetong-craft/references/task-files.md)。每版独立存放在 `产出/vN版本/`。说“对本任务进行收尾”就清掉本任务全部过程文件，保留原始输入和所有版本成品。普通交付不会触发删除。工具只处理经核实的逐文件清单，先预演再执行。

## 上一版 2.1.0-dev.5

沿用四个入口，按任务调用。

| 要做的事 | 入口与验收 |
|---|---|
| 从原件重做、延续修订、合并意见、审补充协议 | [多轮交接](hetong-craft/references/version-handoff.md)区分留痕底稿和上轮效果，复核原有保护范围和本轮最小增量 |
| 对比内部、实发与回传版本 | [分段对比](hetong-review/references/version-diff.md)分清发出前变化和本轮反馈。[未留痕检查](hetong-word/references/hidden-change-review.md)排除可对齐的相同历史段落，保留人工核对线索 |
| 只留修订、保留老批注，或快审双交付 | [留痕计划](hetong-word/references/docx-redline.md)逐项支持 `add_comment: false`。[外发复核](hetong-word/references/review-privacy.md)回读全部批注、回复和修订，编号映射只留内部 |
| 分批结算和减函 | [余额复算](hetong-review/scripts/README.md#分批预付款与保函余额)分开核对实际抵扣、函面余额及有依据的覆盖分配 |
| 挑选样本、制作脱敏副本或复用历史模板 | [选样与复用](hetong-craft/references/template-reuse.md)按实际交易机制归类。[模板核验](hetong-word/references/template-audit.md)检查 DOCX 和 ZIP，图片、业务语义和实际客户端仍须另核 |

## 采购保函模式罚则（2.1.0-dev.4）

craft、review和XQY共用[买方罚则规则](hetong-craft/references/buyer-penalty-policy.md)：默认罚则金额为保函额度减预付款；原合同对同一违约事项已有明显更高且有利的标准时保留。按实际基数、计日和上限比较，分别核对罚则、退款与银行承保；不以模板或保函覆盖压低原有保护，不套用于下游我方供货。Word技能继续按已定内容落实修订。

## 采购实务与审核补强（2.1.0-dev.3）

本版补全M08适用GPU测试及验收联动，统一M01/M18官方核验，并在[买方保函实务](hetong-craft/references/buyer-guarantee-practice.md)集中核对模板、单据封顶、索赔补正、减额和已赔付分账。保留M21/B02依法归责的双向无比例基准，补强多行开函、买方补差、到仓前锁货、通知及共管退款。新增[居间审核附录](hetong-craft/references/intermediary-review.md)，不新增技能或条款编号。

数字按[三重勾稽](hetong-craft/references/quantitative-review.md#金额三重勾稽各类合同共用)核对，责任上限与例外联查；让步记录不自动降低风险，未签模板与真实签署日期分开处理。红线交付附成品与基线计算的本轮插删统计，统计不设门槛。具体商业条件仍须本单确认，采购补差不传导到下游卖方责任规则。

## 默认修订颗粒度（2.1.0-dev.2）

四个入口共用[按修改事项分组的修订规则](hetong-word/references/docx-redline.md#三默认修订粒度按修改事项分组)：同一事项内适度合并，不同事项分别处理，保留原句骨架与有意义的未改原文；不硬性限定字数、修订条数、每段组数或变化比例。保持最小修改、最关键修改、最小批注原则。工具统计仅供复核，不因超过数值阈值再次请示；自动 diff 和自动附加批注不符合上述要求时，采用经过验证的适用路径。

## 甲方采购适配（2.1.0-dev.1）

三个合同入口共用[采购适配与参考表述](hetong-craft/references/buyer-procurement-guide.md)：区分期货、现货和混合批次，模板只借措辞；M01列明6＋12家银行及官方线上验真，M08补四类GPU压测，预付款与履约保函各自核对。保留最小关键修订和本单商业条件优先；不把某笔交易的署名、无批注、比例或期限固化为默认值。

## v2.0.2 审阅约束

四个入口共同执行[统一审阅输出规则](hetong-word/references/review-rules.md)：固定条款命中不自动批注；意见通常一两句且不转介文件；双交付的R编号及映射仅留内部，外发批注须独立完整；已有改文授权时对明确错误直接最小修订，中英以中文为准并同步；用户或流程要求简要报告时总篇幅最多2页，按实际渲染验页。明确只读/只批注和未确认商业条件仍受保护。

## Word操作与按需初始化

`2.0.1`起，Word深读、修订、批注、审阅隐私、成品验证与共用Office运行时由[hetong-word](hetong-word/SKILL.md)统一维护。其他入口需要时明确调用该技能，调用不等于派发子代理。旧craft脚本和参考路径保留薄兼容入口。初始化默认只检测；基础操作不需要LibreOffice，生成与预览组件按需选装。此处为技能工作流初始化，不宣称宿主会自动执行安装钩子。

## 双向廉洁合作条款

`2.0.0-dev.6`起，甲方新增M21/A25，乙方更新B02，均归入必要条款并采用同一份双方对等正文：禁止商业贿赂、依法认定人员行为归责、不为他方违法行为担保或代偿、区分正常交易与违法参与，并保留受影响部分解除及损失追偿。

## Word文档默认用WPS打开

`2.0.0-dev.5`起，各技能需要打开、查看或在客户端验收Word文档时，默认使用WPS；只有用户在本次任务中明确指定Microsoft Word程序时才使用它。共用[客户端规则](hetong-word/references/native-review-display.md)，不依赖未经核实的系统文件关联，不改操作系统默认设置；离线处理与LibreOffice无头预览保持原流程。

## Word审阅隐私铁律

`2.0.0-dev.4`起，无论直接调用hetong系列技能还是仅借鉴其方法，Word批注、回复、修订文字及理由都不得转介另一份文件，不透露内部报告/底稿的名称、路径、链接或索引。意见须独立完整；报告与批注的对应关系只留在内部记录。规则真源见[审阅隐私](hetong-word/references/review-privacy.md)。

## 目录与职责

本地开发版见[VERSION](VERSION)。`2.0.0-dev.3`新增[下游保函责任原则](hetong-craft/references/downstream-guarantee-policy.md)，三个技能共同引用：下游我方供货时，罚则以保函金额覆盖、出险走保函兑付、不另退预付款、不沿用历史比例罚则。[启用记录](hetong-craft/references/downstream-guarantee-policy.json)记载版本；新旧线程后续加载均适用，不按创建时间隔离，不批量发送刷新指令或唤醒已有聊天。只更新本地开发真源，不等同于发布正式标签或更新同事安装包。

```text
.agents/skills/
├── hetong-craft/
│   ├── SKILL.md
│   ├── references/   # 五模式、索引、类别选择与Word兼容入口
│   │   └── clauses/  # buyer/与seller/，一类一个Markdown正文文件
│   ├── scripts/      # 类别筛选、受理与旧工具兼容入口
│   ├── assets/
│   └── evals/        # 通用与买卖合同虚构场景
├── hetong-review/
│   ├── SKILL.md
│   ├── references/   # 深度审核、对比、关闭核验、法源与保护机制
│   ├── scripts/
│   ├── assets/
│   └── evals/
├── hetong-word/
│   ├── SKILL.md
│   ├── references/   # Word操作、验证与按需初始化
│   ├── scripts/      # 唯一Word/Office实现、分层依赖检测与选装
│   └── assets/
└── hetong-fast-xqy-v1/
    ├── SKILL.md
    ├── references/   # 八项重点、Word版式与输入规格
    ├── scripts/      # 同源Word/Markdown生成及验证
    ├── assets/       # 纯虚构示例，不含真实交易
    └── evals/        # 行为场景；预期不代表模型实测
```

不按宿主复制实现；支持项目skills发现的宿主从同一目录读取。应从本仓库或其子目录启动/指定工作区。历史调用名称可由craft承接，但不恢复旧独立入口。

## Claude Code CLI 与桌面端

Claude Code 使用项目级 `.claude/skills/` 发现技能。本仓库在该目录为 `hetong-craft`、`hetong-review`、`hetong-fast-xqy-v1`、`hetong-word` 设置相对软链接，目标仍是本目录的原文件；修改本目录即可更新两端，无须复制技能或上传合同资料。根目录 `CLAUDE.md` 以 `@AGENTS.md` 导入统一规则。

- CLI：在本仓库或其子目录运行 `claude`，使用 `/hetong-craft` 或 `/hetong-review`，也可直接说明合同任务。
- 桌面端：在 Claude 的 **Code** 页选择本仓库作为本地项目，新建会话后输入同样的命令。此连接适用于 Code 本地会话，不等同于 Chat、Cowork 或云端账号技能安装。
- 原生子代理：项目提供 `hetong-worker`，其定义软链接到 `hetong-craft/agents/claude-hetong-worker.md`。显式 `model: inherit` 并预载 `hetong-craft`，按[协作规则](hetong-craft/references/agent-collaboration.md)交接，避免全局子代理默认模型替代主模型。未设置提权、自动放行或全局模型变更。
- 工作树：CLI 2.1.277 及以上在工作树根目录没有 `.claude/skills` 时可读取主检出的技能；已有自己的目录时只读工作树内那一份，不会自动追踪主检出的后续修改。当前桌面 Code 启动的工作树从主检出读取技能等项目配置，`CLAUDE.md` 则仍取工作树版本。不要在 CLI 工作树留下不完整的同名目录；本地直开本仓库可直接使用当前开发版。

软链接只做发现适配；正式分发时必须同时包含链接及 `.agents/skills/` 目标。在不支持软链接的环境应使用宿主支持的安装方式，不能把链接文本当作技能内容。规则导入使用普通文本，兼容不能创建软链接的系统。

发现机制、规则导入和桌面端范围分别按 [Skills](https://code.claude.com/docs/en/skills)、[项目规则](https://code.claude.com/docs/en/memory#share-one-file-with-other-coding-tools)、[Desktop](https://code.claude.com/docs/en/desktop#use-skills) 与 [工作树](https://code.claude.com/docs/en/worktrees#what-worktrees-share-with-the-main-checkout) 官方说明核对；宿主加载能力须以实际版本探针为准。

## 调用与条款选择

真实合同先执行[受理工具与宿主交互](hetong-craft/references/host-intake.md)。PiDeck项目扩展为`hetong_intake`/`hetong_clause_categories`（保留`hetong_buyer_categories`兼容名）提供原生问答和多选，`.pi/extensions/hetong-intake.ts`仅链接到craft中的适配器；不依赖PiDeck全局内置问答扩展是否启用。Claude桌面Code和CLI由主代理使用`plan --host claude → AskUserQuestion → accept`原生交互，也可调用项目命令`/hetong-intake`。甲方先选A—D保交付/资金共管组合，再复选必要、一般、其他（附“其余类别均不选”）；不因五类数量自动转网页。两者共用问题、类别数据、回执及权限检查，不按模型品牌分支；DeepSeek-V4.1-Flash的调用行为须单独实测。

PiDeck需在本仓库根目录启动新会话并允许项目扩展；从未加载项目扩展的子目录启动时走本机表单后备，不宣称已弹原生界面。已有会话的重载仍按用户要求，不自动刷新。

- `请用hetong-craft审核这份采购合同，我方是买方，先只审不改。`
- `我方为甲方，本次预设条款选保交条款和必要条款，按已确认条件另存修订批注版。`
- `请用hetong-craft审核销售合同，我方是乙方，核对B01—B11。`
- `请对比这两版合同，并检查有没有没有修订记录的直接改文。`
- `xqy快审，合同位置：……。`（或显式`$hetong-fast-xqy-v1`／Claude的`/hetong-fast-xqy-v1`）
- `xqy快审，站乙方立场，合同位置：……。`（在对应论述中突出本方固定条款）

XQY快审保留八项顺序，按本次甲方／乙方及实际买卖角色切换方向，并突出本方固定条款。默认交付两份Word：11pt宋体的详细审核报告，直接给出文字修订建议；保留无须修改的原文及历史的修订批注副本，简述注意或修订点。两份在内部按R编号映射；批注直接写清意见，不写R问题编号或报告指引。遵守已有类别选择／排除，不弹整套问卷、一般建议不自动改写正文；明确错误按统一规则直接纠正。普通审核仍按原流程执行。详见[快审子技能](hetong-fast-xqy-v1/SKILL.md)。

甲方按[类别选择](hetong-craft/references/buyer-category-selection.md)多选，乙方通过同一受理核心选择本方现有类别，再读取选中条款。当前[条款目录](hetong-craft/references/buyer-clause-catalog.json)保留原A01—A24的20项整合条款，新增M21/A25后共21项，按保交、必要、一般、其他、共管分类；不默认全选，不自动带入未选类别。乙方B01—B11及说明也在craft中，按用户逐条改稿分为必要10项、其他1项。内容以craft为准，review不复制第二份。

[买卖条款使用指南](hetong-craft/references/trade-clause-guide.md)负责角色和适用边界。目录归并不把服务器品名、SN、压测等要求泛化为所有合同义务。类别选择不是商业条件确认，也不是追加或删除条款的授权。

[按需协作](hetong-craft/references/agent-collaboration.md)按本次有效的协作指令选择模型，未指定时沿用主模型。[原生审阅显示](hetong-word/references/native-review-display.md)只在Word/WPS能力范围内指定；不能安全设置时保留原样并继续，不向正文加字色、底纹，也不改变历史作者。

## 履约时间轴共用规范

用户要求时间轴，或需要看清付款、交付、担保及开票的联动时，三个入口均引用craft的[合同履约时间轴规范](hetong-craft/references/contract-timeline.md)，不另建重复子技能。固定日期栏＋三栏正文，默认A4版心159.2mm，四列22／52／50／35.2mm，末栏“发票（万元）”，无合并标题行，每要点独立换行；区分应付、已付、待退和资金占用。

[Markdown虚构示例](hetong-craft/assets/contract-timeline-example.md)可独立阅读；[HTML模板](hetong-craft/assets/contract-timeline-template.html)内嵌样式、离线打开及打印，Word采用固定列宽表格。完整图放分析报告或获准附件，批注只写具体问题；示例数值不能成为商业默认值。此为履约事件图，不是`word_reader.py`的作者修订活动时间线。

## 维护与验证

环境配置统一使用[hetong-word初始化](hetong-word/references/environment-init.md)，Windows使用[PowerShell入口](hetong-word/references/windows-setup.md)。默认只检测core，不安装依赖或要求LibreOffice；generate、render、office按需选择，安装Python依赖和LibreOffice使用独立开关。字体与原生客户端单独核验。

保持相对引用有效，真实合同和任务成果不得混入技能包。Office环境放在用户数据或任务产出目录，技能中不放缓存、锁文件或虚拟环境。每次改动后运行：

```bash
python3 .agents/skills/hetong-craft/scripts/test_task_files.py
python3 .agents/skills/hetong-word/scripts/test_init.py
"$PY" .agents/skills/hetong-word/scripts/test_audit_template.py
"$PY" .agents/skills/hetong-word/scripts/test_brief_report.py
python3 .agents/skills/hetong-craft/scripts/test_hetong_redline.py
python3 .agents/skills/hetong-craft/scripts/test_word_reader.py
python3 .agents/skills/hetong-craft/scripts/test_office_kit.py
python3 .agents/skills/hetong-craft/scripts/test_platform_compat.py
python3 .agents/skills/hetong-craft/scripts/test_review_audit.py
python3 .agents/skills/hetong-craft/scripts/test_hidden_change.py
python3 .agents/skills/hetong-craft/scripts/test_buyer_clause_select.py
python3 .agents/skills/hetong-craft/scripts/test_clause_library.py
python3 .agents/skills/hetong-craft/scripts/test_hetong_intake.py
python3 .agents/skills/hetong-craft/scripts/test_intake_redline.py
python3 .agents/skills/hetong-review/scripts/test_review_kit.py
"$PY" .agents/skills/hetong-fast-xqy-v1/scripts/test_build_report.py
"$PY" .agents/skills/hetong-fast-xqy-v1/scripts/test_build_bundle.py
```

快审生成、模板核验及简报测试中的`PY`使用现有Office Python（需要python-docx）。涉及路由、目录或frontmatter时，另做宿主发现与加载探针，确认发现craft、review、fast-xqy-v1和word四个入口且引用可读，无旧server入口。更新后的核验使用独立新进程；是否刷新已有对话按用户指令，不把发送刷新消息当成加载成功。

涉及受理交互时，加载探针不构成验收：另验证PiDeck/Claude桌面界面、目标模型实际调用、两项以上同时选择及回传、取消/空选/超时和禁止越权写入。记录软件版本、模型实际标识、真实界面与模拟测试的区别。

环境变化后按实际启用能力运行回归；完整Office能力再运行`hetong-word/scripts/office_kit.py doctor --full`。显示与实机兼容必须据实际证据报告，脚本通过不等于Word/WPS界面已验证。

开发和发布规则见[DEVELOPMENT.md](DEVELOPMENT.md)。历史验证不替代当前验证，当前记录见[VALIDATION.md](VALIDATION.md)。

检查各技能 `evals/*.json` 的全部场景，含买方采购与罚则、下游保函、[近期工作流](hetong-craft/evals/recent-workflows.json)、[指令与收尾](hetong-craft/evals/instruction-workflows.json)、审核和快审。场景中的`files`均相对各自技能根目录解析；行为评测记录与单元回归结果分开，不能将预期答案当实际通过。

甲方采购本轮场景见`hetong-craft/evals/buyer-procurement-evals.json`，覆盖现货、仅预付款担保、双保函、法定不可抗力和最小修订；实际运行范围另记于`VALIDATION.md`。

## 正文与批注维护

甲乙方条款均在`hetong-craft/references/clauses/`按一类一个Markdown维护；JSON只存索引，旧整合预览和乙方基线文件仅保留入口。正文调整不要求改SKILL.md；改名、增删或移动条款后执行`buyer_clause_select.py --side seller reindex`预览（甲方使用`--side buyer`），核对后加`--write`更新索引，再运行`validate`。完整目录必须随技能一并打包，不能仅分发SKILL.md或JSON索引。

新增批注执行[统一触发标准](hetong-craft/references/comment-policy.md)：已符合固定条款且无需改动不批注；真实问题、必要的增删修订和错字按授权处理。内部覆盖记录与Word批注分开；本轮必要说明和历史批注继续保留；修订已清楚表达时不重复批注。
