# review_kit.py

纯 Python 标准库（Python 3.9+）、无网络、对合同输入只读。所有写入都只发生在用户显式指定的 `-o` 输出文件，且输出路径不得覆盖输入。

用途：把“原件未变、docx 有哪些易漏内容、数字是否独立复算、报告字段是否齐全”变成可复核记录。
它不做 OCR、不判断法律结论，也不替代对合同全文的人工/模型逐条阅读。

## 1. 审核开始：基线指纹与 docx 覆盖风险

```bash
KIT=<技能目录>/scripts/review_kit.py
python3 "$KIT" fingerprint 原件/合同.docx 原件/附件.docx -o baseline.json
```

输出每份文件的 SHA256、大小和修改时间。docx/dotx 还检测：

- 插入、删除、移动等修订痕迹；
- 页眉页脚、脚注尾注、批注、隐藏文字、文本框、嵌套表格；
- 图片、嵌入对象和 altChunk。

`warnings` 只表示需要额外覆盖，不表示文件无效。普通 `extract` 可能把未接受插入当正文、遗漏删除文字或嵌套表格，因此须先确认签署基线，再决定提取方式。

## 2. 数字候选台账

对 `docx_tool.py extract` 生成的文本、Markdown 或 txt 执行：

```bash
python3 "$KIT" numbers 全文.txt -o numbers.json
python3 "$KIT" numbers 全文.txt --markdown -o numbers.md
```

同时捕捉 ASCII/全角数字、中文数字金额和“百分之……”、财务上下文及 `P0001` / 表格定位。
这是高召回候选清单，会包含与计算无关的条款号和日期；必须逐条筛选语义，不能拿它直接当风险结论。

## 3. Decimal 复算

```bash
python3 "$KIT" calc-tax --net 100000 --rate 6%
python3 "$KIT" calc-tax --gross 113 --rate 0.13
python3 "$KIT" sum --values 113000 10600 --compare 123000
```

`--rate` 用 `6%` 或 `0.06`，不要写裸 `6` 表示 6%。默认按 `ROUND_HALF_UP` 保留两位小数，可用 `--places 0–6` 调整。
税率适用是否合法必须另行核验；算术正确不证明税务处理正确。

复算结果可用 `-o calculation.json` 留存，再把公式、输入、结果和差异写入报告数字底稿。

### 分批预付款与保函余额

`prepayment-guarantee-check` 只处理明确输入的事件台账，不读取或修改合同，也不推断验收、抵扣、银行减额或跨函关系。输入必须显式给出计算范围；每个预付款批次的 `principal` 是本批已付款本金，`payment` 事件合计必须等于它。只有 `offset`、`refund`、`compensation` 扣减预付款未冲本金，三者均不能超过当前余额。

每批按凭证顺序输入，未付款不得提前冲抵。每份保函首笔必须为唯一的 `issued` 事件，状态 `issued` 仅说明已开立，不代表已生效或必能索赔；`actual_reduction`、`claim_payout` 按各自明确的金额扣减保函余额。`expired` 必须是最后一个事件，并一次性明确核销当时全部剩余余额；部分减额应使用 `actual_reduction`，到期后不能继续产生事件或覆盖。`claim_payout` 不自动生成预付款的 `compensation`，避免重复扣减；两者需分别记录。

`coverage` 是必须显式提供的覆盖映射；工具不会把某份保函余额自动分配给任何预付款。缺口按“该批未冲本金－显式覆盖额”计算，且显式覆盖额不得超过对应预付款未冲本金或对应保函余额。只有已查明确无覆盖，或计算明确标注的零覆盖假设时才传 `"coverage": []`。覆盖关系不明时只列两边实账及待核项，不能把未知填为零来报告确定缺口。每个时点分别取截至当时的事件和当时的分配，分币种、分单位复算。

示例（金额均为虚构）：

```json
{
  "scope": {"prepayment_ids": ["PP-01"], "guarantee_ids": ["BG-01"], "currency": "CNY", "unit": "元"},
  "prepayments": [{
    "id": "PP-01", "principal": "1000",
    "events": [
      {"id": "PP-01-P", "type": "payment", "amount": "1000"},
      {"id": "PP-01-O", "type": "offset", "amount": "300"},
      {"id": "PP-01-R", "type": "refund", "amount": "100"},
      {"id": "PP-01-C", "type": "compensation", "amount": "50"}
    ]
  }],
  "guarantees": [{
    "id": "BG-01", "events": [
      {"id": "BG-01-I", "type": "issued", "amount": "800"},
      {"id": "BG-01-R", "type": "actual_reduction", "amount": "100"},
      {"id": "BG-01-P", "type": "claim_payout", "amount": "50"}
    ]
  }],
  "coverage": [{"id": "CV-01", "prepayment_id": "PP-01", "guarantee_id": "BG-01", "amount": "500"}]
}
```

```bash
python3 "$KIT" prepayment-guarantee-check prepayment-guarantee.json -o prepayment-guarantee-check.json
```

输出含每批 `unoffset_principal`、`coverage`、`gap`，每函 `balance`、`allocated_coverage`、`unallocated_balance`，以及总计。`scope.currency` 与 `scope.unit` 必填，行级同名字段若存在必须一致，避免混币或混单位汇总。金额使用标准库 `Decimal` 和 `ROUND_HALF_UP`；逗号仅接受规范千分位（`1,234.56`），`1,5` 会失败。负数、非有限数、缺字段、重复 ID、重复映射、事件超额及覆盖超额均失败；按显示位数本会舍入为零的非零金额会保留非零文本，避免掩盖小额缺口。该工具只作算术复算，不认定责任、承诺银行义务或替代法律/事实核验。

多分项或多税率合同另建 `ledger.json`：

```json
{"items":[{"id":"设备","net":"100000","rate":"13%","gross":"113000"},{"id":"安装","net":"10000","rate":"6%","tax":"600","gross":"10600"}],"stated_total":"123000"}
```

```bash
python3 "$KIT" tax-check ledger.json -o tax-check.json
```

输出每个分项及 `totals.net` / `totals.tax` / `totals.gross`，并给出与 `stated_total` 的差额。
原文数字不一致记入 `discrepancies`，是审核 finding，不会让计算工具本身失败。报告必须明确写出
三项合计，最终用 `check-report --tax-check tax-check.json` 核对；只算分项或总价差不算完成。

## 4. 审核结束：只读验证

```bash
python3 "$KIT" readonly-check baseline.json 原件/合同.docx 原件/附件.docx -o readonly-result.json
```

传入清单必须与 baseline 相同； changed、missing、added、omitted 或读取错误均返回非零。即使未显式列出文件，输出也不得覆盖 manifest 本身或其中登记的任一原件。
审核阶段只用 `hetong-word/scripts/docx_tool.py` 的 `extract` / `search` / `verify`，不得使用任何写入子命令。

## 5. 交付物结构门禁

```bash
python3 "$KIT" check-report 审核报告.md -o report-gate.json
python3 "$KIT" check-clauses 保护性条款建议.md -o clause-gate.json

# 最终交付前额外拒绝未勾选项和常见模板占位符
python3 "$KIT" check-report 审核报告.md --final
python3 "$KIT" check-report 审核报告.md --final --tax-check tax-check.json  # 涉价税合同
python3 "$KIT" check-clauses 保护性条款建议.md --final --anchors anchors.json
```

报告检查：必要章节、R-ID 唯一性、每条定位/引文/结论状态/影响/依据/反方复核/修订方向/保护需求及 S1–S4；S1/S2 还须记录第二路径复核。另计算各级 R-ID 数量，并核对“风险分级统计”的数量与名单；最终版缺少该表或仍有占位数量会失败。传入 `--tax-check` 时，还必须在报告中找到合计不含税、合计税额、合计含税三项明确数值。
条款检查：C-ID 唯一性、关联 R-ID、保护目标、完整建议文本、待确认变量、联动和法律核验；最终版必须有“确认方案一致性表”（含确认原句与正文逐字对应）及“逐句反查”记录，防止自检声称与正文不一致。

确认方案中的关键限定词、数字和禁止新增短语可另建锚点：

```json
{"items":[{"c_id":"C-001","required":["完整提交","5 个工作日"],"forbidden":["附带损失","知道或应当知道"]}]}
```

`--anchors` 只逐字检查各 C-ID 的“建议文本”，不检查一致性表里的自我声明。它能发现关键短语丢失或禁词出现，不能理解同义表达、否定句或上下文，因此仍须人工语义复核。

结构通过不代表法律或商业结论正确；仍须执行技能中的实质复核。

## 6. 报告引文与冻结底稿逐字核验

```bash
python3 "$KIT" verify-quotes 审核报告.md 冻结全文.txt 附件全文.txt -o quote-check.json
```

逐条读取 R-ID 下“原文或缺口”字段的块引文，与冻结提取文本做逐字匹配。引文含省略号、找不到原文、没有引文且没有明确缺失声明都会失败；缺失条款声明单列计数，不要求伪造引文。
该命令只证明引文存在，不证明引用上下文完整或法律推理正确。

## 7. 测试

```bash
python3 <技能目录>/scripts/test_review_kit.py -v
```

测试覆盖价税正反算、多分项三项合计与报告门禁、分项差异、非有限数拒绝、分批预付款/保函事件复算、到期核销、币种/单位、逗号格式、舍入保护及异常拒绝、docx 修订/页眉/脚注/隐藏文字/文本框/嵌套表格/图片检测、只读验证及默认清单原件防覆盖、数字召回、引文逐字核验、分级统计一致性、确认方案表、逐句反查、确认锚点、禁止覆盖输入和两类模板结构门禁。
