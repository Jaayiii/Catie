# CATIE 审计自动化系统开发规格书

> 历史规格（已由 2026-12-08 的轻量化 Excel 检查需求取代）。当前功能、配置与运行方式请参阅 README.md；本文件仅留作旧阶段记录。

版本：1.0 | 目标环境：Windows / PyCharm / Python 3.11–3.12 / Microsoft Office 桌面版

## 1. 开发目标与边界

兼容现有事务所一般企业会计准则 Excel 底稿和 Word 报告，不强制重建模板。CATIE 在本项目中是加计、交叉加计、金额勾稽及文本一致性检查的功能统称，不声称复刻任何四大内部系统。先实现独立检查，再实现模板联动，最后接入审计调整。输出均为待复核草稿，不自动决定审计意见或签发报告。

|运行模式|输入|输出|
|---|---|---|
|Checker|Word 报告、可选 Excel 报表、检查配置|检查清单、异常坐标、覆盖率|
|Linker|现有 Excel 底稿、Word 模板、映射配置|更新后的 Word 草稿、取数记录、二次检查|
|Studio|TB、批准调整、辅助台账、模板与规则|审定 TB、报表及附注草稿、检查记录|

非目标：首版不承诺无配置识别任意模板、不从 TB 单独推导完整现金流量表、不自动判断会计政策适用性、不自动生成审计意见、不联网传输客户数据。当前没有实际事务所模板，以下字段和样例均为拟定契约，需使用脱敏样本验证。

## 2. 技术架构

```mermaid
flowchart TD
 A[现有 Excel / TB / 辅助台账] --> B[导入及标准化]
 B --> C[审计调整与映射]
 C --> D[统一金额及来源索引]
 D --> E[Excel 模板写入与重算]
 D --> F[附注计算]
 E --> G[Word 模板定位与更新]
 F --> G
 H[已有 Word 报告] --> I[独立文档解析]
 G --> I
 I --> J[CATIE 规则检查]
 D --> J
 J --> K[结果导出与人工复核]
```

依赖：pandas、openpyxl、python-docx、lxml、pydantic、pytest；Windows 可选 pywin32；界面后置 PySide6；数据库使用标准库 sqlite3；金额使用 Decimal，SQLite 金额以规范十进制字符串保存，不使用 REAL 进行财务计算。Office COM 仅由适配器调用，核心引擎可在无 Office 环境测试。禁止调用 eval/exec 解释用户规则。

## 3. 项目目录

```text
Audit_CATIE/
  pyproject.toml
  README.md
  CATIE_DEVELOPMENT.md
  src/catie/
    __init__.py
    __main__.py          # CLI
    models.py            # 数据契约
    money.py             # 金额解析与格式化
    config.py            # 配置加载及校验
    pipeline.py          # 流程编排
    errors.py
    importers/tb.py
    importers/adjustments.py
    importers/ledger.py
    engines/adjustment.py
    engines/mapping.py
    engines/expression.py
    engines/statement.py
    engines/note.py
    engines/checker.py
    adapters/excel.py
    adapters/word_reader.py
    adapters/word_writer.py
    adapters/office_com.py
    adapters/repository.py
    services/export.py
    services/provenance.py
    ui/                  # 最后开发
  config/demo.xlsx
  fixtures/              # 仅合成或脱敏数据
  tests/unit/
  tests/integration/
  tests/office/
  workspace/             # gitignore，客户资料
    <project_id>/<run_id>/
      input/ output/ logs/ manifest.json
```

不直接修改现有 Audit 仓库：先作为独立包开发，待其真实目录和依赖确认后集成。每阶段独立提交，不重写已验收模块。

## 4. 数据模型与存储

所有业务记录须关联 project_id、entity_id、scope（单体/合并）、period_id；每次计算结果另关联 run_id。主键使用 UUID 或稳定业务键。来源记录包含文件 SHA256、工作表/单元格或文档坐标、导入批次、规则版本。金额统一人民币元为内部默认单位；外币数据须明确币种及转换来源，不得直接混加。

|表/模型|主要字段与约束|
|---|---|
|Project|project_id, company_name, currency, scope, period_start, period_end, display_unit, decimals|
|Run|run_id, project_id, mode, timestamp, status, config_hash, input_hashes|
|TBLine|account_code, account_name, dimension_id, is_leaf, opening, debit_ytd, credit_ytd, closing, source_id；科目+维度唯一|
|AdjustmentHeader|adj_id, type(AJE/RJE), status, accepted, period, reason, preparer, reviewer, source_id|
|AdjustmentLine|adj_id, line_id, account_code, dimension_id, debit, credit, target_item, source_id|
|AuditedBalance|account_code, dimension_id, opening, closing_raw, aje_delta, rje_delta, closing_audited, adjusted_movement|
|AccountMapping|rule_id, prefix, dimension_filter, item_code, measure, factor, priority|
|StatementItem|item_code, statement_type(BS/IS/CF/EQ), label, expression, sort_order|
|Fact|fact_code, period, scope, amount, unit, source_ids, status；复合键唯一|
|NoteRow|note_code, row_code, column_code, period, amount, source_ids|
|TemplateBinding|binding_id, fact_code, target_file, locator_type, locator, format, required, expected_label|
|CheckRule|rule_id, category, left_expr, right_expr, tolerance, unit, severity, applicability|
|CheckResult|rule_id, status, left, right, difference, coordinates, reason, evidence_ids|
|Source|source_id, file_hash, path, sheet, address, table_id, row, col, raw_text|

核心约束：借方余额为正，贷方为负；展示符号由映射决定。期末余额、累计发生额、比较期间分开管理。损益结转不能当作本年实际业务发生额；损益类 AJE 同时影响本期损益及适当的权益衔接，不重复计算。RJE 支持报表层分类调整，不强制伪造总账分录。期初调整、上期重述与当期调整分开。辅助核算维度用于应收应付重分类。未提供数据与真实零严格区分。

## 5. Excel 配置契约

首版使用一个 config.xlsx，多工作表；所有编码列按文本读取，保留前导零；禁止空编码、重复主键、未定义枚举、循环依赖。配置载入时完成全量校验，错误附工作表和行号。下表为最低必需列。

|Sheet|字段|
|---|---|
|Project|key,value|
|TBColumns|canonical_name,source_header,required|
|AccountMap|rule_id,prefix,dimension_filter,item_code,measure,factor,priority|
|StatementRules|item_code,period,expression,required|
|NoteRules|note_code,row_code,column_code,fact_code,source_type,selector,expression,required|
|ExcelBindings|binding_id,direction,fact_code,sheet,locator_type,locator,expected_label,required|
|WordBindings|binding_id,fact_code,document,locator_type,locator,expected_label,format,required|
|CheckRules|rule_id,category,left_expr,right_expr,tolerance,unit,severity,enabled|
|TableRules|table_id,heading,header_signature,detail_rows,total_row,amount_columns,blank_policy|

### 5.1 取数配置示例

|prefix|item_code|measure|factor|
|---|---|---|---|
|1001|BS_CASH|closing|1|
|1002|BS_CASH|closing|1|
|1012|BS_CASH|closing|1|
|2202|BS_AP|closing|-1|
|6001|IS_REVENUE|adjusted_ytd|-1|

最长前缀优先；同等优先级冲突时报错；每一末级科目必须有匹配或明确排除规则。坏账准备不得一律归应收账款；必须按实际资产类别映射。维度过滤语法首版限制为字段等值，不执行任意代码。

|fact_code|source_type|selector/expression|
|---|---|---|
|CASH_01_END|TB|prefix=1001;measure=closing_audited|
|CASH_02_END|TB|prefix=1002;measure=closing_audited|
|CASH_03_END|TB|prefix=1012;measure=closing_audited|
|CASH_99_END|EXPR|CASH_01_END+CASH_02_END+CASH_03_END|
|AR_AGING_END|EXCEL|应收账款!F18|

缺少某个科目前缀不默认等于零：仅在输入完整、该规则允许无发生且经确认时生成结构性零，并记录原因。

### 5.2 目标定位配置示例

|fact_code|locator_type|locator|expected_label|
|---|---|---|---|
|CASH_01_END|content_control|CASH_01_END|库存现金|
|CASH_99_END|bookmark|CASH_TOTAL_END|合计|
|CASH_99_END|table_cell|NOTE_CASH_TABLE;合计;期末余额|合计|
|BS_CASH_END|excel_name|BS_CASH_END|货币资金|

优先使用 Excel 定义名称、Word Tag/书签；旧模板采用标题+表头+行列标签联合定位；表格序号仅在人工确认后作为辅助定位。缺失或歧义必须阻断该绑定，不得自动选择第一个匹配。固定目标数量需校验；重复 Tag 只有配置明确允许多目标时才同步。

## 6. 核心模块接口

```python
from decimal import Decimal
from pathlib import Path
from typing import Mapping, Protocol

class WorkbookPort(Protocol):
    def read_facts(self, path: Path, bindings: list) -> list: ...
    def write_and_recalculate(self, source: Path, output: Path,
                              facts: Mapping, bindings: list) -> list: ...

class WordPort(Protocol):
    def extract(self, path: Path) -> list: ...
    def render(self, template: Path, output: Path,
               facts: Mapping, bindings: list) -> None: ...

# 实现时使用 models.py 中的强类型对象替换 list/Mapping。
# 以下签名为模块契约，而非已完成实现：
# load_tb(path, config) -> list[TBLine]
# validate_adjustments(headers, lines, accounts) -> list[Issue]
# apply_adjustments(tb, headers, lines) -> list[AuditedBalance]
# build_facts(audited, mappings, auxiliary) -> FactStore
# compute_derived(facts, expressions) -> FactStore
# compile_notes(facts, note_rules) -> list[NoteRow]
# parse_document(path) -> DocumentSnapshot
# infer_checks(snapshot) -> list[CheckCandidate]
# execute_checks(rules, facts, snapshot) -> list[CheckResult]
# reconcile_output(output, expected, bindings) -> list[CheckResult]
```

核心金额处理示例（可作为 money.py 起点）：

```python
from decimal import Decimal, ROUND_HALF_UP
import re


def parse_money(raw: object) -> Decimal | None:
    if raw is None:
        return None
    s = str(raw).strip().replace('，', ',')
    if s in {'', '-', '—', '–'}:
        return None
    if s.startswith('(') and s.endswith(')'):
        s = '-' + s[1:-1]
    if not re.fullmatch(r'[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?', s):
        raise ValueError(f'非法金额: {raw!r}')
    d = Decimal(s.replace(',', ''))
    if not d.is_finite():
        raise ValueError('非法金额')
    return d


def display_money(value: Decimal, unit: Decimal = Decimal('1'),
                  decimals: int = 2, zero_blank: bool = True) -> str:
    if unit <= 0 or decimals < 0:
        raise ValueError('单位或小数位错误')
    d = (value / unit).quantize(Decimal(1).scaleb(-decimals),
                               rounding=ROUND_HALF_UP)
    if not d:
        return '' if zero_blank else f'{abs(d):,.{decimals}f}'
    return f'{d:,.{decimals}f}'
```

表达式引擎采用 ast.parse(mode='eval')，仅允许 Name、数值常量、加减乘除、正负号；禁止属性访问、下标、函数调用、导入、幂运算。提取依赖并拓扑排序，检测循环及缺失输入。限制表达式长度、节点数量、金额精度；除零和缺失返回 ERROR/SKIP，不返回零。

## 7. Checker：独立报告检查（P0）

### 7.1 文档解析

读取 docx 主文档顺序中的段落、标题、表格；建立稳定快照：文件哈希、标题路径、表格序号、表头签名、逻辑行列、物理 XML 单元格 ID、文本、金额、单位、期间。通过 gridSpan/vMerge 识别合并结构，禁止把合并单元格的重复代理对象重复加计。页码仅在 Word 实际分页后获取，不能从 python-docx 猜测。嵌套表格、文本框、页眉页脚、修订、域、旧 doc 等若未支持必须列为覆盖缺口。

### 7.2 自动检查候选

1. Casting：识别合计/小计、明细层级、金额列，排除比例列及“其中”重复项。
2. Cross-casting：根据明确表头映射期初+增加-减少=期末，或原值-减值=账面价值。
3. Tie-in：统一项目、期间、单位及合并范围后，核对报表与附注、附注间、跨期。
4. Text checking：企业名称、报告期间、金额单位、附注引用编号及重复披露金额。
5. 推断规则若置信不足，输出 REVIEW（待确认）；不可将未识别表格计作通过。金额空白、破折号是否为零由模板规则确定。所有表格必须登记已检查/部分检查/跳过及原因。

核心加计函数示例：

```python
from decimal import Decimal


def casting(details: list[Decimal | None], total: Decimal | None,
            tolerance: Decimal = Decimal('0.01')) -> dict:
    if tolerance < 0:
        raise ValueError('容差不能为负')
    if total is None or not details or any(x is None for x in details):
        return {'status': 'SKIP', 'reason': '缺少金额或规则'}
    actual = sum(details, Decimal('0'))
    diff = actual - total
    return {'status': 'PASS' if abs(diff) <= tolerance else 'FAIL',
            'actual': actual, 'expected': total, 'difference': diff}
```

该函数仅处理已确定明细范围的纯金额列，不能独立识别表格业务含义。

### 7.3 规则库种子

以下检查分别对适用期间运行。所有金额先转至同一单位和口径；显示值加计与底层精确值加计分开。舍入容差应记录依据，不得利用重要性水平掩盖报表加计错误。

|ID|左侧|右侧|
|---|---|---|
|BS001|BS_ASSET_TOTAL|BS_LIAB_TOTAL+BS_EQUITY_TOTAL|
|BS002|BS_CA_TOTAL|配置中的全部流动资产项目之和|
|BS003|BS_NCA_TOTAL|配置中的全部非流动资产项目之和|
|BS004|BS_CL_TOTAL|配置中的全部流动负债项目之和|
|BS005|BS_NCL_TOTAL|配置中的全部非流动负债项目之和|
|N001|BS_CASH_END|CASH_99_END|
|N002|BS_AR_END|AR_GROSS_END-AR_PROVISION_END|
|N003|BS_INVENTORY_END|INV_GROSS_END-INV_PROVISION_END|
|N004|BS_FA_END|FA_GROSS_END-FA_DEPR_END-FA_IMPAIR_END（若项目还包含清理等则补充）|
|N005|FA_GROSS_END|FA_GROSS_BEGIN+FA_ADD-FA_REDUCE（其他变动按表配置）|
|N006|AR_PROVISION_END|AR_PROVISION_BEGIN+AR_ADD-AR_REDUCE（其他变动按表配置）|
|N007|AR_AGING_TOTAL|AR_AGING_SCOPE_GROSS|
|N008|IS_REVENUE|NOTE_REVENUE_TOTAL|
|N009|IS_COST|NOTE_COST_TOTAL|
|CF001|CF_CASH_END-CF_CASH_BEGIN|CF_NET_INCREASE|
|CF002|CF_CASH_END|NOTE_CASH_EQUIVALENT_END|
|EQ001|BS_EQUITY_TOTAL|EQ_END|
|EQ002|IS_NET_PROFIT|EQ_NET_PROFIT（同范围）|
|PY001|BS_CASH_BEGIN|PRIOR_BS_CASH_END+RESTATEMENT_CASH|

表内中文说明为设计占位，实施时必须转换成实际完整表达式；未适用的规则标 N/A 并写明原因。现金及现金等价物不等于货币资金。跨期重述、合并范围变化、外币折算、少数股东权益应按实际项目口径处理。

## 8. Linker：现有 Excel 与 Word 模板联动（P0）

### 8.1 Excel 适配器

- 输入文件只读；需要更新时先复制到本次运行临时目录，按已验证绑定写入指定输入格，不覆盖公式格，除非配置明确批准。
- openpyxl 负责结构读取及静态工作簿；公式值不得仅凭 data_only 缓存认定为最新。Windows Excel COM 使用 DispatchEx 独立实例，关闭宏和外链自动更新，执行 CalculateFullRebuild，检查 CalculationState、公式错误及必要的数据源刷新状态，超时则失败。涉及外链、宏 UDF、Power Query 的文件需要专门批准及刷新策略。
- 记录实际读取地址、原始公式、计算值、计算时间、工作簿哈希。COM 对象在 finally 中关闭，禁止杀掉用户正在使用的 Office 进程。非 Windows 环境只能运行静态解析与核心检查。

### 8.2 Word 适配器

- 原始模板只读；优先 Word COM 对纯文本内容控件、书签范围、明确的表格数据单元格原位更新。python-docx/lxml 用于解析及可验证的简单模板离线写入。
- 预检所有目标及预期标签、数据格式、匹配数量和目标重叠；所有必需目标验证成功后才写入临时副本。
- 更新金额时千分位、两位小数、零值显示空白可配置，第一列标签默认不修改，金额列保持模板对齐；禁止用 paragraph.text 或 cell.text 全量覆盖复杂格式。保留单元格结束标记、表头、合并关系、页眉页脚及分节设置；原有修订及签章需专门处理。
- 书签替换后重建相同名称书签；内容控件锁定状态恢复；动态表格复制标准行，保护合计行及跨页重复表头。复杂合并表格首版明确拒绝自动扩行。
- 更新必要的域及分页；保存草稿后关闭并重新打开，通过独立读取器提取最终文档实际值。检查全部绑定、实际表格合计及跨表一致性；失败不得发布为通过版。

### 8.3 Office COM 核心实现示例

```python
from pathlib import Path
import win32com.client as win32


def read_cells(path: Path, bindings: dict[str, tuple[str, str]]) -> dict:
    excel = win32.DispatchEx('Excel.Application')
    wb = None
    try:
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AutomationSecurity = 3
        wb = excel.Workbooks.Open(str(path.resolve()), UpdateLinks=0, ReadOnly=True)
        excel.CalculateFullRebuild()
        if excel.CalculationState != 0:
            raise RuntimeError('计算未完成')
        result = {}
        for code, (sheet, address) in bindings.items():
            ws = wb.Worksheets(sheet)
            cell = ws.Range(address)
            if cell.Count != 1 or ws.Evaluate(f'ISERROR({cell.Address})'):
                raise ValueError(f'无效取数位置: {sheet}!{address}')
            result[code] = cell.Value2
        return result
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        finally:
            excel.Quit()
```

该示例仅覆盖简单本地公式工作簿，不含异步查询等待、外部链接检查、进程隔离超时等生产逻辑；必须在 Windows Office 中验证后使用。

## 9. Studio：审计调整与附注引擎（P1）

### 9.1 调整算法

1. 读取原始 TB，检查末级科目唯一性、期初+借方-贷方=期末、整体借贷平衡；识别结转及特殊数据口径。
2. 验证分录编号、批准状态、客户接受/纳入状态、期间及账户维度；每张 AJE 借贷平衡，金额非负，单行不得同时借贷。新增科目必须通过显式配置，不直接丢弃。
3. 对已批准且纳入本次审定的 AJE 按账户维度计算借减贷；每次从未审数据重新计算，禁止在上次审定值上叠加。记录未纳入及未更正调整。
4. 报表层 RJE 以来源项目、目标项目、金额和期间记录，按项目符号约定实施，保证重分类不改变其适用合计及净资产（如跨资产负债类别重分类，不能机械要求资产合计不变）。
5. 计算审定发生额及期末余额，按规则映射报表项目；利润表使用剔除结转后的累计发生额，期初及比较期采用单独规则。
6. 基于相同版本的辅助台账更新附注；若调整涉及应收账龄、减值组合或固定资产卡片，必须提供辅助维度调整或标记无法联动，不能只改附注合计。

### 9.2 附注覆盖计划

|分组|首批附注|来源与控制|
|---|---|---|
|基础|货币资金、短期借款、实收资本|TB、借款台账、验资或股东资料；受限资金独立披露|
|往来|应收账款、其他应收款、预付款项、应付账款|客户/供应商维度、账龄、减值测试；重分类及组合口径|
|资产|存货、固定资产、在建工程、无形资产|辅助台账、减值、增减变动；期初期末衔接|
|损益|营业收入成本、期间费用、信用及资产减值、所得税|审定发生额及分类明细；避免损益结转重复|
|四表|现金流量表及权益变动表|现有底稿、现金流分类及权益变动台账；不可仅由期末余额推导|
|定性|关联方、承诺或有事项、期后事项、会计政策|人工确认或已批准台账；不自动判断披露结论|

审计报告模块只更新经批准的公司名称、期间、报告编号及其他明确授权参数；意见段、形成意见基础、持续经营、签字及日期由审计人员复核确定。

## 10. 运行流程、输出与错误控制

CLI 拟定命令（需要按阶段实现，当前不是已经安装的软件）：

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -e ".[dev,office]"
python -m pytest -q
python -m catie check --word fixtures/report.docx --config config/demo.xlsx --out workspace/demo
python -m catie link --excel fixtures/workbook.xlsx --word fixtures/template.docx --config config/demo.xlsx --out workspace/demo
python -m catie studio --tb fixtures/tb.xlsx --adjustments fixtures/adjustments.xlsx --config config/demo.xlsx --out workspace/demo
```

pyproject.toml 定义 setuptools src 布局，dev 为 pytest 等开发依赖，office 为 Windows 平台 pywin32。CLI 使用 argparse 或 Typer（二选一，首版建议 argparse）。每个命令生成独立 run_id，不覆盖历史结果；退出码 0=成功且所有必需检查通过，1=存在异常/待复核/必需项无法检查，2=输入或运行错误。所有输出先写临时目录再原子发布；失败记录单独保留，不留下误导性的通过版。

检查工作簿应包含 Summary、Results、Coverage、Trace、RunInfo 五张表。Results 字段：检查编号、类型、严重性、检查状态、文档、标题路径、表格、行列、期间、单位、左侧金额、右侧金额、差异、容差、原因、来源索引。状态统一为 PASS/FAIL/SKIP/REVIEW/ERROR/N_A；覆盖率以适用检查项及已识别表格为基数分别展示，不将 SKIP、REVIEW 或 ERROR 计入通过。显示层四舍五入与源数据精确值检查分别留痕。

## 11. 开发计划与交付验收

|阶段|实现内容|交付及阶段门槛|
|---|---|---|
|P0-1|项目骨架、金额模型、配置加载、合成测试数据|可安装、CLI help、单元测试通过|
|P0-2|Word 表格解析、Casting、Cross-casting、覆盖率|独立 checker CLI；全部预设异常定位准确|
|P0-3|Tie-in、文本核对、规则引擎、Excel 结果导出|跨表与跨期规则；缺失及跳过完整记录|
|P0-4|Excel COM 取数、Word Tag/书签/表格更新|真实 Office 环境完成格式保留及二次读取测试|
|P1-1|TB 标准化、审计调整、科目映射、审定数|重复运行不叠加；调整及报表可追溯|
|P1-2|常见附注、四表绑定、辅助台账、报告参数|不同数据源联动；未支持项目明确提示|
|P2|SQLite 持久化、版本差异、PySide6 界面、安装包|多项目隔离、回归测试及用户验收|

### 11.1 测试矩阵

|编号|测试|预期|
|---|---|---|
|T01|借贷不平衡或状态不一致|阻断调整|
|T02|未映射科目、重复末级账户|明确异常，不遗漏|
|T03|同一分录重复执行|审定金额一致|
|T04|未批准或未纳入调整|不影响审定，留痕|
|T05|前导零科目编码|导入不丢失|
|T06|Word 表格插入导致序号变化|稳定 Tag/标题绑定仍正确|
|T07|Tag 缺失、重复或标签不符|阻断绑定|
|T08|Excel 公式错误或缓存失效|拒绝作为有效取数|
|T09|合计多计100元|FAIL 并定位单元格|
|T10|横向变动不平|FAIL 并列差异|
|T11|应收账款附注与报表差50,000|FAIL|
|T12|上期缺失、合并范围不一致|SKIP/REVIEW，非 PASS|
|T13|负数、括号负数、零及空白|按约定解析显示|
|T14|合并格、其中项、比例列|不重复加计，无法确定则 REVIEW|
|T15|最终 Word 被人工改动|二次独立核验识别|
|T16|非法表达式、循环依赖、除零|拒绝或 ERROR|
|T17|单位万元与元混用|转换后核对，未知单位拒绝|
|T18|输出文件被占用、COM异常|不覆盖原件，正确清理自建进程|
|T19|页眉页脚、分节、合并格、样式|与样本基准结构对比并人工确认视觉效果|
|T20|多个项目同时运行|目录及数据库数据隔离|

验收必须提供合成 fixture、人工预期值、pytest 日志及 Windows Office 专项测试记录。以已配置规则及明确适用的测试集为范围，不宣称任意文档百分之百识别。真实模板需由业务人员签字确认映射、金额单位、附注口径及视觉格式。未经审核的草稿不得作为正式审计报告。

## 12. 安全与工程规范

- 客户资料及输出目录加入 .gitignore，日志默认不记录完整客户数据或敏感明细；测试使用合成/脱敏文件。
- 禁止自动上传、联网调用模型处理客户数据、启用不可信 Office 宏、执行外部配置代码。
- 所有公共函数采用类型提示、清晰文档字符串、明确异常；核心计算不依赖 UI 或 COM。
- 使用 pathlib 管理路径，校验文件类型及输出路径，禁止覆盖原始文件；保存文件哈希、配置版本和操作记录。
- 单元测试不启动 Office；Office 测试使用单独 marker，实际 Windows 环境执行；明确区分已测试、未测试、跳过。

## 13. 给 PyCharm AI / Codex 的开发任务提示词

将本文件保存到项目根目录，在 PyCharm 的 AI 编程工具中使用以下指令：

```text
请先完整阅读项目根目录 CATIE_DEVELOPMENT.md，并检查当前仓库结构。
以该文档作为开发契约，但不要一次性实现全部模块。
本轮只实现 P0-1 和 P0-2：项目骨架、金额解析、配置校验、Word文档结构解析、独立纵向及横向加计检查、检查结果Excel导出及CLI。
优先复用仓库已有能力，不修改无关代码，不覆盖现有客户模板。
创建合成测试用Word/Excel文件，覆盖合计错误、合并单元格、其中项、比例列、空白、负数、未知表格等情况。
禁止 eval/exec；使用Decimal；不能把缺失金额视作零，不能把未检查事项标为通过。
先列出本轮修改文件与接口，再实施；运行pytest并记录实际测试结果。
如缺少Office环境，使用mock和纯Python测试，不宣称COM测试通过。
完成后更新README，说明安装方法、运行命令、已实现范围、未实现范围、已知限制及下一阶段任务。
后续按第11节阶段门槛继续，不提前构建GUI或重写架构。
```

## 14. 当前限制及待确认事项

本文件是开发规格书及示例代码，不是已完成的可运行软件包。当前未读取真实事务所 Excel/Word 模板，也未读取现有 Audit 仓库代码；未在 Windows Office 环境执行 COM 示例或验证排版。首版默认单体人民币一般企业，合并报表需另行确认范围和抵销规则。所有规则、字段和默认容差需按实际模板及适用准则复核。优先取得脱敏 Word 报告及配套 Excel 底稿，先验证独立 CATIE Checker，再建立模板绑定。
