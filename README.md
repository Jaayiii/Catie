# CATIE Checker、Linker 与 Studio

三个入口可分别运行：

- **Checker**：检查现成 Word 报告；可另给财务报表与附注 Excel，按 `ExcelBindings` 中 `direction=REPORT/NOTES` 的明确绑定核对。数值单元格可比较；公式单元格须先经 Office 重算，当前静态检查标 `REVIEW`。输出 `checks.xlsx` 和表格、行列坐标。
- **Linker**：从现有 Excel 底稿经 Office COM 重算取值，写入 Word 模板副本；可选提供四表 Excel 模板，另存 `statements.xlsx`。两种模板均不覆盖原件。Word 写回仍须在真实 Office 环境验收格式。
- **Studio**：输入 TB、调整及可选辅助台账，生成审定数、四表与附注草稿；`StudioChecks` 可配置审定报表与附注的算术勾稽规则，缺失与差异写入覆盖清单。可选 SQLite 归档和版本比较。

桌面程序现分别提供 Checker、Linker、Studio 入口；并不要求每个项目从 TB 开始走完整流程。

独立 Word 报告表格检查器。输出是待人工复核的检查工作簿，不是正式审计结论。

## 安装

推荐 Windows Python 3.11 或 3.12：

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -e ".[dev]"
```

本次开发环境使用 Python 3.12.14。网络安装受限，测试所需 `python-docx`、`openpyxl` 从本机离线 wheel 安装；`pytest` 和构建工具从本机已有环境提供。上述标准安装命令未在联网环境验证。

## 运行

```powershell
python -m pytest -q
python -m catie check --word fixtures/synthetic_report.docx --config fixtures/synthetic_config.xlsx --out workspace/demo
python -m catie check --word 报告.docx --config config.xlsx --get 报告_GET.xlsx --out workspace/demo
python -m catie check --word 报告.docx --excel 财务报表.xlsx --notes 附注.xlsx --config config.xlsx --out workspace/check
python -m catie link --excel 审计底稿.xlsx --word 报告模板.docx --statement-template 四表模板.xlsx --config config.xlsx --out workspace/link
```

Checker 的 `ExcelBindings` 核对行设 `direction=REPORT` 或 `NOTES`，并补充 `unit`（元/万元）、`scope`、`period` 列；它们须与对应 `WordBindings` 的口径一致。Linker 从 `direction=read` 取得底稿金额，可用 `direction=write` 将同一金额写入四表 Excel 模板副本。`StudioChecks` 可选列为 `rule_id,left_expr,right_expr,tolerance,required`，表达式只支持金额变量和基本四则运算，不执行用户代码。

每次运行在输出目录下新建 `run_id/checks.xlsx`，包括 `Summary`、`Results`、`Coverage`、`Trace`、`RunInfo`。退出码：`0` 全部适用检查通过；`1` 有失败、跳过或待复核；`2` 输入或运行错误。禁用规则记为 `N_A` 并说明原因。合成样例故意包含错误，退出码应为 `1`。可在 `fixtures/` 目录不存在同名文件时运行 `python fixtures/generate.py` 重建样例。

## 已实现范围

- Decimal 金额解析与格式化，空白和破折号保留为缺失。
- 多工作表配置的表头、主键及 P0 表格规则校验；`TableRules` 可增加 `horizontal_rules` 列，格式如 `期末=期初+增加-减少`，多个规则用分号隔开。`blank_policy` 本阶段仅支持 `SKIP`。
- Word 正文顺序、标题、表格和逻辑单元格快照；识别横向与纵向合并，不重复加计。
- 仅对标题、表头和行列标签唯一匹配的表格执行纵向及横向加计。未知、缺失或歧义表格进入 `REVIEW`；缺金额进入 `SKIP`。
- 五张工作表的 Excel 检查记录和合成 Word/Excel 样例。
- `WordBindings` 的 `table_cell` 定位格式为 `标题;行标签;列标签`，须明确 `document`、`scope`、`period`、`unit`。跨表比较前将元/万元统一到元；同期间 `TIE_IN` 与不同期间 `CROSS_PERIOD` 都检查范围和期间。
- `CheckRules` 支持 `TIE_IN`、`CROSS_PERIOD` 的受限十进制算术以及 `TEXT` 的正文文字存在性检查。表达式只允许变量、数字、加减乘除和正负号，不执行用户代码。缺金额为 `SKIP`，除零为 `ERROR`。
- 可选 `--get` 只读检查 `_JaaayiiWordMap` 映射到 Word 原始表序号及首格表头，结果类别为 `SOURCE_MAP`；它不参与财务检查覆盖率，也不把 Get 表当作独立审计证据。

## P0-3 当时未实现与限制

本轮未实现旧版 `.xls` 试算平衡表取数、Get 表公式重算或金额作为独立来源、Word 写回、审计调整、GUI 或 COM。`TEXT` 目前只核对配置文字是否出现在正文段落，不判断企业名称、附注编号等复杂语义。正文外的页眉页脚、文本框、修订、域和嵌套表格仅登记覆盖缺口；无 Word 分页坐标。表格识别依赖显式配置和完全匹配的标签。空白/破折号始终为缺失，不推断结构性零。参考模板未经人工确认绑定和口径，不能据此宣称其金额检查通过。

## 测试记录与下一阶段

2026-12-07：P0-2 测试为 `7 passed in 0.71s`；P0-3 最终 `python -m pytest -q` 为 `18 passed in 2.50s`。合成样例覆盖合计多计 100、合并格、其中项、比例列、空白、括号负数、未知表格、跨表差异、缺失金额、跨期、单位换算、禁用规则及 Get 映射偏差。

只读结构核验：根目录报告模板含 488 张 Word 表；Get 工作簿含 293 张导出表和 1 张隐藏映射表，首张导出表对应 Word 原始第 26 表；293 条映射的表序号、工作表和首格表头均一致。该结果是结构检查，不是金额审计。根目录旧版 `.xls` 试算平衡表未读取内容：本次沙箱的 Excel COM 创建失败（`0x80070520`），且未找到本地 `xlrd`。**未运行 Office COM 专项测试。**

下一阶段按开发契约第 11 节门槛处理 P0-4：在真实 Office 环境验证 Excel COM 取数、Word Tag/书签/表格更新、格式保留及二次独立读取。进入前需人工确认真实模板的绑定、合并/单体范围、期间、单位和必要规则。

## P0-4 开发进度（2026-12-07）

新增 `link` 命令和隔离的 Office COM 适配器。命令按配置文件 `ExcelBindings` 中 `direction=read` 的 `cell` 或 `excel_name` 绑定，在独立 Excel 实例禁用宏和外链更新、完整重算后取金额；再按 `WordBindings` 中的 `content_control` Tag、`bookmark` 或 `table_cell` 绑定写入 Word 副本。`table_cell` 的 locator 为 `标题;行标签;列标签`，标题须是紧邻表格的上一段。输出放在 `--out` 下的新 run 目录，保存后重新打开 Word 并逐项核对写入金额。任何缺失或重复目标、标签不符、金额缺失或二次核对失败都会中止，并删除未通过核对的草稿。

```powershell
python -m pip install -e ".[office]"
python -m catie link --excel source.xlsx --word template.docx --config config.xlsx --out workspace/link
```

此命令需要本机 Windows Office 和 `pywin32`。当前沙箱创建 Excel 与 Word COM 均返回 `0x80070520`，且虚拟环境未安装 `pywin32`，因此**尚未完成真实 Office 写回、视觉格式保留及二次读取验收**。新增单元测试验证配置、模拟 Excel COM 重算与错误拒绝，以及模拟 Word 保存后重开核对；全套测试为 `22 passed in 2.45s`。真实模板绑定仍需人工确认；不得将合成或模拟结果视为真实报告验收。

## P1-1：TB、调整与审定数

```powershell
python -m catie studio --tb tb.xlsx --adjustments adjustments.xlsx --config config.xlsx --out workspace/studio
```

`Project` 工作表须提供 `project_id`、`entity_id`、`scope`（单体/合并）、`period_id`，默认币种为 CNY。`TBColumns` 将 `account_code`、`account_name`、`dimension_id`、`is_leaf`、`opening`、`debit_ytd`、`credit_ytd`、`closing` 映射到 TB 表头；科目编码须在 Excel 中存为文本。TB 为单工作表，余额使用借正贷负，且逐行满足期初+借方发生−贷方发生=期末；空金额不能当零。

调整工作簿有 `Adjustments`（`adj_id,type,status,accepted,period,reason`）和 `AdjustmentLines`（`adj_id,line_id,account_code,dimension_id,debit,credit,target_item`）两张表。仅 `status=APPROVED` 且 `accepted=yes` 的当期平衡调整参与计算。AJE 定位末级科目，RJE 定位报表项目；未批准或未纳入的调整保留在 `AdjustmentTrace`。每次都从原始 TB 重算，因此重复执行不会叠加调整。

`AccountMap` 采用最长前缀、再按优先级选唯一规则；`dimension_filter` 仅支持 `dimension_id=值`。支持 `opening`、`closing_audited`、`adjusted_ytd` 及显式 `EXCLUDE/exclude`。若使用 `adjusted_ytd`，须在 `Project` 设 `ytd_excludes_closing_entries=yes`，确认源发生额已排除损益结转。每个末级科目都须匹配，歧义会阻断。RJE 的借减贷按报表展示方向直接计入 `target_item`，须与映射项目一致。

每次在 `--out/<project_id>/<run_id>/studio.xlsx` 生成 `AuditedBalances`、`StatementFacts`、`AdjustmentTrace` 和 `RunInfo`；金额以十进制文本保存，来源列含输入文件 SHA256、工作表行号及规则编号。P1-1 合成样例及人工预期值见 `tests/test_p11.py`。2026-12-07 全套测试 **28 passed**。此阶段尚未处理外币换算、损益结转自动识别、期初调整、上期重述、辅助台账和真实模板映射验收；这些数据必须由项目人员确认后才能用于正式审计底稿。

## P1-2 开发进度

在 `studio` 命令加 `--p12` 可生成附注行、四表数据草稿、Excel 目标绑定计划和批准的报告参数。辅助台账可通过 `--auxiliary auxiliary.xlsx` 提供，四表模板可通过 `--statement-template template.xlsx` 提供：

```powershell
python -m catie studio --tb tb.xlsx --adjustments adjustments.xlsx --config config.xlsx --auxiliary auxiliary.xlsx --statement-template template.xlsx --p12 --out workspace/studio
```

`auxiliary.xlsx` 的 `Auxiliary` 表列为 `account_code,dimension_id,category,amount`，各科目维度的台账合计须与审定余额相符；不符时相关 AUX 附注留空并标记 `SKIP/REVIEW`。若本次有报表层 RJE，在未建立台账衔接前 AUX 附注也标记 `SKIP`。可选 `SourceFacts` 表列为 `fact_code,period,scope,amount,source_type`，现金流项目须用 `CASH_FLOW_LEDGER`，权益变动项目须用 `EQUITY_LEDGER`，其他已批准底稿用 `APPROVED_WORKPAPER`。期间和单体/合并范围必须与项目一致。CF/EQ 不允许仅由 TB 科目映射生成。

若辅助台账为调整前金额，可增加 `AuxiliaryAdjustments` 工作表，列为 `adj_id,line_id,account_code,dimension_id,category,debit,credit`。每行必须一对一对应本次已批准并纳入的 AJE 分录；系统将借减贷计入指定台账类别，随后重新核对科目维度合计。未批准、重复或金额不一致的行会阻断生成。

配置中的 `StatementRules` 可用受限算术表达式计算同一期间的派生项目，并检测循环依赖。`NoteRules` 支持 `FACT`、`TB`（如 `prefix=1001;measure=closing_audited`）、`AUX`（如 `category=restricted`）、`EXPR`；`EXCEL` 等尚未接入的来源在 `NoteRows/P12Coverage` 明示 `SKIP`。`ExcelBindings` 中 `direction=write`、`sheet=BS/IS/CF/EQ` 的目标写入 `StatementBindings` 计划；四张同名工作表保存已确认来源的金额。`ReportParameters` 只接受经批准的 `company_name`、`period_start`、`period_end`、`report_number`，缺少或未批准则标记 `REVIEW`。有必需项缺失或待复核时 CLI 退出码为 `1`，文件仍保留供复核。

提供四表模板时，仅在所有写入绑定金额齐全后复制并写入 `statements.xlsx`；原模板不被修改。写入前检查目标唯一、标签匹配、非公式单元格、非合并格非首格和 Excel 数值精度；保存后重开核对写入金额，保留原有样式。含公式的模板会设置下次打开时完整重算，并在 `P12Coverage` 标记 `REVIEW`；本程序不把未重算的公式缓存当作已验收结果。外部链接模板被拒绝，需先确认刷新策略。

当前仍未在真实事务所模板上验收四表定位和 Excel 重算，也未把批准的参数写入 Word 审计报告；原有 P0-4 Office COM 环境限制仍在。现金流、权益变动和附注专业口径须用批准台账另行验收。合成联动测试在 `tests/test_p11.py`，本轮全套测试 **35 passed**。

## P2：归档、版本比较、桌面界面和便携安装包

`studio` 可加 `--db workspace/catie.sqlite3`，将本次结果归档。也可单独执行：

```powershell
python -m catie archive --workbook workspace/studio/demo/<run_id>/studio.xlsx --db workspace/catie.sqlite3
python -m catie diff --db workspace/catie.sqlite3 --project demo --before <run_id_1> --after <run_id_2>
```

SQLite 按项目、主体、范围和期间隔离运行记录，同一 `run_id` 不能覆盖；金额以十进制文本保存。版本比较显示新增、删除及金额差异，缺失金额不会当零。归档含输入文件哈希、来源坐标和 P1-2 覆盖记录。

安装桌面开发依赖后可运行 `catie-gui` 或 `python -m catie.gui`。界面支持生成 Studio 草稿、可选归档、列出项目运行及比较两次版本。桌面流程仍输出待复核草稿，显示 P1-2 待复核项数量。

Windows 构建命令：`powershell -ExecutionPolicy Bypass -File tools\build_windows.ps1`。生成 `dist/CATIE-Portable.zip`。**先完整解压 ZIP**，再双击顶层的 `install.cmd` 安装到用户目录并创建开始菜单快捷方式；也可直接运行解压后 `CATIE/CATIE.exe`。不要运行 `build/CATIE/CATIE.exe`，那是缺少依赖 DLL 的构建中间文件；构建脚本现已在成功打包后清理它。目标机器无需另装 Python。2026-12-08 构建的安装包约 68 MB，已从解压后的 ZIP 启动 EXE，并完成本机安装、快捷方式检查和卸载往返测试；尚未在另一台仅安装 Office 的机器上验收。PySide6 离屏界面与多项目归档回归测试均通过，本轮全套 **37 passed**。

阶段边界：真实 Office COM 重算、真实四表模板视觉核对及 Word 审计报告参数写回仍未验收。桌面安装包不包含 Office，涉及 Office 操作时仍依赖目标机器的 Word/Excel。

## 三工具独立运行补充（2026-12-08）

桌面首页分为 Checker、Linker、Studio 三个入口。Checker 可直接接收已完成的 Word、财务报表 Excel 和附注 Excel；新 `REPORT/NOTES` 绑定比较金额并记录 Word 坐标及 Excel 单元格。公式单元格在未经过 Office 重算前标记 `REVIEW`。Linker 可同时输出 Word 草稿及可选的四表 Excel 模板副本，任一输出失败会清理本次草稿。Studio 新增 `StudioChecks` 和可追溯的 `AuxiliaryAdjustments`，把报表与附注的勾稽、台账调整写入草稿与覆盖清单。三项工作流共享 CLI 与 GUI 入口，互不要求先运行其他工具。本轮合成回归为 **41 passed**，并重建了包含 `pywin32` 的便携包。

本轮仍未在真实事务所 Word/Excel 模板上完成 Linker 的 COM 写回、格式与重算验收；Studio 也尚未自动形成完整的动态附注和审计报告 Word 成稿。所有输出仍按待复核草稿处理。
