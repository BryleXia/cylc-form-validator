# 入团积极分子考察表 - 批量验证工具

自动化验证工具，用于批量检查入团积极分子考察表的填写格式，确保符合硬性要求。

## 📋 项目简介

本工具读取 Word `.docx` 格式的考察表，自动检查民族、出生年月、入团申请日期、谈话日期、支部决议等关键字段的格式与时间逻辑，并生成易读的 TXT 或 JSON 报告。

## 🚀 快速开始

### 安装依赖

推荐以可编辑模式安装（自动把 `src/` 加入 Python 路径并注册命令行入口）：

```bash
pip install -e ".[dev]"
```

如果你不想安装，也可以直接从项目根目录运行（Python 会自动把 `src/` 加入路径）：

```bash
python src/batch_validate_all.py tests/test-data
```

### 院团委使用（推荐）

**最简单的方式：**
1. 将各班级考察表解压到一个文件夹
2. 拖拽文件夹到 `一键验证.bat` 文件上
3. 查看生成的验证报告

**命令行方式（无需安装）：**

```bash
python src/batch_validate_all.py tests/test-data/
```

如果已经执行过 `pip install -e ".[dev]"`，也可以：

```bash
python -m document_validator.batch_all tests/test-data/
dv-batch tests/test-data/
```

### 入团发展对象材料全量审查（26秋起）

从“入团积极分子推发展对象”开始，用可复用的 `full_review` 子包做全量审查：字段、日期、签名、8 学时、谈心谈话、发展对象、四页结构、节假日全部检查。

```bash
# 1. 安装审查依赖（Word COM / openpyxl / chinesecalendar / PyMuPDF）
pip install -e ".[review]"

# 2. 生成某一轮的批次配置（以后每轮只复制配置改路径）
dv-review init --work-dir "C:\path\to\work_dir"

# 3. 把 15 份 docx 放进待审目录
#    C:\path\to\work_dir\pending_docs

# 3.5 可选：检查模板结构/生成锚点地图（换模板时用）
dv-review inspect-template --template "C:\path\to\work_dir\入团积极分子＋发展对象推优\入团积极分子\附件：入团申请人团前培养考察表.docx"
dv-review map-template --template "C:\path\to\work_dir\入团积极分子＋发展对象推优\入团积极分子\附件：入团申请人团前培养考察表.docx" --output "C:\path\to\work_dir\template_map.json"

# 3.6 验证集：清单 / 证据卡 / 指标
dv-review manifest --path "C:\path\to\work_dir\samples_raw" --out "C:\path\to\work_dir\验证集\v1\manifest.json"
dv-review evidence --config "C:\path\to\work_dir\review_config.json" --path "C:\path\to\work_dir\samples_raw" --out "C:\path\to\work_dir\验证集\v1\evidence"
dv-review evidence --config "C:\path\to\work_dir\review_config.json" --path "C:\path\to\work_dir\samples_raw" --context "C:\path\to\work_dir\验证集\v1\manifest.json" --out "C:\path\to\work_dir\验证集\v1\evidence-context"
dv-review evaluate --labels "C:\path\to\work_dir\验证集\v1\labels-pilot.csv" --out "C:\path\to\work_dir\验证集\v1\evaluation-pilot.md"

# 4. 全量审查
dv-review run --config "C:\path\to\work_dir\review_config.json"

# 5. 用空白模板/范本/旧材料校准规则（非正式结论）
dv-review calibrate --config "C:\path\to\work_dir\review_config.json"
```

输出目录：`C:\path\to\work_dir\审查输出\<时间戳>\`

- `审查总表.xlsx`：总表 / 问题明细 / 批次汇总
- `修改意见\<姓名>.txt`：每人一份，可直接发团支书
- `审查汇总.md`：总体统计、问题分布、人工复核清单
- `review_result.json`：机器可读完整结果

审查口径（可在 `review_config.json` 的 `local_rules` 调整）：

- 院团委/校团委三栏必须全空：分团委审核确认、分团委审核意见、校团委意见
- 签名姓名留空待手写，日期打印；8 学时证明人整列留空
- 字段按锚点地图定位（标签 + 作用域 + 相对关系），兼容 31×11 / 28×10 / 行列表格变体
- 所有事件日期必须写成 `YYYY年M月D日`（月/日单位数，如 `2025年9月9日`；不接受 `2025.9.9`、`2025年09月09日`）；出生年月仍为 `YYYY年M月`
- 指代被推荐人必须用“同志”，禁止“该同学/此同学/这位同学/申请人同学/本人同学/姓名+同学”，命中即 hard；“与同学相处/帮助同学/同学们”等泛指同学可保留，模糊处转 manual 人工复核
- Word 渲染必须正好 4 页：第 1 页谈话+签字、第 2 页积极分子+8学时、第 3 页谈心谈话、第 4 页发展对象
- 除出生年月外，所有事件日期必须是工作日：周末/寒暑假/法定节假日不行，调休工作日可以
- 8 学时合计 ≥8；谈心谈话 ≥2 次，只要在 3 个月培养考察期内即可（默认不查间隔）；谈心从第三视角写，建议“通过谈话，该同志……”，不能出现“我/我们”；缺少标准开头只提醒
- 第一页谈话内容里的日期也必须在提交入团申请书后 1 个月内
- 发展对象日期距**支部决议落款日期**≥3 个月（扣寒暑假）；具体推荐理由后必须另起“经XX班团支部讨论决定，同意推荐XX同志为团员发展对象。”
- 支部决议距谈话 >30 天：提醒，不判死
- 规则版本：今年 `2023`；`2026` 骨架已预留（2027-01-01 新细则施行后补细节）

### 锚点地图设计参考

字段定位不再依赖固定行列，而是“模板指纹 + 标签锚点 + 相对关系 + 合并单元格网格 + 置信度/人工复核”。参考了：

- UiPath Form Extractor：字段级锚点、值区相对标签的位置、多个辅助锚点、置信度
- Docparser：anchor keyword + 相对位置 + pattern 兜底
- WordFormat / 公文格式审查系统：规则引擎 + OOXML 表格结构 + `--dump` 核对 + 分级
- python-docx：`row.cells` 是布局网格，合并单元格需按 `gridSpan`/`vMerge` 建可见单元格模型
- 当前模板没有 `w:sdt` 内容控件，因此不改模板，走锚点地图；未来若校团委换带内容控件的模板，可无缝升级

## 📁 项目结构

```
document-validator/
├── pyproject.toml                    # 项目依赖与脚本入口
├── .gitignore                        # 忽略规则
├── README.md                         # 本文件
├── 一键验证.bat                       # 拖拽使用的快捷工具
├── setup_path.py                     # 旧版兼容脚本（一般不需要）
│
├── src/
│   └── document_validator/           # 核心验证包
│       ├── core.py                   # 文档加载、单元格读取、日期解析
│       ├── rules.py                  # 规则加载
│       ├── validators.py             # DocumentValidator / StrictValidator
│       ├── reports.py                # TXT / JSON 报告生成
│       ├── batch.py                  # 批量扫描公共逻辑
│       ├── batch_all.py              # 院团委批量验证（TXT 报告）
│       ├── batch_strict.py           # 开发者批量验证（JSON 报告）
│       ├── cli.py                    # 统一命令行入口
│       ├── full_review/              # 发展对象材料全量审查（可复用）
│       │   ├── config.py             # 批次 JSON 配置
│       │   ├── roster.py             # 15 人名单读取/匹配
│       │   ├── tablegrid.py          # 合并单元格可见/逻辑网格
│       │   ├── anchor_map.py         # 锚点地图（字段规格/JSON）
│       │   ├── locator.py            # 锚点索引/相对定位/章节定位
│       │   ├── datefmt.py            # 严格事件日期格式
│       │   ├── rules_catalog.py      # 规则目录/FR-* rule_id
│       │   ├── validation.py         # 验证集 manifest（hash/形状/active_date）
│       │   ├── evidence.py           # PDF/裁图/问题证据卡
│       │   ├── evaluate.py           # rule 级 precision/recall/F1
│       │   ├── inspect.py            # inspect-template / map-template
│       │   ├── sections.py           # 章节定位（31×11 / 28×10）
│       │   ├── holidays.py           # 法定节假日/调休/寒暑假
│       │   ├── layout.py             # Word/LibreOffice 渲染 + 四页结构
│       │   ├── checks.py             # 全量字段/日期/签名/8学时/谈心/发展对象
│       │   ├── output.py             # Excel/TXT/Markdown/JSON
│       │   └── cli.py                # dv-review init/run/calibrate/inspect/map
│       └── data/
│           ├── validation_rules.json         # 验证规则配置
│           └── validation_rules_enhanced.json # 增强规则示例
│
├── tools/                            # 开发者调试工具
│   ├── analyze_doc.py
│   ├── analyze_template.py
│   ├── analyze_table_structure.py
│   ├── check_doc_content.py
│   ├── check_minzu.py
│   └── extract_template_rules.py
│
├── tests/                            # 自动化测试
│   ├── conftest.py
│   ├── test_core.py
│   ├── test_validators.py
│   ├── test_batch.py
│   └── test-data/                    # 测试用考察表
│
├── docs/                             # 使用文档
│   ├── README_院团委使用.md
│   ├── README_验证工具.md
│   ├── README_硬性要求验证.md
│   ├── 使用说明.txt
│   └── 目录说明.txt
│
└── examples/示例文档/                 # 示例和模板
    ├── 填写模板.docx
    ├── 示例文档.docx
    └── ...
```

## ✅ 验证的硬性要求

- **年龄**：年满 14 周岁、不满 28 周岁（团章）
- **培养联系人**：1-2 名（第 2 位可选）
- **民族**：必须以"族"结尾（汉族、回族，不能只写"汉"）
- **出生年月**：只到月份，不能包含"日"（2006年9月 ✅，2006年9月28日 ❌）
- **事件日期**：必须写成 `YYYY年M月D日`，月/日只允许单位数（2006年9月9日 ✅，2025年09月09日 ❌、2025.9.9 ❌）
- **入团申请日期**：必须具体到日（2025年11月9日 ✅）
- **谈话日期**：应在申请后一个月内
- **支部决议**：应在谈话后、不能是当天（30 天上限待院团委确认）
- **字段定位**：按锚点地图（标签 + 作用域 + 相对关系），不依赖固定行号

> 说明：年龄、谈话时限、培养考察期、培养联系人数量等来自团中央《团章》和《发展团员工作细则》；民族写法、出生年月只到月、支部决议措辞等属于院团委/学校表单要求。本工具里的"硬性要求"是二者的合集。

## 🛠️ 开发者命令

```bash
# 单文档严格验证
python -m document_validator.cli validate --strict examples/sample.docx

# 单文档基础验证
python -m document_validator.cli validate examples/sample.docx

# 批量验证（JSON 报告）
python -m document_validator.cli batch tests/test-data/ --format json

# 分析文档表格结构
python -m document_validator.cli analyze examples/sample.docx

# 运行测试
pytest
```

旧版入口仍保留兼容：

```bash
python src/validate_strict.py examples/sample.docx
python src/batch_validate_all.py tests/test-data/
```

## 📊 验证报告示例

```
================================================================================
入团积极分子考察表 - 批量验证报告
================================================================================
生成时间：2025年12月05日 13:48:17

【总体统计】
  文档总数：8 个
  ✅ 通过：6 个
  ❌ 未通过：2 个
  通过率：75.0%

【需要修改的文档汇总】
  文档：李四.docx
  需要修改的内容：
    • 民族：必须以'族'结尾（当前为'汉'，应改为'汉族'）
```

## 📝 更新日志

### v2.3.0 (2026-11-27)
- ✅ 新增规则目录 `rules_catalog.py`：稳定 `FR-*` rule_id、authority、核对说明
- ✅ `Issue` 自动解析 rule_id；`FR-UNCLASSIFIED=0`；Excel/TXT/校准报告输出规则ID
- ✅ 新增 `dv-review manifest / evidence / evaluate`：验证集清单、PDF/裁图证据卡、rule 级 precision/recall
- ✅ 修已知漏检：发展对象推荐理由为空时，分团委/校团委空白栏仍会检查
- ✅ 试点 3 份去年材料：42 条 hard 全部有页面/单元格证据；发现并修 2 个误报
- ✅ 四页结构问题合并为一句总括；页数/章节明细仍保留在证据卡，不再刷十几条
- ✅ 发展对象推荐理由后必须加“经XX班团支部讨论决定，同意推荐XX同志为团员发展对象。”
- ✅ 谈心谈话必须第三视角，建议“通过谈话，该同志……”；第一页谈话内容日期必须在申请后 1 个月内
- ✅ 测试扩展到 119 个

### v2.2.0 (2026-11-27)
- ✅ 新增 `TableGrid`：正确解析合并单元格 `gridSpan`/`vMerge`，区分可见单元格与布局网格
- ✅ 新增锚点地图：字段按“标签 + 作用域 + 相对关系”定位，不再固定 6/7/10/11 行
- ✅ 新增 `dv-review inspect-template / map-template`：检查模板结构、生成可复用锚点地图
- ✅ 8 学时限列标题扫描（允许标题和列标题之间夹空行）；谈心占位块不再计入次数
- ✅ 所有事件日期严格 `YYYY年M月D日`，月/日只允许单位数；出生年月仍 `YYYY年M月`
- ✅ 新增称呼规则：指代被推荐人必须用“同志”，禁止“该同学/姓名+同学”等；泛指同学可保留，模糊处人工复核（FR-WORD-001）
- ✅ 补齐校团委红笔：8 学时在支部决议后、谈心 3 个月窗口（默认不查间隔）、培养联系人谈话、
  发展对象完整句式、线下教室、谈话人角色/人名、公示/双面打印/签字盖章人工清单
- ✅ 测试扩展到 101 个

### v2.1.0 (2026-11-26)
- ✅ 新增 `full_review` 子包：入团发展对象材料全量审查（可复用）
- ✅ 新增 `dv-review init / run / calibrate` 命令行
- ✅ 四页结构 Word 渲染检查；兼容 31×11 / 28×10
- ✅ 法定节假日/调休/寒暑假硬判；3 个月培养考察期扣寒暑假
- ✅ 8 学时、谈心谈话、发展对象、院团委/校团委留空栏、签名姓名/日期规则
- ✅ 15 人名单匹配；总表 Excel + 每人修改意见 + 汇总 Markdown + JSON
- ✅ 修复基础校验对出生年月的误报、标签定位、签名/日期解析
- ✅ 测试扩展到 58 个（含 full_review 回归测试）

### v2.0.0 (2026-06-14)
- ✅ 重构为 `document_validator` 可安装包
- ✅ 修复所有历史路径错误
- ✅ 统一核心工具函数，消除代码重复
- ✅ 新增 pytest 自动化测试
- ✅ 新增统一 CLI 入口
- ✅ 一键验证批处理增加 Python 检测
- ✅ 文档与真实目录结构保持一致

### v1.0 (2025-12-05)
- ✅ 支持批量验证多个班级文件夹
- ✅ 生成易读的TXT格式报告
- ✅ 验证民族格式（必须以"族"结尾）
- ✅ 验证出生年月格式（不能包含"日"）
- ✅ 验证日期逻辑（申请、谈话、决议时间关系）
- ✅ 支持多种日期格式（年月日、点号分隔等）
- ✅ 提供一键验证批处理文件

---

**版本**：v2.3.0  
**更新日期**：2026年11月27日
