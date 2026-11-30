# 📋 入团积极分子考察表格式验证工具

这是一个用于自动检查入团积极分子考察表填写格式的工具。

## 📦 功能特性

- ✅ 自动检查Word文档中各个字段的填写格式
- ✅ 验证必填项、日期格式、文本长度等
- ✅ 支持单个文档验证和批量验证
- ✅ 生成详细的验证报告
- ✅ 可自定义验证规则

## 🚀 快速开始

### 1. 安装依赖

```bash
pip install -e ".[dev]"
```

### 2. 验证单个文档

```bash
python -m document_validator.cli validate examples/sample.docx
```

或者使用严格验证：

```bash
python -m document_validator.cli validate --strict examples/sample.docx
```

### 3. 批量验证

```bash
python -m document_validator.cli batch 文档文件夹
```

或：

```bash
python -m document_validator.batch_all 文档文件夹
```

## 📝 验证规则说明

验证规则定义在 `src/document_validator/data/validation_rules.json` 文件中。每个字段的验证包括：

### 字段位置定位

使用表格的行列索引来定位字段：

```json
{
  "字段名": "姓名",
  "位置": {
    "类型": "表格",
    "表格索引": 0,
    "行": 2,
    "列": 2
  }
}
```

### 验证规则类型

1. **必填检查**：检查字段是否填写
2. **文本长度**：检查文本的最小/最大长度
3. **日期格式**：验证日期是否符合指定格式
4. **选项验证**：检查是否为指定选项之一
5. **正则表达式**：使用正则表达式验证格式
6. **关键词检查**：检查是否包含必需的关键词

## 📊 验证报告

验证完成后会生成JSON格式的验证报告，包含：

- 总检查项数量
- 错误数量
- 是否通过验证
- 详细的错误列表

## 🔧 自定义验证规则

编辑 `src/document_validator/data/validation_rules.json` 文件可以添加、修改或删除验证规则。

### 添加新规则示例

```json
{
  "字段名": "新字段",
  "位置": {
    "类型": "表格",
    "表格索引": 0,
    "行": 10,
    "列": 3
  },
  "验证规则": {
    "必填": true,
    "类型": "文本",
    "最小长度": 5,
    "最大长度": 20
  },
  "错误提示": "新字段不能为空，长度应在5-20个字符之间"
}
```

### 如何确定字段位置

1. 运行分析工具查看文档结构：
   ```bash
   python tools/analyze_doc.py examples/sample.docx
   ```
2. 查看生成的 `.结构.json` 文件
3. 找到目标字段在表格中的行和列索引
4. 在 `src/document_validator/data/validation_rules.json` 中添加对应的规则

## 📋 当前验证的字段

1. **基本信息**
   - 姓名
   - 性别
   - 出生年月
   - 曾用名
   - 民族
   - 学院年级
   - 所在团支部
   - 何时提出入团申请
   - 现任职务

2. **谈话信息**
   - 谈话人
   - 谈话时间
   - 谈话记录内容

3. **培养信息**
   - 支部决议
   - 培养联系人信息（1-2人，第2位可选）
   - 分团委审核确认

## 💡 使用技巧

1. **查看文档结构**：如果不确定字段位置，先运行 `tools/analyze_doc.py`
2. **批量处理**：将多个文档放在同一文件夹，使用 `python -m document_validator.batch_all`
3. **自定义规则**：根据实际需求修改 `src/document_validator/data/validation_rules.json` 中的规则

## ❓ 常见问题

### Q: 如何添加新的验证规则？
A: 编辑 `src/document_validator/data/validation_rules.json` 文件，参考现有规则的格式添加新规则。

### Q: 如何修改字段位置？
A: 在规则文件中修改对应字段的 `位置` 部分的行列索引。

### Q: 验证报告保存在哪里？
A: 单个文档验证报告保存在文档同目录下，文件名格式：`原文件名_验证报告.json`。批量验证报告保存在指定目录下，文件名包含时间戳。

### Q: 可以验证其他类型的Word文档吗？
A: 可以，只需要修改规则配置文件，对应到新文档的结构即可。

## 📄 文件说明

- `tools/analyze_doc.py` - 文档结构分析工具
- `src/document_validator/validators.py` - 验证器核心
- `src/document_validator/batch_all.py` - 批量验证工具
- `src/document_validator/data/validation_rules.json` - 验证规则配置文件

## 📝 更新日志

### v2.0.0 (2026-06-14)
- 重构为可安装包
- 新增统一 CLI 入口
- 新增 pytest 测试
- 修复历史路径错误

### v1.0 (2025-01-XX)
- 初始版本
- 支持基本信息字段验证
- 支持谈话信息验证
- 支持培养信息验证
- 支持批量验证功能

---

祝你使用愉快！如有问题，请检查验证报告中的错误信息。
