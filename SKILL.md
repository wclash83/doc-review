---
name: doc-review
description: 文档审稿技能 — 直接在 .docx 原文中注入批注气泡和追踪修订痕迹，不重写文档。支持三种模式：合同审查(contract)、报告改稿(report)、方案评审(proposal)。当用户要求审查/审阅/审稿/评审一份 .docx 文件时触发。
---

# 花叔文档审稿技能

不替你重写文档，只留审稿痕迹——批注气泡告诉你「这里有什么问题、为什么要改」，红色删除线+红色新字告诉你「这里建议怎么改」。输出永远是原来的那份 .docx，只是多了批注和修订痕迹，打开 Word 可直接看到审阅模式效果。

## 触发条件

当用户提到以下关键词且涉及 .docx 文件时触发：

- 中文：审稿 / 审查 / 审阅 / 评审 / 批注 / 改稿 / 留修订痕迹 / 留批注
- 英文：review / audit / annotate / redline / comment on / track changes on
- 文件类型：必须是 `.docx`（不支持 .doc / .pdf / .txt）

若用户未指定模式，根据文档内容关键词自动判断：
- 含「合同/协议/条款/甲方/乙方」等 → contract
- 含「报告/分析/调研/白皮书」等 → report
- 含「方案/规划/PRD/运营方案」等 → proposal

## 三种审稿模式

### 合同审查（contract）

适用：商业合同、采购合同、销售合同、NDA、劳动合同

审稿时加载 `references/contract-checklist.md`，重点审查：
- 金额条款是否明确（币种、含税口径、计算方式）
- 付款条件是否合理（账期、违约责任）
- SLA 是否量化（可用性指标 + 违约赔偿）
- 保密条款是否完整（义务范围 + 期限）
- 争议解决条款是否清晰（管辖法院 / 仲裁机构）
- 法律依据是否现行有效
- 违约金条款语法是否完整、比例是否合理
- 不规范表述（公文规范化）

### 报告改稿（report）

适用：商业报告、内部报告、白皮书、调研报告

审稿时加载 `references/report-checklist.md`，重点审查：
- 数据准确性提示（出现需要核对的数据时标记）
- 表述歧义（一句话有多种理解时标出）
- 逻辑跳跃（前后段论证不连贯）
- 用词专业度（口语化或表述模糊时建议替换）
- 结构均衡（章节篇幅差异过大时提示）

### 方案评审（proposal）

适用：项目方案、产品 PRD、运营方案

审稿时加载 `references/proposal-checklist.md`，重点审查：
- 目标/手段对齐（声称要达成的目标和实际方法是否匹配）
- 假设暴露（隐含假设是否清晰列出）
- 风险盲点（重要风险是否被回避或低估）
- 可执行性（步骤是否具体到能落地）
- KPI 与时间表（是否量化）

## 标准工作流

审稿涉及以下步骤：

1. **接收任务** — 确认 .docx 文件路径和审稿模式
2. **解包文档** — 运行 unpack.py 将 .docx 解包为 XML 目录
3. **读取文档** — 读取 word/document.xml，理解段落结构和文本内容
4. **审稿判断** — 根据选定模式的检查清单，逐段审查，输出结构化 JSON 决策列表（不是新文档！）
5. **注入痕迹** — 用 review.py 脚本将 JSON 决策注入到 comments.xml（批注）和 document.xml（修订标记）
6. **打包输出** — 运行 pack.py 生成 `<原文件名>.reviewed.docx`
7. **验证输出** — 运行 validate.py 确认文件合规
8. **交付摘要** — 向用户提供审稿摘要

### 步骤 2：解包

```bash
python /root/.codebuddy/plugins/marketplaces/codebuddy-plugins-official/plugins/docx/scripts/office/unpack.py <input.docx> <unpacked_dir>
```

### 步骤 4：审稿判断

模型只输出结构化 JSON，**不输出新文档**。JSON 格式见下方「审稿决策 JSON 格式」。

### 步骤 5：注入痕迹

使用 comment.py 注入批注，然后手动在 document.xml 中添加标记：

```bash
# 注入批注条目（文本需要预转义 XML）
python /root/.codebuddy/plugins/marketplaces/codebuddy-plugins-official/plugins/docx/scripts/comment.py <unpacked_dir> <comment_id> "<批注文本>" --author "花叔 AI 审稿" --initials "花叔"
```

然后在 document.xml 中对应段落添加标记：
```xml
<w:commentRangeStart w:id="<comment_id>"/>
  ... 被批注的内容（原有的 w:r 元素） ...
<w:commentRangeEnd w:id="<comment_id>"/>
<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="<comment_id>"/></w:r>
```

对于修订痕迹，在 document.xml 中使用 w:ins/w:del 标签替换原有文本：
```xml
<!-- 删除旧文本 -->
<w:del w:id="<del_id>" w:author="花叔 AI 审稿" w:date="2025-01-01T00:00:00Z">
  <w:r><w:rPr>...原格式...</w:rPr><w:delText>旧文本</w:delText></w:r>
</w:del>
<!-- 插入新文本 -->
<w:ins w:id="<ins_id>" w:author="花叔 AI 审稿" w:date="2025-01-01T00:00:00Z">
  <w:r><w:rPr>...原格式...</w:rPr><w:t>新文本</w:t></w:r>
</w:ins>
```

### 步骤 6：打包输出

```bash
python /root/.codebuddy/plugins/marketplaces/codebuddy-plugins-official/plugins/docx/scripts/office/pack.py <unpacked_dir> <output.docx> --original <input.docx>
```

### 步骤 7：验证

```bash
python /root/.codebuddy/plugins/marketplaces/codebuddy-plugins-official/plugins/docx/scripts/office/validate.py <output.docx>
```

## 审稿决策 JSON 格式

模型审查后输出的 JSON 必须严格遵循以下 Schema（见 scripts/review_schema.json）：

```json
[
  {
    "comment_id": 0,
    "severity": "CRITICAL",
    "match_text": "被批注的原文片段（用于在 document.xml 中精确定位）",
    "comment_text": "[CRITICAL] 问题描述 + 修改建议",
    "suggestion": "简短修改建议（用于审稿摘要）",
    "revision": {
      "old_text": "需要替换的旧文本",
      "new_text": "替换后的新文本"
    }
  }
]
```

字段说明：
- `comment_id`：批注 ID，从 0 开始递增，必须唯一
- `severity`：问题等级，必须为 `CRITICAL` | `WARNING` | `INFO`
- `match_text`：在 document.xml 中用于精确匹配定位的文本片段。应尽量短但足够唯一
- `comment_text`：批注内容，格式为 `[SEVERITY] 问题描述。建议：XXX`
- `suggestion`：一句话修改建议，用于审稿摘要表
- `revision`：可选。如果不提供，只加批注不做修订。如果提供，old_text 必须是 match_text 中的子串，用于 w:del/w:ins 修订标记

## 批注作者署名

- 批注默认作者：`花叔 AI 审稿`
- 默认缩写：`花叔`
- 用户可通过参数覆盖（如 `--author "XX律师" --initials "XX"`）

## 输出规范

交付给用户两个东西：

1. **`<filename>.reviewed.docx`** — 原文 + 全部批注和修订痕迹，可直接在 Word 里打开看到审阅模式效果
2. **审稿摘要** — 告诉用户审查结果概览

### 审稿摘要模板

```
## 审稿摘要

**文件**：`<filename>.reviewed.docx`

### 统计

| 指标 | 数量 |
|---|---|
| 批注总数 | N 条 |
| CRITICAL 级别 | X 条 |
| WARNING 级别 | Y 条 |
| INFO 级别 | Z 条 |
| 修订痕迹 | M 处 |

### 批注清单

| ID | 级别 | 位置 | 问题摘要 |
|---|---|---|---|
| 0 | CRITICAL | XX条款 | XXX |

### 修订痕迹

| 修订 | 原文 | 替换为 |
|---|---|---|
| D0/I0 | 旧文本 | 新文本 |

### 建议优先处理

1. **P1（最紧急）**：批注 #X — 简述
2. **P2（紧急）**：批注 #Y — 简述
```

## 三层失败保护

| 层 | 机制 |
|---|---|
| 1. JSON Schema 强校验 | 模型输出必须符合 review_schema.json，不符合自动重试（最多 3 次） |
| 2. 字符串精确匹配 | 不靠模型「知道位置」，靠 `match_text` 在段落里查找 |
| 3. 单条失败隔离 | 某条批注匹配不到 → 跳过并记录，不影响其他 |

最差降级为「只保留能匹配成功的那些批注」，永远不会整篇翻车。

## 注意事项

- **只处理 .docx** — 不支持 .doc / .pdf / .txt，提示用户先转换
- **不删除原文内容** — 所有「删除」都是修订标记，用户在 Word 里可一键拒绝
- **不上传** — 任何情况下都不会把文档发到云端
- **大文档处理** — 超过 10000 字时分段审查，最终统一写入
- **原文件不覆盖** — 输出为 `<原文件名>.reviewed.docx`
- **修订标记的 w:del 和 w:ins 的 w:id 必须全局唯一** — 从 100 开始递增，避免与批注 ID 冲突
- **commentRangeStart 和 commentRangeEnd 是 w:p 的直接子元素** — 绝不能放在 w:r 里面
- **使用 XML 实体表达智能引号** — `&#x2018;` `&#x2019;` `&#x201C;` `&#x201D;`

## 核心信念

> **审稿人留下的不是改后的文档，是审议的痕迹。**
> 一份合同你签字之前，律师告诉你「这条改了字号」是没用的，他要告诉你「这条原话有歧义、所以建议改成 XX」。本技能做的就是这件事——让 AI 留下和人类律师同样格式的痕迹。
