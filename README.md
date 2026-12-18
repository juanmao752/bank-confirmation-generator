<div align="center">

# bank-confirmation-generator

**面向投行尽调、保荐与审计场景的银行询证函批量生成 AI Agent Skill**

[![Version](https://img.shields.io/badge/version-v0.1.1-2563EB?style=flat-square)](CHANGELOG.md)
[![Python](https://img.shields.io/badge/Python-3.9%2B-3776AB?style=flat-square&logo=python&logoColor=white)](https://www.python.org/)
[![Platform](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-10B981?style=flat-square)](#)
[![License](https://img.shields.io/badge/License-MIT-6B7280?style=flat-square)](LICENSE)

把不同机构、不同表头的银行资料 Excel（`.xls` / `.xlsx` 及受支持的积木式 `.xlsm`）交给 AI Agent，自动只读预检并批量生成可编辑的格式一 / 格式二 Word 询证函草稿与配套 `3-8-2 银行账户核查控制表`。

</div>

---

![能力概览与交付成果](https://raw.githubusercontent.com/juanmao752/skill-assets/main/bank-confirmation-generator/01-overview.jpg)

## 做什么、交付什么？

做投行尽调、保荐或审计时，最耗时的往往是把不同机构给的银行明细、销户清单、借款/担保台账一一核对并贴进标准询证函，再同步维护控制表。稍有疏忽还容易出现账号前导零丢失、折行、签章跨页或把缺栏当成“无”。

**`bank-confirmation-generator`** 遵循“**只读不猜填、先预检再出稿**”的原则，一次运行交付三类文件：

- **格式一 / 格式二 Word 询证函草稿**：按财政部《银行函证工作操作指引》标准附式结构生成，自动计算列宽防止账号和金额折行、防签章跨页；格式一空白默认按字段类型处理并逐格留痕。
- **配套 `3-8-2 银行账户核查控制表.xlsx`**：保留文本前导零，外币不强行折算，支持对照开户清单核查遗漏账号（AH 列）。
- **预检与留痕报告**：完整列出缺项、口径冲突、公式缓存来源及原表物理坐标，方便项目组逐项核对确认。

---

## 3 步使用流程

![3 步批量出询证函与控制表](https://raw.githubusercontent.com/juanmao752/skill-assets/main/bank-confirmation-generator/02-workflow.jpg)

1. **只读预检**：同时核对表头层级、字段搭配与函证索引关联，不执行 `.xlsm` 宏、不修改原表；金额超过 15 位有效数字（含浮点尾差）、日期倒置或歧义列自动拦截。
2. **人工确认**：项目组补填共用信息（支持使用 `templates/函证基本信息补充表.xlsx`）与各函范围、否定项；经批准的同版银行模板列规则可保存复用。
3. **批量出稿**：一条命令输出全部 Word 草稿与 3-8-2 控制表，同步完成结构校验；在装有桌面 Word 与 `pywin32` 的 Windows 环境下支持原生 Word 签章分页与折行复核（`--layout auto` / `word`）。

---

## 快速开始

### 1. 环境前提

- **Python 3.9 及以上版本**
- 安装依赖（位于本 Skill 根目录）：

```bash
pip install -r requirements.txt
```

> 若需要在 Windows 上启用原生 Word 版式校验（`--layout word`），需本机已安装桌面 Word 与 `pywin32`。

### 2. 一句话让 AI Agent 自动安装

把下面这段话直接发给你的 AI Agent（支持 Claude Code / Cursor / Codex / WorkBuddy / Antigravity 等）：

> 请帮我从 https://github.com/juanmao752/bank-confirmation-generator 下载并安装这个 Skill（如果本机没有 git，请下载最新 Release 的 zip 包解压到我的 skills 目录）。以后我提供银行资料 Excel 时，按该 Skill 的流程先预检并列出需要确认的事项，确认后再批量生成询证函 Word 草稿和 3-8-2 控制表。

### 3. 命令行直接调用

```bash
# 1）预检（生成含原表坐标与待确认项的私有报告）
python3 scripts/run_pipeline.py preflight --format 1 --excel 资料.xlsx \
  --report 预检.json --timings 预检计时.json

# 2）携带人工确认记录批量生成 Word 草稿与 3-8-2 控制表
python3 scripts/run_pipeline.py generate --format 1 --excel 资料.xlsx \
  --answers 已确认.json --out-dir ./函证草稿 \
  --layout auto --timings 生成计时.json
```

---

## 常用参数

| 参数 | 说明 |
| --- | --- |
| `--format {1,2}` | 指定生成格式一（需列明待核明细/否定项）或格式二（仅填识别范围信息，保留银行填写区） |
| `--excel <路径>` | 原始银行资料 `.xls` / `.xlsx` 或受支持的积木式 `.xlsm`，可重复指定多份工作簿 |
| `--supplement <路径>` | 指定已填写的 `templates/函证基本信息补充表.xlsx` |
| `--answers <路径>` | 指定经项目组确认的 JSON（共用字段、单函范围/否定项、列映射或逐行修正） |
| `--account-list <路径>` | 指定开户清单（`.xlsx` / `.xls` / `.txt`），用于控制表 AG/AH 列比对遗漏账号 |
| `--layout {auto,structural,word}` | 版式校验模式：自动（Windows 尽力原生 Word）、仅结构、或强制原生 Word 通过 |

---

## 版本记录

详见 [CHANGELOG.md](CHANGELOG.md)。

## 合规与免责声明

本工具仅作为尽调、保荐或审计工作中的文档制备辅助工具，生成的 Word 与 Excel 控制表均为**待复核草稿**，不构成任何审计、保荐或合规确认意见，亦不具备自动发函、签章、报送或核验回函真实性的能力。实际使用时，请项目组按《银行函证工作操作指引》、证监会监管规则及机构内部质控要求完成全部人工复核与审批。

## License

MIT License. See [LICENSE](LICENSE).
