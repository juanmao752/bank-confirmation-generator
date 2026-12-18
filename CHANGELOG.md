# Changelog

All notable changes to `bank-confirmation-generator` will be documented in this file.

## [0.1.1] - 2026-12-18

### Fixed & Improved
- **精度与校验规则对齐**：预检金额清洗统一执行 15 位有效数字拦截，防止 Excel 浮点公式尾差通过预检后在控制表生成阶段报错或写入 Word；补齐委托贷款拆分列及单栏合并起止日期倒置校验、贴现票据出票/贴现/到期日期顺序校验。
- **开户清单比对与扣款豁免口径**：`control_table.py` 读取开户清单（`.xlsx`/`.xls`/`.txt`）并核对账户时统一去除空白字符并保留前导零；扣款账号（`debit_account`）保持默认必填，并支持在确认记录中显式填写「不适用」或「无需扣款」以触发 Word 删除扣款授权段。
- **跨平台与输入兼容加固**：移除 `formatting.py` 默认 `WINDIR` 硬编码盘符；将多处 `zip(..., strict=True)` 替换为兼容 Python 3.9+ 的等长校验辅助函数；捕获损坏或加密 `.xls` 的 `xlrd.XLRDError` 并输出可读提示；积木式 `.xlsm` 支持安全的相对内部工作表路径（如 `./worksheets/...`）并保持越界与外链拦截；为 `control_table.py`、`mapping_profile.py`、`signature_layout.py`、`make_control_template.py` 补充 UTF-8 控制台输出保护，并对齐 `control_table.py` 独立入口对重复 JSON 键、`NaN` 及 `.xlsm` 输入的校验。
- **模板与文档完善**：`SKILL.md` 补充相对根目录路径声明并明确 Python 3.9+ 运行环境；`templates/3-8-2 银行账户核查控制表（空白模板）.xlsx` `C5` 列头统一为「底稿索引号」；`templates/函证基本信息补充表.xlsx` 补充「函证依据」行并更新「业务类型」示例；积木式「资金池」附表 `sequence`/`序号` 列纳入可识别字段以减少无关未映射提示。

## [0.1.0] - 2026-12-18

### Added
- **跨模板 Excel 银行资料预检与结构识别**：支持 `.xls`、`.xlsx` 及受支持的 `.xlsm`（只读、不执行宏），通过表头/上层标题、字段搭配与函证编号关系识别结构并生成预检报告；支持将人工确认后的列映射保存为可复用模板规则并校验结构一致性。
- **格式一与格式二 Word 询证函草稿生成**：依据人工确认记录和补充表批量生成可编辑的格式一、格式二 Word 草稿，按字段类型规范处理范围明确明细的空白默认值并保留填写与默认留痕。
- **配套 3-8-2 银行账户核查控制表输出**：同步生成配套控制表，区分正常账户、注销/待查账户及外币折人民币口径。
- **结构与原生 Word 版式复核**：提供 `--layout auto/structural/word` 三档校验与阶段计时输出，支持 71 项回归测试与并发一致性校验。
