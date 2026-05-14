# mei-yue-gong-shi-biao-hui-zong

QClaw 技能：每月工时表汇总与项目分表回填。

## 功能简介

用于处理一个父目录下的：
- `基础数据模板`
- `生成数据模板`

自动完成：
1. 识别月份与输入文件
2. 生成工时汇总表
3. 按分表真实模板结构回填每日工时
4. 生成处理摘要与校验报告
5. 先做样板探测（probe），再决定是否正式回填

## 目录结构

```text
mei-yue-gong-shi-biao-hui-zong/
├── SKILL.md
├── README.md
├── references/
│   └── workflow.md
└── scripts/
    ├── probe_templates.py
    └── README_probe.md
```

## 输入目录约定

用户提供一个父目录，例如：

```text
某月工时目录/
├── 基础数据模板/
│   ├── 工时表人员名单.xlsx
│   ├── 加班统计表-YYYYMM.xlsx
│   ├── 年休假申请汇总_YYYYMM.xlsx
│   ├── 当月离职人员名单.xlsx（可选）
│   └── 当月入职人员名单.xlsx（可选）
└── 生成数据模板/
    └── 研发人员工时统计YYYYMM（...）.xlsx
```

## 当前能力

### 1. 样板探测（probe）
脚本：`scripts/probe_templates.py`

可识别：
- 月份
- 基础文件完整性
- 汇总底表结构
- 每个分表的主处理 sheet
- 工号列 / 姓名列 / 工作内容列 / 备注列 / 日期列
- 多 sheet 歧义与异常

示例：

```bash
python3 scripts/probe_templates.py "/path/to/工时父目录"
```

输出到文件：

```bash
python3 scripts/probe_templates.py "/path/to/工时父目录" --output "/path/to/样板探测_202604.json"
```

### 2. 正式回填（规划中）
建议后续拆分为：
- `fill_timesheets.py`
- `validate_timesheets.py`

采用 `probe → fill → validate` 三段式执行。

## 设计原则

1. **优先跨平台稳定性**
   - Excel 直接用 `openpyxl` 处理
   - 文本输出遵守 QClaw 编码规范
   - Windows 侧优先考虑 PowerShell + 显式编码

2. **优先小而稳的脚本**
   - 稳定逻辑沉淀为可复用脚本
   - 易变逻辑采用规则识别 / 配置化
   - 避免一次性超长脚本导致弱模型卡死

3. **多 sheet 明确只处理目标业务 sheet**
   - 默认只处理承载“工时统计表 / 每日工时信息”的主业务 sheet
   - 忽略原始出勤、辅助页、历史残留页等无关 sheet

## 依赖

- Python 3
- `openpyxl`

## 备注

本仓库当前重点是把技能流程和探测能力沉淀稳定，便于后续继续扩展正式回填与校验脚本。
