# probe_templates.py 使用说明

## 作用
用于在正式回填工时前，先做“样板探测”，识别：
- 月份
- 基础文件完整性
- 汇总底表结构
- 每个分表的主处理 sheet
- 工号列 / 姓名列 / 工作内容列 / 备注列 / 日期列
- 多 sheet 歧义和明显异常

## 典型命令
```bash
python3 scripts/probe_templates.py "/path/to/工时父目录"
```

输出 JSON 到文件：
```bash
python3 scripts/probe_templates.py "/path/to/工时父目录" --output "/path/to/样板探测_202604.json"
```

## 当前输出字段
- `month_detection`
- `base_files`
- `summary_template`
- `template_probes`
- `issues`
- `ready_for_fill`

## ready_for_fill 判定
仅当以下条件都满足时为 `true`：
- 月份识别一致
- 必需基础文件存在
- 汇总底表可识别
- 每张分表都能稳定识别主处理 sheet
- 无歧义或关键结构异常

## 当前设计原则
1. **只探测，不写 Excel**
2. **优先识别真正的业务 sheet，忽略无关 sheet**
3. **问题尽早暴露，不冒险自动回填**
4. **结果输出成统一 JSON，便于后续 fill / validate 消费**

## 后续建议
下一步适合继续做：
1. 增加 Markdown 摘要输出
2. 让 fill 脚本优先读取 probe JSON，而不是重复猜结构
3. 增加节假日/年份配置读取能力
