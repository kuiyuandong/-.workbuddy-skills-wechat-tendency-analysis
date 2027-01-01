# wechat-tendency-analysis

解析微信公众号后台「内容分析 - 数据趋势」导出的 `tendency_*.xls` 二进制文件，一键输出完整运营分析报告。

## 功能

- 每日阅读趋势、周对比、渠道结构、前后半期环比
- 分享收藏发文、文章 TOP 榜、渠道内容线索
- 本地 Python 直接解析 OLE 二进制 xls（内置表格技能读不了此类文件）
- 配套脚本 `scripts/analyze_tendency.py`，已记录数据结构与已知坑

## 目录结构

```
wechat-tendency-analysis/
├── SKILL.md                    # 触发条件 / 数据结构 / 执行流程 / 已知坑 / 环境备忘
├── scripts/analyze_tendency.py # 解析与报告生成脚本
├── README.md
└── .gitignore
```

当用户上传或引用 `tendency` 开头的 `.xls` 并要求「看数据 / 分析 / 看看最近数据」时触发。详见 `SKILL.md`。
