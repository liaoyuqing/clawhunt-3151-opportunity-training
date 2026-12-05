# 验收条目 × 产物 × 证据

| # | 验收要求 | 产物位置 | 证据 |
| --- | --- | --- | --- |
| 1 | 课件 28–32 页，每页都有讲师备注 | `deck/opportunity-manager-training.pptx`（32 页）、`deck/opportunity-manager-training.pdf`（32 页） | `docs/evidence/deck-stats.json`：slides=32、notes_min_chars=119、empty_notes=[]；`verify_deck.py` 的 AC1 三项全 PASS |
| 2 | 7 种商机状态各有完成标准说明，逐项核对 | 第 9 页总表（7 行，每行一句完成标准 + 出口），第 10–12 页按状态列 5 条 `✓` 核对项 + 出口 + 卡点 | `verify_deck.py` AC2：7 状态齐备、每状态 ≥5 条核对项全部 PASS；`docs/evidence/deck-stats.json` 的 `state_pages` |
| 3 | 虚构案例覆盖需求、匹配、引荐、洽谈、结案 5 个环节 | 第 28–32 页，标题含「环节 n/5」，主角 `OP-2026-0187` 青禾智造 | `verify_deck.py` AC3 五个环节各页命中：page=[28] [29] [30] [31] [32] |
| 4 | 8 个章节均有对应页面，目录页列出页码 | 章节扉页第 4/8/13/17/20/22/24/26 页；目录第 3 页列 `P4 P8 P13 P17 P20 P22 P24 P26` | `verify_deck.py` AC4：8 章命中 + 扉页数=8 + 目录页码与扉页逐一对齐，全 PASS |
| 5 | 100 分钟授课、面向商机经理 | 第 2 页时间表（00:00–01:40 六段）；每页备注标注讲解分钟数 | `docs/evidence/notes-digest.txt` 首行标注分钟数；`deck-stats.json` 备注总字符 7141 |
| 6 | 商机池列表 7 列、7 状态、详情 5 个页签 | 第 7 页线框①（7 列 7 行）、第 15 页线框②（5 页签 + 复核面板）、第 9 页状态总表 | `wireframes/*.svg` 源文件 + `deck/assets/*.png`；`docs/evidence/slide-07-pool.png`、`slide-15-detail.png` |
| 7 | 第 8 章 Agent 用法与红线 | 第 27 页：两 Agent 输入/输出/人做什么 + 三条红线（输出进复核队列、不直接对外、AI 不计算金额、人工录入、署名复核） | `verify_deck.py` 第 27 页文本命中「复核队列」「AI 不计算金额」等；见 `docs/evidence/notes-digest.txt` 第 27 行 |
| 8 | 线框示意图用 SVG 源文件、PPT 内嵌图片 | `wireframes/opportunity-pool.svg`、`wireframes/opportunity-detail.svg` → `deck/assets/*.png` | `build/render_wireframes.py`、`build/render_png.py` 真实输出见 `docs/evidence/build-log.txt` |
