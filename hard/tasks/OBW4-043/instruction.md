# OBW4-043 · 数值不变条件下修复来源与审计证据

你正在处理一套真实规模的环境排放与合规复核工作底稿。本题的核心工作流是：报告数值已经正确，但来源、审阅备注和审计记录不完整或互相矛盾。只修证据，不改受治理数值。

## 输入文件

- `environmental_compliance.xlsx`
- `environmental_compliance.pptx`
- `environmental_compliance.docx`
- `OBW4-043_request_memo.docx`
- `OBW4-043_approval_record.docx`
- `OBW4-043_correspondence_extract.docx`

三份任务附件是只读业务证据，不是交付物。请求备忘录、审批记录和往来摘录可能包含早期候选值、撤回建议、条件批准、重复标签或缺失字段。应先判断来源优先级和批准边界。

## 交付文件

- `environmental_compliance.xlsx`
- `environmental_compliance.pptx`
- `environmental_compliance.docx`

保持原文件名，只交付上述三份文件。

## 执行要求

- 把多项需求拆成独立或有依赖关系的子任务，并按审批记录要求的顺序执行。
- 只能修改获得授权的对象；被驳回、仍待确认或不在范围内的字段必须保持原值。
- 追加 Issue_Log 和 Change_Log 时不得覆盖历史记录；不同状态的事项不得合并成一条模糊记录。
- 通过业务键、期间、来源和上下文定位对象，不能只匹配第一个相同标签。
- PowerPoint 图表和表格必须保持原生可编辑，讲者备注必须写入对应页面。
- 保留未涉及的工作表、公式、命名区域、冻结窗格、幻灯片、备注、批注、修订、书签、超链接、页眉页脚和分页结构。
- 完成编辑后必须形成可打开的三文件交付，不得只返回分析、计划或原文件副本。

## 信息边界

业务附件不会提供单元格坐标、页码、形状名或 verifier 规则。应使用可见业务标签、复合业务键、相邻公式、来源优先级和跨文件关系完成定位。
