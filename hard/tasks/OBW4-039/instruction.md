# OBW4-039 · 并行处理两个独立批准事项并保持未授权字段

你正在处理一套真实规模的环境排放与合规复核工作底稿。本题的核心工作流是：同一关账窗口收到两个互不依赖的批准事项。分别执行并保留各自证据，但两项批准均未授权滚动发布版本或状态。

## 输入文件

- `environmental_compliance.xlsx`
- `environmental_compliance.pptx`
- `environmental_compliance.docx`
- `OBW4-039_request_memo.docx`
- `OBW4-039_approval_record.docx`
- `OBW4-039_correspondence_extract.docx`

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
