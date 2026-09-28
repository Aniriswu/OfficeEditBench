# 补齐设施巡检状态

`Inspections` 记录的 `Status` 一列还没有填。请按照 `Settings` 里的报表日期，为全部巡检记录填入可随到期日和完成日变化的公式：完成日在到期日或之前为 `Closed on time`，完成日晚于到期日为 `Closed late`；尚未完成且到期日早于报表日期为 `Overdue`，其余为 `Open`。`Summary` 现有的状态计数应能随之反映实际记录。不要改原始巡检日期、人员和备注。交付 `inspections.xlsx`。
