"""Build the 50-task easy tier from existing, licensed Office inputs.

This script copies source files and writes benchmark metadata only. It never
edits an Office document; reference editing lives in format-specific tools.
"""

from __future__ import annotations

import json
import shutil
import hashlib
from pathlib import Path

import openpyxl
from docx import Document
from pptx import Presentation


ROOT = Path(__file__).resolve().parents[2]
PACK = ROOT / "easy"


def old_easy(number: int, ext: str) -> Path:
    matches = list((PACK / "fixtures" / "legacy_easy").glob(f"{number:03d}_*/input.{ext}"))
    assert len(matches) == 1, (number, matches)
    return matches[0]


def old_medium(number: int, ext: str) -> Path:
    matches = list((ROOT / "medium").glob(f"**/tasks/OBM-{number:03d}/input/*.{ext}"))
    assert len(matches) == 1, (number, matches)
    return matches[0]


def xl(source, slug, title, instruction, edits):
    return dict(category="xlsx", source=source, slug=slug, title=title, instruction=instruction, edits=edits)


def cell(sheet, address, value, kind="value", fmt=None):
    out = dict(sheet=sheet, address=address, value=value, kind=kind)
    if fmt:
        out["number_format"] = fmt
    return out


SPECS = [
    xl(old_easy(1, "xlsx"), "order_date", "订单日期转为可排序日期",
       "订单 SO-101 的日期是文本。请把这一格改为真正的 Excel 日期 2025-01-03，显示为 yyyy-mm-dd；其他订单不要改。",
       [cell("Data", "B2", "2025-01-03", "date", "yyyy-mm-dd")]),
    xl(old_easy(3, "xlsx"), "missing_revenue", "补齐一笔收入公式",
       "订单 SO-103 的 Revenue 漏了公式。请按本行 Units × Price 补齐，让后续单价变动仍能更新结果。",
       [cell("Data", "G4", "=E4*F4", "formula")]),
    xl(old_easy(4, "xlsx"), "wrong_revenue", "修正一笔收入公式",
       "订单 SO-104 的 Revenue 引用了上一行价格。请改为本行 Units × Price，保留其他订单。",
       [cell("Data", "G5", "=E5*F5", "formula")]),
    xl(old_easy(5, "xlsx"), "fx_assumption", "更新汇率假设",
       "财务已确认本版 CNY/USD 汇率采用 7.00。请只更新假设值，让汇总页原有公式继续引用它。",
       [cell("Assumptions", "B3", 7.0)]),
    xl(old_easy(11, "xlsx"), "order_city", "更正订单城市",
       "订单 SO-104 的城市登记错了，实际为 Chengdu。请更正这笔订单的城市，保留其他字段和隐藏设置。",
       [cell("Data", "C5", "Chengdu")]),
    xl(old_easy(12, "xlsx"), "dashboard_title", "更正销售看板标题",
       "这份销售看板的签发名称为 FY2025 Sales Dashboard。请更正顶部标题，保留原合并单元格和样式。",
       [cell("Summary", "A1", "FY2025 Sales Dashboard")]),
    xl(old_easy(13, "xlsx"), "unit_price", "更新单笔订单单价",
       "审批价单确认订单 SO-101 的单价为 105。请只改这一笔的 Price，保留收入计算公式和货币格式。",
       [cell("Data", "F2", 105)]),
    xl(old_easy(15, "xlsx"), "sales_total", "修复收入汇总公式",
       "销售汇总应加总 Data 页的 Revenue，而不是其他列。请修复汇总页的总收入公式，不改订单明细。",
       [cell("Summary", "B2", "=SUM(Data!G2:G11)", "formula")]),
    xl(old_easy(16, "xlsx"), "units_correction", "更正订单数量",
       "订单 SO-103 的实际 Units 是 44。请只改该数量，保留冻结窗格和隐藏的工作表、行列。",
       [cell("Data", "E4", 44)]),
    xl(old_easy(17, "xlsx"), "risk_status", "更新订单风险状态",
       "最新跟进记录显示 SO-104 已进入 At Risk。请只更新这笔订单的状态，其他相同状态文本不要动。",
       [cell("Data", "H5", "At Risk")]),
    xl(old_easy(18, "xlsx"), "chinese_sum", "修复中文工作表汇总",
       "“汇总”页的收入总额应求和“明细”页 G2:G11。请修复公式，保持原工作表名称。",
       [cell("汇总", "B2", "=SUM('明细'!G2:G11)", "formula")]),
    xl(old_medium(1, "xlsx"), "service_date", "规范一条服务工单日期",
       "工单 SR-00001 的 Opened 是文本日期。请转成真正的 Excel 日期 2026-01-01，显示为 yyyy-mm-dd；其他工单不要改。",
       [cell("Requests", "B2", "2026-01-01", "date", "yyyy-mm-dd")]),
    xl(old_medium(3, "xlsx"), "tax_rate", "更新常规采购税率",
       "Rates 已批准 2026 年 7 月起常规税率为 6%。请把当前税率改为 6%，并将 Summary 的税率说明同步为“常规采购适用税率 6%，例外单据按已批准税率结算。”；例外单据和采购明细不动。",
       [cell("Rates", "B2", 0.06), cell("Summary", "B4", "常规采购适用税率 6%，例外单据按已批准税率结算。")]),
    xl(old_medium(11, "xlsx"), "monthly_net", "补正四个月净销售公式",
       "月结表的 NetSalesGBP 不应直接等于 GrossSalesGBP。请在 Monthly_Summary 的四个月净销售格使用“毛销售减取消金额”的逐行公式，保留交易明细。",
       [cell("Monthly_Summary", f"D{r}", f"=B{r}-C{r}", "formula") for r in range(5, 9)]),
    xl(old_medium(12, "xlsx"), "approved_price", "录入已批准商品价格",
       "Approval_Record 确认商品 85123A 的批准价为 £3.35。请更新 Price_Approval 中该商品的批准价，历史交易价格不动。",
       [cell("Price_Approval", "B5", 3.35)]),
    xl(old_medium(15, "xlsx"), "quote_comparable", "修正一项报价可比性",
       "Q-0002 报价的采购品类与供应商提供品类不同。请让 Comparison 页该行的 Comparable? 按两列品类自动判断，相同为 Comparable，不同为 Not comparable。",
       [cell("Comparison", "F6", '=IF(C6=D6,"Comparable","Not comparable")', "formula")]),
    xl(old_medium(16, "xlsx"), "completion_metric", "更正两行完成率引用",
       "比较页说明采用 C150_4（150% 正常时间完成率），但 BriefMetric 两行仍引用 C200_4。请让两行都引用各自同一行的 C150_4，保留源数据。",
       [cell("Comparison", "E5", "=C5", "formula"), cell("Comparison", "E6", "=C6", "formula")]),
    xl(old_medium(18, "xlsx"), "energy_kwh", "修正图表用电量单位",
       "Conversion 页的 ChartTotalKWh 三行目前直接引用 MWh。请让每行公式把本行 MWh 乘以 1,000；原始 State_Monthly 不动。",
       [cell("Conversion", f"D{r}", f"=C{r}*1000", "formula") for r in range(5, 8)]),
    xl(old_medium(21, "xlsx"), "assets_thousands", "修正流动资产单位",
       "Financial_Summary 的流动资产标成“千美元”，当前公式却返回美元。请在原公式基础上除以 1,000，仍保留对 XBRL 的引用。",
       [cell("Financial_Summary", "B5", '=SUMIFS(XBRL!$G$2:$G$1101,XBRL!$A$2:$A$1101,"ADVANCED MICRO DEVICES INC",XBRL!$D$2:$D$1101,"20250930",XBRL!$E$2:$E$1101,"AssetsCurrent",XBRL!$F$2:$F$1101,"0")/1000', "formula")]),
    xl(old_medium(26, "xlsx"), "published_power_price", "更新住宅电价假设",
       "项目位于加州，采用 2024 年 6 月已发布的住宅电价 33.24 美分/kWh。请更新 Assumptions 中这一项，保留成本估算公式和原始州数据。",
       [cell("Assumptions", "B5", 33.24)]),
]


def ppt(source, slug, title, instruction, edit):
    return dict(category="pptx", source=source, slug=slug, title=title, instruction=instruction, edits=[edit])


def ppt_text(slide, old, new):
    return dict(kind="text", slide=slide, old=old, new=new, exact=(slide == 1))


SPECS += [
    ppt(old_easy(21, "pptx"), "cover_quarter", "更正经营回顾封面季度",
        "封面季度误写为 Q1。请把封面标题改为 Q2 Business Review；其他对象不动。",
        ppt_text(1, "Q1 Business Review", "Q2 Business Review")),
    ppt(old_easy(22, "pptx"), "narrative_copy", "润色一处经营说明",
        "第 2 页经营说明请把“Revenue increased”改成“Revenue grew”，保留该句其余文字和版式。",
        ppt_text(2, "Revenue increased", "Revenue grew")),
    ppt(old_easy(24, "pptx"), "kpi_fill", "更换毛利率卡片底色",
        "设计规范确认第 2 页 Margin 卡片应使用浅绿色 #DFF3E4。请只改该卡片的填充色。",
        dict(kind="fill", slide=2, shape="kpi_margin", color="DFF3E4")),
    ppt(old_easy(30, "pptx"), "table_apac", "更新 APAC 季度表格值",
        "区域负责人确认第 4 页原生表格中 APAC 的 Q2 值为 128。请只改这一格，保留可编辑表格。",
        dict(kind="table", slide=4, shape="performance_table", row=3, col=2, old="118", new="128")),
    ppt(old_easy(32, "pptx"), "action_wording", "明确招聘行动对象",
        "第 5 页第二条行动项应写为“2  Accelerate support hiring”，请更正文案，不改位置和其他行动项。",
        ppt_text(5, "2  Accelerate hiring", "2  Accelerate support hiring")),
]


PPT_TITLES = [
    (5, "季度服务简报", "第三季度服务简报", "封面应明确这份材料对应第三季度。"),
    (6, "服务工单培训", "一线服务工单培训", "培训负责人要求封面明确受众是一线人员。"),
    (7, "社区设施经费申报", "社区设施无障碍经费申报", "申报封面需要点明无障碍项目范围。"),
    (32, "加州月度销售复核", "加州月度电力销售复核", "例会材料封面需要写明销售指标属于电力。"),
    (34, "同伴国家比较", "同伴国家 GDP 比较", "封面标题需写清比较的指标。"),
    (35, "准点服务复核", "航班准点服务复核", "封面标题需写清服务对象是航班。"),
    (37, "月度能源汇报", "月度电力销售汇报", "封面标题需与本稿的电力销售主题一致。"),
    (38, "退款复盘", "零售退款复盘", "经营会议的封面需写清零售业务。"),
    (39, "机构对比", "高校机构完成率对比", "封面需写明本稿比较的是完成率。"),
    (41, "合同到期复核", "采购合同到期复核", "委员会材料封面需注明采购合同。"),
    (43, "申报期核对", "财务申报期核对", "培训封面需注明财务申报口径。"),
    (46, "培训材料", "一线流程培训材料", "无障碍培训封面需写清材料主题。"),
    (47, "实施计划", "项目实施计划", "项目办公室要求封面采用完整名称。"),
    (51, "一线服务工单培训", "一线服务工单培训 2026 秋季", "新一轮培训封面需注明秋季班次。"),
    (52, "采购委员会续约例会", "采购委员会续约例会 2026 年 9 月", "委员会要求封面标明本次会议月份。"),
]
PPT_BODY = {
    34: ("不同年份分别计算，不能混入地区聚合。", "各年份应分别计算，不应混入地区聚合值。", "第 3 页均值口径的第二句需改得更清楚，数值和图表不动。"),
    35: ("到港延误 <15 分钟计为准点。", "到港延误少于 15 分钟计为准点。", "第 3 页准点定义要改为便于朗读的文字，阈值含义不变。"),
    39: ("当前不适合本页的 150% 比较。", "不用于本页的 150% 比较。", "第 3 页完成率说明需明确本页不采用 C200_4，其他定义不动。"),
    41: ("到期柱按当前批准日期分组。", "到期柱按当前获批的到期日分组。", "第 3 页统计口径需说清楚使用的是获批到期日。"),
    46: ("备注供讲者使用，不能替代替代文字。", "讲者备注供现场说明，不能替代图片的替代文字。", "第 3 页无障碍说明需要区分讲者备注与图片替代文字。"),
}
for number, old, new, reason in PPT_TITLES:
    if number in PPT_BODY:
        before, after, context = PPT_BODY[number]
        SPECS.append(ppt(old_medium(number, "pptx"), f"deck_{number:03d}", f"完善{old}说明文字", f"{context}请把“{before}”改为“{after}”，保留原文本框和版式。", ppt_text(3, before, after)))
    else:
        SPECS.append(ppt(old_medium(number, "pptx"), f"deck_{number:03d}", f"更正{old}封面", f"{reason}请把封面标题“{old}”改为“{new}”，其他内容不动。", ppt_text(1, old, new)))


def doc(source, slug, title, instruction, edit):
    return dict(category="docx", source=source, slug=slug, title=title, instruction=instruction, edits=[edit])


def new_doc(number: int) -> Path:
    return PACK / "fixtures/docx" / f"docx_{number:02d}.docx"


DOC_HEADERS = [
    (41, 2, "Net sales", "Net sales (GBP)", "财务审阅要求在净销售列表头标明英镑单位。"),
    (42, 1, "Current status", "Approval status", "采购周报需要把该列表头写得更明确。"),
    (43, 2, "Completion rate", "Completion rate (%)", "项目组要求在完成率列表头标明百分比单位。"),
    (44, 2, "First step", "Initial response", "巡检流程表的第三列表头应采用更清楚的“Initial response”。"),
    (45, 2, "Review status", "Incident review status", "服务质量组要求表头明确这是事件复核状态。"),
]
for number, col, old, new, reason in DOC_HEADERS:
    SPECS.append(doc(new_doc(number), f"doc_{number:03d}_header", f"更正报告表头 {old}", f"{reason}请只更改表格中的“{old}”表头为“{new}”，保留正文及数据行。", dict(kind="table", table=0, row=0, col=col, old=old, new=new)))

DOC_TITLES = [
    (46, "Energy Use Planning Note", "Annual Energy Use Planning Note", "项目办公室要求标题说明这份材料用于年度规划。"),
    (47, "Quarterly Finance Review", "Quarterly Finance Review Draft", "财务团队要求标题标明审阅稿用途。"),
]
for number, old, new, reason in DOC_TITLES:
    SPECS.append(doc(new_doc(number), f"doc_{number:03d}_title", f"更正报告标题 {old}", f"{reason}请把文档标题“{old}”改为“{new}”，保留原有标题样式和其余正文。", dict(kind="paragraph", index=0, old=old, new=new)))

DOC_ACTIONS = [
    (48, "Owner: Data editor. Next step: verify publication dates before the appendix is finalized.", "Owner: Data editor. Next step: verify source coverage before the appendix is finalized."),
    (49, "Owner: Contracts manager. Next step: attach the approved schedule to the execution copy.", "Owner: Contracts manager. Next step: attach the signed schedule to the execution copy."),
    (50, "Owner: Policy editor. Next step: circulate the draft to service leads for comments.", "Owner: Policy editor. Next step: circulate the revised definitions to service leads for comments."),
]
for number, old, new in DOC_ACTIONS:
    SPECS.append(doc(new_doc(number), f"doc_{number:03d}_action", "更正报告行动项", f"负责人确认了新的下一步行动。请将 Action 段落改为“{new}”，保留标题、表格和其他正文。", dict(kind="paragraph", index=7, old=old, new=new)))


# A balanced bilingual task set: English instructions accompany English Office
# materials, while the remaining 25 cases retain their Chinese instructions.
# Each case has one canonical instruction language to avoid translation drift.
ENGLISH_TASKS = {
    1: ("Convert an order date to a real date", "The date for order SO-101 is stored as text. Convert that cell to a real Excel date, 2025-01-03, displayed as yyyy-mm-dd. Leave other orders unchanged."),
    2: ("Restore a missing revenue formula", "The Revenue formula is missing for order SO-103. Calculate it from that row's Units × Price so the result updates if the price changes."),
    3: ("Correct a revenue formula", "The Revenue formula for order SO-104 uses the previous row's price. Correct it to use that row's Units × Price. Keep the other orders unchanged."),
    4: ("Update an exchange-rate assumption", "Finance has approved a CNY/USD rate of 7.00 for this version. Update only the assumption value and keep the Summary formulas linked to it."),
    5: ("Correct an order city", "The city recorded for order SO-104 is wrong; the correct city is Chengdu. Change only that order's city and preserve the other fields and hidden settings."),
    6: ("Correct a dashboard title", "The approved name of this sales dashboard is FY2025 Sales Dashboard. Correct the top title and keep its merged cell and formatting."),
    7: ("Update one approved unit price", "The approved unit price for order SO-101 is 105. Update only its Price, keeping the revenue formula and currency format."),
    8: ("Repair the sales total formula", "The sales total on Summary should sum the Revenue column on Data, not another column. Repair that total formula without changing order details."),
    9: ("Correct an order quantity", "The actual Units for order SO-103 is 44. Change only that quantity; retain the frozen panes and hidden sheet, rows, and columns."),
    10: ("Update an order risk status", "The latest follow-up shows order SO-104 is now At Risk. Update only this order's status, leaving other occurrences of that status unchanged."),
    21: ("Correct the review quarter on the cover", "The quarter on the cover is wrong. Change the cover title from Q1 Business Review to Q2 Business Review without changing other objects."),
    22: ("Polish one business-review sentence", "On slide 2, replace 'Revenue increased' with 'Revenue grew' in the business-review sentence. Keep the rest of the sentence and its layout."),
    23: ("Update the margin card color", "The design specification calls for the Margin card on slide 2 to use pale green #DFF3E4. Change only that card's fill color."),
    24: ("Update one APAC table value", "The regional lead confirms APAC's Q2 value is 128 in the editable table on slide 4. Change only that table cell and keep the table editable."),
    25: ("Clarify a hiring action", "On slide 5, change the second action item to '2  Accelerate support hiring'. Preserve its position and the other action items."),
    41: ("Clarify the net-sales column unit", "Finance needs the net-sales column header to state the currency. Change only 'Net sales' to 'Net sales (GBP)' in the table; preserve the body and data rows."),
    42: ("Clarify the approval-status header", "For the procurement weekly review, change only the table header 'Current status' to 'Approval status'. Preserve the memo and data rows."),
    43: ("Add the completion-rate unit", "The evaluation team wants the table header to show the unit. Change only 'Completion rate' to 'Completion rate (%)', leaving the figures and text unchanged."),
    44: ("Clarify the initial-response header", "In the inspection procedure table, change only the third column header from 'First step' to 'Initial response'. Keep the response rows intact."),
    45: ("Clarify the incident-review header", "The service-quality team needs the table header to identify the review process. Change only 'Review status' to 'Incident review status'."),
    46: ("Specify the planning horizon in the title", "The project office needs the title to say this note is for annual planning. Change 'Energy Use Planning Note' to 'Annual Energy Use Planning Note', preserving the title style and body."),
    47: ("Mark the finance review as a draft", "Finance needs the document title to identify this as a review draft. Change 'Quarterly Finance Review' to 'Quarterly Finance Review Draft', keeping the title style and rest of the document."),
    48: ("Update a data-review action", "The data editor's next step is now to verify source coverage, not publication dates. In the Action paragraph, replace 'verify publication dates' with 'verify source coverage'. Leave the data and other text unchanged."),
    49: ("Update a contract handoff action", "The contracts manager must attach the signed schedule to the execution copy. In the Action paragraph, change 'approved schedule' to 'signed schedule' without changing the payment terms."),
    50: ("Update the policy circulation action", "In the Action paragraph, replace 'circulate the draft' with 'circulate the revised definitions'. Leave the approved definitions and other text unchanged."),
}
assert len(ENGLISH_TASKS) == 25
for task_number, spec in enumerate(SPECS, 1):
    spec["language"] = "en" if task_number in ENGLISH_TASKS else "zh"
    if task_number in ENGLISH_TASKS:
        spec["title"], spec["instruction"] = ENGLISH_TASKS[task_number]

# English descriptions for the public catalogue only. Chinese task titles and
# instructions remain unchanged in the canonical task files and JSON index.
ENGLISH_CATALOG_TITLES = {
    11: "Repair a summary formula on a Chinese-language worksheet",
    12: "Normalize a service-request date",
    13: "Update the standard procurement tax rate",
    14: "Restore four monthly net-sales formulas",
    15: "Enter an approved product price",
    16: "Correct one quote-comparability entry",
    17: "Correct two completion-rate references",
    18: "Correct the electricity-consumption unit in a chart",
    19: "Correct the current-assets unit",
    20: "Update a residential electricity-price assumption",
    26: "Correct the quarterly service brief cover",
    27: "Correct the service-ticket training cover",
    28: "Correct the community-facilities funding proposal cover",
    29: "Correct the California monthly sales review cover",
    30: "Clarify the peer-country comparison text",
    31: "Clarify the on-time service review text",
    32: "Correct the monthly energy report cover",
    33: "Correct the refund review cover",
    34: "Clarify the organization-comparison text",
    35: "Clarify the contract-expiry review text",
    36: "Correct the filing-period check cover",
    37: "Clarify the training-materials text",
    38: "Correct the implementation-plan cover",
    39: "Correct the frontline service-ticket training cover",
    40: "Correct the procurement committee renewal-meeting cover",
}
assert len(ENGLISH_CATALOG_TITLES) == 25


def validate_source(spec):
    source = spec["source"]
    assert source.is_file(), source
    if spec["category"] == "xlsx":
        wb = openpyxl.load_workbook(source, read_only=False, data_only=False)
        for edit in spec["edits"]:
            assert edit["sheet"] in wb.sheetnames, (source, edit)
            before = wb[edit["sheet"]][edit["address"]].value
            assert before != edit["value"], (source, edit)
        wb.close()
    elif spec["category"] == "pptx":
        deck = Presentation(source)
        for edit in spec["edits"]:
            slide = deck.slides[edit["slide"] - 1]
            if edit["kind"] == "text":
                assert sum((shape.text == edit["old"] if edit.get("exact") else edit["old"] in shape.text) for shape in slide.shapes if shape.has_text_frame) == 1, (source, edit)
            else:
                assert sum(shape.name == edit["shape"] for shape in slide.shapes) == 1, (source, edit)
    else:
        docx = Document(source)
        for edit in spec["edits"]:
            if edit["kind"] == "paragraph":
                assert edit["old"] in docx.paragraphs[edit["index"]].text, (source, edit)
            else:
                assert docx.tables[edit["table"]].cell(edit["row"], edit["col"]).text == edit["old"], (source, edit)


def main():
    assert len(SPECS) == 50, len(SPECS)
    assert [sum(s["category"] == x for s in SPECS) for x in ("xlsx", "pptx", "docx")] == [20, 20, 10]
    task_root = PACK / "tasks"
    task_root.mkdir(parents=True, exist_ok=True)
    index = []
    for number, spec in enumerate(SPECS, 1):
        validate_source(spec)
        task_id = f"E2-{number:03d}_{spec['slug']}"
        task_dir = task_root / task_id
        input_dir = task_dir / "input"
        input_dir.mkdir(parents=True, exist_ok=True)
        ext = spec["category"]
        shutil.copyfile(spec["source"], input_dir / f"input.{ext}")
        record = {key: value for key, value in spec.items() if key != "source"}
        source_task = spec["source"].parent.name if spec["source"].parent.parent.name == "legacy_easy" else spec["source"].parts[-3]
        record.update(id=task_id, difficulty="easy", input_file=f"input.{ext}", output_file=f"edited.{ext}", source_task=source_task, source_file=spec["source"].name, input_sha256=hashlib.sha256(spec["source"].read_bytes()).hexdigest())
        (task_dir / "task.json").write_text(json.dumps(record, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        deliverable_line = f"Please deliver the edited {ext.upper()} file." if spec["language"] == "en" else f"请交付修改后的 {ext.upper()} 文件。"
        (task_dir / "instruction.md").write_text(f"# {spec['title']}\n\n{spec['instruction']}\n\n{deliverable_line}\n", encoding="utf-8")
        index.append({"id": task_id, "title": spec["title"], "category": ext, "difficulty": "easy", "language": spec["language"], "source_task": record["source_task"]})
    (task_root / "index.json").write_text(json.dumps(index, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    rows = ["# Easy task catalogue", "", "| ID | Format | Language | Task |", "| --- | --- | --- | --- |"]
    rows += [f"| [{item['id']}]({item['id']}/instruction.md) | {item['category'].upper()} | {item['language']} | {ENGLISH_CATALOG_TITLES.get(number, item['title'])} |" for number, item in enumerate(index, 1)]
    (task_root / "index.md").write_text("\n".join(rows) + "\n", encoding="utf-8")
    print(f"Built {len(index)} tasks in {task_root}")


if __name__ == "__main__":
    main()
