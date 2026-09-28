"""Create the three six-page approval/reference documents paired with PPT tasks."""

from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


ROOT = Path(__file__).resolve().parents[1]
FLIGHTS = json.loads((ROOT.parent / "retail_ops/source/nycflights13_2013_sample.json").read_text())


PACKS = {
    51: {
        "file": "training_manual.docx", "title": "一线服务工单培训手册",
        "subtitle": "经培训负责人批准的 2026 年秋季教学流程",
        "pages": [
            ("一、课程目标", "学员应能把受理、证据复核、排期、现场处理、回访、结案和质量抽查串成可追踪的服务链。课程不覆盖紧急安全事件的值班预案。每一步都要留下责任人和时间。", "培训讲者不能只让学员背页面顺序，还要解释为什么回访必须发生在结案之前：现场处理完成只是责任组报告结果，居民确认及异议处理尚未结束。"),
            ("二、受理与证据", "受理人员核对地点、类别、照片和联系渠道。重复工单可以关联，但不能删除原始来件和对应回访意愿。证据不足时先联系请求人，不能在系统里猜测处理地点。", "受理到证据复核的交接点是工单号。证据复核完成后，协调员把位置、问题描述和已有现场照片一起交给排班人员。"),
            ("三、现场排期与执行", "排班人员确认现场小组可用时间，通知请求人并记录变更原因。现场小组上传处置照片、材料用量和待办事项；尚需其他组配合时不能提前标记为已结。", "现场处理后先进入 Follow-up（回访），再进入 Resolution（结案）。这一顺序在课程议程、流程页和讲者备注中都应一致。"),
            ("四、回访、结案与抽查", "服务台联系请求人核对是否解决，并记录联系尝试。仍有异议时返回责任组继续处理；确认解决后再由受理协调员填写结案代码和通知。主管抽查证据、时限与回访记录。", "培训案例中的回访与结案有各自的输出：回访是请求人反馈，结案是正式代码和通知。两张教学页不得因为标题相近而合并。"),
            ("五、课程执行与版本", "培训负责人核对投影文件的议程和两张流程页。若调换顺序，讲者备注必须跟随各自的内容页，不应留在旧页位。右下角页码按实际位置连续显示。", "上一版投影片曾把结案放在回访之前，本手册的批准版是新的教学依据。所有与流程无关的案例页、材料页和备注继续保留。"),
        ],
        "table": [("步骤", "责任人", "输出"), ("Follow-up", "服务台", "居民确认或异议"), ("Resolution", "受理协调员", "结案代码与通知"), ("Quality check", "主管", "抽查记录")],
    },
    52: {
        "file": "renewal_memo.docx", "title": "采购委员会续约决定备忘录",
        "subtitle": "2026-09-18 签认版本；仅作为本轮 PPT 现行状态的依据",
        "pages": [
            ("一、决定范围", "采购委员会仅复核当前需要处理的合同续期。编号是唯一业务键，供应商展示名称和类别可能与旧议程重复，不能按相似名称批量替换。", "会议投影片的合同表是管理层的现行视图，不是法律签署件。秘书处在出会前核对批准状态和到期日，避免把等待审批的草案误当成最终决定。"),
            ("二、已批准续约", "C-0042 的服务连续性评估与预算覆盖期已完成。委员会同意续约，到期日改为 2027-06-30，状态记为“已续约”。业务负责人仍须按签署流程保存合同文本。", "旧表所列“待批 / 2026-12-31”是上周准备会快照。本周投影片要使用已签认的现行决定，但历史比较页仍保留旧快照。"),
            ("三、不续约事项", "C-0108 不续约，原到期日 2026-12-31 不变。业务组负责安排交接，财务不再为下一合同期预留该服务的续签金额。", "对“不续约”不能误写成“已到期”：在本备忘录签认时合同仍在原期限内，服务需按原约定执行至到期。"),
            ("四、其他合同边界", "C-0211 仍为执行中，到期日 2027-04-30；本次会议没有就其作新的续期决定。委员会秘书处不得把所有表格行统一替换成已续约。", "投影片的备注和项目背景页仍可帮助审议，但状态表的目标单元格必须是原生可编辑表格，而不是叠加图片或文本框。"),
            ("五、归档与核对", "会议秘书处将签认备忘录与更正后的投影片一起归档。核对点为合同键、状态、日期、备注和历史比较页；出现新审批时应出新版本。", "本备忘录的机构、供应商和合同记录都是 benchmark 原创合成资料，没有复用 GSA 真实合同。"),
        ],
        "table": [("合同键", "批准状态", "到期日"), ("C-0042", "已续约", "2027-06-30"), ("C-0108", "不续约", "2026-12-31"), ("C-0211", "执行中", "2027-04-30")],
    },
    53: {
        "file": "flight_quality_note.docx", "title": "航空服务质量口径说明",
        "subtitle": "2013 年纽约出港航班固定摘录；团队例会批准口径",
        "pages": [
            ("一、统计对象", "本说明使用 nycflights13 的历史航班记录建立例会样本，不代表承运人的内部系统。航班以日期、承运人和航班号定位；取消航班单独列示。", "本期投影片展示 12 条边界样本，其中 4 条到达晚点至少 15 分钟，4 条仅晚 14 分钟，4 条取消。样本用于培训分类规则，不能推论整体运营表现。"),
            ("二、晚点定义", "晚点指实际到达比计划到达晚 15 分钟及以上。到达晚点 14 分钟仍记准点。取消航班没有实际到达结果，不计入晚点数。", "不能用计划起飞与实际起飞的差值替代到达晚点分钟数。不同指标虽然都以分钟计，但衡量的服务阶段不同，混用会改变边界样本分类。"),
            ("三、样本复核结果", "12 条样本的分类结果：晚点 4、准点 4、取消 4。例会图表的第三个数据点应为晚点 4，而不是旧草稿的 8。", "修改图表时要更新其原生数据系列，不应在旧柱形上叠一个文字标签。页面正文也应采用“≥15 分钟”的定义。"),
            ("四、备注与披露", "讲者备注说明样本不是总体准点率，且取消与晚点互斥。改数值不能删除此备注；其他航空公司的背景页也不在本轮更正范围。", "图表与文字相互印证：正文写晚点 4，图表目标柱也是 4，抽样说明页仍写总样本 12。"),
            ("五、来源与归档", "来源为 nycflights13 CC0 R 包的 2013 年纽约出港航班，原始统计取自 U.S. BTS。例会组织、审批角色和讲者备注是 benchmark 原创。", "统计表、投影片和本说明稿应按同一版本归档。若以后改变 15 分钟阈值，须重新计算样本，而不是只修改文字定义。"),
        ],
        "table": [("类别", "分钟 / 状态", "条数"), ("准点", "14 分钟", "4"), ("晚点", "≥15 分钟", "4"), ("取消", "无实际到达", "4")],
    },
}


def build(number, spec):
    document = Document()
    section = document.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.top_margin = section.bottom_margin = Cm(2.15)
    section.left_margin = section.right_margin = Cm(2.35)
    styles = document.styles
    for name, size in (("Normal", 10.5), ("Title", 20), ("Heading 1", 14)):
        style = styles[name]
        style.font.name = "Arial Unicode MS"
        r_fonts = style._element.get_or_add_rPr().rFonts
        for attribute in ("ascii", "hAnsi", "eastAsia"):
            r_fonts.set(qn(f"w:{attribute}"), "Arial Unicode MS")
        style.font.size = Pt(size)
        style.paragraph_format.space_after = Pt(9)
    styles["Normal"].paragraph_format.line_spacing = 1.32
    title_pr = styles["Title"]._element.get_or_add_pPr()
    for border in title_pr.findall(qn("w:pBdr")):
        title_pr.remove(border)
    document.add_paragraph(spec["title"], style="Title")
    document.add_paragraph(spec["subtitle"])
    document.add_heading("执行摘要", 1)
    document.add_paragraph("本文件是本轮投影片修订的批准依据。请先区分已经确认的业务事实与投影片中的旧草稿，再在原生内容中完成精确更新。源文件本身只供核对，不需要改写。")
    document.add_paragraph("复核要覆盖目标页、关联图表或表格、讲者备注及未涉页面。单靠更改截图或覆盖标签无法让后续编辑人员继续维护数据。")
    for title, first, second in spec["pages"]:
        document.add_page_break()
        document.add_heading(title, 1)
        document.add_paragraph(first)
        document.add_paragraph(second)
        document.add_paragraph("执行人员在修订前保存原文件，在修订后核对业务键、口径和版式。历史页面与当前状态可能同时存在，应按页面用途判断是否修改。")
        if title in ("三、样本复核结果", "二、已批准续约", "三、现场排期与执行"):
            rows = spec["table"]
            if number == 53:
                ontime = [row for row in FLIGHTS if not row["cancelled"] and row["arrival_delay_min"] == 14][:4]
                late = [row for row in FLIGHTS if not row["cancelled"] and row["arrival_delay_min"] == 15][:4]
                cancelled = [row for row in FLIGHTS if row["cancelled"]][:4]
                assert len(ontime) == len(late) == len(cancelled) == 4
                rows = [("来源行", "航班键", "到达晚点 / 类别")]
                for item in ontime + late + cancelled:
                    key = f"2013-{item['month']:02d}-{item['day']:02d} {item['carrier']} {item['flight']}"
                    status = "取消" if item["cancelled"] else "晚点" if item["arrival_delay_min"] >= 15 else "准点"
                    delay = "—" if item["cancelled"] else f"{item['arrival_delay_min']} 分钟"
                    rows.append((str(item["source_row"]), key, f"{delay} / {status}"))
            table = document.add_table(rows=0, cols=3)
            table.style = "Light Shading Accent 1"
            for row in rows:
                cells = table.add_row().cells
                for col, text in enumerate(row):
                    cells[col].text = text
                    if number == 53:
                        for run in cells[col].paragraphs[0].runs:
                            run.font.size = Pt(8)
    output = ROOT / "tasks" / f"OBM-{number:03d}" / "input" / spec["file"]
    output.parent.mkdir(parents=True, exist_ok=True)
    document.save(output)
    print(output)


if __name__ == "__main__":
    for number, spec in PACKS.items():
        build(number, spec)
