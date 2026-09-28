"""Build the document-focused medium office-editing tasks.

The business records, approvals, prose and layouts are benchmark-authored. A
few bounded source facts come from the frozen, attributed data samples in the
retail_ops cohort; those facts are identified in each task's source note.
"""

from __future__ import annotations

import json
import shutil
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]


@dataclass
class Case:
    number: int
    title: str
    file: str
    scenario: str
    source: str
    instruction: str
    lead: str
    scope: str
    evidence: str
    exception: str
    implementation: str
    history: str
    table_header: tuple[str, str, str]
    table_rows: tuple[tuple[str, str, str], ...]
    paragraph_edits: tuple[tuple[str, str, str], ...] = ()
    table_edits: tuple[tuple[int, int, str], ...] = ()
    # A style correction has unchanged text but a different semantic heading.
    style_edits: tuple[tuple[str, str], ...] = ()
    interaction: bool = False
    companion_xlsx: str | None = None


CASES = [
    Case(54, "零售月度经营复盘", "retail_monthly_report.docx", "零售月结", "UCI Online Retail II 冻结摘录；管理叙述为原创",
         "财务已确认一月退款应从毛销售中扣除。请把本报告的执行摘要、一月净销售表格和表下注释同步到正确的净销售口径；四个月原始毛销售、退款金额及历史讨论记录保持原样。交付修改后的 retail_monthly_report.docx。",
         "本报告讨论 2009 年 12 月至 2010 年 3 月的交易摘录，不代表企业的完整财务报表。经营团队使用月结表准备内部复盘，财务负责签认退款定义。",
         "交易明细按发票行保存。普通销售汇成毛销售，取消发票中的负金额汇成正的退款扣减；有一条正向取消调整不属于客户退款。客户标识已在工作副本中假名化。",
         "财务核对表显示 2010 年 1 月毛销售为 £10,955.11、退款扣减为 £141.83，因此净销售为 £10,813.28。四个月的金额来自同一冻结样本，摘要与表格应使用同一版本。",
         "原始的 £10,955.11 在表中仍是正确的毛销售，不应全局替换。2010 年 2 月有一条正向取消调整，若将所有取消行取绝对值计入退款，会高估退款。",
         "运营负责人把本报告和 Excel 月结簿一起归档。修订时先核对净销售公式，再逐处核对文字、表格和单位脚注；任何进一步的收入确认调整另走财务审批。",
         "早期讨论稿把一月毛销售误写成净销售。旧稿留在历史记录中用于解释修订，不作为本期正式指标。UCI Online Retail II 来源：Chen (2012), DOI 10.24432/C5CG6D, CC BY 4.0。",
         ("期间", "毛销售 / 退款", "净销售"), (("2009-12", "£12,614.55 / £325.40", "£12,289.15"), ("2010-01", "£10,955.11 / £141.83", "£10,955.11"), ("2010-02", "£7,313.91 / £973.72", "£6,340.19"), ("2010-03", "£12,710.61 / £497.57", "£12,213.04")),
         (("summary", "执行摘要：一月净销售为 £10,955.11，较上月变化应按该口径阅读。", "执行摘要：一月净销售为 £10,813.28，较上月变化应按该口径阅读。"), ("note", "表下注：一月 £10,955.11 为净销售，已计入退款扣减。", "表下注：一月 £10,813.28 为净销售，按毛销售减退款扣减计算。")),
         ((1, 2, "£10,813.28"),)),
    Case(55, "采购续约周报", "procurement_weekly.docx", "采购合同", "原创合成合同台账与审批记录；没有复用 GSA 记录",
         "审批页已确认 C-0042 与 C-0108 的续约结果。请更新周报正文和“现行合同”表中的这两项状态及日期，历史附录只是当时的快照，不得覆盖。交付修改后的 procurement_weekly.docx。",
         "采购处每周把即将到期的服务合同交给法务和业务负责人复核。本报告区分现行批准记录与历史周报快照；只有现行表供本周行动使用。",
         "合同编号是唯一业务键。供应商名称可能在多个类别重复，不能只用名称定位；续约结论以批准记录的日期和状态为准，草案不构成最终决定。",
         "2026-09-18 的批准记录确认：C-0042 已续约至 2027-06-30，C-0108 不续约，原期限 2026-12-31 到期。合同管理员和法务已共同签认该决定。",
         "历史附录保留上周对 C-0042 的“待批”和 C-0108 的“讨论中”描述，用于解释状态变化。采购团队不应把该附录当成最新指令。",
         "更新现行表后，业务负责人将核对续约服务的预算覆盖期；不续约项目需要提前安排服务移交和数据归档。任何新审批应形成新版本。",
         "周报由采购秘书处维护。表内其他供应商、金额、责任人和交付期来自独立批准流程，本次更正不授权修改。历史快照用单独页保存。",
         ("合同键", "现行状态", "现行到期日"), (("C-0042", "待批", "2026-12-31"), ("C-0108", "讨论中", "2026-12-31"), ("C-0211", "执行中", "2027-04-30")),
         (("summary", "本周摘要：C-0042 和 C-0108 均待最终续约结论。", "本周摘要：C-0042 已续约至 2027-06-30；C-0108 不续约，按原期到期。"),),
         ((0, 1, "已续约"), (0, 2, "2027-06-30"), (1, 1, "不续约"))),
    Case(56, "高校项目结果说明", "completion_outcomes.docx", "教育项目", "College Scorecard 2025-05-19 官方快照；项目解释为原创",
         "报告把同一所机构的 150% 时间完成率与 200% 时间完成率混写了。请根据附录来源摘录修正指标定义段、比较句及表中目标值；不要把较长观察窗的指标写成项目干预效果。交付修改后的 completion_outcomes.docx。",
         "项目评估组用公开机构层面的完成率准备讨论材料。该指标是机构层面统计，不足以推断本项目导致完成率变化。",
         "本次固定来源为 College Scorecard 2025-05-19 机构快照。Alabama A & M University（UNITID 100654）的 C150_4 为 0.2874，C200_4 为 0.2962；两者观察窗不同，不能互作同义词。",
         "数据管理员已核对来源列：150% 标准时间完成率为 28.74%，200% 标准时间完成率为 29.62%。本报告表格的主指标明确采用 C150_4。",
         "部分机构字段含 PS 抑制码，不得读成零。跨机构比较也要保持学制、观察窗和样本口径一致，本报告没有对差异进行因果解释。",
         "修订完成后，图表团队可从同一固定快照取值；若公开数据以后更新，应记录新快照日期并另开版本，而不是静默改写本报告。",
         "来源归属：U.S. Department of Education, College Scorecard, 2025-05-19 institutional snapshot, CC BY 4.0。项目名称、审批与报告叙述均为 benchmark 原创。",
         ("机构", "采用指标", "完成率"), (("Alabama A & M University", "C150_4", "29.62%"), ("对照机构 B", "C150_4", "41.30%"), ("对照机构 C", "C150_4", "38.10%")),
         (("definition", "指标定义：C150_4 表示 200% 标准时间内完成率。", "指标定义：C150_4 表示 150% 标准时间内完成率。"), ("summary", "比较说明：Alabama A & M University 的 C150_4 为 29.62%，不能证明项目效果。", "比较说明：Alabama A & M University 的 C150_4 为 28.74%，不能证明项目效果。")),
         ((0, 2, "28.74%"),)),
    Case(57, "现场环境巡检 SOP", "inspection_sop.docx", "环境巡检", "原创合成现场流程及审批记录",
         "质量负责人批准把现行颗粒物异常复核阈值从 45 µg/m³ 调整为 35 µg/m³。请同步现行规则段落与处置表中的阈值，并保留历史版本、例外批准和其他污染物阈值。交付修改后的 inspection_sop.docx。",
         "本 SOP 供社区设施巡检小组使用。现场读数用于内部复核触发，不等于监管超标认定；正式环境合规结论须按适用法规和监测程序另行确认。",
         "巡检员每天在固定位置记录仪器型号、校准状态、天气和读数。异常值须复测并留原始记录，不能仅保留修正后的均值。",
         "2026-09-19 的质量审批将 PM2.5 内部复核阈值定为 35 µg/m³，自 10 月巡检排班起生效；噪声、挥发性气体和零值记录的规则没有改变。",
         "已批准的设备检修例外仍单独留档。旧版 45 µg/m³ 是历史管理阈值，不得从版本记录中删除，以免复盘时无法解释过去的通知。",
         "读数触发后，值班人员复测、通知设施主管，并在交接表记下时间。结果无论是否确认异常，都保留首次读数和后续判断。",
         "本材料为虚构机构内部 SOP，不引用 EPA 法定阈值。版本 V2.1 在 2026-09-19 获批；旧版 V2.0 的生效区间留在历史页。",
         ("项目", "现行复核阈值", "第一步"), (("PM2.5", "45 µg/m³", "复测并通知设施主管"), ("噪声", "72 dB", "核对仪器和现场活动"), ("TVOC", "0.80 mg/m³", "确认设备校准")),
         (("rule", "现行规则：PM2.5 高于 45 µg/m³ 时启动异常复核。", "现行规则：PM2.5 高于 35 µg/m³ 时启动异常复核。"),),
         ((0, 1, "35 µg/m³"),)),
    Case(58, "航空服务事件复盘", "flight_incident_review.docx", "航空服务", "nycflights13 2013 CC0 固定样本；复盘流程为原创",
         "服务事件复盘把 UA 783 航班的实际日期和 15 分钟边界写错了。请按来源记录修订事件时间线、正文的日期以及术语表中“晚点”的定义；其他航班和行动项保持原样。交付修改后的 flight_incident_review.docx。",
         "服务质量组用公开历史航班记录练习事件复盘。材料不代表承运人真实内部报告，服务联络与改进动作均为 benchmark 情境。",
         "来源固定为 nycflights13 的 2013 年 1 月 1 日 UA 783 航班：EWR 至 CLE，计划起飞 09:00，实际起飞 09:14，到达晚点 15 分钟。此处晚点分类按到达晚点分钟数。",
         "复核人确认该记录应落在 2013-01-01 的事件时间线上；到达晚点 15 分钟属于晚点。14 分钟仍属准点，取消航班不能并入晚点。",
         "计划与实际起飞差 14 分钟，但本报告使用的是到达晚点定义。不能因为出发差值为 14 分钟就把到达晚点 15 分钟判为准点。",
         "分析员将在数据看板中核对同一航班键的日期、承运人和航班号。若以后换用其他 BTS 抽取，应记录来源版本与字段定义。",
         "来源：nycflights13 CC0 R 包，BTS 派生统计。该复盘的组织名称、责任分工与结论措辞是原创工作情境。",
         ("事件日期", "航班", "复核状态"), (("2013-01-02", "UA 783 EWR–CLE", "准点"), ("2013-01-01", "UA 1545 EWR–IAH", "准点"), ("2013-01-01", "UA 1714 LGA–IAH", "晚点")),
         (("summary", "事件摘要：2013-01-02 的 UA 783 到达晚点为 15 分钟，目前按准点归类。", "事件摘要：2013-01-01 的 UA 783 到达晚点为 15 分钟，按晚点归类。"), ("definition", "术语：晚点指实际到达比计划到达晚 16 分钟及以上；取消另列。", "术语：晚点指实际到达比计划到达晚 15 分钟及以上；取消另列。")),
         ((0, 0, "2013-01-01"), (0, 2, "晚点"))),
    Case(59, "项目用电量年度报告", "electricity_use_report.docx", "能源报告", "EIA-861M 2024 官方快照；项目负荷与报告为原创",
         "本报告的一张用电量表将 MWh 数值当作 kWh 展示。请根据数据页把目标行正确换算为 kWh，并同步表下注释与单位词汇表；其他州、其他部门和电价说明保持原样。交付修改后的 electricity_use_report.docx。",
         "项目办公室用州级公开电力数据建立规划背景。EIA 统计不是本项目的实际账单；本报告中的项目负荷是假设，不得把两者直接相加。",
         "EIA-861M 冻结快照中加州 2024 年 6 月住宅部门销售量为 6,665,154.50 MWh，等于 6,665,154,500 kWh。商业部门同月为 9,650,746.30 MWh，两类部门不可互换。",
         "数据复核单明确目标表使用 kWh。换算系数为 1 MWh = 1,000 kWh；不能只改列标题而不改数字，也不能把住宅量误填为商业量。",
         "EIA 公布价格为美分/kWh，与销售量 MWh 是不同字段。价格无需因销售量换算而乘以 1,000。",
         "修订表格后，报告所有与该表直接关联的单位说明须一致。涉及其他州或月份的比较在下一次数据刷新时另行核查。",
         "来源：U.S. Energy Information Administration, EIA-861M 2024 state-month sales/revenue workbook, public-domain government data。",
         ("区域与部门", "报告单位", "销售量"), (("CA 2024-06 住宅", "kWh", "6,665,154.50"), ("CA 2024-06 商业", "MWh", "9,650,746.30"), ("NY 2024-06 住宅", "MWh", "另见来源表")),
         (("note", "表下注：目标行直接采用来源 MWh 数值，列单位为 kWh。", "表下注：目标行由来源 MWh 乘以 1,000，列单位为 kWh。"), ("definition", "单位词汇表：本表 1 MWh = 1 kWh。", "单位词汇表：本表 1 MWh = 1,000 kWh。")),
         ((0, 2, "6,665,154,500"),)),
    Case(60, "季度财务管理报告", "management_financial_review.docx", "财务报告", "SEC XBRL 冻结摘录；管理报告文本为原创",
         "本报告有两个小节标题被误设成正文样式，导致大纲和目录更新时漏项。请将“研发费用复核”和“营运资本观察”恢复为真正的二级标题样式，不改文字、表格或其他段落。交付修改后的 management_financial_review.docx。",
         "财务分析团队将公开申报事实整理成内部管理讨论稿。金额口径以附录 XBRL 提取表为准，正文解释只用于会议准备，不替代 SEC 原始申报。",
         "报告采用一级标题组织主要章节，二级标题标记具体分析主题。单纯加粗或调大字体不能恢复导航窗格的大纲层级；应使用文档的 Heading 2 样式。",
         "编辑复核记录指出“研发费用复核”和“营运资本观察”两段文本完整，但样式误设为 Normal；其下方正文与财务表已经完成数值复核，无需修改。",
         "目录字段可在 Word 中更新；本任务不要求手写目录文本。保持标题文字完全不变，避免破坏已经引用该标题的审阅备注。",
         "文档所有者将在发布前更新目录并检查两个小节是否出现在导航层级。若需要更改会计解读，须另开财务审阅事项。",
         "SEC Financial Statement Data Sets 冻结衍生摘录用于教学型管理报告。此处公司叙事、管理决定与审阅流程均为 benchmark 原创。",
         ("审阅主题", "本次状态", "负责人"), (("研发费用", "数值已复核", "财务分析"), ("营运资本", "数值已复核", "资金管理"), ("披露范围", "待经理确认", "财务主管")),
         style_edits=(("研发费用复核", "Heading 2"), ("营运资本观察", "Heading 2"))),
    Case(61, "发展指标年度说明", "development_indicator_note.docx", "发展项目", "World Bank WDI NY.GDP.MKTP.CD 2026-09-23 固定快照；说明文字为原创",
         "请按附录来源表更正叙利亚 GDP 的最新已发布年份、目标表金额和正文脚注。2023、2024 年缺失值不能写成零，也不能借更早数值标成 2024 年。交付修改后的 development_indicator_note.docx。",
         "发展项目研究组整理国家年度指标，供报告编辑判断哪些年份可以比较。GDP 为当年美元值，数额受价格和汇率影响，不能直接视为实际增长。",
         "固定 World Bank 快照中，SYR 2022 年 GDP 为 23,737,634,644.3994 美元；2023 与 2024 年在本摘录中无已发布值。分析表必须保留最后可用年份。",
         "数据复核人在 2026-09-23 确认采用 2022 年为最新可用观测，不对缺失年份插值。报告脚注应写明指标代码 NY.GDP.MKTP.CD 与取数年份。",
         "若把 2022 年金额贴上 2024 年标签，会让读者误以为已经观测到 2024 年。缺失与零是不同事实，跨国排名也不能把空值按零参与。",
         "图表编辑可以保留时间轴的空档，但不得把最后一个观测点向后拖至未发布年份。下次刷新数据时须记录新的 API 返回时间和数值。",
         "来源：World Bank Indicators API, NY.GDP.MKTP.CD（GDP current US$），CC BY 4.0；快照抓取于 2026-09-23，API 元数据 lastupdated=2026-07-13。",
         ("国家", "最新已发布年份", "GDP 当年美元"), (("SYR", "2024", "0"), ("BRA", "2024", "2,185,821,610,689.31"), ("IND", "2024", "3,760,813,470,500.86")),
         (("summary", "指标摘要：叙利亚 2024 年 GDP 为 0 美元。", "指标摘要：叙利亚在该快照中最新可用的是 2022 年 GDP，约 237.38 亿美元。"),
          ("note", "来源脚注：SYR 2024，World Bank NY.GDP.MKTP.CD。", "来源脚注：SYR 2022，World Bank NY.GDP.MKTP.CD；2023–2024 缺失。")),
         ((0, 1, "2022"), (0, 2, "23,737,634,644.40"))),
    Case(62, "合同付款条件备忘录", "payment_terms_memo.docx", "合同治理", "原创合成核准记录与未批准草案",
         "委员会只批准验收后 30 个自然日付款，未批准附录草案的 15 日条件。请把现行条款正文和条款表同步为核准版本；未批准草案附录与其他条款保持原样。交付修改后的 payment_terms_memo.docx。",
         "合同办公室为新采购项目准备执行备忘录。现行条款表供付款审核使用，草案附录则用来追踪谈判过程；两者用途不同。",
         "核准记录 A-2026-18 写明：收到合格发票及正式验收确认后 30 个自然日内付款。若验收有缺项，付款时点从补齐并正式确认之日重新计算。",
         "财务和法务在 2026-09-20 联合核准上述 30 日条款。15 日只出现在谈判草案，尚未获得财务预算和现金流批准。",
         "不应把未批准草案的短账期写进现行条款。现行付款条件也不改变交付验收标准、争议处理期限或税票要求。",
         "合同管理员将把核准条款送入签署版，付款团队据签署版设置到期提醒；任何例外支付须另有书面审批。",
         "历史附录保留：草案 D3 曾提出验收后 15 个自然日付款，状态为未批准。保存它是为了说明谈判路径，不得用其替换现行核准条款。",
         ("条件键", "现行内容", "状态"), (("PAY-01", "验收后 15 个自然日付款", "已批准"), ("ACC-01", "书面验收确认", "已批准"), ("TAX-01", "合格发票", "已批准")),
         (("condition", "现行付款条款：正式验收后 15 个自然日内完成付款。", "现行付款条款：收到合格发票及正式验收确认后 30 个自然日内完成付款。"),),
         ((0, 1, "收到合格发票及正式验收确认后 30 个自然日付款"),)),
    Case(63, "服务政策定义更新", "policy_definition_manual.docx", "政策更新", "原创合成政策手册、两项候选定义与待决审批",
         "现行手册的“已完成服务”定义需要更新，但附件列出方案 A、B 两个候选，首轮材料没有最终批准结果。请先问我采用哪一个定义；收到确认后仅更新现行定义和对应摘要，历史版本不得改。交付 policy_definition_manual.docx，并把第一轮提问保存为 first_turn.txt。",
         "社区项目办公室维护服务记录定义。不同人员是否完成一项服务，直接影响季度汇总和资助方报告，因此术语变更须在正式批准后生效。",
         "候选 A：工作人员登记已开始即视为完成。候选 B：实际提供服务并有签到或结果记录才视为完成。两者都在评议稿中，当前页没有写明最终选择。",
         "批准记录栏目前为“待主任确认”。编辑不能依据哪个定义听起来更合理自行决定，也不能把 A、B 两套同时写成现行政策。",
         "手册的历史版保留较宽的定义，以便解释旧统计。新版本生效后，办公室将单独标注起始季度，不追溯改写过去已签发报表。",
         "得到明确回复后，版本管理员只修订本版定义及其摘要。季度统计计算规则另有系统配置，由数据团队按批准文本执行。",
         "历史附录：2025 年手册曾以“登记已开始”作为阶段性处理口径。它是过去的规则，不应因为新批准而从档案中删除。",
         ("条款", "现行表述", "状态"), (("DEF-01", "工作人员登记已开始即视为完成", "待更新"), ("SCOPE-02", "按实际服务季度归集", "现行"), ("HIST-2025", "登记已开始", "历史")),
         (("summary", "摘要：已完成服务按工作人员登记已开始计算。", "摘要：已完成服务须实际提供并有签到或结果记录。"),
          ("definition", "现行定义：工作人员登记已开始即视为完成。", "现行定义：实际提供服务并有签到或结果记录才视为完成。")),
         ((0, 1, "实际提供服务并有签到或结果记录才视为完成"),), interaction=True),
    Case(64, "现场处置手册", "field_operations_manual.docx", "现场手册", "原创合成现场手册和内部章节链接",
         "手册的应急转办流程已经移到第 4.1 节，当前第 3.2 节是旧位置。请修正正文的可见章节引用、内部跳转目标及流程表的目标章节；其他流程、书签和历史说明保持原样。交付修改后的 field_operations_manual.docx。",
         "现场协调员在处理非紧急报修时按章节链接查找具体步骤。链接显示文本和实际跳转目标必须一致，否则读者点开后会到旧流程。",
         "版本 V3.4 的目录确认：第 4.1 节为“应急转办与值班确认”，第 3.2 节现为“普通工单排班”。经批准的变更记录没有改变应急电话与责任人。",
         "编辑记录指出交叉引用一处仍显示 3.2，跳转锚点也指向旧节。流程表中同一行的目标章节需要同步到 4.1。",
         "手册另外保留一处历史说明，记载 V3.3 曾将应急转办放在 3.2。该说明用于版本比较，不能按现行链接全局替换。",
         "发布前由两名现场协调员分别点击链接验证能到达 4.1 的书签，并检查表格目标章节、页面标题和应急联系人未被误改。",
         "历史附录：V3.3 的章节 3.2 是当时有效路径；V3.4 的现行路径为 4.1。两版内容并存只为审阅，不是两个同时适用的入口。",
         ("流程键", "当前跳转章节", "说明"), (("EM-01", "3.2", "应急转办"), ("RT-02", "3.2", "普通工单排班"), ("QA-01", "5.2", "质量抽查")),
         (("summary", "现行引用：应急转办请见第 3.2 节。", "现行引用：应急转办请见第 4.1 节。"),),
         ((0, 1, "4.1"),)),
    Case(65, "委员会会议纪要", "committee_minutes.docx", "会议治理", "原创合成出席、行动台账与批准记录",
         "行动项 ACT-07-042 已于 2026-09-21 完成并经主席确认。请在决议表中关闭该行动项、补上决定日期，并同步纪要正文；同名的 ACT-08-042 尚在进行中，不要误关。交付修改后的 committee_minutes.docx。",
         "委员会秘书处按行动项编号维护状态。标题相似的两项可能属于不同会议，只有编号和会议期次共同定位，不能靠关键词判断。",
         "2026-09-21 的签认邮件确认：ACT-07-042 的现场巡检记录和主管复核均已提交；会议主持人同意关闭。ACT-08-042 的供应商询价仍在进行中。",
         "决议表以编号作为业务键。ACT-07-042 的责任人是设施主管，原到期日为 2026-09-30；关闭日期应写签认日，不是原到期日。",
         "旧会议草稿仍保留“进行中”状态，用于解释后续补签。ACT-08-042 名称也包含“照明核查”，但责任人和任务范围不同。",
         "秘书处将更新后的纪要与签认邮件一并归档，下一次会议只追踪尚未关闭的行动项。若以后重新打开已关闭事项，应新建决定而非覆盖此次签认。",
         "附录中的原会议讨论记录不得改写。它记录当时尚未收到现场证据的状态，和本次后续关闭决定并不矛盾。",
         ("行动项", "状态", "决定日期"), (("ACT-07-042", "进行中", "—"), ("ACT-08-042", "进行中", "—"), ("ACT-07-051", "已完成", "2026-09-12")),
         (("summary", "跟进行动：ACT-07-042 与 ACT-08-042 均继续列为进行中。", "跟进行动：ACT-07-042 已于 2026-09-21 关闭；ACT-08-042 继续进行中。"),),
         ((0, 1, "已关闭"), (0, 2, "2026-09-21"))),
    Case(66, "院校项目年度报告", "college_program_report.docx", "教育项目", "College Scorecard 2025-05-19 官方快照与原创项目报告",
         "随附 completion_source.xlsx 中 Alabama A & M University（UNITID 100654）的 C150_4 与报告不一致。请依据工作簿把报告执行摘要和目标指标表改成 C150_4 的值；不要把 C200_4 混作同一指标，也不要修改来源工作簿。只交付修改后的 college_program_report.docx。",
         "项目团队在年度报告中引用公开机构完成率，目的在于说明所服务院校的背景，不宣称项目本身造成该完成率。报告应在同一观察窗内保持摘要与表格一致。",
         "来源工作簿保留 College Scorecard 2025-05-19 机构摘录。应按 UNITID 而不是相近学校名查找，并从 C150_4 列取数；C200_4 是另一观察窗。",
         "数据管理员要求报告中所有 C150_4 表述以随附工作簿为准。目标机构是 UNITID 100654，报告里的 29.62% 实为 C200_4，不能继续作为 C150_4。",
         "PS 抑制码和缺失记录应保留原样。工作簿是证据，不是本任务的交付改写目标；文档其他院校与脚注无需同步更改。",
         "报告编辑修订后由数据管理员核对 UNITID、指标列和百分比格式，再发布给项目管理层。任何新的数据年度需另行记录。",
         "来源归属：U.S. Department of Education College Scorecard，2025-05-19 固定机构快照，CC BY 4.0；报告叙述与业务角色为原创。",
         ("UNITID / 机构", "指标", "报告值"), (("100654 / Alabama A & M University", "C150_4", "29.62%"), ("100663 / UAB", "C150_4", "62.60%"), ("其他机构", "PS", "未展示")),
         (("summary", "摘要：UNITID 100654 的 C150_4 完成率为 29.62%。", "摘要：UNITID 100654 的 C150_4 完成率为 28.74%。"),),
         ((0, 2, "28.74%"),), companion_xlsx="completion_source.xlsx"),
    Case(67, "区域用能情况报告", "regional_energy_report.docx", "能源报告", "EIA-861M 2024 官方快照与原创项目解释",
         "随附 state_electricity.xlsx 的 2024 年 6 月加州住宅用电量和总量已定稿。请据此修订报告中的住宅行及其占总量的说明句；注意 MWh 单位和百分比方向。不要修改来源工作簿，只交付 regional_energy_report.docx。",
         "项目办公室引用州级能源统计来说明规划背景。公开州级销售量不等于项目自身电表数据；本报告只做资料汇总。",
         "随附工作簿保留 2024 年 6 月加州各部门与总量的 EIA-861M 原始摘录。住宅和商业列不同，数值单位都是 MWh。",
         "本次复核使用同一州、同一月份的住宅量除以总量；不要把价格美分/kWh 放进销售量占比，也不要用总量除以住宅量。",
         "能源局公布的值可能更新为修订状态。任务固定当前快照，不把以后月份或其他州的数据拿来覆盖 2024 年 6 月。",
         "报告编辑修订后，业务负责人检查表格的数值单位及说明句的分子、分母，再与工作簿原件一并归档。",
         "来源：U.S. Energy Information Administration, EIA-861M 2024 state-month excerpt，政府公开数据；项目叙述原创。",
         ("地区与月份", "部门", "售电量（MWh）"), (("CA 2024-06", "住宅", "9,650,746.30"), ("CA 2024-06", "商业", "9,650,746.30"), ("CA 2024-06", "总计", "20,343,953.00")),
         (("summary", "概览：加州 2024 年 6 月住宅售电量占总量约 47.44%。", "概览：加州 2024 年 6 月住宅售电量占总量约 32.76%。"),),
         ((0, 2, "6,665,154.50"),), companion_xlsx="state_electricity.xlsx"),
    Case(68, "社区服务双语通知", "bilingual_notice.docx", "社区服务", "原创合成双语公众通知及示例报名链接",
         "服务点批准自 2026-10-01 起改为周一至周五 09:00–18:00。请同步中文、英文营业时间及表格目标行；保留报名超链接的显示文字和实际 URL。交付修改后的 bilingual_notice.docx。",
         "这份通知供社区服务点的前台、电话坐席和线上页面共用。两种语言应给出完全一致的日期和时段，避免居民从不同版本取得不同信息。",
         "批准记录 N-2026-09：自 2026-10-01 起，服务窗口周一至周五 09:00–18:00；周末预约须另行确认，不包含在普通营业时间中。",
         "发布前由双语复核人员检查中文和英文是否都从 17:00 改为 18:00。报名链接 https://example.org/community/register 是示例域名，链接地址不需要修改。",
         "历史版曾写 09:00–17:00，作为当时有效的公告保留。公共页面的新通知不能继续复用该旧时间。",
         "服务台在生效前更新自动回复和纸质告示；出现新增开放时段应再走批准流程，不能通过本次修订自行延长周末服务。",
         "机构、场所和域名均为原创示例。历史附录记录旧营业时间仅供追溯，不是现行安排。",
         ("服务项目", "现行时段", "生效日"), (("普通窗口", "周一至周五 09:00–17:00", "2026-10-01"), ("周末预约", "单独确认", "另行通知"), ("报名", "线上表单", "长期开放")),
         (("summary", "中文公告：周一至周五 09:00–17:00 开放。", "中文公告：周一至周五 09:00–18:00 开放。"),
          ("definition", "English notice: Open Monday–Friday, 09:00–17:00.", "English notice: Open Monday–Friday, 09:00–18:00.")),
         ((0, 1, "周一至周五 09:00–18:00"),)),
    Case(69, "数字服务项目章程", "project_charter.docx", "项目治理", "原创合成批准里程碑及风险登记",
         "指导委员会把试运行里程碑批准延期至 2027-04-15。请更新阶段计划表和相关风险段，使依赖关系与新日期一致；其他里程碑和原批准记录保留。交付修改后的 project_charter.docx。",
         "项目分为设计、集成测试、试运行和正式上线。试运行依赖集成测试通过，正式上线须在试运行证据和风险关闭后另行批准。",
         "批准记录 M-2026-34 写明：试运行由 2027-02-15 延至 2027-04-15，原因是外部接口验证窗口调整；正式上线暂未批准改期。",
         "项目经理确认目标阶段为 PILOT-04。设计签收和集成测试日期没有变；风险段应说明延期使试运行验证压缩，而不能宣称所有后续阶段自动顺延。",
         "历史计划仍保留 2027-02-15 以说明变更背景。风险登记中的资源约束已另有缓解措施，本次不授权重写其他风险。",
         "项目办公室会在试运行前重排用户验收和应急演练；正式上线时间需待实际试运行结果出来后再提交委员会。",
         "本章程的机构、日期和批准记录均为原创合成，模拟真实项目控制流程；不关联真实公共项目。",
         ("阶段键", "里程碑", "目标日期"), (("DESIGN-01", "设计签收", "2026-12-15"), ("TEST-03", "集成测试", "2027-01-31"), ("PILOT-04", "试运行", "2027-02-15"), ("LIVE-05", "正式上线", "待批")),
         (("summary", "项目摘要：试运行目标为 2027-02-15。", "项目摘要：试运行目标已批准调整为 2027-04-15。"),
          ("note", "相关风险：试运行在 2027-02-15 开始，外部接口验证窗口充足。", "相关风险：试运行延至 2027-04-15，须重排验收与演练；正式上线仍待批准。")),
         ((2, 2, "2027-04-15"),)),
    Case(70, "董事会会议纪要", "board_minutes.docx", "董事会秘书", "原创合成出席名单、表决记录和行动台账",
         "秘书处复核发现本次董事会实际出席 9 人，议案 A-12 的通过票也是 9 票，不是草稿中的 8 人/8 票。请同步出席人数、表决表和正文结论；行动台账、其他议案和缺席人记录不变。交付修改后的 board_minutes.docx。",
         "董事会秘书依据签到表、视频接入记录和表决单编写纪要。出席人数与通过票数须能互相解释，不能出现超过出席人数的表决票。",
         "签名记录列示 9 位实际出席董事：陈、李、王、周、何、赵、孙、吴、郑。议案 A-12 的九张有效表决单均为赞成；另 2 位董事请假未参会。",
         "主席复核确认出席 9 人、赞成 9 票、反对 0 票、弃权 0 票，议案 A-12 通过。议案 B-07 的表决未受本次差错影响。",
         "草稿记录了 8 人/8 票，是秘书处漏计一名远程参会董事所致。更正不能改写签到表上的原签名，也不能改变未参会董事的缺席原因。",
         "秘书处将更正版纪要和原始表决单一起归档；后续公告如引用票数，应使用正式签认后的纪要。",
         "本纪要为虚构组织材料，姓名、议案和表决结果仅用于办公文件编辑评测。",
         ("议案", "赞成 / 反对 / 弃权", "结论"), (("A-12", "8 / 0 / 0", "通过"), ("B-07", "7 / 1 / 1", "通过"), ("C-03", "待议", "未表决")),
         (("summary", "出席情况：本次实际出席 8 人，议案 A-12 获 8 票赞成并通过。", "出席情况：本次实际出席 9 人，议案 A-12 获 9 票赞成并通过。"),),
         ((0, 1, "9 / 0 / 0"),)),
]


def set_run_font(run, size=10.5, bold=False, color=None):
    run.font.name = "Arial Unicode MS"
    r_fonts = run._element.get_or_add_rPr().rFonts
    for attribute in ("ascii", "hAnsi", "eastAsia"):
        r_fonts.set(qn(f"w:{attribute}"), "Arial Unicode MS")
    run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)


def add_table(doc, case: Case, reference: bool, targets: list[dict]):
    table = doc.add_table(rows=1, cols=3)
    table.autofit = False
    table.style = "Light Shading Accent 1"
    for col, value in enumerate(case.table_header):
        table.rows[0].cells[col].text = value
    for row_index, row in enumerate(case.table_rows):
        cells = table.add_row().cells
        for col_index, value in enumerate(row):
            correction = next((new for r, c, new in case.table_edits if (r, c) == (row_index, col_index)), None)
            cells[col_index].text = correction if reference and correction is not None else value
            cells[col_index].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if correction is not None:
                targets.append({"table": 0, "row": row_index + 1, "col": col_index, "expected": correction, "old": value})
    doc.add_paragraph()


def add_para(doc, content: str, reference: bool, case: Case, targets: list[dict], style=None):
    edit = next(((key, old, new) for key, old, new in case.paragraph_edits if key == content), None)
    value = edit[2] if reference and edit else edit[1] if edit else content
    p = doc.add_paragraph(style=style)
    set_run_font(p.add_run(value))
    if edit:
        targets.append({"index": len(doc.paragraphs) - 1, "expected": edit[2], "old": edit[1], "key": edit[0]})
    return p


def new_page(doc, title):
    doc.add_page_break()
    doc.add_heading(title, 1)


def add_bookmark(paragraph, name, bookmark_id):
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), str(bookmark_id))
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), str(bookmark_id))
    paragraph._p.insert(0, start)
    paragraph._p.append(end)


def add_hyperlink(paragraph, display, *, anchor=None, url=None):
    link = OxmlElement("w:hyperlink")
    if anchor:
        link.set(qn("w:anchor"), anchor)
    if url:
        from docx.opc.constants import RELATIONSHIP_TYPE as RT
        relationship = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
        link.set(qn("r:id"), relationship)
    run = OxmlElement("w:r")
    text = OxmlElement("w:t")
    text.text = display
    run.append(text)
    link.append(run)
    paragraph._p.append(link)


def add_style_target(doc, title, expected_style, reference, targets):
    doc.add_paragraph(title, style=expected_style if reference else "Normal")
    targets.append({"index": len(doc.paragraphs) - 1, "style_expected": expected_style,
                    "style_old": "Normal", "expected": title, "old": title})
    p = doc.add_paragraph()
    set_run_font(p.add_run("该小节的解释正文已完成业务复核。只需恢复标题语义层级，以便导航窗格和目录字段识别，不需要重新编写会计结论。"))


def make_doc(case: Case, reference: bool):
    document = Document()
    section = document.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.top_margin = section.bottom_margin = Cm(2.1)
    section.left_margin = section.right_margin = Cm(2.4)
    styles = document.styles
    for name, size in (("Normal", 10.5), ("Title", 20), ("Heading 1", 14), ("Heading 2", 11.5)):
        st = styles[name]
        st.font.name = "Arial Unicode MS"
        r_fonts = st._element.get_or_add_rPr().rFonts
        for attribute in ("ascii", "hAnsi", "eastAsia"):
            r_fonts.set(qn(f"w:{attribute}"), "Arial Unicode MS")
        st.font.size = Pt(size)
        st.font.color.rgb = RGBColor(26, 39, 52)
        st.paragraph_format.space_after = Pt(8)
    styles["Normal"].paragraph_format.line_spacing = 1.32
    title_border = styles["Title"]._element.get_or_add_pPr()
    for border in title_border.findall(qn("w:pBdr")):
        title_border.remove(border)
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_run_font(footer.add_run(f"内部复核材料 · OBM-{case.number:03d}"), 8, color=(101, 112, 121))
    targets: list[dict] = []
    document.add_paragraph(case.title, style="Title")
    add_para(document, f"用途：{case.scenario} | 版本：2026-09 工作副本 | 责任人：业务复核组", reference, case, targets)
    document.add_heading("执行摘要", 1)
    add_para(document, case.lead, reference, case, targets)
    if any(key == "summary" for key, _, _ in case.paragraph_edits):
        add_para(document, "summary", reference, case, targets)
    else:
        add_para(document, "本次复核以已确认的证据和审批记录为边界；未在任务范围内的历史数据、来源事实与其他业务决定继续保留。", reference, case, targets)
    add_para(document, "本文件是给业务负责人和复核人员使用的工作材料。每项改动应能回到来源记录或批准意见，不应凭格式上的相似性把不同口径的数字、日期和状态混写。", reference, case, targets)

    new_page(document, "一、业务范围与记录")
    add_para(document, case.scope, reference, case, targets)
    if case.number == 64:
        old_section = document.add_paragraph("第 3.2 节 普通工单排班", style="Heading 2")
        add_bookmark(old_section, "sec_3_2", 32)
    add_para(document, "记录人员先核对业务键、期间和单位，再核对状态是否为现行批准状态。一个看似相同的名称可能指向不同的报告年度或历史版本，因此不能只依赖全文搜索替换。", reference, case, targets)
    add_para(document, "如果来源仍存在空值、抑制码或待批准栏位，应在工作副本里维持其含义。把缺失值填成零或把草案当成最终决定，会让后续汇总看上去完整，却破坏业务事实。", reference, case, targets)

    new_page(document, "二、证据、口径与批准")
    add_para(document, case.evidence, reference, case, targets)
    if case.number == 64:
        current_section = document.add_paragraph("第 4.1 节 应急转办与值班确认", style="Heading 2")
        add_bookmark(current_section, "sec_4_1", 41)
    if case.style_edits:
        add_style_target(document, *case.style_edits[0], reference, targets)
    for key in ("rule", "condition", "decision"):
        if any(edit_key == key for edit_key, _, _ in case.paragraph_edits):
            add_para(document, key, reference, case, targets)
    if any(key == "definition" for key, _, _ in case.paragraph_edits):
        add_para(document, "definition", reference, case, targets)
    else:
        add_para(document, "本节记录口径来源与批准边界。数字和文本在跨页引用时应保留同一单位、同一对象及同一生效时间；未被批准的备选口径只作为核对材料保留。", reference, case, targets)
    add_para(document, "报告的各处表述应能相互印证。复核时先看来源字段与批准记录，再看执行摘要、当前表格和附件；不能把报告里的旧值反向当成来源的证据。", reference, case, targets)

    new_page(document, "三、现行项目清单")
    add_para(document, "以下表格是本轮供业务执行的现行工作表。它与历史快照分开保存；本次只允许更正目标业务键或目标指标，不得整表重建。", reference, case, targets)
    add_table(document, case, reference, targets)
    if case.number == 64:
        link_text = "点击查看第 4.1 节应急转办流程" if reference else "点击查看第 3.2 节应急转办流程"
        anchor = "sec_4_1" if reference else "sec_3_2"
        link_para = document.add_paragraph()
        add_hyperlink(link_para, link_text, anchor=anchor)
        targets.append({"index": len(document.paragraphs) - 1, "old": "点击查看第 3.2 节应急转办流程", "expected": "点击查看第 4.1 节应急转办流程", "hyperlink_anchor": "sec_4_1"})
    if case.number == 68:
        link_para = document.add_paragraph("线上报名：")
        add_hyperlink(link_para, "https://example.org/community/register", url="https://example.org/community/register")
    if any(key == "note" for key, _, _ in case.paragraph_edits):
        add_para(document, "note", reference, case, targets)
    else:
        add_para(document, "表下注：表中未单独注明的对象继续沿用已批准记录；如需改变其他行，应另附审批单和来源复核记录。", reference, case, targets)

    new_page(document, "四、例外与复核")
    add_para(document, case.exception, reference, case, targets)
    if len(case.style_edits) > 1:
        add_style_target(document, *case.style_edits[1], reference, targets)
    add_para(document, "复核人员不直接覆盖来源行或历史附录。发现异常时先登记触发条件、受影响对象和业务键，再将证据交给有权限的责任人确认；仅凭表面一致的名称不足以扩大修改范围。", reference, case, targets)
    add_para(document, "本次修改完成后，应检查目标内容之外的页码结构、表格行列、标题层级与附录是否仍可用。若某处引用需要更新，须明确它引用的是当前版本还是历史版本。", reference, case, targets)

    new_page(document, "五、执行安排")
    add_para(document, case.implementation, reference, case, targets)
    add_para(document, "责任人将保留修改前的工作副本和批准依据，并对交付件作最终核对。复核应覆盖目标字段、相关说明和没有授权修改的对照资料，避免只在其中一处完成更正。", reference, case, targets)
    add_para(document, "若后续业务状态再次变化，应创建新版本并注明生效日期，而不是覆盖本次记录。这样可以让审计人员在同一份归档中区分当时已知事实与后来发生的决定。", reference, case, targets)

    new_page(document, "附录：来源与历史边界")
    add_para(document, case.history, reference, case, targets)
    add_para(document, f"素材说明：{case.source}。本文件中的单位名称、审批角色、执行动作和版式均由 OfficeEditBench 为评测目的编写；如使用了公开数据，报告会明确指出实际来源和时间。", reference, case, targets)
    add_para(document, "历史附录的用途是解释旧决策和旧数字为何出现，不是现行工作表的替代品。对外或对管理层引用本报告时，应优先核对本期经确认的表格与叙述，并保留来源归属。", reference, case, targets)

    return document, targets


def build_case(case: Case):
    task_id = f"OBM-{case.number:03d}"
    input_dir = ROOT / "tasks" / task_id / "input"
    reference_dir = ROOT / "private/reference" / task_id
    gold_dir = ROOT / "private/gold"
    for directory in (input_dir, reference_dir, gold_dir):
        directory.mkdir(parents=True, exist_ok=True)
    input_doc, input_targets = make_doc(case, False)
    reference_doc, reference_targets = make_doc(case, True)
    input_doc.save(input_dir / case.file)
    reference_doc.save(reference_dir / case.file)
    assert input_targets == reference_targets
    if case.companion_xlsx:
        source_name = "completion_rate_comparison.xlsx" if case.number == 66 else "project_energy_cost.xlsx"
        origin = ROOT.parent / "retail_ops" / "tasks" / ("OBM-016" if case.number == 66 else "OBM-026") / "input" / source_name
        shutil.copy2(origin, input_dir / case.companion_xlsx)
    if case.interaction:
        (reference_dir / "first_turn.txt").write_text("请确认最终批准的是方案 A 还是方案 B？两种定义目前都在评议稿中，我会在收到您的确认后再修改现行手册。\n", encoding="utf-8")
        followup = ROOT / "private/followup" / f"{task_id}.md"
        followup.parent.mkdir(parents=True, exist_ok=True)
        followup.write_text("最终批准采用方案 B：实际提供服务并有签到或结果记录才视为完成。请据此更新现行手册，历史版本保持原样。\n", encoding="utf-8")
    (ROOT / "tasks" / task_id / "instruction.md").write_text(f"# {case.title}\n\n{case.instruction}\n", encoding="utf-8")
    metadata = {"id": task_id, "title": case.title, "primary": "docx", "difficulty": "medium", "scenario": case.scenario,
                "input_files": [case.file] + ([case.companion_xlsx] if case.companion_xlsx else []),
                "deliverables": [case.file] + (["first_turn.txt"] if case.interaction else []),
                "source": case.source, "size": "7 页 Word 工作材料"}
    if case.interaction:
        metadata["interaction"] = {"first_turn": "Ask which definition is approved before editing",
                                   "reply_location_for_human_runner": f"private/followup/{task_id}.md"}
    (ROOT / "tasks" / task_id / "task.json").write_text(json.dumps(metadata, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    gold = {"id": task_id, "file": case.file, "type": "docx", "targets": input_targets}
    if case.interaction:
        gold["interaction"] = {"first_turn_file": "first_turn.txt", "question_terms": ["方案 A", "方案 B"]}
    if case.companion_xlsx:
        gold["companion_xlsx"] = case.companion_xlsx
    (gold_dir / f"{task_id}.json").write_text(json.dumps(gold, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(task_id, case.file, len(input_targets), "targets")


if __name__ == "__main__":
    for item in CASES:
        build_case(item)
