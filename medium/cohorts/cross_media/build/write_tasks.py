#!/usr/bin/env python3
"""Write the public task cards and private check specifications for OBM-031..050."""
from __future__ import annotations

import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
METRICS = json.loads((ROOT / 'build' / 'metrics.json').read_text())

# The instructions intentionally describe the work without spelling out every
# target cell. Each source file contains its own approval, dictionary or source
# record, as a normal office-edit request would.
CASES = {
 '031': ('教育项目完成率与书面口径', 'xlsx+docx', ['completion_rate.xlsx','indicator_note.docx'],
  '请以机构 UNITID 为键，在公开数据和文档末尾的签发意见中核对当前项目使用的 C150_4 完成率。修正工作簿 Review 的展示值，并同步指标说明的执行摘要和“现行指标定义”。不要改公开数据表或其他章节。', 'ED_C+SYN'),
 '032': ('州别电力数据与会议柱形图', 'xlsx+pptx', ['state_sales.xlsx','energy_brief.pptx'],
  '例会材料中加州 2024 年 1 月的展示值与已批准来源不一致。请按州和月份核对工作簿原始 Sales/Approval，修正 Review，并把同一个值同步到简报中的可编辑柱形图及相关结论。其他州、月份与原始 Sales 不变。', 'EIA_E+SYN'),
 '033': ('两份采购续期的台账与备忘录', 'xlsx+docx', ['renewal_register.xlsx','renewal_memo.docx'],
  '请依据登记簿 Approvals 与备忘录末尾的签署记录，按合同编号更新两份合同的当前到期日，并同步备忘录“现行续期清单”。保留供应商、金额、其他合同和历史说明。', 'SYN'),
 '034': ('批准同伴组的区域均值', 'xlsx+pptx', ['peer_gdp.xlsx','peer_gdp_brief.pptx'],
  '项目组已经批准新的同伴国家名单。请按 Approval 修正 Members，重算 RegionalSummary 的两个年度均值，并同步简报中的原生图表与结论。CountryGDP 原始摘录不变；注意图表单位是十亿美元。', 'WB_W+SYN'),
 '035': ('取消航班排除后的准点率', 'xlsx+pptx', ['flight_quality.xlsx','flight_quality_brief.pptx'],
  '请按照 Definitions 和签发口径，修正 Review 中到港准点率的分母，并同步简报结论、可编辑图表和相关讲者备注。取消航班另列，不应进入准点率分母；原始 Flights 不变。', 'BTS_B+SYN'),
 '036': ('财务金额单位及同比解释', 'xlsx+docx', ['unit_review.xlsx','management_discussion.docx'],
  '请核对 Facts 原始事实的单位与 Approval，把 Review 转换到“百万美元”并让同比公式正确重算；同步管理层讨论草稿的执行摘要和同比解释，避免保留错误的数量级结论。原始事实及无关段落不变。', 'SEC_F+SYN'),
 '037': ('一月电力签发值、图与备注', 'pptx', ['energy_monthly.pptx'],
  '签发页已给出加州一月数值，但简报结论、原生图表和该图讲者备注仍是旧值。请同步三处，并保留二月点、其他页面和可编辑图表。', 'EIA_E+SYN'),
 '038': ('退款后净销售的双图复盘', 'pptx', ['retail_review.pptx'],
  '请按材料中的净销售定义和签发月值，把两张可编辑趋势图、关键结论与相关脚注统一为扣除退货后的净销售口径。保持月份、其他内容和来源说明。', 'UCI_R+SYN'),
 '039': ('两所机构完成率与脚注', 'pptx', ['institution_comparison.pptx'],
  '简报应比较 C150_4，而现有两所机构图表和脚注误用了不同时间窗口。请依据批准字段修正两点、结论和脚注；保留机构匹配键、来源与其他页面。', 'ED_C+SYN'),
 '040': ('国家趋势图的系列与图例', 'pptx', ['country_trends.pptx'],
  '批准的展示顺序为 AUS、BRA、CAN。请调整原生折线图的系列/图例顺序及相关说明，确保每个国家仍对应原来的 2021–2023 数值，其他图表数据不变。', 'WB_W+SYN'),
 '041': ('续期合同的季度分布', 'pptx', ['contract_quarters.pptx'],
  '批准页说明 CT-0042 已续期。请把到期分布图中的该合同从原季度移至新季度，同步委员会结论和讲者备注；总合同数、其余季度与历史附录不变。', 'SYN'),
 '042': ('晚点与取消航班分类', 'pptx', ['flight_categories.pptx'],
  '培训图把取消航班混进晚点。请依据材料中的定义与批准分类，修正可编辑分类图和结论，使晚点、取消、其他互斥且合计仍为样本总量。保留其余内容。', 'BTS_B+SYN'),
 '043': ('图表报告期与来源备注', 'pptx', ['filing_period.pptx'],
  '目标图表页的报告期标注和讲者来源备注比核对页落后一个期间。请使两处与批准的申报期一致，图表原始数值和其他页面来源标签不变。', 'SEC_F+SYN'),
 '044': ('电量单位从 MWh 转为 kWh', 'pptx', ['electricity_units.pptx'],
  '简报要以 kWh 展示加州和纽约 2024 年 2 月电量。请同时修正正文展示值、原生图表两个点及单位标注，不能只换单位字样；来源仍是原始 MWh。', 'EIA_E+SYN'),
 '045': ('缺失年份不应画成零', 'pptx', ['missing_year_trend.pptx'],
  '趋势图把官方快照中的两个缺失年份当成了零。请让原生图表的数据点保持真正空白/缺失，并撤回“归零”的结论；已有年份的数据和其他说明保留。', 'WB_W+SYN'),
 '046': ('两张培训流程图的替代文字', 'pptx', ['training_accessible.pptx'],
  '请为两张流程图片分别添加能被屏幕阅读器读取、准确描述步骤顺序的替代文字。不要仅把描述写进讲者备注，也不要修改可见图形、备注或其他页面。', 'SYN'),
 '047': ('延期里程碑同步表与议程', 'pptx', ['milestone_plan.pptx'],
  '批准页已确认 M-03 的延期日期。请按里程碑 ID 修改原生表格中的季度与目标日，并同步例会议程和管理结论；其他里程碑与历史草案不变。', 'SYN'),
 '048': ('从源工作簿同步两州电量', 'pptx+xlsx', ['state_energy_brief.pptx'],
  '请把随附 energy_source.xlsx 视为已批准只读来源，按 PublishedValues 中的州月键修订简报的两个州别可编辑图表点和差值结论。只交付修订后的 PPT，不修改源工作簿。', 'EIA_E+SYN'),
 '049': ('从月净销售表同步两张图', 'pptx+xlsx', ['channel_recap.pptx'],
  '请以随附 retail_source.xlsx 的 MonthlyNet 为只读来源，将三个月净销售同步到简报两张可编辑图，并修订结论及退货口径脚注。只交付 PPT；不要改交易或月表。', 'UCI_R+SYN'),
 '050': ('机构完成率与被抑制值', 'pptx+xlsx', ['institution_brief.pptx'],
  '请按随附 institution_source.xlsx 的 UNITID 和 PublishedValues 修订目标机构完成率图；债务值为 PS 的机构不能被画成零，应在原生图中留空并在图注说明抑制语义。只交付 PPT，源工作簿不变。', 'ED_C+SYN'),
}

def main():
    for number,(title,modality,deliverables,request,source) in CASES.items():
        task_id=f'OBM-{number}'
        folder=ROOT/'tasks'/task_id
        inputs=sorted(p.name for p in (folder/'input').iterdir() if p.suffix in {'.xlsx','.pptx','.docx'})
        assert inputs and all(x in inputs for x in deliverables), (task_id,inputs,deliverables)
        metadata={'id':task_id,'title':title,'primary':'pptx' if number>='037' else 'xlsx',
                  'difficulty':'medium','input_files':inputs,'deliverables':deliverables,
                  'source':source,'scenario':modality,'status':'ready'}
        (folder/'task.json').write_text(json.dumps(metadata,ensure_ascii=False,indent=2)+'\n')
        (folder/'instruction.md').write_text(f'# {task_id} · {title}\n\n{request}\n\n## 输入\n\n'+
           '\n'.join(f'- `{name}`' for name in inputs)+'\n\n## 交付\n\n'+
           '\n'.join(f'- `{name}`' for name in deliverables)+'\n')
        gold={'id':task_id,'title':title,'modality':modality,'inputs':inputs,'deliverables':deliverables,
              'source':source,'metrics':METRICS.get(task_id,{})}
        (ROOT/'private'/'gold').mkdir(parents=True,exist_ok=True)
        (ROOT/'private'/'gold'/f'{task_id}.json').write_text(json.dumps(gold,ensure_ascii=False,indent=2)+'\n')
    print(f'Wrote {len(CASES)} task cards and gold specifications')

if __name__=='__main__': main()
