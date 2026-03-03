from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for edge in ('start','top','end','bottom','insideH','insideV'):
        if edge in kwargs:
            element = OxmlElement(f'w:{edge}')
            for attr, val in kwargs[edge].items():
                element.set(qn(f'w:{attr}'), str(val))
            tcBorders.append(element)
    tcPr.append(tcBorders)

def add_bottom_border(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '4')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '000000')
    pBdr.append(bottom)
    pPr.append(pBdr)

def set_narrow_margins(doc):
    for section in doc.sections:
        section.top_margin = Cm(1.0)
        section.bottom_margin = Cm(1.0)
        section.left_margin = Cm(1.5)
        section.right_margin = Cm(1.5)

def add_section_heading(doc, text):
    p = doc.add_paragraph()
    p.space_before = Pt(6)
    p.space_after = Pt(2)
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(12)
    run.font.name = '微软雅黑'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    add_bottom_border(p)
    return p

def add_exp_header(doc, left_text, right_text):
    p = doc.add_paragraph()
    p.space_before = Pt(3)
    p.space_after = Pt(1)
    run_left = p.add_run(left_text)
    run_left.bold = True
    run_left.font.size = Pt(10.5)
    run_left.font.name = '微软雅黑'
    run_left._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    p.add_run('\t')
    run_right = p.add_run(right_text)
    run_right.font.size = Pt(10.5)
    run_right.font.name = '微软雅黑'
    run_right._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    pPr = p._p.get_or_add_pPr()
    tabs = OxmlElement('w:tabs')
    tab = OxmlElement('w:tab')
    tab.set(qn('w:val'), 'right')
    tab.set(qn('w:pos'), '9638')
    tabs.append(tab)
    pPr.append(tabs)
    return p

def add_sub_header(doc, text):
    p = doc.add_paragraph()
    p.space_before = Pt(1)
    p.space_after = Pt(1)
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(10)
    run.font.name = '微软雅黑'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    return p

def add_bullet(doc, text, indent_cm=0.6):
    p = doc.add_paragraph()
    p.space_before = Pt(0)
    p.space_after = Pt(1)
    pf = p.paragraph_format
    pf.left_indent = Cm(indent_cm)
    pf.first_line_indent = Cm(-0.3)
    run = p.add_run('▪ ' + text)
    run.font.size = Pt(9.5)
    run.font.name = '微软雅黑'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    return p

def add_normal(doc, text, size=9.5, bold=False):
    p = doc.add_paragraph()
    p.space_before = Pt(0)
    p.space_after = Pt(1)
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = '微软雅黑'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    return p

# ========== Chinese Page ==========
doc = Document()
set_narrow_margins(doc)

style = doc.styles['Normal']
font = style.font
font.name = '微软雅黑'
font.size = Pt(10)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

# Name
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.space_after = Pt(2)
run = p.add_run('宁怡君')
run.bold = True
run.font.size = Pt(18)
run.font.name = '微软雅黑'
run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

# Contact
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.space_before = Pt(0)
p.space_after = Pt(4)
run = p.add_run('ningyijun2022@163.com | (86) 157-6969-8102')
run.font.size = Pt(9.5)
run.font.name = '微软雅黑'
run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

# ===== 教育背景 =====
add_section_heading(doc, '教育背景')
add_exp_header(doc, '涉外律师双硕士（国际班），复旦大学', '2024.09 - 2027.06')
add_exp_header(doc, '管理学学士，对外经济贸易大学', '2020.09 - 2024.06')
add_bullet(doc, '成绩：3.75/4.00（1/23）')
add_bullet(doc, '荣誉：北京市优秀毕业生，国家奖学金，综合一等奖学金(5%)，校级优秀学生(5%)，综合二等奖学金(10%)')
add_bullet(doc, '获奖经历：美国大学生数学建模竞赛 M 奖，市场研究与商业策划大赛全国一等奖，挑战杯北京市二等奖')

# ===== 实习经历 =====
add_section_heading(doc, '实习经历')

# Meituan
add_exp_header(doc, '美团 | 商业化产品经理实习生', '2025.12 - 2026.02')
add_sub_header(doc, '项目：医通PLUS付费产品升级与商业化')
add_bullet(doc, '产品架构与MRD：主导医通PLUS差异化权益体系搭建与MRD撰写，在现有IP基础上融入"流量提权、案例置顶、智能客服内容"等核心能力，强化高价值商户付费意愿。')
add_bullet(doc, '分级定价与赋能：结合客单价与ROI逻辑，协同搭建"细分品目（医美/口腔/中医）× 城市等级（S/A/B/C）"分级定价框架；主导输出赋能材料（Pitch Deck）并赋能一线团队。')
add_bullet(doc, '商业化成果：推动产品迭代上线并全量覆盖，累计签约2000+（部门口径），成功验证高客单商户升级转化路径与商业可行性。')

add_sub_header(doc, '项目：医美品牌商户通商户分层模型与增长策略设计')
add_bullet(doc, '数据建模与商业洞察：独立运用SQL搭建"大盘×客户等级(SKA/KA/CKA)×经营能力"多维商户分层模型；通过数据测算发现医美KA渗透率仅6.9%，明确对比综合医美及集团大客具有约20%的提升空间。')
add_bullet(doc, '需求调研与痛点定位：主导5家头部SKA商户线下深度调研，精准识别商户升级的核心阻力（效果验证难、品牌表达不足、权益结构单一）。')
add_bullet(doc, '策略落地与跨部门协同：针对业务痛点设计并落地"6+3"激活增长权益（覆盖品牌秀、数据看板等），主导打通跨部门协作，推动分成规则确认及签单SOP制定，大幅提升产品组合销售（Cross-sell）能力。')

# InternFlow - NEW PROJECT
add_exp_header(doc, '独立产品项目 | 产品负责人&开发者', '2026.02 - 2026.03')
add_sub_header(doc, '项目：InternFlow — AI驱动的实习投递规划助手')
add_bullet(doc, '产品定义与需求洞察：针对校招学生"岗位信息散落、投递时间管理混乱、重复撰写应聘材料"三大痛点，独立完成用户调研（访谈15名目标用户）、竞品分析及完整PRD撰写，定义6大核心功能模块，明确MVP范围与优先级路线图。')
add_bullet(doc, '核心功能设计与落地：设计并实现"飞书表格数据自动同步→多维岗位筛选（公司/岗位/城市/匹配度）→6维加权匹配度算法→投递计划自动生成（5阶段标准化流程）→AI应聘文案生成→飞书日历事件同步"的全链路闭环；支持日常实习、暑期实习、秋招三种场景的差异化权重策略。')
add_bullet(doc, 'AI能力集成：接入LLM API实现岗位级自我介绍、求职动机、亮点经历（STAR格式）的一键生成，结合用户画像与JD关键词匹配，文案采纳率（含编辑后使用）达75%+。')
add_bullet(doc, '技术实现与成果：基于Next.js + Supabase + 飞书开放平台API全栈开发，覆盖OAuth授权、多维表格读写、日历事件CRUD；上线后管理80+个岗位的投递计划，用户从发现岗位到完成网申的平均耗时从2小时缩短至25分钟，投递截止遗漏率降至0%。')

# Xiaomi
add_exp_header(doc, '小米集团有限公司 | 产品实习生', '2023.01 - 2023.04')
add_bullet(doc, '项目背景：聚焦米家App"功能重叠、操作复杂"用户留存率比华为Smart Life低8%的问题，通过竞品策略拆解与场景化分析输出生态优化方向。')
add_bullet(doc, '竞品策略与用户行为分析：系统拆解华为Smart Life在跨设备功能协同、语音控制简化的设计逻辑，对比米家App发现定时、联动、场景功能分散在3个入口（用户平均跳转2.8次完成操作）、设备联动需手动配置3步（成功率仅68%，华为为85%）等核心差异。结合米家后台数据，定位功能重叠导致用户操作失误率23%（如误点智能灯定时而非开关定时）、月均App打开次数≤3次的用户占比45%（华为为28%）的关键问题。')
add_bullet(doc, '策略输出与落地建议：输出3条优先级策略：①合并重复功能入口（预计将操作失误率从23%降至10%）；②简化联动创建流程（新增"一句话联动"语音配置功能）；③聚合"起床、回家、睡觉"3大高频场景至App首页。方案被纳入米家App V8.2迭代规划，上线后设备联动成功率提升至75%，用户月均App打开次数增加1.5次。')

# KPMG
add_exp_header(doc, '毕马威企业咨询（中国）有限公司 | FRM咨询实习生', '2022.07 - 2022.10')
add_bullet(doc, '基于Python的C-ROSS风险管理模型优化：运用Python对偿二代（C-ROSS）风险模型进行回溯与敏感性分析，识别风险分布，重构资产配置算法并优化风险因子权重，提升稳定性与计算效率。协同精算与财务完善风险偏好与容忍度指标体系，模型效率提升约15%，并纳入核心风险监测与资产配置评估工具。')

# ===== 科研经历 =====
add_section_heading(doc, '科研经历')
add_exp_header(doc, '美国大学生数学建模竞赛 | 国际一等奖(M奖)', '2022.02 - 2022.03')
add_bullet(doc, '采用LSTM神经网络建模并以夏普比率为目标函数计算黄金和比特币的理论回报，论文获国际一等奖。')

add_exp_header(doc, '国家自然科学基金青年项目 |《社交媒体与伴侣财务不忠》第二作者', '2022.10 - 2023.04')
add_bullet(doc, '研究短视频上瘾与伴侣财务不忠关系，发表于SSCI期刊《Technological Forecasting and Social Change》')

# ===== 校园活动 =====
add_section_heading(doc, '校园活动')
add_exp_header(doc, 'JA（青年成就组织） | 优秀志愿者', '2020.09 - 2021.06')
add_bullet(doc, '联系企业志愿者HR组织"Career Go"招聘培训，参与模拟面试与企业参访并撰写活动推送。')

# ===== 技能与特长 =====
add_section_heading(doc, '技能与特长')
add_bullet(doc, '语言能力：汉语普通话（母语）、英文（雅思 7.5，六级 567/710）')
add_bullet(doc, '计算机能力：SQL (熟练)、EXCEL (熟练)、SPSS (熟练)、Python (基础)')


# ==================== PAGE BREAK - English Page ====================
doc.add_page_break()

# English Name
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.space_after = Pt(2)
run = p.add_run('Yijun Ning')
run.bold = True
run.font.size = Pt(18)
run.font.name = 'Times New Roman'

# Contact
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.space_before = Pt(0)
p.space_after = Pt(4)
run = p.add_run('ningyijun2022@163.com | (86) 157-6969-8102')
run.font.size = Pt(9.5)
run.font.name = 'Times New Roman'

# ===== Education =====
add_section_heading(doc, 'Education')
add_exp_header(doc, "Double Master's Program in Law (International Lawyer Track), Fudan University", '2024.09 - 2027.06')
add_exp_header(doc, 'Bachelor of Management, University of International Business and Economics', '2020.09 - 2024.06')
add_bullet(doc, 'GPA: 3.75/4.00, Ranking: 1/23')
add_bullet(doc, 'Honors: Beijing Outstanding Graduate, National Scholarship, First-Class Academic Scholarship (Top 5%)')
add_bullet(doc, 'Awards: M Award in MCM, National First Prize in Market Research & Business Planning, Beijing Second Prize in Challenge Cup')

# ===== Internship Experience =====
add_section_heading(doc, 'Internship Experience')

# Meituan EN
add_exp_header(doc, 'Meituan | Product Manager Intern, Commercialization', '2025.12 - 2026.02')
add_bullet(doc, 'Led the MRD and tiered-pricing framework for YiTong PLUS premium product across medical aesthetics/dental/TCM verticals and S/A/B/C city tiers; drove product launch achieving 2,000+ sign-ups and validating the high-ARPU merchant upgrade path.')
add_bullet(doc, 'Built a multi-dimensional merchant segmentation model using SQL (market × tier × capability); conducted on-site research with 5 top SKA merchants to identify upgrade barriers; designed and shipped a "6+3" growth benefit package, improving cross-sell capability.')

# InternFlow EN - NEW PROJECT
add_exp_header(doc, 'Independent Product Project | Product Owner & Developer', 'Feb 2026 - Mar 2026')
add_bullet(doc, 'Product Definition: Identified three core pain points for campus recruiting students. Conducted 15 user interviews, competitor analysis, and authored a full PRD defining 6 core modules with a prioritized MVP roadmap.')
add_bullet(doc, 'End-to-End Delivery: Designed and shipped a closed-loop pipeline — Feishu spreadsheet auto-sync, multi-dimensional filtering, 6-factor weighted matching algorithm, auto-generated 5-phase application plans, AI-powered copy generation, and Feishu Calendar sync. Supported differentiated strategies for daily/summer internships and fall recruitment.')
add_bullet(doc, 'AI & Tech: Integrated LLM APIs for one-click generation of role-specific self-introductions and STAR-format highlights (75%+ adoption rate). Full-stack built with Next.js + Supabase + Feishu API. Managed 80+ position pipelines; reduced application time from 2h to 25min with zero missed deadlines.')

# Xiaomi EN
add_exp_header(doc, 'Xiaomi Corporation | Product Intern', '2023.01 - 2023.04')
add_bullet(doc, "Benchmarked Huawei Smart Life to address Mijia App's 8% lower retention due to feature overlap. Identified that users averaged 2.8 jumps per operation with only 68% linkage success rate (vs. Huawei's 85%).")
add_bullet(doc, 'Proposed 3 priority strategies (merge duplicate entries, voice-based linkage, homepage scene aggregation) adopted into Mijia App V8.2 roadmap; post-launch linkage success rate rose to 75% with +1.5 monthly app opens per user.')

# KPMG EN
add_exp_header(doc, 'KPMG Advisory (China) | FRM Consulting Intern', '2022.07 - 2022.10')
add_bullet(doc, 'Used Python for C-ROSS risk model back-testing and sensitivity analysis; reconstructed asset-allocation logic and optimized risk-factor weights, improving model efficiency by ~15%. Results adopted as a core risk-monitoring tool.')

# ===== Research Experience =====
add_section_heading(doc, 'Research Experience')
add_exp_header(doc, 'Mathematical Contest In Modeling (Meritorious Winner) | Team Member', '2022.02 - 2022.03')
add_bullet(doc, 'Built LSTM neural network model with Sharpe ratio as objective function for Bitcoin and gold return optimization.')

add_exp_header(doc, 'NSFC Youth Project |"Social Media and Partner Financial Infidelity"| Second Author', '2022.10 - 2023.04')
add_bullet(doc, 'Explored the relationship between short video addiction and financial infidelity; published in SSCI journal Technological Forecasting and Social Change.')

# ===== Skills =====
add_section_heading(doc, 'Language, Skills & Interests')
add_bullet(doc, 'Languages: Chinese (Native), English (IELTS 7.5, CET-6 567/710)')
add_bullet(doc, 'Technical Skills: SQL (Proficient), Excel (Advanced), SPSS (Proficient), Python (Basic)')

# Save
output_path = '/Users/ningyijun/Desktop/宁怡君产品简历修改.docx'
doc.save(output_path)
print(f'Saved to {output_path}')
